Attribute VB_Name = "modExportStructure"
Option Compare Database
Option Explicit

' Writes the STRUCTURE of the current database to a text file next to it:
' tables, fields, relations, queries, forms, controls, names of procedures.
' It never opens a table or a query, so no record is read.
' Texts, dates and long numbers written inside queries and formulas are
' replaced by ***. Nothing in the database is modified.
'
' Use: Ctrl+G, type  ExportStructure  then Enter.

Private mOut As Object

Public Function ExportStructure(Optional ByVal silent As Boolean = False) As String
    Dim path As String, n As Long
    path = CurrentProject.path & "\structure_export.txt"
    Do While Len(Dir(path)) > 0          ' never overwrite an existing file
        n = n + 1
        path = CurrentProject.path & "\structure_export_" & n & ".txt"
    Loop
    Set mOut = CreateObject("Scripting.FileSystemObject").CreateTextFile(path, False, True)

    ExportTables
    ExportRelations
    ExportQueries
    ExportForms
    ExportNames "REPORTS", CurrentProject.AllReports
    ExportNames "MACROS", CurrentProject.AllMacros
    ExportNames "MODULES", CurrentProject.AllModules

    mOut.Close
    Set mOut = Nothing
    ExportStructure = path
    If Not silent Then MsgBox "Export finished:" & vbCrLf & path & vbCrLf & vbCrLf & _
        "Read the file before sharing it.", vbInformation
End Function

Private Sub W(ByVal s As String)
    mOut.WriteLine Replace(Replace(s, vbCr, " "), vbLf, " ")
End Sub

Private Sub ExportTables()
    Dim db As DAO.Database, t As DAO.TableDef, f As DAO.Field, i As DAO.Index, s As String
    Set db = CurrentDb
    W "=== TABLES"
    On Error Resume Next
    For Each t In db.TableDefs
        If Left$(t.Name, 4) <> "MSys" And Left$(t.Name, 1) <> "~" Then
            W ""
            W "TABLE " & t.Name & IIf(Len(t.Connect) > 0, "  (linked)", "")
            For Each f In t.Fields
                s = "  - " & f.Name & " : " & TypeName_(f)
                If f.Required Then s = s & ", required"
                If Len(f.DefaultValue) > 0 Then s = s & ", default=" & Mask(f.DefaultValue)
                If Len(f.ValidationRule) > 0 Then s = s & ", rule=" & Mask(f.ValidationRule)
                s = s & LookupInfo(f)
                W s
            Next
            For Each i In t.Indexes
                If i.Primary Or i.Unique Then W "  * " & IIf(i.Primary, "primary key", "unique") & ": " & FieldList(i)
            Next
        End If
    Next
End Sub

Private Function FieldList(ByVal i As DAO.Index) As String
    Dim f As Object, s As String
    For Each f In i.Fields
        s = s & IIf(Len(s) > 0, ", ", "") & f.Name
    Next
    FieldList = s
End Function

Private Function LookupInfo(ByVal f As DAO.Field) As String
    Dim src As String
    On Error Resume Next
    src = f.Properties("RowSource")
    If Err.Number = 0 And Len(src) > 0 Then LookupInfo = ", list=" & SafeSource(src)
End Function

Private Function TypeName_(ByVal f As DAO.Field) As String
    Select Case f.Type
        Case 1: TypeName_ = "Yes/No"
        Case 2: TypeName_ = "Byte"
        Case 3: TypeName_ = "Integer"
        Case 4: TypeName_ = IIf((f.Attributes And 16) <> 0, "AutoNumber", "Long")
        Case 5: TypeName_ = "Currency"
        Case 6: TypeName_ = "Single"
        Case 7: TypeName_ = "Double"
        Case 8: TypeName_ = "Date"
        Case 10: TypeName_ = "Text(" & f.Size & ")"
        Case 11: TypeName_ = "OLE object"
        Case 12: TypeName_ = "Memo"
        Case 15: TypeName_ = "GUID"
        Case 16: TypeName_ = "BigInt"
        Case 20: TypeName_ = "Decimal"
        Case 101: TypeName_ = "Attachment"
        Case 102 To 109: TypeName_ = "Multi-value(" & f.Type & ")"
        Case Else: TypeName_ = "Type " & f.Type
    End Select
End Function

Private Sub ExportRelations()
    Dim r As DAO.Relation, f As DAO.Field, s As String
    W "": W "=== RELATIONS"
    On Error Resume Next
    For Each r In CurrentDb.Relations
        If Left$(r.Table, 4) <> "MSys" Then
            s = ""
            For Each f In r.Fields
                s = s & "  " & r.Table & "." & f.Name & " -> " & r.ForeignTable & "." & f.ForeignName
            Next
            W s & IIf((r.Attributes And 2) <> 0, "  (not enforced)", "")
        End If
    Next
End Sub

Private Sub ExportQueries()
    Dim q As DAO.QueryDef
    W "": W "=== QUERIES"
    On Error Resume Next
    For Each q In CurrentDb.QueryDefs
        If Left$(q.Name, 1) <> "~" Then
            W ""
            W "QUERY " & q.Name
            If Len(q.Connect) > 0 Then W "  (pass-through, text not exported)" Else W "  " & Mask(q.sql)
        End If
    Next
End Sub

Private Sub ExportForms()
    Dim a As AccessObject
    W "": W "=== FORMS"
    For Each a In CurrentProject.AllForms
        W ""
        W "FORM " & a.Name
        If a.IsLoaded Then
            W "  ! skipped: this form was open. Close it and run again."
        Else
            ExportOneForm a.Name
        End If
    Next
End Sub

Private Sub ExportOneForm(ByVal nm As String)
    Dim f As Form, c As Control, s As String, v As String
    On Error Resume Next
    DoCmd.OpenForm nm, acDesign, , , , acHidden
    If Err.Number <> 0 Then
        W "  ! could not be read: error " & Err.Number
        Exit Sub
    End If
    Set f = Forms(nm)
    W "  title: " & f.Caption
    W "  source: " & SafeSource(f.RecordSource)
    W "  view: " & f.DefaultView & ", events: " & Events(f, "OnOpen OnLoad OnCurrent BeforeUpdate AfterUpdate OnClose")
    For Each c In f.Controls
        Err.Clear
        s = "  - [" & Kind(c.ControlType) & "] " & c.Name
        v = "": v = c.Properties("Caption")
        If Len(v) > 0 Then s = s & " | text: " & v
        v = "": v = c.Properties("ControlSource")
        If Len(v) > 0 Then s = s & " | field: " & IIf(Left$(v, 1) = "=", Mask(v), v)
        v = "": v = c.Properties("RowSource")
        If Len(v) > 0 Then s = s & " | list: " & SafeSource(v)
        v = "": v = c.Properties("SourceObject")
        If Len(v) > 0 Then s = s & " | subform: " & v & " (" & c.Properties("LinkMasterFields") & " / " & c.Properties("LinkChildFields") & ")"
        v = Events(c, "OnClick OnDblClick BeforeUpdate AfterUpdate OnChange")
        If Len(v) > 0 Then s = s & " | events: " & v
        W s
    Next
    If f.HasModule Then ExportProcedures f.Module
    Set c = Nothing: Set f = Nothing
    DoCmd.Close acForm, nm, acSaveNo
End Sub

Private Function Events(ByVal o As Object, ByVal names As String) As String
    Dim p As Variant, v As String, s As String
    On Error Resume Next
    For Each p In Split(names, " ")
        v = "": v = o.Properties(p)
        If Len(v) > 0 Then s = s & IIf(Len(s) > 0, ", ", "") & p & "=" & Mask(v)
    Next
    Events = s
End Function

Private Sub ExportProcedures(ByVal m As Object)
    Dim i As Long, t As String
    On Error Resume Next
    For i = 1 To m.CountOfLines
        t = Trim$(m.Lines(i, 1))
        If t Like "Private Sub *" Or t Like "Public Sub *" Or t Like "Sub *" Or _
           t Like "Private Function *" Or t Like "Public Function *" Or t Like "Function *" Then
            W "  code: " & Split(t, "(")(0)
        End If
    Next
End Sub

Private Function Kind(ByVal t As Long) As String
    Select Case t
        Case 100: Kind = "label"
        Case 101: Kind = "rectangle"
        Case 102: Kind = "line"
        Case 103: Kind = "image"
        Case 104: Kind = "button"
        Case 105: Kind = "option"
        Case 106: Kind = "checkbox"
        Case 107: Kind = "option group"
        Case 109: Kind = "textbox"
        Case 110: Kind = "listbox"
        Case 111: Kind = "combobox"
        Case 112: Kind = "subform"
        Case 122: Kind = "toggle"
        Case 123: Kind = "tab control"
        Case 124: Kind = "tab page"
        Case Else: Kind = "type " & t
    End Select
End Function

Private Sub ExportNames(ByVal title As String, ByVal col As Object)
    Dim a As Object
    W "": W "=== " & title
    For Each a In col
        W "  - " & a.Name
    Next
End Sub

' A typed-in list can hold people's names, so only SQL or an object name is kept.
Private Function SafeSource(ByVal s As String) As String
    If Len(s) = 0 Then Exit Function
    If UCase$(Left$(LTrim$(s), 6)) = "SELECT" Or UCase$(Left$(LTrim$(s), 10)) = "PARAMETERS" Then
        SafeSource = Mask(s)
    ElseIf IsObjectName(s) Then
        SafeSource = s
    Else
        SafeSource = "(typed list, " & (UBound(Split(s, ";")) + 1) & " values hidden)"
    End If
End Function

Private Function IsObjectName(ByVal s As String) As Boolean
    Dim t As DAO.TableDef, q As DAO.QueryDef, db As DAO.Database
    Set db = CurrentDb
    For Each t In db.TableDefs
        If StrComp(t.Name, s, vbTextCompare) = 0 Then IsObjectName = True: Exit Function
    Next
    For Each q In db.QueryDefs
        If StrComp(q.Name, s, vbTextCompare) = 0 Then IsObjectName = True: Exit Function
    Next
End Function

' Hides 'texts', "texts", #dates# and numbers of 5 digits or more.
' Names between [ ] are kept, including those with an apostrophe.
Private Function Mask(ByVal s As String) As String
    Dim i As Long, j As Long, ch As String, r As String, prev As String
    i = 1
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch = "[" Then
            j = InStr(i, s, "]")
            If j = 0 Then j = Len(s)
            r = r & Mid$(s, i, j - i + 1)
            i = j + 1
        ElseIf ch = "'" Or ch = """" Or ch = "#" Then
            j = InStr(i + 1, s, ch)
            If j = 0 Then j = Len(s)
            r = r & ch & "***" & ch
            i = j + 1
        ElseIf ch Like "#" Then
            j = i
            Do While j <= Len(s)
                If Not (Mid$(s, j, 1) Like "#") Then Exit Do
                j = j + 1
            Loop
            If i > 1 Then prev = Mid$(s, i - 1, 1) Else prev = " "
            If j - i >= 5 And Not (prev Like "[A-Za-z_]") Then r = r & "***" Else r = r & Mid$(s, i, j - i)
            i = j
        Else
            r = r & ch
            i = i + 1
        End If
    Loop
    Mask = r
End Function
