Attribute VB_Name = "TableCsv"
Option Explicit

Public Sub ExportSelectedTableToCsv()
    Dim table As ListObject
    Dim destination As Variant
    Dim saveMode As Long

    On Error GoTo ExportFailed

    If TypeName(ActiveSheet) = "Worksheet" Then
        Set table = ActiveCell.ListObject
    End If
    If table Is Nothing Then
        MsgBox "Select a cell inside an Excel table first.", vbExclamation
        Exit Sub
    End If

    destination = Application.GetSaveAsFilename( _
        InitialFileName:=table.Name & ".csv", _
        FileFilter:="CSV Files (*.csv), *.csv")
    If VarType(destination) = vbBoolean Then Exit Sub
    If LCase$(Right$(CStr(destination), 4)) <> ".csv" Then
        destination = destination & ".csv"
    End If

    saveMode = 1 ' adSaveCreateNotExist
    If Len(Dir$(CStr(destination), vbReadOnly Or vbHidden Or vbSystem)) > 0 Then
        If MsgBox("Replace the existing CSV file?", _
                  vbYesNo Or vbQuestion Or vbDefaultButton2) <> vbYes Then Exit Sub
        saveMode = 2 ' adSaveCreateOverWrite
    End If

    WriteTableCsv table, CStr(destination), saveMode
    MsgBox "CSV saved:" & vbCrLf & destination, vbInformation
    Exit Sub

ExportFailed:
    MsgBox "CSV export failed:" & vbCrLf & Err.Description, vbExclamation
End Sub

Private Sub WriteTableCsv(ByVal table As ListObject, ByVal filePath As String, _
                          ByVal saveMode As Long)
    Dim stream As Object
    Dim body As Range
    Dim values As Variant
    Dim fields() As String
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim columnCount As Long

    ' The text stream writes UTF-8 with a BOM for Excel.
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open

    columnCount = table.ListColumns.Count
    ReDim fields(0 To columnCount - 1)
    For columnIndex = 1 To columnCount
        fields(columnIndex - 1) = CsvField(table.ListColumns(columnIndex).Name)
    Next columnIndex
    stream.WriteText Join(fields, ",") & vbCrLf

    Set body = table.DataBodyRange
    If Not body Is Nothing Then
        values = body.Value2
        If IsArray(values) Then
            For rowIndex = 1 To UBound(values, 1)
                For columnIndex = 1 To columnCount
                    fields(columnIndex - 1) = CsvField(values(rowIndex, columnIndex))
                Next columnIndex
                stream.WriteText Join(fields, ",") & vbCrLf
            Next rowIndex
        Else
            stream.WriteText CsvField(values) & vbCrLf
        End If
    End If

    stream.SaveToFile filePath, saveMode
    stream.Close
End Sub

Private Function CsvField(ByVal value As Variant) As String
    Dim field As String

    Select Case VarType(value)
        Case vbEmpty, vbNull
            field = ""
        Case vbBoolean
            If value Then
                field = "TRUE"
            Else
                field = "FALSE"
            End If
        Case vbDouble
            ' Value2 returns Excel numbers (including date serials) as Double.
            field = LTrim$(Str$(value))
        Case vbError
            Err.Raise vbObjectError + 1000, "TableCsv", _
                      "Correct the cell errors in the table before exporting."
        Case Else
            field = CStr(value)
    End Select

    If Len(field) = 0 Or InStr(field, ",") > 0 Or InStr(field, """") > 0 Or _
       InStr(field, vbCr) > 0 Or InStr(field, vbLf) > 0 Then
        field = """" & Replace(field, """", """""") & """"
    End If
    CsvField = field
End Function
