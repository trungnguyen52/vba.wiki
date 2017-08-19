Welcome to the vba wiki!

'Workbook Properties Segment
'This track creator, modifier, and time spent editing workbook
'by TN v.1 08/19/2017

'Sheet "Profectus" is required,preferably VeryHidden with the parameters in order as specified


Private Sub Workbook_AfterSave(ByVal Success As Boolean)

'Reset Session Start Timestamp
ActiveWorkbook.Worksheets("Profectus").Range("B9") = Now()

End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)

'Close Session and Include Session Time in Total
ActiveWorkbook.Worksheets("Profectus").Range("B10") = Now()

ActiveWorkbook.Worksheets("Profectus").Range("B7") = ActiveWorkbook.Worksheets("Profectus").Range("B10") - ActiveWorkbook.Worksheets("Profectus").Range("B9")

ActiveWorkbook.Worksheets("Profectus").Range("B8") = ActiveWorkbook.Worksheets("Profectus").Range("B7") + ActiveWorkbook.Worksheets("Profectus").Range("B8")

ActiveWorkbook.Worksheets("Profectus").Range("B5") = Environ("UserName")

ActiveWorkbook.Worksheets("Profectus").Range("B6") = Now

End Sub

Private Sub Workbook_Open()


'Check Workbook Stats and Initiate New Value
If IsEmpty(ActiveWorkbook.Worksheets("Profectus").Range("B4")) = True Then

        ActiveWorkbook.Worksheets("Profectus").Range("B4") = Now()

End If

If IsEmpty(ActiveWorkbook.Worksheets("Profectus").Range("B3")) = True Then

        ActiveWorkbook.Worksheets("Profectus").Range("B3") = Environ("UserName")

End If

ActiveWorkbook.Worksheets("Profectus").Range("B9") = Now()

End Sub


