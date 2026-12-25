Attribute VB_Name = "modFPAPackets"
Option Explicit

Public Sub ExportScenarioBoardPDFs(ByVal outFolder As String)
    Dim ws As Worksheet
    Dim cases As Variant
    Dim names As Variant
    Dim i As Long
    Dim pdfPath As String

    Set ws = ThisWorkbook.Worksheets("Board_Summary")
    cases = Array(1, 2, 3)
    names = Array("Base", "Upside", "Downside")

    If Right$(outFolder, 1) <> "\" Then
        outFolder = outFolder & "\"
    End If

    For i = LBound(cases) To UBound(cases)
        ws.Range("B3").Value = CLng(cases(i))
        Application.Calculate
        pdfPath = outFolder & "Northstar_FPA_" & _
            CStr(names(i)) & "_Board.pdf"
        ws.ExportAsFixedFormat Type:=0, _
            Filename:=pdfPath, Quality:=0, _
            IgnorePrintAreas:=False
    Next i
    ws.Range("B3").Value = 1
    Application.Calculate
End Sub

Public Sub ExportCleanBoardCopy(ByVal outPath As String)
    Dim wbNew As Workbook

    ThisWorkbook.Worksheets("Board_Summary").Copy
    Set wbNew = ActiveWorkbook
    With wbNew.ActiveSheet.UsedRange
        .Copy
        .PasteSpecial Paste:=-4163
    End With
    Application.CutCopyMode = False
    wbNew.SaveAs Filename:=outPath, FileFormat:=51
    wbNew.Close SaveChanges:=False
End Sub
