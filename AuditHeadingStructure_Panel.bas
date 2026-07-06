Option Explicit

Sub AuditHeadingStructure()
    ' Heading Structure Auditor - panel version
    ' Populates the modeless frmAuditPanel with findings instead of
    ' writing a separate report document. Double-click a row in the
    ' panel to jump straight to that spot in the document.
    '
    ' Requires frmAuditPanel to already exist in this project
    ' (see frmAuditPanel_CodeBehind.txt for setup).

    Dim srcDoc As Document
    Dim para As Paragraph
    Dim lastHeadingLevel As Integer
    Dim currentLevel As Integer
    Dim paraText As String
    Dim pageNum As Long
    Dim headingCount As Long, skipCount As Long, emptyCount As Long, fakeCount As Long
    Dim normalStyleSize As Single
    Dim isFakeHeading As Boolean

    Set srcDoc = ActiveDocument

    On Error Resume Next
    normalStyleSize = srcDoc.Styles(wdStyleNormal).Font.Size
    On Error GoTo 0
    If normalStyleSize = 0 Then normalStyleSize = 11

    frmAuditPanel.ClearFindings
    Set frmAuditPanel.SourceDoc = srcDoc

    lastHeadingLevel = 0
    headingCount = 0: skipCount = 0: emptyCount = 0: fakeCount = 0

    For Each para In srcDoc.Paragraphs
        currentLevel = para.OutlineLevel
        paraText = Trim(para.Range.Text)
        paraText = Replace(paraText, vbCr, "")
        paraText = Replace(paraText, Chr(7), "")

        If currentLevel >= 1 And currentLevel <= 9 Then
            headingCount = headingCount + 1
            pageNum = para.Range.Information(wdActiveEndPageNumber)

            If Len(paraText) = 0 Then
                emptyCount = emptyCount + 1
                frmAuditPanel.AddFinding "Empty H" & currentLevel, "p" & pageNum, _
                    "[no text]", para.Range.Start
            End If

            If lastHeadingLevel > 0 And currentLevel > lastHeadingLevel + 1 Then
                skipCount = skipCount + 1
                frmAuditPanel.AddFinding "Skip H" & lastHeadingLevel & "->H" & currentLevel, _
                    "p" & pageNum, Left(paraText, 60), para.Range.Start
            End If

            lastHeadingLevel = currentLevel

        ElseIf currentLevel = wdOutlineLevelBodyText Then
            isFakeHeading = False
            If Len(paraText) > 0 And Len(paraText) <= 100 Then
                If para.Range.Font.Bold = True And para.Range.Font.Size > normalStyleSize Then
                    isFakeHeading = True
                ElseIf para.Range.Font.Bold = True And para.Range.Font.Underline <> wdUnderlineNone Then
                    isFakeHeading = True
                End If
            End If

            If isFakeHeading Then
                fakeCount = fakeCount + 1
                pageNum = para.Range.Information(wdActiveEndPageNumber)
                frmAuditPanel.AddFinding "Possible heading", "p" & pageNum, _
                    Left(paraText, 60), para.Range.Start
            End If
        End If
    Next para

    frmAuditPanel.SetTitle headingCount & " headings | " & skipCount & " skips | " & _
        emptyCount & " empty | " & fakeCount & " unstyled"

    ' Dock the panel along the right edge of the Word window
    frmAuditPanel.StartUpPosition = 0
    frmAuditPanel.Top = Application.Top
    frmAuditPanel.Left = Application.Left + Application.Width - frmAuditPanel.Width
    frmAuditPanel.Height = Application.Height

    frmAuditPanel.Show vbModeless

End Sub
