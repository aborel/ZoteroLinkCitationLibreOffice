' Driver for the real-sample regression test. Not part of the delivered macro.
'
' Unlike integration_driver.bas (which runs against a hand-built synthetic
' document), this runs the real linking engine against real_sample_grouped.odt - an
' actual document produced by Zotero 9.0.6 + LibreOffice 26.2 (style:
' angewandte-chemie, a grouped numeric citation "[3,4]" alongside two single-item citations "[1]" and "[2]"). This
' is the strongest test in this suite: a failure here means the macro is
' broken against real Zotero output, not just our simulation of it.

Sub RunRealSampleGroupedTest
    Dim sOut As String
    On Error Goto Handler

    Call ZoteroLinkCitation(False)

    Dim oBookmarks As Object, i As Long
    sOut = "bookmarkCount=" & ThisComponent.getBookmarks().getCount() & Chr(10)
    oBookmarks = ThisComponent.getBookmarks()
    For i = 0 To oBookmarks.getCount() - 1
        sOut = sOut & "BOOKMARK [" & oBookmarks.getByIndex(i).getName() & "]" & Chr(10)
    Next i

    Dim oParEnum As Object, oPar As Object, oPortEnum As Object, oPort As Object
    oParEnum = ThisComponent.getText().createEnumeration()
    Do While oParEnum.hasMoreElements()
        oPar = oParEnum.nextElement()
        If oPar.supportsService("com.sun.star.text.Paragraph") Then
            oPortEnum = oPar.createEnumeration()
            Do While oPortEnum.hasMoreElements()
                oPort = oPortEnum.nextElement()
                If oPort.HyperLinkURL <> "" Then
                    sOut = sOut & "PORTION [" & oPort.getString() & "] URL=[" & oPort.HyperLinkURL & "]" & Chr(10)
                End If
            Loop
        End If
    Loop

    GoTo Done
Handler:
    sOut = "ERROR: " & Err & " - " & Error$
Done:
    Call WriteResult(sOut)
End Sub

Private Sub WriteResult(s As String)
    Dim sPath As String
    Dim iFile As Integer
    sPath = Environ("TMPDIR")
    If sPath = "" Then sPath = Environ("TEMP")
    If sPath = "" Then sPath = "/tmp"
    sPath = sPath & "/zcl_real_sample_grouped_result.txt"
    iFile = FreeFile
    Open sPath For Output As #iFile
    Print #iFile, s
    Close #iFile
End Sub
