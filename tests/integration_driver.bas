' Integration-test driver for ZoteroCiteLinker.bas. Not part of the delivered
' macro - loaded alongside a copy of the real module by run_integration_tests.py
' and run against the synthetic document from build_synthetic_document.py.
'
' It calls the module's Private ZoteroLinkCitation engine directly (bypassing
' the public ZCL_LinkCitationAll wrapper, which would otherwise pop up an
' "is Zotero running?" warning and an InputBox - neither of which make sense
' to click through in an automated, headless test), then exercises bibliography
' URL/email linking and the unlink path, and reports everything it finds to a
' result file (see README.md, "Why result files instead of return values?").

Sub RunIntegrationTest
    Dim sOut As String
    On Error Goto Handler

    ' 1. Run the core linking engine (notify:=False - no dialogs)
    Call ZoteroLinkCitation(False)

    ' 2. Activate the URL and email address inside the bibliography entry
    Dim oBibMark As Object
    oBibMark = FindBibliographyMark()
    Call ConvertTextToHyperlinks(oBibMark.getAnchor())
    Call ConvertEmailsToHyperlinks(oBibMark.getAnchor())

    Dim afterLinkReport As String
    afterLinkReport = ReportState("AFTER_LINK")

    ' 3. Unlink just the citation (should leave the URL/email links alone)
    Call FuncZoteroUnlinkCitations()
    Dim afterUnlinkReport As String
    afterUnlinkReport = ReportState("AFTER_UNLINK")

    sOut = afterLinkReport & Chr(10) & afterUnlinkReport
    GoTo Done

Handler:
    sOut = "ERROR: " & Err & " - " & Error$

Done:
    Call WriteResult(sOut)
End Sub

' Snapshots bookmark + hyperlink state into a labelled block of text.
Private Function ReportState(sLabel As String) As String
    Dim sOut As String
    Dim oBookmarks As Object, i As Long
    Dim citeBookmarkFound As Boolean, citeBookmarkName As String

    sOut = "=== " & sLabel & " ===" & Chr(10)

    oBookmarks = ThisComponent.getBookmarks()
    citeBookmarkFound = False
    For i = 0 To oBookmarks.getCount() - 1
        Dim nm As String
        nm = oBookmarks.getByIndex(i).getName()
        If Left(nm, 8) = "Cite_id9" Then
            citeBookmarkFound = True
            citeBookmarkName = nm
        End If
    Next i
    sOut = sOut & "citeBookmarkFound=" & citeBookmarkFound & " (" & citeBookmarkName & ")" & Chr(10)

    Dim oParEnum As Object, oPar As Object, oPortEnum As Object, oPort As Object
    Dim citeLinkOk As Boolean, urlLinkOk As Boolean, mailLinkOk As Boolean
    oParEnum = ThisComponent.getText().createEnumeration()
    Do While oParEnum.hasMoreElements()
        oPar = oParEnum.nextElement()
        If oPar.supportsService("com.sun.star.text.Paragraph") Then
            oPortEnum = oPar.createEnumeration()
            Do While oPortEnum.hasMoreElements()
                oPort = oPortEnum.nextElement()
                If oPort.HyperLinkURL <> "" Then
                    sOut = sOut & "  PORTION [" & oPort.getString() & "] URL=[" & oPort.HyperLinkURL & "]" & Chr(10)
                    If InStr(1, oPort.HyperLinkURL, "Cite_id9", 1) > 0 Then citeLinkOk = True
                    If InStr(1, oPort.HyperLinkURL, "https://example.com", 1) > 0 Then urlLinkOk = True
                    If InStr(1, oPort.HyperLinkURL, "mailto:jiang@example.com", 1) > 0 Then mailLinkOk = True
                End If
            Loop
        End If
    Loop
    sOut = sOut & "citeLinkOk=" & citeLinkOk & " urlLinkOk=" & urlLinkOk & " mailLinkOk=" & mailLinkOk

    ReportState = sOut
End Function

Private Sub WriteResult(s As String)
    Dim sPath As String
    Dim iFile As Integer
    sPath = Environ("TMPDIR")
    If sPath = "" Then sPath = Environ("TEMP")
    If sPath = "" Then sPath = "/tmp"
    sPath = sPath & "/zcl_integration_test_result.txt"
    iFile = FreeFile
    Open sPath For Output As #iFile
    Print #iFile, s
    Close #iFile
End Sub
