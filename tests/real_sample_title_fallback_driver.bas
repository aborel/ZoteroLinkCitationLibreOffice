' Driver for the title-fallback regression test. Not part of the delivered
' macro.
'
' Runs against real_sample_title_fallback.odt - an actual Zotero-produced
' document (style: angewandte-chemie) where one bibliography entry (an
' arXiv preprint) omits the article title entirely, showing only
' author/year/DOI. This exercises FindParagraphInRange's author-name
' fallback search in ZoteroLinkCitation - the title-based search is
' *expected* to fail for that entry, and the fallback is what's supposed to
' find it instead. None of the other real-sample tests in this suite have a
' bibliography entry without a title, so this is the only one covering that
' path with real Zotero output.
'
' Also incidentally covers a substantially messier CSL_CITATION payload than
' the other samples: one citationItem's "abstract" field contains LaTeX
' source (backslash escapes, "$...$" math mode, and literal "{"/"}"
' characters embedded inside the JSON string value) - confirming the JSON
' tokenizer's quoted-string matching isn't thrown off by brace characters
' that are part of a string's content rather than JSON structure.

Sub RunTitleFallbackTest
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
    sPath = sPath & "/zcl_title_fallback_result.txt"
    iFile = FreeFile
    Open sPath For Output As #iFile
    Print #iFile, s
    Close #iFile
End Sub
