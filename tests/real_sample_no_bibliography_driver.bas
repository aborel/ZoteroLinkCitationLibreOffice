' Driver for the "no bibliography yet" error-path regression test. Not part
' of the delivered macro.
'
' Runs against real_sample_no_bibliography.odt - an actual Zotero-produced
' document that has citations inserted but no bibliography added yet
' (Zotero's own "bibliographyStyleHasBeenSet" preference is "0"). This is a
' completely normal, common state (someone drafting a paper who hasn't
' gotten to the bibliography step yet) and exercises FindBibliographyMark()
' returning Nothing - the exact path that exposed the Err.Raise bug (see
' ZoteroCiteLinker.bas's top-of-file notes and the note above GetZoteroPrefs
' for the full story). A failure here means either the macro crashes again
' on this case, or it silently creates bookmarks/links it shouldn't.

Sub RunNoBibliographyTest
    Dim sOut As String
    On Error Goto Handler

    Call ZoteroLinkCitation(False)

    ' No crash is the main thing being tested. Also confirm nothing was
    ' linked, since there was nothing valid to link against.
    sOut = "NO_ERROR" & Chr(10)
    sOut = sOut & "bookmarkCount=" & ThisComponent.getBookmarks().getCount() & Chr(10)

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
    sPath = sPath & "/zcl_no_bibliography_result.txt"
    iFile = FreeFile
    Open sPath For Output As #iFile
    Print #iFile, s
    Close #iFile
End Sub
