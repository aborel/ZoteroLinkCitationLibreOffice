' Driver for the "bibliography has no URLs" regression test. Not part of
' the delivered macro.
'
' Exercises ZCL_LinkBibliographyURLs against a bibliography entry that
' contains no URL at all - the ordinary, common case for most references,
' not an edge case. This is a synthetic test (doesn't need a real Zotero
' document): the bug was in RegexFindAllWithPos's "no matches found" path,
' independent of how the bibliography mark itself was produced.
'
' StarBasic rejects any explicit negative array bound outright (Dim/ReDim
' x(-1) raises error 9 "Index out of defined range", for any element type),
' so "Dim empty(-1) As Variant" - which looks like a reasonable empty-array
' idiom and would work in some other Basic dialects - crashed every time
' RegexFindAllWithPos found zero matches. See the BUGFIX comments in
' ZoteroCiteLinker.bas (RegexFindAllWithPos and the three citation-extraction
' functions) for the full explanation and the other three places this same
' pattern was silently broken.

Sub RunNoUrlBibliographyTest
    Dim sOut As String
    On Error Goto Handler

    Call ZCL_LinkBibliographyURLs()
    sOut = "NO_ERROR"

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
    sPath = sPath & "/zcl_no_url_bibliography_result.txt"
    iFile = FreeFile
    Open sPath For Output As #iFile
    Print #iFile, s
    Close #iFile
End Sub
