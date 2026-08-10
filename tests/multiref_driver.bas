' Driver for the multiRefCommaSep regression test. Not part of the delivered
' macro.
'
' Regression test for a real bug: ExtractAuthorYearCitations used to contain
' a stray line ("multiRefCommaSep = True") right after its Optional
' parameters that unconditionally overwrote whatever the caller passed,
' regardless of the actual argument - silently defeating the False case used
' by ExtractCitations' dispatch table for molecular-plant, chicago-author-
' date, and modern-language-association. Those styles never actually got
' their intended "don't split on commas within one citation" behavior.
'
' This test calls ExtractAuthorYearCitations directly (temporarily made
' Public in the combined source - see run_multiref_test.py) with the same
' synthetic citation text and both possible values of multiRefCommaSep,
' checking that the resulting citation counts genuinely differ. Before the
' fix, both calls would silently produce the multiRefCommaSep:=True count
' regardless of which was requested.

Sub TestMultiRefFix
    Dim sOut As String
    On Error Goto Handler

    Dim oText As Object, oFound As Object, oAnchor As Object
    oText = ThisComponent.getText()
    Dim sd As Object
    sd = ThisComponent.createSearchDescriptor()
    ' "2020a, b," is the key shape: a second comma arrives *after* a digit
    ' has already been seen (beginYear=True), which is exactly the condition
    ' that used to incorrectly trigger a comma-split even when the style
    ' requested none.
    sd.SearchString = "(Smith 2020a, b, Jones 2021)"
    oFound = ThisComponent.findFirst(sd)
    oAnchor = oText.createTextCursorByRange(oFound)

    ' The extraction algorithm only needs the character content to determine
    ' citation boundaries - a well-formed but empty citationItems array is
    ' fine, since the metadata (title/author/year) each split citation would
    ' carry isn't what this test is checking.
    Dim sMarkName As String
    sMarkName = "ZOTERO_ITEM CSL_CITATION {""citationItems"":[]}"

    Dim citsFalse() As CitationRec
    Call ExtractAuthorYearCitations(oAnchor, sMarkName, citsFalse, False, False)
    Dim countFalse As Long
    countFalse = UBound(citsFalse) - LBound(citsFalse) + 1

    Dim citsTrue() As CitationRec
    Call ExtractAuthorYearCitations(oAnchor, sMarkName, citsTrue, False, True)
    Dim countTrue As Long
    countTrue = UBound(citsTrue) - LBound(citsTrue) + 1

    sOut = "countFalse=" & countFalse & Chr(10) & "countTrue=" & countTrue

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
    sPath = sPath & "/zcl_multiref_result.txt"
    iFile = FreeFile
    Open sPath For Output As #iFile
    Print #iFile, s
    Close #iFile
End Sub
