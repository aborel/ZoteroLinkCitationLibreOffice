' Unit tests for the pure-logic helpers in ZoteroCiteLinker.bas (JSON parsing,
' regex helpers, bookmark-name assembly). These do NOT touch a real document -
' no ReferenceMarks/Bookmarks/Hyperlinks are created - so they can run against
' any blank Writer document.
'
' This file is NOT part of the delivered macro. It's appended to a copy of
' ZoteroCiteLinker.bas at test time by run_unit_tests.py, because it calls
' several of that module's Private helpers directly and Basic only allows
' Private symbols to be called from within the same module.
'
' Results are written to a plain text file (see WriteResult below) rather than
' returned from SelfTest() - see README.md, "Why result files instead of
' return values?".

Sub SelfTest
    On Error Goto ErrHandler
    Dim sOut As String
    Dim ok As Boolean
    ok = True
    sOut = ""

    ' Test 1: CleanForBookmarkName
    If CleanForBookmarkName("Jiang, A. (2021)") <> "Jiang__A___2021_" Then
        ok = False : sOut = sOut & "FAIL CleanForBookmarkName basic" & Chr(10)
    End If
    If Left(CleanForBookmarkName("2021data"), 1) <> "_" Then
        ok = False : sOut = sOut & "FAIL CleanForBookmarkName leading digit" & Chr(10)
    End If

    ' Test 2: isSupportedStyle
    If Not isSupportedStyle("apa") Then ok = False : sOut = sOut & "FAIL isSupportedStyle apa" & Chr(10)
    If isSupportedStyle("made-up-style") Then ok = False : sOut = sOut & "FAIL isSupportedStyle should reject" & Chr(10)

    ' Test 3: RegexFindAll (used by JSON tokenizer)
    Dim aTok As Variant
    aTok = RegexFindAll("{""a"":1,""b"":""x""}", """(([^""\\]|\\.)*)""|[+\-]?(0|[1-9][0-9]*)(\.[0-9]*)?([eE][+\-]?[0-9]+)?|[A-Za-z0-9_]+|[^\s""']+?")
    If UBound(aTok) < 1 Then ok = False : sOut = sOut & "FAIL RegexFindAll tokenize (no matches)" & Chr(10)

    ' Test 4: RegexFindAllWithPos (used by URL/email linking)
    Dim aPos As Variant
    aPos = RegexFindAllWithPos("see https://example.com/x and http://a.b/c.", "https?://[^ \t]+")
    If UBound(aPos) <> 1 Then
        ok = False : sOut = sOut & "FAIL RegexFindAllWithPos count=" & (UBound(aPos)+1) & Chr(10)
    Else
        If aPos(0)(2) <> "https://example.com/x" Then
            ok = False : sOut = sOut & "FAIL RegexFindAllWithPos match0=[" & aPos(0)(2) & "]" & Chr(10)
        End If
    End If

    ' Test 5: RegexReplaceAll (HTML tag stripping)
    Dim sStripped As String
    sStripped = RemoveHtmlTags("A <i>Title</i> with <sub>sub</sub> text")
    If sStripped <> "A Title with sub text" Then
        ok = False : sOut = sOut & "FAIL RemoveHtmlTags -> [" & sStripped & "]" & Chr(10)
    End If

    ' Test 6: Full JSON parse of a realistic CSL_CITATION payload
    Dim sJson As String
    sJson = "ZOTERO_ITEM CSL_CITATION {""citationID"":""abc123"",""citationItems"":[{""id"":9323,""itemData"":{""id"":9323,""title"":""A deep learning approach"",""author"":[{""family"":""Jiang"",""given"":""X""}],""issued"":{""date-parts"":[[""2021""]]}}}],""schema"":""https://github.com/citation-style-language/schema/raw/master/csl-citation.json""}"
    Dim oJ As Object
    oJ = ParseCSLCitationJson(sJson)
    Dim sTitle As String, sAuthor As String, sYear As String, sId As String
    sTitle = DicGet(oJ, "CSL.citationItems(0).itemData.title")
    sAuthor = DicGet(oJ, "CSL.citationItems(0).itemData.author(0).family")
    sYear = DicGet(oJ, "CSL.citationItems(0).itemData.issued.date-parts(0)(0)")
    sId = DicGet(oJ, "CSL.citationItems(0).itemData.id")
    If sTitle <> "A deep learning approach" Then ok = False : sOut = sOut & "FAIL JSON title=[" & sTitle & "]" & Chr(10)
    If sAuthor <> "Jiang" Then ok = False : sOut = sOut & "FAIL JSON author=[" & sAuthor & "]" & Chr(10)
    If sYear <> "2021" Then ok = False : sOut = sOut & "FAIL JSON year=[" & sYear & "]" & Chr(10)
    If sId <> "9323" Then ok = False : sOut = sOut & "FAIL JSON id=[" & sId & "]" & Chr(10)

    ' Test 7: bookmark-name assembly end to end (mirrors main engine's naming logic)
    Dim authorForName As String, yearForName As String, titleSnippet As String, titleAnchor As String
    authorForName = CleanForBookmarkName(sAuthor)
    yearForName = CleanForBookmarkName(sYear)
    titleSnippet = CleanForBookmarkName(sTitle)
    If Len(authorForName) > 10 Then authorForName = Left(authorForName, 10)
    If Len(titleSnippet) > 10 Then titleSnippet = Left(titleSnippet, 10)
    titleAnchor = "Cite_id" & sId & "_" & titleSnippet & yearForName & "_" & authorForName
    If titleAnchor <> "Cite_id9323_A_deep_lea_2021_Jiang" Then
        ok = False : sOut = sOut & "FAIL titleAnchor=[" & titleAnchor & "]" & Chr(10)
    End If

    Dim sFinal As String
    If ok Then
        sFinal = "ALL PASS"
    Else
        sFinal = "FAILURES:" & Chr(10) & sOut
    End If
    Call WriteResult(sFinal)
    Exit Sub
ErrHandler:
    Call WriteResult("RUNTIME ERROR: " & Err & " - " & Error$ & " (line: " & Erl & ")")
End Sub

Private Sub WriteResult(s As String)
    Dim sPath As String
    Dim iFile As Integer
    sPath = Environ("TMPDIR")
    If sPath = "" Then sPath = Environ("TEMP")
    If sPath = "" Then sPath = "/tmp"
    sPath = sPath & "/zcl_unit_test_result.txt"
    iFile = FreeFile
    Open sPath For Output As #iFile
    Print #iFile, s
    Close #iFile
End Sub
