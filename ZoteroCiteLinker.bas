' An LibreOffice Basic macro that links Zotero citations to their bibliography.
' Ported from the ZoteroCiteLinker Word VBA macro (Serdar Berat AYDIN, s.b.a@msn.com),
' itself based on the ZoteroLinkCitation code by 'altairwei' and '8gengen8'.
'
' ==================================================================================
' PORTING NOTES (read before use)
' ==================================================================================
' Word and LibreOffice Writer store Zotero citations completely differently:
'   - Word:        Field objects. Hidden "field code" (ADDIN ZOTERO_ITEM CSL_CITATION
'                   {json}) + a separate "field result" (the rendered text).
'   - LibreOffice:  ReferenceMark objects (when "Store citations as: ReferenceMark"
'                   is selected in the Zotero LO plugin, which is the default and
'                   recommended setting). The JSON payload lives INSIDE THE MARK NAME
'                   itself (e.g. "ZOTERO_ITEM CSL_CITATION {json} <random-suffix>"),
'                   and the mark's anchor *is* the rendered citation text (no
'                   separate code/result). CONFIRMED against a real Zotero-produced
'                   .odt: the bibliography itself is NOT a ReferenceMark at all - it's
'                   a named TextSection ("ZOTERO_BIBL {...} CSL_BIBLIOGRAPHY
'                   <random-suffix>"), a different UNO service reached through
'                   getTextSections() rather than getReferenceMarks(). Both implement
'                   XTextContent, so .getAnchor() and everything downstream behaves
'                   the same either way - FindBibliographyMark() checks TextSections
'                   first, then falls back to ReferenceMarks defensively.
'
' This module re-implements the same algorithm on top of that model:
'   - Word Fields collection            -> ThisComponent.getReferenceMarks() /
'                                          ThisComponent.getTextSections() (bibliography)
'   - field.code / field.result         -> mark.getName() / mark.getAnchor()
'   - Document.Bookmarks.Add            -> com.sun.star.text.Bookmark text content
'                                          (requires bAbsorb:=True to actually wrap the
'                                          target range - bAbsorb:=False silently drops
'                                          the selection and inserts a zero-width mark)
'   - Document.Hyperlinks.Add           -> HyperLinkURL character property on a cursor
'   - Range.Find                        -> manual paragraph-by-paragraph text search
'   - Range character-offset scanning   -> a "char walker" built from a TextCursor
'                                          using goRight(1, True) / collapseToEnd()
'   - VBScript.RegExp                   -> com.sun.star.util.TextSearch (regex engine)
'   - WMI "is zotero.exe running" check -> best-effort process check via Shell();
'                                          NOT guaranteed on every OS/sandbox - if it
'                                          can't tell, it lets you continue rather
'                                          than blocking you.
'
' CONFIRMED against a real Zotero-produced .odt (Zotero 9.0.6, LibreOffice 26.2,
' style "angewandte-chemie", two single-item numeric citations):
'   - Bibliography mark name: "ZOTERO_BIBL {"uncited":[],"omitted":[],"custom":[]}
'     CSL_BIBLIOGRAPHY <random-suffix>", stored as a TextSection (see above).
'   - Citation mark name: "ZOTERO_ITEM CSL_CITATION {json} <random-suffix>" - a random
'     alphanumeric suffix is appended after the JSON's closing brace to keep mark names
'     document-unique. This needs no special handling: the JSON parser's own recursive
'     brace-matching naturally stops at the JSON's real closing "}" and ignores
'     whatever trailing text follows.
'   - The ZOTERO_PREF_* document properties are split across multiple numbered
'     properties (ZOTERO_PREF_1, ZOTERO_PREF_2, ...) when the data is long, confirming
'     ExtractZoteroPrefData's sort-and-concatenate approach is necessary, not optional.
'   - The "fieldType" preference value is "ReferenceMark" (singular) - an earlier
'     version of this module checked for "ReferenceMarks" (plural) and would have
'     rejected every real document. Fixed.
' Style ID "angewandte-chemie" was added to the supported-styles list based on this
' sample (bracketed superscript numeric citations, e.g. "[1]" - same extraction as
' ieee/bmc-medicine). Only this one style and single-item numeric citations have been
' confirmed against real Zotero output; multi-item/grouped citations and other
' citation styles are still only validated against synthetic test data (see
' /tests/README.md).
'
' CONFIRMED, additionally, against a second real Zotero-produced .odt containing a
' grouped/multi-item numeric citation ("[3,4]", one ReferenceMark whose JSON holds two
' citationItems, style still angewandte-chemie): ExtractSerialNumberCitations correctly
' splits the group into two separate bookmarks/hyperlinks, one per underlying item. Note
' the resulting hyperlink spans only the digit itself ("3", "4"), not the surrounding
' brackets/comma - this matches the original VBA algorithm's own semantics (shared
' punctuation between grouped citations is intentionally left unlinked, since it has no
' single unambiguous target), not a porting gap. This sample also had a bibliography
' entry (300+ authors) containing an embedded <text:soft-page-break/> control character
' in the middle of the paragraph, confirming FindParagraphInRange's paragraph text
' concatenation isn't disrupted by it.
'
' EXPECTED VISIBLE RESULT (read this if a run "did nothing"): linking a citation
' does NOT change its color or add underline - AddInternalHyperlink explicitly sets
' CharUnderline to NONE and only applies a character style if one was set via
' ZCL_SetCitationStyle (off by default). This matches the original Word macro's
' behaviour: citation text keeps its exact original appearance and becomes clickable,
' but nothing about how it LOOKS changes. A fully successful run is genuinely
' invisible at a glance. To confirm linking worked: Ctrl+click a citation (jumps to
' its bibliography entry), check Insert > Bookmark for new "Cite_id..." entries, or
' run "Change Citation Color" to make every linked citation visibly stand out.
'
' STILL UNVERIFIED:
'   1. LibreOffice has no equivalent to Word's Hyperlink "ScreenTip" for a plain
'      HyperLinkURL character property, so the tooltip-on-hover behaviour is lost;
'      Writer will just show the target instead.
'   2. Long ReferenceMark names: Word bookmarks are capped at 40 characters (hence
'      the truncation logic in the original); LibreOffice bookmark names are not
'      capped the same way, but the same truncation is kept for consistency and to
'      keep names readable.
'   3. Author-year styles (ExtractAuthorYearCitations - apa, chicago-author-date,
'      elsevier-harvard, etc.) and citation styles other than angewandte-chemie have
'      still not been tested against real Zotero output, only synthetic data. Grouped
'      numeric citations are now confirmed (see above); grouped author-year citations
'      (e.g. "(Smith, 2020; Jones, 2021)") are not. A real bug was found and fixed in
'      this exact area since the above was last confirmed: ExtractAuthorYearCitations
'      had a stray line unconditionally forcing multiRefCommaSep to True, silently
'      discarding the False value the dispatch table passes for molecular-plant,
'      chicago-author-date, and modern-language-association - those styles never
'      actually got their intended "don't split on commas within one citation"
'      behaviour. Fixed and covered by a synthetic regression test (see
'      /tests/run_multiref_test.py), but - per the rest of this note - still not
'      confirmed against a real document using any of those three styles.
'   4. SetZoteroCitationColor/SetZoteroCitationStyle used to only reliably reach the
'      FIRST citation in a grouped/multi-item ReferenceMark (e.g. "[3,4]") - a bug
'      in GetCitationCursors, which built one cursor per ReferenceMark's full anchor
'      rather than per actual hyperlinked sub-portion. Setting CharColor on a cursor
'      spanning a grouped mark's mixed-hyperlink range reported the requested color
'      back correctly when re-read from that SAME cursor, but the real, rendered
'      color of the individually-hyperlinked sub-portions never changed. Fixed by
'      walking hyperlinked text portions directly instead (see GetCitationCursors'
'      own comment for the full story) and covered by
'      /tests/run_grouped_color_test.py.
' Please test further against real Zotero-linked .odt files (especially with
' author-year citation styles) and report back anything that doesn't match so the
' relevant section can be adjusted.
' ==================================================================================

Option Explicit

' Marker substrings used to identify Zotero's ReferenceMarks (see note 1 above).
Const ZOTERO_ITEM_MARKER As String = "ZOTERO_ITEM"
Const ZOTERO_CITATION_MARKER As String = "CSL_CITATION"
Const ZOTERO_BIBL_MARKER As String = "ZOTERO_BIBL"

' Holds one parsed citation (equivalent of the VBA "Citation" Type).
' RangeStart/RangeEnd are UNO TextRange snapshots (equivalent of Start/End Longs).
Type CitationRec
    RangeStart As Object
    RangeEnd As Object
    BibTitle As String
    BibId As String
    BibAuthor As String
    BibYear As String
End Type

Public gUserTextStyle As String

'-------------------------------------------------------------------
' SMALL UNO HELPERS
'-------------------------------------------------------------------

Private Function GetDoc() As Object
    GetDoc = ThisComponent
End Function

Private Function GetText() As Object
    GetText = ThisComponent.getText()
End Function

'-------------------------------------------------------------------
' REGEX HELPERS (replace VBScript.RegExp; uses com.sun.star.util.TextSearch)
'-------------------------------------------------------------------

' Returns a configured TextSearch service for the given regex pattern.
Private Function MakeTextSearch(sPattern As String, Optional bCaseSensitive As Variant) As Object
    Dim oSearch As Object
    Dim oOptions As New com.sun.star.util.SearchOptions
    Dim bCS As Boolean
    If IsMissing(bCaseSensitive) Then
        bCS = False
    Else
        bCS = bCaseSensitive
    End If
    oOptions.algorithmType = com.sun.star.util.SearchAlgorithms.REGEXP
    oOptions.searchString = sPattern
    If bCS Then
        oOptions.transliterateFlags = 0
    Else
        oOptions.transliterateFlags = com.sun.star.i18n.TransliterationModules.IGNORE_CASE
    End If
    oSearch = createUnoService("com.sun.star.util.TextSearch")
    oSearch.setOptions(oOptions)
    MakeTextSearch = oSearch
End Function

' Finds every match of sPattern in sText. Returns a 1-based array of match strings
' (equivalent of the VBA RExtract helper, called with bGroup1Bias:=True by
' Tokenize - meaning for a matched quoted JSON string, the surrounding quotes
' are stripped by using capture group 1's text instead of the whole match).
' Runs a regex search across sText and returns an array of match-boundary
' rows: Array(matchStart, matchEnd, group1Start, group1End) per match
' (0-based offsets; group1Start/End are -1 if that capture group didn't
' participate in the match). Factored out of RegexFindAll and
' RegexFindAllWithPos below, which used to each duplicate this entire
' searchForward loop - including its trickiest part, the zero-length-match
' guard - differing only in what shape of result they built per match.
Private Function FindAllMatchBounds(sText As String, sPattern As String) As Variant
    Dim oSearch As Object
    Dim oResult As Object
    Dim startPos As Long, endPos As Long
    Dim results() As Variant
    Dim c As Long

    oSearch = MakeTextSearch(sPattern)
    c = -1
    ReDim results(0)
    startPos = 0
    endPos = Len(sText)

    Do While startPos <= endPos
        oResult = oSearch.searchForward(sText, startPos, endPos)
        If oResult.subRegExpressions = 0 Then Exit Do
        Dim mStart As Long, mEnd As Long
        mStart = oResult.startOffset(0)
        mEnd = oResult.endOffset(0)
        If mEnd <= mStart Then Exit Do ' avoid infinite loop on zero-length match

        Dim gStart As Long, gEnd As Long
        gStart = -1
        gEnd = -1
        If oResult.subRegExpressions > 1 Then
            gStart = oResult.startOffset(1)
            gEnd = oResult.endOffset(1)
        End If

        c = c + 1
        ReDim Preserve results(c)
        results(c) = Array(CLng(mStart), CLng(mEnd), CLng(gStart), CLng(gEnd))

        startPos = mEnd
    Loop

    If c = -1 Then
        Dim noMatches() As Variant
        ReDim noMatches()
        FindAllMatchBounds = noMatches
    Else
        FindAllMatchBounds = results
    End If
End Function

' Finds every match of sPattern in sText. Returns a 1-based array of match strings
' (equivalent of the VBA RExtract helper, called with bGroup1Bias:=True by
' Tokenize - meaning for a matched quoted JSON string, the surrounding quotes
' are stripped by using capture group 1's text instead of the whole match).
Private Function RegexFindAll(sText As String, sPattern As String) As Variant
    Dim bounds As Variant, i As Long
    Dim results() As String
    Dim c As Long

    bounds = FindAllMatchBounds(sText, sPattern)
    c = 0
    ReDim results(1 To 1)

    For i = LBound(bounds) To UBound(bounds)
        Dim mStart As Long, mEnd As Long, gStart As Long, gEnd As Long
        mStart = bounds(i)(0)
        mEnd = bounds(i)(1)
        gStart = bounds(i)(2)
        gEnd = bounds(i)(3)

        ' bGroup1Bias: if capture group 1 (the de-quoted string content)
        ' participated in this match, use its text instead of the raw match
        ' (which still has the surrounding quotes).
        Dim sVal As String
        sVal = Mid(sText, mStart + 1, mEnd - mStart)
        If gStart >= 0 And gEnd >= gStart Then
            sVal = Mid(sText, gStart + 1, gEnd - gStart)
        End If

        c = c + 1
        ReDim Preserve results(1 To c)
        results(c) = sVal
    Next i

    If c = 0 Then results(1) = ""
    RegexFindAll = results
End Function

' Returns match positions too (start offset, 0-based, and length) - needed when we
' must turn a match back into a document TextRange (URL/email auto-linking).
' Returns an array of arrays: (startOffset, length, matchedText) per row.
Private Function RegexFindAllWithPos(sText As String, sPattern As String) As Variant
    Dim bounds As Variant, i As Long
    Dim results() As Variant
    Dim c As Long

    bounds = FindAllMatchBounds(sText, sPattern)
    c = -1
    ReDim results(0)

    For i = LBound(bounds) To UBound(bounds)
        Dim mStart As Long, mEnd As Long
        mStart = bounds(i)(0)
        mEnd = bounds(i)(1)

        c = c + 1
        ReDim Preserve results(c)
        results(c) = Array(CLng(mStart), CLng(mEnd - mStart), Mid(sText, mStart + 1, mEnd - mStart))
    Next i

    If c = -1 Then
        ' BUGFIX: StarBasic rejects ANY explicit negative array bound outright -
        ' Dim/ReDim x(-1) always raises error 9 "Index out of defined range",
        ' regardless of type (confirmed for both Variant and UDT arrays). This is
        ' what ZCL_LinkBibliographyURLs was hitting whenever a bibliography had no
        ' URLs to find (the normal, common case, not an edge case) - the "no
        ' matches" path itself was the crash. An unsized declaration reset via
        ' ReDim with no bound at all is the correct way to get a genuine
        ' zero-length array in StarBasic.
        Dim noMatches() As Variant
        ReDim noMatches()
        RegexFindAllWithPos = noMatches
    Else
        RegexFindAllWithPos = results
    End If
End Function

' Regex-based replace-all (used for stripping HTML tags).
Private Function RegexReplaceAll(sText As String, sPattern As String, sReplacement As String) As String
    Dim oSearch As Object
    Dim oResult As Object
    Dim startPos As Long, endPos As Long
    Dim sOut As String
    Dim lastEnd As Long

    oSearch = MakeTextSearch(sPattern)
    startPos = 0
    endPos = Len(sText)
    lastEnd = 0
    sOut = ""

    Do While startPos <= endPos
        oResult = oSearch.searchForward(sText, startPos, endPos)
        If oResult.subRegExpressions = 0 Then Exit Do
        Dim mStart As Long, mEnd As Long
        mStart = oResult.startOffset(0)
        mEnd = oResult.endOffset(0)
        If mEnd <= mStart Then Exit Do

        sOut = sOut & Mid(sText, lastEnd + 1, mStart - lastEnd) & sReplacement
        lastEnd = mEnd
        startPos = mEnd
    Loop

    sOut = sOut & Mid(sText, lastEnd + 1)
    RegexReplaceAll = sOut
End Function

'-------------------------------------------------------------------
' VBA JSON PARSER
' Ported almost verbatim from the original (pure string/array logic, no COM
' dependency), except Tokenize/RExtract now go through RegexFindAll above.
'-------------------------------------------------------------------

Private p As Long
Private token As Variant
Private dic As Object

Private Function ParseJSON(sJson As String, Optional sKey As String) As Object
    If sKey = "" Then sKey = "obj"
    p = 1
    token = Tokenize(sJson)
    dic = New Collection
    If UBound(token) >= p Then
        If token(p) = "{" Then
            ParseObj sKey
        Else
            ParseArr sKey
        End If
    End If
    Set ParseJSON = dic
End Function

' Collection has no "key exists?" or "get by key" without raising an error, so use
' small helpers around it to emulate the VBA Scripting.Dictionary behaviour used
' throughout (Add key/value, lookup by key, existence check).
Private Sub DicAdd(oDic As Object, sKey As String, vVal As Variant)
    On Error Resume Next
    oDic.Remove(sKey)
    On Error GoTo 0
    oDic.Add(vVal, sKey)
End Sub

Private Function DicGet(oDic As Object, sKey As String) As String
    On Error Resume Next
    DicGet = oDic.Item(sKey)
    If Err <> 0 Then DicGet = ""
    On Error GoTo 0
End Function

Private Sub ParseObj(sKey As String)
    Do
        p = p + 1
        If p > UBound(token) Then Exit Do
        Select Case token(p)
            Case "]"
            Case "["
                ParseArr sKey
            Case "{"
                If p + 1 <= UBound(token) Then
                    If token(p + 1) = "}" Then
                        p = p + 1
                        DicAdd dic, sKey, "null"
                    Else
                        ParseObj sKey
                    End If
                End If
            Case "}"
                sKey = ReducePath(sKey)
                Exit Do
            Case ":"
                sKey = sKey & "." & token(p - 1)
            Case ","
                sKey = ReducePath(sKey)
            Case Else
                If p + 1 <= UBound(token) Then
                    If token(p + 1) <> ":" Then DicAdd dic, sKey, token(p)
                Else
                    DicAdd dic, sKey, token(p)
                End If
        End Select
    Loop
End Sub

Private Sub ParseArr(sKey As String)
    Dim e As Long
    Do
        p = p + 1
        If p > UBound(token) Then Exit Do
        Select Case token(p)
            Case "}"
            Case "{"
                ParseObj sKey & ArrayID(e)
            Case "["
                ParseArr sKey & ArrayID(e)
            Case "]"
                Exit Do
            Case ":"
                sKey = sKey & ArrayID(e)
            Case ","
                e = e + 1
            Case Else
                DicAdd dic, sKey & ArrayID(e), token(p)
        End Select
    Loop
End Sub

Private Function Tokenize(sJson As String) As Variant
    Const sPattern As String = """(([^""\\]|\\.)*)""|[+\-]?(0|[1-9][0-9]*)(\.[0-9]*)?([eE][+\-]?[0-9]+)?|[A-Za-z0-9_]+|[^\s""']+?"
    Tokenize = RegexFindAll(sJson, sPattern)
End Function

Private Function ArrayID(e As Long) As String
    ArrayID = "(" & e & ")"
End Function

' StarBasic has no built-in InStrRev (that's a VBA/VB6-only function) - small
' reverse-search replacement, sufficient for the single-character use here.
Private Function LastIndexOf(sText As String, sChar As String) As Long
    Dim i As Long
    For i = Len(sText) To 1 Step -1
        If Mid(sText, i, 1) = sChar Then
            LastIndexOf = i
            Exit Function
        End If
    Next i
    LastIndexOf = 0
End Function

Private Function ReducePath(sKey As String) As String
    If InStr(sKey, ".") > 0 Then
        ReducePath = Left(sKey, LastIndexOf(sKey, ".") - 1)
    Else
        ReducePath = sKey
    End If
End Function

'-------------------------------------------------------------------
' ZOTERO LINKER UTILITIES
'-------------------------------------------------------------------

' Best-effort check that Zotero appears to be running. Word used WMI (Windows-only);
' LibreOffice is cross-platform, so this shells out to a per-OS process listing.
' If the check itself fails (unsupported OS / sandboxed environment), it assumes
' Zotero IS running rather than blocking the user - see PORTING NOTES.
Private Function IsZoteroRunning() As Boolean
    Dim sCmd As String
    Dim sTmp As String
    Dim iFile As Integer
    Dim sLine As String
    Dim bFound As Boolean

    On Error GoTo Fallback
    bFound = False
    sTmp = Environ("TMPDIR")
    If sTmp = "" Then sTmp = "/tmp"
    sTmp = sTmp & "/zclinker_ps_" & Format(Now, "hhmmssnn") & ".txt"

    If GetGUIType() = 1 Then
        ' Windows
        sCmd = "tasklist /FI ""IMAGENAME eq zotero.exe"" > """ & sTmp & """"
    Else
        ' Linux / macOS
        sCmd = "ps -A -o comm= > """ & sTmp & """"
    End If

    Shell("/bin/sh -c """ & sCmd & """", 1, "", True)
    Wait 300

    iFile = FreeFile
    Open sTmp For Input As #iFile
    Do While Not EOF(iFile)
        Line Input #iFile, sLine
        If InStr(1, sLine, "zotero", 1) > 0 Then
            bFound = True
        End If
    Loop
    Close #iFile
    Kill sTmp

    IsZoteroRunning = bFound
    Exit Function

Fallback:
    ' Could not determine - don't block the user over a detection failure.
    IsZoteroRunning = True
End Function

' Sanitizes a string to be a valid bookmark name (letters/digits/underscore only).
Private Function CleanForBookmarkName(ByVal s As String) As String
    Dim i As Long, ch As String, sOut As String
    sOut = ""
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Or ch = "_" Then
            sOut = sOut & ch
        Else
            sOut = sOut & "_"
        End If
    Next i
    If Len(sOut) > 0 Then
        If sOut Like "[0-9]*" Then sOut = "_" & sOut
    End If
    CleanForBookmarkName = sOut
End Function

' In-place QuickSort of a 1D string array (ported as-is).
Private Sub QuickSort(arr As Variant, inLow As Long, inHigh As Long)
    Dim pivot As String, tmpSwap As Variant
    Dim low As Long, high As Long

    low = inLow
    high = inHigh
    pivot = arr((low + high) \ 2)

    Do While (low <= high)
        Do While (arr(low) < pivot And low < inHigh)
            low = low + 1
        Loop
        Do While (pivot < arr(high) And high > inLow)
            high = high - 1
        Loop
        If (low <= high) Then
            tmpSwap = arr(low)
            arr(low) = arr(high)
            arr(high) = tmpSwap
            low = low + 1
            high = high - 1
        End If
    Loop

    If (inLow < high) Then QuickSort(arr, inLow, high)
    If (low < inHigh) Then QuickSort(arr, low, inHigh)
End Sub

' Concatenates all "ZOTERO_PREF*" user-defined document properties, sorted by name.
Private Function ExtractZoteroPrefData() As String
    Dim oProps As Object, oInfo As Object, oProp As Object
    Dim aNames() As String
    Dim n As Long, i As Long
    Dim sOut As String
    Dim oUD As Object

    oUD = GetDoc().getDocumentProperties().UserDefinedProperties
    oInfo = oUD.getPropertySetInfo()
    Dim aAllProps() As Object
    aAllProps = oInfo.getProperties()

    n = -1
    ReDim aNames(UBound(aAllProps))
    For i = 0 To UBound(aAllProps)
        If Left(aAllProps(i).Name, 11) = "ZOTERO_PREF" Then
            n = n + 1
            aNames(n) = aAllProps(i).Name
        End If
    Next i

    If n = -1 Then
        ExtractZoteroPrefData = ""
        Exit Function
    End If

    ReDim Preserve aNames(n)
    If n > 0 Then QuickSort(aNames, 0, n)

    sOut = ""
    For i = 0 To n
        sOut = sOut & oUD.getPropertyValue(aNames(i))
    Next i
    ExtractZoteroPrefData = sOut
End Function

' Parses Zotero preferences from an XML data string (uses LO's XML DOM service
' instead of MSXML2.DOMDocument).
Private Function GetZoteroPrefsFromXml(zoteroData As String) As Object
    Dim oParser As Object, oXmlDoc As Object
    Dim oInput As New com.sun.star.xml.sax.InputSource
    Dim oStream As Object
    Dim dictObj As Object
    Dim oData As Object, oSession As Object, oStyle As Object, oPref As Object
    Dim aSegments() As String

    dictObj = New Collection

    oStream = createUnoService("com.sun.star.io.TextInputStream")
    ' Simplest cross-platform way to feed a string into the DOM parser is via a
    ' Pipe; use the DOM parser's parseString-like helper through SimpleFileAccess
    ' is overkill here - com.sun.star.xml.dom.DocumentBuilder has no direct
    ' "parse string" so a temp file is used.
    Dim sTmp As String, iFile As Integer
    sTmp = Environ("TMPDIR")
    If sTmp = "" Then sTmp = "/tmp"
    sTmp = sTmp & "/zclinker_prefs_" & Format(Now, "hhmmssnn") & ".xml"
    iFile = FreeFile
    Open sTmp For Output As #iFile
    Print #iFile, zoteroData
    Close #iFile

    oParser = createUnoService("com.sun.star.xml.dom.DocumentBuilder")
    On Error GoTo ParseError
    oXmlDoc = oParser.parseURI(ConvertToURL(sTmp))
    On Error GoTo 0
    Kill sTmp

    Set oData = oXmlDoc.getElementsByTagName("data").item(0)
    If Not IsNull(oData) Then
        DicAdd dictObj, "data-version", oData.getAttribute("data-version")
        DicAdd dictObj, "zotero-version", oData.getAttribute("zotero-version")
    End If

    Set oSession = oXmlDoc.getElementsByTagName("session").item(0)
    If Not IsNull(oSession) Then
        DicAdd dictObj, "session-id", oSession.getAttribute("id")
    End If

    Set oStyle = oXmlDoc.getElementsByTagName("style").item(0)
    If Not IsNull(oStyle) Then
        aSegments = Split(oStyle.getAttribute("id"), "/")
        DicAdd dictObj, "style-id", aSegments(UBound(aSegments))
        DicAdd dictObj, "hasBibliography", oStyle.getAttribute("hasBibliography")
        DicAdd dictObj, "bibliographyStyleHasBeenSet", oStyle.getAttribute("bibliographyStyleHasBeenSet")
    End If

    ' XPath isn't trivially available without XPathAPI service; walk prefs/pref manually.
    Dim oPrefsList As Object, oNode As Object
    oPrefsList = oXmlDoc.getElementsByTagName("pref")
    Dim k As Long
    For k = 0 To oPrefsList.getLength() - 1
        oNode = oPrefsList.item(k)
        If oNode.getAttribute("name") = "fieldType" Then
            DicAdd dictObj, "pref-fieldType", oNode.getAttribute("value")
        End If
    Next k

    Set GetZoteroPrefsFromXml = dictObj
    Exit Function

ParseError:
    MsgBox "XML Parse Error while reading Zotero preferences.", 16, "Error"
    Set GetZoteroPrefsFromXml = New Collection
End Function

' Parses Zotero preferences from a JSON data string (ported as-is).
Private Function GetZoteroPrefsFromJson(zoteroData As String) As Object
    Dim jsonObj As Object, dictObj As Object
    Dim aSegments() As String

    Set jsonObj = ParseJSON(Trim(zoteroData), "prefs")
    dictObj = New Collection

    DicAdd dictObj, "data-version", DicGet(jsonObj, "prefs.dataVersion")
    DicAdd dictObj, "zotero-version", DicGet(jsonObj, "prefs.zoteroVersion")
    DicAdd dictObj, "session-id", DicGet(jsonObj, "prefs.sessionID")

    aSegments = Split(DicGet(jsonObj, "prefs.style.styleID"), "/")
    DicAdd dictObj, "style-id", aSegments(UBound(aSegments))
    DicAdd dictObj, "hasBibliography", DicGet(jsonObj, "prefs.style.hasBibliography")
    DicAdd dictObj, "bibliographyStyleHasBeenSet", DicGet(jsonObj, "prefs.style.bibliographyStyleHasBeenSet")

    DicAdd dictObj, "pref-fieldType", DicGet(jsonObj, "prefs.prefs.fieldType")

    Set GetZoteroPrefsFromJson = dictObj
End Function

' Detects Zotero pref format (XML/JSON) and calls the appropriate parser.
' Returns Nothing if preferences can't be found/parsed (see caller for the
' user-facing message) - NOT Err.Raise, which does not work as intended in
' this StarBasic environment (see BUGFIX NOTE below).
Private Function GetZoteroPrefs() As Object
    Dim zoteroData As String, sFirst As String

    zoteroData = ExtractZoteroPrefData()
    If Trim(zoteroData) = "" Then
        Set GetZoteroPrefs = Nothing
        Exit Function
    End If
    sFirst = Left(Trim(zoteroData), 1)

    Select Case sFirst
        Case "<"
            Set GetZoteroPrefs = GetZoteroPrefsFromXml(zoteroData)
        Case "{", "["
            Set GetZoteroPrefs = GetZoteroPrefsFromJson(zoteroData)
        Case Else
            Set GetZoteroPrefs = Nothing
    End Select
End Function

' Removes a specified list of HTML tags from a string.
Private Function RemoveSpecifiedHtmlTags(sInput As String, aTags As Variant) As String
    Dim sResult As String
    Dim tag As Variant

    sResult = sInput
    For Each tag In aTags
        sResult = RegexReplaceAll(sResult, "</?" & tag & "[^>]*>", "")
    Next tag
    RemoveSpecifiedHtmlTags = sResult
End Function

' Removes common formatting HTML tags (i, sub, sup) from a string.
Private Function RemoveHtmlTags(sInput As String) As String
    Dim aTags(2) As Variant
    aTags(0) = "i" : aTags(1) = "sub" : aTags(2) = "sup"
    RemoveHtmlTags = RemoveSpecifiedHtmlTags(sInput, aTags)
End Function

' Parses the JSON payload out of a Zotero citation ReferenceMark's name.
' (Equivalent of parsing field.code in Word; here the "code" is the mark name.)
Private Function ParseCSLCitationJson(ByVal sMarkName As String) As Object
    Dim sJson As String
    sJson = sMarkName
    sJson = Replace(sJson, ZOTERO_ITEM_MARKER & " " & ZOTERO_CITATION_MARKER, "")
    sJson = Replace(sJson, ZOTERO_CITATION_MARKER, "")
    Set ParseCSLCitationJson = ParseJSON(Trim(sJson), "CSL")
End Function

' Checks if a named character style exists in the document.
Private Function CharStyleExists(ByVal sStyleName As String) As Boolean
    Dim oFamily As Object
    oFamily = GetDoc().StyleFamilies.getByName("CharacterStyles")
    CharStyleExists = oFamily.hasByName(sStyleName)
End Function

'-------------------------------------------------------------------
' CHARACTER WALKER (replaces Word's Range.Start/End integer-offset scanning)
'-------------------------------------------------------------------

' Wraps a UNO text cursor so citation-parsing code can walk one character at a
' time, exactly like the VBA original walked targetRange.Characters.

Private Function WalkerNew(oAnchor As Object) As Object
    Dim oText As Object, oWalk As Object
    oText = GetText()
    oWalk = oText.createTextCursorByRange(oAnchor.getStart())
    WalkerNew = oWalk
End Function

' Advances the walker by one character and returns that character's text.
' Also exposes the boundary just BEFORE (WalkerBoundStart) and just AFTER
' (WalkerBoundEnd) the character via the two ByRef Object params, mirroring
' charRange.Start / charRange.Start+1 in the VBA version.
Private Function WalkerNext(oWalk As Object, ByRef oBoundStart As Object, ByRef oBoundEnd As Object) As String
    oWalk.collapseToEnd()
    oWalk.goRight(1, True)
    oBoundStart = oWalk.getStart()
    oBoundEnd = oWalk.getEnd()
    WalkerNext = oWalk.getString()
End Function

'-------------------------------------------------------------------
' CITATION STYLE HANDLERS
' Ported from the VBA character-scanning algorithms; the only structural change
' is using the char-walker/TextRange snapshots above instead of Long offsets.
'-------------------------------------------------------------------

' Fills in a CitationRec's bibliographic metadata (title/id/author/year) from
' the parsed CSL_CITATION JSON, at a given citationItems index. Factored out
' of three call sites (ExtractAuthorYearCitations, ExtractSerialNumberCitations,
' and ZoteroLinkCitation's single-item fast path) that all built this same
' shape by hand - only RangeStart/RangeEnd (which differ per call site's own
' extraction logic) are left for the caller to set separately.
Private Sub PopulateCitationMetadata(ByRef rec As CitationRec, json As Object, itemIndex As Long)
    rec.BibTitle = RemoveHtmlTags(DicGet(json, "CSL.citationItems(" & itemIndex & ").itemData.title"))
    rec.BibId = DicGet(json, "CSL.citationItems(" & itemIndex & ").itemData.id")
    rec.BibAuthor = DicGet(json, "CSL.citationItems(" & itemIndex & ").itemData.author(0).family")

    Dim yearVal As String
    yearVal = DicGet(json, "CSL.citationItems(" & itemIndex & ").itemData.issued.dateparts(0)(0)")
    If yearVal = "" Then yearVal = DicGet(json, "CSL.citationItems(" & itemIndex & ").itemData.issued.date-parts(0)(0)")
    rec.BibYear = yearVal
End Sub

' Extracts citations for author-year styles, e.g., (Dweba et al., 2017)
Private Sub ExtractAuthorYearCitations(oAnchor As Object, sMarkName As String, ByRef citations() As CitationRec, _
        Optional onlyYear As Boolean, Optional multiRefCommaSep As Boolean)

    Dim oWalk As Object, oBoundStart As Object, oBoundEnd As Object
    Dim sChar As String
    Dim rangeIndex As Long
    Dim inCitation As Boolean, nComma As Integer, beginYear As Boolean
    Dim json As Object
    Dim oStartMark As Object, oEndMark As Object
    Dim nChars As Long, i As Long

    ' BUGFIX: this line used to unconditionally set multiRefCommaSep = True
    ' here, silently discarding the caller's actual argument - meaning the
    ' False case (used by molecular-plant, chicago-author-date, and
    ' modern-language-association in ExtractCitations' dispatch table) never
    ' took effect; those styles always got True's comma-splitting behavior
    ' regardless of what was passed. Removed - multiRefCommaSep now genuinely
    ' comes from the caller, as the parameter was always meant to.
    Set json = ParseCSLCitationJson(sMarkName)

    ReDim citations(0)
    rangeIndex = -1
    inCitation = False
    nComma = 0
    beginYear = False

    nChars = Len(oAnchor.getString())
    oWalk = WalkerNew(oAnchor)

    For i = 1 To nChars
        sChar = WalkerNext(oWalk, oBoundStart, oBoundEnd)

        If sChar = "(" And Not onlyYear Then
            inCitation = True
            Set oStartMark = oBoundEnd

        ElseIf sChar Like "[0-9]" Then
            beginYear = True
            If onlyYear And Not inCitation Then
                inCitation = True
                Set oStartMark = oBoundStart
            End If

        ElseIf multiRefCommaSep And sChar = "," Then
            nComma = nComma + 1
            If nComma > 1 And beginYear Then
                GoSub CreateCitationObject
                If Not onlyYear Then
                    inCitation = True
                    Set oStartMark = oBoundEnd
                End If
            End If

        ElseIf sChar = ";" Or sChar = ")" Then
            beginYear = False
            If multiRefCommaSep Then nComma = 0
            GoSub CreateCitationObject

            If (sChar = ";") And Not onlyYear Then
                inCitation = True
                Set oStartMark = oBoundEnd
            End If
        End If
    Next i

    If rangeIndex = -1 Then
        ' BUGFIX: see the note in RegexFindAllWithPos above - StarBasic
        ' rejects any explicit negative array bound outright (error 9), for
        ' any element type. An unsized ReDim is the correct way to produce a
        ' genuine zero-length citations() array here.
        ReDim citations()
    Else
        ReDim Preserve citations(0 To rangeIndex)
    End If
    Exit Sub

CreateCitationObject:
    If inCitation Then
        Set oEndMark = oBoundStart

        rangeIndex = rangeIndex + 1
        If rangeIndex > UBound(citations) Then ReDim Preserve citations(0 To rangeIndex)

        citations(rangeIndex).RangeStart = oStartMark
        citations(rangeIndex).RangeEnd = oEndMark
        Call PopulateCitationMetadata(citations(rangeIndex), json, rangeIndex)

        inCitation = False
    End If
    Return
End Sub

' Extracts citations for complex numeric styles, e.g., [47, 98, 100-102]
Private Sub ExtractSerialNumberCitations(oAnchor As Object, sMarkName As String, ByRef citations() As CitationRec, Optional border As String)
    Dim oWalk As Object, oBoundStart As Object, oBoundEnd As Object
    Dim sChar As String, currentChar As String, citationText As String
    Dim rangeIndex As Long, citOrder As Long
    Dim startBorder As String, endBorder As String
    Dim inCitation As Boolean
    Dim lastNum As Long
    Dim json As Object
    Dim oStartMark As Object, oEndMark As Object
    Dim nChars As Long, i As Long, RL As Long

    Set json = ParseCSLCitationJson(sMarkName)

    ReDim citations(0)
    rangeIndex = -1
    citOrder = -1
    startBorder = Left(border, 1)
    endBorder = Right(border, 1)
    inCitation = False
    lastNum = 0

    nChars = Len(oAnchor.getString())
    RL = nChars
    If Len(endBorder) = 0 Then
        RL = RL + 1
        endBorder = "]"
    End If

    oWalk = WalkerNew(oAnchor)

    For i = 1 To RL
        If i <= nChars Then
            currentChar = WalkerNext(oWalk, oBoundStart, oBoundEnd)
        Else
            ' Synthetic closing border past the last real character: point both
            ' boundaries at the true end of the anchor (oBoundEnd from the last
            ' real character already sits there).
            currentChar = endBorder
            oBoundStart = oBoundEnd
        End If

        If currentChar Like "[0-9]" And Not inCitation Then
            inCitation = True
            Set oStartMark = oBoundStart
            citationText = currentChar

        ElseIf currentChar = "," Or currentChar = endBorder Or currentChar = Chr(8211) Then

            If currentChar = Chr(8211) Then
                lastNum = CLng(citationText)
            End If

            If inCitation Then
                Set oEndMark = oBoundStart

                rangeIndex = rangeIndex + 1
                If rangeIndex > UBound(citations) Then ReDim Preserve citations(0 To rangeIndex)

                If (currentChar = "," Or currentChar = endBorder) And lastNum > 0 Then
                    citOrder = citOrder + CLng(citationText) - lastNum
                Else
                    citOrder = citOrder + 1
                End If

                citations(rangeIndex).RangeStart = oStartMark
                citations(rangeIndex).RangeEnd = oEndMark
                Call PopulateCitationMetadata(citations(rangeIndex), json, citOrder)

                ' BUGFIX: this used to Err.Raise here if BibTitle came back empty
                ' (a citOrder/citationItems mismatch, which shouldn't normally happen).
                ' Err.Raise doesn't behave as intended in this StarBasic environment
                ' (see the note above GetZoteroPrefs) and would crash the macro with a
                ' misleading "Object variable not set" instead. An empty BibTitle here
                ' now simply flows through to ZoteroLinkCitation's existing "Not found
                ' in bibliography" handling, which already prompts the user gracefully
                ' rather than crashing.

                inCitation = False
            End If

            If currentChar = "," Or currentChar = endBorder Then lastNum = 0

        ElseIf inCitation Then
            citationText = citationText & currentChar
        End If
    Next i

    If rangeIndex = -1 Then
        ' BUGFIX: see the note in RegexFindAllWithPos above - StarBasic
        ' rejects any explicit negative array bound outright (error 9), for
        ' any element type. An unsized ReDim is the correct way to produce a
        ' genuine zero-length citations() array here.
        ReDim citations()
    Else
        ReDim Preserve citations(0 To rangeIndex)
    End If
End Sub

'-------------------------------------------------------------------
' SUPPORTED CITATION STYLES
'-------------------------------------------------------------------

Private Function isSupportedStyle(ByVal style As String) As Boolean
    Dim predefinedList As String
    predefinedList = "|" & _
        "molecular-plant|ieee|apa|vancouver|american-chemical-society|" & _
        "american-medical-association|nature|american-political-science-association|" & _
        "american-sociological-association|chicago-author-date|bmc-medicine|" & _
        "china-national-standard-gb-t-7714-2015-numeric|" & _
        "china-national-standard-gb-t-7714-2015-author-date|" & _
        "harvard-cite-them-right|elsevier-harvard|modern-language-association|" & _
        "archives-of-computational-methods-in-engineering|angewandte-chemie|"
    style = "|" & style & "|"
    isSupportedStyle = InStr(1, predefinedList, style, 1) > 0
End Function

Private Sub ExtractCitations(oAnchor As Object, sMarkName As String, ByRef citations() As CitationRec, style As String)
    Select Case style
        Case "molecular-plant", "chicago-author-date", "modern-language-association"
            Call ExtractAuthorYearCitations(oAnchor, sMarkName, citations, False, False)

        Case "apa", "china-national-standard-gb-t-7714-2015-author-date", _
             "american-political-science-association", "american-sociological-association", _
             "harvard-cite-them-right"
            Call ExtractAuthorYearCitations(oAnchor, sMarkName, citations, True, True)

        Case "elsevier-harvard"
            Call ExtractAuthorYearCitations(oAnchor, sMarkName, citations, False, True)

        Case "vancouver"
            Call ExtractSerialNumberCitations(oAnchor, sMarkName, citations, "()")

        ' Bracketed numeric styles, e.g. "[1]" - confirmed for angewandte-chemie
        ' against a real Zotero-produced document (formattedCitation showed
        ' "\super [1]\nosupersub{}" - a superscripted but still bracketed number).
        Case "china-national-standard-gb-t-7714-2015-numeric", "bmc-medicine", "ieee", _
             "archives-of-computational-methods-in-engineering", "angewandte-chemie"
            Call ExtractSerialNumberCitations(oAnchor, sMarkName, citations, "[]")

        Case "american-chemical-society", "american-medical-association", "nature"
            Call ExtractSerialNumberCitations(oAnchor, sMarkName, citations, "")

        Case Else
            ' BUGFIX: this used to Err.Raise here, which doesn't behave as intended in
            ' this StarBasic environment (see the note above GetZoteroPrefs) and would
            ' crash the macro with a misleading "Object variable not set" instead. This
            ' branch should be unreachable in practice - isSupportedStyle() is always
            ' checked before ExtractCitations is called - but produces an empty
            ' citation list rather than crashing if that whitelist and this dispatch
            ' ever drift out of sync in a future edit; the caller already handles an
            ' empty list gracefully (skips to the next citation mark).
        ' BUGFIX: see the note in RegexFindAllWithPos above - StarBasic
        ' rejects any explicit negative array bound outright (error 9), for
        ' any element type. An unsized ReDim is the correct way to produce a
        ' genuine zero-length citations() array here.
        ReDim citations()
    End Select
End Sub

' Displays a MsgBox listing all hardcoded supported citation styles.
Sub ZCL_Information()
    Dim styles As Variant
    Dim msg As String
    Dim i As Long

    styles = Split("molecular-plant|ieee|apa|vancouver|american-chemical-society|american-medical-association|nature|" & _
                   "american-political-science-association|american-sociological-association|chicago-author-date|bmc-medicine|" & _
                   "china-national-standard-gb-t-7714-2015-numeric|china-national-standard-gb-t-7714-2015-author-date|" & _
                   "harvard-cite-them-right|elsevier-harvard|modern-language-association|" & _
                   "archives-of-computational-methods-in-engineering|angewandte-chemie", "|")

    msg = "Zotero styles supported by this macro:" & Chr(10) & Chr(10)
    For i = 0 To UBound(styles)
        msg = msg & i + 1 & ". " & styles(i) & Chr(10)
    Next i

    MsgBox msg, 64, "Supported Reference Styles"
End Sub

'-------------------------------------------------------------------
' BOOKMARK / HYPERLINK HELPERS (replace Document.Bookmarks / Document.Hyperlinks)
'-------------------------------------------------------------------

' Wraps oRange with a named Bookmark (equivalent of Bookmarks.Add name:=, Range:=).
Private Sub AddBookmark(sName As String, oRange As Object)
    Dim oText As Object, oCursor As Object, oBookmark As Object
    oText = GetText()
    oCursor = oText.createTextCursorByRange(oRange)
    oBookmark = GetDoc().createInstance("com.sun.star.text.Bookmark")
    oBookmark.setName(sName)
    oText.insertTextContent(oCursor, oBookmark, True)
End Sub

Private Function BookmarkExists(sName As String) As Boolean
    BookmarkExists = GetDoc().getBookmarks().hasByName(sName)
End Function

Private Function GetBookmarkRange(sName As String) As Object
    GetBookmarkRange = GetDoc().getBookmarks().getByName(sName).getAnchor()
End Function

Private Sub DeleteBookmark(sName As String)
    Dim oBookmarks As Object, oBk As Object
    oBookmarks = GetDoc().getBookmarks()
    If oBookmarks.hasByName(sName) Then
        oBk = oBookmarks.getByName(sName)
        GetText().removeTextContent(oBk)
    End If
End Sub

' Turns oRange into an internal hyperlink pointing at bookmark sTargetBookmark
' (equivalent of Hyperlinks.Add Anchor:=, SubAddress:=). NOTE: no ScreenTip
' equivalent exists for a plain character-property hyperlink in LO - see the
' PORTING NOTES at the top of this file.
Private Sub AddInternalHyperlink(oRange As Object, sTargetBookmark As String, sStyleName As String)
    Dim oCursor As Object
    oCursor = GetText().createTextCursorByRange(oRange)
    oCursor.HyperLinkURL = "#" & sTargetBookmark
    oCursor.CharUnderline = com.sun.star.awt.FontUnderline.NONE
    If sStyleName <> "" Then
        If CharStyleExists(sStyleName) Then oCursor.CharStyleName = sStyleName
    End If
End Sub

'-------------------------------------------------------------------
' ZOTERO REFERENCE MARK HELPERS (replace ActiveDocument.Fields)
'-------------------------------------------------------------------

' Finds the Zotero bibliography, or Nothing if not present.
'
' CONFIRMED against a real Zotero-produced .odt: the bibliography is stored as
' a named TextSection (<text:section text:name="ZOTERO_BIBL {...}
' CSL_BIBLIOGRAPHY <random-suffix>">), NOT a ReferenceMark - these are
' different UNO services (com.sun.star.text.TextSection vs
' com.sun.star.text.ReferenceMark) accessed through different document
' collections (getTextSections() vs getReferenceMarks()). An earlier version
' of this function only checked getReferenceMarks() and would silently never
' find the bibliography on any real Zotero document. Both TextSection and
' ReferenceMark implement XTextContent, so .getAnchor() and everything
' downstream that consumes it (FindParagraphInRange, etc.) works the same way
' regardless of which one is actually present - this function checks
' TextSections first since that's what real Zotero produces, then falls back
' to ReferenceMarks defensively in case some other Zotero version or field
' storage setting ever uses one instead.
Private Function FindBibliographyMark() As Object
    Dim oSections As Object, oSection As Object
    Dim oMarks As Object, oMark As Object
    Dim i As Long

    oSections = GetDoc().getTextSections()
    For i = 0 To oSections.getCount() - 1
        oSection = oSections.getByIndex(i)
        If InStr(1, oSection.getName(), ZOTERO_BIBL_MARKER, 1) > 0 Then
            FindBibliographyMark = oSection
            Exit Function
        End If
    Next i

    oMarks = GetDoc().getReferenceMarks()
    For i = 0 To oMarks.getCount() - 1
        oMark = oMarks.getByIndex(i)
        If InStr(1, oMark.getName(), ZOTERO_BIBL_MARKER, 1) > 0 Then
            FindBibliographyMark = oMark
            Exit Function
        End If
    Next i

    FindBibliographyMark = Nothing
End Function

' Returns True if the mark name identifies a Zotero citation.
Private Function IsZoteroCitationMark(sName As String) As Boolean
    IsZoteroCitationMark = (InStr(1, sName, ZOTERO_ITEM_MARKER, 1) > 0)
End Function

'-------------------------------------------------------------------
' ZOTERO LINK CITATION (core engine)
'-------------------------------------------------------------------

Private Sub ZoteroLinkCitation(Optional notify As Boolean)
    Dim prefs As Object
    Dim styleId As String
    Dim userTextStyle As String
    Dim oBibMark As Object, oBibAnchor As Object
    Dim iCount As Long
    Dim resp As String

    Dim oMarks As Object, oEnum As Object, oMark As Object
    Dim json As Object
    Dim cits() As CitationRec, cit As CitationRec
    Dim hasOneItem As Boolean, hasManyItems As Boolean

    Dim i As Long
    Dim tempBookmarkName As String
    Dim titleToSearch As String, authorToSearch As String, yearToSearch As String, zoteroId As String
    Dim authorForName As String, yearForName As String, titleSnippet As String
    Dim titleAnchor As String
    Dim searchTitle As String
    Dim oFoundPar As Object
    Dim oTempRange As Object

    ' BUGFIX NOTE: this used to be "On Error GoTo Fail: Set prefs = GetZoteroPrefs():
    ' On Error GoTo 0", relying on GetZoteroPrefs() using Err.Raise to signal failure.
    ' Err.Raise does not behave as it does in VBA in this StarBasic environment - calling
    ' it does not raise the specified custom error; it raises error 91 "Object variable
    ' not set" instead, regardless of what was actually passed to Raise. Every Err.Raise
    ' call in this module had this bug and has been replaced with a Nothing-return /
    ' explicit-check pattern instead - confirmed against a real document that has
    ' citations but no bibliography inserted yet (see FindBibliographyMark below, the
    ' original report site for this bug), where the intended "please add a bibliography
    ' first" message was replaced by this confusing runtime error before this fix.
    Set prefs = GetZoteroPrefs()
    If prefs Is Nothing Then
        MsgBox "Cannot find Zotero preferences in this document." & Chr(10) & Chr(10) & _
            "Make sure this document contains citations inserted via the Zotero LibreOffice plugin.", 16, "Error"
        Exit Sub
    End If

    ' CONFIRMED against a real Zotero-produced document: the preference value
    ' Zotero actually writes is "ReferenceMark" (singular), stored as
    ' <pref name="fieldType" value="ReferenceMark"/> inside the ZOTERO_PREF_*
    ' document properties - not "ReferenceMarks" as an earlier version of this
    ' guard checked for, which would have rejected every real document.
    If DicGet(prefs, "pref-fieldType") <> "" And DicGet(prefs, "pref-fieldType") <> "ReferenceMark" And DicGet(prefs, "pref-fieldType") <> "Field" Then
        ' Best-effort equivalent of the original's "only Fields supported" guard.
        ' LibreOffice's default/recommended setting is ReferenceMark, so that is
        ' what this module supports; Bookmark-based citations are not handled.
        MsgBox "Only Zotero's 'ReferenceMark' citation storage is supported." & Chr(10) & Chr(10) & _
            "In the Zotero LibreOffice plugin, use Document Preferences to verify 'Store citations as' is set to ReferenceMark.", 16, "Error"
        Exit Sub
    End If

    styleId = DicGet(prefs, "style-id")
    If Not isSupportedStyle(styleId) Then
        MsgBox "The current citation style is not yet supported: " & styleId, 16, "Error"
        Exit Sub
    End If

    userTextStyle = gUserTextStyle
    If notify Then
        resp = InputBox("If you want to set a certain style for hyperlinks, enter the name of that style below." & Chr(10) & _
                         "(Note: must be a Character style, not a Paragraph style.)", "Set a style for hyperlinks?", userTextStyle)
        If resp <> "" Then
            If CharStyleExists(resp) Then
                userTextStyle = resp
            Else
                MsgBox "'" & resp & "' is not an existing Character style." & Chr(10) & Chr(10) & _
                       "No style will be applied.", 48
            End If
        End If
    End If

    Set oBibMark = FindBibliographyMark()
    If oBibMark Is Nothing Then
        ' BUGFIX: this used to be Err.Raise 513, "", "..." - see the note above
        ' GetZoteroPrefs() for why that's broken. This is the exact call site a user
        ' hit in practice: a document with citations already inserted but no
        ' bibliography added yet (Zotero's own "bibliographyStyleHasBeenSet" pref was
        ' still "0"), which is a completely normal, expected state - it deserves a
        ' clear message, not a crash.
        MsgBox "A Zotero bibliography could not be found in this document." & Chr(10) & Chr(10) & _
            "This document has Zotero citations, but no bibliography has been inserted yet." & Chr(10) & _
            "Please use the Zotero toolbar to add/edit the bibliography first, and then run this command again.", 48, "Bibliography Not Found"
        Exit Sub
    End If
    oBibAnchor = oBibMark.getAnchor()

    iCount = 0
    oMarks = GetDoc().getReferenceMarks()

    Dim markIdx As Long
    For markIdx = 0 To oMarks.getCount() - 1
        oMark = oMarks.getByIndex(markIdx)
        If IsZoteroCitationMark(oMark.getName()) Then

            Set json = ParseCSLCitationJson(oMark.getName())

            hasOneItem = (DicGet(json, "CSL.citationItems(0).id") <> "")
            hasManyItems = (DicGet(json, "CSL.citationItems(1).id") <> "")

            If hasOneItem And Not hasManyItems Then
                ReDim cits(0 To 0)
                cits(0).RangeStart = oMark.getAnchor().getStart()
                cits(0).RangeEnd = oMark.getAnchor().getEnd()
                Call PopulateCitationMetadata(cits(0), json, 0)
            Else
                Call ExtractCitations(oMark.getAnchor(), oMark.getName(), cits, styleId)
                If UBound(cits) = -1 Then GoTo SkipToNextField
            End If

            ' Wrap each sub-citation in a temporary bookmark so it survives the
            ' bibliography search/insert step below (mirrors the VBA original).
            For i = 0 To UBound(cits)
                cit = cits(i)
                Set oTempRange = GetText().createTextCursorByRange(cit.RangeStart)
                oTempRange.gotoRange(cit.RangeEnd, True)
                tempBookmarkName = "ZoteroLinkCitationTempBookmark" & i
                If BookmarkExists(tempBookmarkName) Then DeleteBookmark(tempBookmarkName)
                AddBookmark tempBookmarkName, oTempRange
            Next i

            For i = 0 To UBound(cits)
                cit = cits(i)

                titleToSearch = cit.BibTitle
                authorToSearch = cit.BibAuthor
                yearToSearch = cit.BibYear
                zoteroId = cit.BibId

                authorForName = CleanForBookmarkName(authorToSearch)
                yearForName = CleanForBookmarkName(yearToSearch)
                titleSnippet = CleanForBookmarkName(titleToSearch)

                If Len(authorForName) = 0 Then authorForName = "NoAuthor"
                If Len(yearForName) = 0 Then yearForName = "NoYear"
                If Len(titleSnippet) = 0 Then titleSnippet = "NoTitle"

                If Len(authorForName) > 10 Then authorForName = Left(authorForName, 10)
                If Len(titleSnippet) > 10 Then titleSnippet = Left(titleSnippet, 10)

                titleAnchor = "Cite_id" & zoteroId & "_" & titleSnippet & yearForName & "_" & authorForName

                If Len(titleToSearch) > 100 Then
                    searchTitle = Left(titleToSearch, 100)
                Else
                    searchTitle = titleToSearch
                End If

                Set oFoundPar = FindParagraphInRange(oBibAnchor, searchTitle)
                If oFoundPar Is Nothing And Len(authorToSearch) > 0 Then
                    Set oFoundPar = FindParagraphInRange(oBibAnchor, authorToSearch)
                End If

                If Not (oFoundPar Is Nothing) Then
                    If Not BookmarkExists(titleAnchor) Then
                        Call AddBookmark(titleAnchor, oFoundPar)
                    End If
                Else
                    If MsgBox("Not found in bibliography:" & Chr(10) & titleToSearch & Chr(10) & Chr(10) & _
                            "Do you want to continue with the next Zotero citation?", 292, "Error") = 7 Then ' 7 = vbNo
                        GoTo ExitTheMacro
                    Else
                        GoTo SkipToNextCitation
                    End If
                End If

                Call AddInternalHyperlink(GetBookmarkRange(tempBookmarkName_For(i)), titleAnchor, userTextStyle)
                iCount = iCount + 1

SkipToNextCitation:
                Call DeleteBookmark(tempBookmarkName_For(i))
            Next i
        End If
SkipToNextField:
    Next markIdx

    Call SetZoteroCitationColor()

ExitTheMacro:
    If notify Then MsgBox "Linked " & iCount & " Zotero citations.", 64, "Finish"
    Exit Sub
End Sub

Private Function tempBookmarkName_For(i As Long) As String
    tempBookmarkName_For = "ZoteroLinkCitationTempBookmark" & i
End Function

' Manual replacement for Word's rngBibliography.Find: walks paragraph-by-paragraph
' through oRange looking for sSearch (case-insensitive) and returns the whole
' matching paragraph as a range (mirrors rngFound.Expand Unit:=wdParagraph in the
' original). ReferenceMark anchors do not support createEnumeration() the way
' Paragraph/Text objects do, so this uses XParagraphCursor navigation instead.
Private Function FindParagraphInRange(oRange As Object, sSearch As String) As Object
    Dim oOwnerText As Object, oCur As Object, oParaCur As Object
    Dim sParaText As String
    Dim guard As Long
    Dim keepGoing As Boolean

    If Trim(sSearch) = "" Then
        FindParagraphInRange = Nothing
        Exit Function
    End If

    oOwnerText = oRange.getText()
    oCur = oOwnerText.createTextCursorByRange(oRange.getStart())

    guard = 0
    Do
        guard = guard + 1
        If guard > 20000 Then Exit Do ' safety valve, should never trigger

        oParaCur = oOwnerText.createTextCursorByRange(oCur.getStart())
        oParaCur.gotoEndOfParagraph(True)
        ' don't run past the end of the reference mark's anchor
        If oOwnerText.compareRegionEnds(oParaCur, oRange.getEnd()) < 0 Then
            oParaCur.gotoRange(oRange.getEnd(), True)
        End If

        sParaText = oParaCur.getString()
        If InStr(1, sParaText, sSearch, 1) > 0 Then
            FindParagraphInRange = oParaCur
            Exit Function
        End If

        ' stop once this paragraph reached (or passed) the anchor's end
        If oOwnerText.compareRegionStarts(oParaCur, oRange.getEnd()) <= 0 Then Exit Do

        keepGoing = oCur.gotoNextParagraph(False)
        If Not keepGoing Then Exit Do
        If oOwnerText.compareRegionStarts(oCur, oRange.getEnd()) <= 0 Then Exit Do
    Loop

    FindParagraphInRange = Nothing
End Function

' Public macro: relinks all citations automatically.
Sub ZCL_LinkCitationAll()
    If Not IsZoteroRunning() Then
        MsgBox "Zotero does not appear to be running." & Chr(10) & Chr(10) & _
               "Please open Zotero and then run this command again.", 48, "Zotero Not Found"
        Exit Sub
    End If

    Call FuncZoteroUnlinkCitations()
    Call ZoteroLinkCitation(True)
End Sub

'-------------------------------------------------------------------
' ZOTERO UNLINK FUNCTIONS
'-------------------------------------------------------------------

' Clears HyperLinkURL on every text portion in the document whose URL
' qualifies under the caller's flags. Factored out of
' FuncZoteroUnlinkCitations and FuncZoteroUnlinkWebLinks, which used to
' duplicate this same paragraph/portion double-loop, differing only in
' which category of URL (Zotero citation links vs. plain web/email links)
' actually gets cleared.
Private Sub ClearHyperlinksWhere(bClearCitationLinks As Boolean, bClearWebLinks As Boolean)
    Dim oParEnum As Object, oPar As Object
    Dim oPortEnum As Object, oPort As Object
    Dim sUrl As String

    oParEnum = GetText().createEnumeration()
    Do While oParEnum.hasMoreElements()
        oPar = oParEnum.nextElement()
        If oPar.supportsService("com.sun.star.text.Paragraph") Then
            oPortEnum = oPar.createEnumeration()
            Do While oPortEnum.hasMoreElements()
                oPort = oPortEnum.nextElement()
                sUrl = UCase(oPort.HyperLinkURL)
                If Left(sUrl, 5) = "CITE_" Or Left(sUrl, 6) = "#CITE_" Then
                    If bClearCitationLinks Then oPort.HyperLinkURL = ""
                ElseIf Left(sUrl, 4) = "HTTP" Or Left(sUrl, 7) = "MAILTO:" Then
                    If bClearWebLinks Then oPort.HyperLinkURL = ""
                End If
            Loop
        End If
    Loop
End Sub

' Core engine: removes all "CITE_" internal hyperlinks and "Cite_" bookmarks
' created by this macro.
Private Sub FuncZoteroUnlinkCitations()
    Call ClearHyperlinksWhere(True, False)

    ' Delete our bookmarks (prefixed "Cite_")
    Dim oBookmarks As Object, aNames() As String
    Dim i As Long, n As Long
    oBookmarks = GetDoc().getBookmarks()
    n = -1
    ReDim aNames(oBookmarks.getCount())
    For i = 0 To oBookmarks.getCount() - 1
        If Left(UCase(oBookmarks.getByIndex(i).getName()), 5) = "CITE_" Then
            n = n + 1
            aNames(n) = oBookmarks.getByIndex(i).getName()
        End If
    Next i
    For i = 0 To n
        DeleteBookmark(aNames(i))
    Next i
End Sub

' Core engine: removes all WEB hyperlinks (http, https, mailto), skipping our
' own "CITE_" citation links.
Private Sub FuncZoteroUnlinkWebLinks()
    Call ClearHyperlinksWhere(False, True)
End Sub

' Public macro: unlinks all Zotero citations and resets their color.
Sub ZCL_UnlinkCitations()
    Call FuncZoteroUnlinkCitations()
    Call SetZoteroCitationColor(-1) ' -1 = automatic color
    MsgBox "Removed Zotero citation links successfully!", 64
End Sub

' Public macro: removes all web/email links, leaving Zotero citations untouched.
Sub ZCL_UnlinkURLsMail()
    Call FuncZoteroUnlinkWebLinks()
    MsgBox "All web and email links have been removed (Zotero citations were not affected).", 64
End Sub

'-------------------------------------------------------------------
' CITATION COLOR UTILITIES
'-------------------------------------------------------------------

' Applies a colour (RGB Long, or -1 for automatic) to every Zotero citation.
' Returns an array of the actual hyperlinked text-portion objects for every
' Zotero citation in the document (i.e. every run of text whose
' HyperLinkURL targets one of our own "Cite_..." bookmarks). Used by
' SetZoteroCitationColor and SetZoteroCitationStyle to apply one character
' property to every citation.
'
' BUGFIX: this used to build one TextCursor per ReferenceMark's FULL anchor
' instead (via oMark.getAnchor()), which works for a single-item citation
' (the whole mark IS one hyperlink) but silently fails for a grouped
' citation like "[3,4]" - one ReferenceMark whose anchor spans TWO
' separately-hyperlinked sub-portions ("3" and "4", linking to different
' bookmarks) plus unlinked punctuation. Confirmed directly: setting CharColor
' via a cursor spanning that whole mixed-hyperlink range reported the new
' color back correctly when re-read from that same cursor, but the actual
' rendered color of the "3" and "4" runs never changed - they stayed
' whatever LibreOffice's default hyperlink color is, forever, regardless of
' what was requested. In practice this meant "Change Citation Color" (and,
' presumably, "Set Citation Style") only ever worked on the FIRST citation
' in a grouped/multi-item mark, leaving the rest looking unchanged. Walking
' actual hyperlinked portions directly - the same technique
' ClearHyperlinksWhere already used correctly for unlinking - fixes this,
' since each sub-portion then gets its own property assignment rather than
' being folded into one assignment over a range it doesn't uniquely occupy.
Private Function GetCitationCursors() As Variant
    Dim oParEnum As Object, oPar As Object
    Dim oPortEnum As Object, oPort As Object
    Dim sUrl As String
    Dim results() As Object
    Dim c As Long

    c = -1
    ReDim results(0)

    oParEnum = GetText().createEnumeration()
    Do While oParEnum.hasMoreElements()
        oPar = oParEnum.nextElement()
        If oPar.supportsService("com.sun.star.text.Paragraph") Then
            oPortEnum = oPar.createEnumeration()
            Do While oPortEnum.hasMoreElements()
                oPort = oPortEnum.nextElement()
                sUrl = UCase(oPort.HyperLinkURL)
                If Left(sUrl, 5) = "CITE_" Or Left(sUrl, 6) = "#CITE_" Then
                    c = c + 1
                    ReDim Preserve results(c)
                    results(c) = oPort
                End If
            Loop
        End If
    Loop

    If c = -1 Then
        Dim noResults() As Object
        ReDim noResults()
        GetCitationCursors = noResults
    Else
        GetCitationCursors = results
    End If
End Function

Private Sub SetZoteroCitationColor(Optional lColor As Variant)
    Dim lUseColor As Long
    If IsMissing(lColor) Then
        lUseColor = -1 ' default: automatic
    Else
        lUseColor = lColor
    End If

    Dim cursors As Variant, i As Long
    cursors = GetCitationCursors()
    For i = LBound(cursors) To UBound(cursors)
        cursors(i).CharColor = lUseColor
    Next i
End Sub

' Public macro: manually change the color of all Zotero citations via InputBox.
Sub ZCL_ChangeColor()
    Dim userInput As String
    Dim chosenColor As Long
    Dim prompt As String

    prompt = "Please enter a color NAME or its NUMBER:" & Chr(10) & Chr(10) & _
             "1 = Blue" & Chr(10) & _
             "2 = Red" & Chr(10) & _
             "3 = Green" & Chr(10) & _
             "4 = Pink" & Chr(10) & _
             "5 = Teal" & Chr(10) & _
             "6 = Auto (Black) (Default)"

    userInput = InputBox(prompt, "Change Citation Color", "6")
    If userInput = "" Then Exit Sub

    Select Case LCase(Trim(userInput))
        Case "1", "blue"
            chosenColor = RGB(0, 0, 255)
        Case "2", "red"
            chosenColor = RGB(255, 0, 0)
        Case "3", "green"
            chosenColor = RGB(0, 128, 0)
        Case "4", "pink"
            chosenColor = RGB(255, 192, 203)
        Case "5", "teal"
            chosenColor = RGB(0, 128, 128)
        Case Else
            chosenColor = -1 ' automatic
    End Select

    Call SetZoteroCitationColor(chosenColor)
    MsgBox "Zotero citation colors have been updated.", 64
End Sub

'-------------------------------------------------------------------
' CITATION STYLE UTILITIES
'-------------------------------------------------------------------

Private Sub SetZoteroCitationStyle(ByVal styleName As String)
    Dim styleToApply As String

    If styleName = "" Then
        styleToApply = "No Character Style" ' LO's equivalent of "Default Paragraph Font"
    Else
        If Not CharStyleExists(styleName) Then Exit Sub
        styleToApply = styleName
    End If

    Dim cursors As Variant, i As Long
    cursors = GetCitationCursors()
    For i = LBound(cursors) To UBound(cursors)
        cursors(i).CharStyleName = styleToApply
    Next i
End Sub

Sub ZCL_SetCitationStyle()
    Dim resp As String
    Dim prompt As String

    prompt = "!! WARNING: This action modifies citation styles !!" & Chr(10) & Chr(10)
    prompt = prompt & "Please use a Character style ONLY (e.g., 'Emphasis')." & Chr(10) & Chr(10)
    prompt = prompt & "Using a Paragraph style would not apply correctly to inline citations." & Chr(10) & Chr(10)
    prompt = prompt & "This action cannot be easily undone with a single Ctrl+Z." & Chr(10) & Chr(10)
    prompt = prompt & "It is STRONGLY recommended to SAVE your document first." & Chr(10) & Chr(10)
    prompt = prompt & "Current style: " & IIf(gUserTextStyle = "", "Normal (Default)", gUserTextStyle) & Chr(10)
    prompt = prompt & "Enter style name (or 'normal' to reset):"

    resp = InputBox(prompt, "Set Citation Style")
    If resp = "" Then Exit Sub

    If LCase(resp) = "normal" Or LCase(resp) = "default" Then
        gUserTextStyle = ""
        MsgBox "Citation style has been cleared. Default formatting will be used.", 64, "Style Cleared"
        Exit Sub
    End If

    Call SetZoteroCitationStyle(resp)
End Sub

'-------------------------------------------------------------------
' URL & HYPERLINK UTILITIES
'-------------------------------------------------------------------

' Returns an array of paragraph-sized TextCursor objects covering oRange, clipped
' to its bounds. Used instead of oRange.createEnumeration(), which - unlike a
' plain Text object - a ReferenceMark's anchor does not support.
Private Function GetParagraphCursorsInRange(oRange As Object) As Variant
    Dim oOwnerText As Object, oCur As Object, oParaCur As Object
    Dim results() As Object
    Dim c As Long, guard As Long
    Dim keepGoing As Boolean

    oOwnerText = oRange.getText()
    oCur = oOwnerText.createTextCursorByRange(oRange.getStart())

    c = -1
    ReDim results(0)
    guard = 0
    Do
        guard = guard + 1
        If guard > 20000 Then Exit Do ' safety valve, should never trigger

        oParaCur = oOwnerText.createTextCursorByRange(oCur.getStart())
        oParaCur.gotoEndOfParagraph(True)
        If oOwnerText.compareRegionEnds(oParaCur, oRange.getEnd()) < 0 Then
            oParaCur.gotoRange(oRange.getEnd(), True)
        End If

        c = c + 1
        ReDim Preserve results(c)
        results(c) = oParaCur

        If oOwnerText.compareRegionStarts(oParaCur, oRange.getEnd()) <= 0 Then Exit Do
        keepGoing = oCur.gotoNextParagraph(False)
        If Not keepGoing Then Exit Do
        If oOwnerText.compareRegionStarts(oCur, oRange.getEnd()) <= 0 Then Exit Do
    Loop

    GetParagraphCursorsInRange = results
End Function

' Finds all "http://"/"https://" text within oRange and turns it into a hyperlink.
' Shared implementation behind ConvertTextToHyperlinks and
' ConvertEmailsToHyperlinks below, which used to duplicate this entire
' paragraph/regex-match loop, differing only in the regex pattern, whether
' trailing sentence punctuation gets trimmed off a match (URLs only - an
' email address is never followed by a bare "." that isn't part of the
' address), and what prefix (if any) goes in front of the matched text.
Private Sub ConvertMatchesToHyperlinks(oRange As Object, sPattern As String, sUrlPrefix As String, bTrimTrailingPunct As Boolean)
    Dim aParas As Variant, oPar As Object
    Dim aMatches As Variant
    Dim i As Long, pIdx As Long
    Dim sParaText As String
    Dim matchText As String
    Dim oCursor As Object
    Dim mStart As Long, mLen As Long

    aParas = GetParagraphCursorsInRange(oRange)
    For pIdx = LBound(aParas) To UBound(aParas)
        oPar = aParas(pIdx)
        sParaText = oPar.getString()
        aMatches = RegexFindAllWithPos(sParaText, sPattern)

        For i = LBound(aMatches) To UBound(aMatches)
            mStart = aMatches(i)(0)
            mLen = aMatches(i)(1)
            matchText = aMatches(i)(2)

            If bTrimTrailingPunct Then
                Do While Right(matchText, 1) = "." Or Right(matchText, 1) = "," Or Right(matchText, 1) = ")"
                    matchText = Left(matchText, Len(matchText) - 1)
                    mLen = mLen - 1
                Loop
                If mLen <= 0 Then GoTo NextMatch
            End If

            oCursor = GetText().createTextCursorByRange(oPar.getStart())
            oCursor.goRight(mStart, False)
            oCursor.goRight(mLen, True)

            If oCursor.HyperLinkURL = "" Then
                oCursor.HyperLinkURL = sUrlPrefix & matchText
            End If
NextMatch:
        Next i
    Next pIdx
End Sub

' Finds all "http://"/"https://" text within oRange and turns it into a hyperlink.
Private Sub ConvertTextToHyperlinks(oRange As Object)
    Call ConvertMatchesToHyperlinks(oRange, "https?://[^ \t]+", "", True)
End Sub

' Public macro: finds the Zotero bibliography and activates all URLs within it.
Sub ZCL_LinkBibliographyURLs()
    Dim oBibMark As Object

    Set oBibMark = FindBibliographyMark()
    If oBibMark Is Nothing Then
        MsgBox "A Zotero bibliography could not be found in this document." & Chr(10) & Chr(10) & _
               "Please use the Zotero toolbar to add/edit the bibliography first, " & _
               "and then run this command again.", 48, "Bibliography Not Found"
        Exit Sub
    End If

    Call ConvertTextToHyperlinks(oBibMark.getAnchor())
    MsgBox "URLs in the bibliography have been activated.", 64
End Sub

' Finds all email addresses in oRange and converts them to "mailto:" hyperlinks.
Private Sub ConvertEmailsToHyperlinks(oRange As Object)
    Call ConvertMatchesToHyperlinks(oRange, "[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", "mailto:", False)
End Sub

' Public macro: finds and activates all email addresses in the entire document.
Sub ZCL_LinkEmails()
    Call ConvertEmailsToHyperlinks(GetText())
    MsgBox "All email addresses in the document have been activated.", 64
End Sub
