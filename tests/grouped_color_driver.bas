' Driver for the grouped-citation coloring regression test. Not part of the
' delivered macro.
'
' Regression test for a real bug: SetZoteroCitationColor (via
' GetCitationCursors) used to build one TextCursor per ReferenceMark's FULL
' anchor. That works for a single-item citation (the whole mark IS one
' hyperlink), but silently failed for a grouped citation like "[3,4]" - one
' ReferenceMark whose anchor spans two separately-hyperlinked sub-portions
' ("3" and "4", linking to different bookmarks) plus unlinked punctuation.
' Setting CharColor via a cursor spanning that mixed-hyperlink range reported
' the new color back correctly when re-read from that same cursor, but the
' rendered color of the individually-hyperlinked "3" and "4" runs never
' actually changed - a user reported exactly this: "the first citation is
' colored as requested, the others take different colors."
'
' Runs against real_sample_grouped.odt (already in this suite for a
' different reason - see run_real_sample_grouped_test.py), links its
' citations, requests a specific color, and checks every hyperlinked
' citation portion - including the two individually-linked digits from the
' grouped "[3,4]" mark - actually got it.

Sub RunGroupedColorTest
    Dim sOut As String
    On Error Goto Handler

    Call ZoteroLinkCitation(False)
    Dim wantColor As Long
    wantColor = RGB(255, 0, 0)
    Call SetZoteroCitationColor(wantColor)

    Dim oParEnum As Object, oPar As Object, oPortEnum As Object, oPort As Object
    oParEnum = ThisComponent.getText().createEnumeration()
    Do While oParEnum.hasMoreElements()
        oPar = oParEnum.nextElement()
        If oPar.supportsService("com.sun.star.text.Paragraph") Then
            oPortEnum = oPar.createEnumeration()
            Do While oPortEnum.hasMoreElements()
                oPort = oPortEnum.nextElement()
                If oPort.HyperLinkURL <> "" Then
                    sOut = sOut & "PORTION [" & oPort.getString() & "] CharColor=" & oPort.CharColor & Chr(10)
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
    sPath = sPath & "/zcl_grouped_color_result.txt"
    iFile = FreeFile
    Open sPath For Output As #iFile
    Print #iFile, s
    Close #iFile
End Sub
