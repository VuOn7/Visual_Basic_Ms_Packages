Option Explicit

'===========================================================================
' CitationLinker - makes every in-text citation a clickable link to its
' entry in the reference list (Microsoft Word, Windows and Mac).
'
' Citation tools : Mendeley Cite add-in, Mendeley Desktop plugin, Zotero,
'                  EndNote, Word's own References tab, or typed by hand.
' Styles         : NUMBERED    IEEE [1], [1]-[3], [2, 5-7], [4, p. 12],
'                              Vancouver 1., superscript 1,3-5 (Nature,
'                              AMA, ACS ...), auto-numbered lists, tables
'                  AUTHOR-DATE APA, Harvard, Chicago ... incl. 2020a/2020b,
'                              n.d., "in press", "Smith (2020)",
'                              "(Smith, 2019, 2020; Lee & Kim, 2021)"
'
' HOW TO USE
'   1. Finish citing first and keep a backup copy. If Mendeley refreshes
'      the citations later, the links disappear - just run it again.
'   2. Word: Alt+F11 (Mac: Tools > Macro > Visual Basic Editor)
'      Insert > Module, paste this whole file.
'   3. Back in Word: View > Macros > LinkCitations > Run.
'   If it says it can't find the reference list, select the whole list
'   with the mouse and run it again.
'   4. Save as .docx (macro not kept) or .docm (macro kept).
'
'   LinkCitations        create / refresh links (safe to run repeatedly)
'   RemoveCitationLinks  remove everything this macro added
'===========================================================================

' ---- Options ---------------------------------------------------------------
Private Const KEEP_ORIGINAL_LOOK As Boolean = True ' False = blue underlined links
Private Const SHOW_TOOLTIP As Boolean = True       ' hover shows the reference
Private Const BM_PREFIX As String = "CiteRef_"

' ---- Internal state --------------------------------------------------------
Private Type BibEntry
    StartPos As Long
    EndPos As Long
    Num As Long        ' number printed before the entry (0 = none)
    Used As Long       ' characters taken by that number
    Raw As String      ' full entry text
    Text As String     ' entry text used for matching
    Low As String      ' lower-case Text
    Bm As String       ' bookmark name
End Type

Private bib() As BibEntry
Private bibCount As Long
Private bibNumbered As Boolean
Private gDoc As Document
Private linkCount As Long
Private missCount As Long
Private missList As String

'===========================================================================
'  PUBLIC MACROS
'===========================================================================
Public Sub LinkCitations()
    Dim bibRng As Range, trackWas As Boolean, found As Long, msg As String

    Set gDoc = ActiveDocument
    linkCount = 0: missCount = 0: missList = "": bibCount = 0
    trackWas = gDoc.TrackRevisions

    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "Link citations"
    ActiveWindow.View.ShowFieldCodes = False
    On Error GoTo Fail

    Application.ScreenUpdating = False
    gDoc.TrackRevisions = False

    RemoveLinksCore

    Set bibRng = FindBibliography()
    If bibRng Is Nothing Then
        msg = "I couldn't find the reference list." & vbCr & vbCr & _
              "Select the whole reference list with the mouse and run LinkCitations again."
        GoTo Finish
    End If

    ReadEntries bibRng
    If bibCount = 0 Then
        msg = "The reference list looks empty. Select it with the mouse and run again."
        GoTo Finish
    End If
    FinishEntries
    BookmarkEntries

    found = LinkManagedCitations(bibRng)
    If found = 0 Then found = LinkTypedCitations(bibRng)

    If linkCount = 0 Then
        msg = "Found " & bibCount & " references but no citations I could link." & vbCr & _
              "If your citations are images or text boxes, they can't be linked."
    Else
        msg = linkCount & " citation link(s) created to " & bibCount & " references (" & _
              IIf(bibNumbered, "numbered", "author-date") & " style)."
    End If
    If missCount > 0 Then
        msg = msg & vbCr & vbCr & missCount & " citation(s) had no matching reference:" & missList
        If missCount > 10 Then msg = msg & vbCr & "  ..."
    End If
    msg = msg & vbCr & vbCr & "Ctrl+Click (Mac: Cmd+Click) a citation to jump to its reference."

Finish:
    gDoc.TrackRevisions = trackWas
    Application.ScreenUpdating = True
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    MsgBox msg, vbInformation, "Citation Linker"
    Exit Sub

Fail:
    msg = "Stopped because of an error: " & Err.Description & vbCr & _
          "Links made so far: " & linkCount & ". You can undo with Ctrl+Z."
    Resume Finish
End Sub

Public Sub RemoveCitationLinks()
    Set gDoc = ActiveDocument
    Application.ScreenUpdating = False
    RemoveLinksCore
    Application.ScreenUpdating = True
    MsgBox "Citation links removed.", vbInformation, "Citation Linker"
End Sub

'===========================================================================
'  FIND AND READ THE REFERENCE LIST
'===========================================================================
Private Function FindBibliography() As Range
    Dim cc As ContentControl, fld As Field, code As String

    ' 1) The user selected it
    If Selection.Type <> wdSelectionIP And Selection.StoryType = wdMainTextStory Then
        If Selection.Range.Paragraphs.Count >= 2 Then
            Set FindBibliography = Selection.Range.Duplicate
            Exit Function
        End If
    End If

    ' 2) Mendeley Cite bibliography (content control)
    For Each cc In gDoc.ContentControls
        If InStr(1, cc.Tag & " " & cc.Title, "BIBLIOGRAPHY", vbTextCompare) > 0 Then
            Set FindBibliography = cc.Range
            Exit Function
        End If
    Next

    ' 3) Field bibliography: Mendeley Desktop, Zotero, EndNote, Word
    For Each fld In gDoc.Fields
        code = UCase$(LTrim$(fld.Code.Text))
        If InStr(code, "CSL_BIBLIOGRAPHY") > 0 Or InStr(code, "ZOTERO_BIBL") > 0 _
           Or InStr(code, "EN.REFLIST") > 0 Or Left$(code, 12) = "BIBLIOGRAPHY" Then
            Set FindBibliography = fld.Result
            Exit Function
        End If
    Next

    ' 4) Everything under a "References" heading
    Set FindBibliography = BibliographyUnderHeading()
End Function

Private Function BibliographyUnderHeading() As Range
    Dim p As Paragraph, hit As Paragraph, t As String, r As Range

    For Each p In gDoc.Paragraphs
        t = p.Range.Text
        If Len(t) < 70 Then
            If IsRefHeading(CleanHeading(t)) Then Set hit = p   ' keep the last one (skips TOC)
        End If
    Next
    If hit Is Nothing Then Exit Function

    Set r = gDoc.Range(hit.Range.End, gDoc.Content.End)
    For Each p In r.Paragraphs                                  ' stop at the next heading
        If p.OutlineLevel <> wdOutlineLevelBodyText Then
            r.End = p.Range.Start
            Exit For
        End If
    Next
    If r.End > r.Start Then Set BibliographyUnderHeading = r
End Function

Private Sub ReadEntries(bibRng As Range)
    Dim p As Paragraph, lb As Range, s As Long, e As Long

    ReDim bib(1 To 64)
    bibCount = 0
    For Each p In bibRng.Paragraphs
        s = p.Range.Start: e = p.Range.End
        If s < bibRng.Start Then s = bibRng.Start
        If e > bibRng.End Then e = bibRng.End
        If e > s Then
            ' entries separated by manual line breaks (Shift+Enter)
            Set lb = gDoc.Range(s, e)
            With lb.Find
                .ClearFormatting
                .Text = "^l"
                .Forward = True
                .Wrap = wdFindStop
                .Format = False
                .MatchWildcards = False
            End With
            Do While lb.Find.Execute
                If lb.End > e Or lb.Start < s Then Exit Do
                AddEntry s, lb.Start, p
                s = lb.End
                lb.Collapse wdCollapseEnd
            Loop
            AddEntry s, e, p
        End If
    Next
End Sub

Private Sub AddEntry(ByVal s As Long, ByVal e As Long, p As Paragraph)
    Dim r As Range, t As String, ls As String, num As Long, used As Long
    Dim dummy As Long, lastEnd As Long

    If e <= s Then Exit Sub
    Set r = gDoc.Range(s, e)
    Do While r.End > r.Start                       ' drop trailing marks / spaces
        Select Case Right$(r.Text, 1)
        Case vbCr, Chr(7), Chr(11), " ", vbTab, ChrW(160)
            lastEnd = r.End
            r.End = r.End - 1
            If r.End >= lastEnd Then Exit Do
        Case Else
            Exit Do
        End Select
    Loop

    t = r.Text
    If Len(TrimAll(t)) < 3 Then Exit Sub
    If IsRefHeading(CleanHeading(t)) Then Exit Sub

    If r.Start = p.Range.Start Then                ' Word auto-numbering: [1], 1.
        On Error Resume Next
        ls = p.Range.ListFormat.ListString
        On Error GoTo 0
    End If
    If Len(ls) > 0 Then num = LeadingNumber(ls, dummy)
    If num = 0 Then num = LeadingNumber(t, used)

    bibCount = bibCount + 1
    If bibCount > UBound(bib) Then ReDim Preserve bib(1 To bibCount * 2)
    With bib(bibCount)
        .StartPos = r.Start
        .EndPos = r.End
        .Num = num
        .Used = used
        .Raw = TrimAll(t)
    End With
End Sub

Private Sub FinishEntries()
    Dim i As Long, k As Long, numbered As Long

    For i = 1 To bibCount
        If bib(i).Num > 0 Then numbered = numbered + 1
    Next
    bibNumbered = (numbered >= 0.6 * bibCount)

    For i = 1 To bibCount
        If bibNumbered Then
            bib(i).Text = TrimAll(Mid$(bib(i).Raw, bib(i).Used + 1))
        Else
            bib(i).Text = bib(i).Raw
        End If
    Next

    If bibNumbered Then                    ' unnumbered paragraphs continue the entry above
        k = 0
        For i = 1 To bibCount
            If bib(i).Num > 0 Or k = 0 Then
                k = k + 1
                bib(k) = bib(i)
            Else
                bib(k).EndPos = bib(i).EndPos
                bib(k).Text = bib(k).Text & " " & bib(i).Text
            End If
        Next
        bibCount = k
    End If

    For i = 1 To bibCount
        bib(i).Low = LCase$(bib(i).Text)
        bib(i).Bm = BM_PREFIX & Format$(i, "0000")
    Next
End Sub

Private Sub BookmarkEntries()
    Dim i As Long
    For i = 1 To bibCount
        gDoc.Bookmarks.Add bib(i).Bm, gDoc.Range(bib(i).StartPos, bib(i).EndPos)
    Next
End Sub

' "[12]", "(12)", "12.", "12)", "12<tab>"  ->  12 ; anything else -> 0
Private Function LeadingNumber(ByVal t As String, ByRef used As Long) As Long
    Dim i As Long, j As Long, n As Long, opener As String, ch As String

    used = 0
    i = 1
    Do While i <= Len(t)
        ch = Mid$(t, i, 1)
        If ch = " " Or ch = vbTab Or ch = ChrW(160) Then i = i + 1 Else Exit Do
    Loop
    ch = Mid$(t, i, 1)
    If ch = "[" Or ch = "(" Then opener = ch: i = i + 1

    j = i
    Do While j <= Len(t) And j - i < 5
        If Mid$(t, j, 1) Like "#" Then j = j + 1 Else Exit Do
    Loop
    If j = i Or j - i > 4 Then Exit Function
    n = CLng(Mid$(t, i, j - i))

    ch = Mid$(t, j, 1)
    Select Case opener
    Case "["
        If ch <> "]" Then Exit Function
        j = j + 1
    Case "("
        If ch <> ")" Then Exit Function
        j = j + 1
    Case Else
        If ch = "." Or ch = ")" Then
            j = j + 1
        ElseIf Not (ch = vbTab Or ch = " " Or ch = ChrW(160) Or ch = "") Then
            Exit Function
        End If
    End Select

    Do While j <= Len(t)
        ch = Mid$(t, j, 1)
        If ch = " " Or ch = vbTab Or ch = ChrW(160) Then j = j + 1 Else Exit Do
    Loop
    used = j - 1
    LeadingNumber = n
End Function

'===========================================================================
'  CITATIONS INSERTED BY A REFERENCE MANAGER
'===========================================================================
Private Function LinkManagedCitations(bibRng As Range) As Long
    Dim st As Range, cc As ContentControl, fld As Field
    Dim rs() As Range, ccs() As Object, n As Long, i As Long, wasLocked As Boolean

    ReDim rs(1 To 32): ReDim ccs(1 To 32)
    For Each st In gDoc.StoryRanges
        Select Case st.StoryType
        Case wdMainTextStory, wdFootnotesStory, wdEndnotesStory
            For Each cc In st.ContentControls                    ' Mendeley Cite
                If IsCitationTag(cc.Tag & " " & cc.Title) Then AddCit rs, ccs, n, cc.Range, cc
            Next
            For Each fld In st.Fields                            ' Mendeley Desktop, Zotero, EndNote, Word
                If IsCitationCode(fld.Code.Text) Then AddCit rs, ccs, n, fld.Result, Nothing
            Next
        End Select
    Next

    For i = 1 To n
        If Not rs(i).InRange(bibRng) Then
            wasLocked = False
            If Not ccs(i) Is Nothing Then
                If ccs(i).LockContents Then wasLocked = True: ccs(i).LockContents = False
            End If
            LinkOneCitation rs(i)
            If wasLocked Then ccs(i).LockContents = True
        End If
    Next
    LinkManagedCitations = n
End Function

Private Sub AddCit(rs() As Range, ccs() As Object, n As Long, r As Range, cc As Object)
    n = n + 1
    If n > UBound(rs) Then
        ReDim Preserve rs(1 To n * 2)
        ReDim Preserve ccs(1 To n * 2)
    End If
    Set rs(n) = r
    Set ccs(n) = cc
End Sub

Private Function IsCitationTag(ByVal tag As String) As Boolean
    tag = UCase$(tag)
    IsCitationTag = InStr(tag, "CITATION") > 0 And InStr(tag, "BIBLIOGRAPHY") = 0
End Function

Private Function IsCitationCode(ByVal code As String) As Boolean
    code = UCase$(LTrim$(code))
    If InStr(code, "BIBLIOGRAPHY") > 0 Then Exit Function
    If InStr(code, "CSL_CITATION") > 0 Then IsCitationCode = True        ' Mendeley Desktop, Zotero
    If InStr(code, "ZOTERO_ITEM") > 0 Then IsCitationCode = True
    If Left$(code, 13) = "ADDIN EN.CITE" And Mid$(code, 14, 1) <> "." Then IsCitationCode = True
    If Left$(code, 9) = "CITATION " Then IsCitationCode = True           ' Word References tab
End Function

Private Sub LinkOneCitation(r As Range)
    Dim t As String
    t = r.Text
    If Len(TrimAll(t)) = 0 Then Exit Sub
    If LooksNumeric(t) Then
        LinkNumeric r, t
    Else
        LinkAuthorDate r, t, False
    End If
End Sub

' Numbered citations contain digits but no year-like 4-digit number
Private Function LooksNumeric(ByVal t As String) As Boolean
    Dim i As Long, j As Long, v As Long, hasDigit As Boolean
    i = 1
    Do While i <= Len(t)
        If Mid$(t, i, 1) Like "#" Then
            j = i
            Do While j <= Len(t)
                If Mid$(t, j, 1) Like "#" Then j = j + 1 Else Exit Do
            Loop
            hasDigit = True
            If j - i = 4 And Not bibNumbered Then
                v = CLng(Mid$(t, i, 4))
                If v >= 1500 And v <= 2199 Then Exit Function
            End If
            i = j
        Else
            i = i + 1
        End If
    Loop
    LooksNumeric = hasDigit
End Function

'===========================================================================
'  NUMBERED STYLES  ([1], [1]-[3], [2, 5-7], 1,3-5, [4, p. 12])
'===========================================================================
Private Sub LinkNumeric(r As Range, ByVal t As String)
    Dim i As Long, j As Long, k As Long, ch As String, idx As Long
    Dim skipIt As Boolean, prevSkip As Boolean
    Dim toks() As String, ents() As Long, cnt As Long

    ReDim toks(1 To 8): ReDim ents(1 To 8)
    i = 1
    Do While i <= Len(t)
        If Mid$(t, i, 1) Like "#" Then
            j = i
            Do While j <= Len(t)
                If Mid$(t, j, 1) Like "#" Then j = j + 1 Else Exit Do
            Loop

            ' what comes before this number?
            k = i - 1
            Do While k >= 1
                ch = Mid$(t, k, 1)
                If ch = " " Or ch = ChrW(160) Then k = k - 1 Else Exit Do
            Loop
            ch = ""
            If k >= 1 Then ch = Mid$(t, k, 1)

            If ch = "-" Or ch = ChrW(8211) Or ch = ChrW(8212) Then
                skipIt = prevSkip                       ' end of a range, same kind as its start
            ElseIf ch = ":" Then
                skipIt = True                           ' [3:45] page
            ElseIf ch = "." Then
                skipIt = False                          ' "p. 12", "Fig. 2" are not references
                If k > 1 Then skipIt = IsLetter(Mid$(t, k - 1, 1))
            Else
                skipIt = IsLetter(ch)                   ' "p 12", "Eq 4"
            End If
            If IsLetter(Mid$(t, j, 1)) Then skipIt = True

            idx = 0
            If Not skipIt And j - i <= 4 Then
                idx = EntryForNumber(CLng(Mid$(t, i, j - i)))
                If idx = 0 Then NoteMiss Mid$(t, i, j - i) & "  in  " & TrimAll(t)
            End If
            AddTok toks, ents, cnt, Mid$(t, i, j - i), idx
            prevSkip = skipIt
            i = j
        Else
            i = i + 1
        End If
    Loop
    LinkTokens r, toks, ents, cnt
End Sub

Private Function EntryForNumber(ByVal n As Long) As Long
    Dim i As Long, anyNum As Boolean
    For i = 1 To bibCount
        If bib(i).Num = n Then EntryForNumber = i: Exit Function
        If bib(i).Num > 0 Then anyNum = True
    Next
    ' list has no visible numbers: use its order
    If Not anyNum And n >= 1 And n <= bibCount Then EntryForNumber = n
End Function

'===========================================================================
'  AUTHOR-DATE STYLES
'===========================================================================
Private Sub LinkAuthorDate(r As Range, ByVal t As String, ByVal typed As Boolean)
    Dim parts() As String, p As Long, core As String
    Dim yPos() As Long, yLen() As Long, yKey() As String, ny As Long, y As Long
    Dim segNames() As String, segN As Long, useNames() As String, useN As Long
    Dim ctx() As String, nCtx As Long, ctxDone As Boolean
    Dim toks() As String, ents() As Long, cnt As Long
    Dim prevEnd As Long, tokStart As Long, tokEnd As Long, tokText As String, idx As Long

    ReDim toks(1 To 8): ReDim ents(1 To 8)
    parts = Split(t, ";")
    For p = 0 To UBound(parts)
        core = CleanPart(parts(p))
        ny = FindYears(core, yPos, yLen, yKey)
        useN = 0
        prevEnd = 0
        For y = 1 To ny
            ' names written before this year ("Smith & Lee, 2020")
            segN = GetNames(Mid$(core, prevEnd + 1, yPos(y) - prevEnd - 1), segNames)
            If segN > 0 Then
                useNames = segNames: useN = segN
                tokStart = prevEnd + 1
                Do While tokStart < yPos(y) And InStr(" ,;&" & ChrW(160), Mid$(core, tokStart, 1)) > 0
                    tokStart = tokStart + 1
                Loop
            Else
                If y = 1 Then                     ' "(2020)" - names are in the sentence before
                    If Not ctxDone Then nCtx = ContextNames(r, ctx): ctxDone = True
                    If nCtx > 0 Then useNames = ctx: useN = nCtx
                End If
                tokStart = yPos(y)                ' "Smith, 2019, 2020" - same author
            End If

            If ny = 1 Then
                tokStart = 1: tokEnd = Len(core)
            Else
                tokEnd = yPos(y) + yLen(y) - 1
            End If
            tokText = Mid$(core, tokStart, tokEnd - tokStart + 1)

            idx = 0
            If useN > 0 Then idx = MatchEntry(useNames, useN, yKey(y))
            If idx = 0 And Not typed Then NoteMiss tokText
            AddTok toks, ents, cnt, tokText, idx
            prevEnd = yPos(y) + yLen(y) - 1
        Next
    Next
    LinkTokens r, toks, ents, cnt
End Sub

Private Function MatchEntry(names() As String, ByVal nNames As Long, ByVal yearKey As String) As Long
    Dim i As Long, k As Long, p As Long, sc As Long, nameSc As Long, extra As Long
    Dim best As Long, bestSc As Long, head As String

    For i = 1 To bibCount
        If HasYear(bib(i).Low, yearKey) Then
            head = Left$(bib(i).Low, 150)
            nameSc = 0: extra = 0
            For k = 1 To nNames
                p = WordPos(head, LCase$(names(k)))
                If p > 0 Then
                    If p <= 3 Then
                        If nameSc < 6 Then nameSc = 6          ' entry starts with this name
                    ElseIf k = 1 Then
                        If nameSc < 4 Then nameSc = 4          ' "van der Berg"
                    End If
                    If k > 1 Then extra = extra + 1
                End If
            Next
            sc = 5 + nameSc + extra
            If sc > bestSc Then bestSc = sc: best = i
        End If
    Next
    If bestSc >= 9 Then MatchEntry = best          ' year AND author must match
End Function

' Years in a citation: 2020, 2020a, n.d., n.d.-b, in press (page numbers skipped)
Private Function FindYears(ByVal s As String, pos() As Long, lens() As Long, keys() As String) As Long
    Dim i As Long, L As Long, n As Long, v As Long, nx As String

    ReDim pos(1 To 8): ReDim lens(1 To 8): ReDim keys(1 To 8)
    i = 1
    Do While i <= Len(s)
        L = 0
        If Mid$(s, i, 4) Like "####" Then
            If Not (Mid$(s, i + 4, 1) Like "#") And Not (PrevChar(s, i) Like "#") Then
                v = CLng(Mid$(s, i, 4))
                If v >= 1000 And v <= 2199 Then
                    If Not IsPageNumber(s, i) Then L = 4
                End If
            End If
        ElseIf LCase$(Mid$(s, i, 4)) = "n.d." Then
            If Not IsLetter(PrevChar(s, i)) Then L = 4
        ElseIf LCase$(Mid$(s, i, 8)) = "in press" Then
            If Not IsLetter(PrevChar(s, i)) Then L = 8
        End If

        If L > 0 Then
            nx = Mid$(s, i + L, 1)                  ' disambiguation letter: 2020a, n.d.-b
            If nx = "-" And IsLetter(Mid$(s, i + L + 1, 1)) And Not IsLetter(Mid$(s, i + L + 2, 1)) Then
                L = L + 2
            ElseIf IsLetter(nx) And LCase$(nx) = nx And Not IsLetter(Mid$(s, i + L + 1, 1)) Then
                L = L + 1
            End If
            n = n + 1
            If n > UBound(pos) Then
                ReDim Preserve pos(1 To n * 2)
                ReDim Preserve lens(1 To n * 2)
                ReDim Preserve keys(1 To n * 2)
            End If
            pos(n) = i: lens(n) = L: keys(n) = LCase$(Mid$(s, i, L))
            i = i + L
        Else
            i = i + 1
        End If
    Loop
    FindYears = n
End Function

Private Function IsPageNumber(ByVal s As String, ByVal i As Long) As Boolean
    Dim k As Long, ch As String, w As String
    k = i - 1
    Do While k >= 1
        ch = Mid$(s, k, 1)
        If ch = " " Or ch = ChrW(160) Then k = k - 1 Else Exit Do
    Loop
    If k < 1 Then Exit Function
    ch = Mid$(s, k, 1)
    If ch = ":" Or ch = "-" Or ch = ChrW(8211) Or ch = ChrW(8212) Then IsPageNumber = True: Exit Function
    If ch = "." Then k = k - 1
    Do While k >= 1
        ch = Mid$(s, k, 1)
        If IsLetter(ch) Then w = ch & w: k = k - 1 Else Exit Do
    Loop
    Select Case LCase$(w)
    Case "p", "pp", "page", "pages", "para", "fig", "figure", "table", "tab", "ch", "chap", _
         "chapter", "sec", "section", "vol", "no", "eq", "line", "lines", "s"
        IsPageNumber = True
    End Select
End Function

' Does the reference contain exactly this year (2020 must not match 2020a)?
Private Function HasYear(ByVal body As String, ByVal key As String) As Boolean
    Dim p As Long, before As String, after As String, after2 As String
    If Len(key) = 0 Then Exit Function
    p = InStr(1, body, key)
    Do While p > 0
        before = PrevChar(body, p)
        after = Mid$(body, p + Len(key), 1)
        after2 = Mid$(body, p + Len(key) + 1, 1)
        If Not (before Like "#") And Not IsLetter(before) Then
            If Right$(key, 1) Like "#" Then
                If Not (after Like "#") And Not (IsLetter(after) And Not IsLetter(after2)) Then
                    HasYear = True: Exit Function
                End If
            Else
                If Not IsLetter(after) And Not (after Like "#") Then
                    HasYear = True: Exit Function
                End If
            End If
        End If
        p = InStr(p + 1, body, key)
    Loop
End Function

' Capitalised words that can be author names
Private Function GetNames(ByVal s As String, names() As String) As Long
    Dim i As Long, ch As String, w As String, n As Long

    ReDim names(1 To 8)
    s = s & " "
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If IsLetter(ch) Or ((ch = "'" Or ch = "-" Or ch = ChrW(8217)) And Len(w) > 0) Then
            w = w & ch
        Else
            Do While Len(w) > 0
                ch = Right$(w, 1)
                If ch = "'" Or ch = "-" Or ch = ChrW(8217) Then w = Left$(w, Len(w) - 1) Else Exit Do
            Loop
            If IsName(w) Then
                n = n + 1
                If n > UBound(names) Then ReDim Preserve names(1 To n * 2)
                names(n) = w
            End If
            w = ""
        End If
    Next
    GetNames = n
End Function

Private Function IsName(ByVal w As String) As Boolean
    Dim c As String
    If Len(w) < 2 Then Exit Function
    c = Left$(w, 1)
    If Not (UCase$(c) = c And LCase$(c) <> c) Then Exit Function
    Select Case LCase$(w)
    Case "et", "al", "and", "see", "also", "cf", "eg", "ie", "in", "the", "for", "of", "as", "by", _
         "from", "with", "but", "however", "this", "these", "that", "both", "while", "although", _
         "according", "to", "pp", "fig", "figure", "table", "press", "eds", "ed"
        Exit Function
    End Select
    IsName = True
End Function

' For "(2020)": take names from the words just before the citation
Private Function ContextNames(r As Range, ctx() As String) As Long
    Dim s As Long, c As Range, all() As String, n As Long, i As Long, k As Long

    s = r.Paragraphs(1).Range.Start
    If r.Start - s > 80 Then s = r.Start - 80
    If s >= r.Start Then Exit Function
    Set c = r.Duplicate
    c.SetRange s, r.Start
    n = GetNames(c.Text, all)
    If n = 0 Then Exit Function
    k = n - 3
    If k < 1 Then k = 1
    ReDim ctx(1 To n - k + 1)
    For i = k To n
        ctx(i - k + 1) = all(i)
    Next
    ContextNames = n - k + 1
End Function

Private Function CleanPart(ByVal s As String) As String
    s = TrimAll(s)
    If Left$(s, 1) = "(" Or Left$(s, 1) = "[" Then s = TrimAll(Mid$(s, 2))
    If Right$(s, 1) = ")" And InStr(s, "(") = 0 Then s = TrimAll(Left$(s, Len(s) - 1))
    If Right$(s, 1) = "]" And InStr(s, "[") = 0 Then s = TrimAll(Left$(s, Len(s) - 1))
    CleanPart = s
End Function

'===========================================================================
'  CITATIONS TYPED AS PLAIN TEXT (no reference manager fields)
'===========================================================================
Private Function LinkTypedCitations(bibRng As Range) As Long
    Dim cnt As Long
    If bibNumbered Then
        cnt = RunTyped("\[*\]", False, 1, bibRng)               ' [1], [2-4]
        If cnt = 0 Then cnt = RunTyped("", True, 2, bibRng)     ' superscript 1,2
    Else
        cnt = RunTyped("\(*\)", False, 3, bibRng)               ' (Smith, 2020)
        If cnt = 0 Then cnt = RunTyped("\[*\]", False, 1, bibRng)
    End If
    LinkTypedCitations = cnt
End Function

Private Function RunTyped(ByVal pattern As String, ByVal superOnly As Boolean, _
                          ByVal kind As Long, bibRng As Range) As Long
    Dim f As Range, hits() As Range, n As Long, i As Long, lastStart As Long, before As Long

    ReDim hits(1 To 32)
    before = linkCount
    Set f = gDoc.Content
    With f.Find
        .ClearFormatting
        .Text = pattern
        .Replacement.Text = ""
        .Format = superOnly
        If superOnly Then .Font.Superscript = True
        .MatchWildcards = Not superOnly
        .MatchCase = False
        .Forward = True
        .Wrap = wdFindStop
    End With

    lastStart = -1
    Do While f.Find.Execute
        If f.Start <= lastStart Then Exit Do
        lastStart = f.Start
        If TypedOk(f, kind, bibRng) Then
            n = n + 1
            If n > UBound(hits) Then ReDim Preserve hits(1 To n * 2)
            Set hits(n) = f.Duplicate
            f.Collapse wdCollapseEnd
        Else
            f.SetRange f.Start + 1, f.Start + 1
        End If
    Loop

    For i = 1 To n
        If kind = 3 Then
            LinkAuthorDate hits(i), hits(i).Text, True
        Else
            LinkNumeric hits(i), hits(i).Text
        End If
    Next
    RunTyped = linkCount - before
End Function

Private Function TypedOk(f As Range, ByVal kind As Long, bibRng As Range) As Boolean
    Dim t As String, inner As String, i As Long, ch As String, hasDigit As Boolean
    Dim a() As Long, b() As Long, c() As String

    If f.StoryType <> wdMainTextStory Then Exit Function
    If f.End > bibRng.Start And f.Start < bibRng.End Then Exit Function
    t = f.Text
    If Len(t) = 0 Or Len(t) > 300 Or InStr(t, vbCr) > 0 Then Exit Function

    If kind = 3 Then
        TypedOk = (FindYears(t, a, b, c) > 0)
        Exit Function
    End If

    If kind = 1 Then inner = Mid$(t, 2, Len(t) - 2) Else inner = t
    If Len(inner) = 0 Or Len(inner) > 60 Then Exit Function
    For i = 1 To Len(inner)
        ch = Mid$(inner, i, 1)
        If ch Like "#" Then
            hasDigit = True
        ElseIf InStr(", ;-" & ChrW(8211) & ChrW(8212) & ChrW(160), ch) = 0 Then
            Exit Function
        End If
    Next
    If Not hasDigit Then Exit Function

    If kind = 2 Then                                   ' superscript: not footnote marks or 10^3
        If f.Footnotes.Count > 0 Or f.Endnotes.Count > 0 Then Exit Function
        If Not (Left$(inner, 1) Like "#") Then Exit Function
        If f.Start > 0 Then
            If gDoc.Range(f.Start - 1, f.Start).Text Like "#" Then Exit Function
        End If
    End If
    TypedOk = True
End Function

'===========================================================================
'  MAKING THE LINKS
'===========================================================================
Private Sub LinkTokens(r As Range, toks() As String, ents() As Long, ByVal cnt As Long)
    Dim found() As Range, i As Long, cursor As Long, f As Range

    If cnt = 0 Then Exit Sub
    ReDim found(1 To cnt)
    cursor = r.Start
    For i = 1 To cnt                                ' locate every piece, left to right
        Set f = FindIn(r, cursor, toks(i))
        If Not f Is Nothing Then
            Set found(i) = f
            cursor = f.End
        End If
    Next
    For i = cnt To 1 Step -1                        ' then link right to left
        If ents(i) > 0 Then
            If Not found(i) Is Nothing Then MakeLink found(i), ents(i)
        End If
    Next
End Sub

Private Function FindIn(scope As Range, ByVal fromPos As Long, ByVal s As String) As Range
    Dim f As Range
    If Len(s) = 0 Or Len(s) > 250 Then Exit Function
    If fromPos >= scope.End Then Exit Function
    Set f = scope.Duplicate
    f.Start = fromPos
    With f.Find
        .ClearFormatting
        .Text = Replace(s, "^", "^^")
        .Replacement.Text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchCase = True
        .MatchWholeWord = False
        .MatchWildcards = False
        .MatchSoundsLike = False
        .MatchAllWordForms = False
    End With
    If f.Find.Execute Then
        If f.Start >= fromPos And f.End <= scope.End Then Set FindIn = f
    End If
End Function

Private Sub MakeLink(rng As Range, ByVal idx As Long)
    Dim col As Long, ul As Long, hl As Hyperlink, tip As String

    col = rng.Font.Color
    ul = rng.Font.Underline
    If SHOW_TOOLTIP Then tip = TipText(bib(idx).Raw)
    Set hl = gDoc.Hyperlinks.Add(Anchor:=rng, Address:="", SubAddress:=bib(idx).Bm, ScreenTip:=tip)
    If KEEP_ORIGINAL_LOOK Then
        If col <> wdUndefined Then hl.Range.Font.Color = col
        If ul <> wdUndefined Then hl.Range.Font.Underline = ul
    End If
    linkCount = linkCount + 1
End Sub

Private Sub RemoveLinksCore()
    Dim st As Range, i As Long
    On Error Resume Next
    For Each st In gDoc.StoryRanges
        Select Case st.StoryType
        Case wdMainTextStory, wdFootnotesStory, wdEndnotesStory
            For i = st.Hyperlinks.Count To 1 Step -1
                If Left$(st.Hyperlinks(i).SubAddress, Len(BM_PREFIX)) = BM_PREFIX Then st.Hyperlinks(i).Delete
            Next
        End Select
    Next
    For i = gDoc.Bookmarks.Count To 1 Step -1
        If Left$(gDoc.Bookmarks(i).Name, Len(BM_PREFIX)) = BM_PREFIX Then gDoc.Bookmarks(i).Delete
    Next
End Sub

'===========================================================================
'  SMALL HELPERS
'===========================================================================
Private Sub AddTok(toks() As String, ents() As Long, cnt As Long, ByVal s As String, ByVal idx As Long)
    cnt = cnt + 1
    If cnt > UBound(toks) Then
        ReDim Preserve toks(1 To cnt * 2)
        ReDim Preserve ents(1 To cnt * 2)
    End If
    toks(cnt) = s
    ents(cnt) = idx
End Sub

Private Sub NoteMiss(ByVal s As String)
    missCount = missCount + 1
    If missCount <= 10 Then missList = missList & vbCr & "  - " & Left$(s, 70)
End Sub

Private Function TipText(ByVal s As String) As String
    s = Replace(Replace(Replace(Replace(s, vbTab, " "), Chr(11), " "), vbCr, " "), Chr(7), "")
    s = TrimAll(s)
    If Len(s) > 200 Then s = Left$(s, 197) & "..."
    TipText = s
End Function

Private Function WordPos(ByVal hay As String, ByVal needle As String) As Long
    Dim p As Long
    If Len(needle) = 0 Then Exit Function
    p = InStr(1, hay, needle)
    Do While p > 0
        If Not IsLetter(PrevChar(hay, p)) And Not IsLetter(Mid$(hay, p + Len(needle), 1)) Then
            WordPos = p
            Exit Function
        End If
        p = InStr(p + 1, hay, needle)
    Loop
End Function

Private Function PrevChar(ByVal s As String, ByVal i As Long) As String
    If i > 1 Then PrevChar = Mid$(s, i - 1, 1)
End Function

Private Function IsLetter(ByVal ch As String) As Boolean
    If Len(ch) <> 1 Then Exit Function
    IsLetter = (UCase$(ch) <> LCase$(ch))
End Function

Private Function TrimAll(ByVal s As String) As String
    Do While Len(s) > 0
        Select Case Left$(s, 1)
        Case " ", vbTab, ChrW(160), vbCr, Chr(11)
            s = Mid$(s, 2)
        Case Else
            Exit Do
        End Select
    Loop
    Do While Len(s) > 0
        Select Case Right$(s, 1)
        Case " ", vbTab, ChrW(160), vbCr, Chr(11), Chr(7)
            s = Left$(s, Len(s) - 1)
        Case Else
            Exit Do
        End Select
    Loop
    TrimAll = s
End Function

Private Function CleanHeading(ByVal t As String) As String
    Dim p As Long, i As Long, isRoman As Boolean

    t = TrimAll(Replace(Replace(t, Chr(7), ""), Chr(11), " "))
    Do While Len(t) > 0
        If InStr("0123456789.)(" & vbTab & " " & ChrW(160), Left$(t, 1)) > 0 Then t = Mid$(t, 2) Else Exit Do
    Loop
    p = InStr(t, ". ")                                  ' "VII. References"
    If p > 1 And p <= 6 Then
        isRoman = True
        For i = 1 To p - 1
            If InStr("IVXLCivxlc", Mid$(t, i, 1)) = 0 Then isRoman = False
        Next
        If isRoman Then t = Mid$(t, p + 2)
    End If
    p = InStr(t, vbTab)                                 ' table of contents "References<tab>45"
    If p > 0 Then t = Left$(t, p - 1)
    t = TrimAll(t)
    Do While Len(t) > 0
        If InStr(":.", Right$(t, 1)) > 0 Then t = TrimAll(Left$(t, Len(t) - 1)) Else Exit Do
    Loop
    CleanHeading = LCase$(t)
End Function

Private Function IsRefHeading(ByVal t As String) As Boolean
    Select Case t
    Case "references", "reference", "bibliography", "works cited", "literature cited", _
         "reference list", "references cited", "list of references", "literature", "sources", _
         "references and notes", "notes and references", "cited literature", "referencias", _
         "referencias bibliograficas", "bibliografia", "bibliographie", "literaturverzeichnis", _
         "literatur", "kaynaklar", "daftar pustaka", "riferimenti bibliografici", "literatuurlijst"
        IsRefHeading = True
    End Select
End Function
