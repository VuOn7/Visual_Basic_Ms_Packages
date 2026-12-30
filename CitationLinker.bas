Option Explicit

'===========================================================================
' CitationLinker - makes every in-text citation a clickable link to its
' entry in the reference list (Microsoft Word, Windows and Mac).
'
' Version 1.2.0 (December 2026)
' Copyright (C) 2025-2026 VuOn7
' Free software under the GNU General Public License v3.0, without any
' warranty. See the LICENSE file or <https://www.gnu.org/licenses/>.
'
' Citation tools : Mendeley Cite add-in, Mendeley Desktop plugin, Zotero,
'                  EndNote, Word's own References tab, or typed by hand.
' Styles         : NUMBERED    IEEE [1], [1]-[3], [2, 5-7], [4, p. 12],
'                              Vancouver 1., superscript 1,3-5 (Nature,
'                              AMA, ACS ...), auto-numbered lists, tables
'                  AUTHOR-DATE APA, Harvard, Chicago ... incl. 2020a/2020b,
'                              n.d., "in press", "Smith (2020)",
'                              "(Smith, 2019, 2020; Lee & Kim, 2021)"
'                  If a citation fits several references, or none, it is
'                  left unlinked and listed at the end - never guessed.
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
'   LinkCitations        create / refresh links (safe to run repeatedly).
'                        Asks for the citation style (or a journal name) and
'                        whether the links should be blue. The style tells the
'                        macro what to look for; it does not reformat citations.
'   RemoveCitationLinks  remove everything this macro added
'===========================================================================

' ---- Options ---------------------------------------------------------------
Private Const ASK_OPTIONS As Boolean = True        ' False = use the next two lines, no questions
Private Const DEFAULT_STYLE As Long = 1            ' 1 to 5, see AskStyle
Private Const KEEP_ORIGINAL_LOOK As Boolean = False ' False = blue underlined links
Private Const SHOW_TOOLTIP As Boolean = True       ' hover shows the reference
Private Const BM_PREFIX As String = "CiteRef_"

Private Const ST_AUTO As Long = 1
Private Const ST_AUTHOR As Long = 2      ' (Smith, 2020)
Private Const ST_BRACKET As Long = 3     ' [1]
Private Const ST_PAREN As Long = 4       ' (1)
Private Const ST_SUPER As Long = 5       ' superscript 1

' ---- Internal state --------------------------------------------------------
Private Type BibEntry
    StartPos As Long
    EndPos As Long
    Num As Long        ' number printed before the entry (0 = none)
    Used As Long       ' characters taken by that number
    Raw As String      ' full entry text
    Text As String     ' entry text used for matching
    Low As String      ' lower-case Text without web addresses
    Auth As String     ' lower-case author part (text before the year)
    Pub As String      ' publication year, if YearSure
    YearSure As Boolean ' the year directly follows the authors
    Authors As Long    ' 1, 2, 3 = three or more, 0 = unknown
    Bm As String       ' bookmark name
End Type

' Names found in a citation, and what stood in front of each one
Private Type CiteNames
    N As Long
    Nm(1 To 40) As String
    How(1 To 40) As Long
    Pos(1 To 40) As Long     ' where the name starts in the text
    EtAl As Boolean
End Type
Private Const HOW_FIRST As Long = 1     ' first name
Private Const HOW_COMMA As Long = 2     ' "Smith, Lee"
Private Const HOW_AND As Long = 3       ' "Smith & Lee"
Private Const HOW_NEXT As Long = 4      ' "World Bank", "Ministry of Health"
Private Const HOW_WORD As Long = 5      ' "cited in Lee"

Private bib() As BibEntry
Private bibCount As Long
Private bibNumbered As Boolean
Private gDoc As Document
Private linkCount As Long
Private missCount As Long
Private missList As String
Private cits() As Range          ' citations made by a reference manager
Private citCount As Long
Private citeStyle As Long
Private keepLook As Boolean
Private firstName As Long        ' set by MatchEntry: which name was the first author
Private ctxText As String        ' set by ContextNames: the text it searched

'===========================================================================
'  PUBLIC MACROS
'===========================================================================
Public Sub LinkCitations()
    Dim bibRng As Range, trackWas As Boolean, found As Long, msg As String

    citeStyle = DEFAULT_STYLE
    keepLook = KEEP_ORIGINAL_LOOK
    If ASK_OPTIONS Then
        citeStyle = AskStyle()
        If citeStyle = 0 Then Exit Sub             ' cancelled
        Select Case MsgBox("Show the links in blue?" & vbCr & vbCr & _
                           "Yes = blue and underlined, easy to see" & vbCr & _
                           "No = citations keep their normal look but are still clickable", _
                           vbYesNoCancel + vbQuestion, "Citation Linker")
        Case vbYes
            keepLook = False
        Case vbNo
            keepLook = True
        Case Else
            Exit Sub
        End Select
    End If

    Set gDoc = ActiveDocument
    linkCount = 0: missCount = 0: missList = "": bibCount = 0: citCount = 0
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
    found = found + LinkTypedCitations(bibRng, found > 0)

    If linkCount = 0 Then
        msg = "Found " & bibCount & " references but no citations I could link." & vbCr & _
              "If you chose a style, run it again and choose 1 (detect automatically)." & vbCr & _
              "If your citations are images or text boxes, they can't be linked."
    Else
        msg = linkCount & " citation link(s) created to " & bibCount & " references."
    End If
    If missCount > 0 Then
        msg = msg & vbCr & vbCr & missCount & " citation(s) not linked, please check:" & missList
        If missCount > 10 Then msg = msg & vbCr & "  ..."
        If InStr(missList, "fits several") > 0 Then msg = msg & vbCr & vbCr & _
            "To tell apart references with the same author and year, use 2016a and 2016b."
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
    Dim trackWas As Boolean, msg As String

    Set gDoc = ActiveDocument
    trackWas = gDoc.TrackRevisions
    On Error GoTo Fail
    Application.ScreenUpdating = False
    gDoc.TrackRevisions = False                    ' otherwise removals show up as edits
    RemoveLinksCore
    msg = "Citation links removed."
Finish:
    gDoc.TrackRevisions = trackWas
    Application.ScreenUpdating = True
    MsgBox msg, vbInformation, "Citation Linker"
    Exit Sub
Fail:
    msg = "Stopped because of an error: " & Err.Description
    Resume Finish
End Sub

'===========================================================================
'  CHOOSING THE STYLE
'===========================================================================
' Returns ST_AUTO ... ST_SUPER, or 0 if cancelled
Private Function AskStyle() As Long
    Dim a As String, note As String, n As Long

    Do
        a = InputBox(note & "Which citation style does this document use?" & vbCr & vbCr & _
            "1 = Detect automatically" & vbCr & _
            "2 = (Smith, 2020)   APA 7th, Harvard, Chicago author-date" & vbCr & _
            "3 = [1]   IEEE" & vbCr & _
            "4 = (1)   Vancouver" & vbCr & _
            "5 = Superscript 1   AMA, Nature" & vbCr & vbCr & _
            "Type a number, a style (IEEE, APA 7th) or a journal name (Journal of Glaciology).", _
            "Citation Linker", CStr(DEFAULT_STYLE))
        a = TrimAll(a)
        If Len(a) = 0 Then Exit Function
        If Len(a) = 1 And a Like "[1-5]" Then n = CLng(a) Else n = StyleFromName(a)
        If n > 0 Then AskStyle = n: Exit Function
        note = "I don't know """ & Left$(a, 60) & """. Please choose a number: look at how " & _
               "citations appear in your text." & vbCr & vbCr
    Loop
End Function

' Journal styles checked against the Citation Style Language database
' (citationstyles.org), which Mendeley and Zotero also use. To add a journal,
' put its name in lower case, without "the" or punctuation, between two bars.
Private Function StyleFromName(ByVal t As String) As Long
    Dim s As String, key As String

    key = "|" & StyleKey(t) & "|"
    If key = "||" Then Exit Function

    s = "|"
    s = s & "advances in water resources|agu|ambio|american geophysical union|"
    s = s & "american meteorological society|american political science association|"
    s = s & "american psychological association|american sociological association|ams|apa|apsa|"
    s = s & "arctic antarctic and alpine research|asa|atmospheric chemistry and physics|author date|"
    s = s & "author year|biogeosciences|bulletin of american meteorological society|catena|"
    s = s & "chemosphere|chicago author date|climate dynamics|climate of past|climatic change|"
    s = s & "cold regions science and technology|conservation biology|copernicus|cryosphere|"
    s = s & "earth and planetary science letters|earth and space science|earth s future|"
    s = s & "earth science reviews|earth surface dynamics|earth surface processes and landforms|"
    s = s & "earth system science data|earths future|ecological economics|ecological indicators|"
    s = s & "ecology|ecology and society|ecology letters|elife|elsevier harvard|energy policy|"
    s = s & "environmental earth sciences|environmental modelling and software|"
    s = s & "environmental monitoring and assessment|environmental pollution|"
    s = s & "environmental research letters|environmental science and pollution research|frontiers|"
    s = s & "frontiers in earth science|frontiers in environmental science|frontiers in plant science|"
    s = s & "frontiers in psychology|geology|geomorphology|geophysical research letters|"
    s = s & "geoscientific model development|global and planetary change|global change biology|grl|"
    s = s & "harvard|hess|hydrological processes|hydrology and earth system sciences|"
    s = s & "international journal of climatology|international journal of remote sensing|"
    s = s & "isprs journal of photogrammetry and remote sensing|jgr|journal of cleaner production|"
    s = s & "journal of climate|journal of environmental management|"
    s = s & "journal of geophysical research atmospheres|"
    s = s & "journal of geophysical research earth surface|journal of glaciology|journal of hydrology|"
    s = s & "journal of hydrology regional studies|journal of hydrometeorology|landslides|"
    s = s & "natural hazards|natural hazards and earth system sciences|natural hazards review|nhess|"
    s = s & "peerj|quaternary science reviews|regional environmental change|"
    s = s & "remote sensing of environment|reviews of geophysics|sage harvard|"
    s = s & "science of total environment|springer author date|theoretical and applied climatology|"
    s = s & "turabian author date|water research|water resources research|weather climate and society|"
    s = s & "world development|wrr|"
    If InStr(s, key) > 0 Then StyleFromName = ST_AUTHOR: Exit Function

    s = "|"
    s = s & "applied sciences|atmosphere|biomed central|bmc|bmc public health|bmj|bmj open|climate|"
    s = s & "elsevier numeric|elsevier with titles|energies|forests|geosciences|heliyon|hydrology|"
    s = s & "ieee|ieee access|international journal of disaster risk reduction|"
    s = s & "international journal of environmental research and public health|land|mdpi|plos|"
    s = s & "plos biology|plos medicine|plos one|remote sensing|scientific reports|sensors|"
    s = s & "springer basic brackets|sustainability|water|"
    If InStr(s, key) > 0 Then StyleFromName = ST_BRACKET: Exit Function

    s = "|"
    s = s & "aaas|nlm|pnas|proceedings of national academy of sciences of united states of america|"
    s = s & "pubmed|science|science advances|vancouver|"
    If InStr(s, key) > 0 Then StyleFromName = ST_PAREN: Exit Function

    s = "|"
    s = s & "acs|acs nano|aip|ama|american chemical society|american institute of physics|"
    s = s & "american medical association|cell|cell reports|current biology|"
    s = s & "environmental science and technology|international journal of epidemiology|jama|"
    s = s & "jama journal of american medical association|journal of american chemical society|lancet|"
    s = s & "nature|nature climate change|nature communications|nature geoscience|nature medicine|"
    s = s & "nature methods|nejm|new england journal of medicine|one earth|"
    If InStr(s, key) > 0 Then StyleFromName = ST_SUPER: Exit Function
End Function

' "The APA 7th edition style" -> "apa"
Private Function StyleKey(ByVal t As String) As String
    Dim i As Long, ch As String, clean As String, w() As String, out As String

    t = Replace(LCase$(t), "&", " and ")
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If (ch >= "a" And ch <= "z") Or (ch Like "#") Then clean = clean & ch Else clean = clean & " "
    Next
    w = Split(clean, " ")
    For i = 0 To UBound(w)
        Select Case w(i)
        Case "", "the", "style", "edition", "ed", "format"
        Case Else
            If Not (Left$(w(i), 1) Like "#") Then out = out & " " & w(i)
        End Select
    Next
    StyleKey = Mid$(out, 2)
End Function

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
        bib(i).Bm = BM_PREFIX & Format$(i, "0000")
        ReadAuthorsAndYear bib(i)
    Next
End Sub

' Splits an entry into authors and publication year. A year in a DOI, a web
' address, a title or a page range must never count as the publication year.
Private Sub ReadAuthorsAndYear(b As BibEntry)
    Dim s As String, yPos() As Long, yLen() As Long, yKey() As String
    Dim ny As Long, q As Long, before As String

    s = PlainText(DropLinks(b.Text))
    b.Low = LCase$(s)
    b.Auth = "": b.Pub = "": b.YearSure = False: b.Authors = 0

    ny = FindYears(s, yPos, yLen, yKey)
    If ny = 0 Then Exit Sub
    before = Left$(s, yPos(1) - 1)

    If LooksLikeAuthors(before) Then               ' Smith, J. (2020). / Smith, J., 2020.
        b.YearSure = True
        b.Auth = LCase$(before)
        b.Pub = yKey(1)
        If Right$(TrimAll(before), 1) = "(" Then   ' keep all of "(1962/2012)"
            q = InStr(yPos(1), s, ")")
            If q > 0 And q - yPos(1) <= 40 Then b.Pub = LCase$(Mid$(s, yPos(1), q - yPos(1)))
        End If
        b.Authors = CountAuthors(before)
    Else                                           ' year comes later in the entry
        q = InStr(b.Low, "accessed")
        If q = 0 Then q = InStr(b.Low, "retrieved")
        If q > yPos(1) Then b.Low = Left$(b.Low, q - 1)
    End If
End Sub

' True if the text in front of a year holds only names, not a title
Private Function LooksLikeAuthors(ByVal s As String) As Boolean
    Dim i As Long, ch As String, w As String, last As String

    s = TrimAll(s)
    If Len(s) < 2 Then Exit Function
    last = Right$(s, 1)
    If InStr("([.,", last) = 0 Then
        If Not IsLetter(last) Then Exit Function
        If LCase$(Right$(s, 5)) <> "et al" And UCase$(last) <> last Then Exit Function
    End If

    s = s & " "
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If IsLetter(ch) Or ch = "-" Or ch = "'" Then
            w = w & ch
        Else
            If Len(w) >= 4 And Left$(w, 1) = LCase$(Left$(w, 1)) Then
                Select Case w
                Case "della", "others", "editor", "editors", "with", "trans"
                Case Else
                    If Not IsName(w) Then Exit Function
                End Select
            End If
            w = ""
        End If
    Next
    LooksLikeAuthors = True
End Function

' 1, 2 or 3 (= three or more). Only used to choose between close matches.
Private Function CountAuthors(ByVal s As String) As Long
    Dim i As Long, ch As String, w As String, names As Long, initials As Long
    Dim commas As Long, joined As Boolean, low As String

    low = LCase$(s)
    If InStr(low, "et al") > 0 Or InStr(low, "others") > 0 Then CountAuthors = 3: Exit Function
    joined = InStr(low, "&") > 0 Or InStr(low, " and ") > 0
    s = s & " "
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = "," Then commas = commas + 1
        If IsLetter(ch) Or ch = "-" Or ch = "'" Then
            w = w & ch
        Else
            If Len(w) > 0 Then
                If Len(w) = 1 Or (Len(w) <= 3 And w = UCase$(w)) Then
                    initials = initials + 1
                ElseIf IsName(w) Then
                    names = names + 1
                End If
            End If
            w = ""
        End If
    Next
    If initials > 0 Then                           ' Smith, J., & Lee, K.
        CountAuthors = names
        If names > 3 Then CountAuthors = 3
        If names < 1 Then CountAuthors = 1
    ElseIf Not joined Then                         ' World Health Organization
        CountAuthors = 1
    ElseIf commas <= 2 Then                        ' Smith, John, and Kate Lee
        CountAuthors = 2
    Else
        CountAuthors = 3
    End If
End Function

' Removes web addresses and DOIs
Private Function DropLinks(ByVal s As String) As String
    Dim w() As String, i As Long, low As String, p As Long
    s = Replace(Replace(s, vbTab, " "), Chr(11), " ")
    w = Split(s, " ")
    For i = 0 To UBound(w)
        low = LCase$(w(i))
        p = InStr(low, "http")
        If p = 0 Then p = InStr(low, "www.")
        If p = 0 Then p = InStr(low, "doi:")
        If p = 0 Then p = InStr(low, "doi.org")
        If p = 0 And InStr(low, "/") > 0 Then p = InStr(low, "10.")
        If p > 0 Then w(i) = Left$(w(i), p - 1)
    Next
    DropLinks = Join(w, " ")
End Function

' Same length as before, so positions stay valid
Private Function PlainText(ByVal s As String) As String
    s = Replace(s, ChrW(8217), "'")
    s = Replace(s, ChrW(8209), "-")
    PlainText = Replace(s, ChrW(160), " ")
End Function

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

    cits = rs
    citCount = n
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
' Numbered citations contain digits but no year
Private Function LooksNumeric(ByVal t As String) As Boolean
    Dim i As Long, j As Long, v As Long, hasDigit As Boolean

    If citeStyle = ST_AUTHOR Then Exit Function
    i = 1
    Do While i <= Len(t)
        If Mid$(t, i, 1) Like "#" Then
            j = i
            Do While j <= Len(t)
                If Mid$(t, j, 1) Like "#" Then j = j + 1 Else Exit Do
            Loop
            hasDigit = True
            If j - i = 4 Then
                v = CLng(Mid$(t, i, 4))
                If v >= 1500 And v <= 2199 Then
                    If EntryForNumber(v) = 0 Then Exit Function      ' a year, not reference 2016
                End If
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
    Dim parts() As String, p As Long, core As String, gap As String
    Dim yPos() As Long, yLen() As Long, yKey() As String, ny As Long, y As Long
    Dim seg As CiteNames, use As CiteNames, ctx As CiteNames
    Dim ctxDone As Boolean, ctxNear As Boolean, narrative As Boolean, report As Boolean
    Dim toks() As String, ents() As Long, cnt As Long
    Dim prevEnd As Long, tokStart As Long, tokEnd As Long, tokText As String, idx As Long
    Dim nameRng As Range, nameIdx As Long

    ReDim toks(1 To 8): ReDim ents(1 To 8)
    parts = Split(t, ";")
    For p = 0 To UBound(parts)
        core = CleanPart(parts(p))
        ny = FindYears(core, yPos, yLen, yKey)
        use.N = 0
        prevEnd = 0
        For y = 1 To ny
            ' names written before this year ("Smith & Lee, 2020")
            gap = Mid$(core, prevEnd + 1, yPos(y) - prevEnd - 1)
            GetNames gap, seg, False
            If seg.N > 0 Then
                use = seg
                narrative = False
                report = LooksCited(gap, seg)
                tokStart = prevEnd + 1
                Do While tokStart < yPos(y) And InStr(" ,;&" & ChrW(160), Mid$(core, tokStart, 1)) > 0
                    tokStart = tokStart + 1
                Loop
            Else
                If y = 1 Then                     ' "(2020)" - names are in the sentence before
                    If Not ctxDone Then ctxNear = ContextNames(r, ctx): ctxDone = True
                    use = ctx
                    narrative = True
                    report = False
                    If ctxNear Then report = ctx.EtAl Or KnownAuthor(ctx)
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
            If use.N > 0 Then idx = MatchEntry(use, yKey(y), narrative)
            If idx > 0 And narrative And ctxNear And nameIdx = 0 Then
                nameIdx = idx                     ' "Smith and others (2020)": link the names too
                Set nameRng = NameRange(r, Mid$(ctxText, ctx.Pos(firstName)))
            End If
            If idx < 0 Then
                NoteMiss Left$(NameHint(use, narrative) & tokText, 40) & "  (fits several references)"
                idx = 0
            ElseIf idx = 0 And (report Or Not typed) Then
                NoteMiss NameHint(use, narrative) & tokText
            End If
            AddTok toks, ents, cnt, tokText, idx
            prevEnd = yPos(y) + yLen(y) - 1
        Next
    Next
    LinkTokens r, toks, ents, cnt
    If Not nameRng Is Nothing Then
        MakeLink nameRng, nameIdx
        linkCount = linkCount - 1                 ' names and year count as one citation
    End If
End Sub

' The names directly in front of the citation r, without trailing spaces
Private Function NameRange(r As Range, ByVal nm As String) As Range
    Dim c As Range, f As Range, hit As Range, s As Long

    Do While Len(nm) > 0
        If InStr(" ,([" & ChrW(160), Right$(nm, 1)) = 0 Then Exit Do
        nm = Left$(nm, Len(nm) - 1)
    Loop
    If Len(nm) < 2 Then Exit Function
    Set c = r.Duplicate
    c.SetRange r.Paragraphs(1).Range.Start, r.Start
    s = c.Start
    Do                                            ' the last place where they occur
        Set f = FindIn(c, s, nm)
        If f Is Nothing Then Exit Do
        If f.End <= s Then Exit Do
        Set hit = f
        s = f.End
    Loop
    If hit Is Nothing Then Exit Function
    If Not IsManaged(hit) Then Set NameRange = hit
End Function

' For the message: "(2020)" alone would not say which citation is meant
Private Function NameHint(c As CiteNames, ByVal narrative As Boolean) As String
    If narrative And c.N > 0 Then NameHint = c.Nm(1) & " ... "
End Function

' "(Smith, 2020)" or "(Smith 2020)", but not "(June 2020)" or "(COVID-19 in 2020)"
Private Function LooksCited(ByVal gap As String, c As CiteNames) As Boolean
    Dim p As Long, rest As String, i As Long

    Select Case LCase$(c.Nm(c.N))
    Case "january", "february", "march", "april", "june", "july", "august", _
         "september", "october", "november", "december", "spring", "summer", "autumn", "winter"
        Exit Function
    End Select
    If c.EtAl Then LooksCited = True: Exit Function
    gap = PlainText(gap)
    p = InStrRev(gap, c.Nm(c.N))
    If p = 0 Then Exit Function
    rest = Mid$(gap, p + Len(c.Nm(c.N)))
    For i = 1 To Len(rest)
        If InStr(" ,.([", Mid$(rest, i, 1)) = 0 Then Exit Function
    Next
    LooksCited = True
End Function

' Returns the matching entry, 0 if there is none, -1 if several fit equally well
Private Function MatchEntry(c As CiteNames, ByVal yearKey As String, ByVal narrative As Boolean) As Long
    Dim s As Long, idx As Long, ok As Boolean

    For s = 1 To c.N                               ' s = the name taken as first author
        ok = (s = 1)
        If Not ok Then
            If narrative Then                      ' "When Smith (2020)", "In Nepal, Lee (2020)"
                If IsFirstAuthor(c.Nm(s - 1)) Then Exit Function
                ok = (c.How(s) <> HOW_AND)
            Else                                   ' "(cited in Lee, 2020)"
                ok = (c.How(s) = HOW_WORD)
            End If
        End If
        If ok Then
            idx = BestEntry(c, s, yearKey)
            If idx <> 0 Then firstName = s: MatchEntry = idx: Exit Function
        End If
    Next
End Function

Private Function BestEntry(c As CiteNames, ByVal s As Long, ByVal yearKey As String) As Long
    Dim i As Long, sc As Long, best As Long, bestSc As Long, tie As Boolean

    For i = 1 To bibCount
        sc = EntryScore(i, c, s, yearKey)
        If sc > bestSc Then
            bestSc = sc: best = i: tie = False
        ElseIf sc > 0 And sc = bestSc Then
            If bib(i).Low <> bib(best).Low Then tie = True   ' an entry listed twice is no tie
        End If
    Next
    If tie Then BestEntry = -1 Else BestEntry = best
End Function

' 0 = does not fit. Year, first author and named co-authors must all fit.
Private Function EntryScore(ByVal i As Long, c As CiteNames, ByVal s As Long, ByVal yearKey As String) As Long
    Dim sc As Long, k As Long, co As Long, form As Long, last As Long
    Dim head As String, joined As Boolean, shortList As Boolean, need As Boolean

    ' year
    If bib(i).YearSure Then
        If HasYear(bib(i).Pub, yearKey) Then
            sc = 2
        Else
            k = InStr(bib(i).Low, "original work published")
            If k = 0 Then Exit Function
            If Not HasYear(Mid$(bib(i).Low, k), yearKey) Then Exit Function
            sc = 1
        End If
    Else
        If Not HasYear(bib(i).Low, yearKey) Then Exit Function
        sc = 1
    End If

    ' first author
    k = StartScore(i, c.Nm(s))
    If k = 0 Then Exit Function
    sc = sc + k

    ' other names
    last = c.N
    For k = s + 1 To c.N
        If c.How(k) = HOW_WORD Then last = k - 1: Exit For
        If c.How(k) = HOW_AND Then joined = True
    Next
    head = EntryHead(i)
    shortList = InStr(head, "et al") > 0 Or InStr(head, "others") > 0
    For k = s + 1 To last
        If c.How(k) = HOW_AND Or c.How(k) = HOW_COMMA Then co = co + 1
        need = (c.How(k) = HOW_NEXT) Or joined
        If WordPos(head, LCase$(c.Nm(k))) > 0 Or WordPos(head, LCase$(BareName(c.Nm(k)))) > 0 Then
            sc = sc + 1
        ElseIf need And Not shortList Then
            Exit Function
        End If
    Next

    ' "Smith", "Smith & Lee" and "Smith et al." point to different numbers of authors
    form = 1
    If joined Then form = 1 + co
    If c.EtAl Or form > 3 Then form = 3
    If bib(i).Authors = form Then sc = sc + 2
    EntryScore = sc
End Function

Private Function EntryHead(ByVal i As Long) As String
    If bib(i).YearSure Then EntryHead = bib(i).Auth Else EntryHead = Left$(bib(i).Low, 150)
End Function

' Does the entry start with this name? 10-11 = yes, 7 = yes but "Berg" / "van der Berg"
Private Function StartScore(ByVal i As Long, ByVal nm As String) As Long
    Dim head As String, p As Long, lead As Long, n As String

    head = EntryHead(i)
    n = LCase$(nm)
    p = WordPos(head, n)
    If p > 0 Then
        lead = LeadKind(Left$(head, p - 1))
        If lead = 1 Then
            StartScore = 10
            If Mid$(head, p + Len(n), 1) = "," Then StartScore = 11
        ElseIf lead = 2 Then
            StartScore = 7
        End If
    ElseIf InStr(n, " ") > 0 Then
        n = BareName(n)
        p = WordPos(head, n)
        If p > 0 Then
            If LeadKind(Left$(head, p - 1)) > 0 Then StartScore = 7
        End If
    End If
End Function

' Text in front of the first surname: 1 = nothing that matters, 2 = "van der", 0 = other words
Private Function LeadKind(ByVal s As String) As Long
    Dim i As Long, ch As String, w As String
    LeadKind = 1
    s = s & " "
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If IsLetter(ch) Then
            w = w & ch
        Else
            If IsParticle(w) Then
                LeadKind = 2
            ElseIf Len(w) > 1 And w <> "the" Then
                LeadKind = 0
                Exit Function
            End If
            w = ""
        End If
    Next
End Function

Private Function IsFirstAuthor(ByVal nm As String) As Boolean
    Dim i As Long
    For i = 1 To bibCount
        If StartScore(i, nm) > 0 Then IsFirstAuthor = True: Exit Function
    Next
End Function

Private Function KnownAuthor(c As CiteNames) As Boolean
    Dim k As Long
    For k = 1 To c.N
        If IsFirstAuthor(c.Nm(k)) Then KnownAuthor = True: Exit Function
    Next
End Function

Private Function BareName(ByVal nm As String) As String
    BareName = Mid$(nm, InStrRev(nm, " ") + 1)
End Function

Private Function IsParticle(ByVal w As String) As Boolean
    Select Case w
    Case "van", "von", "der", "den", "de", "del", "della", "di", "da", "dos", "du", "la", "le", _
         "ten", "ter", "zu", "bin", "ibn", "af", "av"
        IsParticle = True
    End Select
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
    IsPageNumber = IsLocatorWord(w)
End Function

Private Function IsLocatorWord(ByVal w As String) As Boolean
    Select Case LCase$(w)
    Case "p", "pp", "page", "pages", "para", "fig", "figure", "table", "tab", "ch", "chap", _
         "chapter", "sec", "section", "vol", "no", "eq", "line", "lines", "s"
        IsLocatorWord = True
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
' Collects the author names in s. With tail = True only the names that run up
' to the end of s are kept: "As Lee showed, Smith and Kim" -> Smith, Kim
Private Sub GetNames(ByVal s As String, c As CiteNames, ByVal tail As Boolean)
    Dim i As Long, ch As String, w As String, lw As String
    Dim how As Long, part As String, prevWord As String, partPos As Long

    c.N = 0: c.EtAl = False
    how = HOW_FIRST
    s = PlainText(s) & " "
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If IsLetter(ch) Or ((ch = "'" Or ch = "-") And Len(w) > 0) Then
            If Len(w) = 0 And Len(part) = 0 Then partPos = i
            w = w & ch
        Else
            Do While Right$(w, 1) = "'" Or Right$(w, 1) = "-"
                w = Left$(w, Len(w) - 1)
            Loop
            If LCase$(Right$(w, 2)) = "'s" Then w = Left$(w, Len(w) - 2)

            If Len(w) > 0 Then
                lw = LCase$(w)
                If w = lw And IsParticle(w) Then                ' "van der" belongs to the next name
                    part = part & w & " "
                ElseIf lw = "and" Or lw = "et" Or w = "und" Or w = "y" Or w = "e" Then
                    how = HOW_AND: part = ""
                ElseIf lw = "al" Or w = "colleagues" Or w = "others" Or w = "coworkers" Or w = "co-workers" Then
                    c.EtAl = (c.N > 0): how = HOW_NEXT: part = ""
                ElseIf w = "of" Or w = "for" Or w = "on" Or w = "the" Then
                    part = ""
                    If c.N > 0 And how <> HOW_AND Then how = HOW_NEXT
                ElseIf Len(w) = 1 Then
                    ' initial: ignore
                ElseIf IsName(w) And c.N < 40 Then
                    c.N = c.N + 1
                    c.Nm(c.N) = part & w
                    c.How(c.N) = how
                    c.Pos(c.N) = partPos
                    If c.N = 1 Then c.How(1) = HOW_FIRST
                    how = HOW_NEXT: part = ""
                Else
                    how = HOW_WORD: part = ""
                    If tail Then c.N = 0: c.EtAl = False
                End If
                prevWord = lw
                w = ""
            End If

            Select Case ch
            Case "&"
                how = HOW_AND
            Case ","
                If how <> HOW_AND Then how = HOW_COMMA
            Case "(", "["
                how = HOW_WORD
            Case ")", "]", ":", ";"
                how = HOW_WORD
                If tail Then c.N = 0: c.EtAl = False
            Case "."
                If tail And Len(prevWord) > 2 Then c.N = 0: c.EtAl = False   ' new sentence
            End Select
        End If
    Next
End Sub

Private Function IsName(ByVal w As String) As Boolean
    Dim c As String, i As Long
    If Len(w) < 2 Then Exit Function
    c = Left$(w, 1)
    If UCase$(c) <> c Or LCase$(c) = c Then
        i = InStr(w, "-")                              ' al-Masri, d'Angelo
        If i = 0 Then i = InStr(w, "'")
        If i = 0 Or i > 4 Then Exit Function
        c = Mid$(w, i + 1, 1)
        If UCase$(c) <> c Or LCase$(c) = c Then Exit Function
    End If
    Select Case LCase$(w)
    Case "et", "al", "and", "see", "also", "cf", "eg", "ie", "in", "the", "for", "of", "as", "by", _
         "from", "with", "but", "however", "this", "these", "that", "both", "while", "although", _
         "according", "to", "pp", "fig", "figure", "table", "press", "eds", "ed"
        Exit Function
    End Select
    IsName = True
End Function

' For "(2020)": take names from the words just before the citation
' For "(2020)": take names from the words just before the citation.
' True if they stand directly in front of it: "Smith and Lee (2020)"
Private Function ContextNames(r As Range, ctx As CiteNames) As Boolean
    Dim s As Long, c As Range, t As String

    ctx.N = 0
    s = r.Paragraphs(1).Range.Start
    If r.Start - s > 120 Then s = r.Start - 120
    If s >= r.Start Then Exit Function
    Set c = r.Duplicate
    c.SetRange s, r.Start
    t = c.Text
    If s > r.Paragraphs(1).Range.Start Then t = Mid$(t, InStr(t, " ") + 1)   ' cut-off word
    ctxText = t
    ContextNames = NamesBefore(t, ctx)
End Function

Private Function NamesBefore(ByVal t As String, ctx As CiteNames) As Boolean
    Dim all As CiteNames, k As Long

    GetNames t, ctx, True
    If ctx.N > 0 Then NamesBefore = True: Exit Function

    GetNames t, all, False                         ' "Smith's early study (2020)": nearest name first
    If all.N = 0 Then Exit Function
    ctx.EtAl = False
    For k = 1 To all.N
        ctx.Nm(k) = all.Nm(all.N - k + 1)
        ctx.How(k) = HOW_WORD
        ctx.Pos(k) = all.Pos(all.N - k + 1)
    Next
    ctx.N = all.N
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
' managed = the document also has reference-manager citations. Then only clear
' forms are tried, unless the user named the style.
Private Function LinkTypedCitations(bibRng As Range, ByVal managed As Boolean) As Long
    Dim cnt As Long

    Select Case citeStyle
    Case ST_AUTHOR
        cnt = RunTyped("\(*\)", False, 3, bibRng)               ' (Smith, 2020)
    Case ST_BRACKET
        cnt = RunTyped("\[*\]", False, 1, bibRng)               ' [1], [2-4], [4, p. 12]
    Case ST_PAREN
        cnt = RunTyped("\(*\)", False, 4, bibRng)               ' (1), (2-4)
        If cnt = 0 Then cnt = RunTyped("\[*\]", False, 1, bibRng)
    Case ST_SUPER
        cnt = RunTyped("", True, 2, bibRng)
    Case Else
        If bibNumbered Then cnt = RunTyped("\[*\]", False, 1, bibRng)
        If cnt = 0 Then cnt = RunTyped("\(*\)", False, 3, bibRng)
        If cnt = 0 And Not managed Then
            If bibNumbered Then
                cnt = RunTyped("", True, 2, bibRng)
            Else
                cnt = RunTyped("\[*\]", False, 1, bibRng)
            End If
        End If
    End Select
    LinkTypedCitations = cnt
End Function

Private Function RunTyped(ByVal pattern As String, ByVal superOnly As Boolean, _
                          ByVal kind As Long, bibRng As Range) As Long
    Dim st As Range, before As Long
    before = linkCount
    For Each st In gDoc.StoryRanges
        Select Case st.StoryType
        Case wdMainTextStory
            RunTypedStory st, pattern, superOnly, kind, bibRng
        Case wdFootnotesStory, wdEndnotesStory
            If kind <> 2 Then RunTypedStory st, pattern, superOnly, kind, bibRng
        End Select
    Next
    RunTyped = linkCount - before
End Function

Private Sub RunTypedStory(st As Range, ByVal pattern As String, ByVal superOnly As Boolean, _
                          ByVal kind As Long, bibRng As Range)
    Dim f As Range, hits() As Range, n As Long, i As Long, lastStart As Long

    ReDim hits(1 To 32)
    Set f = st.Duplicate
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
End Sub

' Already handled as a Mendeley / Zotero / EndNote / Word citation?
Private Function IsManaged(f As Range) As Boolean
    Dim i As Long
    For i = 1 To citCount
        If cits(i).StoryType = f.StoryType Then
            If f.Start < cits(i).End And f.End > cits(i).Start Then IsManaged = True: Exit Function
        End If
    Next
End Function

Private Function TypedOk(f As Range, ByVal kind As Long, bibRng As Range) As Boolean
    Dim t As String, inner As String
    Dim a() As Long, b() As Long, c() As String

    If f.StoryType = bibRng.StoryType Then
        If f.End > bibRng.Start And f.Start < bibRng.End Then Exit Function
    End If
    t = f.Text
    If Len(t) = 0 Or Len(t) > 300 Or InStr(t, vbCr) > 0 Then Exit Function

    If kind = 3 Then
        If FindYears(t, a, b, c) > 0 Then TypedOk = Not IsManaged(f)
        Exit Function
    End If

    If kind = 2 Then inner = t Else inner = Mid$(t, 2, Len(t) - 2)
    If Len(inner) = 0 Or Len(inner) > 60 Then Exit Function
    If Not NumberListOk(inner, kind <> 2) Then Exit Function
    If IsManaged(f) Then Exit Function

    If kind = 2 Then                                   ' superscript: not footnote marks or 10^3
        If f.Footnotes.Count > 0 Or f.Endnotes.Count > 0 Then Exit Function
        If Not (Left$(inner, 1) Like "#") Then Exit Function
        If f.Start > 0 Then
            If gDoc.Range(f.Start - 1, f.Start).Text Like "#" Then Exit Function
        End If
    End If
    TypedOk = True
End Function

' "1", "2, 5-7" and, if pages are allowed, "4, p. 12". The first item must be a number.
Private Function NumberListOk(ByVal s As String, ByVal pagesOk As Boolean) As Boolean
    Dim parts() As String, i As Long, k As Long, t As String

    parts = Split(Replace(s, ";", ","), ",")
    For i = 0 To UBound(parts)
        t = TrimAll(parts(i))
        If i > 0 And pagesOk Then                      ' drop "p. ", "pp. ", "Fig. "
            k = 1
            Do While IsLetter(Mid$(t, k, 1))
                k = k + 1
            Loop
            If k > 1 Then
                If Not IsLocatorWord(Left$(t, k - 1)) Then Exit Function
                If Mid$(t, k, 1) = "." Then k = k + 1
                t = TrimAll(Mid$(t, k))
            End If
        End If
        If Not (Left$(t, 1) Like "#") Then Exit Function
        For k = 1 To Len(t)
            If Not (Mid$(t, k, 1) Like "#") Then
                If InStr(" -" & ChrW(8211) & ChrW(8212) & ChrW(160), Mid$(t, k, 1)) = 0 Then Exit Function
            End If
        Next
    Next
    NumberListOk = True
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
    If keepLook Then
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
        If Not InWord(hay, p - 1, -1) And Not InWord(hay, p + Len(needle), 1) Then
            WordPos = p
            Exit Function
        End If
        p = InStr(p + 1, hay, needle)
    Loop
End Function

' Letter, or a hyphen inside a word: "Smith" is not found in "Smith-Lee"
Private Function InWord(ByVal s As String, ByVal i As Long, ByVal dirn As Long) As Boolean
    If i < 1 Or i > Len(s) Then Exit Function
    If IsLetter(Mid$(s, i, 1)) Then
        InWord = True
    ElseIf Mid$(s, i, 1) = "-" And i + dirn >= 1 Then
        InWord = IsLetter(Mid$(s, i + dirn, 1))
    End If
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
