Attribute VB_Name = "SubSection"
Option Explicit

' =============================================================================
' MODULE: SubSection
' Purpose: The Delete Section button. The sections that stay keep their own header,
'          footer and page layout.
'
' Word keeps the layout, header and footer of a section in the break at its END (those of
' the last section at the end of the document). So:
'   - deleting a break gives the text above it the settings of the section below. The
'     section below therefore first takes over the settings of the one above.
'   - a header that is "linked to previous" is the one of the section above. It is made
'     the section's own before the section above goes.
' =============================================================================

Private Const TITLE As String = "Delete section"

Public Sub DocDeleteSection()

    Dim doc As Document
    Dim dlg As DeleteSectionForm
    Dim pick() As Boolean
    Dim before As Collection
    Dim confirmed As Boolean, breakOnly As Boolean, tracking As Boolean
    Dim i As Long, n As Long, current As Long
    Dim problem As String

    Set doc = ActiveDocument
    n = doc.Sections.Count
    If n = 1 Then
        MsgBox "This document has only one section, so there is nothing to delete.", vbInformation, TITLE
        Exit Sub
    End If
    If doc.ProtectionType <> wdNoProtection Then
        MsgBox "This document is protected. Turn off Review > Restrict Editing first.", vbExclamation, TITLE
        Exit Sub
    End If

    ' ----- Ask -----
    If Selection.StoryType = wdMainTextStory Then current = Selection.Sections(1).Index
    Set dlg = New DeleteSectionForm
    For i = 1 To n
        dlg.AddSection Describe(doc.Sections(i)), (i = current)
    Next i
    dlg.Show
    ReDim pick(1 To n)
    confirmed = dlg.Confirmed
    If confirmed Then
        For i = 1 To n
            pick(i) = dlg.Picked(i)
        Next i
        breakOnly = dlg.BreakOnly
    End If
    Unload dlg
    If Not confirmed Then Exit Sub

    tracking = doc.TrackRevisions
    If tracking Then
        If MsgBox("Track Changes is on, but this cannot be done as a tracked change. It will not be marked in the document." & _
                  vbCrLf & "Go on?", vbOKCancel + vbExclamation, TITLE) = vbCancel Then Exit Sub
    End If

    ' ----- Delete, from the last section up, so that the numbers of the others stay right -----
    On Error GoTo CleanUp
    Application.ScreenUpdating = False
    Application.StatusBar = "Deleting... please wait"
    Application.UndoRecord.StartCustomRecord TITLE
    doc.TrackRevisions = False

    Set before = New Collection
    For i = 1 To n
        If Not pick(i) Then before.Add Fingerprint(doc.Sections(i))
    Next i
    For i = n To 1 Step -1
        If pick(i) Then
            If breakOnly Then
                JoinToAbove doc, i
            Else
                DeleteWhole doc, i
            End If
        End If
    Next i
    problem = Differences(doc, before)

CleanUp:
    If Err.Number <> 0 Then problem = "Stopped: " & Err.Description
    On Error Resume Next
    doc.TrackRevisions = tracking
    If Application.UndoRecord.IsRecordingCustomRecord Then Application.UndoRecord.EndCustomRecord
    Application.StatusBar = ""
    Application.ScreenUpdating = True
    On Error GoTo 0

    If Len(problem) > 0 Then
        MsgBox problem & vbCrLf & "Press Ctrl+Z to go back.", vbExclamation, TITLE
    Else
        MsgBox "Done. The other sections kept their header, footer and layout." & vbCrLf & "Ctrl+Z to undo.", vbInformation, TITLE
    End If

End Sub

' ===== DELETE ================================================================

Private Sub DeleteWhole(doc As Document, ByVal i As Long)

    Dim pos As Long

    If i < doc.Sections.Count Then
        ' It goes with the break at its own end: the section above is not touched
        FreeNext doc, i
        doc.Sections(i).Range.Delete
        Exit Sub
    End If

    ' The last section has no break of its own, so the one above it has to go
    TakeOver doc.Sections(i - 1), doc.Sections(i), (i - 1 > 1)
    pos = BreakPosition(doc, i - 1)
    doc.Range(pos, doc.Content.End).Delete

    ' Word always keeps the last paragraph mark: an empty line should have no bullet or heading
    With doc.Paragraphs(doc.Paragraphs.Count).Range
        If Len(.Text) <= 1 Then
            .Style = wdStyleNormal
            .ParagraphFormat.Reset
        End If
    End With

End Sub

' Deletes the break above section i. Its text goes on in the section above.
Private Sub JoinToAbove(doc As Document, ByVal i As Long)
    Dim pos As Long
    FreeNext doc, i
    TakeOver doc.Sections(i - 1), doc.Sections(i), (i - 1 > 1)
    pos = BreakPosition(doc, i - 1)
    doc.Range(pos, pos + 1).Delete
End Sub

' Where the break at the end of section i is. Text in front of it in the same paragraph gets a
' paragraph mark of its own, or it would run into what follows and take over its style.
Private Function BreakPosition(doc As Document, ByVal i As Long) As Long
    Dim pos As Long
    pos = doc.Sections(i).Range.End - 1
    If pos > doc.Sections(i).Range.Start Then
        If InStr(vbCr & Chr$(7) & Chr$(12), Right$(doc.Range(pos - 1, pos).Text, 1)) = 0 Then
            doc.Range(pos, pos).InsertBefore vbCr
            pos = pos + 1
        End If
    End If
    BreakPosition = pos
End Function

' ===== HEADERS AND FOOTERS ===================================================

' Header (or footer) number kind of a section: 1 primary, 2 first page, 3 even pages
Private Function HeadFoot(sec As Section, ByVal isFooter As Boolean, ByVal kind As Long) As HeaderFooter
    If isFooter Then
        Set HeadFoot = sec.Footers(kind)
    Else
        Set HeadFoot = sec.Headers(kind)
    End If
End Function

' Section i is about to go: what the next section borrows from it becomes its own.
' What section i borrows itself comes from further up, and stays borrowed from there.
Private Sub FreeNext(doc As Document, ByVal i As Long)
    Dim kind As Long, foot As Long
    Dim borrowed As Boolean

    If i = doc.Sections.Count Then Exit Sub
    For foot = 0 To 1
        For kind = 1 To 3
            borrowed = False
            If i > 1 Then borrowed = HeadFoot(doc.Sections(i), foot = 1, kind).LinkToPrevious
            If Not borrowed Then
                With HeadFoot(doc.Sections(i + 1), foot = 1, kind)
                    If .LinkToPrevious Then .LinkToPrevious = False      ' Word copies the text
                End With
            End If
        Next kind
    Next foot
End Sub

' ===== TAKE OVER THE SETTINGS OF THE SECTION ABOVE ===========================

' above and sec are neighbours. canBorrow: above is not the first section.
Private Sub TakeOver(above As Section, sec As Section, ByVal canBorrow As Boolean)

    Dim kind As Long, foot As Long
    Dim borrowed As Boolean
    Dim side As Variant
    Dim i As Long

    CopyProperties above.PageSetup, sec.PageSetup, "Orientation PageWidth PageHeight TopMargin BottomMargin LeftMargin " & _
        "RightMargin Gutter HeaderDistance FooterDistance DifferentFirstPageHeaderFooter VerticalAlignment SectionStart " & _
        "SuppressEndnotes FirstPageTray OtherPagesTray"

    ' Columns
    If above.PageSetup.TextColumns.Count > 1 Or sec.PageSetup.TextColumns.Count > 1 Then
        sec.PageSetup.TextColumns.SetCount above.PageSetup.TextColumns.Count
        CopyProperties above.PageSetup.TextColumns, sec.PageSetup.TextColumns, "EvenlySpaced LineBetween"
        If above.PageSetup.TextColumns.Count > 1 And Not CBool(above.PageSetup.TextColumns.EvenlySpaced) Then
            For i = 1 To above.PageSetup.TextColumns.Count
                CopyProperties above.PageSetup.TextColumns(i), sec.PageSetup.TextColumns(i), "Width SpaceAfter"
            Next i
        End If
    End If

    ' Line numbers
    If above.PageSetup.LineNumbering.Active Or sec.PageSetup.LineNumbering.Active Then
        CopyProperties above.PageSetup.LineNumbering, sec.PageSetup.LineNumbering, _
            "Active CountBy StartingNumber RestartMode DistanceFromText"
    End If

    ' Page borders
    If HasPageBorder(above) Or HasPageBorder(sec) Then
        For Each side In Array(wdBorderTop, wdBorderLeft, wdBorderBottom, wdBorderRight)
            CopyProperties above.Borders(side), sec.Borders(side), "LineStyle LineWidth Color ArtStyle ArtWidth"
        Next side
        CopyProperties above.Borders, sec.Borders, "DistanceFrom DistanceFromTop DistanceFromLeft DistanceFromBottom " & _
            "DistanceFromRight SurroundHeader SurroundFooter EnableFirstPageInSection EnableOtherPagesInSection AlwaysInFront"
    End If

    ' Page numbers
    CopyProperties above.Footers(1).PageNumbers, sec.Footers(1).PageNumbers, "NumberStyle RestartNumberingAtSection StartingNumber"

    ' Headers and footers: linked shows those of the section above, unlinked again they are its own copy.
    ' What the section above borrows itself stays linked, and then comes from further up.
    For foot = 0 To 1
        For kind = 1 To 3
            borrowed = False
            If canBorrow Then borrowed = HeadFoot(above, foot = 1, kind).LinkToPrevious
            With HeadFoot(sec, foot = 1, kind)
                If Not .LinkToPrevious Then .LinkToPrevious = True
                If Not borrowed Then .LinkToPrevious = False
            End With
        Next kind
    Next foot

End Sub

Private Function HasPageBorder(sec As Section) As Boolean
    Dim side As Variant
    On Error Resume Next
    For Each side In Array(wdBorderTop, wdBorderLeft, wdBorderBottom, wdBorderRight)
        If sec.Borders(side).LineStyle <> wdLineStyleNone Then HasPageBorder = True
    Next side
    Err.Clear
End Function

' Sets only what differs. A setting that Word refuses (a printer tray, art borders that are not
' there) is skipped; Differences tells when something that matters is not the same. Twice, because
' Word can refuse a page size until the margins fit it.
Private Sub CopyProperties(source As Object, target As Object, names As String)
    Dim nm As Variant
    Dim v As Variant
    Dim pass As Long

    On Error Resume Next
    For pass = 1 To 2
        For Each nm In Split(names, " ")
            Err.Clear
            v = CallByName(source, nm, VbGet)
            If Err.Number = 0 Then
                If CallByName(target, nm, VbGet) <> v Then CallByName target, nm, VbLet, v
            End If
        Next nm
    Next pass
    Err.Clear
End Sub

' ===== CHECK =================================================================

' "" when every section that stayed is as it was
Private Function Differences(doc As Document, before As Collection) As String
    Dim i As Long
    If doc.Sections.Count <> before.Count Then
        Differences = "The document has " & doc.Sections.Count & " sections now instead of " & before.Count & "."
        Exit Function
    End If
    For i = 1 To before.Count
        If Fingerprint(doc.Sections(i)) <> before(i) Then
            Differences = "Section " & i & " did not keep its header, footer or layout."
            Exit Function
        End If
    Next i
End Function

' The layout, header and footer of a section as one text
Private Function Fingerprint(sec As Section) As String
    Dim s As String
    Dim kind As Long, foot As Long

    With sec.PageSetup
        s = .Orientation & "|" & CLng(.PageWidth) & "|" & CLng(.PageHeight) & "|" & CLng(.TopMargin) & "|" & CLng(.BottomMargin) & _
            "|" & CLng(.LeftMargin) & "|" & CLng(.RightMargin) & "|" & .DifferentFirstPageHeaderFooter & "|" & .TextColumns.Count
        For foot = 0 To 1
            For kind = 1 To 3
                If kind = 1 Or (kind = 2 And .DifferentFirstPageHeaderFooter) Or (kind = 3 And .OddAndEvenPagesHeaderFooter) Then
                    s = s & "|" & HeadFootText(HeadFoot(sec, foot = 1, kind))
                End If
            Next kind
        Next foot
    End With
    Fingerprint = s
End Function

' A field such as the page number can show something else afterwards: then only how many there are counts
Private Function HeadFootText(hf As HeaderFooter) As String
    With hf.Range
        If .Fields.Count > 0 Then
            HeadFootText = .Fields.Count & " fields"
        Else
            HeadFootText = .Text
        End If
        HeadFootText = HeadFootText & "/" & .InlineShapes.Count
    End With
End Function

' ===== LIST ==================================================================

' "Section 2, page 5, landscape, header: Appendix A"
Private Function Describe(sec As Section) As String
    Dim head As String
    Dim first As Range

    Set first = sec.Range
    first.Collapse wdCollapseStart
    Describe = "Section " & sec.Index & ", page " & first.Information(wdActiveEndPageNumber) & _
        IIf(sec.PageSetup.Orientation = wdOrientLandscape, ", landscape", ", portrait")

    head = OneLine(sec.Headers(1).Range.Text)
    If Len(head) = 0 And sec.PageSetup.DifferentFirstPageHeaderFooter Then head = OneLine(sec.Headers(2).Range.Text)
    Describe = Describe & IIf(Len(head) > 0, ", header: " & head, ", no header text")
End Function

Private Function OneLine(ByVal s As String) As String
    Dim i As Long
    For i = 1 To Len(s)
        If AscW(Mid$(s, i, 1)) >= 0 And AscW(Mid$(s, i, 1)) < 32 Then Mid$(s, i, 1) = " "
    Next i
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    s = Trim$(s)
    If Len(s) > 45 Then s = Left$(s, 45) & "..."
    OneLine = s
End Function
