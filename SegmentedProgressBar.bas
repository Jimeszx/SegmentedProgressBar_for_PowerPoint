' ============================================================================
' Segmented Progress Bar for PowerPoint
' Inspired by Beamer Shibui Theme
' ============================================================================

Option Explicit

' ============================================================================
' Configuration
' ============================================================================
Private Const PROGRESS_BAR_NAME As String = "ShibuiProgressBar"
Private Const PROGRESS_BAR_BG_NAME As String = "ShibuiProgressBar_BG"
Private Const SECTION_START_TAG As String = "SECTION_START"
Private Const SECTION_END_TAG As String = "SECTION_END"

' Position (points)
Private Const BAR_BOTTOM_MARGIN As Single = 20
Private Const BAR_HEIGHT As Single = 6
Private Const BAR_LEFT_MARGIN As Single = 50
Private Const BAR_RIGHT_MARGIN As Single = 100
Private Const SEGMENT_GAP As Single = 3

' Colors (RGB)
Private Const COLOR_ACCENT_R As Integer = 160
Private Const COLOR_ACCENT_G As Integer = 0
Private Const COLOR_ACCENT_B As Integer = 0
Private Const COLOR_GRAY_R As Integer = 204
Private Const COLOR_GRAY_G As Integer = 204
Private Const COLOR_GRAY_B As Integer = 204
Private Const COLOR_DIMMED_R As Integer = 180
Private Const COLOR_DIMMED_G As Integer = 140
Private Const COLOR_DIMMED_B As Integer = 140
Private Const COLOR_TEXT_R As Integer = 85
Private Const COLOR_TEXT_G As Integer = 85
Private Const COLOR_TEXT_B As Integer = 85

' ============================================================================
' Data
' ============================================================================
Private Type SectionInfo
    Name As String
    StartSlide As Integer
    SlideCount As Integer
End Type

Private Sections() As SectionInfo
Private SectionCount As Integer
Private TotalContentSlides As Integer

' ============================================================================
' Public: update all progress bars
' ============================================================================
Public Sub UpdateAllProgressBars()
    Dim ppt As Presentation
    Set ppt = ActivePresentation
    
    Call ScanSections(ppt)
    
    If SectionCount = 0 Then
        MsgBox "No sections found!", vbExclamation
        Exit Sub
    End If
    
    Dim i As Integer
    Dim sld As slide
    
    For i = 1 To ppt.Slides.Count
        Set sld = ppt.Slides(i)
        If IsSlideInSection(i) Then
            Call DrawProgressBar(sld, i)
        Else
            Call RemoveProgressBar(sld)
        End If
    Next i
    
    MsgBox "Done! " & SectionCount & " section(s).", vbInformation
End Sub

' ============================================================================
' Public: mark current slide as section start/end
' ============================================================================
Public Sub MarkSectionPage()
    Dim currentSlide As slide
    Set currentSlide = ActiveWindow.View.Slide
    
    If currentSlide Is Nothing Then
        MsgBox "Please select a slide first!", vbExclamation
        Exit Sub
    End If
    
    Dim idx As Integer
    idx = currentSlide.SlideIndex
    
    Dim choice As Integer
    choice = MsgBox("Slide " & idx & vbCrLf & vbCrLf & _
                    "Yes = Section START" & vbCrLf & _
                    "No = Section END" & vbCrLf & _
                    "Cancel = Clear mark", _
                    vbYesNoCancel + vbQuestion, "Mark Section")
    
    If choice = vbCancel Then
        Call ClearMark(currentSlide)
        MsgBox "Cleared mark on slide " & idx, vbInformation
        Exit Sub
    End If
    
    Dim numStr As String
    numStr = InputBox("Section number:", "Section Number", "1")
    If numStr = "" Then Exit Sub
    If Not IsNumeric(numStr) Then
        MsgBox "Must be a number!", vbExclamation
        Exit Sub
    End If
    
    Dim tag As String
    If choice = vbYes Then
        tag = SECTION_START_TAG
    Else
        tag = SECTION_END_TAG
    End If
    
    Call WriteMark(currentSlide, tag, CInt(numStr))
    
    If choice = vbYes Then
        MsgBox "Slide " & idx & " = Section " & numStr & " START", vbInformation
    Else
        MsgBox "Slide " & idx & " = Section " & numStr & " END", vbInformation
    End If
End Sub

' ============================================================================
' Public: clear all progress bars
' ============================================================================
Public Sub ClearAllProgressBars()
    Dim sld As slide
    For Each sld In ActivePresentation.Slides
        Call RemoveProgressBar(sld)
    Next sld
    MsgBox "All progress bars cleared!", vbInformation
End Sub

' ============================================================================
' Check if a slide is covered by any section
' ============================================================================
Private Function IsSlideInSection(slideIdx As Integer) As Boolean
    Dim contentNum As Integer
    contentNum = GetContentSlideNum(slideIdx)
    
    If contentNum <= 0 Then
        IsSlideInSection = False
        Exit Function
    End If
    
    Dim i As Integer
    For i = 0 To SectionCount - 1
        If contentNum >= Sections(i).StartSlide And _
           contentNum <= Sections(i).StartSlide + Sections(i).SlideCount - 1 Then
            IsSlideInSection = True
            Exit Function
        End If
    Next i
    
    IsSlideInSection = False
End Function

' ============================================================================
' Scan sections from manual marks
' ============================================================================
Private Sub ScanSections(ppt As Presentation)
    SectionCount = 0
    TotalContentSlides = 0
    ReDim Sections(0)
    
    ' Collect manual marks
    Dim startSlides() As Integer
    Dim endSlides() As Integer
    Dim sectionNums() As Integer
    Dim manualCount As Integer
    manualCount = 0
    ReDim startSlides(0)
    ReDim endSlides(0)
    ReDim sectionNums(0)
    
    Dim i As Integer
    Dim sld As slide
    For i = 1 To ppt.Slides.Count
        Set sld = ppt.Slides(i)
        
        Dim secNum As Integer
        Dim isStart As Boolean
        Dim isEnd As Boolean
        Call ReadManualMark(sld, secNum, isStart, isEnd)
        
        If isStart Then
            manualCount = manualCount + 1
            ReDim Preserve startSlides(0 To manualCount - 1)
            ReDim Preserve endSlides(0 To manualCount - 1)
            ReDim Preserve sectionNums(0 To manualCount - 1)
            startSlides(manualCount - 1) = i
            sectionNums(manualCount - 1) = secNum
            endSlides(manualCount - 1) = 0
        End If
        
        If isEnd Then
            Dim j As Integer
            For j = 0 To manualCount - 1
                If sectionNums(j) = secNum And endSlides(j) = 0 Then
                    endSlides(j) = i
                    Exit For
                End If
            Next j
        End If
    Next i
    
    If manualCount = 0 Then Exit Sub
    
    ' Validate
    For i = 0 To manualCount - 1
        If endSlides(i) = 0 Then
            MsgBox "Section " & sectionNums(i) & " missing END mark! (Start at slide " & startSlides(i) & ")", vbExclamation
            Exit Sub
        End If
        If startSlides(i) > endSlides(i) Then
            MsgBox "Section " & sectionNums(i) & ": START after END!", vbExclamation
            Exit Sub
        End If
    Next i
    
    ' Build sections
    SectionCount = manualCount
    ReDim Sections(0 To SectionCount - 1)
    TotalContentSlides = 0
    
    For i = 0 To SectionCount - 1
        Sections(i).Name = "Section " & sectionNums(i)
        Sections(i).StartSlide = CountContentSlidesBefore(ppt, startSlides(i)) + 1
        
        Dim cnt As Integer
        cnt = 0
        Dim k As Integer
        For k = startSlides(i) To endSlides(i)
            cnt = cnt + 1
        Next k
        
        Sections(i).SlideCount = cnt
        TotalContentSlides = TotalContentSlides + cnt
    Next i
End Sub

' ============================================================================
' Count slides before a given index (helper)
' ============================================================================
Private Function CountContentSlidesBefore(ppt As Presentation, slideIdx As Integer) As Integer
    Dim count As Integer
    count = 0
    Dim i As Integer
    For i = 1 To slideIdx - 1
        count = count + 1
    Next i
    CountContentSlidesBefore = count
End Function

' ============================================================================
' Read manual mark from slide notes
' ============================================================================
Private Sub ReadManualMark(sld As slide, ByRef secNum As Integer, _
                            ByRef isStart As Boolean, ByRef isEnd As Boolean)
    secNum = 0
    isStart = False
    isEnd = False
    
    On Error Resume Next
    If Not sld.HasNotesPage Then Exit Sub
    
    Dim notesText As String
    notesText = sld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
    
    Dim tagStart As String
    Dim tagEnd As String
    tagStart = "<!-- " & SECTION_START_TAG & ":"
    tagEnd = "<!-- " & SECTION_END_TAG & ":"
    
    Dim pos As Integer
    Dim valEnd As Integer
    
    pos = InStr(1, notesText, tagStart, vbTextCompare)
    If pos > 0 Then
        isStart = True
        pos = pos + Len(tagStart)
        valEnd = InStr(pos, notesText, " -->")
        If valEnd > 0 Then
            secNum = CInt(Trim(Mid(notesText, pos, valEnd - pos)))
        End If
        Exit Sub
    End If
    
    pos = InStr(1, notesText, tagEnd, vbTextCompare)
    If pos > 0 Then
        isEnd = True
        pos = pos + Len(tagEnd)
        valEnd = InStr(pos, notesText, " -->")
        If valEnd > 0 Then
            secNum = CInt(Trim(Mid(notesText, pos, valEnd - pos)))
        End If
    End If
End Sub

' ============================================================================
' Get content slide number for a given slide index
' ============================================================================
Private Function GetContentSlideNum(slideIndex As Integer) As Integer
    Dim count As Integer
    count = 0
    Dim i As Integer
    For i = 1 To slideIndex
        count = count + 1
    Next i
    GetContentSlideNum = count
End Function

' ============================================================================
' Find which section a content slide belongs to (0-based)
' ============================================================================
Private Function FindSection(contentNum As Integer) As Integer
    Dim i As Integer
    For i = 0 To SectionCount - 1
        If contentNum >= Sections(i).StartSlide And _
           contentNum <= Sections(i).StartSlide + Sections(i).SlideCount - 1 Then
            FindSection = i
            Exit Function
        End If
    Next i
    FindSection = SectionCount - 1
End Function

' ============================================================================
' Calculate progress within a section (0.0 to 1.0)
' ============================================================================
Private Function CalcProgress(contentNum As Integer, secIdx As Integer) As Single
    If secIdx < 0 Or secIdx >= SectionCount Then
        CalcProgress = 1
        Exit Function
    End If
    
    Dim offset As Integer
    offset = contentNum - Sections(secIdx).StartSlide
    Dim total As Integer
    total = Sections(secIdx).SlideCount
    
    If total <= 1 Then
        CalcProgress = 1
    Else
        CalcProgress = (offset + 1) / total
    End If
End Function

' ============================================================================
' Draw progress bar on one slide
' ============================================================================
Private Sub DrawProgressBar(sld As slide, slideIndex As Integer)
    If SectionCount = 0 Then Exit Sub
    
    Dim contentNum As Integer
    contentNum = GetContentSlideNum(slideIndex)
    If contentNum <= 0 Then Exit Sub
    
    Dim secIdx As Integer
    secIdx = FindSection(contentNum)
    
    Dim progress As Single
    progress = CalcProgress(contentNum, secIdx)
    
    Call RemoveProgressBar(sld)
    
    Dim sWidth As Single
    Dim sHeight As Single
    sWidth = ActivePresentation.PageSetup.SlideWidth
    sHeight = ActivePresentation.PageSetup.SlideHeight
    
    Dim barLeft As Single
    Dim barWidth As Single
    Dim barTop As Single
    barLeft = BAR_LEFT_MARGIN
    barWidth = sWidth - BAR_LEFT_MARGIN - BAR_RIGHT_MARGIN
    barTop = sHeight - BAR_BOTTOM_MARGIN - BAR_HEIGHT
    
    Dim gapTotal As Single
    gapTotal = (SectionCount - 1) * SEGMENT_GAP
    Dim usableWidth As Single
    usableWidth = barWidth - gapTotal
    
    Dim segWidths() As Single
    ReDim segWidths(0 To SectionCount - 1)
    
    Dim i As Integer
    For i = 0 To SectionCount - 1
        segWidths(i) = (Sections(i).SlideCount / TotalContentSlides) * usableWidth
    Next i
    
    Dim xPos As Single
    xPos = barLeft
    
    For i = 0 To SectionCount - 1
        Dim bg As Shape
        Set bg = sld.Shapes.AddShape(msoShapeRectangle, xPos, barTop, segWidths(i), BAR_HEIGHT)
        bg.Name = PROGRESS_BAR_BG_NAME & "_" & CStr(i + 1)
        bg.Fill.ForeColor.RGB = RGB(COLOR_GRAY_R, COLOR_GRAY_G, COLOR_GRAY_B)
        bg.Line.Visible = msoFalse
        
        Dim fw As Single
        Dim fc As Long
        
        If i < secIdx Then
            fw = segWidths(i)
            fc = RGB(COLOR_DIMMED_R, COLOR_DIMMED_G, COLOR_DIMMED_B)
        ElseIf i = secIdx Then
            fw = segWidths(i) * progress
            fc = RGB(COLOR_ACCENT_R, COLOR_ACCENT_G, COLOR_ACCENT_B)
        Else
            fw = 0
            fc = 0
        End If
        
        If fw > 0.5 Then
            Dim fill As Shape
            Set fill = sld.Shapes.AddShape(msoShapeRectangle, xPos, barTop, fw, BAR_HEIGHT)
            fill.Name = PROGRESS_BAR_NAME & "_" & CStr(i + 1)
            fill.Fill.ForeColor.RGB = fc
            fill.Line.Visible = msoFalse
        End If
        
        xPos = xPos + segWidths(i) + SEGMENT_GAP
    Next i
    
    ' Page number: cumulative position / total
    Dim posInAll As Integer
    posInAll = 0
    Dim jj As Integer
    For jj = 0 To secIdx - 1
        posInAll = posInAll + Sections(jj).SlideCount
    Next jj
    posInAll = posInAll + (contentNum - Sections(secIdx).StartSlide + 1)
    
    Dim pnX As Single
    pnX = barLeft + barWidth + 5
    Dim pn As Shape
    Set pn = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, pnX, barTop - 2, BAR_RIGHT_MARGIN - 10, BAR_HEIGHT + 4)
    pn.Name = PROGRESS_BAR_NAME & "_PN"
    pn.TextFrame.TextRange.Text = CStr(posInAll) & " / " & CStr(TotalContentSlides)
    pn.TextFrame.TextRange.Font.Size = 9
    pn.TextFrame.TextRange.Font.Name = "Arial"
    pn.TextFrame.TextRange.Font.Color.RGB = RGB(COLOR_TEXT_R, COLOR_TEXT_G, COLOR_TEXT_B)
    pn.TextFrame.VerticalAnchor = msoAnchorMiddle
    pn.Line.Visible = msoFalse
    pn.Fill.Visible = msoFalse
End Sub

' ============================================================================
' Remove progress bar shapes from a slide
' ============================================================================
Private Sub RemoveProgressBar(sld As slide)
    Dim i As Integer
    For i = sld.Shapes.Count To 1 Step -1
        Dim nm As String
        nm = sld.Shapes(i).Name
        If Left(nm, Len(PROGRESS_BAR_NAME)) = PROGRESS_BAR_NAME Or _
           Left(nm, Len(PROGRESS_BAR_BG_NAME)) = PROGRESS_BAR_BG_NAME Then
            sld.Shapes(i).Delete
        End If
    Next i
End Sub

' ============================================================================
' Write mark to slide notes
' ============================================================================
Private Sub WriteMark(sld As slide, tag As String, secNum As Integer)
    On Error Resume Next
    Call ClearMark(sld)
    
    Dim notesText As String
    If sld.HasNotesPage Then
        notesText = sld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
    Else
        notesText = ""
    End If
    
    Dim mark As String
    mark = "<!-- " & tag & ":" & CStr(secNum) & " -->"
    
    If Len(notesText) > 0 Then
        notesText = notesText & vbCrLf
    End If
    notesText = notesText & mark
    
    sld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = notesText
End Sub

' ============================================================================
' Clear mark from slide notes
' ============================================================================
Private Sub ClearMark(sld As slide)
    On Error Resume Next
    If Not sld.HasNotesPage Then Exit Sub
    
    Dim notesText As String
    notesText = sld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
    
    Dim p1 As Integer
    Dim p2 As Integer
    
    Do
        p1 = InStr(1, notesText, "<!-- " & SECTION_START_TAG & ":", vbTextCompare)
        If p1 = 0 Then Exit Do
        p2 = InStr(p1, notesText, "-->")
        If p2 = 0 Then Exit Do
        p2 = p2 + 3
        notesText = Left(notesText, p1 - 1) & Mid(notesText, p2)
    Loop
    
    Do
        p1 = InStr(1, notesText, "<!-- " & SECTION_END_TAG & ":", vbTextCompare)
        If p1 = 0 Then Exit Do
        p2 = InStr(p1, notesText, "-->")
        If p2 = 0 Then Exit Do
        p2 = p2 + 3
        notesText = Left(notesText, p1 - 1) & Mid(notesText, p2)
    Loop
    
    Do While InStr(notesText, vbCrLf & vbCrLf) > 0
        notesText = Replace(notesText, vbCrLf & vbCrLf, vbCrLf)
    Loop
    notesText = Trim(notesText)
    
    sld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = notesText
End Sub
