' ============================================================================
' 分段进度条 - PowerPoint VBA
' 灵感来自 Beamer Shibui 主题
' ============================================================================

Option Explicit

' ============================================================================
' 配置常量
' ============================================================================
Private Const PROGRESS_BAR_NAME As String = "ShibuiProgressBar"
Private Const PROGRESS_BAR_BG_NAME As String = "ShibuiProgressBar_BG"
Private Const SECTION_DIVIDER_LAYOUT As String = "Section Divider"
Private Const SECTION_MARKER_SHAPE As String = "SectionMarker"

' 进度条位置（单位：磅）
Private Const BAR_BOTTOM_MARGIN As Single = 20
Private Const BAR_HEIGHT As Single = 6
Private Const BAR_LEFT_MARGIN As Single = 50
Private Const BAR_RIGHT_MARGIN As Single = 100
Private Const SEGMENT_GAP As Single = 3

' 颜色配置（RGB）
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
' 数据结构（数组下界固定为0）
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
' 主入口：更新所有幻灯片的进度条
' ============================================================================
Public Sub UpdateAllProgressBars()
    Dim ppt As Presentation
    Set ppt = ActivePresentation
    
    Call ScanSections(ppt)
    
    If SectionCount = 0 Then
        MsgBox "没有找到任何内容幻灯片！", vbExclamation
        Exit Sub
    End If
    
    Dim i As Integer
    Dim sld As slide
    
    For i = 1 To ppt.Slides.Count
        Set sld = ppt.Slides(i)
        
        If Not IsTitleSlide(sld) And Not IsSectionDivider(sld) Then
            Call UpdateSlideProgressBar(sld, i)
        Else
            Call RemoveProgressBar(sld)
        End If
    Next i
    
    MsgBox "进度条更新完成！" & vbCrLf & _
           "共 " & SectionCount & " 个章节，" & TotalContentSlides & " 页内容。", vbInformation
End Sub

' ============================================================================
' 扫描并识别所有章节
' ============================================================================
Private Sub ScanSections(ppt As Presentation)
    SectionCount = 0
    TotalContentSlides = 0
    ReDim Sections(0)
    
    ' 第一遍：统计总内容页数
    Dim i As Integer
    Dim sld As slide
    
    For i = 1 To ppt.Slides.Count
        Set sld = ppt.Slides(i)
        If Not IsTitleSlide(sld) And Not IsSectionDivider(sld) Then
            TotalContentSlides = TotalContentSlides + 1
        End If
    Next i
    
    If TotalContentSlides = 0 Then Exit Sub
    
    ' 第二遍：收集章节分隔页信息
    Dim sectionIndices() As Integer
    Dim sectionNames() As String
    Dim foundSections As Integer
    
    foundSections = 0
    ReDim sectionIndices(0)
    ReDim sectionNames(0)
    
    For i = 1 To ppt.Slides.Count
        Set sld = ppt.Slides(i)
        If IsSectionDivider(sld) Then
            foundSections = foundSections + 1
            ReDim Preserve sectionIndices(0 To foundSections - 1)
            ReDim Preserve sectionNames(0 To foundSections - 1)
            sectionIndices(foundSections - 1) = i
            sectionNames(foundSections - 1) = GetSectionName(sld)
        End If
    Next i
    
    ' 构建章节数组
    If foundSections = 0 Then
        ' 没有章节分隔页：创建一个默认章节
        SectionCount = 1
        ReDim Sections(0 To 0)
        Sections(0).Name = "Content"
        Sections(0).StartSlide = 1
        Sections(0).SlideCount = TotalContentSlides
    Else
        ' 有章节分隔页
        SectionCount = foundSections
        ReDim Sections(0 To SectionCount - 1)
        
        Dim prevContentCount As Integer
        prevContentCount = 0
        
        For i = 0 To foundSections - 1
            Sections(i).Name = sectionNames(i)
            Sections(i).StartSlide = prevContentCount + 1
            
            Dim contentBefore As Integer
            contentBefore = CountContentSlidesBefore(ppt, sectionIndices(i))
            
            If i < foundSections - 1 Then
                Dim contentBeforeNext As Integer
                contentBeforeNext = CountContentSlidesBefore(ppt, sectionIndices(i + 1))
                Sections(i).SlideCount = contentBeforeNext - contentBefore
            Else
                Sections(i).SlideCount = TotalContentSlides - contentBefore
            End If
            
            prevContentCount = contentBefore
        Next i
    End If
End Sub

' ============================================================================
' 辅助函数：统计指定幻灯片之前的内容页数
' ============================================================================
Private Function CountContentSlidesBefore(ppt As Presentation, ByVal beforeSlideIndex As Integer) As Integer
    Dim count As Integer
    Dim i As Integer
    Dim sld As slide
    
    count = 0
    For i = 1 To beforeSlideIndex - 1
        Set sld = ppt.Slides(i)
        If Not IsTitleSlide(sld) And Not IsSectionDivider(sld) Then
            count = count + 1
        End If
    Next i
    
    CountContentSlidesBefore = count
End Function

' ============================================================================
' 判断是否为标题页
' ============================================================================
Private Function IsTitleSlide(sld As slide) As Boolean
    On Error Resume Next
    
    ' 方法1：布局名称包含"Title"
    Dim layoutName As String
    layoutName = sld.CustomLayout.Name
    If InStr(1, layoutName, "Title", vbTextCompare) > 0 Then
        IsTitleSlide = True
        Exit Function
    End If
    
    ' 方法2：第一页且有标题占位符
    If sld.SlideIndex = 1 Then
        Dim shp As Shape
        For Each shp In sld.Shapes
            If shp.Type = msoPlaceholder Then
                If shp.PlaceholderFormat.Type = ppPlaceholderTitle Then
                    IsTitleSlide = True
                    Exit Function
                End If
            End If
        Next shp
    End If
    
    IsTitleSlide = False
End Function

' ============================================================================
' 判断是否为章节分隔页
' ============================================================================
Private Function IsSectionDivider(sld As slide) As Boolean
    On Error Resume Next
    
    ' 方法1：布局名称
    Dim layoutName As String
    layoutName = sld.CustomLayout.Name
    If InStr(1, layoutName, SECTION_DIVIDER_LAYOUT, vbTextCompare) > 0 Then
        IsSectionDivider = True
        Exit Function
    End If
    
    ' 方法2：章节标记形状
    Dim shp As Shape
    For Each shp In sld.Shapes
        If shp.Name = SECTION_MARKER_SHAPE Then
            IsSectionDivider = True
            Exit Function
        End If
    Next shp
    
    ' 方法3：备注标记
    If sld.HasNotesPage Then
        Dim notesText As String
        notesText = sld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
        If InStr(1, notesText, "<!-- SECTION", vbTextCompare) > 0 Then
            IsSectionDivider = True
            Exit Function
        End If
    End If
    
    IsSectionDivider = False
End Function

' ============================================================================
' 获取章节名称
' ============================================================================
Private Function GetSectionName(sld As slide) As String
    On Error Resume Next
    
    Dim shp As Shape
    
    ' 从形状获取
    For Each shp In sld.Shapes
        If shp.HasTextFrame Then
            If shp.TextFrame.HasText Then
                Dim txt As String
                txt = Trim(shp.TextFrame.TextRange.Text)
                If Len(txt) > 0 And Len(txt) < 50 Then
                    GetSectionName = txt
                    Exit Function
                End If
            End If
        End If
    Next shp
    
    ' 从备注获取
    If sld.HasNotesPage Then
        Dim notesText As String
        notesText = sld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
        
        Dim startPos As Integer
        Dim endPos As Integer
        startPos = InStr(1, notesText, "<!-- SECTION:", vbTextCompare)
        If startPos > 0 Then
            startPos = startPos + 13
            endPos = InStr(startPos, notesText, "-->")
            If endPos > 0 Then
                GetSectionName = Trim(Mid(notesText, startPos, endPos - startPos))
                Exit Function
            End If
        End If
    End If
    
    GetSectionName = "Section " & (SectionCount + 1)
End Function

' ============================================================================
' 获取幻灯片在内容中的序号
' ============================================================================
Private Function GetContentSlideNumber(slideIndex As Integer) As Integer
    Dim count As Integer
    Dim i As Integer
    Dim sld As slide
    
    count = 0
    For i = 1 To slideIndex
        Set sld = ActivePresentation.Slides(i)
        If Not IsTitleSlide(sld) And Not IsSectionDivider(sld) Then
            count = count + 1
        End If
        If i = slideIndex Then
            GetContentSlideNumber = count
            Exit Function
        End If
    Next i
    
    GetContentSlideNumber = count
End Function

' ============================================================================
' 确定当前章节索引（返回0-based）
' ============================================================================
Private Function GetCurrentSection(contentSlideNum As Integer) As Integer
    Dim i As Integer
    
    For i = 0 To SectionCount - 1
        If contentSlideNum >= Sections(i).StartSlide And _
           contentSlideNum < Sections(i).StartSlide + Sections(i).SlideCount Then
            GetCurrentSection = i
            Exit Function
        End If
    Next i
    
    GetCurrentSection = SectionCount - 1
End Function

' ============================================================================
' 计算章节内进度（0到1）
' ============================================================================
Private Function GetSectionProgress(contentSlideNum As Integer, sectionIdx As Integer) As Single
    If sectionIdx < 0 Or sectionIdx >= SectionCount Then
        GetSectionProgress = 1
        Exit Function
    End If
    
    Dim intoSection As Integer
    intoSection = contentSlideNum - Sections(sectionIdx).StartSlide + 1
    Dim totalInSection As Integer
    totalInSection = Sections(sectionIdx).SlideCount
    
    If totalInSection <= 1 Then
        GetSectionProgress = 1
    Else
        GetSectionProgress = intoSection / totalInSection
    End If
End Function

' ============================================================================
' 更新单个幻灯片的进度条
' ============================================================================
Private Sub UpdateSlideProgressBar(sld As slide, slideIndex As Integer)
    If SectionCount = 0 Then Exit Sub
    
    Dim contentSlideNum As Integer
    contentSlideNum = GetContentSlideNumber(slideIndex)
    
    If contentSlideNum <= 0 Then Exit Sub
    
    Dim currentSection As Integer
    currentSection = GetCurrentSection(contentSlideNum)
    
    Dim sectionProgress As Single
    sectionProgress = GetSectionProgress(contentSlideNum, currentSection)
    
    Call RemoveProgressBar(sld)
    Call CreateSegmentedProgressBar(sld, contentSlideNum, currentSection, sectionProgress)
End Sub

' ============================================================================
' 创建分段进度条
' ============================================================================
Private Sub CreateSegmentedProgressBar(sld As slide, contentSlideNum As Integer, _
                                        currentSection As Integer, sectionProgress As Single)
    If SectionCount = 0 Or TotalContentSlides = 0 Then Exit Sub
    
    Dim slideWidth As Single
    Dim slideHeight As Single
    slideWidth = ActivePresentation.PageSetup.SlideWidth
    slideHeight = ActivePresentation.PageSetup.SlideHeight
    
    Dim barTop As Single
    Dim barLeft As Single
    Dim barWidth As Single
    
    barLeft = BAR_LEFT_MARGIN
    barWidth = slideWidth - BAR_LEFT_MARGIN - BAR_RIGHT_MARGIN
    barTop = slideHeight - BAR_BOTTOM_MARGIN - BAR_HEIGHT
    
    ' 计算每段宽度
    Dim totalGapWidth As Single
    totalGapWidth = (SectionCount - 1) * SEGMENT_GAP
    Dim availableWidth As Single
    availableWidth = barWidth - totalGapWidth
    
    Dim segmentWidths() As Single
    ReDim segmentWidths(0 To SectionCount - 1)
    
    Dim i As Integer
    For i = 0 To SectionCount - 1
        segmentWidths(i) = (Sections(i).SlideCount / TotalContentSlides) * availableWidth
    Next i
    
    ' 绘制每段
    Dim currentX As Single
    currentX = barLeft
    
    For i = 0 To SectionCount - 1
        ' 背景段（灰色）
        Dim bgShape As Shape
        Set bgShape = sld.Shapes.AddShape(msoShapeRectangle, currentX, barTop, segmentWidths(i), BAR_HEIGHT)
        bgShape.Name = PROGRESS_BAR_BG_NAME & "_" & (i + 1)
        bgShape.Fill.ForeColor.RGB = RGB(COLOR_GRAY_R, COLOR_GRAY_G, COLOR_GRAY_B)
        bgShape.Line.Visible = msoFalse
        
        ' 填充段
        Dim fillWidth As Single
        Dim fillColor As Long
        
        If i < currentSection Then
            ' 已完成章节 - 淡化强调色
            fillWidth = segmentWidths(i)
            fillColor = RGB(COLOR_DIMMED_R, COLOR_DIMMED_G, COLOR_DIMMED_B)
        ElseIf i = currentSection Then
            ' 当前章节 - 部分填充
            fillWidth = segmentWidths(i) * sectionProgress
            fillColor = RGB(COLOR_ACCENT_R, COLOR_ACCENT_G, COLOR_ACCENT_B)
        Else
            ' 未来章节 - 不填充
            fillWidth = 0
        End If
        
        If fillWidth > 0 Then
            Dim fillShape As Shape
            Set fillShape = sld.Shapes.AddShape(msoShapeRectangle, currentX, barTop, fillWidth, BAR_HEIGHT)
            fillShape.Name = PROGRESS_BAR_NAME & "_" & (i + 1)
            fillShape.Fill.ForeColor.RGB = fillColor
            fillShape.Line.Visible = msoFalse
        End If
        
        currentX = currentX + segmentWidths(i) + SEGMENT_GAP
    Next i
    
    ' 页码
    Dim pageNumShape As Shape
    Set pageNumShape = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, _
        currentX + 5, barTop - 2, BAR_RIGHT_MARGIN - 10, BAR_HEIGHT + 4)
    pageNumShape.Name = PROGRESS_BAR_NAME & "_PageNum"
    pageNumShape.TextFrame.TextRange.Text = contentSlideNum & " / " & TotalContentSlides
    pageNumShape.TextFrame.TextRange.Font.Size = 9
    pageNumShape.TextFrame.TextRange.Font.Name = "Arial"
    pageNumShape.TextFrame.TextRange.Font.Color.RGB = RGB(COLOR_TEXT_R, COLOR_TEXT_G, COLOR_TEXT_B)
    pageNumShape.TextFrame.VerticalAnchor = msoAnchorMiddle
    pageNumShape.Line.Visible = msoFalse
    pageNumShape.Fill.Visible = msoFalse
End Sub

' ============================================================================
' 删除进度条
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
' 清除所有进度条
' ============================================================================
Public Sub ClearAllProgressBars()
    Dim sld As slide
    For Each sld In ActivePresentation.Slides
        Call RemoveProgressBar(sld)
    Next sld
    MsgBox "所有进度条已清除！", vbInformation
End Sub

' ============================================================================
' 调试：显示章节结构
' ============================================================================
Public Sub DebugShowSections()
    Call ScanSections(ActivePresentation)
    
    Dim msg As String
    Dim i As Integer
    
    msg = "章节结构分析：" & vbCrLf & vbCrLf
    msg = msg & "总内容页数: " & TotalContentSlides & vbCrLf & vbCrLf
    
    For i = 0 To SectionCount - 1
        msg = msg & "章节 " & (i + 1) & ": " & Sections(i).Name & vbCrLf
        msg = msg & "  起始: " & Sections(i).StartSlide & vbCrLf
        msg = msg & "  页数: " & Sections(i).SlideCount & vbCrLf & vbCrLf
    Next i
    
    MsgBox msg, vbInformation, "调试信息"
End Sub
