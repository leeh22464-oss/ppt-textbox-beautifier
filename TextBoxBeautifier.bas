Option Explicit

'=====================================================
' 文本框美化工具（PowerPoint / WPS VBA）
' 用法：在幻灯片中选中一个文本框或形状，点击功能区
'       「文本框美化」选项卡里的样式按钮即可一键美化。
' 说明：插件会读取所选形状的位置与文字，重建一套装饰
'       组合，并把文字放回对应位置。可用 Ctrl+Z 撤销。
'=====================================================

' ---------- 可调参数 ----------
' 水平渐变角度。若渐变颜色方向与预期相反，把 0 改成 180。
Private Const GRAD_ANGLE As Single = 0

' 颜色（与教程一致）
'   渐变起点 #C0818C  -> RGB(192, 129, 140)
'   渐变终点 #8D4D62  -> RGB(141, 77, 98)
'   卡片底色 #F3EAE5  -> RGB(243, 234, 229)
'   卡片描边 #DEB8B3  -> RGB(222, 184, 179)
'   深色     #814A5C  -> RGB(129, 74, 92)

'=====================================================
' 功能区按钮入口（Public，供 customUI 回调）
'=====================================================
Public Sub ApplyStyle1()
    ApplyBeautify 1
End Sub

Public Sub ApplyStyle2()
    ApplyBeautify 2
End Sub

Public Sub ApplyStyle3()
    ApplyBeautify 3
End Sub

Public Sub ApplyStyle4()
    ApplyBeautify 4
End Sub

'=====================================================
' 文本信息结构
'=====================================================
Private Type TextInfo
    HasText As Boolean
    Content As String
    FontName As String
    FontSize As Single
    FontBold As Long
    FontItalic As Long
    Align As Long
End Type

'=====================================================
' 主流程
'=====================================================
Private Sub ApplyBeautify(ByVal styleIndex As Long)
    On Error GoTo ErrHandler

    Dim baseShape As Shape
    Set baseShape = GetSelectedShape()
    If baseShape Is Nothing Then Exit Sub

    Dim sld As Slide
    On Error Resume Next
    Set sld = ActiveWindow.View.Slide
    On Error GoTo ErrHandler
    If sld Is Nothing Then
        MsgBox "请在普通视图下选中形状后再操作。", vbExclamation, "文本框美化"
        Exit Sub
    End If

    Dim x As Single, y As Single, w As Single, h As Single
    x = baseShape.Left
    y = baseShape.Top
    w = baseShape.Width
    h = baseShape.Height
    If w < 5 Or h < 5 Then
        MsgBox "所选形状太小，无法美化。", vbExclamation, "文本框美化"
        Exit Sub
    End If

    Dim ti As TextInfo
    ti = CaptureText(baseShape)

    baseShape.Delete

    Select Case styleIndex
        Case 1: BuildStyle1 sld, x, y, w, h, ti
        Case 2: BuildStyle2 sld, x, y, w, h, ti
        Case 3: BuildStyle3 sld, x, y, w, h, ti
        Case 4: BuildStyle4 sld, x, y, w, h, ti
    End Select

    Exit Sub
ErrHandler:
    MsgBox "应用样式失败：" & Err.Description & vbCrLf & _
           "（可按 Ctrl+Z 撤销本次操作）", vbCritical, "文本框美化"
End Sub

'=====================================================
' 取当前选中的唯一形状
'=====================================================
Private Function GetSelectedShape() As Shape
    On Error Resume Next
    If ActiveWindow.Selection.Type = ppSelectionShapes Then
        If ActiveWindow.Selection.ShapeRange.Count = 1 Then
            Dim sh As Shape
            Set sh = ActiveWindow.Selection.ShapeRange(1)
            If sh.HasTextFrame = msoTrue Then
                Set GetSelectedShape = sh
            Else
                MsgBox "请选择文本框或带文字的形状。", vbExclamation, "文本框美化"
            End If
        Else
            MsgBox "请只选中一个形状。", vbExclamation, "文本框美化"
        End If
    Else
        MsgBox "请先选中一个形状。", vbExclamation, "文本框美化"
    End If
    On Error GoTo 0
End Function

'=====================================================
' 读取文字与字体（尽力而为，混合字体时取默认）
'=====================================================
Private Function CaptureText(ByVal sh As Shape) As TextInfo
    Dim ti As TextInfo
    ti.HasText = False
    ti.Content = ""
    ti.FontName = ""
    ti.FontSize = 0
    ti.FontBold = -2
    ti.FontItalic = -2
    ti.Align = -2

    If sh.HasTextFrame = msoTrue Then
        If sh.TextFrame.HasText = msoTrue Then
            Dim tr As TextRange
            Set tr = sh.TextFrame.TextRange
            ti.HasText = True
            ti.Content = tr.Text

            On Error Resume Next
            ti.FontName = tr.Font.Name
            Dim fs As Single
            fs = tr.Font.Size
            If fs >= 1 And fs <= 300 Then ti.FontSize = fs
            Dim bd As Long, it As Long, al As Long
            bd = tr.Font.Bold
            it = tr.Font.Italic
            al = tr.ParagraphFormat.Alignment
            If bd <> -2 Then ti.FontBold = bd
            If it <> -2 Then ti.FontItalic = it
            If al >= 1 And al <= 6 Then ti.Align = al
            On Error GoTo 0
        End If
    End If

    CaptureText = ti
End Function

'=====================================================
' 样式 1：叠放卡片（渐变底 + 米色卡 + 圆/圆环点缀）
'=====================================================
Private Sub BuildStyle1(ByVal sld As Slide, ByVal x As Single, ByVal y As Single, _
                        ByVal w As Single, ByVal h As Single, ByVal ti As TextInfo)
    Dim mn As Single
    mn = MinSingle(w, h)

    ' 底层渐变圆角矩形（向左下错位）
    Dim g As Shape
    Set g = AddAuto(sld, msoShapeRoundedRectangle, x - 0.05 * w, y + 0.06 * h, w, h)
    g.Adjustments(1) = 0.12
    SetTwoColorGradient g, RGB(192, 129, 140), RGB(141, 77, 98), GRAD_ANGLE

    ' 圆环（右上角，压在卡片下方）
    Dim ringSize As Single
    ringSize = 0.32 * mn
    Dim ring As Shape
    Set ring = AddAuto(sld, msoShapeDonut, x + w - ringSize * 0.62, y + 0.01 * h, ringSize, ringSize)
    SetTwoColorGradient ring, RGB(192, 129, 140), RGB(141, 77, 98), GRAD_ANGLE

    ' 主卡片（米色底 + 细描边 + 文字）
    Dim card As Shape
    Set card = AddAuto(sld, msoShapeRoundedRectangle, x, y, w, h)
    card.Adjustments(1) = 0.10
    SetSolidFill card, RGB(243, 234, 229)
    SetLine card, RGB(222, 184, 179), 1
    ApplyText card, ti, RGB(141, 77, 98), 0, msoAnchorTop, ti.Align

    ' 渐变小圆（最上层，压右上角）
    Dim cd As Single
    cd = 0.17 * mn
    Dim circ As Shape
    Set circ = AddAuto(sld, msoShapeOval, x + w - cd * 0.72, y + 0.05 * h, cd, cd)
    SetTwoColorGradient circ, RGB(192, 129, 140), RGB(141, 77, 98), GRAD_ANGLE
End Sub

'=====================================================
' 样式 2：互锁标签卡片（顶部渐变标签条 + 右下深色标签）
'=====================================================
Private Sub BuildStyle2(ByVal sld As Slide, ByVal x As Single, ByVal y As Single, _
                        ByVal w As Single, ByVal h As Single, ByVal ti As TextInfo)
    ' 主卡片
    Dim card As Shape
    Set card = AddAuto(sld, msoShapeRoundedRectangle, x, y, w, h)
    card.Adjustments(1) = 0.10
    SetSolidFill card, RGB(243, 234, 229)
    SetLine card, RGB(222, 184, 179), 1

    ' 顶部渐变标签条（向左上探出）
    Dim barW As Single, barH As Single
    barW = 0.66 * w
    barH = 0.30 * h
    Dim barX As Single, barY As Single
    barX = x - 0.03 * w
    barY = y - 0.06 * h
    Dim bar As Shape
    Set bar = AddAuto(sld, msoShapeRoundedRectangle, barX, barY, barW, barH)
    bar.Adjustments(1) = 0.20
    SetTwoColorGradient bar, RGB(192, 129, 140), RGB(141, 77, 98), GRAD_ANGLE

    ' 标签条右端深色直角三角
    Dim tri As Shape
    Set tri = AddAuto(sld, msoShapeRightTriangle, barX + barW - barH * 0.18, barY, barH, barH)
    tri.Rotation = 90
    SetSolidFill tri, RGB(129, 74, 92)

    ApplyText bar, ti, RGB(255, 255, 255), barH * 0.62, msoAnchorMiddle, ppAlignCenter

    ' 右下角深色小标签（向右下探出）
    Dim tabW As Single, tabH As Single
    tabW = 0.36 * w
    tabH = 0.24 * h
    Dim tab As Shape
    Set tab = AddAuto(sld, msoShapeRoundedRectangle, _
                      x + w - tabW + 0.04 * w, y + h - tabH + 0.05 * h, tabW, tabH)
    tab.Adjustments(1) = 0.16
    SetSolidFill tab, RGB(129, 74, 92)
    SetLine tab, RGB(222, 184, 179), 0.75
End Sub

'=====================================================
' 样式 3：帽檐叠放（上圆角标签条叠放，文字在上层）
'=====================================================
Private Sub BuildStyle3(ByVal sld As Slide, ByVal x As Single, ByVal y As Single, _
                        ByVal w As Single, ByVal h As Single, ByVal ti As TextInfo)
    ' 主卡片
    Dim card As Shape
    Set card = AddAuto(sld, msoShapeRoundedRectangle, x, y, w, h)
    card.Adjustments(1) = 0.10
    SetSolidFill card, RGB(243, 234, 229)
    SetLine card, RGB(222, 184, 179), 1

    Dim capH As Single
    capH = 0.36 * h

    ' 下层深色帽檐
    Dim capD As Shape
    Set capD = AddAuto(sld, msoShapeRound2SameRectangle, x, y - 0.02 * h, w, capH)
    SetSolidFill capD, RGB(129, 74, 92)

    ' 上层渐变帽檐（向上错位露出边缘）
    Dim capG As Shape
    Set capG = AddAuto(sld, msoShapeRound2SameRectangle, x, y - 0.06 * h, w, capH)
    SetTwoColorGradient capG, RGB(192, 129, 140), RGB(141, 77, 98), GRAD_ANGLE
    ApplyText capG, ti, RGB(255, 255, 255), capH * 0.55, msoAnchorMiddle, ppAlignCenter
End Sub

'=====================================================
' 样式 4：底部卡槽（椭圆剪除出凹弧 + 阴影）
'=====================================================
Private Sub BuildStyle4(ByVal sld As Slide, ByVal x As Single, ByVal y As Single, _
                        ByVal w As Single, ByVal h As Single, ByVal ti As TextInfo)
    ' 主卡片
    Dim card As Shape
    Set card = AddAuto(sld, msoShapeRoundedRectangle, x, y, w, h)
    card.Adjustments(1) = 0.10
    SetSolidFill card, RGB(243, 234, 229)
    SetLine card, RGB(222, 184, 179), 1

    ' 卡槽矩形（临时纯色，合并后改渐变）
    Dim slotH As Single, slotW As Single
    slotH = 0.38 * h
    slotW = w * 0.98
    Dim slotX As Single, slotY As Single
    slotX = x + 0.01 * w
    slotY = y + h - slotH * 0.72
    Dim slotRect As Shape
    Set slotRect = AddAuto(sld, msoShapeRoundedRectangle, slotX, slotY, slotW, slotH)
    slotRect.Adjustments(1) = 0.18
    SetSolidFill slotRect, RGB(129, 74, 92)

    ' 椭圆：用于剪除出凹弧
    Dim ellW As Single, ellH As Single
    ellW = slotW * 0.55
    ellH = slotH * 0.95
    Dim ellX As Single, ellY As Single
    ellX = slotX + slotW * 0.225
    ellY = slotY - ellH * 0.50
    Dim ell As Shape
    Set ell = AddAuto(sld, msoShapeOval, ellX, ellY, ellW, ellH)

    Dim slot As Shape
    Set slot = MergeSubtract(slotRect, ell)
    If slot Is Nothing Then
        ' 降级：合并失败时直接用矩形
        ell.Delete
        Set slot = slotRect
    Else
        SetTwoColorGradient slot, RGB(192, 129, 140), RGB(129, 74, 92), 90
    End If

    ' 阴影
    On Error Resume Next
    With slot.Shadow
        .Visible = msoTrue
        .ForeColor.RGB = RGB(70, 35, 45)
        .Transparency = 0.55
        .Size = 8
        .Blur = 6
        .OffsetX = 0
        .OffsetY = 3
    End With
    On Error GoTo 0

    ApplyText slot, ti, RGB(255, 255, 255), slotH * 0.62, msoAnchorMiddle, ppAlignCenter
End Sub

'=====================================================
' 合并形状：从 primary 中减去 cut（剪除）
' 失败返回 Nothing（WPS 等不支持时走降级）
'=====================================================
Private Function MergeSubtract(ByVal primaryShape As Shape, ByVal cutShape As Shape) As Shape
    On Error GoTo MergeFail
    primaryShape.Select
    cutShape.Select False
    ActiveWindow.Selection.ShapeRange.MergeShapes msoMergeSubtract, primaryShape
    If ActiveWindow.Selection.ShapeRange.Count >= 1 Then
        Set MergeSubtract = ActiveWindow.Selection.ShapeRange(1)
    End If
    Exit Function
MergeFail:
    Set MergeSubtract = Nothing
End Function

'=====================================================
' 基础助手
'=====================================================
Private Function AddAuto(ByVal sld As Slide, ByVal shType As MsoAutoShapeType, _
                          ByVal x As Single, ByVal y As Single, _
                          ByVal w As Single, ByVal h As Single) As Shape
    Set AddAuto = sld.Shapes.AddShape(shType, x, y, w, h)
End Function

Private Sub SetSolidFill(ByVal sh As Shape, ByVal clr As Long)
    With sh.Fill
        .Visible = msoTrue
        .Solid
        .ForeColor.RGB = clr
    End With
End Sub

Private Sub SetTwoColorGradient(ByVal sh As Shape, ByVal c1 As Long, ByVal c2 As Long, _
                                ByVal angle As Single)
    With sh.Fill
        .Visible = msoTrue
        .TwoColorGradient msoGradientHorizontal, msoGradientVariantNone
        .GradientColorType = msoGradientTwoColor
        .ForeColor.RGB = c1
        .BackColor.RGB = c2
        .GradientAngle = angle
    End With
End Sub

Private Sub SetLine(ByVal sh As Shape, ByVal clr As Long, ByVal weight As Single)
    With sh.Line
        .Visible = msoTrue
        .ForeColor.RGB = clr
        .Weight = weight
    End With
End Sub

Private Function MinSingle(ByVal a As Single, ByVal b As Single) As Single
    If a < b Then MinSingle = a Else MinSingle = b
End Function

'=====================================================
' 把文字写到形状上（颜色覆盖、字号上限、对齐、边距）
'=====================================================
Private Sub ApplyText(ByVal sh As Shape, ByVal ti As TextInfo, _
                      ByVal colorOverride As Long, ByVal maxSize As Single, _
                      ByVal anchor As MsoVerticalAnchor, ByVal alignMode As Long)
    If ti.HasText Then
        With sh.TextFrame.TextRange
            .Text = ti.Content
            If ti.FontName <> "" Then .Font.Name = ti.FontName
            Dim fs As Single
            fs = ti.FontSize
            If maxSize > 0 Then
                If fs <= 0 Or fs > maxSize Then fs = maxSize
            End If
            If fs > 0 Then .Font.Size = fs
            If ti.FontBold <> -2 Then .Font.Bold = ti.FontBold
            If ti.FontItalic <> -2 Then .Font.Italic = ti.FontItalic
            .Font.Color.RGB = colorOverride
        End With

        Dim al As Long
        al = alignMode
        If al < 1 Or al > 6 Then al = ppAlignLeft
        sh.TextFrame.TextRange.ParagraphFormat.Alignment = al
    End If

    With sh.TextFrame
        .MarginLeft = 3
        .MarginRight = 3
        .MarginTop = 1
        .MarginBottom = 1
        .VerticalAnchor = anchor
        .WordWrap = msoTrue
    End With
End Sub
