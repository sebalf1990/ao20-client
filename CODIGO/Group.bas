Attribute VB_Name = "Group"
Option Explicit
Const StartY = 250
Const StartX = 10
Const SpacingY = 60
Const GroupBackgroundGrh = 29335
Const HpBarStartX = 34
Const HpBarEndX = 99
Const HpBarStartY = 15
Const TextStartX = 33
Const TextEndX = 100
Const TextStartY = 1
Const MANA_BAR_START_Y = 23
Const BAR_HEIGHT = 3
Const HEAD_BASE_Y = 28
Const NAME_TEXT_ALPHA = 128
Const HeadOffsetX = 0
Const HeadOffsetY = -3
Const ARROW_GAP = 0
Const FrameWidth = 104
Const FrameHeight = 32
Const AnimationSpeed = 0.03
Const HideShowRectWidth = 10
Const HideShowRectHeight = 40
' AO20: 100841/100842 come with the official 2026-12 graphics pack (our NumGrh is 95022); keep the old arrow until then.
Public Const HideArrowGrh = 29548
Const ShowArrowGrh = 29549

Public Type t_GroupEntry
    charindex As Integer
    Name As String
    GroupId As Integer
    MinHp As Integer
    MaxHp As Integer
    Shield As Long
    minman As Long
    maxman As Long
    NameWidth As Integer
    RenderArea As Rect
    Head As HeadData
End Type

Public GroupSize       As Byte
Public GroupMembers()  As t_GroupEntry
Public HideShowRect    As Rect
Public Hide            As Boolean
Public CurrentPivot    As Single
Public LastFrameTime   As Long
Public AnimationActive As Boolean
Public ActiveArrowGrh  As Long

Public Sub Clear()
    GroupSize = 0
    Hide = False
End Sub

Public Sub UpdateRenderArea()
    On Error GoTo UpdateRenderArea_Err
    Dim i            As Integer
    Dim DrawCount    As Integer
    Dim RenderStartY As Integer
    Dim panelHeight  As Integer
    Dim arrowHeight  As Integer
    panelHeight = GrhData(GroupBackgroundGrh).pixelHeight
    If panelHeight <= 0 Then panelHeight = FrameHeight
    ' Centrar el bloque de burbujas en StartY (igual que la flecha), contando solo a los compañeros
    RenderStartY = StartY - (SpacingY * (GroupSize - 2)) \ 2 - panelHeight \ 2
    For i = 0 To GroupSize - 1
        With GroupMembers(i)
            If .charindex <> UserCharIndex Then
                .RenderArea.Left = StartX
                .RenderArea.Top = RenderStartY + SpacingY * DrawCount
                .RenderArea.Right = .RenderArea.Left + FrameWidth
                .RenderArea.Bottom = .RenderArea.Top + panelHeight
                DrawCount = DrawCount + 1
            End If
        End With
    Next i
    ActiveArrowGrh = IIf(Hide, HideArrowGrh, ShowArrowGrh)
    ' Centrar la flecha en StartY según el alto real del gráfico
    arrowHeight = GrhData(ActiveArrowGrh).pixelHeight
    If arrowHeight <= 0 Then arrowHeight = HideShowRectHeight
    HideShowRect.Top = StartY - arrowHeight \ 2
    HideShowRect.Bottom = HideShowRect.Top + arrowHeight
    If Hide Then
        CurrentPivot = FrameWidth + StartX + gameplay_render_offset.x
    Else
        CurrentPivot = 0
    End If
    Call UpdateArrowPosition
    Exit Sub
UpdateRenderArea_Err:
    Call RegistrarError(Err.Number, Err.Description, "Group.UpdateRenderArea", Erl)
End Sub

Private Sub UpdateArrowPosition()
    On Error GoTo UpdateArrowPosition_Err
    Dim hiddenPivot   As Single
    Dim visibleArrowX As Single
    hiddenPivot = FrameWidth + StartX + gameplay_render_offset.x
    visibleArrowX = StartX + FrameWidth + ARROW_GAP
    If hiddenPivot > 0 Then
        HideShowRect.Left = visibleArrowX * (1 - CurrentPivot / hiddenPivot)
    Else
        HideShowRect.Left = visibleArrowX
    End If
    If GrhData(ActiveArrowGrh).pixelWidth > 0 Then
        HideShowRect.Right = HideShowRect.Left + GrhData(ActiveArrowGrh).pixelWidth
    Else
        HideShowRect.Right = HideShowRect.Left + HideShowRectWidth
    End If
    Exit Sub
UpdateArrowPosition_Err:
    Call RegistrarError(Err.Number, Err.Description, "Group.UpdateArrowPosition", Erl)
End Sub

Public Sub RenderGroup()
    Dim i              As Integer
    Dim temp_array(3)  As RGBA
    Dim HpBarSize      As Single
    Dim ShieldBardSize As Single
    Dim ManaBarSize    As Single
    Call RGBAList(temp_array, 255, 255, 255, 50)
    If AnimationActive Then
        Dim CurrTime As Long
        CurrTime = GetTickCount()
        CurrentPivot = CurrentPivot + IIf(Hide, AnimationSpeed, -AnimationSpeed) * (CurrTime - LastFrameTime)
        If Hide Then
            If CurrentPivot >= FrameWidth + StartX + gameplay_render_offset.x Then
                CurrentPivot = FrameWidth + StartX + gameplay_render_offset.x
                AnimationActive = False
            End If
        Else
            If CurrentPivot <= 0 Then
                CurrentPivot = 0
                AnimationActive = False
            End If
        End If
        Call UpdateArrowPosition
    End If
    If GroupSize < 1 Then Exit Sub
    For i = 0 To GroupSize - 1
        With GroupMembers(i)
            If .charindex <> UserCharIndex And .name <> vbNullString Then
                Call Draw_GrhIndex(GroupBackgroundGrh, .RenderArea.Left - CurrentPivot + gameplay_render_offset.x, .RenderArea.Top + gameplay_render_offset.y)
                Call Draw_Grh(.Head.Head(E_Heading.south), .RenderArea.Left - HeadOffsetX - CurrentPivot + gameplay_render_offset.x, .RenderArea.Top + HEAD_BASE_Y + HeadOffsetY + _
                        gameplay_render_offset.y, 1, 0, COLOR_WHITE, False, 0, 0)
                Dim HpPlusShield As Long
                HpPlusShield = .MaxHp + .Shield
                If HpPlusShield > 0 Then
                    HpBarSize = .MinHp / HpPlusShield
                    HpBarSize = HpBarSize * (HpBarEndX - HpBarStartX)
                Else
                    HpBarSize = 0
                End If
                Engine_Draw_Box .RenderArea.Left + HpBarStartX - CurrentPivot + gameplay_render_offset.x, .RenderArea.Top + HpBarStartY + gameplay_render_offset.y, HpBarSize, 3, _
                        RGBA_From_Comp(178, 0, 0, 160)
                If .Shield > 0 Then
                    ShieldBardSize = .Shield / HpPlusShield
                    ShieldBardSize = ShieldBardSize * (HpBarEndX - HpBarStartX)
                    Engine_Draw_Box .RenderArea.Left + HpBarStartX - CurrentPivot + HpBarSize + gameplay_render_offset.x, .RenderArea.Top + HpBarStartY + _
                            gameplay_render_offset.y, ShieldBardSize, 3, RGBA_From_Comp(162, 108, 16, 160)
                End If
                If .maxman > 0 Then
                    ManaBarSize = .minman / .maxman
                    ManaBarSize = ManaBarSize * (HpBarEndX - HpBarStartX)
                    Engine_Draw_Box .RenderArea.Left + HpBarStartX - CurrentPivot + gameplay_render_offset.x, .RenderArea.Top + MANA_BAR_START_Y + gameplay_render_offset.y, _
                            ManaBarSize, BAR_HEIGHT, RGBA_From_Comp(0, 90, 200, 160)
                End If
                Call Engine_Text_Render(.name, .RenderArea.Left + TextStartX + (TextEndX - TextStartX - .NameWidth) \ 2 - CurrentPivot + gameplay_render_offset.x, _
                        .RenderArea.Top + TextStartY + gameplay_render_offset.y, temp_array, 1, False, 0, NAME_TEXT_ALPHA)
            End If
        End With
    Next i
    Call Draw_GrhIndex(ActiveArrowGrh, HideShowRect.Left + gameplay_render_offset.x, HideShowRect.Top + gameplay_render_offset.y)
End Sub

Public Function HandleMouseInput(ByVal x As Integer, ByVal y As Integer) As Boolean
    On Error GoTo HandleMouseInput_Err
    If GroupSize < 1 Then Exit Function
    If PointIsInsideRect(x, y, HideShowRect) Then
        AnimationActive = True
        LastFrameTime = GetTickCount()
        Hide = Not Hide
        ActiveArrowGrh = IIf(Hide, HideArrowGrh, ShowArrowGrh)
    End If
    Exit Function
HandleMouseInput_Err:
    Call RegistrarError(Err.Number, Err.Description, "Group.HandleMouseInput", Erl)
End Function
