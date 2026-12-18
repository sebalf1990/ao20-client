Attribute VB_Name = "TileEngine_Map"
'    Argentum 20 - Game Client Program
'    Copyright (C) 2022 - Noland Studios
'
'    This program is free software: you can redistribute it and/or modify
'    it under the terms of the GNU Affero General Public License as published by
'    the Free Software Foundation, either version 3 of the License, or
'    (at your option) any later version.
'
'    This program is distributed in the hope that it will be useful,
'    but WITHOUT ANY WARRANTY; without even the implied warranty of
'    MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'    GNU Affero General Public License for more details.
'    You should have received a copy of the GNU Affero General Public License
'    along with this program.  If not, see <https://www.gnu.org/licenses/>.
'
'
Option Explicit

Private glow_circle_x(0 To GLOW_SEGMENTS) As Single
Private glow_circle_y(0 To GLOW_SEGMENTS) As Single
Private glow_pos_x(0 To 3)                As Single
Private glow_pos_y(0 To 3)                As Single
Private glow_color(0 To 3)                As RGBA

Sub SwitchMap(ByVal map As Integer, Optional ByVal NewResourceMap As Integer = 0)
    On Error GoTo SwitchMap_Err
    Dim perfStart As Double, perfT As Double, perfCargar As Double, perfVecinos As Double
    perfStart = Perf_Now()
    ' During map transition, free up a batch of old textures if we’re over our MB threshold
    If Not SurfaceDB Is Nothing Then
        ' GetAllocatedBytes returns total usage in bytes, so convert to MB
        Dim usedBytes As Double
        Dim usedMB    As Double
        usedBytes = SurfaceDB.GetAllocatedBytes()
        usedMB = usedBytes / 1048576#
        If usedMB >= TexHighWaterMark Then
            ' Optional debug log
            Debug.Print "Texture memory " & format$(usedMB, "0.00") & " MB = " & TexHighWaterMark & " MB ? releasing " & NumTexRelease & " textures"
            ' Evict the configured number of unused textures
            SurfaceDB.ReleaseUnusedTextures NumTexRelease
        End If
    End If
    If NewResourceMap < 1 Then
        NewResourceMap = map
    End If
    ResourceMap = NewResourceMap
    ' Limpiar puntos del radar (todas las categorias) al cambiar de mapa - el server mandara la lista del nuevo mapa
    RadarHostileCount = 0
    RadarNeutralNpcCount = 0
    RadarQuestNpcCount = 0
    Erase RadarQuestNpcState
    RadarNpcSymbolCount = 0
    RadarJefeCount = 0
    Call ClearMinimapPings
    Erase RadarNpcSymbol
    Erase RadarNpcSymbolSubtype
    RadarGuardiaRealCount = 0
    RadarGuardiaCaosCount = 0
    RadarMascotaCount = 0
    RadarUserGmCount = 0
    RadarUserCiudadanoCount = 0
    RadarUserCriminalCount = 0
    'Cargamos el mapa.
    Call ViewportNeighbor_BeforeMapLoad(ResourceMap)
    perfT = Perf_Now()
    Call Recursos.CargarMapa(ResourceMap)
    perfCargar = Perf_Now() - perfT
    perfT = Perf_Now()
    ' E4a: los vecinos solo se dibujan en FULL; en HUD clasico no se cargan (se preparan al entrar con F11).
    If ViewportDebug_IsFullscreen() Then Call ViewportNeighbor_PrepareForMap(ResourceMap)
    perfVecinos = Perf_Now() - perfT
    map_light = global_light
    Call DibujarMiniMapa
    If isLogged Then Call NameMapa(ResourceMap)
    map_letter_a = 0
    CurMap = map
    
    
    Call PlayCurrentMapMusic
    
    Call RefreshWeatherEffects(True)
    If GetCurrentWeatherEffect() = e_WeatherNone Then
        Call ao20audio.PlayAmbientAudio(map)
    End If
    If MapDat.Seguro = 1 Then
        frmMain.Coord.ForeColor = RGB(0, 170, 0)
    Else
        If MostrarTutorial And tutorial_index <= 0 And isLogged Then
            If tutorial(e_tutorialIndex.TUTORIAL_ZONA_INSEGURA).Activo = 1 Then
                tutorial_index = e_tutorialIndex.TUTORIAL_ZONA_INSEGURA
                'TUTORIAL MAPA INSEGURO
                Call mostrarCartel(tutorial(tutorial_index).titulo, tutorial(tutorial_index).textos(1), tutorial(tutorial_index).Grh, -1, &H164B8A, , , False, 100, 479, 100, _
                        535, 640, 530, 64, 64)
            End If
        End If
        frmMain.Coord.ForeColor = RGB(170, 0, 0)
    End If
    Call Perf_LogSwitchMap(map, perfStart, perfCargar, perfVecinos)
    Exit Sub
SwitchMap_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.SwitchMap", Erl)
    Resume Next
End Sub

Public Sub PlayCurrentMapMusic()
    On Error GoTo PlayCurrentMapMusic_Err

    If ao20audio.MusicEnabled Then
        Dim resolvedMusicId As Integer
        Dim usedFallback As Boolean

        resolvedMusicId = 0
        usedFallback = True

        If UserCharIndex > 0 Then
            With charlist(UserCharIndex)
                resolvedMusicId = MapData(.Pos.x, .Pos.y).zone.Musica
                If resolvedMusicId > 0 Then
                    usedFallback = False
                End If
            End With
        End If

        If usedFallback Then
            resolvedMusicId = MapDat.music_numberLow
        End If

        #If DEBUG_AUDIO = 1 Then
            frmDebug.add_text_tracebox "Map music resolve: map=" & CStr(CurMap) & _
                                       " musicId=" & CStr(resolvedMusicId) & _
                                       " ogg=ost_" & CStr(resolvedMusicId) & ".ogg" & _
                                       " fallbackMapDat=" & CStr(usedFallback)
        #End If

        Call ao20audio.PlayMapMusic(resolvedMusicId)
    End If

    Exit Sub
PlayCurrentMapMusic_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.PlayCurrentMapMusic", Erl)
    Resume Next
End Sub

Function HayAgua(ByVal x As Integer, ByVal y As Integer) As Boolean
    On Error GoTo HayAgua_Err
    With MapData(x, y).Graphic(1)
        HayAgua = (.GrhIndex >= 1505 And .GrhIndex <= 1520) Or (.GrhIndex >= 124 And .GrhIndex <= 139) Or (.GrhIndex >= 24223 And .GrhIndex <= 24238) Or (.GrhIndex >= 24303 And _
                .GrhIndex <= 24318) Or (.GrhIndex >= 468 And .GrhIndex <= 483) Or (.GrhIndex >= 44668 And .GrhIndex <= 44683) Or (.GrhIndex >= 24143 And .GrhIndex <= 24158) Or ( _
                .GrhIndex >= 12628 And .GrhIndex <= 12643) Or (.GrhIndex >= 2948 And .GrhIndex <= 2963)
    End With
    Exit Function
HayAgua_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.HayAgua", Erl)
    Resume Next
End Function

Function HayLava(ByVal x As Integer, ByVal y As Integer) As Boolean
    On Error GoTo HayLava_Err
    With MapData(x, y).Graphic(1)
        HayLava = (.GrhIndex >= 57400 And .GrhIndex <= 57415) Or (.GrhIndex >= 16101 And .GrhIndex <= 16116) Or (.GrhIndex >= 26767 And .GrhIndex <= 26782)
    End With
    Exit Function
HayLava_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.HayLava", Erl)
    Resume Next
End Function

Function AgregarSombra(ByVal GrhIndex As Long) As Boolean
    On Error GoTo AgregarSombra_Err
    AgregarSombra = GrhIndex = 5624 Or GrhIndex = 5625 Or GrhIndex = 5626 Or GrhIndex = 5627 Or GrhIndex = 51716
    Exit Function
AgregarSombra_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.AgregarSombra", Erl)
    Resume Next
End Function

Public Function EsObjetoFijo(ByVal x As Integer, ByVal y As Integer) As Boolean
    On Error GoTo EsObjetoFijo_Err
    Dim ObjIndex As Integer
    ObjIndex = MapData(x, y).OBJInfo.ObjIndex
    Dim ObjType As eObjType
    ObjType = ObjData(ObjIndex).ObjType
    EsObjetoFijo = ObjType = eObjType.otCarteles Or ObjType = eObjType.otArboles Or ObjType = eObjType.otYacimiento Or ObjType = _
            eObjType.OtDecoraciones
    Exit Function
EsObjetoFijo_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.EsObjetoFijo", Erl)
    Resume Next
End Function

Public Function Letter_Set(ByVal grh_index As Long, ByVal text_string As String) As Boolean
    On Error GoTo Letter_Set_Err
    letter_text = text_string
    letter_grh.GrhIndex = grh_index
    Letter_Set = True
    map_letter_fadestatus = 1
    Exit Function
Letter_Set_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.Letter_Set", Erl)
    Resume Next
End Function

Public Sub SetGlobalLight(ByVal base_light As Long)
    On Error GoTo SetGlobalLight_Err
    Call Long_2_RGBA(global_light, base_light)
    global_light.A = 255
    light_transition = 1#
    Exit Sub
SetGlobalLight_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.SetGlobalLight", Erl)
    Resume Next
End Sub

Public Function Map_FX_Group_Next_Open(ByVal x As Byte, ByVal y As Byte) As Integer
    On Error GoTo ErrorHandler:
    Dim loopC As Long
    If MapData(x, y).FxCount = 0 Then
        MapData(x, y).FxCount = 1
        ReDim MapData(x, y).FxList(1 To 1)
        Map_FX_Group_Next_Open = 1
        Exit Function
    End If
    loopC = 1
    Do Until MapData(x, y).FxList(loopC).FxIndex = 0
        If loopC = MapData(x, y).FxCount Then
            Map_FX_Group_Next_Open = MapData(x, y).FxCount + 1
            MapData(x, y).FxCount = Map_FX_Group_Next_Open
            ReDim Preserve MapData(x, y).FxList(1 To Map_FX_Group_Next_Open)
            Exit Function
        End If
        loopC = loopC + 1
    Loop
    Map_FX_Group_Next_Open = loopC
    Exit Function
ErrorHandler:
    MapData(x, y).FxCount = 1
    ReDim MapData(x, y).FxList(1 To 1)
    Map_FX_Group_Next_Open = 1
End Function

Public Sub Draw_Sombra(ByRef Grh As Grh, _
                       ByVal x As Integer, _
                       ByVal y As Integer, _
                       ByVal center As Byte, _
                       ByVal animate As Byte, _
                       Optional ByVal alpha As Boolean, _
                       Optional ByVal map_x As Byte = 1, _
                       Optional ByVal map_y As Byte = 1, _
                       Optional ByVal angle As Single, _
                       Optional ByVal ShadowOffsetX = 0, _
                       Optional ByVal ShadowOffsetY = 0)
    On Error GoTo Draw_Sombra_Err
    If Grh.GrhIndex = 0 Or Grh.GrhIndex > MaxGrh Then Exit Sub
    Dim CurrentFrame As Integer
    CurrentFrame = 1
    If animate Then
        If Grh.started > 0 Then
            Dim num As Long, Elapsed As Long
            num = GrhData(Grh.GrhIndex).NumFrames
            If num > 1 Then
                ' Unificado (SIN 0.5)
                Elapsed = Fix((FrameTime - Grh.started) / Grh.speed)
                If Grh.Loops = INFINITE_LOOPS Or Elapsed < num * (Grh.Loops + 1) Then
                    CurrentFrame = (Elapsed Mod num) + 1
                Else
                    Grh.started = 0
                End If
            End If
        End If
    End If
    Dim CurrentGrhIndex As Long
    CurrentGrhIndex = GrhData(Grh.GrhIndex).Frames(CurrentFrame)
    ' Centrado opcional (ahora sí respeta el flag center)
    If center Then
        If GrhData(CurrentGrhIndex).TileWidth <> 1 Then
            x = x - Int(GrhData(CurrentGrhIndex).TileWidth * (32 \ 2)) + 32 \ 2
        End If
        If GrhData(CurrentGrhIndex).TileHeight <> 1 Then
            y = y - Int(GrhData(CurrentGrhIndex).TileHeight * 32) + 32
        End If
    End If
    If Not OverlapRect(RenderCullingRect, x, y, GrhData(CurrentGrhIndex).pixelWidth, GrhData(CurrentGrhIndex).pixelHeight) Then Exit Sub
    Call Batch_Textured_Box_Shadow(x, y, GrhData(CurrentGrhIndex).pixelWidth, GrhData(CurrentGrhIndex).pixelHeight, GrhData(CurrentGrhIndex).sX, GrhData(CurrentGrhIndex).sY, _
            GrhData(CurrentGrhIndex).FileNum, MapData(map_x, map_y).light_value, ShadowOffsetX, ShadowOffsetY)
    Exit Sub
Draw_Sombra_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.Draw_Sombra", Erl)
    Resume Next
End Sub

Sub Engine_Weather_UpdateFog()
    On Error GoTo Engine_Weather_UpdateFog_Err
    'Update the fog effects
    Dim TempGrh     As Grh
    Dim i           As Long
    Dim x           As Long
    Dim y           As Long
    Dim cc(3)       As RGBA
    Dim ElapsedTime As Single
    ElapsedTime = Engine_ElapsedTime
    If WeatherFogCount = 0 Then WeatherFogCount = 13
    WeatherFogX1 = WeatherFogX1 + (ElapsedTime * (0.018 + Rnd * 0.01)) + (LastOffsetX - ParticleOffsetX)
    WeatherFogY1 = WeatherFogY1 + (ElapsedTime * (0.013 + Rnd * 0.01)) + (LastOffsetY - ParticleOffsetY)
    Do While WeatherFogX1 < -512
        WeatherFogX1 = WeatherFogX1 + 512
    Loop
    Do While WeatherFogY1 < -512
        WeatherFogY1 = WeatherFogY1 + 512
    Loop
    Do While WeatherFogX1 > 0
        WeatherFogX1 = WeatherFogX1 - 512
    Loop
    Do While WeatherFogY1 > 0
        WeatherFogY1 = WeatherFogY1 - 512
    Loop
    WeatherFogX2 = WeatherFogX2 - (ElapsedTime * (0.037 + Rnd * 0.01)) + (LastOffsetX - ParticleOffsetX)
    WeatherFogY2 = WeatherFogY2 - (ElapsedTime * (0.021 + Rnd * 0.01)) + (LastOffsetY - ParticleOffsetY)
    Do While WeatherFogX2 < -512
        WeatherFogX2 = WeatherFogX2 + 512
    Loop
    Do While WeatherFogY2 < -512
        WeatherFogY2 = WeatherFogY2 + 512
    Loop
    Do While WeatherFogX2 > 0
        WeatherFogX2 = WeatherFogX2 - 512
    Loop
    Do While WeatherFogY2 > 0
        WeatherFogY2 = WeatherFogY2 - 512
    Loop
    Call InitGrh(TempGrh, 32014)
    x = 2
    y = -1
    Call RGBAList(cc, 255, 255, 255, AlphaNiebla)
    For i = 1 To WeatherFogCount
        Draw_Grh TempGrh, (x * 512) + WeatherFogX2, (y * 512) + WeatherFogY2, 0, 0, cc()
        x = x + 1
        If x > (1 + (ScreenWidth \ 512)) Then
            x = 0
            y = y + 1
        End If
    Next i
    'Render fog 1
    TempGrh.GrhIndex = 32015
    x = 0
    y = 0
    For i = 1 To WeatherFogCount
        Draw_Grh TempGrh, (x * 512) + WeatherFogX1, (y * 512) + WeatherFogY1, 0, 0, cc()
        x = x + 1
        If x > (2 + (ScreenWidth \ 512)) Then
            x = 0
            y = y + 1
        End If
    Next i
    Exit Sub
Engine_Weather_UpdateFog_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.Engine_Weather_UpdateFog", Erl)
    Resume Next
End Sub

Sub MapUpdateGlobalLight()
    On Error GoTo MapUpdateGlobalLight_Err
    Dim x As Integer, y As Integer
    ' Reseteamos toda la luz del mapa
    For y = YMinMapSize To YMaxMapSize
        For x = XMinMapSize To XMaxMapSize
            With MapData(x, y)
                .light_value(0) = global_light
                .light_value(1) = global_light
                .light_value(2) = global_light
                .light_value(3) = global_light
            End With
        Next x
    Next y
    Exit Sub
MapUpdateGlobalLight_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.MapUpdateGlobalLight", Erl)
    Resume Next
End Sub

Public Sub RemoveFloorLight(ByVal map_x As Byte, ByVal map_y As Byte)
    On Error GoTo RemoveFloorLight_Err
    If Not InMapBounds(map_x, map_y) Then Exit Sub
    Call LucesRedondas.Delete_Light_To_Map(map_x, map_y)
    MapData(map_x, map_y).luz.color = COLOR_EMPTY
    MapData(map_x, map_y).luz.Rango = 0
    Exit Sub
RemoveFloorLight_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.RemoveFloorLight", Erl)
    Resume Next
End Sub

Public Sub AddFloorLight(ByVal map_x As Byte, ByVal map_y As Byte, ByRef light_color As RGBA, ByVal light_range As Integer)
    On Error GoTo AddFloorLight_Err
    If Not InMapBounds(map_x, map_y) Then Exit Sub
    Call RemoveFloorLight(map_x, map_y)
    If light_range <= 0 Then Exit Sub
    MapData(map_x, map_y).luz.color = light_color
    MapData(map_x, map_y).luz.Rango = light_range
    Dim round_range As Integer
    If light_range < ROUND_LIGHT_MIN_RANGE Then
        round_range = light_range + LEGACY_SQUARE_RANGE_BONUS
    Else
        round_range = light_range - ROUND_LIGHT_RANGE_OFFSET
    End If
    If round_range > ROUND_LIGHT_MAX_RANGE Then round_range = ROUND_LIGHT_MAX_RANGE
    Call LucesRedondas.Create_Light_To_Map(map_x, map_y, light_color, CByte(round_range))
    Exit Sub
AddFloorLight_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.AddFloorLight", Erl)
    Resume Next
End Sub

Public Sub AddObjectFloorLight(ByVal map_x As Byte, ByVal map_y As Byte, ByVal obj_index As Long)
    On Error GoTo AddObjectFloorLight_Err
    Dim light_color As RGBA
    Dim light_range As Integer
    If obj_index <= 0 Or obj_index > UBound(ObjData) Then Exit Sub
    If ObjData(obj_index).CreaLuz = "" Then Exit Sub
    Call Long_2_RGBA(light_color, val(ReadField(2, ObjData(obj_index).CreaLuz, Asc(":"))))
    light_range = val(ReadField(1, ObjData(obj_index).CreaLuz, Asc(":")))
    Call AddFloorLight(map_x, map_y, light_color, light_range)
    Exit Sub
AddObjectFloorLight_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.AddObjectFloorLight", Erl)
    Resume Next
End Sub

Public Sub InitGlowTables()
    On Error GoTo InitGlowTables_Err
    Dim segment   As Long
    Dim angle     As Single
    Dim full_turn As Single
    full_turn = 8 * Atn(1) ' 2 * PI
    For segment = 0 To GLOW_SEGMENTS
        angle = full_turn * segment / GLOW_SEGMENTS
        glow_circle_x(segment) = Cos(angle)
        glow_circle_y(segment) = Sin(angle)
    Next segment
    Exit Sub
InitGlowTables_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.InitGlowTables", Erl)
    Resume Next
End Sub

Public Sub RenderLightGlow(ByVal center_x As Single, ByVal center_y As Single, ByVal radius As Single, ByRef light_color As RGBA)
    On Error GoTo RenderLightGlow_Err
    Call DrawGlowFan(center_x, center_y, radius, light_color, GLOW_CENTER_ALPHA)
    Call DrawGlowFan(center_x, center_y, radius * GLOW_INNER_RADIUS_FACTOR, light_color, GLOW_CENTER_ALPHA)
    Exit Sub
RenderLightGlow_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.RenderLightGlow", Erl)
    Resume Next
End Sub

Private Sub DrawGlowFan(ByVal center_x As Single, ByVal center_y As Single, ByVal radius As Single, ByRef light_color As RGBA, ByVal intensity As Long)
    On Error GoTo DrawGlowFan_Err
    Dim segment As Long
    glow_color(0).R = CLng(light_color.R) * intensity \ GLOW_CHANNEL_MAX
    glow_color(0).G = CLng(light_color.G) * intensity \ GLOW_CHANNEL_MAX
    glow_color(0).b = CLng(light_color.b) * intensity \ GLOW_CHANNEL_MAX
    glow_color(0).A = GLOW_CHANNEL_MAX
    glow_color(1).R = 0
    glow_color(1).G = 0
    glow_color(1).b = 0
    glow_color(1).A = GLOW_CHANNEL_MAX
    glow_color(2) = glow_color(1)
    glow_color(3) = glow_color(1)
    glow_pos_x(0) = center_x
    glow_pos_y(0) = center_y
    For segment = 0 To GLOW_SEGMENTS - 1
        glow_pos_x(1) = center_x + glow_circle_x(segment) * radius
        glow_pos_y(1) = center_y + glow_circle_y(segment) * radius
        glow_pos_x(2) = center_x + glow_circle_x(segment + 1) * radius
        glow_pos_y(2) = center_y + glow_circle_y(segment + 1) * radius
        ' Cuarto vertice repetido: el segundo triangulo del quad queda sin area
        glow_pos_x(3) = glow_pos_x(2)
        glow_pos_y(3) = glow_pos_y(2)
        Call SpriteBatch.DrawQuadVertices(glow_pos_x, glow_pos_y, glow_color)
    Next segment
    Exit Sub
DrawGlowFan_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.DrawGlowFan", Erl)
    Resume Next
End Sub

Public Sub RenderFloorLightGlows(ByVal min_x As Long, ByVal max_x As Long, ByVal min_y As Long, ByVal max_y As Long, ByVal start_x As Long, ByVal start_y As Long)
    On Error GoTo RenderFloorLightGlows_Err
    Dim saved_color_op   As Long
    Dim saved_alpha_op   As Long
    Dim saved_color_arg  As Long
    Dim saved_alpha_arg  As Long
    Dim saved_src_blend  As Long
    Dim saved_dest_blend As Long
    Dim saved_alpha_test As Long
    
    If Not LucesRedondas.HasVisibleGlow(min_x, max_x, min_y, max_y) Then Exit Sub
    Call SpriteBatch.Flush
    Call SpriteBatch.SetTexture(Nothing)
    saved_color_op = DirectDevice.GetTextureStageState(0, D3DTSS_COLOROP)
    saved_alpha_op = DirectDevice.GetTextureStageState(0, D3DTSS_ALPHAOP)
    saved_color_arg = DirectDevice.GetTextureStageState(0, D3DTSS_COLORARG1)
    saved_alpha_arg = DirectDevice.GetTextureStageState(0, D3DTSS_ALPHAARG1)
    saved_src_blend = DirectDevice.GetRenderState(D3DRS_SRCBLEND)
    saved_dest_blend = DirectDevice.GetRenderState(D3DRS_DESTBLEND)
    saved_alpha_test = DirectDevice.GetRenderState(D3DRS_ALPHATESTENABLE)
    Call DirectDevice.SetRenderState(D3DRS_ALPHATESTENABLE, False)
    Call DirectDevice.SetTextureStageState(0, D3DTSS_COLOROP, D3DTOP_SELECTARG1)
    Call DirectDevice.SetTextureStageState(0, D3DTSS_COLORARG1, D3DTA_DIFFUSE)
    Call DirectDevice.SetTextureStageState(0, D3DTSS_ALPHAOP, D3DTOP_SELECTARG1)
    Call DirectDevice.SetTextureStageState(0, D3DTSS_ALPHAARG1, D3DTA_DIFFUSE)
    ' Resultado = fondo * (1 + luz): aclara la textura sin lavarla
    Call DirectDevice.SetRenderState(D3DRS_SRCBLEND, D3DBLEND_DESTCOLOR)
    Call DirectDevice.SetRenderState(D3DRS_DESTBLEND, D3DBLEND_ONE)
    Call LucesRedondas.RenderGlowAll(min_x, max_x, min_y, max_y, start_x, start_y)
    Call SpriteBatch.Flush
    Call DirectDevice.SetRenderState(D3DRS_SRCBLEND, saved_src_blend)
    Call DirectDevice.SetRenderState(D3DRS_DESTBLEND, saved_dest_blend)
    Call DirectDevice.SetTextureStageState(0, D3DTSS_COLOROP, saved_color_op)
    Call DirectDevice.SetTextureStageState(0, D3DTSS_COLORARG1, saved_color_arg)
    Call DirectDevice.SetTextureStageState(0, D3DTSS_ALPHAOP, saved_alpha_op)
    Call DirectDevice.SetTextureStageState(0, D3DTSS_ALPHAARG1, saved_alpha_arg)
    Call DirectDevice.SetRenderState(D3DRS_ALPHATESTENABLE, saved_alpha_test)
    Exit Sub
RenderFloorLightGlows_Err:
    Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.RenderFloorLightGlows", Erl)
    Resume Next
End Sub

Sub MapUpdateGlobalLightRender()
    On Error GoTo MapUpdateGlobalLight_Err
    Dim x    As Integer, y As Integer
    Dim MinX As Long, MinY As Long, MaxX As Long, MaxY As Long
    MinX = 1
    MinY = 1
    MaxX = 100
    MaxY = 100
    ' Reseteamos toda la luz del mapa
    For y = MinY To MaxY
        For x = MinX To MaxX
            With MapData(x, y)
                .light_value(0) = global_light
                .light_value(1) = global_light
                .light_value(2) = global_light
                .light_value(3) = global_light
            End With
        Next x
    Next y
    Exit Sub
MapUpdateGlobalLight_Err:
    ' Call RegistrarError(Err.Number, Err.Description, "TileEngine_Map.MapUpdateGlobalLightRender", Erl)
    Resume Next
End Sub
