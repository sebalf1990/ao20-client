VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsLucesCuadradas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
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

' LUCES
Private Type Light
    active As Boolean 'Do we ignore this light?
    id As Long
    map_x As Integer 'Coordinates
    map_y As Integer
    color As RGBA 'Start Color
    range As Byte
End Type

'Light list
Private light_list() As Light
Private light_count  As Long
Private light_last   As Long

' FIN - LUCES
Public Function Light_Remove(ByVal light_index As Long) As Boolean
    On Error GoTo Light_Remove_Err
    'Make sure it's a legal index
    If Light_Check(light_index) Then
        Light_Destroy light_index
        Light_Remove = True
    End If
    Exit Function
Light_Remove_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.Light_Remove", Erl)
    Resume Next
End Function

Friend Function Light_Color_Value_Get(ByVal light_index As Long, ByRef color_value As RGBA) As Boolean
    On Error GoTo Light_Color_Value_Get_Err
    'Make sure it's a legal index
    If Light_Check(light_index) Then
        color_value = light_list(light_index).color
        Light_Color_Value_Get = True
    End If
    Exit Function
Light_Color_Value_Get_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.Light_Color_Value_Get", Erl)
    Resume Next
End Function

Friend Function Light_Create(ByVal map_x As Integer, ByVal map_y As Integer, ByRef color_value As RGBA, Optional ByVal range As Byte = 1, Optional ByVal id As Long) As Long
    On Error GoTo Light_Create_Err
    'Returns the light_index if successful, else 0
    If InMapBounds(map_x, map_y) Then
        'Make sure there is no light in the given map pos
        If Map_Light_Get(map_x, map_y) <> 0 Then
            Light_Create = 0
            Exit Function
        End If
        UpdateLights = True
        Light_Create = Light_Next_Open
        Light_Make Light_Create, map_x, map_y, color_value, range, id
    End If
    Exit Function
Light_Create_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.Light_Create", Erl)
    Resume Next
End Function

Public Function Map_Light_Get(ByVal map_x As Integer, ByVal map_y As Integer) As Long
    'Checks to see if a tile position has a light_index and return it
    On Error GoTo ErrorHandler:
    Dim loopC As Long
    'We start from the back, to get the last light to be placed on the tile first
    If light_last = 0 Then Exit Function
    loopC = light_last
    Do Until light_list(loopC).map_x = map_x And light_list(loopC).map_y = map_y
        If loopC = 0 Then
            Map_Light_Get = 0
            Exit Function
        End If
        loopC = loopC - 1
        If loopC = 0 Then Exit Function
    Loop
    Map_Light_Get = loopC
    Exit Function
ErrorHandler:
    Map_Light_Get = 0
End Function

Public Function Light_Move(ByVal light_index As Long, ByVal map_x As Integer, ByVal map_y As Integer) As Boolean
    On Error GoTo Light_Move_Err
    'Returns true if successful, else false
    'Make sure it's a legal CharIndex
    If Light_Check(light_index) Then
        'Make sure it's a legal move
        If InMapBounds(map_x, map_y) Then
            'Move it
            Light_Erase light_index
            light_list(light_index).map_x = map_x
            light_list(light_index).map_y = map_y
            Light_Move = True
        End If
    End If
    Exit Function
Light_Move_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.Light_Move", Erl)
    Resume Next
End Function

Public Function Light_Move_By_Head(ByVal light_index As Long, ByVal Heading As Byte) As Boolean
    On Error GoTo Light_Move_By_Head_Err
    'Returns true if successful, else false
    Dim map_x As Integer
    Dim map_y As Integer
    Dim nX    As Integer
    Dim nY    As Integer
    Dim addy  As Byte
    Dim addx  As Byte
    'Check for valid heading
    If Heading < 1 Or Heading > 8 Then
        Light_Move_By_Head = False
        Exit Function
    End If
    'Make sure it's a legal CharIndex
    If Light_Check(light_index) Then
        map_x = light_list(light_index).map_x
        map_y = light_list(light_index).map_y
        Select Case Heading
            Case E_Heading.NORTH
                addy = -1
            Case E_Heading.EAST
                addx = 1
            Case E_Heading.south
                addy = 1
            Case E_Heading.WEST
                addx = -1
        End Select
        nX = map_x + addx
        nY = map_y + addy
        'Make sure it's a legal move
        If InMapBounds(nX, nY) Then
            'Move it
            Light_Erase light_index
            light_list(light_index).map_x = nX
            light_list(light_index).map_y = nY
            Light_Move_By_Head = True
        End If
    End If
    Exit Function
Light_Move_By_Head_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.Light_Move_By_Head", Erl)
    Resume Next
End Function

Private Sub Light_Make(ByVal light_index As Long, ByVal map_x As Integer, ByVal map_y As Integer, rgb_value As RGBA, ByVal range As Long, Optional ByVal id As Long)
    On Error GoTo Light_Make_Err
    'Update array size
    If light_index > light_last Then
        light_last = light_index
        ReDim Preserve light_list(1 To light_last)
    End If
    light_count = light_count + 1
    'Make active
    light_list(light_index).active = True
    light_list(light_index).map_x = map_x
    light_list(light_index).map_y = map_y
    light_list(light_index).color = rgb_value
    light_list(light_index).range = range
    light_list(light_index).id = id
    Exit Sub
Light_Make_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.Light_Make", Erl)
    Resume Next
End Sub

Private Function Light_Check(ByVal light_index As Long) As Boolean
    On Error GoTo Light_Check_Err
    'check light_index
    If light_index > 0 And light_index <= light_last Then
        If light_list(light_index).active Then
            Light_Check = True
        End If
    End If
    Exit Function
Light_Check_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.Light_Check", Erl)
    Resume Next
End Function

Public Sub Light_Render_All(ByVal MinX As Long, ByVal MinY As Long, ByVal MaxX As Long, ByVal MaxY As Long)
    On Error GoTo Light_Render_All_Err
    Dim loop_counter As Long
    Dim total_range As Long
    For loop_counter = 1 To light_last
        If light_list(loop_counter).active Then
            total_range = light_list(loop_counter).range + SQUARE_LIGHT_FADE_TILES
            If light_list(loop_counter).map_x + total_range > MinX And light_list(loop_counter).map_x - total_range < maxX And _
               light_list(loop_counter).map_y + total_range > MinY And light_list(loop_counter).map_y - total_range < MaxY Then
                Call Light_Render(loop_counter)
            End If
        End If
    Next loop_counter
    Exit Sub
Light_Render_All_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.Light_Render_All", Erl)
    Resume Next
End Sub

Public Sub RenderGlowAll(ByVal min_x As Long, ByVal max_x As Long, ByVal min_y As Long, ByVal max_y As Long, ByVal start_x As Long, ByVal start_y As Long)
    On Error GoTo RenderGlowAll_Err
    Dim light_index As Long
    Dim range_tiles As Long
    Dim center_x    As Single
    Dim center_y    As Single
    For light_index = 1 To light_last
        With light_list(light_index)
            If .active Then
                range_tiles = .range + SQUARE_LIGHT_FADE_TILES
                If range_tiles > GLOW_MAX_RANGE_TILES Then range_tiles = GLOW_MAX_RANGE_TILES
                If .map_x + range_tiles >= min_x And .map_x - range_tiles <= max_x And .map_y + range_tiles >= min_y And .map_y - range_tiles <= max_y Then
                    center_x = start_x + (.map_x - min_x) * TilePixelWidth + TilePixelWidth \ 2
                    center_y = start_y + (.map_y - min_y) * TilePixelHeight + TilePixelHeight \ 2
                    Call RenderLightGlow(center_x, center_y, range_tiles * TilePixelWidth + TilePixelWidth \ 2, .color, True)
                End If
            End If
        End With
    Next light_index
    Exit Sub
RenderGlowAll_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.RenderGlowAll", Erl)
    Resume Next
End Sub

Private Sub Light_Render(ByVal light_index As Long)
    On Error GoTo Light_Render_Err
    Dim min_x       As Integer
    Dim min_y       As Integer
    Dim max_x       As Integer
    Dim max_y       As Integer
    Dim x           As Integer
    Dim y           As Integer
    Dim total_range As Integer
    Dim light_x     As Long
    Dim light_y     As Long
    Dim core_size   As Long
    Dim fade_size   As Long
    Dim light_color As RGBA
    light_color = light_list(light_index).color
    light_color.A = 255
    total_range = light_list(light_index).range + SQUARE_LIGHT_FADE_TILES
    light_x = CLng(light_list(light_index).map_x) * LIGHT_TILE_PIXELS + LIGHT_TILE_PIXELS \ 2
    light_y = CLng(light_list(light_index).map_y) * LIGHT_TILE_PIXELS + LIGHT_TILE_PIXELS \ 2
    core_size = CLng(light_list(light_index).range) * LIGHT_TILE_PIXELS - LIGHT_TILE_PIXELS \ 2
    If core_size < 0 Then core_size = 0
    fade_size = (CLng(total_range) * LIGHT_TILE_PIXELS + LIGHT_TILE_PIXELS \ 2) - core_size
    min_x = light_list(light_index).map_x - total_range
    min_y = light_list(light_index).map_y - total_range
    max_x = light_list(light_index).map_x + total_range
    max_y = light_list(light_index).map_y + total_range
    For y = min_y To max_y
        For x = min_x To max_x
            If InMapBounds(x, y) Then
                With MapData(x, y)
                    .light_value(0) = CalculateSquareLight(light_x, light_y, CLng(x) * LIGHT_TILE_PIXELS, CLng(y) * LIGHT_TILE_PIXELS + LIGHT_TILE_PIXELS, core_size, fade_size, .light_value(0), light_color)
                    .light_value(1) = CalculateSquareLight(light_x, light_y, CLng(x) * LIGHT_TILE_PIXELS, CLng(y) * LIGHT_TILE_PIXELS, core_size, fade_size, .light_value(1), light_color)
                    .light_value(2) = CalculateSquareLight(light_x, light_y, CLng(x) * LIGHT_TILE_PIXELS + LIGHT_TILE_PIXELS, CLng(y) * LIGHT_TILE_PIXELS + LIGHT_TILE_PIXELS, core_size, fade_size, .light_value(2), light_color)
                    .light_value(3) = CalculateSquareLight(light_x, light_y, CLng(x) * LIGHT_TILE_PIXELS + LIGHT_TILE_PIXELS, CLng(y) * LIGHT_TILE_PIXELS, core_size, fade_size, .light_value(3), light_color)
                End With
            End If
        Next x
    Next y
    Exit Sub
Light_Render_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.Light_Render", Erl)
    Resume Next
End Sub

Private Function CalculateSquareLight(ByVal light_x As Long, _
                                      ByVal light_y As Long, _
                                      ByVal vertex_x As Long, _
                                      ByVal vertex_y As Long, _
                                      ByVal core_size As Long, _
                                      ByVal fade_size As Long, _
                                      ByRef tile_light As RGBA, _
                                      ByRef light_color As RGBA) As RGBA
    On Error GoTo CalculateSquareLight_Err
    Dim vertex_distance As Long
    vertex_distance = Abs(light_x - vertex_x)
    If Abs(light_y - vertex_y) > vertex_distance Then vertex_distance = Abs(light_y - vertex_y)
    If vertex_distance <= core_size Then
        CalculateSquareLight = light_color
    ElseIf vertex_distance < core_size + fade_size Then
        Call LerpRGBA(CalculateSquareLight, light_color, tile_light, (vertex_distance - core_size) / fade_size)
    Else
        CalculateSquareLight = tile_light
    End If
    Exit Function
CalculateSquareLight_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.CalculateSquareLight", Erl)
    Resume Next
End Function

Private Function Light_Next_Open() As Long
    On Error GoTo ErrorHandler:
    Dim loopC As Long
    If light_last = 0 Then
        Light_Next_Open = 1
        Exit Function
    End If
    loopC = 1
    Do Until light_list(loopC).active = False
        If loopC = light_last Then
            Light_Next_Open = light_last + 1
            Exit Function
        End If
        loopC = loopC + 1
    Loop
    Light_Next_Open = loopC
    Exit Function
ErrorHandler:
    Light_Next_Open = 1
End Function

Public Function Light_Find(ByVal id As Long) As Long
    'Find the index related to the handle
    On Error GoTo ErrorHandler:
    Dim loopC As Long
    loopC = 1
    Do Until light_list(loopC).id = id
        If loopC = light_last Then
            Light_Find = 0
            Exit Function
        End If
        loopC = loopC + 1
    Loop
    Light_Find = loopC
    Exit Function
ErrorHandler:
    Light_Find = 0
End Function

Public Function BuildLightId(ByVal map_x As Integer, ByVal map_y As Integer) As Long
    On Error GoTo BuildLightId_Err
    BuildLightId = CLng(map_x) * LIGHT_ID_ROW_FACTOR + map_y
    Exit Function
BuildLightId_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.BuildLightId", Erl)
    Resume Next
End Function

Public Function Light_Remove_All() As Boolean
    On Error GoTo Light_Remove_All_Err
    Dim Index As Long
    For Index = 1 To light_last
        'Make sure it's a legal index
        If Light_Check(Index) Then
            Light_Destroy Index
        End If
    Next Index
    Light_Remove_All = True
    Exit Function
Light_Remove_All_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.Light_Remove_All", Erl)
    Resume Next
End Function

Private Sub Light_Destroy(ByVal light_index As Long)
    On Error GoTo Light_Destroy_Err
    Dim temp As Light
    Light_Erase light_index
    light_list(light_index) = temp
    UpdateLights = True
    'Update array size
    If light_index = light_last Then
        Do Until light_list(light_last).active
            light_last = light_last - 1
            If light_last = 0 Then
                light_count = 0
                Exit Sub
            End If
        Loop
        ReDim Preserve light_list(1 To light_last)
    End If
    light_count = light_count - 1
    Exit Sub
Light_Destroy_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.Light_Destroy", Erl)
    Resume Next
End Sub

Private Sub Light_Erase(ByVal light_index As Long)
    On Error GoTo Light_Erase_Err
    UpdateLights = True
    Exit Sub
Light_Erase_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesCuadradas.Light_Erase", Erl)
    Resume Next
End Sub
