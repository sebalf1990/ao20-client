VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsLucesRedondas"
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

Private Type tLight
    RGBcolor As RGBA
    active As Boolean
    map_x As Long
    map_y As Long
    range As Long
End Type

Private light_list() As tLight
Private NumLights    As Integer

Friend Function Create_Light_To_Map(ByVal map_x As Byte, ByVal map_y As Byte, color As RGBA, Optional range As Byte = 3)
    On Error GoTo Create_Light_To_Map_Err
    Dim light_index As Integer
    light_index = FindFreeLightSlot()
    If light_index > NumLights Then
        NumLights = light_index
        ReDim Preserve light_list(1 To NumLights) As tLight
    End If
    With light_list(light_index)
        .RGBcolor = color
        'Alpha (Si borras esto RE KB!!)
        .RGBcolor.A = 255
        .range = range
        .active = True
        .map_x = map_x
        .map_y = map_y
    End With
    UpdateLights = True
    Exit Function
Create_Light_To_Map_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesRedondas.Create_Light_To_Map", Erl)
    Resume Next
End Function

Private Function FindFreeLightSlot() As Integer
    On Error GoTo FindFreeLightSlot_Err
    Dim slot As Integer
    For slot = 1 To NumLights
        If Not light_list(slot).active Then
            FindFreeLightSlot = slot
            Exit Function
        End If
    Next slot
    FindFreeLightSlot = NumLights + 1
    Exit Function
FindFreeLightSlot_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesRedondas.FindFreeLightSlot", Erl)
    Resume Next
End Function

Public Function Delete_Light_To_Map(ByVal x As Byte, ByVal y As Byte)
    On Error GoTo Delete_Light_To_Map_Err
    Dim i As Long
    For i = 1 To NumLights
        If light_list(i).active And light_list(i).map_x = x And light_list(i).map_y = y Then
            Delete_Light_To_Index i
            Exit Function
        End If
    Next i
    Exit Function
Delete_Light_To_Map_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesRedondas.Delete_Light_To_Map", Erl)
    Resume Next
End Function

Public Function Delete_Light_To_Index(ByVal light_index As Integer, Optional RenderFinal As Boolean = True)
    On Error GoTo Delete_Light_To_Index_Err
    Dim min_x As Integer
    Dim min_y As Integer
    Dim max_x As Integer
    Dim max_y As Integer
    Dim Ya    As Integer
    Dim Xa    As Integer
    light_list(light_index).active = False
    min_x = light_list(light_index).map_x - light_list(light_index).range
    max_x = light_list(light_index).map_x + light_list(light_index).range
    min_y = light_list(light_index).map_y - light_list(light_index).range
    max_y = light_list(light_index).map_y + light_list(light_index).range
    UpdateLights = True
    For Ya = min_y To max_y
        For Xa = min_x To max_x
            If InMapBounds(Xa, Ya) Then
                MapData(Xa, Ya).light_value(0) = COLOR_EMPTY
                MapData(Xa, Ya).light_value(1) = COLOR_EMPTY
                MapData(Xa, Ya).light_value(2) = COLOR_EMPTY
                MapData(Xa, Ya).light_value(3) = COLOR_EMPTY
            End If
        Next Xa
    Next Ya
    Exit Function
Delete_Light_To_Index_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesRedondas.Delete_Light_To_Index", Erl)
    Resume Next
End Function

Public Sub RenderGlowAll(ByVal min_x As Long, ByVal max_x As Long, ByVal min_y As Long, ByVal max_y As Long, ByVal start_x As Long, ByVal start_y As Long)
    On Error GoTo RenderGlowAll_Err
    Dim light_index As Long
    Dim range_tiles As Long
    Dim center_x    As Single
    Dim center_y    As Single
    For light_index = 1 To NumLights
        With light_list(light_index)
            If .active Then
                range_tiles = .range
                If range_tiles > GLOW_MAX_RANGE_TILES Then range_tiles = GLOW_MAX_RANGE_TILES
                If .map_x + range_tiles >= min_x And .map_x - range_tiles <= max_x And .map_y + range_tiles >= min_y And .map_y - range_tiles <= max_y Then
                    center_x = start_x + (.map_x - min_x) * TilePixelWidth + TilePixelWidth \ 2
                    center_y = start_y + (.map_y - min_y) * TilePixelHeight + TilePixelHeight \ 2
                    Call RenderLightGlow(center_x, center_y, range_tiles * TilePixelWidth + TilePixelWidth \ 2, .RGBcolor)
                End If
            End If
        End With
    Next light_index
    Exit Sub
RenderGlowAll_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesRedondas.RenderGlowAll", Erl)
    Resume Next
End Sub

Public Function HasVisibleGlow(ByVal min_x As Long, ByVal max_x As Long, ByVal min_y As Long, ByVal max_y As Long) As Boolean
    On Error GoTo HasVisibleGlow_Err
    ' Mismo culling que RenderGlowAll: sin ninguna luz que dibujar el pase de brillo no toca el device
    Dim light_index As Long
    Dim range_tiles As Long
    For light_index = 1 To NumLights
        With light_list(light_index)
            If .active Then
                range_tiles = .range
                If range_tiles > GLOW_MAX_RANGE_TILES Then range_tiles = GLOW_MAX_RANGE_TILES
                If .map_x + range_tiles >= min_x And .map_x - range_tiles <= max_x And .map_y + range_tiles >= min_y And .map_y - range_tiles <= max_y Then
                    HasVisibleGlow = True
                    Exit Function
                End If
            End If
        End With
    Next light_index
    Exit Function
HasVisibleGlow_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesRedondas.HasVisibleGlow", Erl)
End Function

Public Function Delete_All_LigthRound(Optional RenderFinal As Boolean = True)
    On Error GoTo Delete_All_LigthRound_Err
    If NumLights > 0 Then Erase light_list
    NumLights = 0
    UpdateLights = True
    Exit Function
Delete_All_LigthRound_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsLucesRedondas.Delete_All_LigthRound", Erl)
    Resume Next
End Function
