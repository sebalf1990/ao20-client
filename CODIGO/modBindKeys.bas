Attribute VB_Name = "modBindKeys"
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
Type tBoton
    TipoAccion As Integer
    SendString As String
    hlist As Integer
    invslot As Integer
End Type

Type tBindedKey
    KeyCode As Integer
    Name As String
End Type

Public ServerIndex      As String
Public NUMBINDS         As Integer
Public ACCION1          As e_MouseAction
Public ACCION2          As e_MouseAction
Public ACCION3          As e_MouseAction
Public BindKeys()       As tBindedKey
Public BotonElegido     As Integer
Public MacroTipoElegido As Byte
Public Const HOTKEY_LABEL_MAX_CHARS As Integer = 4
Public Const KEY_UNASSIGNED         As Integer = 0
Private Const HOTKEY_LABEL_DELETE   As String = "Supr"
Private Const HOTKEY_LABEL_INSERT   As String = "Ins"
Private Const HOTKEY_LABEL_HOME     As String = "Ini"
Private Const HOTKEY_LABEL_END      As String = "Fin"
Private Const HOTKEY_LABEL_PAGEUP   As String = "RPg"
Private Const HOTKEY_LABEL_PAGEDOWN As String = "APg"
Private Const HOTKEY_LABEL_SPACE    As String = "Esp"
Private Const HOTKEY_LABEL_TAB      As String = "Tab"
Private Const HOTKEY_LABEL_BACK     As String = "Bor"
Private Const HOTKEY_LABEL_SHIFT    As String = "Shf"
Private Const HOTKEY_LABEL_CONTROL  As String = "Ctrl"
Private Const HOTKEY_LABEL_ALT      As String = "Alt"
Private Const HOTKEY_LABEL_NUMPAD   As String = "N"
Public HotkeyLabels(HotKeyCount - 1)      As String
Public HotkeyLabelWidths(HotKeyCount - 1) As Integer
Private hotkeyLabelsReady                 As Boolean

Public Enum e_KeyAction
    eAttack = 1
    eLoot = 2
    eDrop = 3
    eUseItem = 4
    eEquipItem = 5
    eChangeSafe = 6
    eHideNames = 7
    ePartyToggle = 8
    eSteal = 9
    eRefreshPosition = 10
    eHide = 11
    eShowOnline = 12
    eScreenShoot = 13
    eMoveUp = 14
    eMoveDown = 15
    eMoveLeft = 16
    eMoveRight = 17
    eClanCall = 18
    eGameStats = 19
    eClanMark = 20
    eMeditate = 21
    eExitGame = 22
    eTaming = 23
    eHKey1 = 24
    eHKey2 = 25
    eHKey3 = 26
    eHKey4 = 27
    eHKey5 = 28
    eHKey6 = 29
    eHKey7 = 30
    eHKey8 = 31
    eHKey9 = 32
    eHKey10 = 33
    eSendText = 34
    eOpenMap = 35
    eSegResu = 36
    eQuestList = 37
    eGroupList = 38
    eToggleSound = 39
    eToggleMusic = 40
    eToggleViewportFullscreen = 41
    eToggleInventoryWindow = 42
    eToggleSpellsWindow = 43
    eToggleViewportDebug = 44
    eHKey11 = 45
    eHKey12 = 46
    eHKey13 = 47
    eHKey14 = 48
    eHKey15 = 49
    eHKey16 = 50
    eHKey17 = 51
    eHKey18 = 52
    eHKey19 = 53
    eHKey20 = 54
    eToggleAutoCombat = 55 ' AO20: 41-54 son binds propios (viewport y hotkeys 11-20); el oficial usa 41
    [eMaxBinds]
End Enum

Public Enum e_MouseAction
    eThrowOrLook
    eInteract
    eAttack
    eWhisper
    eUnknown
End Enum

Const CustomKeyMappingFile  As String = "\..\Recursos\OUTPUT\Teclas.ini"
Const DefaultKeyMappingFile As String = "\..\Recursos\OUTPUT\DefaultKey.ini"

Public Sub LoadBindedKeys()
    On Error GoTo LoadBindedKeys_Err

    Dim defaultFile       As String
    Dim customFile        As String
    Dim filePaths         As Variant
    Dim filePath          As Variant
    Dim fileNumber        As Integer
    Dim fileContent       As String
    Dim normalizedContent As String
    Dim defaultBinds      As clsIniManager
    Dim userBinds         As clsIniManager
    Dim bindIndex         As Long
    Dim bindValue         As String

    defaultFile = App.path & DefaultKeyMappingFile
    customFile = App.path & CustomKeyMappingFile

    If Not FileExist(defaultFile, vbArchive) Then
        MsgBox JsonLanguage.Item("MENSAJE_ARCHIVO_REQUERIDO") & defaultFile, vbCritical + vbOKOnly, JsonLanguage.Item("TITULO_ERROR")
        End
    End If

    ' Si no existe el Teclas.ini lo creamos como copia del DefaultKey.ini
    If Not FileExist(customFile, vbArchive) Then
        Call FileSystem.FileCopy(defaultFile, customFile)
    End If

    ' Normalizar ambos archivos a CRLF, escribiendo solo si hubo cambios
    filePaths = Array(defaultFile, customFile)

    For Each filePath In filePaths
        fileNumber = FreeFile()
        Open CStr(filePath) For Binary Access Read As #fileNumber
        fileContent = Space$(LOF(fileNumber))
        If LOF(fileNumber) > 0 Then Get #fileNumber, , fileContent
        Close #fileNumber
        fileNumber = 0

        normalizedContent = Replace$(fileContent, vbCrLf, vbLf)
        normalizedContent = Replace$(normalizedContent, vbCr, vbLf)
        normalizedContent = Replace$(normalizedContent, vbLf, vbCrLf)

        If normalizedContent <> fileContent Then
            fileNumber = FreeFile()
            Open CStr(filePath) For Binary Access Write As #fileNumber
            Put #fileNumber, , normalizedContent
            Close #fileNumber
            fileNumber = 0
        End If
    Next filePath

    ' Cargar configuraciones
    Set defaultBinds = New clsIniManager
    Call defaultBinds.Initialize(defaultFile)

    Set userBinds = New clsIniManager
    Call userBinds.Initialize(customFile)

    NUMBINDS = eMaxBinds - 1

    ACCION1 = GetAction(DefaultBinds, UserBinds, 1)
    ACCION2 = GetAction(DefaultBinds, UserBinds, 2)
    ACCION3 = GetAction(DefaultBinds, UserBinds, 3)

    ReDim Preserve BindKeys(1 To NUMBINDS) As tBindedKey

    For bindIndex = 1 To NUMBINDS
        bindValue = GetBind(defaultBinds, userBinds, CStr(bindIndex))
        BindKeys(bindIndex).KeyCode = val(General_Field_Read(1, bindValue, ","))
        BindKeys(bindIndex).Name = BindDisplayName(BindKeys(bindIndex).KeyCode, General_Field_Read(2, bindValue, ","))
    Next bindIndex

    Set defaultBinds = Nothing
    Set userBinds = Nothing
    Call WarnDuplicatedBinds
    Call InvalidateHotkeyLabels
    Exit Sub

LoadBindedKeys_Err:
    If fileNumber <> 0 Then Close #fileNumber
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.LoadBindedKeys", Erl)
    Resume Next
End Sub

' E5: las teclas de funcion se rotulan por su keycode (el ini traia bind 22 = 123 rotulado "F11" siendo F12).
' El keycode es lo que manda; el rotulo es solo para mostrar.
Private Function BindDisplayName(ByVal bindKeyCode As Integer, ByVal storedName As String) As String
    If bindKeyCode >= vbKeyF1 And bindKeyCode <= vbKeyF12 Then
        BindDisplayName = "F" & (bindKeyCode - vbKeyF1 + 1)
    Else
        BindDisplayName = storedName
    End If
End Function

' E5: avisa (log del viewport) si dos acciones comparten la misma tecla: en Accionar gana el primer Case
' que coincida y la otra accion nunca se dispara. Las teclas en 0 (sin asignar) no cuentan.
Private Sub WarnDuplicatedBinds()
    On Error GoTo WarnDuplicatedBinds_Err
    Dim firstBind As Integer
    Dim secondBind As Integer
    For firstBind = 1 To NUMBINDS - 1
        If BindKeys(firstBind).KeyCode <> 0 Then
            For secondBind = firstBind + 1 To NUMBINDS
                If BindKeys(secondBind).KeyCode = BindKeys(firstBind).KeyCode Then
                    Call ViewportDebug_AppendDiagLog("[Binds] duplicated key " & BindKeys(firstBind).KeyCode & " (" & BindKeys(firstBind).Name & ") on binds " & firstBind & " and " & secondBind & ": only one of them will fire")
                End If
            Next secondBind
        End If
    Next firstBind
    Exit Sub
WarnDuplicatedBinds_Err:
    Call RegistrarError(Err.Number, Err.Description, "modBindKeys.WarnDuplicatedBinds", Erl)
    Resume Next
End Sub

Private Function GetAction(ByRef DefaultBinds As clsIniManager, ByRef UserBinds As clsIniManager, ByVal Index As Integer) As e_MouseAction
    Dim temp As String
    temp = UserBinds.GetValue("INIT", "ACCION" & Index)
    GetAction = ParseMouseAction(Trim(temp))
    If GetAction = e_MouseAction.eUnknown Then
        GetAction = ParseOldMouseAction(temp)
        If GetAction = e_MouseAction.eUnknown Then
            temp = DefaultBinds.GetValue("INIT", "ACCION" & Index)
            GetAction = ParseMouseAction(Trim(temp))
        End If
    End If
End Function

Private Function GetBind(ByRef DefaultBinds As clsIniManager, ByRef UserBinds As clsIniManager, ByVal key As String) As String
    GetBind = UserBinds.GetValue("USER", key)
    If GetBind = vbNullString Then
        GetBind = DefaultBinds.GetValue("DEFAULTS", key)
    End If
End Function

Public Sub SaveBindedKeys()
    On Error GoTo SaveBindedKeys_Err
    Dim lC As Integer, Arch As String
    Arch = App.path & CustomKeyMappingFile
    Call General_Var_Write(Arch, "INIT", "NUMBINDS", Int(NUMBINDS))
    Call General_Var_Write(Arch, "INIT", "ACCION1", MouseActionToString(ACCION1))
    Call General_Var_Write(Arch, "INIT", "ACCION2", MouseActionToString(ACCION2))
    Call General_Var_Write(Arch, "INIT", "ACCION3", MouseActionToString(ACCION3))
    For lC = 1 To NUMBINDS
        Call General_Var_Write(Arch, "USER", CStr(lC), CStr(BindKeys(lC).KeyCode) & "," & BindKeys(lC).Name)
    Next lC
    lC = 0
    Exit Sub
SaveBindedKeys_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.SaveBindedKeys", Erl)
    Resume Next
End Sub

Sub LoadDefaultBinds()
    On Error GoTo LoadDefaultBinds_Err
    Dim DefaultBinds As New clsIniManager
    Call DefaultBinds.Initialize(App.path & DefaultKeyMappingFile)
    Dim Index As Integer, temp As String
    For Index = 1 To NUMBINDS
        temp = DefaultBinds.GetValue("DEFAULTS", CStr(Index))
        BindKeys(Index).KeyCode = val(General_Field_Read(1, temp, ","))
        BindKeys(Index).Name = BindDisplayName(BindKeys(Index).KeyCode, General_Field_Read(2, temp, ","))
    Next Index
    Set DefaultBinds = Nothing
    Call InvalidateHotkeyLabels
    Exit Sub
LoadDefaultBinds_Err:
    Call RegistrarError(Err.Number, Err.Description, "modBindKeys.LoadDefaultBinds", Erl)
    Resume Next
End Sub

Sub LoadDefaultBinds2()
    On Error GoTo LoadDefaultBinds2_Err
    Dim DefaultBinds As New clsIniManager
    Call DefaultBinds.Initialize(App.path & DefaultKeyMappingFile)
    Dim Index As Integer, temp As String
    For Index = 1 To NUMBINDS
        temp = DefaultBinds.GetValue("DEFAULTSMODERN", CStr(Index))
        BindKeys(Index).KeyCode = val(General_Field_Read(1, temp, ","))
        BindKeys(Index).Name = BindDisplayName(BindKeys(Index).KeyCode, General_Field_Read(2, temp, ","))
    Next Index
    Set DefaultBinds = Nothing
    Call InvalidateHotkeyLabels
    Exit Sub
LoadDefaultBinds2_Err:
    Call RegistrarError(Err.Number, Err.Description, "modBindKeys.LoadDefaultBinds2", Erl)
    Resume Next
End Sub

Private Function IsQuestPanelOpen() As Boolean
    On Error GoTo IsQuestPanelOpen_Err
    Dim loadedForm As Form
    For Each loadedForm In Forms
        If loadedForm.name = "FrmQuests" Then
            IsQuestPanelOpen = loadedForm.visible
            Exit Function
        End If
    Next loadedForm
    Exit Function
IsQuestPanelOpen_Err:
    Call RegistrarError(Err.Number, Err.Description, "modBindKeys.IsQuestPanelOpen", Erl)
End Function

Public Function Accionar(ByVal KeyCode As Integer) As Boolean
    On Error GoTo Accionar_Err
    Select Case KeyCode
        Case BindKeys(1).KeyCode
            If UserStats.estado = 1 Then
                With FontTypes(FontTypeNames.FONTTYPE_INFO)
                    Call ShowConsoleMsg(JsonLanguage.Item("MENSAJE_ESTAS_MUERTO"), .red, .green, .blue, .bold, .italic) ' MENSAJE_ESTAS_MUERTO=¡Estás muerto!
                End With
                Exit Function
            End If
            If UserDescansar Then Exit Function
            If MainTimer.Check(TimersIndex.CastAttack, False) Then
                If WriteAttack() Then
                    Call MainTimer.Restart(TimersIndex.AttackSpell)
                End If
            End If
        Case BindKeys(eLoot).keyCode
            If UserStats.estado = 1 Then
                With FontTypes(FontTypeNames.FONTTYPE_INFO)
                    Call ShowConsoleMsg(JsonLanguage.Item("MENSAJE_ESTAS_MUERTO"), .red, .green, .blue, .bold, .italic) ' MENSAJE_ESTAS_MUERTO=¡Estás muerto!
                End With
                Exit Function
            End If
            If Not Comerciando Then
                Call AgarrarItem
            Else
                Call AddtoRichTextBox(frmMain.RecTxt, JsonLanguage.Item("MENSAJE_NO_PODES_AGARRAR_OBJETOS_MIENTRAS_COMERCIAS"), 255, 0, 32, False, False, False)
            End If
        Case BindKeys(eDrop).keyCode
            If UserStats.estado = 1 Then
                With FontTypes(FontTypeNames.FONTTYPE_INFO)
                    Call ShowConsoleMsg(JsonLanguage.Item("MENSAJE_ESTAS_MUERTO"), .red, .green, .blue, .bold, .italic) ' MENSAJE_ESTAS_MUERTO=¡Estás muerto!
                End With
                Exit Function
            End If
            If Not Comerciando Then
                Call TirarItem
            Else
                Call AddtoRichTextBox(frmMain.RecTxt, JsonLanguage.Item("MENSAJE_NO_PODES_TIRAR_OBJETOS_MIENTRAS_COMERCIAS"), 255, 0, 32, False, False, False)
            End If
        Case BindKeys(eChangeSafe).keyCode
            If SeguroGame Then
                Call AddtoRichTextBox(frmMain.RecTxt, JsonLanguage.Item("MENSAJE_DESACTIVAR_SEGURO_CON_SEG"), 255, 0, 0, True, False, False)
            Else
                Call WriteSafeToggle
            End If
        Case BindKeys(eShowOnline).keyCode
            MostrarOnline = Not MostrarOnline
        Case BindKeys(eHideNames).keyCode
            Nombres = Not Nombres
        Case BindKeys(ePartyToggle).keyCode
            Call WriteParyToggle
        Case BindKeys(eSteal).keyCode
            If UserStats.estado = 1 Then
                With FontTypes(FontTypeNames.FONTTYPE_INFO)
                    Call ShowConsoleMsg(JsonLanguage.Item("MENSAJE_ESTAS_MUERTO"), .red, .green, .blue, .bold, .italic) ' MENSAJE_ESTAS_MUERTO=¡Estás muerto!
                End With
                Exit Function
            End If
            Call WriteWork(eSkill.Robar)
        Case BindKeys(eClanCall).keyCode
            If IntervaloPermiteLLamadaClan Then Call WriteLlamadadeClan
        Case BindKeys(eClanMark).keyCode
            If IntervaloPermiteLLamadaClan Then Call WriteMarcaDeClan
        Case BindKeys(eEquipItem).keyCode
            If UserStats.estado = 1 Then
                With FontTypes(FontTypeNames.FONTTYPE_INFO)
                    Call ShowConsoleMsg(JsonLanguage.Item("MENSAJE_ESTAS_MUERTO"), .red, .green, .blue, .bold, .italic) ' MENSAJE_ESTAS_MUERTO=¡Estás muerto!
                End With
                Exit Function
            End If
            Call EquipSelectedItem
        Case BindKeys(eUseItem).keyCode
            Call UseItemKey
        Case BindKeys(eRefreshPosition).keyCode
            If MainTimer.Check(TimersIndex.SendRPU) Then
                Call WriteRequestPositionUpdate
                Beep
            End If
        Case BindKeys(eHide).keyCode
            If UserStats.estado = 1 Then
                With FontTypes(FontTypeNames.FONTTYPE_INFO)
                    Call ShowConsoleMsg(JsonLanguage.Item("MENSAJE_ESTAS_MUERTO"), .red, .green, .blue, .bold, .italic) ' MENSAJE_ESTAS_MUERTO=¡Estás muerto!
                End With
                Exit Function
            End If
            Call WriteWork(eSkill.Ocultarse)
        Case BindKeys(eGameStats).keyCode
            Call SaveSetting("OPCIONES", "FPSFLAG", FPSFLAG)
        Case BindKeys(eMeditate).keyCode
            If UserStats.minman = UserStats.maxman Then Exit Function
            If UserStats.estado = 1 Then
                With FontTypes(FontTypeNames.FONTTYPE_INFO)
                    Call ShowConsoleMsg(JsonLanguage.Item("MENSAJE_ESTAS_MUERTO"), .red, .green, .blue, .bold, .italic) ' MENSAJE_ESTAS_MUERTO=¡Estás muerto!
                End With
                Exit Function
            End If
            Call WriteMeditate
        Case BindKeys(eExitGame).keyCode
            Call WriteQuit
        Case BindKeys(eTaming).keyCode
            If UserStats.estado = 1 Then
                With FontTypes(FontTypeNames.FONTTYPE_INFO)
                    Call ShowConsoleMsg(JsonLanguage.Item("MENSAJE_ESTAS_MUERTO"), .red, .green, .blue, .bold, .italic) ' MENSAJE_ESTAS_MUERTO=¡Estás muerto!
                End With
            Else
                Call WriteWork(eSkill.Domar)
            End If
        Case BindKeys(e_KeyAction.eHKey1).KeyCode
            Call DoHotKey(0)
        Case BindKeys(e_KeyAction.eHKey2).KeyCode
            Call DoHotKey(1)
        Case BindKeys(e_KeyAction.eHKey3).KeyCode
            Call DoHotKey(2)
        Case BindKeys(e_KeyAction.eHKey4).KeyCode
            Call DoHotKey(3)
        Case BindKeys(e_KeyAction.eHKey5).KeyCode
            Call DoHotKey(4)
        Case BindKeys(e_KeyAction.eHKey6).KeyCode
            Call DoHotKey(5)
        Case BindKeys(e_KeyAction.eHKey7).KeyCode
            Call DoHotKey(6)
        Case BindKeys(e_KeyAction.eHKey8).KeyCode
            Call DoHotKey(7)
        Case BindKeys(e_KeyAction.eHKey9).KeyCode
            Call DoHotKey(8)
        Case BindKeys(e_KeyAction.eHKey10).KeyCode
            Call DoHotKey(9)
        Case BindKeys(e_KeyAction.eHKey11).KeyCode
            Call DoHotKey(10)
        Case BindKeys(e_KeyAction.eHKey12).KeyCode
            Call DoHotKey(11)
        Case BindKeys(e_KeyAction.eHKey13).KeyCode
            Call DoHotKey(12)
        Case BindKeys(e_KeyAction.eHKey14).KeyCode
            Call DoHotKey(13)
        Case BindKeys(e_KeyAction.eHKey15).KeyCode
            Call DoHotKey(14)
        Case BindKeys(e_KeyAction.eHKey16).KeyCode
            Call DoHotKey(15)
        Case BindKeys(e_KeyAction.eHKey17).KeyCode
            Call DoHotKey(16)
        Case BindKeys(e_KeyAction.eHKey18).KeyCode
            Call DoHotKey(17)
        Case BindKeys(e_KeyAction.eHKey19).KeyCode
            Call DoHotKey(18)
        Case BindKeys(e_KeyAction.eHKey20).KeyCode
            Call DoHotKey(19)
        Case BindKeys(eOpenMap).KeyCode
            If frmMapaGrande.visible Then
                frmMapaGrande.visible = False
            Else
                Call frmMapaGrande.CalcularPosicionMAPA
                frmMapaGrande.Picture = LoadInterface("ventanamapa.bmp")
                frmMapaGrande.Show , frmMain
            End If
        Case BindKeys(eSegResu).KeyCode
            Call WriteSeguroResu
        Case BindKeys(eQuestList).KeyCode
            If IsQuestPanelOpen() Then
                Unload FrmQuests
            Else
                Call WriteQuestListRequest
            End If
        Case BindKeys(eGroupList).KeyCode
            If FrmGrupo.visible = False Then
                Call WriteRequestGrupo
            End If
        Case BindKeys(eToggleSound).KeyCode
            Call frmOpciones.ToggleSoundEffects
        Case BindKeys(eToggleMusic).KeyCode
            Call frmOpciones.ToggleMusic
        Case BindKeys(e_KeyAction.eToggleAutoCombat).keyCode
            If UserStats.estado = 1 Then
                With FontTypes(FontTypeNames.FONTTYPE_INFO)
                    Call ShowConsoleMsg(JsonLanguage.Item("MENSAJE_ESTAS_MUERTO"), .red, .green, .blue, .bold, .italic) ' MENSAJE_ESTAS_MUERTO=¡Estás muerto!
                End With
                Exit Function
            End If
            Call WriteToggleAutoCombat
        Case Else
            Accionar = False
            Exit Function
    End Select
    Accionar = True
    Exit Function
Accionar_Err:
    Call RegistrarError(Err.Number, Err.Description, "modBindKeys.Accionar", Erl)
    Resume Next
End Function

Public Sub DoHotKey(ByVal HkSlot As Byte)
    If Not IsSet(FeatureToggles, eEnableHotkeys) Then Exit Sub
    If HotkeyList(HkSlot).Type = e_HotkeyType.Command Then
        If LenB(HotkeyList(HkSlot).CommandText) > 0 Then
            Call ParseUserCommand(HotkeyList(HkSlot).CommandText)
        End If
        Exit Sub
    End If
    If UserStats.estado = 1 Then
        With FontTypes(FontTypeNames.FONTTYPE_INFO)
            Call ShowConsoleMsg(JsonLanguage.Item("MENSAJE_ESTAS_MUERTO"), .red, .green, .blue, .bold, .italic) ' MENSAJE_ESTAS_MUERTO=¡Estás muerto!
        End With
        Exit Sub
    End If
    If HotkeyList(HkSlot).Index > 0 Then
        Call FormParser.Parse_Form(GetGameplayForm)
        UsaLanzar = False
        UsingSkill = 0
        If CursoresGraficos = 0 Then
            GetGameplayForm.MousePointer = vbDefault
        End If
    End If
    Call WriteUseHKeySlot(HkSlot)
End Sub

Public Function GetHotkeyLabel(ByVal HkSlot As Integer) As String
    On Error GoTo GetHotkeyLabel_Err
    Dim bindIndex As Integer
    ' AO20: slots 10-19 are the second bar (binds eHKey11..eHKey20, not contiguous with eHKey10)
    If HkSlot < 10 Then
        bindIndex = e_KeyAction.eHKey1 + HkSlot
    Else
        bindIndex = e_KeyAction.eHKey11 + (HkSlot - 10)
    End If
    Dim boundKeyCode As Integer
    boundKeyCode = BindKeys(bindIndex).keyCode
    If boundKeyCode = 0 Then Exit Function
    Select Case boundKeyCode
        Case vbKeyDelete:   GetHotkeyLabel = HOTKEY_LABEL_DELETE
        Case vbKeyInsert:   GetHotkeyLabel = HOTKEY_LABEL_INSERT
        Case vbKeyHome:     GetHotkeyLabel = HOTKEY_LABEL_HOME
        Case vbKeyEnd:      GetHotkeyLabel = HOTKEY_LABEL_END
        Case vbKeyPageUp:   GetHotkeyLabel = HOTKEY_LABEL_PAGEUP
        Case vbKeyPageDown: GetHotkeyLabel = HOTKEY_LABEL_PAGEDOWN
        Case vbKeySpace:    GetHotkeyLabel = HOTKEY_LABEL_SPACE
        Case vbKeyTab:      GetHotkeyLabel = HOTKEY_LABEL_TAB
        Case vbKeyBack:     GetHotkeyLabel = HOTKEY_LABEL_BACK
        Case vbKeyShift:    GetHotkeyLabel = HOTKEY_LABEL_SHIFT
        Case vbKeyControl:  GetHotkeyLabel = HOTKEY_LABEL_CONTROL
        Case vbKeyMenu:     GetHotkeyLabel = HOTKEY_LABEL_ALT
        Case vbKeyNumpad0 To vbKeyNumpad9
            GetHotkeyLabel = HOTKEY_LABEL_NUMPAD & CStr(boundKeyCode - vbKeyNumpad0)
        Case Else
            GetHotkeyLabel = Left$(BindKeys(bindIndex).name, HOTKEY_LABEL_MAX_CHARS)
    End Select
    Exit Function
GetHotkeyLabel_Err:
    Call RegistrarError(Err.Number, Err.Description, "modBindKeys.GetHotkeyLabel", Erl)
End Function

' Llamar siempre que se modifique BindKeys (carga, defaults o guardado desde frmCustomKeys)
Public Sub InvalidateHotkeyLabels()
    hotkeyLabelsReady = False
End Sub

Public Sub EnsureHotkeyLabels()
    On Error GoTo EnsureHotkeyLabels_Err
    If hotkeyLabelsReady Then Exit Sub
    Dim SlotIndex As Integer
    For SlotIndex = 0 To HotKeyCount - 1
        HotkeyLabels(SlotIndex) = GetHotkeyLabel(SlotIndex)
        If LenB(HotkeyLabels(SlotIndex)) <> 0 Then
            HotkeyLabelWidths(SlotIndex) = Engine_Text_Width(HotkeyLabels(SlotIndex), False, 1)
        Else
            HotkeyLabelWidths(SlotIndex) = 0
        End If
    Next SlotIndex
    hotkeyLabelsReady = True
    Exit Sub
EnsureHotkeyLabels_Err:
    Call RegistrarError(Err.Number, Err.Description, "modBindKeys.EnsureHotkeyLabels", Erl)
End Sub

Public Sub TirarItem()
    On Error GoTo TirarItem_Err
    If (frmMain.Inventario.SelectedItem > 0 And frmMain.Inventario.SelectedItem < MAX_INVENTORY_SLOTS + 1) Or (frmMain.Inventario.SelectedItem = FLAGORO) Then
        If frmMain.Inventario.Amount(frmMain.Inventario.SelectedItem) = 1 Then
            If ObjData(frmMain.Inventario.ObjIndex(frmMain.Inventario.SelectedItem)).Destruye = 0 Then
                Call WriteDrop(frmMain.Inventario.SelectedItem, 1)
            Else
                PreguntaScreen = "El item se destruira al tirarlo ¿Esta seguro?"
                Pregunta = True
                DestItemSlot = frmMain.Inventario.SelectedItem
                DestItemCant = 1
                PreguntaLocal = True
                PreguntaNUM = 1
            End If
        Else
            If frmMain.Inventario.Amount(frmMain.Inventario.SelectedItem) > 1 Then
                frmCantidad.Picture = LoadInterface("cantidad.bmp")
                frmCantidad.Show , frmMain
            End If
        End If
    End If
    Exit Sub
TirarItem_Err:
    Call RegistrarError(Err.Number, Err.Description, "modBindKeys.TirarItem", Erl)
    Resume Next
End Sub

Public Sub AgarrarItem()
    On Error GoTo AgarrarItem_Err
    Call WritePickUp
    Exit Sub
AgarrarItem_Err:
    Call RegistrarError(Err.Number, Err.Description, "modBindKeys.AgarrarItem", Erl)
    Resume Next
End Sub

Public Function BuscarObjEnInv(ObjIndex) As Byte
    On Error GoTo BuscarObjEnInv_Err
    'Devuelve el slot del inventario donde se encuentra el obj
    Dim i As Byte
    For i = 1 To 42
        If frmMain.Inventario.ObjIndex(i) = ObjIndex Then
            BuscarObjEnInv = i
            Exit Function
        End If
    Next i
    BuscarObjEnInv = 0
    Exit Function
BuscarObjEnInv_Err:
    Call RegistrarError(Err.Number, Err.Description, "modBindKeys.BuscarObjEnInv", Erl)
    Resume Next
End Function

Private Function MouseActionToString(ByVal Action As e_MouseAction) As String
    Select Case Action
        Case e_MouseAction.eThrowOrLook
            MouseActionToString = "THROW_LOOK"
        Case e_MouseAction.eInteract
            MouseActionToString = "INTERACT"
        Case e_MouseAction.eAttack
            MouseActionToString = "ATTACK"
        Case e_MouseAction.eWhisper
            MouseActionToString = "WHISPER"
    End Select
End Function

Private Function ParseMouseAction(ByVal str As String) As e_MouseAction
    Select Case str
        Case "THROW_LOOK"
            ParseMouseAction = e_MouseAction.eThrowOrLook
        Case "INTERACT"
            ParseMouseAction = e_MouseAction.eInteract
        Case "ATTACK"
            ParseMouseAction = e_MouseAction.eAttack
        Case "WHISPER"
            ParseMouseAction = e_MouseAction.eWhisper
        Case Else
            ParseMouseAction = e_MouseAction.eUnknown
    End Select
End Function

Private Function ParseOldMouseAction(ByVal str As String) As e_MouseAction
    If str = vbNullString Then
        ParseOldMouseAction = e_MouseAction.eUnknown
    End If
    Dim value As Integer
    value = val(str)
    Select Case value
        Case 0
            ParseOldMouseAction = e_MouseAction.eThrowOrLook
        Case 1
            ParseOldMouseAction = e_MouseAction.eInteract
        Case 2
            ParseOldMouseAction = e_MouseAction.eAttack
        Case 4
            ParseOldMouseAction = e_MouseAction.eWhisper
        Case Else
            ParseOldMouseAction = e_MouseAction.eUnknown
    End Select
End Function
