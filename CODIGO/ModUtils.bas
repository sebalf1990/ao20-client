Attribute VB_Name = "ModUtils"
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
' Usable tile bounds within a single map (shared by minimap rendering and dot projection)
Public Const MINIMAP_MIN_TILE_X  As Long = 14
Public Const MINIMAP_MAX_TILE_X  As Long = 87
Public Const MINIMAP_MIN_TILE_Y  As Long = 11
Public Const MINIMAP_MAX_TILE_Y  As Long = 90
Public Const MINIMAP_TILE_COUNT_X As Long = 74  ' MAX_TILE_X - MIN_TILE_X + 1
Public Const MINIMAP_TILE_COUNT_Y As Long = 80  ' MAX_TILE_Y - MIN_TILE_Y + 1

' Last centered-minimap viewport state -- written by RenderMinimapCentered,
' read by SetMinimapPosition to project ally dots onto the current view.
Public MinimapVP_SrcX     As Long   ' viewport top-left X in world-image pixels
Public MinimapVP_SrcY     As Long   ' viewport top-left Y in world-image pixels
Public MinimapVP_SrcW     As Long   ' viewport width  in world-image pixels
Public MinimapVP_SrcH     As Long   ' viewport height in world-image pixels
Public MinimapVP_DestW As Long  ' minimap control width  in screen pixels
Public MinimapVP_DestH As Long ' minimap control height in screen pixels
Public MinimapVP_MapGridX As Long   ' player map grid column in the world image
Public MinimapVP_MapGridY As Long   ' player map grid row    in the world image
Public MinimapVP_CellPxW  As Double ' world-image pixel width  of one map cell
Public MinimapVP_CellPxH  As Double ' world-image pixel height of one map cell

' Cache del bitmap del minimapa para evitar re-leer del disco en cada refresh del radar.
Public CachedMinimapPicture As StdPicture
Public CachedMinimapResourceMap As Integer

' Colores configurables del radar (cargados de radar_colors.ini al iniciar).
' Cada categoria tiene un par Fill (relleno) y Border (anillo exterior).
Public RadarFill_Hostile As Long, RadarBorder_Hostile As Long
Public RadarFill_NeutralNpc As Long, RadarBorder_NeutralNpc As Long
Public RadarFill_QuestNpc As Long, RadarBorder_QuestNpc As Long
Public RadarFill_GuardiaReal As Long, RadarBorder_GuardiaReal As Long
Public RadarFill_GuardiaCaos As Long, RadarBorder_GuardiaCaos As Long
Public RadarFill_Mascota As Long, RadarBorder_Mascota As Long
Public RadarFill_UserGm As Long, RadarBorder_UserGm As Long
Public RadarFill_UserCiudadano As Long, RadarBorder_UserCiudadano As Long
Public RadarFill_UserCriminal As Long, RadarBorder_UserCriminal As Long
Public RadarFill_UserImperial As Long, RadarBorder_UserImperial As Long
Public RadarFill_UserCaos As Long, RadarBorder_UserCaos As Long
Public RadarFill_PartyMember As Long, RadarBorder_PartyMember As Long
Public RadarFill_ClanMember As Long, RadarBorder_ClanMember As Long
Public RadarFill_Jefe As Long, RadarBorder_Jefe As Long   ' plan radar-v2 E4: jefe sin icono
' Colores de los simbolos de estado de quest dibujados sobre los QuestNpc.
Public RadarQuestSymbol_Available As Long   ' default amarillo brillante
Public RadarQuestSymbol_InProgress As Long  ' default gris claro
Public RadarQuestSymbol_Ready As Long       ' default amarillo brillante
Public RadarNpcSymbol_Sacerdote As Long      ' default azul
Public RadarNpcSymbol_Banquero As Long       ' default dorado
' Tamano del punto del radar: 1=chico(3x3), 2=mediano(4x4), 3=grande(5x5).
Public RadarPointSize As Byte
' Public para permitir reload via /RELOADRADARCOLORS.
Public RadarColorsLoaded As Boolean
' Plan radar-v2 E2b: opciones del radar del jugador (Configuracion.ini, seccion OPCIONES; ventana
' frmRadarOpciones). Las capas ocultas solo se filtran al dibujar: el server manda igual.
Public RadarShowParty As Boolean
Public RadarShowClan As Boolean
Public RadarShowQuests As Boolean
Public RadarShowSymbols As Boolean
Public RadarShowBosses As Boolean
Public RadarShowPings As Boolean       ' plan radar-v2 E6: mostrar las marcas de la party
Public RadarPingButton As Byte         ' 0 apagado, 1 Shift+clic izq (default), 2 Ctrl+clic izq, 3 clic der (no GM)
Public RadarPalette As Byte            ' 0 normal (radar_colors.ini), 1 alto contraste, 2 daltonico
Public RadarPointSizeOption As Byte    ' 0 = el de radar_colors.ini; 1..3 = elegido en las opciones

Private Enum eRadarIcon
    eRadarIconNone = 0
    eRadarIconQuestAvailable = 1
    eRadarIconQuestInProgress = 2
    eRadarIconQuestReady = 3
    eRadarIconSacerdote = 4
    eRadarIconBanquero = 5
    eRadarIconCustom1 = 6
End Enum

Private Const RADAR_ICON_SIZE As Long = 11
Private Const RADAR_ICON_COLOR_KEY As Long = &HFF00FF

Private RadarIconsLoaded As Boolean
Private RadarIconQuestAvailable As StdPicture
Private RadarIconQuestInProgress As StdPicture
Private RadarIconQuestReady As StdPicture
Private RadarIconSacerdote As StdPicture
Private RadarIconBanquero As StdPicture
Private RadarIconCustom1 As StdPicture
' Plan radar-v2 E4: iconos por jefe (interface/radar_jefe_<n>.bmp), cargados a demanda; se recuerda
' tambien el que falta para no ir al disco en cada frame.
Private RadarJefePic(1 To 255) As StdPicture
Private RadarJefePicTried(1 To 255) As Boolean
Private Const RADAR_JEFE_SIZE As Long = 7
' Plan radar-v2 E6: marcas de party en el minimapa (5 s, laten).
Private Type t_MinimapPing
    x As Byte
    y As Byte
    startTick As Long
End Type
Private Const MINIMAP_PING_SLOTS As Long = 5
Private Const MINIMAP_PING_MS As Long = 5000
Private Const MINIMAP_PING_COOLDOWN_MS As Long = 3000
Private MinimapPings(1 To MINIMAP_PING_SLOTS) As t_MinimapPing
Private LastOwnPingTick As Long
Private LastPingPhase As Long
Public StopCreandoCuenta    As Boolean
Public Const DegreeToRadian As Single = 0.01745329251994 'Pi / 180
Public Const RadianToDegree As Single = 57.2958279087977 '180 / Pi
'Nueva seguridad
Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hdc As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hdc As Long, ByVal hObject As Long) As Long
Private Declare Function TransparentBlt Lib "msimg32" (ByVal hdcDest As Long, ByVal nXOriginDest As Long, ByVal nYOriginDest As Long, ByVal nWidthDest As Long, ByVal hHeightDest As Long, ByVal hdcSrc As Long, ByVal nXOriginSrc As Long, ByVal nYOriginSrc As Long, ByVal nWidthSrc As Long, ByVal nHeightSrc As Long, ByVal crTransparent As Long) As Long

'get mac adress
Public Type Tclan
    Alineacion As Byte
    indice As Integer
    nombre As String
End Type

Public ListaClanes  As Boolean
Public ClanesList() As Tclan
Public intro        As Byte
Public InviCounter  As Integer
Type Effect_Type
    FX_Grh     As Grh      '< FxGrh.
    Fx_Index   As Integer  '< Indice del fx.
    ViajeChar  As Integer  '< CharIndex al que viaja.
    DestinoChar As Integer
    Viaje_X    As Integer   '< X hacia donde se dirije.
    End_Effect As Integer  '< Particula De la explosión.
    FxEnd_Effect As Integer  '< Particula De la explosión.
    End_Loops  As Integer  '< Loops del fx de la explosión.
    Viaje_Y    As Integer   '< Y hacia donde se dirije.
    ViajeSpeed As Single   '< Velocidad de viaje.
    Now_Moved  As Long     '< Tiempo del movimiento actual.
    Last_Move  As Long     '< Tiempo del último movimiento.
    Now_X      As Integer  '< Posición X actual
    Now_Y      As Integer  '< Posición Y actual
    Slot_Used  As Boolean  '< Si está usandose este slot.
    wav        As Integer
    DestX As Byte
    DesyY As Byte
End Type

Public Const NO_INDEX = -1         '< índice no válido.
Public Effect()     As Effect_Type
'Destruccion de items
Public DestItemSlot As Byte
Public DestItemCant As Integer

Public Enum FXSound
    Lobo_Sound = 124
    Gallo_Sound = 137
    Dropeo_Sound = 132
    Casamiento_sound = 161
    BARCA_SOUND = 202
    MP_SOUND = 150
End Enum

Public HayLayer5      As Boolean
Public CantPartLLuvia As Integer
Public MeteoIndex     As Integer
'Dropeo
Public PingRender     As Integer
Public NumOBJs        As Integer
Public NumNpcs        As Integer
Public NumHechizos    As Integer
Public NumLocaleMsg   As Integer
Public NumQuest       As Integer
Public NumSug         As Integer
' [INIT] DATAVERSION of the loaded localindex; sent at login so the server can reject outdated data.
Public DataVersion    As Long
Public Sugerencia()   As String

Public Type tQuestNpc
    NpcIndex As Integer
    Amount As Integer
End Type

Public Type tUserQuest
    NPCsKilled() As Integer
    QuestIndex As Integer
End Type

Public QuestList() As tQuest

Public Type t_QuestSkill
    SkillType As eSkill
    RequiredValue As Byte
End Type

Public Type tQuest
    nombre As String
    desc As String
    DescAudio As String
    DescFinalAudio As String
    NextQuest As String
    DescFinal As String
    RequiredLevel As Integer
    RequiredClass() As Byte
    RequiredClassesCount As Byte
    RequiredQuest As Integer
    LimitLevel As Byte
    RequiredOBJ() As Obj
    RequiredNPC() As tQuestNpc
    RequiredSpellList() As Integer
    RequiredSkill As t_QuestSkill
    RewardGLD As Long
    RewardEXP As Long
    RewardOBJ() As Obj
    RewardSkillCount As Integer
    RewardSkill() As Integer
    Repetible As Byte
End Type

Public PosMap()         As Integer
Public ObjData()        As ObjDatas
Public ObjShop()        As ObjDatas
Public NpcData()        As NpcDatas
Public ProjectileData() As t_Projectile
Public GProjectile      As Projectile
Public Locale_SMG()     As String
'Sistema de mapa del mundo
Public TotalWorlds      As Byte

Public Type WorldMap
    MapIndice() As Integer
    Ancho As Integer
    Alto As Integer
End Type

Public Mundo()             As WorldMap
Public PosREAL             As Integer
Public Dungeon             As Boolean
Public idmap               As Integer
Public WorldActual         As Byte
'Sistema de mapa del mundo
Public HechizoData()       As HechizoDatas
Public NameMaps(1 To 1000) As NameMapas

Public Type ObjDatas
    GrhIndex As Long ' Indice del grafico que representa el obj
    Name As String
    MinDef As Integer
    MaxDef As Integer
    MinHit As Integer
    MaxHit As Integer
    ObjType As Byte
    RopajeHumano As Long
    RequiereObjeto As Long
    Texto As String
    en_texto As String
    info As String
    CreaGRH As String
    CreaLuz As String
    CreaParticulaPiso As Integer
    proyectil As Byte
    Amunition As Byte
    Hechizo As Integer
    Raices As Integer
    Cuchara As Integer
    Botella As Integer
    Mortero As Integer
    FrascoAlq As Integer
    FrascoElixir As Integer
    Dosificador As Integer
    Orquidea As Integer
    Carmesi As Integer
    HongoDeLuz As Integer
    Esporas As Integer
    Tuna As Integer
    Cala As Integer
    ColaDeZorro As Integer
    FlorOceano As Integer
    FlorRoja As Integer
    Hierva As Integer
    HojasDeRin As Integer
    HojasRojas As Integer
    SemillasPros As Integer
    Pimiento As Integer
    Madera As Integer
    MaderaElfica As Integer
    PielLobo As Integer
    PielOsoPardo As Integer
    PielOsoPolar As Integer
    PielLoboNegro As Integer
    PielTigre As Integer
    PielTigreBengala As Integer
    LingH As Integer
    LingP As Integer
    LingO As Integer
    Coal As Integer
    Destruye As Byte
    SkHerreria As Byte
    SkPociones As Byte
    Sksastreria As Byte
    Valor As Long
    Agarrable As Boolean
    Llave As Integer
    ObjNum As Long
    Cooldown As Long
    CDType As Integer
    Blodium As Integer
    FireEssence As Integer
    WaterEssence As Integer
    EarthEssence As Integer
    WindEssence As Integer
    ElementalTags As Long
    CollectibleCardImgPathing As String
End Type

Public Type NpcDatas
    Name As String
    desc As String
    Body As Integer
    BodyOnLand As Integer
    BodyIdle As Integer
    BodyOnWater As Integer
    BodyOnWaterIdle As Integer
    BodyIdleChangeInterval As Long
    LandAttackAnimation As Integer
    WaterAttackAnimation As Integer
    Hp As Long
    exp As Long
    oro As Long
    MinHit As Integer
    MaxHit As Integer
    Head As Integer
    DropCount As Integer
    DropObj() As Integer
    DropChance() As Integer
    DropMinAmount() As Integer
    DropMaxAmount() As Integer
    ExpClan As Long
    PuedeInvocar As Byte
    NoMapInfo As Byte
    ElementalTags As Long
    NpcType As Integer
    NroItems As Integer
    Obj() As Integer
    Comercia As Integer
    level As Integer
    Amphibian As Boolean
    QuizaProb As Integer
    DisabledInBattleServer As Integer
    NpcFaceGrh As Long
End Type

Public Type HechizoDatas
    nombre As String
    desc As String
    PalabrasMagicas As String
    HechizeroMsg As String
    TargetMsg As String
    PropioMsg As String
    ManaRequerido As Integer
    MinSkill As Byte
    StaRequerido As Integer
    StaPercentRequired As Single
    IconoIndex As Long
    Cooldown As Long
    IsBindable As Boolean
End Type

Public Type NameMapas
    Name As String ' Indice del grafico que representa el obj
    desc As String
End Type

Public Type SvMsg
    nombre As String ' Indice del grafico que representa el obj
End Type

Public Enum Accion_Barra
    Runa = 1
    Resucitar = 2
    Intermundia = 3
    BattleModo = 4
    GoToPareja = 5
    CancelarAccion = 99
End Enum

Public Enum e_EquipmentStyle
    Modern = 0
    Classic = 1
End Enum

Public UserMacro As Macro
Type Macro
    Activado As Boolean
    Intervalo As Integer
    TIPO As Byte
    cantidad As Integer
    Index As Integer
    tX As Byte
    tY As Byte
    Skill As Byte
End Type

Public MouseS As Long
Private Declare Function SystemParametersInfo _
                Lib "user32" _
                Alias "SystemParametersInfoA" (ByVal uAction As Long, _
                                               ByVal uParam As Long, _
                                               ByRef lpvParam As Any, _
                                               ByVal fuWinIni As Long) As Long
Private Const SPI_SETMOUSESPEED = 113
Private Const SPI_GETMOUSESPEED = 112
Public Declare Function SwapMouseButton Lib "user32" (ByVal bSwap As Long) As Long
Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Public Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Public Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal hWnd1 As Long, ByVal hWnd2 As Long, ByVal lpsz1 As String, ByVal lpsz2 As String) As Long

Public Type COPYDATASTRUCT
    dwData As Long
    cbData As Long
    lpData As Long
End Type

Public Const WM_COPYDATA = &H4A
Private Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Private Declare Function KillTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long) As Long
Private hBuffersTimer As Long
'Compresion
Private Declare Function GetTempPath Lib "kernel32" Alias "GetTempPathA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long
Private Const MAX_LENGTH = 512
Private Const CONST_INTERVALO_ANIM        As Long = 150
Private Const CONST_INTERVALO_TIRAR       As Long = 1200
Private Const CONST_INTERVALO_Conectar    As Long = 100
Private Const CONST_INTERVALO_LLAMADACLAN As Long = 5000
Private Const CONST_INTERVALO_COMBO       As Long = 450
Private Const CONST_INTERVALO_HEADING     As Long = 120
Private Const CONST_INTERVALO_CLICK       As Long = 200
Public Intervalos                         As tIntervalos

Public Type tIntervalos
    Anim As Long
    Ataque As Long
    Uso As Long
    Trabajo As Long
    Hechizo As Long
    tirar As Long
    Conectar As Long
    Subir As Long
    Presentacion As Long
    ComboGolpeMagia As Long
    ComboMagiaGolpe As Long
    Heading As Long
    Click As Long
    LLamadaClan As Long
    HechizoMacro As Long
    UsarDespuesDeAtacar As Long
End Type

Public Pjs(1 To MAX_PERSONAJES_EN_CUENTA) As UserCuentaPJS
Public RecordarCuenta                     As Boolean
Public CuentaRecordada                    As CuentasGuardadas
Public CantidadDePersonajesEnCuenta       As Byte
' Cupo de personajes de la cuenta segun su tier. Lo manda el server en
' eAccountCharacterList (plan 30.001). Antes frmConnect usaba 10 hardcodeado.
Public MaxPersonajesDeLaCuenta            As Byte
Type UserCuentaPJS
    id As Long
    nombre As String
    Nivel As Byte
    Mapa As Integer
    PosX As Integer
    PosY As Integer
    Body As Integer
    Head As Integer
    Criminal As Byte
    Clase As Byte
    NameMapa As String
    LetraColor As RGBA
    Arma As Integer
    Escudo As Integer
    Casco As Integer
    ClanName As String
    priv As Byte
    Backpack As Integer
End Type

Type CuentasGuardadas
    nombre As String
    Password As String
End Type

Public Type POINTAPI
    x As Long
    y As Long
End Type

Private Type SAFEARRAYBOUND
    cElements As Long
    lLbound As Long
End Type

Private Type SAFEARRAY2D
    cDims As Integer
    fFeatures As Integer
    cbElements As Long
    cLocks As Long
    pvData As Long
    Bounds(0 To 1) As SAFEARRAYBOUND
End Type

Private Type BITMAP
    bmType As Long
    bmWidth As Long
    bmHeight As Long
    bmWidthBytes As Long
    bmPlanes As Integer
    bmBitsPixel As Integer
    bmBits As Long
End Type

Public Type Projectile
    GrhIndex As Long
    CurrentPos As Vector2
    speed As Single
    RotationSpeed As Single
    TargetPos As Vector2
    Rotation As Single
End Type

Public Type t_IndexHeap
    CurrentIndex As Integer
    IndexInfo() As Integer
End Type

Public Const REWARD_LISTVIEW_COL_QUANTITY As Integer = 1
Public Const REWARD_LISTVIEW_COL_INDEX    As Integer = 2
Public Const REWARD_LISTVIEW_COL_TYPE     As Integer = 4
Public Const INVALID_REWARD_VALUE         As Integer = -1
Public Const InitialProjectileSize          As Integer = 45
Public AllProjectile(InitialProjectileSize) As Projectile
Public AvailableProjectile                  As t_IndexHeap
Public ActiveProjectile                     As t_IndexHeap
Const HTCAPTION = 2
Const WM_NCLBUTTONDOWN = &HA1
Const RGN_OR = 2
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function CreateRectRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long) As Long
Private Declare Function CombineRgn Lib "gdi32" (ByVal hDestRgn As Long, ByVal hSrcRgn1 As Long, ByVal hSrcRgn2 As Long, ByVal nCombineMode As Long) As Long
Private Declare Function GetPixel Lib "gdi32" (ByVal hdc As Long, ByVal x As Long, ByVal y As Long) As Long
Private Declare Function SetWindowRgn Lib "user32" (ByVal hWnd As Long, ByVal hRgn As Long, ByVal bRedraw As Long) As Long
Private Declare Function CreatePolygonRgn Lib "gdi32" (lpPoint As POINTAPI, ByVal nCount As Long, ByVal nPolyFillMode As Long) As Long
Private Declare Function CreateEllipticRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long) As Long
Private Declare Function GetObjectAPI Lib "gdi32" Alias "GetObjectA" (ByVal hObject As Long, ByVal nCount As Long, lpObject As Any) As Long
Private Declare Function VarPtrArray Lib "msvbvm50.dll" Alias "VarPtr" (Ptr() As Any) As Long
Public lRegion              As Long
Public Render_Connect_Rect  As Rect
Public Render_Main_Rect     As Rect
Public GameplayDrawAreaRect As Rect
Public RenderCullingRect    As Rect
Public Const StartRenderX = 10
Public Const StartRenderY = 152
Public Const SWP_NOMOVE = 2
Public Const SWP_NOSIZE = 1
Public Const FLAGSz = SWP_NOMOVE Or SWP_NOSIZE
Public Const HWND_TOPMOST = -1
Public Const HWND_NOTOPMOST = -2
Declare Function SetWindowPos _
        Lib "user32" (ByVal hWnd As Long, _
                      ByVal hWndInsertAfter As Long, _
                      ByVal x As Long, _
                      ByVal y As Long, _
                      ByVal cx As Long, _
                      ByVal cy As Long, _
                      ByVal wFlags As Long) As Long
Private Declare Function CreateIconFromResourceEx _
                Lib "user32.dll" (ByRef presbits As Any, _
                                  ByVal dwResSize As Long, _
                                  ByVal fIcon As Long, _
                                  ByVal dwVer As Long, _
                                  ByVal cxDesired As Long, _
                                  ByVal cyDesired As Long, _
                                  ByVal flags As Long) As Long
Private Declare Function OleCreatePictureIndirect Lib "oleaut32.dll" (lpPictDesc As Any, riid As Any, ByVal fPictureOwnsHandle As Long, ipic As IPicture) As Long
Private Declare Function DestroyIcon Lib "user32.dll" (ByVal hIcon As Long) As Long
Public Declare Function DrawIconEx _
               Lib "user32.dll" (ByVal hdc As Long, _
                                 ByVal xLeft As Long, _
                                 ByVal yTop As Long, _
                                 ByVal hIcon As Long, _
                                 ByVal cxWidth As Long, _
                                 ByVal cyWidth As Long, _
                                 ByVal istepIfAniCur As Long, _
                                 ByVal hbrFlickerFreeDraw As Long, _
                                 ByVal diFlags As Long) As Long
Private Declare Function SendMessageLongRef Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByRef lParam As Long) As Long
Private m_ASC As Long

Public Sub InitilializeProjectiles()
    Dim i As Integer
    ReDim AvailableProjectile.IndexInfo(InitialProjectileSize)
    ReDim ActiveProjectile.IndexInfo(InitialProjectileSize)
    ActiveProjectile.CurrentIndex = 0
    For i = 1 To InitialProjectileSize
        AvailableProjectile.IndexInfo(i) = InitialProjectileSize - i + 1
    Next i
    AvailableProjectile.CurrentIndex = InitialProjectileSize
End Sub

Public Sub ReleaseProjectile(Index As Integer)
    AvailableProjectile.CurrentIndex = AvailableProjectile.CurrentIndex + 1
    AvailableProjectile.IndexInfo(AvailableProjectile.CurrentIndex) = ActiveProjectile.IndexInfo(Index)
    ActiveProjectile.IndexInfo(Index) = ActiveProjectile.IndexInfo(ActiveProjectile.CurrentIndex)
    ActiveProjectile.CurrentIndex = ActiveProjectile.CurrentIndex - 1
End Sub

Sub inputbox_Password(El_Form As Form, Caracter As String)
    On Error GoTo inputbox_Password_Err
    m_ASC = Asc(Caracter)
    Call SetTimer(El_Form.hWnd, &H5000&, 100, AddressOf TimerProc)
    Exit Sub
inputbox_Password_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.inputbox_Password", Erl)
    Resume Next
End Sub
  
Private Sub TimerProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal idEvent As Long, ByVal dwTime As Long)
    On Error GoTo TimerProc_Err
    Dim Handle_InputBox As Long
    'Captura el handle del textBox del InputBox
    Handle_InputBox = FindWindowEx(FindWindow("#32770", App.title), 0, "Edit", "")
    'Le establece el PasswordChar
    Call SendMessageLongRef(Handle_InputBox, &HCC&, m_ASC, 0)
    'Finaliza el Timer
    Call KillTimer(hWnd, idEvent)
    Exit Sub
TimerProc_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.TimerProc", Erl)
    Resume Next
End Sub

Public Function LoadPNGtoICO(pngData() As Byte) As IPicture
    On Error GoTo LoadPNGtoICO_Err
    Dim hIcon              As Long
    Dim lpPictDesc(0 To 3) As Long, aGUID(0 To 3) As Long
    hIcon = CreateIconFromResourceEx(pngData(0), UBound(pngData) + 1&, 1&, &H30000, 0&, 0&, 0&)
    If hIcon Then
        lpPictDesc(0) = 16&
        lpPictDesc(1) = vbPicTypeIcon
        lpPictDesc(2) = hIcon
        ' IPicture GUID {7BF80980-BF32-101A-8BBB-00AA00300CAB}
        aGUID(0) = &H7BF80980
        aGUID(1) = &H101ABF32
        aGUID(2) = &HAA00BB8B
        aGUID(3) = &HAB0C3000
        ' create stdPicture
        If OleCreatePictureIndirect(lpPictDesc(0), aGUID(0), True, LoadPNGtoICO) Then
            DestroyIcon hIcon
        End If
    End If
    Exit Function
LoadPNGtoICO_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.LoadPNGtoICO", Erl)
    Resume Next
End Function

Public Function SetTopMostWindow(hWnd As Long, Topmost As Boolean) As Long
    On Error GoTo SetTopMostWindow_Err
    If Topmost = True Then 'Make the window topmost
        SetTopMostWindow = SetWindowPos(hWnd, HWND_TOPMOST, 0, 0, 0, 0, FLAGSz)
    Else
        SetTopMostWindow = SetWindowPos(hWnd, HWND_NOTOPMOST, 0, 0, 0, 0, FLAGSz)
        SetTopMostWindow = False
    End If
    Exit Function
SetTopMostWindow_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.SetTopMostWindow", Erl)
    Resume Next
End Function

Public Sub LogError(desc As String)
    On Error GoTo errhandler
    frmDebug.add_text_tracebox "ERROR: " & desc
    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open App.path & "\Logs\errores.log" For Append Shared As #nfile
    Print #nfile, Date & "-" & Time & ":" & desc
    frmDebug.add_text_tracebox Date & "-" & Time & ":" & desc
    Close #nfile
    Exit Sub
errhandler:
End Sub

' Traduce el indice seleccionado de lstHogar al ID DE CIUDAD que espera el server.
' 07.001: antes se mandaba ListIndex + 1, que ataba la posicion en pantalla al valor del
' enum; con los dos enums desalineados eso hacia nacer al jugador en otra ciudad.
Public Function HogarSeleccionado(ByVal Indice As Integer) As Integer
    On Error GoTo HogarSeleccionado_Err
    If Indice < 0 Or Indice > NUMCIUDADES - 1 Then
        HogarSeleccionado = eCiudad.cUllathorpe
        Exit Function
    End If
    HogarSeleccionado = CiudadesOfrecidas(Indice + 1)
    Exit Function
HogarSeleccionado_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.HogarSeleccionado", Erl)
    HogarSeleccionado = eCiudad.cUllathorpe
End Function

Sub IniciarCrearPj()
    On Error GoTo IniciarCrearPj_Err
    StopCreandoCuenta = False
    frmCrearPersonaje.lbFuerza.Caption = 18
    frmCrearPersonaje.lbAgilidad.Caption = 18
    frmCrearPersonaje.lbInteligencia.Caption = 18
    frmCrearPersonaje.lbConstitucion.Caption = 18
    frmCrearPersonaje.lbCarisma.Caption = 18
    frmCrearPersonaje.lbLagaRulzz.Caption = 0
    Dim i As Integer
    frmCrearPersonaje.lstRaza.Clear
    For i = LBound(ListaRazas()) To UBound(ListaRazas())
        frmCrearPersonaje.lstRaza.AddItem ListaRazas(i)
    Next i
    frmCrearPersonaje.lstRaza.ListIndex = 0
    ' Plan 15.001 D3f: the 7 cities of the live official game. The vb6-final client (#923)
    ' forced Forgat here; that effect is discarded on purpose.
    frmCrearPersonaje.lstHogar.Clear
    For i = LBound(ListaCiudades()) To UBound(ListaCiudades())
        frmCrearPersonaje.lstHogar.AddItem ListaCiudades(i)
    Next i
    frmCrearPersonaje.lstHogar.ListIndex = 0
    frmCrearPersonaje.lstProfesion.Clear
    For i = LBound(ListaClases()) To UBound(ListaClases())
        frmCrearPersonaje.lstProfesion.AddItem ListaClases(i)
    Next i
    frmCrearPersonaje.lstProfesion.ListIndex = 0
    MiCabeza = val(frmCrearPersonaje.Cabeza.List(1))
    Call DibujarCPJ(MiCabeza, 3)
    CPHead = MiCabeza
    Exit Sub
IniciarCrearPj_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.IniciarCrearPj", Erl)
    Resume Next
End Sub

Sub General_Set_Connect()
    On Error GoTo General_Set_Connect_Err
    AlphaNiebla = 75
    EntradaY = 10
    EntradaX = 10
    UserMap = randomMap()
    Call SwitchMap(UserMap)
    If g_game_state.State() <> e_state_connect_screen Then
        Call ShowLogin
    End If
    intro = 1
    frmMain.Picture = LoadInterface("ventanaprincipal.bmp")
    frmMain.panelInf.Picture = LoadInterface("ventanaprincipal_stats.bmp")
    frmMain.panel.Picture = LoadInterface("centroinventario.bmp")
    frmMain.EXPBAR.Picture = LoadInterface("barraexperiencia.bmp")
    frmMain.COMIDAsp.Picture = LoadInterface("barradehambre.bmp")
    frmMain.AGUAsp.Picture = LoadInterface("barradesed.bmp")
    frmMain.MANShp.Picture = LoadInterface("barrademana.bmp")
    frmMain.STAShp.Picture = LoadInterface("barradeenergia.bmp")
    frmMain.Hpshp.Picture = LoadInterface("barradevida.bmp")
    frmMain.shieldBar.Picture = LoadInterface("shield-bar.bmp", False)
    AlphaNiebla = 10
    Call Graficos_Particulas.Engine_spell_Particle_Set(41)
    If intro = 1 Then
        Call Graficos_Particulas.Engine_MeteoParticle_Set(207)
    End If
    Call Graficos_Particulas.Engine_Select_Particle_Set(203)
    ParticleLluviaDorada = Graficos_Particulas.General_Particle_Create(208, -1, -1)
    
    
    Call PlayRandomOggSong(20)
    
    mFadingMusicMod = 0
    
    Call GoToLogIn
    ClickEnAsistente = 0
    If CuentaRecordada.nombre <> "" Then
        Call TextoAlAsistente(JsonLanguage.Item("LOGIN_SCREEN_WELCOME_MESSAGE"), False, True)
    Else
        Call TextoAlAsistente(JsonLanguage.Item("MENSAJEBOX_BIENVENIDO"), False, True)
    End If
    engine.FadeInAlpha = 255
    Exit Sub
General_Set_Connect_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.General_Set_Connect", Erl)
    Resume Next
End Sub
 
Public Sub InitializeSurfaceCapture(Frm As Form)
    On Error GoTo InitializeSurfaceCapture_Err
    lRegion = CreateRectRgn(0, 0, 0, 0)
    Frm.visible = False
    Exit Sub
InitializeSurfaceCapture_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.InitializeSurfaceCapture", Erl)
    Resume Next
End Sub

Public Sub ReleaseSurfaceCapture(Frm As Form)
    On Error GoTo ReleaseSurfaceCapture_Err
    ApplySurfaceTo Frm
    Frm.visible = True
    Call DeleteObject(lRegion)
    Exit Sub
ReleaseSurfaceCapture_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.ReleaseSurfaceCapture", Erl)
    Resume Next
End Sub
 
Public Sub ApplySurfaceTo(Frm As Form)
    On Error GoTo ApplySurfaceTo_Err
    Call SetWindowRgn(Frm.hWnd, lRegion, True)
    Exit Sub
ApplySurfaceTo_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.ApplySurfaceTo", Erl)
    Resume Next
End Sub
 
' Create a polygonal region - has to be more than 2 pts (or 4 input values)
Public Sub CreateSurfacefromPoints(ParamArray XY())
    On Error GoTo CreateSurfacefromPoints_Err
    Dim lRegionTemp As Long
    Dim XY2()       As POINTAPI
    Dim nIndex      As Integer
    Dim nTemp       As Integer
    Dim nSize       As Integer
    nSize = CInt(UBound(XY) / 2) - 1
    ReDim XY2(nSize + 2)
    nIndex = 0
    For nTemp = 0 To nSize
        XY2(nTemp).x = XY(nIndex)
        nIndex = nIndex + 1
        XY2(nTemp).y = XY(nIndex)
        nIndex = nIndex + 1
    Next nTemp
    lRegionTemp = CreatePolygonRgn(XY2(0), (UBound(XY2) + 1), 2)
    Call CombineRgn(lRegion, lRegion, lRegionTemp, RGN_OR)
    Call DeleteObject(lRegionTemp)
    Exit Sub
CreateSurfacefromPoints_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.CreateSurfacefromPoints", Erl)
    Resume Next
End Sub
 
' Create a ciruclar/elliptical region
Public Sub CreateSurfacefromEllipse(x1 As Integer, y1 As Integer, x2 As Integer, y2 As Integer)
    On Error GoTo CreateSurfacefromEllipse_Err
    Dim lRegionTemp As Long
    lRegionTemp = CreateEllipticRgn(x1, y1, x2, y2)
    Call CombineRgn(lRegion, lRegion, lRegionTemp, RGN_OR)
    Call DeleteObject(lRegionTemp)
    Exit Sub
CreateSurfacefromEllipse_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.CreateSurfacefromEllipse", Erl)
    Resume Next
End Sub
 
' Create a rectangular region
Public Sub CreateSurfacefromRect(x1 As Integer, y1 As Integer, x2 As Integer, y2 As Integer)
    On Error GoTo CreateSurfacefromRect_Err
    Dim lRegionTemp As Long
    lRegionTemp = CreateRectRgn(x1, y1, x2, y2)
    Call CombineRgn(lRegion, lRegion, lRegionTemp, RGN_OR)
    Call DeleteObject(lRegionTemp)
    Exit Sub
CreateSurfacefromRect_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.CreateSurfacefromRect", Erl)
    Resume Next
End Sub
 
' My best creation (more like tweak) yet! Super fast routines qown j00!
Public Sub CreateSurfacefromMask(Obj As Object, Optional lBackColor As Long)
    On Error GoTo CreateSurfacefromMask_Err
    ' Insight: Down with getpixel!!
    Dim lReturn  As Long
    Dim lRgnTmp  As Long
    Dim lSkinRgn As Long
    Dim lStart   As Long
    Dim lRow     As Long
    Dim lCol     As Long
    Dim glHeight As Integer
    Dim glWidth  As Integer
    Dim pict()   As Byte
    Dim pict2()  As Byte
    Dim sa       As SAFEARRAY2D
    Dim bmp      As BITMAP
    GetObjectAPI Obj.Picture, Len(bmp), bmp
    ' Load the bmp into a safearray ptr
    With sa
        .cbElements = 1
        .cDims = 2
        .Bounds(0).lLbound = 0
        .Bounds(0).cElements = bmp.bmHeight
        .Bounds(1).lLbound = 0
        .Bounds(1).cElements = bmp.bmWidthBytes
        .pvData = bmp.bmBits
    End With
    ' Unfortunately this only supports 256 color bmps (damn high bit graphics!!)
    If bmp.bmBitsPixel <> 8 Then
        CreateSurfacefromMask_GetPixel Obj
        Exit Sub
    End If
    CopyMemory ByVal VarPtrArray(pict), VarPtr(sa), 4
    ' Get the dimensions for future reference
    glHeight = UBound(pict, 2)
    glWidth = UBound(pict, 1)
    ' Create an identity array to flip the damn inversed regions
    ReDim pict2(glWidth, glHeight)
    ' Flip em!
    Dim nTempX As Integer
    Dim nTempY As Integer
    For nTempX = glWidth To 0 Step -1
        For nTempY = glHeight To 0 Step -1
            pict2(nTempX, nTempY) = pict(nTempX, glHeight - nTempY)
        Next nTempY
    Next nTempX
    ' Clear the original array
    CopyMemory ByVal VarPtrArray(pict), 0&, 4
    ' Let's make our regions!
    lSkinRgn = CreateRectRgn(0, 0, 0, 0)
    With Obj
        If lBackColor < 1 Then lBackColor = pict2(0, 0)
        For lRow = 0 To glHeight
            lCol = 0
            Do While lCol < glWidth
                Do While lCol < glWidth
                    If pict2(lCol, lRow) = lBackColor Then
                        lCol = lCol + 1
                    Else
                        Exit Do
                    End If
                Loop
                If lCol < glWidth Then
                    lStart = lCol
                    Do While lCol < glWidth
                        If pict2(lCol, lRow) <> lBackColor Then
                            lCol = lCol + 1
                        Else
                            Exit Do
                        End If
                    Loop
                    If lCol > glWidth Then lCol = glWidth
                    lRgnTmp = CreateRectRgn(lStart, lRow, lCol, (lRow + 1))
                    lReturn = CombineRgn(lSkinRgn, lSkinRgn, lRgnTmp, RGN_OR)
                    Call DeleteObject(lRgnTmp)
                End If
            Loop
        Next
    End With
    ' Clear the identity array
    CopyMemory ByVal VarPtrArray(pict2), 0&, 4
    ' Return the f****** fast generated region!
    lReturn = CombineRgn(lRegion, lRegion, lSkinRgn, RGN_OR)
    Exit Sub
CreateSurfacefromMask_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.CreateSurfacefromMask", Erl)
    Resume Next
End Sub
 
' XCopied from The Scarms! Felt like my obligation to leave this code intact w/o
' any changes to variables, etc (cept for the sub's name). Thanks d00d!
Public Sub CreateSurfacefromMask_GetPixel(Obj As Object, Optional lBackColor As Long)
    On Error GoTo CreateSurfacefromMask_GetPixel_Err
    Dim lReturn  As Long
    Dim lRgnTmp  As Long
    Dim lSkinRgn As Long
    Dim lStart   As Long
    Dim lRow     As Long
    Dim lCol     As Long
    Dim glHeight As Integer
    Dim glWidth  As Integer
    lSkinRgn = CreateRectRgn(0, 0, 0, 0)
    With Obj
        glHeight = .Height / screen.TwipsPerPixelY
        glWidth = .Width / screen.TwipsPerPixelX
        If lBackColor < 1 Then lBackColor = GetPixel(.hdc, 0, 0)
        For lRow = 0 To glHeight - 1
            lCol = 0
            Do While lCol < glWidth
                Do While lCol < glWidth And GetPixel(.hdc, lCol, lRow) = lBackColor
                    lCol = lCol + 1
                Loop
                If lCol < glWidth Then
                    lStart = lCol
                    Do While lCol < glWidth And GetPixel(.hdc, lCol, lRow) <> lBackColor
                        lCol = lCol + 1
                    Loop
                    If lCol > glWidth Then lCol = glWidth
                    lRgnTmp = CreateRectRgn(lStart, lRow, lCol, lRow + 1)
                    lReturn = CombineRgn(lSkinRgn, lSkinRgn, lRgnTmp, RGN_OR)
                    Call DeleteObject(lRgnTmp)
                End If
            Loop
        Next
    End With
    lReturn = CombineRgn(lRegion, lRegion, lSkinRgn, RGN_OR)
    Exit Sub
CreateSurfacefromMask_GetPixel_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.CreateSurfacefromMask_GetPixel", Erl)
    Resume Next
End Sub

Public Sub General_Var_Write(ByVal File As String, ByVal Main As String, ByVal Var As String, ByVal value As String)
    'Writes a var to a text file
    On Error GoTo General_Var_Write_Err
    writeprivateprofilestring Main, Var, value, File
    Exit Sub
General_Var_Write_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.General_Var_Write", Erl)
    Resume Next
End Sub

Public Sub MensajeAdvertencia(ByVal mensaje As String)
    On Error GoTo MensajeAdvertencia_Err
    Call MsgBox(mensaje, vbInformation + vbOKOnly, "Advertencia")
    Exit Sub
MensajeAdvertencia_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.MensajeAdvertencia", Erl)
    Resume Next
End Sub

Public Sub CargarCuentasGuardadas()
    Dim Arch As String
    Arch = App.path & "\..\Recursos\OUTPUT\Cuenta.ini"
    CuentaRecordada.nombre = GetVar(Arch, "CUENTA", "Nombre")
    CuentaRecordada.Password = UnEncryptStr(GetVar(Arch, "CUENTA", "Password"), 9256)
    FrmLogear.chkRecordar.Tag = "0"
    If LenB(CuentaRecordada.nombre) <> 0 Then
        FrmLogear.NameTxt = CuentaRecordada.nombre
        FrmLogear.PasswordTxt = CuentaRecordada.Password
        FrmLogear.chkRecordar.Picture = LoadInterface("check-amarillo.bmp")
        FrmLogear.chkRecordar.Tag = "1"
        FrmLogear.PasswordTxt.TabIndex = 0
        FrmLogear.PasswordTxt.SelStart = Len(FrmLogear.PasswordTxt)
    End If
End Sub

Public Sub GuardarCuenta(ByVal Name As String, ByVal Password As String)
    Dim Archivo As String
    Archivo = App.path & "\..\Recursos\OUTPUT\Cuenta.ini"
    ' Si el parametro Password no es vbNullString, encriptamos el string
    If LenB(Password) Then Password = EncryptStr(Password, 9256)
    Call WriteVar(Archivo, "CUENTA", "Nombre", Name)
    Call WriteVar(Archivo, "CUENTA", "Password", Password)
    Call CargarCuentasGuardadas
End Sub

'modTimer - ImperiumAO - v1.3.0
'
'Windows API timer functions and handles.
'Respective portions copyrighted by contributors listed below.
'
'This library is free software; you can redistribute it and/or
'modify it under the terms of the GNU Lesser General Public
'License as published by the Free Software Foundation version 2.1 of
'the License
'
'This library is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the GNU
'Lesser General Public License for more details.
'
'You should have received a copy of the GNU Lesser General Public
'License along with this library; if not, write to the Free Software
'Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA
'Augusto José Rando (barrin@imperiumao.com.ar)
'   - First Relase
Public Function IntervaloPermiteClick(Optional ByVal Actualizar As Boolean = True) As Boolean
    On Error GoTo IntervaloPermiteClick_Err
    If FrameTime - Intervalos.Click >= CONST_INTERVALO_CLICK Then
        If Actualizar Then
            Intervalos.Click = FrameTime
        End If
        IntervaloPermiteClick = True
        'Call AddtoRichTextBox(frmMain.RecTxt, "Golpe - Magia OK.", 255, 0, 0, True, False, False)
    Else
        IntervaloPermiteClick = False
        'Call AddtoRichTextBox(frmMain.RecTxt, "Golpe - Magia NO.", 255, 0, 0, True, False, False)
    End If
    Exit Function
IntervaloPermiteClick_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.IntervaloPermiteClick", Erl)
    Resume Next
End Function

Public Function IntervaloPermiteHeading(Optional ByVal Actualizar As Boolean = True) As Boolean
    On Error GoTo IntervaloPermiteHeading_Err
    If FrameTime - Intervalos.Heading >= CONST_INTERVALO_HEADING Then
        If Actualizar Then
            Intervalos.Heading = FrameTime
        End If
        IntervaloPermiteHeading = True
        'Call AddtoRichTextBox(frmMain.RecTxt, "Golpe - Magia OK.", 255, 0, 0, True, False, False)
    Else
        IntervaloPermiteHeading = False
        'Call AddtoRichTextBox(frmMain.RecTxt, "Golpe - Magia NO.", 255, 0, 0, True, False, False)
    End If
    Exit Function
IntervaloPermiteHeading_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.IntervaloPermiteHeading", Erl)
    Resume Next
End Function

Public Function IntervaloPermiteLLamadaClan() As Boolean
    On Error GoTo IntervaloPermiteLLamadaClan_Err
    If FrameTime - Intervalos.LLamadaClan >= CONST_INTERVALO_LLAMADACLAN Then
        '  Call AddtoRichTextBox(frmMain.RecTxt, "Usar OK.", 255, 0, 0, True, False, False)
        Intervalos.LLamadaClan = FrameTime
        IntervaloPermiteLLamadaClan = True
    Else
        IntervaloPermiteLLamadaClan = False
        ' Call AddtoRichTextBox(frmMain.RecTxt, "Debes aguardar unos instantes para volver a llamar a tu clan.", 255, 0, 0, True, False, False)
    End If
    Exit Function
IntervaloPermiteLLamadaClan_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.IntervaloPermiteLLamadaClan", Erl)
    Resume Next
End Function

Public Function IntervaloPermiteAnim() As Boolean
    On Error GoTo IntervaloPermiteAnim_Err
    If FrameTime - Intervalos.Anim >= CONST_INTERVALO_ANIM Then
        '  Call AddtoRichTextBox(frmMain.RecTxt, "Usar OK.", 255, 0, 0, True, False, False)
        Intervalos.Anim = FrameTime
        IntervaloPermiteAnim = True
    Else
        IntervaloPermiteAnim = False
    End If
    Exit Function
IntervaloPermiteAnim_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.IntervaloPermiteAnim", Erl)
    Resume Next
End Function

Public Function IntervaloPermiteConectar() As Boolean
    On Error GoTo IntervaloPermiteConectar_Err
    If FrameTime - Intervalos.Conectar >= CONST_INTERVALO_Conectar Then
        ' Call AddtoRichTextBox(frmMain.RecTxt, "Usar OK.", 255, 0, 0, True, False, False)
        Intervalos.Conectar = FrameTime
        IntervaloPermiteConectar = True
    Else
        IntervaloPermiteConectar = False
    End If
    Exit Function
IntervaloPermiteConectar_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.IntervaloPermiteConectar", Erl)
    Resume Next
End Function

Sub initPacketControl()
    Dim i As Long, J As Long
    For i = LBound(packetControl) To UBound(packetControl)
        With packetControl(i)
            .last_count = 0
            For J = 1 To 10
                .iterations(J) = 0
            Next J
        End With
    Next i
End Sub

Public Sub WriteConsoleUserChat(ByVal text As String, _
                                ByVal userName As String, _
                                ByVal red As Byte, _
                                ByVal green As Byte, _
                                ByVal blue As Byte, _
                                ByVal userStatus As Integer, _
                                ByVal Privileges As Integer)
    Dim NameRed   As Byte
    Dim NameGreen As Byte
    Dim NameBlue  As Byte
    If Privileges > 0 Then
        NameRed = ColoresPJ(Privileges).R
        NameGreen = ColoresPJ(Privileges).G
        NameBlue = ColoresPJ(Privileges).B
    Else
        Select Case userStatus
            Case 0: ' Criminal
                NameRed = ColoresPJ(23).R
                NameGreen = ColoresPJ(23).G
                NameBlue = ColoresPJ(23).B
            Case 1: ' Ciudadano
                NameRed = ColoresPJ(20).R
                NameGreen = ColoresPJ(20).G
                NameBlue = ColoresPJ(20).B
            Case 2: ' Caos
                NameRed = ColoresPJ(24).R
                NameGreen = ColoresPJ(24).G
                NameBlue = ColoresPJ(24).B
            Case 3: ' Armada
                NameRed = ColoresPJ(21).R
                NameGreen = ColoresPJ(21).G
                NameBlue = ColoresPJ(21).B
            Case 4: ' Conciclio
                NameRed = ColoresPJ(25).R
                NameGreen = ColoresPJ(25).G
                NameBlue = ColoresPJ(25).B
            Case 5: ' Consejo
                NameRed = ColoresPJ(22).R
                NameGreen = ColoresPJ(22).G
                NameBlue = ColoresPJ(22).B
        End Select
    End If
    Dim Pos As Integer
    Pos = InStr(userName, "<")
    If Pos = 0 Then Pos = LenB(userName) + 2
    Dim Name As String
    Name = Left$(userName, Pos - 2)
    text = Trim$(text)
    If LenB(userName) <> 0 And LenB(text) > 0 Then
        Call AddtoRichTextBox2(frmMain.RecTxt, "[" & Name & "] ", NameRed, NameGreen, NameBlue, True, False, True, rtfLeft)
        Call AddtoRichTextBox2(frmMain.RecTxt, text, red, green, blue, False, False, False, rtfLeft)
    End If
    Exit Sub
End Sub

Public Sub WriteChatOverHeadInConsole(ByVal charindex As Integer, ByVal ChatText As String, ByVal red As Byte, ByVal green As Byte, ByVal blue As Byte)
    On Error GoTo WriteChatOverHeadInConsole_Err
    Dim NameRed   As Byte
    Dim NameGreen As Byte
    Dim NameBlue  As Byte
    If red = 20 And green = 226 And blue = 157 Then
        Exit Sub
    End If
    With charlist(charindex)
        Call WriteConsoleUserChat(ChatText, .nombre, red, green, blue, .status, .priv)
    End With
    Exit Sub
WriteChatOverHeadInConsole_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.WriteChatOverHeadInConsole", Erl)
    Resume Next
End Sub

Public Function PonerPuntos(Numero As Long) As String
    On Error GoTo PonerPuntos_Err
    Dim i     As Integer
    Dim Cifra As String
    Cifra = str(Numero)
    Cifra = Right$(Cifra, Len(Cifra) - 1)
    For i = 0 To 4
        If Len(Cifra) - 3 * i >= 3 Then
            If mid$(Cifra, Len(Cifra) - (2 + 3 * i), 3) <> "" Then
                PonerPuntos = mid$(Cifra, Len(Cifra) - (2 + 3 * i), 3) & "." & PonerPuntos
            End If
        Else
            If Len(Cifra) - 3 * i > 0 Then
                PonerPuntos = Left$(Cifra, Len(Cifra) - 3 * i) & "." & PonerPuntos
            End If
            Exit For
        End If
    Next
    PonerPuntos = Left$(PonerPuntos, Len(PonerPuntos) - 1)
    Exit Function
PonerPuntos_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.PonerPuntos", Erl)
    Resume Next
End Function

Public Function General_Var_Get(ByVal File As String, ByVal Main As String, ByVal Var As String) As String
    On Error GoTo General_Var_Get_Err
    'Get a var to from a text file
    Dim l        As Long
    Dim Char     As String
    Dim sSpaces  As String 'Input that the program will retrieve
    Dim szReturn As String 'Default value if the string is not found
    szReturn = ""
    sSpaces = Space$(5000)
    getprivateprofilestring Main, Var, szReturn, sSpaces, Len(sSpaces), File
    General_Var_Get = RTrim$(sSpaces)
    General_Var_Get = Left$(General_Var_Get, Len(General_Var_Get) - 1)
    Exit Function
General_Var_Get_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.General_Var_Get", Erl)
    Resume Next
End Function

Public Sub DibujarMiniMapa()
    On Error GoTo DibujarMiniMapa_Err
    If CenteredMinimap = 0 Then
        ' Ocultar puntos amarillos del sistema viejo de party (eUbicacion / personaje()).
        ' El radar nuevo cubre party y clan con dedup, privacidad y posicion en vivo.
        frmMain.personaje(1).visible = False
        frmMain.personaje(2).visible = False
        frmMain.personaje(3).visible = False
        frmMain.personaje(4).visible = False
        frmMain.personaje(5).visible = False
        ' Si cambio el mapa o no hay cache, leer del disco una sola vez.
        If CachedMinimapPicture Is Nothing Or CachedMinimapResourceMap <> ResourceMap Then
            Set CachedMinimapPicture = LoadMinimap(ResourceMap)
            CachedMinimapResourceMap = ResourceMap
        End If
        ' Asignar Picture desde el cache: GDI clona el handle, no lee disco.
        Set frmMain.MiniMap.Picture = CachedMinimapPicture
    End If
    ' Paint NPCs on minimap (guards ported from upstream 47bbd879: ResourceMap out of range raised error 9)
    If CenteredMinimap = 0 And ResourceMap >= LBound(ListNPCMapData) And ResourceMap <= UBound(ListNPCMapData) Then
        If ListNPCMapData(ResourceMap).NpcCount > 0 Then
            Dim i As Long
            Dim PosX As Long
            Dim PosY As Long
            Dim color As Long
            For i = 1 To MAX_QUESTNPCS_VISIBLE
                If ListNPCMapData(ResourceMap).NpcList(i).NPCNumber > 0 Then
                    PosX = ListNPCMapData(ResourceMap).NpcList(i).Position.x
                    PosY = ListNPCMapData(ResourceMap).NpcList(i).Position.y
                    Select Case ListNPCMapData(ResourceMap).NpcList(i).State
                        Case 1
                            color = RGB(0, 198, 254)
                        Case Else
                            color = RGB(255, 201, 14)
                    End Select
                    Call SetPixel(frmMain.MiniMap.hdc, PosX + 1, PosY, color)
                    Call SetPixel(frmMain.MiniMap.hdc, PosX, PosY + 1, color)
                    Call SetPixel(frmMain.MiniMap.hdc, PosX + 1, PosY + 1, color)
                    Call SetPixel(frmMain.MiniMap.hdc, PosX, PosY, color)
                    Call SetPixel(frmMain.MiniMap.hdc, PosX, PosY - 1, &H808080)
                    Call SetPixel(frmMain.MiniMap.hdc, PosX + 1, PosY - 1, &H808080)
                    Call SetPixel(frmMain.MiniMap.hdc, PosX + 2, PosY, &H808080)
                    Call SetPixel(frmMain.MiniMap.hdc, PosX + 2, PosY + 1, &H808080)
                    Call SetPixel(frmMain.MiniMap.hdc, PosX + 1, PosY + 2, &H808080)
                    Call SetPixel(frmMain.MiniMap.hdc, PosX, PosY + 2, &H808080)
                    Call SetPixel(frmMain.MiniMap.hdc, PosX - 1, PosY + 1, &H808080)
                    Call SetPixel(frmMain.MiniMap.hdc, PosX - 1, PosY, &H808080)
                End If
            Next i
        End If
    End If
    ' --- Radar (puntos por categoria, fill + border configurables) ---
    If CenteredMinimap = 0 Then
        ' Pintar de fondo a frente para que hostiles y GMs queden encima de todo
        Call DrawRadarShape(RadarNeutralNpc, RadarNeutralNpcCount, RadarFill_NeutralNpc, RadarBorder_NeutralNpc, RadarPointSize)
        If RadarShowQuests Then Call DrawQuestNpcRadar(RadarQuestNpc, RadarQuestNpcState, RadarQuestNpcCount, RadarFill_QuestNpc, RadarBorder_QuestNpc, RadarPointSize)
        If RadarShowSymbols Then Call DrawNpcSymbolRadar(RadarNpcSymbol, RadarNpcSymbolSubtype, RadarNpcSymbolCount, RadarNpcSymbol_Sacerdote, RadarNpcSymbol_Banquero, RadarPointSize)
        Call DrawRadarShape(RadarGuardiaReal, RadarGuardiaRealCount, RadarFill_GuardiaReal, RadarBorder_GuardiaReal, RadarPointSize)
        Call DrawRadarShape(RadarGuardiaCaos, RadarGuardiaCaosCount, RadarFill_GuardiaCaos, RadarBorder_GuardiaCaos, RadarPointSize)
        Call DrawRadarShape(RadarMascota, RadarMascotaCount, RadarFill_Mascota, RadarBorder_Mascota, RadarPointSize)
        Call DrawRadarShape(RadarUserCiudadano, RadarUserCiudadanoCount, RadarFill_UserCiudadano, RadarBorder_UserCiudadano, RadarPointSize)
        Call DrawRadarShape(RadarUserCriminal, RadarUserCriminalCount, RadarFill_UserCriminal, RadarBorder_UserCriminal, RadarPointSize)
        Call DrawRadarShape(RadarUserImperial, RadarUserImperialCount, RadarFill_UserImperial, RadarBorder_UserImperial, RadarPointSize)
        Call DrawRadarShape(RadarUserCaos, RadarUserCaosCount, RadarFill_UserCaos, RadarBorder_UserCaos, RadarPointSize)
        Call DrawRadarShape(RadarUserGm, RadarUserGmCount, RadarFill_UserGm, RadarBorder_UserGm, RadarPointSize)
        Call DrawRadarShape(RadarHostiles, RadarHostileCount, RadarFill_Hostile, RadarBorder_Hostile, RadarPointSize)
        If RadarShowBosses Then Call DrawJefeRadar(RadarJefe, RadarJefeIcono, RadarJefeCount, RadarFill_Jefe, RadarBorder_Jefe)
        If RadarShowClan Then Call DrawRadarShape(RadarClanMembers, RadarClanMembersCount, RadarFill_ClanMember, RadarBorder_ClanMember, RadarPointSize)
        If RadarShowPings Then Call DrawMinimapPingsGdi
        If RadarShowParty Then Call DrawRadarShape(RadarPartyMembers, RadarPartyMembersCount, RadarFill_PartyMember, RadarBorder_PartyMember, RadarPointSize)
    End If
    ' Repintar siempre (asegura que se borre lo viejo cuando no hay nada para dibujar)
    If CenteredMinimap = 0 Then frmMain.MiniMap.Refresh
    Exit Sub
DibujarMiniMapa_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.DibujarMiniMapa", Erl)
End Sub

' Pinta un punto cuadrado por entidad con relleno (fillColor) y borde (borderColor).
' sizeCode: 1=3x3 (fill 1x1), 2=4x4 (fill 2x2), 3=5x5 (fill 3x3).
Private Sub DrawRadarShape(ByRef arr() As t_RadarHostile, ByVal count As Integer, ByVal fillColor As Long, ByVal borderColor As Long, ByVal sizeCode As Byte)
    On Error GoTo DrawRadarShape_Err
    If count <= 0 Then Exit Sub
    Dim total As Integer
    Dim fillSize As Integer
    Select Case sizeCode
        Case 1: total = 3: fillSize = 1
        Case 2: total = 4: fillSize = 2
        Case Else: total = 5: fillSize = 3
    End Select
    Dim fillStart As Integer
    Dim fillEnd As Integer
    fillStart = (total - fillSize) \ 2
    fillEnd = fillStart + fillSize - 1
    Dim hdc As Long
    hdc = frmMain.MiniMap.hdc
    Dim k As Long
    Dim rPx As Single, rPy As Single
    Dim ox As Long, oy As Long
    Dim dx As Integer, dy As Integer
    For k = 1 To count
        rPx = arr(k).x
        rPy = arr(k).y
        Call ConvertToMinimapPosition(rPx, rPy, CSng(total), CSng(total))
        ox = CLng(rPx)
        oy = CLng(rPy)
        For dy = 0 To total - 1
            For dx = 0 To total - 1
                If dx >= fillStart And dx <= fillEnd And dy >= fillStart And dy <= fillEnd Then
                    Call SetPixel(hdc, ox + dx, oy + dy, fillColor)
                Else
                    Call SetPixel(hdc, ox + dx, oy + dy, borderColor)
                End If
            Next dx
        Next dy
    Next k
    Exit Sub
DrawRadarShape_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.DrawRadarShape", Erl)
End Sub

' Pinta QuestNpc con simbolo de estado encima cuando states(k) > 0.
' state: 0=plano (igual que DrawRadarShape), 1=! amarillo, 2=? gris, 3=? amarillo.
' En PointSize=1 (3x3) los simbolos no entran -> fallback a color plano sin glifo.
Private Sub DrawQuestNpcRadar(ByRef arr() As t_RadarHostile, ByRef states() As Byte, ByVal count As Integer, ByVal fillColor As Long, ByVal borderColor As Long, ByVal sizeCode As Byte)
    On Error GoTo DrawQuestNpcRadar_Err
    If count <= 0 Then Exit Sub
    Dim baseTotal As Integer
    Dim baseFill As Integer
    Select Case sizeCode
        Case 1: baseTotal = 3: baseFill = 1
        Case 2: baseTotal = 4: baseFill = 2
        Case Else: baseTotal = 5: baseFill = 3
    End Select
    Dim hdc As Long
    hdc = frmMain.MiniMap.hdc
    Dim k As Long
    Dim rPx As Single, rPy As Single
    Dim ox As Long, oy As Long
    Dim dx As Integer, dy As Integer
    Dim state As Byte
    Dim total As Integer
    Dim fillStart As Integer
    Dim fillEnd As Integer
    Dim iconId As eRadarIcon
    For k = 1 To count
        state = states(k)
        If state >= 1 And state <= 3 And sizeCode >= 2 Then
            total = RADAR_ICON_SIZE
        Else
            total = baseTotal
        End If
        fillStart = (total - baseFill) \ 2
        fillEnd = fillStart + baseFill - 1
        rPx = arr(k).x
        rPy = arr(k).y
        Call ConvertToMinimapPosition(rPx, rPy, CSng(total), CSng(total))
        ox = CLng(rPx)
        oy = CLng(rPy)
        If state = 0 Then
            For dy = 0 To total - 1
                For dx = 0 To total - 1
                    If dx >= fillStart And dx <= fillEnd And dy >= fillStart And dy <= fillEnd Then
                        Call SetPixel(hdc, ox + dx, oy + dy, fillColor)
                    Else
                        Call SetPixel(hdc, ox + dx, oy + dy, borderColor)
                    End If
                Next dx
            Next dy
        ElseIf state >= 1 And state <= 3 Then
            Select Case state
                Case 1: iconId = eRadarIconQuestAvailable
                Case 2: iconId = eRadarIconQuestInProgress
                Case 3: iconId = eRadarIconQuestReady
            End Select
            If sizeCode >= 2 Then
                If DrawRadarIcon(hdc, iconId, ox, oy) Then GoTo NextQuestNpc
            End If
            Call DrawQuestStateFallback(hdc, ox, oy, state, borderColor, sizeCode)
        End If
NextQuestNpc:
    Next k
    Exit Sub
DrawQuestNpcRadar_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.DrawQuestNpcRadar", Erl)
End Sub

Private Sub DrawNpcSymbolRadar(ByRef arr() As t_RadarHostile, ByRef subtypes() As Byte, ByVal count As Integer, ByVal colorSacerdote As Long, ByVal colorBanquero As Long, ByVal sizeCode As Byte)
    On Error GoTo DrawNpcSymbolRadar_Err
    If count <= 0 Then Exit Sub
    Dim hdc As Long
    hdc = frmMain.MiniMap.hdc
    Dim k As Long, rPx As Single, rPy As Single
    Dim ox As Long, oy As Long
    Dim sub_ As Byte
    Dim iconId As eRadarIcon
    For k = 1 To count
        sub_ = subtypes(k)
        If sub_ = 0 Then GoTo NextSymbol
        Select Case sub_
            Case 1: iconId = eRadarIconSacerdote
            Case 2: iconId = eRadarIconBanquero
            Case 3: iconId = eRadarIconCustom1
            Case Else: GoTo NextSymbol
        End Select
        rPx = arr(k).x
        rPy = arr(k).y
        Call ConvertToMinimapPosition(rPx, rPy, RADAR_ICON_SIZE, RADAR_ICON_SIZE)
        ox = CLng(rPx)
        oy = CLng(rPy)
        If Not DrawRadarIcon(hdc, iconId, ox, oy) Then
            Call DrawNpcSymbolFallback(hdc, ox, oy, sub_, colorSacerdote, colorBanquero)
        End If
NextSymbol:
    Next k
    Exit Sub
DrawNpcSymbolRadar_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.DrawNpcSymbolRadar", Erl)
End Sub

' Plan radar-v2 E4: jefe con su icono si existe el BMP; si no, punto de 7x7 (relleno + borde) con colores propios.
Private Sub DrawJefeRadar(ByRef arr() As t_RadarHostile, ByRef icons() As Byte, ByVal count As Integer, ByVal fillColor As Long, ByVal borderColor As Long)
    On Error GoTo DrawJefeRadar_Err
    If count <= 0 Then Exit Sub
    Dim hdc As Long
    hdc = frmMain.MiniMap.hdc
    Dim k As Long, rPx As Single, rPy As Single
    Dim ox As Long, oy As Long
    Dim dx As Long, dy As Long
    Dim pic As StdPicture
    For k = 1 To count
        Set pic = GetJefeIconPicture(icons(k))
        If Not pic Is Nothing Then
            rPx = arr(k).x
            rPy = arr(k).y
            Call ConvertToMinimapPosition(rPx, rPy, RADAR_ICON_SIZE, RADAR_ICON_SIZE)
            If BlitRadarPicture(hdc, pic, CLng(rPx), CLng(rPy)) Then GoTo NextJefe
        End If
        rPx = arr(k).x
        rPy = arr(k).y
        Call ConvertToMinimapPosition(rPx, rPy, CSng(RADAR_JEFE_SIZE), CSng(RADAR_JEFE_SIZE))
        ox = CLng(rPx)
        oy = CLng(rPy)
        For dy = 0 To RADAR_JEFE_SIZE - 1
            For dx = 0 To RADAR_JEFE_SIZE - 1
                If dx = 0 Or dy = 0 Or dx = RADAR_JEFE_SIZE - 1 Or dy = RADAR_JEFE_SIZE - 1 Then
                    Call SetPixel(hdc, ox + dx, oy + dy, borderColor)
                Else
                    Call SetPixel(hdc, ox + dx, oy + dy, fillColor)
                End If
            Next dx
        Next dy
NextJefe:
    Next k
    Exit Sub
DrawJefeRadar_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.DrawJefeRadar", Erl)
End Sub

Private Function GetJefeIconPicture(ByVal iconId As Byte) As StdPicture
    If iconId = 0 Then Exit Function
    If Not RadarJefePicTried(iconId) Then
        RadarJefePicTried(iconId) = True
        Set RadarJefePic(iconId) = LoadRadarIconPicture("radar_jefe_" & iconId & ".bmp")
    End If
    Set GetJefeIconPicture = RadarJefePic(iconId)
End Function

Private Function BlitRadarPicture(ByVal destHdc As Long, ByVal pic As StdPicture, ByVal x As Long, ByVal y As Long) As Boolean
    On Error GoTo BlitRadarPicture_Err
    Dim srcDC As Long
    Dim oldBmp As Long
    srcDC = CreateCompatibleDC(destHdc)
    If srcDC = 0 Then Exit Function
    oldBmp = SelectObject(srcDC, pic.Handle)
    BlitRadarPicture = (TransparentBlt(destHdc, x, y, RADAR_ICON_SIZE, RADAR_ICON_SIZE, srcDC, 0, 0, RADAR_ICON_SIZE, RADAR_ICON_SIZE, RADAR_ICON_COLOR_KEY) <> 0)
    If oldBmp <> 0 Then Call SelectObject(srcDC, oldBmp)
    Call DeleteDC(srcDC)
    Exit Function
BlitRadarPicture_Err:
    If srcDC <> 0 Then Call DeleteDC(srcDC)
    BlitRadarPicture = False
End Function

Private Function DrawRadarIcon(ByVal destHdc As Long, ByVal iconId As eRadarIcon, ByVal x As Long, ByVal y As Long) As Boolean
    On Error GoTo DrawRadarIcon_Err
    Call EnsureRadarIconsLoaded
    Dim pic As StdPicture
    Set pic = GetRadarIconPicture(iconId)
    If pic Is Nothing Then Exit Function
    Dim srcDC As Long
    Dim oldBmp As Long
    srcDC = CreateCompatibleDC(destHdc)
    If srcDC = 0 Then Exit Function
    oldBmp = SelectObject(srcDC, pic.Handle)
    DrawRadarIcon = (TransparentBlt(destHdc, x, y, RADAR_ICON_SIZE, RADAR_ICON_SIZE, srcDC, 0, 0, RADAR_ICON_SIZE, RADAR_ICON_SIZE, RADAR_ICON_COLOR_KEY) <> 0)
    If oldBmp <> 0 Then Call SelectObject(srcDC, oldBmp)
    Call DeleteDC(srcDC)
    Exit Function
DrawRadarIcon_Err:
    If srcDC <> 0 Then Call DeleteDC(srcDC)
    DrawRadarIcon = False
End Function

Private Sub EnsureRadarIconsLoaded()
    On Error GoTo EnsureRadarIconsLoaded_Err
    If RadarIconsLoaded Then Exit Sub
    Set RadarIconQuestAvailable = LoadRadarIconPicture("radar_quest_available.bmp")
    Set RadarIconQuestInProgress = LoadRadarIconPicture("radar_quest_inprogress.bmp")
    Set RadarIconQuestReady = LoadRadarIconPicture("radar_quest_ready.bmp")
    Set RadarIconSacerdote = LoadRadarIconPicture("radar_npc_sacerdote.bmp")
    Set RadarIconBanquero = LoadRadarIconPicture("radar_npc_banquero.bmp")
    Set RadarIconCustom1 = LoadRadarIconPicture("radar_npc_custom1.bmp")
    RadarIconsLoaded = True
    Exit Sub
EnsureRadarIconsLoaded_Err:
    RadarIconsLoaded = True
End Sub

Private Function LoadRadarIconPicture(ByVal filename As String) As StdPicture
    On Error GoTo LoadRadarIconPicture_Err
    #If Compresion = 1 Then
        Set LoadRadarIconPicture = LoadInterface(filename, False)
    #Else
        Dim iconPath As String
        iconPath = App.path & "\..\Recursos\interface\" & LCase$(filename)
        If FileExist(iconPath, vbNormal) Then
            Set LoadRadarIconPicture = LoadPicture(iconPath)
        End If
    #End If
    Exit Function
LoadRadarIconPicture_Err:
    Set LoadRadarIconPicture = Nothing
End Function

Private Function GetRadarIconPicture(ByVal iconId As eRadarIcon) As StdPicture
    Select Case iconId
        Case eRadarIconQuestAvailable
            Set GetRadarIconPicture = RadarIconQuestAvailable
        Case eRadarIconQuestInProgress
            Set GetRadarIconPicture = RadarIconQuestInProgress
        Case eRadarIconQuestReady
            Set GetRadarIconPicture = RadarIconQuestReady
        Case eRadarIconSacerdote
            Set GetRadarIconPicture = RadarIconSacerdote
        Case eRadarIconBanquero
            Set GetRadarIconPicture = RadarIconBanquero
        Case eRadarIconCustom1
            Set GetRadarIconPicture = RadarIconCustom1
    End Select
End Function

Private Sub DrawQuestStateFallback(ByVal hdc As Long, ByVal ox As Long, ByVal oy As Long, ByVal state As Byte, ByVal borderColor As Long, ByVal sizeCode As Byte)
    Dim dx As Integer, dy As Integer
    Dim symColor As Long
    Select Case state
        Case 1: symColor = RadarQuestSymbol_Available
        Case 2: symColor = RadarQuestSymbol_InProgress
        Case 3: symColor = RadarQuestSymbol_Ready
    End Select
    If sizeCode = 1 Then
        For dy = 0 To 2
            For dx = 0 To 2
                Call SetPixel(hdc, ox + dx, oy + dy, symColor)
            Next dx
        Next dy
    ElseIf state = 1 Then
        Call PutGlyphPixel(hdc, ox + 2, oy + 0, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 3, oy + 0, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 2, oy + 1, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 3, oy + 1, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 2, oy + 2, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 3, oy + 2, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 2, oy + 3, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 3, oy + 3, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 2, oy + 5, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 3, oy + 5, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 2, oy + 6, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 3, oy + 6, symColor, borderColor)
    Else
        Call PutGlyphPixel(hdc, ox + 2, oy + 0, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 3, oy + 0, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 4, oy + 0, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 1, oy + 1, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 5, oy + 1, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 5, oy + 2, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 4, oy + 3, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 3, oy + 4, symColor, borderColor)
        Call PutGlyphPixel(hdc, ox + 3, oy + 6, symColor, borderColor)
    End If
End Sub

Private Sub DrawNpcSymbolFallback(ByVal hdc As Long, ByVal ox As Long, ByVal oy As Long, ByVal sub_ As Byte, ByVal colorSacerdote As Long, ByVal colorBanquero As Long)
    Dim dx As Integer, dy As Integer
    If sub_ = 1 Then
        For dy = 0 To 6
            Call PutGlyphPixel(hdc, ox + 3, oy + dy, colorSacerdote, 0)
        Next dy
        For dx = 1 To 5
            If dx <> 3 Then
                Call PutGlyphPixel(hdc, ox + dx, oy + 2, colorSacerdote, 0)
                Call PutGlyphPixel(hdc, ox + dx, oy + 3, colorSacerdote, 0)
            End If
        Next dx
    ElseIf sub_ = 2 Then
        For dy = 0 To 6
            Call PutGlyphPixel(hdc, ox + 1, oy + dy, colorBanquero, 0)
        Next dy
        For dx = 1 To 4
            Call PutGlyphPixel(hdc, ox + dx, oy + 0, colorBanquero, 0)
        Next dx
        For dx = 1 To 4
            Call PutGlyphPixel(hdc, ox + dx, oy + 3, colorBanquero, 0)
        Next dx
        For dx = 1 To 4
            Call PutGlyphPixel(hdc, ox + dx, oy + 6, colorBanquero, 0)
        Next dx
        Call PutGlyphPixel(hdc, ox + 5, oy + 1, colorBanquero, 0)
        Call PutGlyphPixel(hdc, ox + 5, oy + 2, colorBanquero, 0)
        Call PutGlyphPixel(hdc, ox + 5, oy + 4, colorBanquero, 0)
        Call PutGlyphPixel(hdc, ox + 6, oy + 4, colorBanquero, 0)
        Call PutGlyphPixel(hdc, ox + 6, oy + 5, colorBanquero, 0)
        Call PutGlyphPixel(hdc, ox + 5, oy + 5, colorBanquero, 0)
    End If
End Sub

' Pinta un pixel del glifo. El parametro outline queda para conservar compatibilidad
' con los fallback viejos, pero los iconos BMP son el camino principal.
Private Sub PutGlyphPixel(ByVal hdc As Long, ByVal x As Long, ByVal y As Long, ByVal centerColor As Long, ByVal outlineColor As Long)
    Call SetPixel(hdc, x, y, centerColor)
End Sub

' Parsea "R,G,B" desde una entrada de INI. Devuelve defaultColor si falla el parseo.
Private Function ParseRgbFromIni(ByVal path As String, ByVal section As String, ByVal key As String, ByVal defaultColor As Long) As Long
    On Error GoTo ParseRgbFromIni_Err
    Dim raw As String
    raw = GetVar(path, section, key)
    If LenB(raw) = 0 Then
        ParseRgbFromIni = defaultColor
        Exit Function
    End If
    Dim parts() As String
    parts = Split(raw, ",")
    If UBound(parts) < 2 Then
        ParseRgbFromIni = defaultColor
        Exit Function
    End If
    Dim r As Long, g As Long, b As Long
    r = CLng(Trim$(parts(0)))
    g = CLng(Trim$(parts(1)))
    b = CLng(Trim$(parts(2)))
    If r < 0 Or r > 255 Or g < 0 Or g > 255 Or b < 0 Or b > 255 Then
        ParseRgbFromIni = defaultColor
        Exit Function
    End If
    ParseRgbFromIni = RGB(r, g, b)
    Exit Function
ParseRgbFromIni_Err:
    ParseRgbFromIni = defaultColor
End Function

' Carga los colores y el tamano del radar desde radar_colors.ini con fallback a defaults.
' Idempotente: solo carga una vez por sesion. Resetear RadarColorsLoaded antes de llamar
' para forzar relectura (lo hace /RELOADRADARCOLORS).
Public Sub LoadRadarColors()
    On Error GoTo LoadRadarColors_Err
    If RadarColorsLoaded Then Exit Sub
    ' Defaults hardcodeados (fallback si falta INI o keys malformadas).
    RadarFill_Hostile = RGB(64, 64, 64):           RadarBorder_Hostile = RGB(255, 128, 128)
    RadarFill_NeutralNpc = RGB(255, 255, 255):     RadarBorder_NeutralNpc = RGB(0, 0, 0)
    RadarFill_QuestNpc = RGB(255, 201, 14):        RadarBorder_QuestNpc = RGB(0, 0, 0)
    RadarFill_GuardiaReal = RGB(0, 128, 255):      RadarBorder_GuardiaReal = RGB(255, 255, 255)
    RadarFill_GuardiaCaos = RGB(128, 0, 32):       RadarBorder_GuardiaCaos = RGB(255, 255, 255)
    RadarFill_Mascota = RGB(192, 192, 192):        RadarBorder_Mascota = RGB(255, 165, 0)
    RadarFill_UserGm = RGB(255, 215, 0):           RadarBorder_UserGm = RGB(144, 238, 144)
    RadarFill_UserCiudadano = RGB(135, 206, 250):  RadarBorder_UserCiudadano = RGB(144, 238, 144)
    RadarFill_UserCriminal = RGB(255, 182, 193):   RadarBorder_UserCriminal = RGB(144, 238, 144)
    RadarFill_UserImperial = RGB(255, 0, 255):     RadarBorder_UserImperial = RGB(0, 0, 0)
    RadarFill_UserCaos = RGB(0, 255, 0):            RadarBorder_UserCaos = RGB(0, 0, 0)
    RadarFill_PartyMember = RGB(0, 255, 0):         RadarBorder_PartyMember = RGB(0, 80, 0)
    RadarFill_ClanMember = RGB(0, 128, 255):        RadarBorder_ClanMember = RGB(0, 0, 80)
    RadarFill_Jefe = RGB(200, 0, 0):                RadarBorder_Jefe = RGB(255, 215, 0)
    RadarQuestSymbol_Available = RGB(255, 255, 80)
    RadarQuestSymbol_InProgress = RGB(180, 180, 180)
    RadarQuestSymbol_Ready = RGB(255, 255, 80)
    RadarNpcSymbol_Sacerdote = RGB(80, 160, 255)
    RadarNpcSymbol_Banquero = RGB(255, 200, 50)
    RadarPointSize = 3
    ' Capas visibles por defecto: si algo falla antes de ApplyRadarUserOptions no se oculta nada.
    RadarShowParty = True: RadarShowClan = True: RadarShowQuests = True: RadarShowSymbols = True: RadarShowBosses = True
    RadarShowPings = True: RadarPingButton = 1
    Dim path As String
    path = App.path & "\radar_colors.ini"
    If FileExist(path, vbNormal) Then
        ' Tamano del punto
        Dim sizeRaw As String
        sizeRaw = GetVar(path, "GENERAL", "PointSize")
        If LenB(sizeRaw) > 0 Then
            Dim szVal As Long
            szVal = val(sizeRaw)
            If szVal >= 1 And szVal <= 3 Then RadarPointSize = CByte(szVal)
        End If
        ' Colores por categoria (Fill + Border)
        RadarFill_Hostile = ParseRgbFromIni(path, "COLORS", "Hostile_Fill", RadarFill_Hostile)
        RadarBorder_Hostile = ParseRgbFromIni(path, "COLORS", "Hostile_Border", RadarBorder_Hostile)
        RadarFill_NeutralNpc = ParseRgbFromIni(path, "COLORS", "NeutralNpc_Fill", RadarFill_NeutralNpc)
        RadarBorder_NeutralNpc = ParseRgbFromIni(path, "COLORS", "NeutralNpc_Border", RadarBorder_NeutralNpc)
        RadarFill_QuestNpc = ParseRgbFromIni(path, "COLORS", "QuestNpc_Fill", RadarFill_QuestNpc)
        RadarBorder_QuestNpc = ParseRgbFromIni(path, "COLORS", "QuestNpc_Border", RadarBorder_QuestNpc)
        RadarFill_GuardiaReal = ParseRgbFromIni(path, "COLORS", "GuardiaReal_Fill", RadarFill_GuardiaReal)
        RadarBorder_GuardiaReal = ParseRgbFromIni(path, "COLORS", "GuardiaReal_Border", RadarBorder_GuardiaReal)
        RadarFill_GuardiaCaos = ParseRgbFromIni(path, "COLORS", "GuardiaCaos_Fill", RadarFill_GuardiaCaos)
        RadarBorder_GuardiaCaos = ParseRgbFromIni(path, "COLORS", "GuardiaCaos_Border", RadarBorder_GuardiaCaos)
        RadarFill_Mascota = ParseRgbFromIni(path, "COLORS", "Mascota_Fill", RadarFill_Mascota)
        RadarBorder_Mascota = ParseRgbFromIni(path, "COLORS", "Mascota_Border", RadarBorder_Mascota)
        RadarFill_UserGm = ParseRgbFromIni(path, "COLORS", "UserGm_Fill", RadarFill_UserGm)
        RadarBorder_UserGm = ParseRgbFromIni(path, "COLORS", "UserGm_Border", RadarBorder_UserGm)
        RadarFill_UserCiudadano = ParseRgbFromIni(path, "COLORS", "UserCiudadano_Fill", RadarFill_UserCiudadano)
        RadarBorder_UserCiudadano = ParseRgbFromIni(path, "COLORS", "UserCiudadano_Border", RadarBorder_UserCiudadano)
        RadarFill_UserCriminal = ParseRgbFromIni(path, "COLORS", "UserCriminal_Fill", RadarFill_UserCriminal)
        RadarBorder_UserCriminal = ParseRgbFromIni(path, "COLORS", "UserCriminal_Border", RadarBorder_UserCriminal)
        RadarFill_UserImperial = ParseRgbFromIni(path, "COLORS", "UserImperial_Fill", RadarFill_UserImperial)
        RadarBorder_UserImperial = ParseRgbFromIni(path, "COLORS", "UserImperial_Border", RadarBorder_UserImperial)
        RadarFill_UserCaos = ParseRgbFromIni(path, "COLORS", "UserCaos_Fill", RadarFill_UserCaos)
        RadarBorder_UserCaos = ParseRgbFromIni(path, "COLORS", "UserCaos_Border", RadarBorder_UserCaos)
        RadarFill_PartyMember = ParseRgbFromIni(path, "COLORS", "PartyMember_Fill", RadarFill_PartyMember)
        RadarBorder_PartyMember = ParseRgbFromIni(path, "COLORS", "PartyMember_Border", RadarBorder_PartyMember)
        RadarFill_ClanMember = ParseRgbFromIni(path, "COLORS", "ClanMember_Fill", RadarFill_ClanMember)
        RadarBorder_ClanMember = ParseRgbFromIni(path, "COLORS", "ClanMember_Border", RadarBorder_ClanMember)
        RadarFill_Jefe = ParseRgbFromIni(path, "COLORS", "Jefe_Fill", RadarFill_Jefe)
        RadarBorder_Jefe = ParseRgbFromIni(path, "COLORS", "Jefe_Border", RadarBorder_Jefe)
        RadarQuestSymbol_Available = ParseRgbFromIni(path, "COLORS", "QuestSymbol_Available", RadarQuestSymbol_Available)
        RadarQuestSymbol_InProgress = ParseRgbFromIni(path, "COLORS", "QuestSymbol_InProgress", RadarQuestSymbol_InProgress)
        RadarQuestSymbol_Ready = ParseRgbFromIni(path, "COLORS", "QuestSymbol_Ready", RadarQuestSymbol_Ready)
        RadarNpcSymbol_Sacerdote = ParseRgbFromIni(path, "COLORS", "NpcSymbol_Sacerdote", RadarNpcSymbol_Sacerdote)
        RadarNpcSymbol_Banquero = ParseRgbFromIni(path, "COLORS", "NpcSymbol_Banquero", RadarNpcSymbol_Banquero)
    End If
    Call ApplyRadarUserOptions
    RadarColorsLoaded = True
    Exit Sub
LoadRadarColors_Err:
    RadarColorsLoaded = True
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.LoadRadarColors", Erl)
End Sub

' Relee radar_colors.ini + opciones del jugador y repinta el minimapa (frmRadarOpciones).
Public Sub ReloadRadarColors()
    On Error GoTo ReloadRadarColors_Err
    RadarColorsLoaded = False
    Call LoadRadarColors
    Call DibujarMiniMapa
    Exit Sub
ReloadRadarColors_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.ReloadRadarColors", Erl)
End Sub

' Opciones del jugador por encima de radar_colors.ini: capas visibles, tamano del punto y paleta.
Private Sub ApplyRadarUserOptions()
    On Error GoTo ApplyRadarUserOptions_Err
    RadarShowParty = (GetSettingAsByte("OPCIONES", "RadarShowParty", 1) <> 0)
    RadarShowClan = (GetSettingAsByte("OPCIONES", "RadarShowClan", 1) <> 0)
    RadarShowQuests = (GetSettingAsByte("OPCIONES", "RadarShowQuests", 1) <> 0)
    RadarShowSymbols = (GetSettingAsByte("OPCIONES", "RadarShowSymbols", 1) <> 0)
    RadarShowBosses = (GetSettingAsByte("OPCIONES", "RadarShowBosses", 1) <> 0)
    RadarShowPings = (GetSettingAsByte("OPCIONES", "RadarShowPings", 1) <> 0)
    RadarPingButton = GetSettingAsByte("OPCIONES", "RadarPingButton", 1)
    If RadarPingButton > 3 Then RadarPingButton = 1
    RadarPointSizeOption = GetSettingAsByte("OPCIONES", "RadarPointSize", 0)
    If RadarPointSizeOption >= 1 And RadarPointSizeOption <= 3 Then RadarPointSize = RadarPointSizeOption
    RadarPalette = GetSettingAsByte("OPCIONES", "RadarPalette", 0)
    Select Case RadarPalette
        Case 1: Call ApplyRadarPaletteHighContrast
        Case 2: Call ApplyRadarPaletteColorBlind
    End Select
    Exit Sub
ApplyRadarUserOptions_Err:
    RadarShowParty = True: RadarShowClan = True: RadarShowQuests = True: RadarShowSymbols = True: RadarShowBosses = True
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.ApplyRadarUserOptions", Erl)
End Sub

' Colores puros con borde blanco/negro, para fondos de minimapa cargados.
Private Sub ApplyRadarPaletteHighContrast()
    RadarFill_Hostile = RGB(255, 0, 0):            RadarBorder_Hostile = RGB(255, 255, 255)
    RadarFill_NeutralNpc = RGB(255, 255, 255):     RadarBorder_NeutralNpc = RGB(0, 0, 0)
    RadarFill_QuestNpc = RGB(255, 255, 0):         RadarBorder_QuestNpc = RGB(0, 0, 0)
    RadarFill_GuardiaReal = RGB(0, 0, 255):        RadarBorder_GuardiaReal = RGB(255, 255, 255)
    RadarFill_GuardiaCaos = RGB(128, 0, 0):        RadarBorder_GuardiaCaos = RGB(255, 255, 255)
    RadarFill_Mascota = RGB(255, 128, 0):          RadarBorder_Mascota = RGB(0, 0, 0)
    RadarFill_UserGm = RGB(255, 215, 0):           RadarBorder_UserGm = RGB(0, 0, 0)
    RadarFill_UserCiudadano = RGB(0, 255, 255):    RadarBorder_UserCiudadano = RGB(0, 0, 0)
    RadarFill_UserCriminal = RGB(255, 0, 255):     RadarBorder_UserCriminal = RGB(0, 0, 0)
    RadarFill_UserImperial = RGB(0, 255, 255):     RadarBorder_UserImperial = RGB(255, 255, 255)
    RadarFill_UserCaos = RGB(255, 0, 255):         RadarBorder_UserCaos = RGB(255, 255, 255)
    RadarFill_PartyMember = RGB(0, 255, 0):        RadarBorder_PartyMember = RGB(0, 0, 0)
    RadarFill_ClanMember = RGB(0, 128, 255):       RadarBorder_ClanMember = RGB(255, 255, 255)
    RadarFill_Jefe = RGB(255, 0, 0):               RadarBorder_Jefe = RGB(255, 255, 0)
End Sub

' Paleta Okabe-Ito: se distingue con deuteranopia y protanopia (no depende de rojo contra verde).
Private Sub ApplyRadarPaletteColorBlind()
    RadarFill_Hostile = RGB(213, 94, 0):           RadarBorder_Hostile = RGB(255, 255, 255)
    RadarFill_NeutralNpc = RGB(255, 255, 255):     RadarBorder_NeutralNpc = RGB(0, 0, 0)
    RadarFill_QuestNpc = RGB(240, 228, 66):        RadarBorder_QuestNpc = RGB(0, 0, 0)
    RadarFill_GuardiaReal = RGB(255, 255, 255):    RadarBorder_GuardiaReal = RGB(0, 114, 178)
    RadarFill_GuardiaCaos = RGB(0, 0, 0):          RadarBorder_GuardiaCaos = RGB(204, 121, 167)
    RadarFill_Mascota = RGB(153, 153, 153):        RadarBorder_Mascota = RGB(230, 159, 0)
    RadarFill_UserGm = RGB(230, 159, 0):           RadarBorder_UserGm = RGB(0, 0, 0)
    RadarFill_UserCiudadano = RGB(86, 180, 233):   RadarBorder_UserCiudadano = RGB(0, 0, 0)
    RadarFill_UserCriminal = RGB(204, 121, 167):   RadarBorder_UserCriminal = RGB(0, 0, 0)
    RadarFill_UserImperial = RGB(86, 180, 233):    RadarBorder_UserImperial = RGB(255, 255, 255)
    RadarFill_UserCaos = RGB(204, 121, 167):       RadarBorder_UserCaos = RGB(255, 255, 255)
    RadarFill_PartyMember = RGB(0, 158, 115):      RadarBorder_PartyMember = RGB(255, 255, 255)
    RadarFill_ClanMember = RGB(0, 114, 178):       RadarBorder_ClanMember = RGB(240, 228, 66)
    RadarFill_Jefe = RGB(213, 94, 0):              RadarBorder_Jefe = RGB(240, 228, 66)
End Sub


Rem Encripta una cadena de caracteres.
Rem S = Cadena a encriptar
Rem P = Password
Function EncryptStr(ByVal s As String, ByVal p As String) As String
    On Error GoTo EncryptStr_Err
    Dim i  As Integer, R As String
    Dim c1 As Integer, C2 As Integer
    R = ""
    If Len(p) > 0 Then
        For i = 1 To Len(s)
            c1 = Asc(mid(s, i, 1))
            If i > Len(p) Then
                C2 = Asc(mid(p, i Mod Len(p) + 1, 1))
            Else
                C2 = Asc(mid(p, i, 1))
            End If
            c1 = c1 + C2 + 64
            If c1 > 255 Then c1 = c1 - 256
            R = R + Chr(c1)
        Next i
    Else
        R = s
    End If
    EncryptStr = R
    Exit Function
EncryptStr_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.EncryptStr", Erl)
    Resume Next
End Function

Rem Desencripta una cadena de caracteres.
Rem S = Cadena a desencriptar
Rem P = Password
Function UnEncryptStr(ByVal s As String, ByVal p As String) As String
    On Error GoTo UnEncryptStr_Err
    Dim i  As Integer, R As String
    Dim c1 As Integer, C2 As Integer
    R = ""
    If Len(p) > 0 Then
        For i = 1 To Len(s)
            c1 = Asc(mid(s, i, 1))
            If i > Len(p) Then
                C2 = Asc(mid(p, i Mod Len(p) + 1, 1))
            Else
                C2 = Asc(mid(p, i, 1))
            End If
            c1 = c1 - C2 - 64
            If Sgn(c1) = -1 Then c1 = 256 + c1
            R = R + Chr(c1)
        Next i
    Else
        R = s
    End If
    UnEncryptStr = R
    Exit Function
UnEncryptStr_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.UnEncryptStr", Erl)
    Resume Next
End Function

Public Function Input_Key_Get(ByVal key_code As Byte) As Boolean
    'Input_Key_Get = (key_state.Key(key_code) > 0)
    On Error GoTo Input_Key_Get_Err
    Input_Key_Get = (GetKeyState(key_code) < 0)
    Exit Function
Input_Key_Get_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.Input_Key_Get", Erl)
    Resume Next
End Function

Public Function Input_Click_Get(ByVal Botton As Byte) As Boolean
    On Error GoTo Input_Click_Get_Err
    Input_Click_Get = (GetAsyncKeyState(Botton) < 0)
    Exit Function
Input_Click_Get_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.Input_Click_Get", Erl)
    Resume Next
End Function

Public Function General_Get_Temp_Dir() As String
    On Error GoTo General_Get_Temp_Dir_Err
    'Gets windows temporary directory
    Dim s As String
    Dim c As Long
    s = Space$(MAX_LENGTH)
    c = GetTempPath(MAX_LENGTH, s)
    If c > 0 Then
        If c > Len(s) Then
            s = Space$(c + 1)
            c = GetTempPath(MAX_LENGTH, s)
        End If
    End If
    General_Get_Temp_Dir = IIf(c > 0, Left$(s, c), "")
    Exit Function
General_Get_Temp_Dir_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.General_Get_Temp_Dir", Erl)
    Resume Next
End Function

Public Function General_Get_Mouse_Speed() As Long
    On Error GoTo General_Get_Mouse_Speed_Err
    SystemParametersInfo SPI_GETMOUSESPEED, 0, General_Get_Mouse_Speed, 0
    Exit Function
General_Get_Mouse_Speed_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.General_Get_Mouse_Speed", Erl)
    Resume Next
End Function
 
Public Sub General_Set_Mouse_Speed(ByVal lngSpeed As Long)
    On Error GoTo General_Set_Mouse_Speed_Err
    SystemParametersInfo SPI_SETMOUSESPEED, 0, ByVal lngSpeed, 0
    Exit Sub
General_Set_Mouse_Speed_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.General_Set_Mouse_Speed", Erl)
    Resume Next
End Sub

Public Sub ResetearUserMacro()
    On Error GoTo ResetearUserMacro_Err
    Call WriteFlagTrabajar
    frmMain.MacroLadder.enabled = False
    UserMacro.Activado = False
    UserMacro.cantidad = 0
    UserMacro.Index = 0
    UserMacro.Intervalo = 0
    UserMacro.TIPO = 0
    UserMacro.tX = 0
    UserMacro.tY = 0
    UserMacro.Skill = 0
    If UsingSkill <> 0 Then
        UsingSkill = 0
        Call FormParser.Parse_Form(frmMain)
    End If
    AddtoRichTextBox frmMain.RecTxt, JsonLanguage.Item("MENSAJE_DEJAS_DE_TRABAJAR"), 223, 51, 2, 1, 0
    Exit Sub
ResetearUserMacro_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.ResetearUserMacro", Erl)
    Resume Next
End Sub


Public Sub CrearFantasma(ByVal charindex As Integer)
    On Error GoTo CrearFantasma_Err
    If charlist(charindex).Body.Walk(charlist(charindex).Heading).GrhIndex = 0 Then Exit Sub
    MapData(charlist(charindex).Pos.x, charlist(charindex).Pos.y).CharFantasma.Body.GrhIndex = charlist(charindex).Body.Walk(charlist(charindex).Heading).GrhIndex
    MapData(charlist(charindex).Pos.x, charlist(charindex).Pos.y).CharFantasma.Head.GrhIndex = charlist(charindex).Head.Head(charlist(charindex).Heading).GrhIndex
    MapData(charlist(charindex).Pos.x, charlist(charindex).Pos.y).CharFantasma.Arma.GrhIndex = charlist(charindex).Arma.WeaponWalk(charlist(charindex).Heading).GrhIndex
    MapData(charlist(charindex).Pos.x, charlist(charindex).Pos.y).CharFantasma.Casco.GrhIndex = charlist(charindex).Casco.Head(charlist(charindex).Heading).GrhIndex
    MapData(charlist(charindex).Pos.x, charlist(charindex).Pos.y).CharFantasma.Escudo.GrhIndex = charlist(charindex).Escudo.ShieldWalk(charlist(charindex).Heading).GrhIndex
    MapData(charlist(charindex).Pos.x, charlist(charindex).Pos.y).CharFantasma.Body_Aura = charlist(charindex).Body_Aura
    MapData(charlist(charindex).Pos.x, charlist(charindex).Pos.y).CharFantasma.AlphaB = 255
    MapData(charlist(charindex).Pos.x, charlist(charindex).Pos.y).CharFantasma.Activo = True
    MapData(charlist(charindex).Pos.x, charlist(charindex).Pos.y).CharFantasma.OffX = charlist(charindex).Body.HeadOffset.x
    MapData(charlist(charindex).Pos.x, charlist(charindex).Pos.y).CharFantasma.Offy = charlist(charindex).Body.HeadOffset.y
    MapData(charlist(charindex).Pos.x, charlist(charindex).Pos.y).CharFantasma.Heading = charlist(charindex).Heading
    Exit Sub
CrearFantasma_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.CrearFantasma", Erl)
    Resume Next
End Sub

Public Sub CompletarAccionBarra(ByVal BarAccion As Byte)
    On Error GoTo CompletarAccionBarra_Err
    If BarAccion = Accion_Barra.CancelarAccion Then Exit Sub
    Call WriteCompletarAccion(BarAccion)
    Exit Sub
CompletarAccionBarra_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.CompletarAccionBarra", Erl)
    Resume Next
End Sub

Public Sub ComprobarEstado()
    On Error GoTo ComprobarEstado_Err
    Exit Sub
ComprobarEstado_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.ComprobarEstado", Erl)
    Resume Next
End Sub

Public Function General_Distance_Get(ByVal x1 As Integer, ByVal y1 As Integer, ByVal x2 As Integer, ByVal y2 As Integer) As Integer
    On Error GoTo General_Distance_Get_Err
    General_Distance_Get = Abs(x1 - x2) + Abs(y1 - y2)
    Exit Function
General_Distance_Get_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.General_Distance_Get", Erl)
    Resume Next
End Function

Public Sub EndGame(Optional ByVal Closed_ByUser As Boolean = False, Optional ByVal Init_Launcher As Boolean = False)
    On Error GoTo EndGame_Err
    prgRun = False
    Call modNetwork.Disconnect
    Call Client_UnInitialize_DirectX_Objects
    Call UnloadAllForms
    End
    Exit Sub
EndGame_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.EndGame", Erl)
    Resume Next
End Sub

Public Sub Client_UnInitialize_DirectX_Objects()
    On Error GoTo Client_UnInitialize_DirectX_Objects_Err
    Set ao20audio.AudioEngine = Nothing
    #If DIRECT_PLAY = 1 Then
        Call modDplayClient.shutdown_direct_play
    #End If
    Exit Sub
Client_UnInitialize_DirectX_Objects_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.Client_UnInitialize_DirectX_Objects", Erl)
    Resume Next
End Sub

Public Sub TextoAlAsistente(ByVal Texto As String, ByVal IsLoading As Boolean, ByVal ForceAssistant As Boolean)
    On Error GoTo TextoAlAsistente_Err
    frmDebug.add_text_tracebox Texto
    TextEfectAsistente = 35
    TextAsistente = Texto
    Exit Sub
TextoAlAsistente_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.TextoAlAsistente", Erl)
    Resume Next
End Sub

Public Function GetTimeFormated(Mins As Integer) As String
    On Error GoTo GetTimeFormated_Err
    Dim Horita    As Byte
    Dim Minutitos As Byte
    Dim A         As String
    Horita = Fix(Mins / 60)
    Minutitos = Mins - 60 * Horita
    If Minutitos < 10 Then
        If Horita < 10 Then
            GetTimeFormated = "0" & Horita & ":0" & Minutitos
        Else
            GetTimeFormated = Horita & ":0" & Minutitos
        End If
    Else
        If Horita < 10 Then
            GetTimeFormated = "0" & Horita & ":" & Minutitos
        Else
            GetTimeFormated = Horita & ":" & Minutitos
        End If
    End If
    Exit Function
GetTimeFormated_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.GetTimeFormated", Erl)
    Resume Next
End Function

Public Function GetHora(Mins As Integer) As String
    On Error GoTo GetHora_Err
    Dim Horita As Byte
    Horita = Fix(Mins / 60)
    GetHora = Horita
    Exit Function
GetHora_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.GetHora", Erl)
    Resume Next
End Function

Public Function ObtenerIdMapaDeLlamadaDeClan(ByVal Mapa As Integer) As Integer
    On Error GoTo ObtenerIdMapaDeLlamadaDeClan_Err
    Dim i        As Integer
    Dim J        As Byte
    Dim Encontre As Boolean
    For J = 1 To TotalWorlds
        For i = 1 To Mundo(J).Ancho * Mundo(J).Alto
            If Mundo(J).MapIndice(i) = Mapa Then
                ObtenerIdMapaDeLlamadaDeClan = i
                frmMapaGrande.llamadadeclan.Tag = 0
                Exit Function
                Exit For
            End If
        Next i
    Next J
    ObtenerIdMapaDeLlamadaDeClan = 0
    Exit Function
ObtenerIdMapaDeLlamadaDeClan_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.ObtenerIdMapaDeLlamadaDeClan", Erl)
    Resume Next
End Function

Public Sub Auto_Drag(ByVal hWnd As Long)
    On Error GoTo Auto_Drag_Err
    Call ReleaseCapture
    Call SendMessage(hWnd, WM_NCLBUTTONDOWN, HTCAPTION, ByVal 0&)
    Exit Sub
Auto_Drag_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.Auto_Drag", Erl)
    Resume Next
End Sub

Public Function IsArrayInitialized(ByRef arr() As t_ActiveEffect) As Boolean
    Dim rv As Long
    On Error Resume Next
    rv = UBound(arr)
    IsArrayInitialized = (Err.Number = 0) And rv >= 0
End Function

Public Function ElementalTagsToTxtParser(ByVal ElementalTags As Long) As String
    Dim tmpString As String
    If ElementalTags = e_ElementalTags.Normal Then
        tmpString = tmpString + "[" & JsonLanguage.Item("MENSAJE_ELEMENTO_NORMAL") & "]"
        ElementalTagsToTxtParser = tmpString
        Exit Function
    End If
    If IsSet(ElementalTags, e_ElementalTags.Fire) Then
        tmpString = tmpString + "[" & JsonLanguage.Item("MENSAJE_ELEMENTO_FUEGO") & "]"
    End If
    If IsSet(ElementalTags, e_ElementalTags.Water) Then
        tmpString = tmpString + "[" & JsonLanguage.Item("MENSAJE_ELEMENTO_AGUA") & "]"
    End If
    If IsSet(ElementalTags, e_ElementalTags.Earth) Then
        tmpString = tmpString + "[" & JsonLanguage.Item("MENSAJE_ELEMENTO_TIERRA") & "]"
    End If
    If IsSet(ElementalTags, e_ElementalTags.Wind) Then
        tmpString = tmpString + "[" & JsonLanguage.Item("MENSAJE_ELEMENTO_AIRE") & "]"
    End If
    ElementalTagsToTxtParser = tmpString
End Function

Public Function UserInTileToTxtParser(ByRef Fields() As String)
    On Error GoTo UserInTileToTxtParser_Err
    Dim targetName          As String
    Dim targetAlias         As String
    Dim targetDescription   As String
    Dim guildName           As String
    Dim Spouse              As String
    Dim CharClass           As String
    Dim CharRace            As String
    Dim level               As String
    Dim Elo                 As String
    Dim StatusMask          As Long
    Dim StatusMask2         As Long
    Dim SplitServerFields() As String
    SplitServerFields = Split(Fields(0), "-")
    Dim i As Byte
    i = LBound(SplitServerFields)
    targetName = SplitServerFields(i)
    i = i + 1
    targetAlias = SplitServerFields(i)
    i = i + 1
    targetDescription = SplitServerFields(i)
    i = i + 1
    guildName = SplitServerFields(i)
    i = i + 1
    Spouse = SplitServerFields(i)
    i = i + 1
    CharClass = IIf(SplitServerFields(i) <> "", SplitServerFields(i), "0")
    i = i + 1
    CharRace = IIf(SplitServerFields(i) <> "", SplitServerFields(i), "0")
    i = i + 1
    level = SplitServerFields(i)
    i = i + 1
    Elo = SplitServerFields(i)
    Select Case CByte(CharClass)
        Case e_Class.Mage
            CharClass = JsonLanguage.Item("MENSAJE_CLASE_MAGO")
        Case e_Class.Cleric
            CharClass = JsonLanguage.Item("MENSAJE_CLASE_CLERIGO")
        Case e_Class.Warrior
            CharClass = JsonLanguage.Item("MENSAJE_CLASE_GUERRERO")
        Case e_Class.Assasin
            CharClass = JsonLanguage.Item("MENSAJE_CLASE_ASESINO")
        Case e_Class.Bard
            CharClass = JsonLanguage.Item("MENSAJE_CLASE_BARDO")
        Case e_Class.Druid
            CharClass = JsonLanguage.Item("MENSAJE_CLASE_DRUIDA")
        Case e_Class.paladin
            CharClass = JsonLanguage.Item("MENSAJE_CLASE_PALADIN")
        Case e_Class.Hunter
            CharClass = JsonLanguage.Item("MENSAJE_CLASE_CAZADOR")
        Case e_Class.Worker
            CharClass = JsonLanguage.Item("MENSAJE_CLASE_TRABAJADOR")
        Case e_Class.Pirat
            CharClass = JsonLanguage.Item("MENSAJE_CLASE_PIRATA")
        Case e_Class.Thief
            CharClass = JsonLanguage.Item("MENSAJE_CLASE_LADRON")
        Case e_Class.Bandit
            CharClass = JsonLanguage.Item("MENSAJE_CLASE_BANDIDO")
        Case Else
            CharClass = ""
    End Select
    Select Case CByte(CharRace)
        Case e_Race.Human
            CharRace = JsonLanguage.Item("MENSAJE_RAZA_HUMANO")
        Case e_Race.Elf
            CharRace = JsonLanguage.Item("MENSAJE_RAZA_ELFO")
        Case e_Race.DrowElf
            CharRace = JsonLanguage.Item("MENSAJE_RAZA_ELFO_OSCURO")
        Case e_Race.Gnome
            CharRace = JsonLanguage.Item("MENSAJE_RAZA_GNOMO")
        Case e_Race.Dwarf
            CharRace = JsonLanguage.Item("MENSAJE_RAZA_ENANO")
        Case e_Race.Orc
            CharRace = JsonLanguage.Item("MENSAJE_RAZA_ORCO")
        Case Else
            CharRace = ""
    End Select
    StatusMask = CLng(Fields(1))
    StatusMask2 = CLng(Fields(2))
    Dim StatusString        As String
    Dim FactionStatusString As String
    If IsSet(StatusMask, e_InfoTxts.Newbie) Then
        StatusString = StatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_NOVATO") & ">" & " "
    End If
    StatusString = StatusString & "<"
    If IsSet(StatusMask, e_InfoTxts.Poisoned) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_ENVENENADO") & "|"
    End If
    If IsSet(StatusMask, e_InfoTxts.Blind) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_CEGADO") & "|"
    End If
    If IsSet(StatusMask, e_InfoTxts.Paralized) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_PARALIZADO") & "|"
    End If
    If IsSet(StatusMask, e_InfoTxts.Inmovilized) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_INMOVILIZADO") & "|"
    End If
    If IsSet(StatusMask, e_InfoTxts.Working) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_TRABAJANDO") & "|"
    End If
    If IsSet(StatusMask, e_InfoTxts.Invisible) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_INVISIBLE") & "|"
    End If
    If IsSet(StatusMask, e_InfoTxts.Hidden) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_OCULTO") & "|"
    End If
    If IsSet(StatusMask, e_InfoTxts.Stupid) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_TORPE") & "|"
    End If
    If IsSet(StatusMask, e_InfoTxts.Cursed) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_MALDITO") & "|"
    End If
    If IsSet(StatusMask, e_InfoTxts.Silenced) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_SILENCIADO") & "|"
    End If
    If IsSet(StatusMask, e_InfoTxts.Trading) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_COMERCIANDO") & "|"
    End If
    If IsSet(StatusMask, e_InfoTxts.Resting) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_DESCANSANDO") & "|"
    End If
    If IsSet(StatusMask, e_InfoTxts.Focusing) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_CONCENTRANDOSE") & "|"
    End If
    If IsSet(StatusMask, e_InfoTxts.Incinerated) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_INCINERADO") & "|"
    End If
    If IsSet(StatusMask, e_InfoTxts.Dead) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_MUERTO")
    End If
    If IsSet(StatusMask, e_InfoTxts.AlmostDead) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_CASI_MUERTO")
    End If
    If IsSet(StatusMask, e_InfoTxts.SeriouslyWounded) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_GRAVEMENTE_HERIDO")
    End If
    If IsSet(StatusMask, e_InfoTxts.Wounded) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_HERIDO")
    End If
    If IsSet(StatusMask, e_InfoTxts.LightlyWounded) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_LEVEMENTE_HERIDO")
    End If
    If IsSet(StatusMask, e_InfoTxts.Intact) Then
        StatusString = StatusString & JsonLanguage.Item("MENSAJE_ESTADO_INTACTO")
    End If
    StatusString = StatusString & ">"
    If IsSet(StatusMask, e_InfoTxts.Counselor) Then
        StatusString = StatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_CONSEJERO") & ">" & " "
    End If
    If IsSet(StatusMask, e_InfoTxts.DemiGod) Then
        StatusString = StatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_DEMIGOD") & ">" & " "
    End If
    If IsSet(StatusMask, e_InfoTxts.God) Then
        StatusString = StatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_DIOS") & ">" & " "
    End If
    If IsSet(StatusMask, e_InfoTxts.Admin) Then
        StatusString = StatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_ADMIN") & ">" & " "
    End If
    If IsSet(StatusMask, e_InfoTxts.RoleMaster) Then
        StatusString = StatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_ROLEMASTER") & ">" & " "
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ChaoticCouncil) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_CONSEJO_CAOS") & ">" & " "
    End If
    If IsSet(StatusMask2, e_InfoTxts2.Chaotic) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_CAOS") & ">" & " "
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ChaosFirstHierarchy) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_CAOS_PRIMERA_JERARQUIA") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ChaosSecondHierarchy) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_CAOS_SEGUNDA_JERARQUIA") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ChaosThirdHierarchy) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_CAOS_TERCERA_JERARQUIA") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ChaosFourthHierarchy) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_CAOS_CUARTA_JERARQUIA") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ChaosFifthHierarchy) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_CAOS_QUINTA_JERARQUIA") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ChaosSixthHierarchy) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_CAOS_SEXTA_JERARQUIA") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ChaosSeventhHierarchy) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_CAOS_SEPTIMA_JERARQUIA") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.Criminal) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_CRIMINAL") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.RoyalCouncil) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_CONSEJO_REAL") & ">" & " "
    End If
    If IsSet(StatusMask2, e_InfoTxts2.Army) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_ARMADA") & ">" & " "
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ArmyFirstHierarchy) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_ARMADA_PRIMERA_JERARQUIA") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ArmySecondHierarchy) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_ARMADA_SEGUNDA_JERARQUIA") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ArmyThirdHierarchy) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_ARMADA_TERCERA_JERARQUIA") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ArmyFourthHierarchy) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_ARMADA_CUARTA_JERARQUIA") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ArmyFifthHierarchy) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_ARMADA_QUINTA_JERARQUIA") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ArmySixthHierarchy) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_ARMADA_SEXTA_JERARQUIA") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.ArmySeventhHierarchy) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_ARMADA_SEPTIMA_JERARQUIA") & ">"
    End If
    If IsSet(StatusMask2, e_InfoTxts2.Citizen) Then
        FactionStatusString = FactionStatusString & "<" & JsonLanguage.Item("MENSAJE_ESTADO_CIUDADANO") & ">"
    End If
    Fields(0) = targetName & " "
    If targetAlias <> "" Then
        Fields(0) = Fields(0) & "<Alias:" & targetAlias & ">" & " "
    End If
    If targetDescription <> "" Then
        Fields(0) = Fields(0) & "<" & targetDescription & ">" & " "
    End If
    If guildName <> "" Then
        Fields(0) = Fields(0) & "<" & guildName & ">" & " "
    End If
    If Spouse <> "" Then
        Fields(0) = Fields(0) & "<" & JsonLanguage.Item("MENSAJE_ESTADO_CASADO") & " " & Spouse & ">" & " "
    End If
    If CharClass <> "" Then
        Fields(0) = Fields(0) & "<" & CharClass & "|"
    End If
    If CharRace <> "" Then
        Fields(0) = Fields(0) & CharRace & ">" & " "
    End If
    If level <> "" Then
        Fields(0) = Fields(0) & "<" & JsonLanguage.Item("MENSAJE_NIVEL") & ":" & level & "> "
    End If
    If Elo <> "" Then
        Fields(0) = Fields(0) & "Elo:" & Elo & " "
    End If
    If StatusString <> "" Then
        StatusString = Replace(StatusString, "<>", "")
        StatusString = Replace(StatusString, " ", "")
        Fields(1) = StatusString
    Else
        Fields(1) = ""
    End If
    If FactionStatusString <> "" Then
        StatusString = Replace(StatusString, "<>", "")
        StatusString = Replace(StatusString, " ", "")
        Fields(2) = FactionStatusString
    End If
    Exit Function
UserInTileToTxtParser_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.UserInTileToTxtParser", Erl)
    Resume Next
End Function

Public Function NpcInTileToTxtParser(ByRef Fields() As String, ByVal bytHeader As Integer)
    On Error GoTo NpcInTileToTxtParser_Err
    Dim SplitNpcStatus()     As String
    Dim NpcName              As String
    Dim NpcElementalTags     As Long
    Dim NpcStatuses          As String
    Dim NpcStatusMask        As Long
    Dim extraInfo            As String
    Dim NpcFightingWith      As String
    Dim NpcFightingWithTimer As String
    Dim NpcHpInfo            As String
    Dim NpcIndex             As String
    Dim ParalisisTime        As String
    Dim InmovilizedTime      As String
    Dim TmpNpcIndex          As Integer
    Dim FightingInfo()       As String
    TmpNpcIndex = CInt(Fields(0))
    NpcName = NpcData(TmpNpcIndex).Name
    Fields(0) = NpcName
    NpcElementalTags = CLng(Fields(1))
    NpcStatuses = Fields(2)
    SplitNpcStatus = Split(NpcStatuses, "-")
    NpcHpInfo = SplitNpcStatus(0)
    NpcStatusMask = CLng(SplitNpcStatus(5))
    NpcIndex = SplitNpcStatus(4)
    If NpcIndex <> "" Then
        extraInfo = extraInfo & " [NpcIndex: " & NpcIndex & "]"
    End If
    If NpcData(TmpNpcIndex).level > 0 Then
        extraInfo = extraInfo & " " & "[" & JsonLanguage.Item("MENSAJE_NIVEL") & ":" & NpcData(TmpNpcIndex).level & "]"
    End If
    If NpcStatusMask > 0 Then
        If IsSet(NpcStatusMask, e_NpcInfoMask.Dying) Then
            extraInfo = extraInfo & " [" & JsonLanguage.Item("MENSAJE_ESTADO_AGONIZANDO") & "]"
        End If
        If IsSet(NpcStatusMask, e_NpcInfoMask.AlmostDead) Then
            extraInfo = extraInfo & " [" & JsonLanguage.Item("MENSAJE_ESTADO_CASIMUERTO") & "]"
        End If
        If IsSet(NpcStatusMask, e_NpcInfoMask.SeriouslyWounded) Then
            extraInfo = extraInfo & " [" & JsonLanguage.Item("MENSAJE_ESTADO_GRAVEMENTE_HERIDO") & "]"
        End If
        If IsSet(NpcStatusMask, e_NpcInfoMask.BadlyWounded) Then
            extraInfo = extraInfo & " [" & JsonLanguage.Item("MENSAJE_ESTADO_MALHERIDO") & "]"
        End If
        If IsSet(NpcStatusMask, e_NpcInfoMask.Wounded) Then
            extraInfo = extraInfo & " [" & JsonLanguage.Item("MENSAJE_ESTADO_HERIDO") & "]"
        End If
        If IsSet(NpcStatusMask, e_NpcInfoMask.LightlyWounded) Then
            extraInfo = extraInfo & " [" & JsonLanguage.Item("MENSAJE_ESTADO_LEVEMENTE_HERIDO") & "]"
        End If
        If IsSet(NpcStatusMask, e_NpcInfoMask.Bruised) Then
            extraInfo = extraInfo & " [" & JsonLanguage.Item("MENSAJE_ESTADO_GOLPEADO") & "]"
        End If
        If IsSet(NpcStatusMask, e_NpcInfoMask.Intact) Then
            extraInfo = extraInfo & " [" & JsonLanguage.Item("MENSAJE_ESTADO_INTACTO") & "]"
        End If
        If IsSet(NpcStatusMask, e_NpcInfoMask.Poisoned) Then
            extraInfo = extraInfo & " [" & JsonLanguage.Item("MENSAJE_ESTADO_ENVENENADO") & "]"
        End If
        If IsSet(NpcStatusMask, e_NpcInfoMask.Paralized) Then
            extraInfo = extraInfo & " [" & JsonLanguage.Item("MENSAJE_ESTADO_PARALIZADO")
            ParalisisTime = SplitNpcStatus(1)
            If ParalisisTime <> "" Then
                extraInfo = extraInfo & " (" & ParalisisTime & "s)"
            End If
            extraInfo = extraInfo & "]"
        End If
        If IsSet(NpcStatusMask, e_NpcInfoMask.Inmovilized) Then
            extraInfo = extraInfo & " [" & JsonLanguage.Item("MENSAJE_ESTADO_INMOVILIZADO")
            InmovilizedTime = SplitNpcStatus(2)
            If InmovilizedTime <> "" Then
                extraInfo = extraInfo & " (" & InmovilizedTime & "s)"
            End If
            extraInfo = extraInfo & "]"
        End If
        If IsSet(NpcStatusMask, e_NpcInfoMask.Fighting) Then
            FightingInfo = Split(SplitNpcStatus(3), "|")
            NpcFightingWith = FightingInfo(0)
            NpcFightingWithTimer = FightingInfo(1)
            extraInfo = extraInfo & " [" & JsonLanguage.Item("MENSAJE_ESTADO_PELEANDO") & NpcFightingWith & " (" & NpcFightingWithTimer & "s)]"
        End If
    End If
    Fields(1) = ElementalTagsToTxtParser(NpcElementalTags)
    If NpcHpInfo <> "" Then
        Fields(2) = "<" & NpcHpInfo & ">" & extraInfo
    Else
        Fields(2) = extraInfo
    End If
    If bytHeader = 1621 Then
        Fields(3) = "[" & JsonLanguage.Item("MENSAJE_ESTADO_MASCOTA") & " " & Fields(3) & "]"
    End If
    Exit Function
NpcInTileToTxtParser_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.NpcInTileToTxtParser", Erl)
    Resume Next
End Function

Public Function SkillsNamesToTxtParser(ByRef Fields() As String)
On Error GoTo SkillsNamesToTxtParser_Err

    Dim skillID As Integer
    skillID = CInt(Fields(0))
    
    Select Case skillID
        Case 1:  Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_MAGIA"))
        Case 2:  Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_ROBAR"))
        Case 3:  Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_TACTICAS"))
        Case 4:  Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_ARMAS"))
        Case 5:  Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_MEDITAR"))
        Case 6:  Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_APUÑALAR"))
        Case 7:  Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_OCULTARSE"))
        Case 8:  Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_SUPERVIVENCIA"))
        Case 9:  Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_COMERCIAR"))
        Case 10: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_DEFENSA"))
        Case 11: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_LIDERAZGO"))
        Case 12: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_PROYECTILES"))
        Case 13: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_WRESTLING"))
        Case 14: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_NAVEGACION"))
        Case 15: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_EQUITACION"))
        Case 16: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_RESISTENCIA"))
        Case 17: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_TALAR"))
        Case 18: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_PESCAR"))
        Case 19: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_MINERIA"))
        Case 20: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_HERRERIA"))
        Case 21: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_CARPINTERIA"))
        Case 22: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_ALQUIMIA"))
        Case 23: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_SASTRERIA"))
        Case 24: Fields(0) = CStr(JsonLanguage.Item("MENSAJE_SKILL_DOMAR"))
    End Select
        
    Exit Function
SkillsNamesToTxtParser_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.SkillsNamesToTxtParser", Erl)
    Resume Next
End Function

Public Function BuildSkillUpText(ByVal chat As String) As String
    On Error GoTo BuildSkillUpText_Err
    Dim skillText  As String
    Dim skillIndex As Integer
    BuildSkillUpText = chat
    If Left$(chat, Len(SKILL_UP_TEXT_PREFIX)) <> SKILL_UP_TEXT_PREFIX Then Exit Function
    skillText = mid$(chat, Len(SKILL_UP_TEXT_PREFIX) + 1)
    If Not IsNumeric(skillText) Then Exit Function
    skillIndex = CInt(skillText)
    If skillIndex < 1 Or skillIndex > NUMSKILLS Then Exit Function
    BuildSkillUpText = "+1 " & SkillsNames(skillIndex)
    Exit Function
BuildSkillUpText_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.BuildSkillUpText", Erl)
End Function

Public Function ClassesToTxtParser(ByRef Fields() As String)
    On Error GoTo ClassesToTxtParser_Err
    Dim ClassNumber As Integer
    ClassNumber = CInt(Fields(0))
    Select Case ClassNumber
        Case e_Class.Mage
            Fields(0) = CStr(JsonLanguage.Item("MENSAJE_CLASE_MAGO"))
        Case e_Class.Cleric
            Fields(0) = CStr(JsonLanguage.Item("MENSAJE_CLASE_CLERIGO"))
        Case e_Class.Warrior
            Fields(0) = CStr(JsonLanguage.Item("MENSAJE_CLASE_GUERRERO"))
        Case e_Class.Assasin
            Fields(0) = CStr(JsonLanguage.Item("MENSAJE_CLASE_ASESINO"))
        Case e_Class.Bard
            Fields(0) = CStr(JsonLanguage.Item("MENSAJE_CLASE_BARDO"))
        Case e_Class.Druid
            Fields(0) = CStr(JsonLanguage.Item("MENSAJE_CLASE_DRUIDA"))
        Case e_Class.paladin
            Fields(0) = CStr(JsonLanguage.Item("MENSAJE_CLASE_PALADIN"))
        Case e_Class.Hunter
            Fields(0) = CStr(JsonLanguage.Item("MENSAJE_CLASE_CAZADOR"))
        Case e_Class.Worker
            Fields(0) = CStr(JsonLanguage.Item("MENSAJE_CLASE_TRABAJADOR"))
        Case e_Class.Pirat
            Fields(0) = CStr(JsonLanguage.Item("MENSAJE_CLASE_PIRATA"))
        Case e_Class.Thief
            Fields(0) = CStr(JsonLanguage.Item("MENSAJE_CLASE_LADRON"))
        Case e_Class.Bandit
            Fields(0) = CStr(JsonLanguage.Item("MENSAJE_CLASE_BANDIDO"))
        Case Else
            Fields(0) = CStr(JsonLanguage.Item("MENSAJE_CODIGO_INVALIDO"))
    End Select
    Exit Function
ClassesToTxtParser_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.ClassesToTxtParser", Erl)
    Resume Next
End Function

Public Function QuestsIndexToTxtParser(ByRef Fields() As String)
On Error GoTo QuestsIndexToTxtParser_Err
    Fields(0) = QuestList(Fields(0)).nombre
    Exit Function
QuestsIndexToTxtParser_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.QuestsIndexToTxtParser", Erl)
    Resume Next
End Function

Public Function RaceToTxtParser(ByRef Fields() As String)
    On Error GoTo RaceToTxtParser_Err
    Dim RaceNumber As Integer
    Dim FinalStr   As String
    If IsNumeric(Fields(0)) Then
        RaceNumber = CInt(Fields(0))
    Else
        RaceNumber = CInt(Fields(1))
    End If
    Select Case RaceNumber
        Case e_Race.Human
            FinalStr = CStr(JsonLanguage.Item("MENSAJE_RAZA_HUMANO"))
        Case e_Race.Elf
            FinalStr = CStr(JsonLanguage.Item("MENSAJE_RAZA_ELFO"))
        Case e_Race.DrowElf
            FinalStr = CStr(JsonLanguage.Item("MENSAJE_RAZA_ELFO_OSCURO"))
        Case e_Race.Gnome
            FinalStr = CStr(JsonLanguage.Item("MENSAJE_RAZA_GNOMO"))
        Case e_Race.Dwarf
            FinalStr = CStr(JsonLanguage.Item("MENSAJE_RAZA_ENANO"))
        Case e_Race.Orc
            FinalStr = CStr(JsonLanguage.Item("MENSAJE_RAZA_ORCO"))
        Case Else
            FinalStr = CStr(JsonLanguage.Item("MENSAJE_CODIGO_INVALIDO"))
    End Select
    If IsNumeric(Fields(0)) Then
        Fields(0) = FinalStr
    Else
        Fields(1) = FinalStr
    End If
    Exit Function
RaceToTxtParser_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.RaceToTxtParser", Erl)
    Resume Next
End Function

Public Function ObjIndexToLocalizedName(ByRef Fields() As String, ByVal ArrIndex)
    On Error GoTo ObjIndexToLocalizedName_Err
    Dim TmpObjIndex As Integer
    Dim ObjName As String
    TmpObjIndex = Fields(ArrIndex)
    ObjName = ObjData(TmpObjIndex).Name
    Fields(ArrIndex) = ObjName
    Exit Function
ObjIndexToLocalizedName_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.ObjIndexToLocalizedName", Erl)
    Resume Next
End Function

Public Function NpcIndexToLocalizedName(ByRef Fields() As String, ByVal ArrIndex)
    On Error GoTo NpcIndexToLocalizedName_Err
    Dim TmpNpcIndex As Integer
    Dim NpcName As String
    TmpNpcIndex = Fields(ArrIndex)
    NpcName = NpcData(TmpNpcIndex).Name
    Fields(ArrIndex) = NpcName
    Exit Function
NpcIndexToLocalizedName_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.NpcIndexToLocalizedName", Erl)
    Resume Next
End Function


Public Function GetQuestDescForUI(ByVal questIndex As Integer) As String
    If questIndex < LBound(QuestList) Or questIndex > UBound(QuestList) Then Exit Function

    GetQuestDescForUI = QuestList(questIndex).desc
End Function


Public Sub StopQuestDescAudio()
    Call ao20audio.StopAllWavsMatchingLabel(QUEST_DESC_AUDIO_LABEL)
End Sub

'------------------------------------------------------------------------------
' ResolveLocalizedAudioId
'
' Resolves a quest audio identifier to a localized version when available.
'
' BEHAVIOR:
' - If `baseName` is already prefixed (e.g. "en_xxx", "es_xxx"), it is returned as-is.
' - Otherwise, attempts to resolve a localized file using GetLocalizedFilename:
'       baseName + ".ogg" ? localized file (e.g. "en_baseName.ogg")
' - If a localized file exists, returns the id WITHOUT extension.
' - If no localized version is found, falls back to the original baseName.
'
' NOTES:
' - This function does NOT verify file existence directly; it relies on
'   GetLocalizedFilename.
' - Returned value is suitable for PlayWav (no extension, may include prefix).
'
' DESIGN:
' - Localization is handled at the call site (quest audio), not inside PlayWav.
' - Prevents double-prefixing (e.g. "en_en_xxx").
'------------------------------------------------------------------------------
Private Function ResolveLocalizedAudioId(ByVal baseName As String) As String
    Dim localizedFileName As String

    ResolveLocalizedAudioId = ""

    If LenB(baseName) = 0 Then Exit Function

    ' If already prefixed (e.g. "en_", "es_"), do nothing
    If InStr(1, baseName, "_") = 3 Then
        ResolveLocalizedAudioId = baseName
        Exit Function
    End If

    ' Try to resolve localized filename
    If language = Spanish Then
        ResolveLocalizedAudioId = baseName
        Exit Function
    End If
    
    localizedFileName = GetLocalizedFilename(language, baseName & ".ogg")

    If LenB(localizedFileName) > 0 Then
        If LCase$(Right$(localizedFileName, 4)) = ".ogg" Then
            ResolveLocalizedAudioId = Left$(localizedFileName, Len(localizedFileName) - 4)
            Exit Function
        End If
    End If

    ' Fallback to original
    ResolveLocalizedAudioId = baseName
End Function

'------------------------------------------------------------------------------
' PlayQuestDescAudio
'
' Plays the voiceover audio for a quest description.
'
' BEHAVIOR:
' - Stops any currently playing quest description audio (same label).
' - Reads DescAudio from QuestList.
' - Resolves localized version of the audio id (if applicable).
' - Plays the sound using PlayWav with QUEST_DESC_AUDIO_LABEL.
'
' NOTES:
' - DescAudio may be either:
'     * already localized (e.g. "en_123") ? used as-is
'     * base id (e.g. "quest_intro") ? localized here
'
' - Audio is grouped using QUEST_DESC_AUDIO_LABEL so it can be stopped/replaced.
'
' DESIGN:
' - Localization is explicitly handled here to keep PlayWav generic and predictable.
'------------------------------------------------------------------------------
Public Sub PlayQuestDescAudio(ByVal questIndex As Integer)
    Dim audioFile As String
    
    If SndDescNpcsQuestEnabled = 0 Then Exit Sub

    If questIndex < LBound(QuestList) Or questIndex > UBound(QuestList) Then Exit Sub

    Call StopQuestDescAudio

    audioFile = Trim$(QuestList(questIndex).DescAudio)
    If LenB(audioFile) = 0 Then Exit Sub

    audioFile = ResolveLocalizedAudioId(audioFile)

    Call ao20audio.PlayWav(audioFile, False, 0, 0, QUEST_DESC_AUDIO_LABEL)
End Sub

'------------------------------------------------------------------------------
' PlayQuestFinalDescAudio
'
' Plays the voiceover audio for a quest final/completion description.
'
' BEHAVIOR:
' - Stops any currently playing quest description audio (same label).
' - Reads DescFinalAudio from QuestList.
' - Resolves localized version of the audio id (if applicable).
' - Plays the sound using PlayWav with QUEST_DESC_AUDIO_LABEL.
'
' NOTES:
' - Same localization rules as PlayQuestDescAudio apply.
' - Shares label with quest description audio to ensure only one voiceover plays.
'
' DESIGN:
' - Keeps localization logic at the call site rather than inside PlayWav.
'------------------------------------------------------------------------------
Public Sub PlayQuestFinalDescAudio(ByVal questIndex As Integer)
    Dim audioFile As String
    
    If SndDescNpcsQuestEnabled = 0 Then Exit Sub

    If questIndex < LBound(QuestList) Or questIndex > UBound(QuestList) Then Exit Sub

    Call StopQuestDescAudio

    audioFile = Trim$(QuestList(questIndex).DescFinalAudio)
    If LenB(audioFile) = 0 Then Exit Sub

    audioFile = ResolveLocalizedAudioId(audioFile)

    Call ao20audio.PlayWav(audioFile, False, 0, 0, QUEST_DESC_AUDIO_LABEL)
End Sub

' ============================================================================
' Marcar un punto (plan 2026-11-07-radar-v2, E6)
' ============================================================================

' Que combinacion de clic marca un punto segun la opcion del jugador. El GM conserva el clic derecho
' para el teleport, asi que la opcion 3 no aplica a un GM.
Public Function IsMinimapPingClick(ByVal Button As Integer, ByVal Shift As Integer) As Boolean
    Select Case RadarPingButton
        Case 1: IsMinimapPingClick = (Button = vbLeftButton And (Shift And vbShiftMask) <> 0)
        Case 2: IsMinimapPingClick = (Button = vbLeftButton And (Shift And vbCtrlMask) <> 0)
        Case 3: IsMinimapPingClick = (Button = vbRightButton And Not IsLocalUserGmForRadar())
    End Select
End Function

Private Function IsLocalUserGmForRadar() As Boolean
    On Error GoTo IsLocalUserGmForRadar_Err
    If UserCharIndex > 0 Then IsLocalUserGmForRadar = (charlist(UserCharIndex).priv > 0)
    Exit Function
IsLocalUserGmForRadar_Err:
    IsLocalUserGmForRadar = False
End Function

' Marca propia: se ve al instante y se manda al server (que se la pasa a la party del mismo mapa).
Public Sub RequestMinimapPing(ByVal tileX As Single, ByVal tileY As Single)
    On Error GoTo RequestMinimapPing_Err
    Dim nowTick As Long
    nowTick = GetTickCountRaw()
    If LastOwnPingTick <> 0 Then
        If TicksElapsed(LastOwnPingTick, nowTick) < MINIMAP_PING_COOLDOWN_MS Then Exit Sub
    End If
    LastOwnPingTick = nowTick
    If LastOwnPingTick = 0 Then LastOwnPingTick = 1
    If tileX < 1 Then tileX = 1
    If tileX > 100 Then tileX = 100
    If tileY < 1 Then tileY = 1
    If tileY > 100 Then tileY = 100
    Call AddMinimapPing(CByte(tileX), CByte(tileY))
    Call WriteMinimapPing(CByte(tileX), CByte(tileY))
    Exit Sub
RequestMinimapPing_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.RequestMinimapPing", Erl)
End Sub

Public Sub AddMinimapPing(ByVal x As Byte, ByVal y As Byte)
    Dim i As Long
    Dim slot As Long
    Dim oldest As Double
    Dim age As Double
    Dim nowTick As Long
    nowTick = GetTickCountRaw()
    slot = 1
    oldest = -1
    For i = 1 To MINIMAP_PING_SLOTS
        If MinimapPings(i).startTick = 0 Then
            slot = i
            Exit For
        End If
        age = TicksElapsed(MinimapPings(i).startTick, nowTick)
        If age > oldest Then
            oldest = age
            slot = i
        End If
    Next i
    MinimapPings(slot).x = x
    MinimapPings(slot).y = y
    MinimapPings(slot).startTick = nowTick
    If MinimapPings(slot).startTick = 0 Then MinimapPings(slot).startTick = 1
    MinimapRadarDirty = True
End Sub

' True cuando hay que redibujar el minimapa clasico por las marcas: cada 200 ms mientras alguna late (cambia
' de tamano) y una vez mas cuando vence, para borrarla. No redibuja en cada frame.
Public Function MinimapPingsNeedRedraw() As Boolean
    Dim i As Long
    Dim nowTick As Long
    Dim anyAlive As Boolean
    Dim phase As Long
    nowTick = GetTickCountRaw()
    For i = 1 To MINIMAP_PING_SLOTS
        If MinimapPings(i).startTick <> 0 Then
            If TicksElapsed(MinimapPings(i).startTick, nowTick) < MINIMAP_PING_MS Then
                anyAlive = True
            Else
                MinimapPings(i).startTick = 0
                MinimapPingsNeedRedraw = True
            End If
        End If
    Next i
    If Not anyAlive Then Exit Function
    phase = CLng(Int((nowTick And &H7FFFFFFF) / 200#))
    If phase <> LastPingPhase Then
        LastPingPhase = phase
        MinimapPingsNeedRedraw = True
    End If
End Function

' Al cambiar de mapa las marcas del mapa anterior ya no valen.
Public Sub ClearMinimapPings()
    Dim i As Long
    For i = 1 To MINIMAP_PING_SLOTS
        MinimapPings(i).startTick = 0
    Next i
End Sub

' Lado del cuadrado de la marca: late entre 5, 7 y 9 px. 0 si no hay marca en ese slot.
Public Function MinimapPingSize(ByVal slot As Long, ByRef x As Byte, ByRef y As Byte) As Long
    If slot < 1 Or slot > MINIMAP_PING_SLOTS Then Exit Function
    If MinimapPings(slot).startTick = 0 Then Exit Function
    Dim age As Double
    age = TicksElapsed(MinimapPings(slot).startTick, GetTickCountRaw())
    If age >= MINIMAP_PING_MS Then Exit Function
    x = MinimapPings(slot).x
    y = MinimapPings(slot).y
    MinimapPingSize = 5 + 2 * (CLng(Int(age / 200)) Mod 3)
End Function

Public Function MinimapPingSlots() As Long
    MinimapPingSlots = MINIMAP_PING_SLOTS
End Function

' Marca en el minimapa clasico: cuadrado hueco amarillo con borde negro.
Private Sub DrawMinimapPingsGdi()
    On Error GoTo DrawMinimapPingsGdi_Err
    Dim hdc As Long
    hdc = frmMain.MiniMap.hdc
    Dim i As Long, side As Long
    Dim px As Byte, py As Byte
    Dim rPx As Single, rPy As Single
    Dim ox As Long, oy As Long
    Dim d As Long
    For i = 1 To MINIMAP_PING_SLOTS
        side = MinimapPingSize(i, px, py)
        If side > 0 Then
            rPx = px
            rPy = py
            Call ConvertToMinimapPosition(rPx, rPy, CSng(side), CSng(side))
            ox = CLng(rPx)
            oy = CLng(rPy)
            For d = 0 To side - 1
                Call SetPixel(hdc, ox + d, oy, RGB(255, 255, 0))
                Call SetPixel(hdc, ox + d, oy + side - 1, RGB(255, 255, 0))
                Call SetPixel(hdc, ox, oy + d, RGB(255, 255, 0))
                Call SetPixel(hdc, ox + side - 1, oy + d, RGB(255, 255, 0))
                If d > 0 And d < side - 1 Then
                    Call SetPixel(hdc, ox + d, oy + 1, RGB(0, 0, 0))
                    Call SetPixel(hdc, ox + d, oy + side - 2, RGB(0, 0, 0))
                    Call SetPixel(hdc, ox + 1, oy + d, RGB(0, 0, 0))
                    Call SetPixel(hdc, ox + side - 2, oy + d, RGB(0, 0, 0))
                End If
            Next d
        End If
    Next i
    Exit Sub
DrawMinimapPingsGdi_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.DrawMinimapPingsGdi", Erl)
End Sub

Public Function ParseIntegerOrDefault(ByVal textValue As String, ByVal defaultValue As Integer) As Integer
    On Error GoTo ParseIntegerOrDefault_Err

    If Not IsNumeric(textValue) Then
        ParseIntegerOrDefault = defaultValue
        Exit Function
    End If

    ParseIntegerOrDefault = CInt(textValue)

    Exit Function

ParseIntegerOrDefault_Err:
    ParseIntegerOrDefault = defaultValue
End Function
