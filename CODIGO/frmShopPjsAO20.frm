VERSION 5.00
Begin VB.Form frmShopPjsAO20 
   BackColor       =   &H00404040&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   2325
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4770
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2325
   ScaleWidth      =   4770
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtValor 
      Alignment       =   2  'Center
      BackColor       =   &H80000007&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000B&
      Height          =   300
      Left            =   720
      TabIndex        =   0
      Text            =   "0"
      Top             =   960
      Width           =   3015
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Costo por publicar: 20.000 monedas de oro"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   240
      Left            =   80
      TabIndex        =   4
      Top             =   2040
      Width           =   4605
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "X"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4440
      TabIndex        =   3
      Top             =   120
      Width           =   225
   End
   Begin VB.Label lblPublicar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Publicar personaje"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000B&
      Height          =   495
      Left            =   840
      TabIndex        =   2
      Top             =   1440
      Width           =   2775
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Ingrese el valor a publicar su personaje en ARS(Pesos Argentinos)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000B&
      Height          =   1215
      Left            =   0
      TabIndex        =   1
      Top             =   240
      Width           =   4695
   End
End
Attribute VB_Name = "frmShopPjsAO20"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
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

Private Const MAX_PRICE_SHOP_PJS        As Long = 9999999
Private Const MAX_LENGTH_SHOP_PJS_PRICE As Integer = 7

Private Sub Form_Load()
    Call ModMenuTransparency.MenuTransparency_ApplyToForm(Me.hWnd)
    On Error GoTo Form_Load_Err
    txtValor.MaxLength = MAX_LENGTH_SHOP_PJS_PRICE
    txtValor.Text = ""
    Exit Sub
Form_Load_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmShopPjsAO20.Form_Load", Erl)
End Sub

Private Sub Label2_Click()
    On Error GoTo Label2_Click_Err
    Call cerrarFormulario
    Exit Sub
Label2_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmShopPjsAO20.Label2_Click", Erl)
End Sub

Private Sub lblPublicar_Click()
    On Error GoTo lblPublicar_Click_Err
    Dim PriceValue As Double
    PriceValue = val(txtValor.Text)
    If PriceValue <= 0 Or PriceValue > MAX_PRICE_SHOP_PJS Then
        Call MsgBox(JsonLanguage.Item("MENSAJE_VALOR_PERSONAJE_INVALIDO"), vbCritical, JsonLanguage.Item("MENSAJE_TITULO_ERROR"))
        Exit Sub
    End If
    If MsgBox(JsonLanguage.Item("MENSAJE_PUBLICAR_PERSONAJE") & userName & JsonLanguage.Item("MENSAJE_PUBLICAR_PERSONAJE_VALOR") & CStr(CLng(PriceValue)) & JsonLanguage.Item( _
            "MENSAJE_PUBLICAR_PERSONAJE_COSTO"), vbYesNo + vbQuestion, JsonLanguage.Item("MENSAJE_TITULO_PUBLICAR_PERSONAJE")) = vbYes Then
        Call writePublicarPersonajeMAO(CLng(PriceValue))
        Call cerrarFormulario
    End If
    Exit Sub
lblPublicar_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmShopPjsAO20.lblPublicar_Click", Erl)
End Sub

Private Sub cerrarFormulario()
    On Error GoTo cerrarFormulario_Err
    txtValor.text = ""
    Unload Me
    Exit Sub
cerrarFormulario_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmShopPjsAO20.cerrarFormulario", Erl)
End Sub

Private Sub txtValor_Change()
    On Error GoTo txtValor_Change_Err
    Dim CleanText As String
    CleanText = GetDigitsOnly(txtValor.Text)
    If CleanText <> txtValor.Text Then
        txtValor.Text = CleanText
        txtValor.SelStart = Len(CleanText)
    End If
    Exit Sub
txtValor_Change_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmShopPjsAO20.txtValor_Change", Erl)
End Sub

Private Function GetDigitsOnly(ByVal SourceText As String) As String
    On Error GoTo GetDigitsOnly_Err
    Dim CharIndex   As Long
    Dim CurrentChar As String
    For CharIndex = 1 To Len(SourceText)
        CurrentChar = mid$(SourceText, CharIndex, 1)
        If CurrentChar >= "0" And CurrentChar <= "9" Then
            GetDigitsOnly = GetDigitsOnly & CurrentChar
        End If
    Next CharIndex
    Exit Function
GetDigitsOnly_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmShopPjsAO20.GetDigitsOnly", Erl)
End Function
