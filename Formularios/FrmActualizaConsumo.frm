VERSION 5.00
Begin VB.Form FrmActualizaConsumo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Actualizar Consumos"
   ClientHeight    =   1035
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   3015
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1035
   ScaleWidth      =   3015
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1980
      TabIndex        =   3
      Top             =   660
      Width           =   1035
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   930
      TabIndex        =   2
      Top             =   660
      Width           =   1035
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   735
      Left            =   0
      TabIndex        =   1
      Top             =   -90
      Width           =   3015
      Begin VB.TextBox txtcantidad 
         Alignment       =   1  'Right Justify
         Height          =   345
         Left            =   1440
         TabIndex        =   0
         Text            =   "0"
         Top             =   210
         Width           =   1245
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "CANTIDAD"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   360
         TabIndex        =   4
         Top             =   330
         Width           =   810
      End
   End
End
Attribute VB_Name = "FrmActualizaConsumo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vTipoAvios As String
Public vmarCodigo, vmarDescripcion As String
Public sVersion As String
Public sCOD_COMPEST As String
Public sCodEstPro As String
Public sNumCotizacion As Integer
Public sVariante As String
Public sCotizacion As Integer
Public sCod_ITEM As String
Public sCod_COMB As String
Public sCod_RUTA As String
Dim scantidad As Double

'ALTER procedure  [dbo].[UP_ACTUALIZA_VARIANTE_EstilosPropios_Comp]
'@COTIZACION INT,
'@COD_VARIANTE CHAR(3),
'@COD_ESTPRO     COD_ESTPRO,
'@COD_VERSION        COD_VERSION,
'@COD_COMPEST        COD_COMPEST,
'@CAN_CONSUNI    Can_ConsTex

Private Sub cmdAceptar_Click()
Dim RsUp As New ADODB.Recordset
    RsUp.ActiveConnection = cCONNECT
    RsUp.CursorType = adOpenStatic
    RsUp.CursorLocation = adUseClient
        
    If Trim(txtCantidad.Text) = "" Then
        scantidad = 0
    
    Else
        scantidad = txtCantidad.Text
    
    End If
        
        RsUp.Open "EXEC UP_ACTUALIZA_VARIANTE_EstilosPropios_Comp " & sCotizacion & ",'" & sVariante & "','" & sCodEstPro & "'," & sVersion & ",'" & sCOD_COMPEST & "'," & scantidad & ",'" & sCod_ITEM & "','" & sCod_COMB & "','" & sCod_RUTA & "'"

    Set RsUp = Nothing
    cmdCancelar_Click
End Sub

Private Sub cmdCancelar_Click()
 Unload Me
End Sub

Private Sub txtcantidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        cmdAceptar.SetFocus
    End If

End Sub
