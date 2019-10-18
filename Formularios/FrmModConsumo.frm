VERSION 5.00
Begin VB.Form FrmModConsumo 
   Caption         =   "Modificar Consumo"
   ClientHeight    =   1425
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3420
   LinkTopic       =   "Form1"
   ScaleHeight     =   1425
   ScaleWidth      =   3420
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   400
      Left            =   1800
      TabIndex        =   4
      Top             =   960
      Width           =   1095
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      Height          =   400
      Left            =   360
      TabIndex        =   3
      Top             =   960
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Height          =   800
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   3345
      Begin VB.TextBox txtConsumo 
         Height          =   345
         Left            =   2040
         TabIndex        =   1
         Top             =   260
         Width           =   1245
      End
      Begin VB.Label Label4 
         Caption         =   "Can. Cons. Uni. Cot."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   1815
      End
   End
End
Attribute VB_Name = "FrmModConsumo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public iCOTIZACION As Integer
Public sCod_EstPro As String
Public sCod_Version As String
Public sCod_CompEst As String
Dim strSQL As String

Private Sub cmdAceptar_Click()

Dim RsUp As New ADODB.Recordset
    If Trim(txtConsumo) = "" Then
        txtConsumo = 0
    End If
    RsUp.ActiveConnection = cCONNECT
    RsUp.CursorType = adOpenStatic
    RsUp.CursorLocation = adUseClient
    RsUp.LockType = adLockReadOnly
    
    RsUp.Open "EXEC UP_ACTUALIZA_CONSUMO '" & sCod_EstPro & "','" & sCod_Version & "','" & sCod_CompEst & "'," & CDbl(txtConsumo) & ", " & CStr(iCOTIZACION)
    
    cmdCancelar_Click
    Set RsUp = Nothing
End Sub

Private Sub cmdCancelar_Click()
Unload Me
End Sub

Private Sub txtConsumo_GotFocus()
SelectionText txtConsumo
End Sub

Private Sub txtConsumo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cmdAceptar.SetFocus
End If
End Sub
