VERSION 5.00
Begin VB.Form frmModProcesos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mantenimiento del proceso:"
   ClientHeight    =   3615
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5835
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3615
   ScaleWidth      =   5835
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   405
      Left            =   2910
      TabIndex        =   10
      Top             =   3030
      Width           =   1335
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      Height          =   435
      Left            =   1230
      TabIndex        =   9
      Top             =   3030
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Height          =   2715
      Left            =   150
      TabIndex        =   0
      Top             =   150
      Width           =   5505
      Begin VB.ComboBox CboCosteo 
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   2130
         Width           =   1455
      End
      Begin VB.TextBox txtPrecioReal 
         Height          =   345
         Left            =   1320
         TabIndex        =   8
         Top             =   1650
         Width           =   1245
      End
      Begin VB.TextBox txtMerma 
         Height          =   345
         Left            =   1320
         TabIndex        =   7
         Top             =   1170
         Width           =   1275
      End
      Begin VB.TextBox TxtDescripcion 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1320
         TabIndex        =   4
         Top             =   690
         Width           =   3945
      End
      Begin VB.TextBox txtCodigo 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1320
         TabIndex        =   3
         Top             =   240
         Width           =   1245
      End
      Begin VB.Label Label5 
         Caption         =   "Costeo (K/M) :"
         Height          =   255
         Left            =   240
         TabIndex        =   12
         Top             =   2160
         Width           =   1095
      End
      Begin VB.Label Label4 
         Caption         =   "Precio Real:"
         Height          =   285
         Left            =   240
         TabIndex        =   6
         Top             =   1710
         Width           =   975
      End
      Begin VB.Label Label3 
         Caption         =   "% Merma:"
         Height          =   225
         Left            =   240
         TabIndex        =   5
         Top             =   1230
         Width           =   825
      End
      Begin VB.Label Label2 
         Caption         =   "Código:"
         Height          =   255
         Left            =   210
         TabIndex        =   2
         Top             =   270
         Width           =   885
      End
      Begin VB.Label Label1 
         Caption         =   "Descripción:"
         Height          =   255
         Left            =   180
         TabIndex        =   1
         Top             =   720
         Width           =   1065
      End
   End
End
Attribute VB_Name = "frmModProcesos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vmarCod_Proceso As String
Public vmarDes_proceso As String
Public vmarCod_Tela As String
Public vTip_precio As String
Public vmarMerma, vmarPrecioReal As Double
Public vNumCotizacion As Integer


Private Sub CmdAceptar_Click()
If VALIDACAMPOS = False Then Exit Sub
Dim RsUp As New ADODB.Recordset
    RsUp.ActiveConnection = cCONNECT
    RsUp.CursorType = adOpenStatic
    RsUp.CursorLocation = adUseClient
    RsUp.LockType = adLockReadOnly
    
    RsUp.Open "EXEC UP_ACT_COT_PROCESOSTEX " & vNumCotizacion & ",'" & vmarCod_Tela & "','" & vmarCod_Proceso & "'," & txtMerma.Text & "," & txtPrecioReal.Text & ",'" & Trim(Right(CboCosteo.Text, 2)) & "'"
    Set RsUp = Nothing
    CmdCancelar_Click
    
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    txtCodigo.Text = vmarCod_Proceso
    TxtDescripcion.Text = vmarDes_proceso
    txtMerma.Text = vmarMerma
    txtPrecioReal.Text = vmarPrecioReal
    
    CboCosteo.AddItem "Kilos                                K", 0
    CboCosteo.AddItem "Metros                               M", 1
    
    Call BuscaCombo(Me.vTip_precio, 2, CboCosteo)
End Sub

Private Sub txtMerma_KeyPress(KeyAscii As Integer)
    Call SoloNumeros(txtMerma, KeyAscii, True, 4, 3)
End Sub

Private Sub txtPrecioReal_KeyPress(KeyAscii As Integer)
    Call SoloNumeros(txtPrecioReal, KeyAscii, True, 4, 6)
End Sub

Function VALIDACAMPOS() As Boolean
VALIDACAMPOS = True
    If txtPrecioReal.Text = "" Then
        MsgBox "Ingrese el Precio Real", vbCritical, Me.Caption
        VALIDACAMPOS = False
        txtPrecioReal.SetFocus
        Exit Function
    End If

    If txtMerma.Text = "" Then
        MsgBox "Ingrese el % de Merma", vbCritical, Me.Caption
        VALIDACAMPOS = False
        txtMerma.SetFocus
        Exit Function
    End If

    If Trim(Right(CboCosteo.Text, 2)) = "" Then
        MsgBox "El costeo no puede estar vacío. Sirvase verificar", vbInformation, Me.Caption
        CboCosteo.SetFocus
        VALIDACAMPOS = False
        Exit Function
    End If

End Function

