VERSION 5.00
Begin VB.Form frmModHilados 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mantenimiento de Hilados"
   ClientHeight    =   2895
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5655
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2895
   ScaleWidth      =   5655
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   405
      Left            =   2760
      TabIndex        =   8
      Top             =   2250
      Width           =   1335
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      Height          =   435
      Left            =   1020
      TabIndex        =   7
      Top             =   2250
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   60
      TabIndex        =   0
      Top             =   90
      Width           =   5505
      Begin VB.TextBox txtPrecioReal 
         Height          =   345
         Left            =   1170
         TabIndex        =   3
         Top             =   1170
         Width           =   1245
      End
      Begin VB.TextBox TxtDescripcion 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1140
         TabIndex        =   2
         Top             =   690
         Width           =   4065
      End
      Begin VB.TextBox txtCodigo 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1140
         TabIndex        =   1
         Top             =   240
         Width           =   1245
      End
      Begin VB.Label Label4 
         Caption         =   "Precio Real:"
         Height          =   285
         Left            =   210
         TabIndex        =   6
         Top             =   1230
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   "Código:"
         Height          =   255
         Left            =   210
         TabIndex        =   5
         Top             =   270
         Width           =   885
      End
      Begin VB.Label Label1 
         Caption         =   "Descripción:"
         Height          =   255
         Left            =   180
         TabIndex        =   4
         Top             =   720
         Width           =   1065
      End
   End
End
Attribute VB_Name = "frmModHilados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vmarCod_Hilado, vmarDes_Hilado As String
Public vmarPrecioReal As Double
Public vNumCotizacion As Integer

Public sEstilo As String
Public sVersion As String


Private Sub cmdAceptar_Click()

On Error GoTo errGrabar

If VALIDACAMPOS = False Then Exit Sub
Dim RsUp As New ADODB.Recordset
    RsUp.ActiveConnection = cCONNECT
    RsUp.CursorType = adOpenStatic
    RsUp.CursorLocation = adUseClient
    RsUp.LockType = adLockReadOnly

    RsUp.Open "EXEC UP_ACT_COTIZACION_HILADOS " & vNumCotizacion & ",'" & vmarCod_Hilado & "'," & txtPrecioReal.Text & ",'" & vusu & "','" & sEstilo & "','" & sVersion & "'"
    Set RsUp = Nothing
    cmdCancelar_Click
    
  Exit Sub
errGrabar:
    MsgBox Err.Description, vbCritical, "Grabar"
  
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    txtCodigo.Text = vmarCod_Hilado
    TxtDescripcion.Text = vmarDes_Hilado
    txtPrecioReal.Text = vmarPrecioReal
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
End Function

