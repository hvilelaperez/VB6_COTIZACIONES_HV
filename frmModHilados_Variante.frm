VERSION 5.00
Begin VB.Form frmModHilados_Variante 
   Caption         =   "Modificación de Hilado"
   ClientHeight    =   2670
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5595
   LinkTopic       =   "Form1"
   ScaleHeight     =   2670
   ScaleWidth      =   5595
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   5505
      Begin VB.TextBox txtNum_Secuencia 
         Enabled         =   0   'False
         Height          =   315
         Left            =   3990
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   240
         Width           =   1245
      End
      Begin VB.TextBox txtCodigo 
         Height          =   315
         Left            =   1140
         TabIndex        =   0
         Top             =   240
         Width           =   1245
      End
      Begin VB.TextBox TxtDescripcion 
         Height          =   315
         Left            =   1140
         TabIndex        =   5
         Top             =   690
         Width           =   4065
      End
      Begin VB.TextBox txtPrecioReal 
         Height          =   345
         Left            =   1170
         TabIndex        =   1
         Top             =   1170
         Width           =   1245
      End
      Begin VB.Label Label3 
         Caption         =   "Secuencia"
         Height          =   255
         Left            =   3060
         TabIndex        =   10
         Top             =   270
         Width           =   885
      End
      Begin VB.Label Label1 
         Caption         =   "Descripción:"
         Height          =   255
         Left            =   180
         TabIndex        =   8
         Top             =   720
         Width           =   1065
      End
      Begin VB.Label Label2 
         Caption         =   "Código:"
         Height          =   255
         Left            =   210
         TabIndex        =   7
         Top             =   270
         Width           =   885
      End
      Begin VB.Label Label4 
         Caption         =   "Precio Real:"
         Height          =   285
         Left            =   210
         TabIndex        =   6
         Top             =   1230
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      Height          =   435
      Left            =   1140
      TabIndex        =   2
      Top             =   2040
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   405
      Left            =   2880
      TabIndex        =   3
      Top             =   2040
      Width           =   1335
   End
End
Attribute VB_Name = "frmModHilados_Variante"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vNumCotizacion As Long
Public vCod_Variante As String
Public vCod_Estpro As String
Public vCod_Version As String
Public vCodTela As String
Public vCod_Comb As String
Public vmarPrecioReal As Double
Public vmarNum_Secuencia As String
Public vmarcod_hilado As String
Public vmarDes_Hilado As String


Private Sub cmdAceptar_Click()
If VALIDACAMPOS = False Then Exit Sub
Dim RsUp As New ADODB.Recordset
    RsUp.ActiveConnection = cCONNECT
    RsUp.CursorType = adOpenStatic
    RsUp.CursorLocation = adUseClient
    RsUp.LockType = adLockReadOnly
    
    RsUp.Open "EXEC UP_ACT_COTIZACION_HILADOS_VARIANTE '" & vNumCotizacion & "','" & vCod_Variante & "','" & vCodTela & "','" & vCod_Comb & "','" & txtNum_Secuencia & "','" & Txtcodigo & "','" & txtPrecioReal & "','" & vusu & "'"
    Set RsUp = Nothing
    cmdCancelar_Click
    
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Txtcodigo.Text = vmarcod_hilado
    TxtDescripcion.Text = vmarDes_Hilado
    txtPrecioReal.Text = vmarPrecioReal
    txtNum_Secuencia = vmarNum_Secuencia
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Busca_Hilado
    End If
    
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



Sub Busca_Hilado()
Dim Rs_busca As New ADODB.Recordset
On Error GoTo Busca_FuncionErr
B_sql = "SELECT * FROM IT_Hilado " & _
"WHERE cod_hiltel like '%" & Txtcodigo.Text & "%'"
Rs_busca.ActiveConnection = cCONNECT
Rs_busca.CursorType = adOpenStatic
Rs_busca.Open B_sql
If Not Rs_busca.EOF Then
    TxtDescripcion.Text = Rs_busca!des_hiltel
    txtPrecioReal.Text = Rs_busca!rep_predolar
End If
Rs_busca.Close
Set Rs_busca = Nothing
Exit Sub
Busca_FuncionErr:
    Set Rs_busca = Nothing
    MsgBox Err.Description, vbCritical
End Sub

