VERSION 5.00
Begin VB.Form frmModAvios_Variante 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mantenimiento de Avios"
   ClientHeight    =   2505
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5505
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2505
   ScaleWidth      =   5505
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2175
      Left            =   0
      TabIndex        =   2
      Top             =   -90
      Width           =   5505
      Begin VB.TextBox txtestpro 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3450
         TabIndex        =   10
         Top             =   240
         Width           =   1845
      End
      Begin VB.TextBox Txtcodigo 
         Enabled         =   0   'False
         Height          =   315
         Index           =   0
         Left            =   1230
         TabIndex        =   5
         Top             =   240
         Width           =   1245
      End
      Begin VB.TextBox TxtDescripcion 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1230
         TabIndex        =   4
         Top             =   600
         Width           =   4065
      End
      Begin VB.TextBox txtPrecioReal 
         BackColor       =   &H00E0E0E0&
         Height          =   345
         Left            =   1230
         TabIndex        =   0
         Top             =   960
         Width           =   1245
      End
      Begin VB.Frame fraKilos 
         Height          =   1125
         Left            =   2610
         TabIndex        =   11
         Top             =   885
         Width           =   2685
         Begin VB.TextBox txtRea_Prendas_Kilo 
            Alignment       =   1  'Right Justify
            Height          =   345
            Left            =   1155
            TabIndex        =   14
            Top             =   615
            Width           =   1245
         End
         Begin VB.TextBox txtRea_PreDolar_Kilo 
            Alignment       =   1  'Right Justify
            Height          =   345
            Left            =   1155
            TabIndex        =   12
            Top             =   240
            Width           =   1245
         End
         Begin VB.Label Label5 
            Caption         =   "Prendas por Kilo"
            Height          =   510
            Left            =   195
            TabIndex        =   15
            Top             =   585
            Width           =   975
         End
         Begin VB.Label Label3 
            Caption         =   "Precio Kilo"
            Height          =   285
            Left            =   195
            TabIndex        =   13
            Top             =   300
            Width           =   975
         End
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "ESTILO"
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
         Index           =   1
         Left            =   2775
         TabIndex        =   9
         Top             =   315
         Width           =   555
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "DESCRIPCION"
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
         Left            =   150
         TabIndex        =   8
         Top             =   660
         Width           =   1050
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "CODIGO"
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
         Index           =   0
         Left            =   150
         TabIndex        =   7
         Top             =   300
         Width           =   615
      End
      Begin VB.Label Label4 
         Caption         =   "PRECIO REAL POR PRENDA"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   150
         TabIndex        =   6
         Top             =   960
         Width           =   1065
      End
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
      Height          =   405
      Left            =   3000
      TabIndex        =   1
      Top             =   2100
      Width           =   1245
   End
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
      Height          =   405
      Left            =   4260
      TabIndex        =   3
      Top             =   2100
      Width           =   1245
   End
End
Attribute VB_Name = "frmModAvios_Variante"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vTipoAvios As String
Public vmarCodigo, vmarDescripcion As String
Public vmarPrecioReal As Double
Public vmarCodEstPro As String
Public sVersion  As String
Public vNumCotizacion As Integer
Public scod_variante As String


Private Sub cmdAceptar_Click()
If VALIDACAMPOS = False Then Exit Sub
Dim RsUp As New ADODB.Recordset
    RsUp.ActiveConnection = cCONNECT
    RsUp.CursorType = adOpenStatic
    RsUp.CursorLocation = adUseClient
    RsUp.LockType = adLockReadOnly
    If vTipoAvios = "E" Then
        RsUp.Open "EXEC UP_ACT_COTIZACION_VARIANTE_AVIOS " & vNumCotizacion & ",'" & scod_variante & "','" & vmarCodigo & "'," & txtPrecioReal.Text & ",'" & txtRea_PreDolar_Kilo.Text & "','" & txtRea_Prendas_Kilo.Text & "'"
    Else
        RsUp.Open "EXEC UP_ACT_COTIZACION_VARIANTE_AVIOS_GENERICOS " & vNumCotizacion & ",'" & scod_variante & "','" & vmarCodigo & "'," & txtPrecioReal.Text & "" & ",'" & vmarCodEstPro & "','" & sVersion & "'"
    End If
    Set RsUp = Nothing
    cmdCancelar_Click
    
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    TxtDescripcion.Text = vmarDescripcion
    Txtcodigo(0).Text = vmarCodigo
    txtPrecioReal.Text = vmarPrecioReal
    txtestpro.Text = vmarCodEstPro
'    txtPrecioReal.SetFocus
End Sub

Private Sub txtPrecioReal_KeyPress(KeyAscii As Integer)
    Call SoloNumeros(txtPrecioReal, KeyAscii, True, 5, 6)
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

Private Sub txtRea_PreDolar_Kilo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Val(txtRea_Prendas_Kilo.Text) > 0 Then
            txtPrecioReal.Text = Round(txtRea_PreDolar_Kilo / txtRea_Prendas_Kilo, 5)
            
        End If
        txtRea_Prendas_Kilo.SetFocus
    End If
End Sub

Private Sub txtRea_Prendas_Kilo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Val(txtRea_Prendas_Kilo.Text) > 0 Then
            txtPrecioReal.Text = Round(txtRea_PreDolar_Kilo / txtRea_Prendas_Kilo, 5)
            
        End If
        cmdAceptar.SetFocus
    End If
End Sub
