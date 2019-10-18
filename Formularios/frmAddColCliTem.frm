VERSION 5.00
Begin VB.Form frmAddColCliTem 
   Caption         =   "Datos"
   ClientHeight    =   1770
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   1770
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   510
      Left            =   2745
      TabIndex        =   6
      Top             =   1185
      Width           =   1395
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      Height          =   510
      Left            =   510
      TabIndex        =   5
      Top             =   1185
      Width           =   1395
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1020
      Left            =   15
      TabIndex        =   0
      Top             =   30
      Width           =   4620
      Begin VB.TextBox txtDes_Color 
         Height          =   285
         Left            =   1575
         MaxLength       =   50
         TabIndex        =   4
         Top             =   600
         Width           =   2895
      End
      Begin VB.TextBox txtCod_Color 
         Height          =   285
         Left            =   1575
         MaxLength       =   6
         TabIndex        =   2
         Top             =   255
         Width           =   1185
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Color Cliente"
         Height          =   195
         Left            =   180
         TabIndex        =   3
         Top             =   675
         Width           =   885
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Cod. Color Cliente"
         Height          =   195
         Left            =   165
         TabIndex        =   1
         Top             =   315
         Width           =   1260
      End
   End
End
Attribute VB_Name = "frmAddColCliTem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String
Public varCod_Cliente As String
Public varCod_TemCli As String
Public oParent As frmColores

Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    
    If Trim(Me.txtCod_Color.Text) = "" Then
        VALIDA_DATOS = False
        MsgBox "El Código no puede estar vacio. Sirvase verificar", vbInformation, "Mensaje"
        txtCod_Color.SetFocus
        Exit Function
    End If
    
    If Trim(Me.txtDes_Color.Text) = "" Then
        VALIDA_DATOS = False
        MsgBox "El color no puede estar vacio. Sirvase verificar", vbInformation, "Mensaje"
        txtDes_Color.SetFocus
        Exit Function
    End If
    
    Strsql = "SELECT count(*) FROM TG_COLCLITEM WHERE Cod_Cliente = '" & Me.varCod_Cliente & "' and Cod_TemCli = '" & Me.varCod_TemCli & "' and Cod_ColCli = '" & Trim(Me.txtCod_Color.Text) & "'"
    If DevuelveCampo(Strsql, cCONNECT) > 0 Then
        VALIDA_DATOS = False
        MsgBox "El color a ingresar ya se encuentra registrado. Sirvase verificar", vbInformation, "Mensaje"
        Exit Function
    End If
End Function

Private Sub cmdAceptar_Click()
    If VALIDA_DATOS = True Then
        oParent.varAccion = "A"     'Accept
        oParent.varCod_Color = Trim(Me.txtCod_Color.Text)
        oParent.varDes_Color = Trim(Me.txtDes_Color.Text)
        Unload Me
    End If
End Sub

Private Sub cmdCancelar_Click()
    oParent.varAccion = "C"         'Cancel
    Unload Me
End Sub

