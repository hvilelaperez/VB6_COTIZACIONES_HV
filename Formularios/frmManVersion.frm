VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmManVersion 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Actualizacion de la Versión"
   ClientHeight    =   3855
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5835
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3855
   ScaleWidth      =   5835
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   2940
      TabIndex        =   15
      Top             =   3300
      Width           =   1275
   End
   Begin VB.CommandButton CmdAceptar 
      Caption         =   "&Aceptar"
      Height          =   375
      Left            =   1320
      TabIndex        =   14
      Top             =   3300
      Width           =   1305
   End
   Begin VB.Frame Frame1 
      Height          =   2865
      Left            =   210
      TabIndex        =   0
      Top             =   150
      Width           =   5385
      Begin MSDataListLib.DataCombo dbcVersion 
         Height          =   315
         Left            =   1260
         TabIndex        =   13
         Top             =   2070
         Width           =   3705
         _ExtentX        =   6535
         _ExtentY        =   556
         _Version        =   393216
         Text            =   ""
      End
      Begin VB.TextBox txtCod_EstPro 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1290
         TabIndex        =   11
         Top             =   1530
         Width           =   1005
      End
      Begin VB.TextBox txtDes_EstCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1980
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   1140
         Width           =   3075
      End
      Begin VB.TextBox txtCod_EstCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1260
         TabIndex        =   8
         Top             =   1140
         Width           =   555
      End
      Begin VB.TextBox txtCod_TemCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1260
         MaxLength       =   3
         TabIndex        =   7
         Top             =   750
         Width           =   555
      End
      Begin VB.TextBox txtNom_TemCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1980
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   750
         Width           =   3045
      End
      Begin VB.TextBox txtAbr_Cliente 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1260
         TabIndex        =   5
         Top             =   360
         Width           =   555
      End
      Begin VB.TextBox txtDes_Cliente 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1980
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   360
         Width           =   3015
      End
      Begin VB.Label Label5 
         Caption         =   "Versión:"
         Height          =   255
         Left            =   300
         TabIndex        =   12
         Top             =   2100
         Width           =   795
      End
      Begin VB.Line Line1 
         X1              =   270
         X2              =   5010
         Y1              =   1950
         Y2              =   1950
      End
      Begin VB.Label Label4 
         Caption         =   "Esilo Propio"
         Height          =   225
         Left            =   240
         TabIndex        =   10
         Top             =   1590
         Width           =   975
      End
      Begin VB.Label Label3 
         Caption         =   "Estilo Cliente:"
         Height          =   255
         Left            =   270
         TabIndex        =   3
         Top             =   1200
         Width           =   1155
      End
      Begin VB.Label Label2 
         Caption         =   "Temporada:"
         Height          =   195
         Left            =   240
         TabIndex        =   2
         Top             =   810
         Width           =   915
      End
      Begin VB.Label Label1 
         Caption         =   "Cliente:"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   390
         Width           =   615
      End
   End
End
Attribute VB_Name = "frmManVersion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim RS As New ADODB.Recordset
Public mvarCod_cliente, mvarAbr_Cliente, mvarDes_cliente, mvarCod_TemCli, mvarDes_Temcli As String
Public mvarCod_EstCli, mvarDes_EstCli, mvarCod_EstPro, mvarCod_Version As String
Public mvarCotizacion  As Long

Private Sub CmdAceptar_Click()
Dim RsUp As New ADODB.Recordset
    If dbcVersion.BoundText = "" Then Exit Sub
    RsUp.ActiveConnection = cCONNECT
    RsUp.CursorType = adOpenStatic
    RsUp.CursorLocation = adUseClient
    RsUp.LockType = adLockReadOnly
    
    RsUp.Open "EXEC UP_Actualiza_version_EstCliEst '" & mvarCod_cliente & "','" & mvarCod_TemCli & "','" & mvarCod_EstCli & "','" & mvarCod_EstPro & "','" & dbcVersion.BoundText & "','" & mvarCotizacion & "'"
'    RsUp.Close
    Set RsUp = Nothing
    CmdCancelar_Click
End Sub

Private Sub CmdCancelar_Click()
    Set RS = Nothing
    Unload Me
End Sub

Private Sub Form_Load()
    txtAbr_Cliente.Text = mvarAbr_Cliente
    txtDes_Cliente.Text = mvarDes_cliente
    txtCod_TemCli.Text = mvarCod_TemCli
    txtNom_TemCli.Text = mvarDes_Temcli
    txtCod_EstCli.Text = mvarCod_EstCli
    txtDes_EstCli.Text = mvarDes_EstCli
    txtCod_EstPro.Text = mvarCod_EstPro
    Set RS = Nothing
    RS.Open "select cod_version,cod_version + space(5) + ' - ' + space(5) + des_version as des_version from es_estprover where cod_estpro='" & mvarCod_EstPro & "'", cCONNECT, adOpenStatic
    Set dbcVersion.RowSource = RS
    dbcVersion.ListField = "des_version"
    dbcVersion.BoundColumn = "cod_version"
    If mvarCod_Version <> "" Then dbcVersion.BoundText = mvarCod_Version
End Sub
