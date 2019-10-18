VERSION 5.00
Begin VB.Form frmSelecImpCarCol 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Modo de Impresión"
   ClientHeight    =   2520
   ClientLeft      =   5475
   ClientTop       =   2535
   ClientWidth     =   4545
   Icon            =   "frmSelecImpCarCol.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2520
   ScaleWidth      =   4545
   Begin VB.Frame Frame1 
      Caption         =   "Seleccione el tipo de Impresión"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2175
      Left            =   120
      TabIndex        =   0
      Top             =   150
      Width           =   4305
      Begin VB.CommandButton CmdCancelar 
         Caption         =   "&Cancelar"
         Height          =   465
         Left            =   2220
         TabIndex        =   5
         Top             =   1530
         Width           =   1305
      End
      Begin VB.CommandButton CmdAceptar 
         Caption         =   "&Aceptar"
         Height          =   465
         Left            =   540
         TabIndex        =   4
         Top             =   1500
         Width           =   1305
      End
      Begin VB.Frame Frame2 
         Height          =   825
         Left            =   270
         TabIndex        =   1
         Top             =   360
         Width           =   3735
         Begin VB.OptionButton OptDetallado 
            Caption         =   "Detallado"
            Height          =   405
            Left            =   2040
            TabIndex        =   3
            Top             =   270
            Width           =   1275
         End
         Begin VB.OptionButton OptResumen 
            Caption         =   "Resumen"
            Height          =   375
            Left            =   390
            TabIndex        =   2
            Top             =   270
            Value           =   -1  'True
            Width           =   1215
         End
      End
   End
End
Attribute VB_Name = "frmSelecImpCarCol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vModoImp As String

Private Sub CmdAceptar_Click()
    If OptResumen.Value = True Then
        vModoImp = "R"
    Else
        vModoImp = "D"
    End If
    Unload Me
End Sub

Private Sub CmdCancelar_Click()
    vModoImp = ""
    Unload Me
End Sub

Private Sub Form_Load()
    vModoImp = ""
End Sub
