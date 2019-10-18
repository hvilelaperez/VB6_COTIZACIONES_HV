VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmPreview2 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Vista Preliminar"
   ClientHeight    =   8265
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8670
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8265
   ScaleWidth      =   8670
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin GridEX20.GEXPreview grPrev 
      Height          =   7875
      Left            =   120
      TabIndex        =   0
      Top             =   210
      Width           =   8205
      _ExtentX        =   14473
      _ExtentY        =   13891
      BeginProperty ToolbarFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      PageSetupText   =   "Page Set&up..."
      PrintText       =   "&Print..."
      CloseButtonText =   "&Close"
   End
End
Attribute VB_Name = "frmPreview2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Resize()
    If Me.WindowState <> vbMinimized Then
        grPrev.Move 0, 0, ScaleWidth, ScaleHeight
    End If
End Sub
'Private Sub Form_Unload(Cancel As Integer)
'On Error Resume Next
'    If Me.WindowState = 0 Then
'        frmBusquedaTelas.Move Left, Top, Width, Height
'    Else
'        frmBusquedaTelas.WindowState = Me.WindowState
'    End If
'    'Show the form that called the Print Preview window again
'    frmBusquedaTelas.Show 1
''    Hide
'End Sub
Private Sub grPrev_OnCloseClick()
    Unload Me
 End Sub

