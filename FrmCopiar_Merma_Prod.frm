VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmCopiar_Merma_Prod 
   Caption         =   "Copiar Merma Producción"
   ClientHeight    =   1680
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4110
   LinkTopic       =   "Form1"
   ScaleHeight     =   1680
   ScaleWidth      =   4110
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   840
      TabIndex        =   2
      Top             =   960
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmCopiar_Merma_Prod.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.TextBox Txtcod_Version_Original 
      Height          =   285
      Left            =   1920
      TabIndex        =   0
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Código Versión Original :"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   480
      Width           =   1815
   End
End
Attribute VB_Name = "FrmCopiar_Merma_Prod"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sNUM_SOLICITUD_CONS As Integer
Public sCOD_ESTPRO As String
Public sCOD_VERSION_DESTINO As String
Public oparent As Object

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "COPIAR"
            COPIAR
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub COPIAR()
On Error GoTo Fin

Dim strSQL As String



strSQL = "TG_Cotizacion_COPIA_DATOS_DE_ESTILO_VERSION " & sNUM_SOLICITUD_CONS & ",'" & sCOD_ESTPRO & "','" & sCOD_VERSION_DESTINO & "','" & Txtcod_Version_Original.Text & "'"

ExecuteSQL cCONNECT, strSQL
oparent.CARGAGRID

MsgBox "Se copió correctamente"


Exit Sub
Fin:
    MsgBox Err.Description
End Sub

Private Sub Txtcod_Version_Original_Change()

End Sub

Private Sub Txtcod_Version_Original_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub
