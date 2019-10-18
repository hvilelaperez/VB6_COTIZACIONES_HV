VERSION 5.00
Begin VB.Form frmModParametros 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Modificar Parametros "
   ClientHeight    =   2865
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2865
   ScaleWidth      =   6360
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   495
      Left            =   3210
      TabIndex        =   13
      Top             =   2190
      Width           =   1245
   End
   Begin VB.CommandButton CmdAceptar 
      Caption         =   "&Aceptar"
      Height          =   500
      Left            =   1680
      TabIndex        =   12
      Top             =   2190
      Width           =   1275
   End
   Begin VB.CheckBox ChkFlg 
      Caption         =   "Afecta solo a este Estilo"
      Height          =   255
      Left            =   240
      TabIndex        =   11
      Top             =   1860
      Value           =   1  'Checked
      Width           =   2055
   End
   Begin VB.TextBox TxtCodVersion 
      Height          =   315
      Left            =   4950
      TabIndex        =   6
      Top             =   150
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.TextBox TxtNumCotizacion 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1710
      TabIndex        =   5
      Top             =   150
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.Frame Frame1 
      Height          =   1185
      Left            =   240
      TabIndex        =   0
      Top             =   570
      Width           =   5985
      Begin VB.TextBox TxtUtilidad 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5040
         TabIndex        =   9
         Text            =   "0"
         Top             =   600
         Width           =   705
      End
      Begin VB.TextBox TxtSegundas 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1950
         TabIndex        =   10
         Text            =   "0"
         Top             =   600
         Width           =   705
      End
      Begin VB.TextBox TxtComAgen 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5040
         TabIndex        =   8
         Text            =   "0"
         Top             =   240
         Width           =   705
      End
      Begin VB.TextBox TxtCosMinConfec 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1950
         TabIndex        =   7
         Text            =   "0"
         Top             =   240
         Width           =   705
      End
      Begin VB.Label Label6 
         Caption         =   "% Utilidad :"
         Height          =   255
         Left            =   3360
         TabIndex        =   15
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label Label5 
         Caption         =   "% de Segundas :"
         Height          =   225
         Left            =   225
         TabIndex        =   14
         Top             =   690
         Width           =   1485
      End
      Begin VB.Label Label2 
         Caption         =   "Comision del agente:"
         Height          =   255
         Left            =   3300
         TabIndex        =   2
         Top             =   300
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Costo ($) Min. Confec.:"
         Height          =   285
         Left            =   210
         TabIndex        =   1
         Top             =   300
         Width           =   1725
      End
   End
   Begin VB.Label Label4 
      Caption         =   "Versión:"
      Height          =   255
      Left            =   3870
      TabIndex        =   4
      Top             =   210
      Width           =   825
   End
   Begin VB.Label Label3 
      Caption         =   "Num. Cotización:"
      Height          =   285
      Left            =   270
      TabIndex        =   3
      Top             =   150
      Width           =   1425
   End
End
Attribute VB_Name = "frmModParametros"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vNumCotizacion As Integer
Public vCodVersion As String
Public vCodEstPro As String
Public vEstado As Integer
Dim Rs As ADODB.Recordset

Private Sub cmdAceptar_Click()
Dim Reg As New ADODB.Recordset
Dim Flg As String
    Reg.ActiveConnection = cCONNECT
    Reg.CursorLocation = adUseClient
    Reg.CursorType = adOpenStatic
    
    If ChkFlg.Value = 1 Then
        Flg = "S"
    Else
        Flg = "N"
    End If
    
    Reg.Open "EXEC UP_COTIZACION_ESTPRO_MOD_PARAMETROS " & vNumCotizacion & ",'" & vCodEstPro & "','" & vCodVersion & "'," & TxtCosMinConfec.Text & "," & TxtComAgen.Text & "," & TxtSegundas.Text & "," & TxtUtilidad.Text & ",'" & vusu & "','" & Flg & "'"
    vEstado = 1
    Unload Me
End Sub

Private Sub cmdCancelar_Click()
    vEstado = 0
    Unload Me
End Sub

Private Sub Form_Load()
    TxtNumCotizacion.Text = vNumCotizacion
    TxtCodVersion.Text = vCodVersion
    vEstado = 0
    
    Set Rs = New ADODB.Recordset
    Rs.Open "select cos_MinConFecc,comision_agente,por_segundas,por_Utilidad from TG_COTIZACION_ESTILOSPROPIOS where num_solicitud_cons=" & vNumCotizacion & " and cod_estpro='" & vCodEstPro & "' and cod_version='" & vCodVersion & "'", cCONNECT, adOpenStatic
    If Rs.RecordCount > 0 Then
        TxtCosMinConfec.Text = Rs.Fields("cos_MinConFecc").Value
        TxtComAgen.Text = Rs.Fields("comision_agente").Value
        TxtSegundas.Text = Rs.Fields("por_segundas").Value
        TxtUtilidad.Text = Rs.Fields("por_utilidad").Value
    Else
        TxtCosMinConfec.Text = 0
        TxtComAgen.Text = 0
        TxtSegundas.Text = 0
        TxtUtilidad.Text = 0
    End If
End Sub



Private Sub TxtComAgen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.TxtSegundas.SetFocus
    Else
        Call SoloNumeros(TxtComAgen, KeyAscii, True, 2, 3)
    End If
End Sub

Private Sub TxtCosMinConfec_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.TxtComAgen.SetFocus
    Else
        Call SoloNumeros(TxtCosMinConfec, KeyAscii, True, 4)
    End If
End Sub

Private Sub TxtSegundas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.TxtUtilidad.SetFocus
    Else
        Call SoloNumeros(TxtSegundas, KeyAscii, True, 2, 3)
    End If
End Sub

Private Sub TxtUtilidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.cmdAceptar.SetFocus
    Else
        Call SoloNumeros(TxtUtilidad, KeyAscii, True, 2, 3)
    End If
End Sub
