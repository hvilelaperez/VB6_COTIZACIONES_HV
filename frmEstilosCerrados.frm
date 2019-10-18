VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmEstilosCerrados 
   Caption         =   "Estilos Cerrados por Año - Mes"
   ClientHeight    =   1980
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5670
   LinkTopic       =   "Form1"
   ScaleHeight     =   1980
   ScaleWidth      =   5670
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   5415
      Begin VB.CheckBox chkCotizacion 
         Caption         =   "Con Cotizacion"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   840
         Width           =   1695
      End
      Begin VB.TextBox TxtMes 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   3360
         TabIndex        =   1
         Top             =   240
         Width           =   645
      End
      Begin VB.TextBox txtAno 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1800
         MaxLength       =   6
         TabIndex        =   0
         Text            =   "   "
         Top             =   240
         Width           =   705
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Mes :"
         Height          =   195
         Left            =   2880
         TabIndex        =   5
         Top             =   360
         Width           =   390
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Año :"
         Height          =   195
         Left            =   1320
         TabIndex        =   4
         Top             =   360
         Width           =   375
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1680
      TabIndex        =   2
      Top             =   1440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmEstilosCerrados.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   1320
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmEstilosCerrados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
Public sOpcion As String



Private Sub Form_Load()
txtAno.Text = Trim(Format(Date, "yyyy"))
TxtMes.Text = Trim(Format(Date, "MM"))
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
    Case "IMPRIMIR"
        ImprimirReporte
    Case "SALIR"
        Unload Me
    End Select
End Sub

Private Sub txtAno_GotFocus()
SelectionText TxtMes
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
   TxtMes.SetFocus
 Else

   Call SoloNumeros(txtAno, KeyAscii, True, 0, 4)
 End If
End Sub

Private Sub TxtMes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
   FunctButt1.SetFocus
  Else
  Call SoloNumeros(TxtMes, KeyAscii, False, 0, 2)
 End If
End Sub

 
 Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

If chkCotizacion.Value = Checked Then
sOpcion = "S"
Else
sOpcion = "N"
End If

strSQL = " EXEC TG_MUESTRA_POS_ESTILOS_CERRADOS_COSTOS_ANO_MES '" & txtAno.Text & "','" & TxtMes.Text & "','" & sOpcion & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Estilos_Despachos.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAno.Text, TxtMes.Text
Set oo = Nothing
 
Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & Err.Description, vbCritical, "Impresion"
End Sub
