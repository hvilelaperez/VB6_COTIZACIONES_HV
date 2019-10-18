VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmAnalisisCotizacion 
   Caption         =   "Analisis cotizacion precio hilado"
   ClientHeight    =   1230
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5940
   LinkTopic       =   "Form1"
   ScaleHeight     =   1230
   ScaleWidth      =   5940
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   600
      TabIndex        =   0
      Top             =   120
      Width           =   4455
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
         Height          =   495
         Left            =   960
         TabIndex        =   2
         Top             =   240
         Width           =   1275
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
         Height          =   495
         Left            =   2400
         TabIndex        =   1
         Top             =   240
         Width           =   1155
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   5280
      Top             =   360
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmAnalisisCotizacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Sub Reporte()
On Error GoTo errReporte
Dim oo As Object
Dim sRuta_Logo As String
Dim strSQL As String
 
Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\RptAnalisiCotizaciones.XLT"
oo.Visible = True
oo.DisplayAlerts = False

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)


strSQL = "sistemas_analiza_cotizaciones_hilados "
oo.Visible = True
oo.DisplayAlerts = False
oo.Run "reporte", strSQL, cCONNECT, rutaLogo

Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler Err, "Reporte"
End Sub

Private Sub CmdAceptar_Click()
Call Reporte
End Sub

Private Sub cmdCancelar_Click()
Unload Me
End Sub
