VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmCotizacionValidaIgualdadGramajeAncho 
   Caption         =   "COTIZACION VALIDA IGUALDAD GRAMAJE ANCHO "
   ClientHeight    =   5940
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12825
   LinkTopic       =   "Form1"
   ScaleHeight     =   5940
   ScaleWidth      =   12825
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      Caption         =   "Salir"
      Height          =   525
      Left            =   11490
      TabIndex        =   1
      Top             =   5400
      Width           =   1245
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5295
      Left            =   60
      TabIndex        =   0
      Top             =   30
      Width           =   12705
      _ExtentX        =   22410
      _ExtentY        =   9340
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ScrollToolTipColumn=   ""
      ColumnAutoResize=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmCotizacionValidaIgualdadGramajeAncho.frx":0000
      Column(2)       =   "frmCotizacionValidaIgualdadGramajeAncho.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmCotizacionValidaIgualdadGramajeAncho.frx":016C
      FormatStyle(2)  =   "frmCotizacionValidaIgualdadGramajeAncho.frx":02A4
      FormatStyle(3)  =   "frmCotizacionValidaIgualdadGramajeAncho.frx":0354
      FormatStyle(4)  =   "frmCotizacionValidaIgualdadGramajeAncho.frx":0408
      FormatStyle(5)  =   "frmCotizacionValidaIgualdadGramajeAncho.frx":04E0
      FormatStyle(6)  =   "frmCotizacionValidaIgualdadGramajeAncho.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmCotizacionValidaIgualdadGramajeAncho.frx":0678
   End
End
Attribute VB_Name = "frmCotizacionValidaIgualdadGramajeAncho"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public varNumCotizacion As String

Public Sub CargarGrilla()
Dim strSql As String
strSql = "EXEC TG_COTIZACION_VALIDA_IGUALDAD_GRAMAJE_ANCHO " & varNumCotizacion & ",'1'"
Dim adoRs As ADODB.Recordset
Set adoRs = CargarRecordSetDesconectado(strSql, cCONNECT)
Set GridEX1.ADORecordset = adoRs

End Sub

Private Sub cmdSalir_Click()
Unload Me
End Sub

Private Sub Form_Load()
Dim oFrm As New Frm_Toolbar
    oFrm.CambiarContenedor Me
    Set oFrm = Nothing
End Sub
