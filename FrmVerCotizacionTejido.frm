VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form FrmVerCotizacionTejido 
   Caption         =   "Ver Cotización Tejido"
   ClientHeight    =   3645
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9945
   LinkTopic       =   "Form1"
   ScaleHeight     =   3645
   ScaleWidth      =   9945
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdBuscar 
      Caption         =   "&Salir"
      Height          =   495
      Left            =   8520
      TabIndex        =   1
      Top             =   3120
      Width           =   1395
   End
   Begin GridEX20.GridEX GridEx1 
      Height          =   2895
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   9885
      _ExtentX        =   17436
      _ExtentY        =   5106
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmVerCotizacionTejido.frx":0000
      Column(2)       =   "FrmVerCotizacionTejido.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmVerCotizacionTejido.frx":016C
      FormatStyle(2)  =   "FrmVerCotizacionTejido.frx":02A4
      FormatStyle(3)  =   "FrmVerCotizacionTejido.frx":0354
      FormatStyle(4)  =   "FrmVerCotizacionTejido.frx":0408
      FormatStyle(5)  =   "FrmVerCotizacionTejido.frx":04E0
      FormatStyle(6)  =   "FrmVerCotizacionTejido.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmVerCotizacionTejido.frx":0678
   End
End
Attribute VB_Name = "FrmVerCotizacionTejido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public strSQL As String
Public sCodTela As String
Public sRuta As String
Public sCombinacion As String

Public Sub CARGA_DATOS()
On Error GoTo errorx
strSQL = "EXEC tg_cotizacion_telas_muestra_costos_tejido_Por_Atributo '" & sCodTela & "','" & sCombinacion & "'"
Set GridEx1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEx1.Columns("id").Width = 800
GridEx1.Columns("Descripcion").Width = 3000
GridEx1.Columns("Cod_Titulo").Width = 1200
GridEx1.Columns("Costo_Servicio_por_Kg_Dolares").Width = 1400
GridEx1.Columns("Costo_Servicio_por_Kg_Dolares").Caption = "CostoServ.Kg_$"


Exit Sub
errorx:
    MsgBox Err.Description, vbCritical, "Consultar"

End Sub

Private Sub CmdBuscar_Click()
Unload Me
End Sub
