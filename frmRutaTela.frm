VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRutaTela 
   Caption         =   "Ver Ruta Tela "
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
      Column(1)       =   "frmRutaTela.frx":0000
      Column(2)       =   "frmRutaTela.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmRutaTela.frx":016C
      FormatStyle(2)  =   "frmRutaTela.frx":02A4
      FormatStyle(3)  =   "frmRutaTela.frx":0354
      FormatStyle(4)  =   "frmRutaTela.frx":0408
      FormatStyle(5)  =   "frmRutaTela.frx":04E0
      FormatStyle(6)  =   "frmRutaTela.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmRutaTela.frx":0678
   End
End
Attribute VB_Name = "frmRutaTela"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public StrSQL As String
Public sCodTela As String
Public sRuta As String
Public sCombinacion As String


Public Sub CARGA_DATOS()
On Error GoTo errorx
StrSQL = "EXEC SM_Muestra_Procesos_Textiles_Tela_Ruta_Cotizacion '" & sCodTela & "','" & sCombinacion & "','" & sRuta & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(StrSQL, cCONNECT)

GridEX1.Columns("Codigo").Width = 1000
GridEX1.Columns("Descripcion").Width = 2000
GridEX1.Columns("Secuencia").Width = 1000
'GridEx1.Columns("cod_ruta_acabados").Width = 1200
'GridEx1.Columns("Descripcion_ruta_acabado").Width = 2000
GridEX1.Columns("Precio_para_Cotizacion_Dolares").Width = 2500



GridEX1.FrozenColumns = 2
Exit Sub
errorx:
    MsgBox Err.Description, vbCritical, "Consultar"

End Sub

Private Sub CmdBuscar_Click()
Unload Me
End Sub

