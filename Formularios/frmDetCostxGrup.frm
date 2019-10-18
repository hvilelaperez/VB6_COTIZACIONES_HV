VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmDetCostxGrup 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Facturación Prevista"
   ClientHeight    =   3885
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8130
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3885
   ScaleWidth      =   8130
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexDetalle 
      Height          =   3465
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   7665
      _ExtentX        =   13520
      _ExtentY        =   6112
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      GridLineStyle   =   2
      ColumnAutoResize=   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      ContScroll      =   -1  'True
      Options         =   8
      RecordsetType   =   1
      ForeColorHeader =   -2147483624
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      ColumnHeaderHeight=   285
      SortKeysCount   =   1
      SortKey(1)      =   "frmDetCostxGrup.frx":0000
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmDetCostxGrup.frx":0068
      FormatStyle(2)  =   "frmDetCostxGrup.frx":0148
      FormatStyle(3)  =   "frmDetCostxGrup.frx":0270
      FormatStyle(4)  =   "frmDetCostxGrup.frx":0320
      FormatStyle(5)  =   "frmDetCostxGrup.frx":03D4
      FormatStyle(6)  =   "frmDetCostxGrup.frx":04AC
      FormatStyle(7)  =   "frmDetCostxGrup.frx":0564
      ImageCount      =   0
      PrinterProperties=   "frmDetCostxGrup.frx":0670
   End
End
Attribute VB_Name = "frmDetCostxGrup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Rs_Lista As ADODB.Recordset
Public Sub CARGA_GRID()
    Set gexDetalle.ADORecordset = Rs_Lista
End Sub

