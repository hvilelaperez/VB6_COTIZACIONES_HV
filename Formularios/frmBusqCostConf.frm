VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Begin VB.Form frmBusqCostConf 
   Caption         =   "Consulta de Costos Confección"
   ClientHeight    =   5790
   ClientLeft      =   2040
   ClientTop       =   1935
   ClientWidth     =   7740
   LinkTopic       =   "Form1"
   ScaleHeight     =   5790
   ScaleWidth      =   7740
   Begin VB.Frame Frame1 
      Height          =   1125
      Left            =   210
      TabIndex        =   0
      Top             =   330
      Width           =   7095
      Begin VB.CommandButton CmdBuscar 
         Caption         =   "&Buscar"
         Height          =   495
         Left            =   4920
         TabIndex        =   4
         Top             =   480
         Width           =   1395
      End
      Begin VB.TextBox txtAnio 
         Height          =   375
         Left            =   1920
         TabIndex        =   2
         Text            =   "2002"
         Top             =   390
         Width           =   825
      End
      Begin MSComCtl2.UpDown UpDown2 
         Height          =   405
         Left            =   2700
         TabIndex        =   1
         Top             =   390
         Width           =   240
         _ExtentX        =   423
         _ExtentY        =   714
         _Version        =   393216
         Value           =   2002
         AutoBuddy       =   -1  'True
         BuddyControl    =   "txtAnio"
         BuddyDispid     =   196611
         OrigLeft        =   1560
         OrigTop         =   270
         OrigRight       =   1800
         OrigBottom      =   585
         Max             =   2999
         Min             =   1100
         SyncBuddy       =   -1  'True
         Wrap            =   -1  'True
         BuddyProperty   =   65547
         Enabled         =   -1  'True
      End
      Begin VB.Label Label1 
         Caption         =   "Año:"
         Height          =   255
         Left            =   1260
         TabIndex        =   3
         Top             =   480
         Width           =   525
      End
   End
   Begin GridEX20.GridEX gexCostosConf 
      Height          =   3405
      Left            =   210
      TabIndex        =   5
      Top             =   1860
      Width           =   7185
      _ExtentX        =   12674
      _ExtentY        =   6006
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      GridLineStyle   =   2
      HideSelection   =   2
      HeaderStyle     =   3
      ContScroll      =   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      ColumnHeaderHeight=   285
      SortKeysCount   =   1
      SortKey(1)      =   "frmBusqCostConf.frx":0000
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmBusqCostConf.frx":0068
      FormatStyle(2)  =   "frmBusqCostConf.frx":0148
      FormatStyle(3)  =   "frmBusqCostConf.frx":0270
      FormatStyle(4)  =   "frmBusqCostConf.frx":0320
      FormatStyle(5)  =   "frmBusqCostConf.frx":03D4
      FormatStyle(6)  =   "frmBusqCostConf.frx":04AC
      FormatStyle(7)  =   "frmBusqCostConf.frx":0564
      ImageCount      =   0
      PrinterProperties=   "frmBusqCostConf.frx":0670
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   7170
      Top             =   5400
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmBusqCostConf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CARGA_GRID(Anio As String)
Dim Rs As ADODB.Recordset

Set Rs = New ADODB.Recordset
Rs.CursorLocation = adUseClient
Rs.CursorType = adOpenStatic
Rs.ActiveConnection = cCONNECT

Rs.Open "EXEC SM_CONSULTA_COSTOS_CONFECCION '" & Anio & "'"
Set gexCostosConf.ADORecordset = Rs

End Sub


Private Sub CmdBuscar_Click()
    CARGA_GRID txtAnio.Text
End Sub


Private Sub Form_Load()
    Call CARGA_GRID("0000")
End Sub

Private Sub txtAnio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then Call CARGA_GRID(txtAnio.Text)
    
End Sub

Private Sub txtAnio_KeyPress(KeyAscii As Integer)
    Call SoloNumeros(txtAnio, KeyAscii, False, 0, 4)
End Sub
