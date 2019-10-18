VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Begin VB.Form frmVerAnt 
   Caption         =   "Versiones Anteriores Cotización: Estilo:"
   ClientHeight    =   5055
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10395
   LinkTopic       =   "Form1"
   ScaleHeight     =   5055
   ScaleWidth      =   10395
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   8955
      TabIndex        =   1
      Top             =   4425
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~SALIR~True~True~&Salir~0~0~1~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX gexVerAnt 
      Height          =   4185
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   10185
      _ExtentX        =   17965
      _ExtentY        =   7382
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GridLineStyle   =   2
      HideSelection   =   2
      HeaderStyle     =   3
      ContScroll      =   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmVerAnt.frx":0000
      RowHeaders      =   -1  'True
      DataMode        =   99
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      ColumnHeaderHeight=   285
      SortKeysCount   =   1
      SortKey(1)      =   "frmVerAnt.frx":031A
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmVerAnt.frx":0382
      FormatStyle(2)  =   "frmVerAnt.frx":0462
      FormatStyle(3)  =   "frmVerAnt.frx":058A
      FormatStyle(4)  =   "frmVerAnt.frx":063A
      FormatStyle(5)  =   "frmVerAnt.frx":06EE
      FormatStyle(6)  =   "frmVerAnt.frx":07C6
      FormatStyle(7)  =   "frmVerAnt.frx":087E
      ImageCount      =   1
      ImagePicture(1) =   "frmVerAnt.frx":098A
      PrinterProperties=   "frmVerAnt.frx":0CA4
   End
End
Attribute VB_Name = "frmVerAnt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vNum_Cotizacion As String, vCod_EstCli As String
Dim strSQL As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Unload Me
End Sub

Public Sub CARGA_GRID()
    strSQL = "EXEC SM_MUESTRA_COTIZACIONES_VERSIONES_ANTERIORES '" & vNum_Cotizacion & _
             "', '" & vCod_EstCli & "'"
    Set gexVerAnt.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
End Sub
