VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIEXTENDER.OCX"
Begin VB.Form frmBusqGrupo 
   Caption         =   "Busqueda de Grupo"
   ClientHeight    =   5055
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8190
   LinkTopic       =   "Form1"
   ScaleHeight     =   5055
   ScaleWidth      =   8190
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1125
      Left            =   300
      TabIndex        =   3
      Top             =   180
      Width           =   7635
      Begin VB.CommandButton Command1 
         Caption         =   "&Ver Todos"
         Height          =   705
         Left            =   6120
         Picture         =   "frmBusqGrupo.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   270
         Width           =   1275
      End
      Begin VB.TextBox txtGrupo 
         Height          =   375
         Left            =   1800
         TabIndex        =   0
         Top             =   420
         Width           =   3915
      End
      Begin VB.Label Label1 
         Caption         =   "Código Grupo:"
         Height          =   255
         Left            =   390
         TabIndex        =   4
         Top             =   510
         Width           =   1125
      End
   End
   Begin GridEX20.GridEX gexGrupo 
      Height          =   3135
      Left            =   270
      TabIndex        =   2
      Top             =   1530
      Width           =   7635
      _ExtentX        =   13467
      _ExtentY        =   5530
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      RecordNavigatorString=   "Registro:|de"
      HoldSortSettings=   -1  'True
      GridLineStyle   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxInfoText=   ""
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      ImageCount      =   3
      ImagePicture1   =   "frmBusqGrupo.frx":030A
      ImagePicture2   =   "frmBusqGrupo.frx":041C
      ImagePicture3   =   "frmBusqGrupo.frx":0736
      RowHeaders      =   -1  'True
      DataMode        =   1
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      GridLines       =   1
      BackColorBkg    =   -2147483628
      ColumnHeaderHeight=   285
      ColumnsCount    =   5
      Column(1)       =   "frmBusqGrupo.frx":0A50
      Column(2)       =   "frmBusqGrupo.frx":0BF0
      Column(3)       =   "frmBusqGrupo.frx":0D54
      Column(4)       =   "frmBusqGrupo.frx":0EAC
      Column(5)       =   "frmBusqGrupo.frx":0FEC
      SortKeysCount   =   1
      SortKey(1)      =   "frmBusqGrupo.frx":1130
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmBusqGrupo.frx":1198
      FormatStyle(2)  =   "frmBusqGrupo.frx":1278
      FormatStyle(3)  =   "frmBusqGrupo.frx":13A0
      FormatStyle(4)  =   "frmBusqGrupo.frx":1450
      FormatStyle(5)  =   "frmBusqGrupo.frx":1504
      FormatStyle(6)  =   "frmBusqGrupo.frx":15DC
      FormatStyle(7)  =   "frmBusqGrupo.frx":1694
      ImageCount      =   3
      ImagePicture(1) =   "frmBusqGrupo.frx":1740
      ImagePicture(2) =   "frmBusqGrupo.frx":1852
      ImagePicture(3) =   "frmBusqGrupo.frx":1B6C
      PrinterProperties=   "frmBusqGrupo.frx":1E86
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   150
      Top             =   4500
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmBusqGrupo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim varTexto As String

Private Sub Command1_Click()
    CARGA_GRID ""
End Sub

Private Sub gexGrupo_DblClick()
    If gexGrupo.RowCount = 0 Then Exit Sub
    With frmCostosxGrupo
        .CodGrupo = gexGrupo.Value(1)
        .CARGA_GRID
        .Show 1
    End With
End Sub

Private Sub gexGrupo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        gexGrupo_DblClick
    End If
End Sub

Private Sub txtGrupo_Change()
    varTexto = RTrim(Me.txtGrupo.Text)
    CARGA_GRID varTexto
End Sub

Private Sub CARGA_GRID(Texto As String)
Dim Sql As String
Sql = " SELECT  GP.Cod_GrupoPro, GP.Cod_Cliente, GP.Des_GrupoPro, CL.Abr_Cliente, CL.Nom_Cliente " & _
    "FROM    ES_GRUPOPRO GP, TG_CLIENTE CL " & _
    "Where GP.Cod_Cliente = CL.Cod_Cliente and gp.cod_GrupoPro like '" & Texto & "%'"
    InitGridEx gexGrupo, Sql

End Sub
