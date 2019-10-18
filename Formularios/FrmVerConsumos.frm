VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form FrmVerConsumos 
   Caption         =   "Consumos por Estilo -  Version"
   ClientHeight    =   5805
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11355
   LinkTopic       =   "Form1"
   ScaleHeight     =   5805
   ScaleWidth      =   11355
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdSalir 
      Caption         =   "Salir"
      Height          =   495
      Left            =   10200
      TabIndex        =   1
      Top             =   5280
      Width           =   1095
   End
   Begin GridEX20.GridEX gexConsumos 
      Height          =   5145
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   11145
      _ExtentX        =   19659
      _ExtentY        =   9075
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GridLineStyle   =   2
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmVerConsumos.frx":0000
      RowHeaders      =   -1  'True
      DataMode        =   99
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      ColumnHeaderHeight=   285
      ColumnsCount    =   9
      Column(1)       =   "FrmVerConsumos.frx":031A
      Column(2)       =   "FrmVerConsumos.frx":047A
      Column(3)       =   "FrmVerConsumos.frx":05AE
      Column(4)       =   "FrmVerConsumos.frx":06EA
      Column(5)       =   "FrmVerConsumos.frx":081A
      Column(6)       =   "FrmVerConsumos.frx":094A
      Column(7)       =   "FrmVerConsumos.frx":0A7A
      Column(8)       =   "FrmVerConsumos.frx":0BCE
      Column(9)       =   "FrmVerConsumos.frx":0D22
      SortKeysCount   =   1
      SortKey(1)      =   "FrmVerConsumos.frx":0E76
      FormatStylesCount=   7
      FormatStyle(1)  =   "FrmVerConsumos.frx":0EDE
      FormatStyle(2)  =   "FrmVerConsumos.frx":0FBE
      FormatStyle(3)  =   "FrmVerConsumos.frx":10E6
      FormatStyle(4)  =   "FrmVerConsumos.frx":1196
      FormatStyle(5)  =   "FrmVerConsumos.frx":124A
      FormatStyle(6)  =   "FrmVerConsumos.frx":1322
      FormatStyle(7)  =   "FrmVerConsumos.frx":13DA
      ImageCount      =   1
      ImagePicture(1) =   "FrmVerConsumos.frx":14E6
      PrinterProperties=   "FrmVerConsumos.frx":1800
   End
   Begin VB.Label Label1 
      Caption         =   "(Doble click para modificar consumo)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   5280
      Width           =   3375
   End
End
Attribute VB_Name = "FrmVerConsumos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public iCOTIZACION As Integer
Public sCod_EstPro As String
Public sCod_Version As String
Dim strSQL As String
Dim sCod_Famitem As String

Sub CARGA_GRID()
    strSQL = "SM_MUESTRA_ES_ESTPROCOMP '" & sCod_EstPro & _
             "', '" & sCod_Version & "'"
    Set gexConsumos.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    gexConsumos.Columns("cod_estpro").Width = 950
    gexConsumos.Columns("cod_version").Width = 900
    gexConsumos.Columns("cod_compest").Width = 1000
    gexConsumos.Columns("cod_item").Width = 850
    gexConsumos.Columns("cod_comb").Width = 850
    'gexConsumos.Columns ("CAN_CONSUNITCOT")
    
End Sub

Private Sub CmdSalir_Click()
Unload Me
End Sub

Private Sub Form_Load()

End Sub

Private Sub gexConsumos_DblClick()
Dim vRow As Long
If gexConsumos.RowCount = 0 Then Exit Sub
If VALIDA = False Then Exit Sub
vRow = gexConsumos.Row
Load FrmModConsumo
FrmModConsumo.iCOTIZACION = Me.iCOTIZACION
FrmModConsumo.sCod_EstPro = Me.sCod_EstPro
FrmModConsumo.sCod_Version = Me.sCod_Version
FrmModConsumo.sCOD_COMPEST = gexConsumos.Value(gexConsumos.Columns("cod_compest").Index)
FrmModConsumo.txtConsumo = CDbl(gexConsumos.Value(gexConsumos.Columns("CAN_CONSUNICOT").Index))
FrmModConsumo.Show 1
CARGA_GRID
gexConsumos.Row = vRow
End Sub

Private Sub gexConsumos_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then gexConsumos_DblClick
End Sub

Function VALIDA() As Boolean
    strSQL = "SELECT COD_TIPCOMPEST FROM ES_COMPEST WHERE COD_COMPEST ='" & gexConsumos.Value(gexConsumos.Columns("cod_compest").Index) & "'"
    If UCase(DevuelveCampo(strSQL, cCONNECT)) <> "I" Then
        VALIDA = False
        MsgBox "No se puede editar consumo, verifique tipo componente", vbCritical
        Exit Function
    End If
    
    strSQL = "SM_MUESTRA_FLG_EDITAR_CONSUMO '" & gexConsumos.Value(gexConsumos.Columns("cod_item").Index) & "'"
    sCod_Famitem = DevuelveCampo(strSQL, cCONNECT)
    If Trim(sCod_Famitem) = "N" Then
        VALIDA = False
        MsgBox "No se puede editar consumo, verifique", vbCritical
        Exit Function
    End If
    
    VALIDA = True
End Function
