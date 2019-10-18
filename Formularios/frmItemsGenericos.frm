VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmItemsGenericos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Listado de Items Genéricos"
   ClientHeight    =   3660
   ClientLeft      =   3180
   ClientTop       =   4470
   ClientWidth     =   7995
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3660
   ScaleWidth      =   7995
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexAvios 
      Height          =   3645
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7995
      _ExtentX        =   14102
      _ExtentY        =   6429
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      RecordNavigatorString=   "Registro:|de"
      HoldSortSettings=   -1  'True
      EmptyRows       =   -1  'True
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
      ImagePicture1   =   "frmItemsGenericos.frx":0000
      ImagePicture2   =   "frmItemsGenericos.frx":0112
      ImagePicture3   =   "frmItemsGenericos.frx":042C
      RowHeaders      =   -1  'True
      DataMode        =   1
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      GridLines       =   1
      BackColorBkg    =   -2147483628
      ColumnHeaderHeight=   285
      ColumnsCount    =   5
      Column(1)       =   "frmItemsGenericos.frx":0746
      Column(2)       =   "frmItemsGenericos.frx":087A
      Column(3)       =   "frmItemsGenericos.frx":09B6
      Column(4)       =   "frmItemsGenericos.frx":0AF6
      Column(5)       =   "frmItemsGenericos.frx":0C42
      SortKeysCount   =   1
      SortKey(1)      =   "frmItemsGenericos.frx":0D7E
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmItemsGenericos.frx":0DE6
      FormatStyle(2)  =   "frmItemsGenericos.frx":0EC6
      FormatStyle(3)  =   "frmItemsGenericos.frx":0FEE
      FormatStyle(4)  =   "frmItemsGenericos.frx":109E
      FormatStyle(5)  =   "frmItemsGenericos.frx":1152
      FormatStyle(6)  =   "frmItemsGenericos.frx":122A
      FormatStyle(7)  =   "frmItemsGenericos.frx":12E2
      ImageCount      =   3
      ImagePicture(1) =   "frmItemsGenericos.frx":138E
      ImagePicture(2) =   "frmItemsGenericos.frx":14A0
      ImagePicture(3) =   "frmItemsGenericos.frx":17BA
      PrinterProperties=   "frmItemsGenericos.frx":1AD4
   End
End
Attribute VB_Name = "frmItemsGenericos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vNumCotizacion As Long
Public vCod_CompEst As String
Public sCod_Estpro As String
Public sCod_Version As String
Public sVariante As String

Private Sub Form_Load()
Dim s As String
Dim RsUp As New ADODB.Recordset
    RsUp.ActiveConnection = cCONNECT
    RsUp.CursorType = adOpenStatic
    RsUp.CursorLocation = adUseClient
    RsUp.LockType = adLockReadOnly
    
'    RsUp.Open "EXEC SM_BUSCA_COTIZACION_AVIOS_GENERICOS " & vNumCotizacion



s = "EXEC TG_COTIZACIONES_VARIANTE_MUESTRA_AVIOS_ESPECIFICOS $ ,'$' ,'$' ,'$','$'"
s = VBsprintf(s, vNumCotizacion, sVariante, vCod_CompEst, sCod_Estpro, sCod_Version)

Set gexAvios.ADORecordset = CargarRecordSetDesconectado(s, cCONNECT)

Set RsUp = Nothing
End Sub


Private Sub gexAvios_DblClick()
Dim vRow As Long
Dim s As String
Dim sFamilia As String
Dim sEnKilos  As String

If gexAvios.RowCount = 0 Then Exit Sub
    vRow = gexAvios.Row
    With frmModAvios_Variante
    
        .vTipoAvios = "G"
        .vNumCotizacion = Me.vNumCotizacion
        .scod_variante = sVariante
        .vmarCodEstPro = gexAvios.Value(gexAvios.Columns("Cod_EstPro").Index)
        .sVersion = gexAvios.Value(gexAvios.Columns("Cod_VERSION").Index)
        .vmarCodigo = gexAvios.Value(gexAvios.Columns("Cod_CompEst").Index)
        .vmarDescripcion = gexAvios.Value(gexAvios.Columns("des_compest").Index)
        .vmarPrecioReal = gexAvios.Value(gexAvios.Columns("Rea_PreDolar").Index)
        .Show 1
            
        
        s = "EXEC TG_COTIZACIONES_VARIANTE_MUESTRA_AVIOS_ESPECIFICOS $ ,'$' ,'$' ,'$','$'"
        s = VBsprintf(s, vNumCotizacion, sVariante, vCod_CompEst, gexAvios.Value(gexAvios.Columns("Cod_EstPro").Index), gexAvios.Value(gexAvios.Columns("Cod_VERSION").Index))
        
        Set gexAvios.ADORecordset = CargarRecordSetDesconectado(s, cCONNECT)
    End With
gexAvios.Row = vRow
End Sub

Private Sub gexAvios_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then gexAvios_DblClick
End Sub

