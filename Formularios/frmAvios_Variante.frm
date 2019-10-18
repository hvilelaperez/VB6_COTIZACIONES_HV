VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmAvios_Variante 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Listado de Avios Específicos"
   ClientHeight    =   3810
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11445
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3810
   ScaleWidth      =   11445
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexAvios 
      Height          =   3795
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11430
      _ExtentX        =   20161
      _ExtentY        =   6694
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
      ImagePicture1   =   "frmAvios_Variante.frx":0000
      ImagePicture2   =   "frmAvios_Variante.frx":0112
      ImagePicture3   =   "frmAvios_Variante.frx":042C
      RowHeaders      =   -1  'True
      DataMode        =   1
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      GridLines       =   1
      BackColorBkg    =   -2147483628
      ColumnHeaderHeight=   285
      ColumnsCount    =   14
      Column(1)       =   "frmAvios_Variante.frx":0746
      Column(2)       =   "frmAvios_Variante.frx":08D6
      Column(3)       =   "frmAvios_Variante.frx":0A2A
      Column(4)       =   "frmAvios_Variante.frx":0B66
      Column(5)       =   "frmAvios_Variante.frx":0CBE
      Column(6)       =   "frmAvios_Variante.frx":0E12
      Column(7)       =   "frmAvios_Variante.frx":0F7A
      Column(8)       =   "frmAvios_Variante.frx":10D2
      Column(9)       =   "frmAvios_Variante.frx":122E
      Column(10)      =   "frmAvios_Variante.frx":138E
      Column(11)      =   "frmAvios_Variante.frx":14BE
      Column(12)      =   "frmAvios_Variante.frx":1562
      Column(13)      =   "frmAvios_Variante.frx":167A
      Column(14)      =   "frmAvios_Variante.frx":17BA
      SortKeysCount   =   1
      SortKey(1)      =   "frmAvios_Variante.frx":185E
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmAvios_Variante.frx":18C6
      FormatStyle(2)  =   "frmAvios_Variante.frx":19A6
      FormatStyle(3)  =   "frmAvios_Variante.frx":1ACE
      FormatStyle(4)  =   "frmAvios_Variante.frx":1B7E
      FormatStyle(5)  =   "frmAvios_Variante.frx":1C32
      FormatStyle(6)  =   "frmAvios_Variante.frx":1D0A
      FormatStyle(7)  =   "frmAvios_Variante.frx":1DC2
      ImageCount      =   3
      ImagePicture(1) =   "frmAvios_Variante.frx":1E6E
      ImagePicture(2) =   "frmAvios_Variante.frx":1F80
      ImagePicture(3) =   "frmAvios_Variante.frx":229A
      PrinterProperties=   "frmAvios_Variante.frx":25B4
   End
   Begin GridEX20.GridEX gexProveedorF1 
      Height          =   1605
      Left            =   2850
      TabIndex        =   1
      Top             =   330
      Visible         =   0   'False
      Width           =   3195
      _ExtentX        =   5636
      _ExtentY        =   2831
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigatorString=   "Registro:|de"
      HoldSortSettings=   -1  'True
      BoundColumnIndex=   "Cod_Proveedor"
      ReplaceColumnIndex=   "des_proveedor"
      GridLineStyle   =   2
      ActAsDropDown   =   -1  'True
      ColumnAutoResize=   -1  'True
      HideSelection   =   2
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
      ImagePicture1   =   "frmAvios_Variante.frx":2784
      ImagePicture2   =   "frmAvios_Variante.frx":2896
      ImagePicture3   =   "frmAvios_Variante.frx":2BB0
      DataMode        =   1
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      GridLines       =   1
      BackColorBkg    =   -2147483628
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmAvios_Variante.frx":2ECA
      Column(2)       =   "frmAvios_Variante.frx":302A
      SortKeysCount   =   1
      SortKey(1)      =   "frmAvios_Variante.frx":3166
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmAvios_Variante.frx":31CE
      FormatStyle(2)  =   "frmAvios_Variante.frx":32AE
      FormatStyle(3)  =   "frmAvios_Variante.frx":33D6
      FormatStyle(4)  =   "frmAvios_Variante.frx":3486
      FormatStyle(5)  =   "frmAvios_Variante.frx":353A
      FormatStyle(6)  =   "frmAvios_Variante.frx":3612
      FormatStyle(7)  =   "frmAvios_Variante.frx":36CA
      ImageCount      =   3
      ImagePicture(1) =   "frmAvios_Variante.frx":3776
      ImagePicture(2) =   "frmAvios_Variante.frx":3888
      ImagePicture(3) =   "frmAvios_Variante.frx":3BA2
      PrinterProperties=   "frmAvios_Variante.frx":3EBC
   End
End
Attribute VB_Name = "frmAvios_Variante"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vNumCotizacion As Long
Public vCod_Item As String
Public scod_variante As String

Private Sub Form_Load()
Dim S As String
Dim RsUp As New ADODB.Recordset
    RsUp.ActiveConnection = cCONNECT
    RsUp.CursorType = adOpenStatic
    RsUp.CursorLocation = adUseClient
    RsUp.LockType = adLockReadOnly
  
    'RsUp.Open "EXEC TG_SM_Avios_Cotizacion_Variante " & vNumCotizacion & ",'" & scod_variante & "'"
'*'InitGridEx Me.gexProveedorF1, "LG_PROVEEDOR"

'S = "select A.cod_item,des_item,cod_UniMed,rep_predolar,rea_predolar,Pre_UltComp, B.Cod_MonUltComp, a.Rea_PreDolar_Kilo , a.Rea_Prendas_Kilo,  B.COD_ORIGEN,B.Ser_OrdComp + '-' + B.Cod_OrdComp as OC, C.Cod_Proveedor " & _
'    "FROM tg_cotizacion_items A,LG_item B, LG_ordcomp C " & _
'    "WHERE A.cod_item=B.cod_item AND B.Ser_OrdComp+B.Cod_OrdComp *=C.Ser_OrdComp+C.Cod_OrdComp AND A.num_solicitud_cons=" & vNumCotizacion & ""
'
'
'

S = "EXEC TG_SM_Avios_Cotizacion_Variante $ ,'$' ,'$'"
S = VBsprintf(S, vNumCotizacion, scod_variante, vCod_Item)

Set gexAvios.ADORecordset = CargarRecordSetDesconectado(S, cCONNECT)

''''InitGridEx gexAvios, S

'*'Set gexAvios.Columns("Cod_Proveedor").DropDownControl = Me.gexProveedorF1.object

Set RsUp = Nothing
End Sub

'Private Sub Form_Resize()
'    gexAvios.Top = 0
'    gexAvios.Left = 0
'    gexAvios.Width = ScaleWidth
'    gexAvios.Height = ScaleHeight
'End Sub

Private Sub gexAvios_DblClick()
Dim vRow As Long
Dim sFamilia  As String
Dim sEnKilos As String

If gexAvios.RowCount = 0 Then Exit Sub
    vRow = gexAvios.Row
    With frmModAvios_Variante
        .vTipoAvios = "E"
        .vNumCotizacion = Me.vNumCotizacion
        .vmarCodigo = gexAvios.Value(gexAvios.Columns("cod_Item").Index)
        .vmarDescripcion = gexAvios.Value(gexAvios.Columns("des_item").Index)
        .vmarPrecioReal = gexAvios.Value(gexAvios.Columns("rea_predolar").Index)
        .scod_variante = scod_variante
        
        sFamilia = DevuelveCampo("SELECT cod_famitem FROM LG_ITEM WHERE COD_ITEM= '" & .vmarCodigo & "'", cCONNECT)
        sEnKilos = DevuelveCampo("SELECT FLG_CONTROLPRENDASKILOS  FROM LG_FAMITE  WHERE cod_famitem = '" & sFamilia & "'", cCONNECT)
        
        If sEnKilos = "S" Then
            .fraKilos.Visible = True
            .txtRea_PreDolar_Kilo = gexAvios.Value(gexAvios.Columns("Rea_PreDolar_Kilo").Index)
            .txtRea_Prendas_Kilo = gexAvios.Value(gexAvios.Columns("Rea_Prendas_Kilo").Index)
        Else
            .fraKilos.Visible = False
            .txtRea_PreDolar_Kilo = 0
            .txtRea_Prendas_Kilo = 0
            
        End If
        
        .Show 1
        'RefreshGridEx gexAvios
        
        Dim S As String
'        S = "EXEC TG_SM_Avios_Cotizacion '$' ,'$' "
'        S = VBsprintf(S, vNumCotizacion, vCod_Item)
'        Set gexAvios.ADORecordset = CargarRecordSetDesconectado(S, cCONNECT)
        
        
        S = "EXEC TG_SM_Avios_Cotizacion_Variante $ ,'$' ,'$'"
        S = VBsprintf(S, vNumCotizacion, scod_variante, vCod_Item)

        Set gexAvios.ADORecordset = CargarRecordSetDesconectado(S, cCONNECT)
        
    End With
gexAvios.Row = vRow
End Sub

Private Sub gexAvios_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then gexAvios_DblClick
End Sub
