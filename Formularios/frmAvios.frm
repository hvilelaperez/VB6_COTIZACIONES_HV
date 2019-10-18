VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmAvios 
   Caption         =   "Listado de Avios Específicos"
   ClientHeight    =   4515
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11505
   LinkTopic       =   "Form1"
   ScaleHeight     =   4515
   ScaleWidth      =   11505
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   495
      Left            =   10200
      TabIndex        =   2
      Top             =   3960
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   873
      Custom          =   "0~0~COTIZADOUDP~Verdadero~Verdadero~&Ver Precios Cotizados UDP~0~0~1~~0~Falso~Falso~&Ver Precios Cotizados UDP~"
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   490
      ControlSeparator=   110
   End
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
      ImagePicture1   =   "frmAvios.frx":0000
      ImagePicture2   =   "frmAvios.frx":0112
      ImagePicture3   =   "frmAvios.frx":042C
      RowHeaders      =   -1  'True
      DataMode        =   1
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      GridLines       =   1
      BackColorBkg    =   -2147483628
      ColumnHeaderHeight=   285
      ColumnsCount    =   14
      Column(1)       =   "frmAvios.frx":0746
      Column(2)       =   "frmAvios.frx":08D6
      Column(3)       =   "frmAvios.frx":0A2A
      Column(4)       =   "frmAvios.frx":0B66
      Column(5)       =   "frmAvios.frx":0CBE
      Column(6)       =   "frmAvios.frx":0E12
      Column(7)       =   "frmAvios.frx":0F7A
      Column(8)       =   "frmAvios.frx":10D2
      Column(9)       =   "frmAvios.frx":122E
      Column(10)      =   "frmAvios.frx":138E
      Column(11)      =   "frmAvios.frx":14BE
      Column(12)      =   "frmAvios.frx":1562
      Column(13)      =   "frmAvios.frx":167A
      Column(14)      =   "frmAvios.frx":17BA
      SortKeysCount   =   1
      SortKey(1)      =   "frmAvios.frx":185E
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmAvios.frx":18C6
      FormatStyle(2)  =   "frmAvios.frx":19A6
      FormatStyle(3)  =   "frmAvios.frx":1ACE
      FormatStyle(4)  =   "frmAvios.frx":1B7E
      FormatStyle(5)  =   "frmAvios.frx":1C32
      FormatStyle(6)  =   "frmAvios.frx":1D0A
      FormatStyle(7)  =   "frmAvios.frx":1DC2
      ImageCount      =   3
      ImagePicture(1) =   "frmAvios.frx":1E6E
      ImagePicture(2) =   "frmAvios.frx":1F80
      ImagePicture(3) =   "frmAvios.frx":229A
      PrinterProperties=   "frmAvios.frx":25B4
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
      ImagePicture1   =   "frmAvios.frx":2784
      ImagePicture2   =   "frmAvios.frx":2896
      ImagePicture3   =   "frmAvios.frx":2BB0
      DataMode        =   1
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      GridLines       =   1
      BackColorBkg    =   -2147483628
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmAvios.frx":2ECA
      Column(2)       =   "frmAvios.frx":302A
      SortKeysCount   =   1
      SortKey(1)      =   "frmAvios.frx":3166
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmAvios.frx":31CE
      FormatStyle(2)  =   "frmAvios.frx":32AE
      FormatStyle(3)  =   "frmAvios.frx":33D6
      FormatStyle(4)  =   "frmAvios.frx":3486
      FormatStyle(5)  =   "frmAvios.frx":353A
      FormatStyle(6)  =   "frmAvios.frx":3612
      FormatStyle(7)  =   "frmAvios.frx":36CA
      ImageCount      =   3
      ImagePicture(1) =   "frmAvios.frx":3776
      ImagePicture(2) =   "frmAvios.frx":3888
      ImagePicture(3) =   "frmAvios.frx":3BA2
      PrinterProperties=   "frmAvios.frx":3EBC
   End
End
Attribute VB_Name = "frmAvios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vNumCotizacion As Long
Public mvarCod_EstPro, mvarCod_Version As String
Public vCod_Item As String

Private Sub Form_Load()
Dim S As String
Dim RsUp As New ADODB.Recordset
    RsUp.ActiveConnection = cCONNECT
    RsUp.CursorType = adOpenStatic
    RsUp.CursorLocation = adUseClient
    RsUp.LockType = adLockReadOnly
  
    RsUp.Open "EXEC SM_BUSCA_COTIZACION_AVIOS " & vNumCotizacion & ",'" & mvarCod_EstPro & "','" & mvarCod_Version & "'"
'*'InitGridEx Me.gexProveedorF1, "LG_PROVEEDOR"

'S = "select A.cod_item,des_item,cod_UniMed,rep_predolar,rea_predolar,Pre_UltComp, B.Cod_MonUltComp, a.Rea_PreDolar_Kilo , a.Rea_Prendas_Kilo,  B.COD_ORIGEN,B.Ser_OrdComp + '-' + B.Cod_OrdComp as OC, C.Cod_Proveedor " & _
'    "FROM tg_cotizacion_items A,LG_item B, LG_ordcomp C " & _
'    "WHERE A.cod_item=B.cod_item AND B.Ser_OrdComp+B.Cod_OrdComp *=C.Ser_OrdComp+C.Cod_OrdComp AND A.num_solicitud_cons=" & vNumCotizacion & ""
'
'
'

S = "EXEC TG_SM_Avios_Cotizacion '$' ,'$' "
S = VBsprintf(S, vNumCotizacion, vCod_Item)

Set gexAvios.ADORecordset = CargarRecordSetDesconectado(S, cCONNECT)

''''InitGridEx gexAvios, S

'*'Set gexAvios.Columns("Cod_Proveedor").DropDownControl = Me.gexProveedorF1.object

Set RsUp = Nothing
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "COTIZADOUDP"
            
            FrmVer_Precio_Cotizado_UDP.varCod_item = gexAvios.Value(gexAvios.Columns("cod_Item").Index)
            FrmVer_Precio_Cotizado_UDP.CARGAR_DATOS
            If FrmVer_Precio_Cotizado_UDP.GridEX1.RowCount > 0 Then
                FrmVer_Precio_Cotizado_UDP.Show 1
            Else
                MsgBox "No Existen Registros"
            End If
            
            
    End Select
    
End Sub

'Private Sub Form_Resize()
'    gexAvios.Top = 0
'    gexAvios.Left = 0
'    gexAvios.Width = ScaleWidth
'    gexAvios.Height = ScaleHeight
'End Sub

Private Sub gexAvios_DblClick()
On Error GoTo errCARGAR
Dim vRow As Long
Dim sFamilia  As String
Dim sEnKilos As String

If gexAvios.RowCount = 0 Then Exit Sub
    vRow = gexAvios.Row
    With frmModAvios
        .vTipoAvios = "E"
        .vNumCotizacion = Me.vNumCotizacion
        .vmarCodigo = gexAvios.Value(gexAvios.Columns("cod_Item").Index)
        .vmarDescripcion = gexAvios.Value(gexAvios.Columns("des_item").Index)
        .vmarPrecioReal = gexAvios.Value(gexAvios.Columns("rea_predolar").Index)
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
        S = "EXEC TG_SM_Avios_Cotizacion '$' ,'$' "
        S = VBsprintf(S, vNumCotizacion, vCod_Item)
        Set gexAvios.ADORecordset = CargarRecordSetDesconectado(S, cCONNECT)
        'Set gexAvios.Columns("Cod_Proveedor").DropDownControl = Me.gexProveedorF1.object
        
    End With
gexAvios.Row = vRow

Exit Sub
errCARGAR:
    MsgBox Err.Description, vbCritical, "CARGAR"
End Sub

Private Sub gexAvios_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then gexAvios_DblClick
End Sub
