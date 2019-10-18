VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmAviosGenericos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Listado de Avios Genéricos"
   ClientHeight    =   3570
   ClientLeft      =   3180
   ClientTop       =   4470
   ClientWidth     =   9270
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3570
   ScaleWidth      =   9270
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1110
      Left            =   8010
      TabIndex        =   1
      Top             =   0
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   1958
      Custom          =   $"frmAviosGenericos.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX gexAvios 
      Height          =   3525
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7995
      _ExtentX        =   14102
      _ExtentY        =   6218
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
      ImagePicture1   =   "frmAviosGenericos.frx":0090
      ImagePicture2   =   "frmAviosGenericos.frx":01A2
      ImagePicture3   =   "frmAviosGenericos.frx":04BC
      RowHeaders      =   -1  'True
      DataMode        =   1
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      GridLines       =   1
      BackColorBkg    =   -2147483628
      ColumnHeaderHeight=   285
      ColumnsCount    =   5
      Column(1)       =   "frmAviosGenericos.frx":07D6
      Column(2)       =   "frmAviosGenericos.frx":090A
      Column(3)       =   "frmAviosGenericos.frx":0A46
      Column(4)       =   "frmAviosGenericos.frx":0B86
      Column(5)       =   "frmAviosGenericos.frx":0CD2
      SortKeysCount   =   1
      SortKey(1)      =   "frmAviosGenericos.frx":0E0E
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmAviosGenericos.frx":0E76
      FormatStyle(2)  =   "frmAviosGenericos.frx":0F56
      FormatStyle(3)  =   "frmAviosGenericos.frx":107E
      FormatStyle(4)  =   "frmAviosGenericos.frx":112E
      FormatStyle(5)  =   "frmAviosGenericos.frx":11E2
      FormatStyle(6)  =   "frmAviosGenericos.frx":12BA
      FormatStyle(7)  =   "frmAviosGenericos.frx":1372
      ImageCount      =   3
      ImagePicture(1) =   "frmAviosGenericos.frx":141E
      ImagePicture(2) =   "frmAviosGenericos.frx":1530
      ImagePicture(3) =   "frmAviosGenericos.frx":184A
      PrinterProperties=   "frmAviosGenericos.frx":1B64
   End
End
Attribute VB_Name = "frmAviosGenericos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vNumCotizacion As Long
Public vCod_CompEst As String

Private Sub Form_Load()
FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
cargar 1
End Sub


Private Sub cargar( _
    ByVal opcion As Integer _
    )

Dim S As String
Dim RsUp As New ADODB.Recordset

    RsUp.ActiveConnection = cCONNECT
    RsUp.CursorType = adOpenStatic
    RsUp.CursorLocation = adUseClient
    RsUp.LockType = adLockReadOnly
    
    If opcion = 1 Then RsUp.Open "EXEC SM_BUSCA_COTIZACION_AVIOS_GENERICOS " & vNumCotizacion

'S = "select a.Cod_CompEst,des_compest,a.cod_estpro,Rea_PreDolar,Cod_UniMed " & _
'    "from tg_cotizacion_avios_genericos a, es_compest b " & _
'    "Where A.cod_compest = B.cod_compest And a.num_solicitud_cons = " & vNumCotizacion

'InitGridEx gexAvios, S

S = "EXEC TG_COTIZACIONES_MUESTRA_AVIOS_ESPECIFICOS '$' ,'$' "
S = VBsprintf(S, vNumCotizacion, vCod_CompEst)

Set gexAvios.ADORecordset = CargarRecordSetDesconectado(S, cCONNECT)

Set RsUp = Nothing
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ELIMINAR"
            ELIMINAR
        Case "SALIR"
            Unload Me
    End Select
End Sub



Private Sub ELIMINAR()
On Error GoTo ERR_ELIMINAR
Dim strSQL As String

If gexAvios.RowCount = 0 Then Exit Sub
If Trim(vNumCotizacion) = "" Then Exit Sub

If MsgBox("Esta seguro de eliminar el registro seleccionado ?", vbYesNo) = vbYes Then
    strSQL = "EXEC TG_BORRAR_COTIZACION_AVIOS_GENERICOS " & vNumCotizacion & ",'" & gexAvios.Value(gexAvios.Columns("Cod_EstPro").Index) & "','" & gexAvios.Value(gexAvios.Columns("Cod_CompEst").Index) & "'"
        
    ExecuteSQL cCONNECT, strSQL
    
    MsgBox "Se eliminó correctamente"
    
    cargar 0
End If

Exit Sub
ERR_ELIMINAR:
    MsgBox Err.Description
End Sub

Private Sub gexAvios_DblClick()
Dim vRow As Long
Dim S As String
Dim sFamilia As String
Dim sEnKilos  As String

If gexAvios.RowCount = 0 Then Exit Sub
    vRow = gexAvios.Row
    With frmModAvios
        .vTipoAvios = "G"
        .vNumCotizacion = Me.vNumCotizacion
        .vmarCodEstPro = gexAvios.Value(gexAvios.Columns("Cod_EstPro").Index)
        .vmarCodigo = gexAvios.Value(gexAvios.Columns("Cod_CompEst").Index)
        .vmarDescripcion = gexAvios.Value(gexAvios.Columns("des_compest").Index)
        .vmarPrecioReal = gexAvios.Value(gexAvios.Columns("Rea_PreDolar").Index)
        .Show 1
            
        
        S = "EXEC TG_COTIZACIONES_MUESTRA_AVIOS_ESPECIFICOS '$' ,'$' "
        S = VBsprintf(S, vNumCotizacion, vCod_CompEst)
        
        Set gexAvios.ADORecordset = CargarRecordSetDesconectado(S, cCONNECT)
    End With
gexAvios.Row = vRow
End Sub

Private Sub gexAvios_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then gexAvios_DblClick
End Sub

