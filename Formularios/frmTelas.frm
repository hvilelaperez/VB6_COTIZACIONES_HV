VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmTelas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Listado de Telas"
   ClientHeight    =   5145
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12825
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5145
   ScaleWidth      =   12825
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2040
      TabIndex        =   1
      Top             =   4380
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   900
      Custom          =   $"frmTelas.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX gexTela 
      Height          =   4095
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   12735
      _ExtentX        =   22463
      _ExtentY        =   7223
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
      ImagePicture1   =   "frmTelas.frx":024B
      ImagePicture2   =   "frmTelas.frx":035D
      ImagePicture3   =   "frmTelas.frx":0677
      RowHeaders      =   -1  'True
      DataMode        =   1
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      GridLines       =   1
      BackColorBkg    =   -2147483628
      ColumnHeaderHeight=   285
      ColumnsCount    =   12
      Column(1)       =   "frmTelas.frx":0991
      Column(2)       =   "frmTelas.frx":0B21
      Column(3)       =   "frmTelas.frx":0C75
      Column(4)       =   "frmTelas.frx":0DC1
      Column(5)       =   "frmTelas.frx":0EFD
      Column(6)       =   "frmTelas.frx":1049
      Column(7)       =   "frmTelas.frx":119D
      Column(8)       =   "frmTelas.frx":1309
      Column(9)       =   "frmTelas.frx":1475
      Column(10)      =   "frmTelas.frx":15B9
      Column(11)      =   "frmTelas.frx":16FD
      Column(12)      =   "frmTelas.frx":183D
      SortKeysCount   =   1
      SortKey(1)      =   "frmTelas.frx":1995
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmTelas.frx":19FD
      FormatStyle(2)  =   "frmTelas.frx":1ADD
      FormatStyle(3)  =   "frmTelas.frx":1C05
      FormatStyle(4)  =   "frmTelas.frx":1CB5
      FormatStyle(5)  =   "frmTelas.frx":1D69
      FormatStyle(6)  =   "frmTelas.frx":1E41
      FormatStyle(7)  =   "frmTelas.frx":1EF9
      ImageCount      =   3
      ImagePicture(1) =   "frmTelas.frx":1FA5
      ImagePicture(2) =   "frmTelas.frx":20B7
      ImagePicture(3) =   "frmTelas.frx":23D1
      PrinterProperties=   "frmTelas.frx":26EB
   End
End
Attribute VB_Name = "frmTelas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vNumCotizacion As Long
Public mvarCod_EstPro, mvarCod_Version As String

Private Sub Form_Load()
Call CARGA_GRID
End Sub

Sub ConfigurarGrid()
'    gexTela.Columns("codigo").Width = 900
'    gexTela.Columns("descripcion").Width = 2000
'    gexTela.Columns("Gramaje (gr/mt)").Width = 1300
'    gexTela.Columns("Ancho (Mt)").Width = 1000
'
'    gexTela.Columns("Costo Real").CellStyle = "Total"
    
    gexTela.Columns("Cod_tela").Caption = "Codigo"
    gexTela.Columns("Des_Tela").Caption = "Tela"
        
    
    gexTela.Columns("por_merma_tej").Caption = "% Merma Tejido"
    gexTela.Columns("por_merma_tinto").Caption = "% Merma Teñido"
    gexTela.Columns("por_merma_tintoHil").Caption = "% Merma Teñido Hilo"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "PROCESOS"
        frmProcesos.mvarCod_tela = Trim(gexTela.Value(gexTela.Columns("cod_tela").Index))
        frmProcesos.vNumCotizacion = Trim(Me.vNumCotizacion)
        frmProcesos.vCod_EstPro = mvarCod_EstPro
        frmProcesos.vCod_Version = mvarCod_Version
        frmProcesos.Show 1
        CARGA_GRID
        'RefreshGridEx gexTela
    Case "ACTUALIZARDATOS"
        Load frmModTelasMontos
        With frmModTelasMontos
            .vCod_EstPro = mvarCod_EstPro
            .vCod_Version = mvarCod_Version
            .Caption = Trim(gexTela.Value(gexTela.Columns("cod_tela").Index)) & "-" & Trim(gexTela.Value(gexTela.Columns("des_tela").Index))
            .vNumCotizacion = Trim(Me.vNumCotizacion)
            .txtCodRuta = Trim(gexTela.Value(gexTela.Columns("cod_ruta").Index))
            .txtruta.Text = Trim(gexTela.Value(gexTela.Columns("des_ruta").Index))
            .vmarCod_Telas = Trim(gexTela.Value(gexTela.Columns("cod_tela").Index))
            .vCod_Comb = Trim(gexTela.Value(gexTela.Columns("Cod_Comb").Index))
            .vDes_Comb = Trim(gexTela.Value(gexTela.Columns("Des_Comb").Index))
            .Cod_Ruta = Trim(gexTela.Value(gexTela.Columns("cod_ruta").Index))
            
            .vmarDes_tela = Trim(gexTela.Value(gexTela.Columns("des_tela").Index))
            .vmarMTej = gexTela.Value(gexTela.Columns("por_merma_tej").Index)
            .vmarMTen = gexTela.Value(gexTela.Columns("por_merma_tinto").Index)
            .vmarMTenHil = gexTela.Value(gexTela.Columns("por_merma_tintoHil").Index)
            .vmarPrecioTej = gexTela.Value(gexTela.Columns("costo_tejido").Index)
            .vmarPrecioTen = gexTela.Value(gexTela.Columns("costo_tinto").Index)
            .vmarPrecioTenHilo = gexTela.Value(gexTela.Columns("costo_tinto_hil").Index)
            .vmarGramaje_Cotizado = gexTela.Value(gexTela.Columns("Gramaje_Cotizado").Index)
            .vmarAncho_cotizado = gexTela.Value(gexTela.Columns("Ancho_Cotizado").Index)
            
            .vmarEvaluaTipoMerma = UCase$(gexTela.Value(gexTela.Columns("EvaluaTipoMerma").Index))
            .vmarTip_Merma_Tela_Acabada = gexTela.Value(gexTela.Columns("Tip_Merma_Tela_Acabada").Index)
            .vmardes_Merma_Tela_Acabada = gexTela.Value(gexTela.Columns("des_Merma_Tela_Acabada").Index)
            .solicitud = gexTela.Value(gexTela.Columns("num_solicitud_cons").Index)
            .TxtCotizado_Teorico_Tejido = gexTela.Value(gexTela.Columns("Cotizado_Tejido").Index)
            .CargaDatos
            .Show 1
        End With
        Dim dprecio As Double
        
        'dprecio = DevuelveCampo("select isnull(costo_kilo_calculado,0) from TG_COTIZACION_ESTILOSPROPIOS_TELAS where num_solicitud_cons = " & CStr(Me.vNumCotizacion) & " and Cod_Estpro='" & mvarCod_EstPro & "' and Cod_Version='" & mvarCod_Version & "' and cod_tela = '" & Trim(gexTela.Value(gexTela.Columns("cod_tela").Index)) & "' AND COD_COMB ='" & Trim(gexTela.Value(gexTela.Columns("Cod_Comb").Index)) & "' and cod_ruta ='" & Trim(gexTela.Value(gexTela.Columns("cod_ruta").Index)) & "'", cCONNECT)
        dprecio = DevuelveCampo("select DBO.FN_DEVUELVECOSTOKILOESTPROTELA(" & CStr(Me.vNumCotizacion) & ",'" & mvarCod_EstPro & "','" & mvarCod_Version & "','" & Trim(gexTela.Value(gexTela.Columns("cod_tela").Index)) & "','" & Trim(gexTela.Value(gexTela.Columns("Cod_Comb").Index)) & "','" & Trim(gexTela.Value(gexTela.Columns("cod_ruta").Index)) & "')", cCONNECT)
        
        ExecuteSQL cCONNECT, "EXEC UP_ACT_COTIZACION_COSTO_TELAS " & Trim(Me.vNumCotizacion) & ",'" & mvarCod_EstPro & "','" & mvarCod_Version & "','" & Trim(gexTela.Value(gexTela.Columns("cod_tela").Index)) & "'," & CStr(dprecio) & ",'" & Trim(gexTela.Value(gexTela.Columns("Cod_Comb").Index)) & "','" & Trim(gexTela.Value(gexTela.Columns("cod_ruta").Index)) & "'"
        
        Set frmModTelasMontos = Nothing
        CARGA_GRID
        'RefreshGridEx gexTela
    Case "HILADOS"
        frmHilTel.vCodTela = Trim(gexTela.Value(gexTela.Columns("cod_tela").Index))
        frmHilTel.vNumCotizacion = Trim(Me.vNumCotizacion)
        frmHilTel.vCod_EstPro = mvarCod_EstPro
        frmHilTel.vCod_Version = mvarCod_Version
        frmHilTel.vCod_Comb = Trim(gexTela.Value(gexTela.Columns("Cod_Comb").Index))
        frmHilTel.CARGA_DATOS
        frmHilTel.Show 1
        Set frmHilTel = Nothing
        
     Case "RUTATELA"
        frmRutaTela.sCodTela = Trim(gexTela.Value(gexTela.Columns("cod_tela").Index))
        frmRutaTela.sCombinacion = Trim(gexTela.Value(gexTela.Columns("cod_comb").Index))
        frmRutaTela.sRuta = Trim(gexTela.Value(gexTela.Columns("cod_ruta").Index))
        frmRutaTela.CARGA_DATOS
        frmRutaTela.Show 1
        Set frmRutaTela = Nothing
        
     Case "VERCOTIZ"
        FrmVerCotizacionTejido.sCodTela = Trim(gexTela.Value(gexTela.Columns("cod_tela").Index))
        FrmVerCotizacionTejido.sCombinacion = Trim(gexTela.Value(gexTela.Columns("cod_comb").Index))
        FrmVerCotizacionTejido.CARGA_DATOS
        FrmVerCotizacionTejido.Show 1
        Set FrmVerCotizacionTejido = Nothing
    
    Case "ELIMTELA"
        
        Call ELIMINAR_TELA
        
    Case "SALIR"
        Unload Me
End Select
End Sub

Public Sub ELIMINAR_TELA()
On Error GoTo hand
    Dim rs As New ADODB.Recordset
    Dim StrSQL As String
    
    If (MsgBox("Desea Eliminar el Registro", vbYesNo, "Confirmacion")) = vbYes Then
        
        StrSQL = "TG_ELIMINA_TELA_RUTA_DE_COTIZACION '" & vNumCotizacion & "','" & mvarCod_EstPro & "','" & mvarCod_Version & "','" & gexTela.Value(gexTela.Columns("Cod_Tela").Index) & "','" & gexTela.Value(gexTela.Columns("Cod_Comb").Index) & "','" & gexTela.Value(gexTela.Columns("Cod_Ruta").Index) & "'"
        Call ExecuteSQL(cCONNECT, StrSQL)
        
        MsgBox "Se elimino satisfactoriamente", vbInformation, "Cotizacion"
        
    End If
 
Exit Sub
hand:
    
    MsgBox Err.Description, vbCritical, "Mensaje del Sistema"
End Sub

Private Sub gexTela_DblClick()
Dim vRow As Long
    vRow = gexTela.Row
    With frmModTela
        .vNumCotizacion = Trim(Me.vNumCotizacion)
        .vCod_EstPro = mvarCod_EstPro
        .vCod_Version = mvarCod_Version
        .vmarCod_Tela = Trim(gexTela.Value(gexTela.Columns("cod_tela").Index))
        .vmarDes_tela = Trim(gexTela.Value(gexTela.Columns("des_tela").Index))
        .vmarPrecioReal = gexTela.Value(gexTela.Columns("costo_kilo").Index)
        .vCod_Comb = gexTela.Value(gexTela.Columns("COD_COMB").Index)
        .vCod_Ruta = gexTela.Value(gexTela.Columns("COD_RUTA").Index)
        .Show 1
        CARGA_GRID
        'RefreshGridEx gexTela
    End With
    gexTela.Row = vRow
End Sub

'Private Sub ActualizaCostoReal()
'On Error GoTo UpdateError
'Dim RS As New ADODB.Recordset
'    RS.ActiveConnection = cCONNECT
'    RS.CursorType = adOpenStatic
'    RS.CursorLocation = adUseClient
'    RS.LockType = adLockReadOnly
'
'    RS.Open "EXEC UP_ACT_COTIZACION_COSTO_TELAS " & vNumCotizacion & ",'" & gexTela.Value(1) & "'," & gexTela.Value(7) & ""
'
'    MsgBox "Se realizó la actualización satisfactoriamente", vbInformation, Me.Caption
'    Exit Sub
'UpdateError:
'    Set RS = Nothing
'    MsgBox "Ocurrió un error al actualizar", vbCritical, Me.Caption
'End Sub

Private Sub gexTela_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        gexTela_DblClick
    End If
End Sub

Sub CARGA_GRID()
Dim S As String
Dim RsUp As New ADODB.Recordset
    RsUp.ActiveConnection = cCONNECT
    RsUp.CursorType = adOpenStatic
    RsUp.CursorLocation = adUseClient
    RsUp.LockType = adLockReadOnly
    
    
    RsUp.Open "EXEC SM_BUSCA_COTIZACION_TELAS " & vNumCotizacion & ",'" & mvarCod_EstPro & "','" & mvarCod_Version & "'"
    
    S = "EXEC UP_SEL_COTIZACION_TELA_COTIZACION " & vNumCotizacion & ",'" & mvarCod_EstPro & "','" & mvarCod_Version & "'"
    Set gexTela.ADORecordset = CargarRecordSetDesconectado(S, cCONNECT)
    ConfigurarGrid
'S = "select A.cod_tela,des_tela,Gramaje_Acab,Ancho_Acab,por_merma_tej,por_merma_tinto,por_merma_tintoHil,costo_kilo_calculado,costo_kilo,costo_tejido,costo_tinto,costo_tinto_hil " & _
'    "FROM tg_cotizacion_telas A,tx_tela B " & _
'    "WHERE A.cod_tela=B.cod_tela AND A.num_solicitud_cons=" & vNumCotizacion & ""
'
'InitGridEx gexTela, S
    Set RsUp = Nothing
End Sub

