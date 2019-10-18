VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmProcesos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Procesos"
   ClientHeight    =   3765
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8700
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3765
   ScaleWidth      =   8700
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexProceso 
      Height          =   3735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   6588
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
      ImagePicture1   =   "frmProcesos.frx":0000
      ImagePicture2   =   "frmProcesos.frx":0112
      ImagePicture3   =   "frmProcesos.frx":042C
      RowHeaders      =   -1  'True
      DataMode        =   1
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      GridLines       =   1
      BackColorBkg    =   -2147483628
      ColumnHeaderHeight=   285
      ColumnsCount    =   6
      Column(1)       =   "frmProcesos.frx":0746
      Column(2)       =   "frmProcesos.frx":08DE
      Column(3)       =   "frmProcesos.frx":0A3A
      Column(4)       =   "frmProcesos.frx":0C96
      Column(5)       =   "frmProcesos.frx":0DC2
      Column(6)       =   "frmProcesos.frx":0F1A
      SortKeysCount   =   1
      SortKey(1)      =   "frmProcesos.frx":1066
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmProcesos.frx":10CE
      FormatStyle(2)  =   "frmProcesos.frx":11AE
      FormatStyle(3)  =   "frmProcesos.frx":12D6
      FormatStyle(4)  =   "frmProcesos.frx":1386
      FormatStyle(5)  =   "frmProcesos.frx":143A
      FormatStyle(6)  =   "frmProcesos.frx":1512
      FormatStyle(7)  =   "frmProcesos.frx":15CA
      ImageCount      =   3
      ImagePicture(1) =   "frmProcesos.frx":1676
      ImagePicture(2) =   "frmProcesos.frx":1788
      ImagePicture(3) =   "frmProcesos.frx":1AA2
      PrinterProperties=   "frmProcesos.frx":1DBC
   End
End
Attribute VB_Name = "frmProcesos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mvarCod_tela As String
Public vNumCotizacion As Integer
Public vCod_EstPro As String
Public vCod_Version As String
Dim Rs_Proceso As ADODB.Recordset
Private Sub CargaGrilla()
Dim S As String

Set Rs_Proceso = New ADODB.Recordset

    Set Rs_Proceso = New ADODB.Recordset
    Rs_Proceso.ActiveConnection = cCONNECT
    Rs_Proceso.CursorType = adOpenStatic
    Rs_Proceso.CursorLocation = adUseClient
    Rs_Proceso.LockType = adLockReadOnly
    
    Rs_Proceso.Open "EXEC SP_COTIZACION_VER_PROCESOSTEX " & vNumCotizacion & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & mvarCod_tela & "'", cCONNECT, adOpenStatic
    
    If Rs_Proceso.RecordCount > 0 Then
        Set gexProceso.ADORecordset = Rs_Proceso
    End If
End Sub
Private Sub Form_Load()
Call CargaGrilla
'Dim S As String
'
'Set Rs_Proceso = New ADODB.Recordset
'
'    Set Rs_Proceso = New ADODB.Recordset
'    Rs_Proceso.ActiveConnection = cCONNECT
'    Rs_Proceso.CursorType = adOpenStatic
'    Rs_Proceso.CursorLocation = adUseClient
'    Rs_Proceso.LockType = adLockReadOnly
'
''S = "select A.cod_ProTex,des_protex,por_merma,A.Rep_Predolar,A.Rea_Predolar,a.tip_precio " & _
''    "from Tg_Cotizacion_ProcesosTex A " & _
''    "inner join tx_procesos B ON(A.cod_Protex=B.cod_ProTex) " & _
''    "WHERE A.cod_tela='" & mvarCod_tela & "' AND A.num_solicitud_cons=" & vNumCotizacion & ""
'
'
'
'    Rs_Proceso.Open "EXEC SP_COTIZACION_VER_PROCESOSTEX " & vNumCotizacion & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & mvarCod_tela & "'", cCONNECT, adOpenStatic
'
'    If Rs_Proceso.RecordCount > 0 Then
'        Set gexProceso.ADORecordset = Rs_Proceso
'    End If
''S = "EXEC SP_COTIZACION_VER_PROCESOSTEX " & vNumCotizacion & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & mvarCod_tela & "'"
''InitGridEx gexProceso, S

End Sub

Private Sub gexProceso_DblClick()
If gexProceso.RowCount = 0 Then Exit Sub
    frmModProcesos.vmarCod_Proceso = gexProceso.Value(1)
    frmModProcesos.vmarDes_proceso = gexProceso.Value(2)
    frmModProcesos.vmarPrecioReal = gexProceso.Value(5)
    frmModProcesos.vmarMerma = gexProceso.Value(3)
    frmModProcesos.vTip_precio = gexProceso.Value(6)
    frmModProcesos.vmarCod_Tela = mvarCod_tela
    frmModProcesos.vNumCotizacion = Me.vNumCotizacion
    frmModProcesos.Show 1
    'RefreshGridEx gexProceso
    CargaGrilla
End Sub

Private Sub gexProceso_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        gexProceso_DblClick
    End If
End Sub
