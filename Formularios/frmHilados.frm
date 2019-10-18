VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmHilados 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Listado de Hilados"
   ClientHeight    =   3600
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8475
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3600
   ScaleWidth      =   8475
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexHilados 
      Height          =   3555
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8445
      _ExtentX        =   14896
      _ExtentY        =   6271
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      RecordNavigatorString=   "Registro:|de"
      HoldSortSettings=   -1  'True
      GridLineStyle   =   2
      ColumnAutoResize=   -1  'True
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
      ImagePicture1   =   "frmHilados.frx":0000
      ImagePicture2   =   "frmHilados.frx":0112
      ImagePicture3   =   "frmHilados.frx":042C
      RowHeaders      =   -1  'True
      DataMode        =   1
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      GridLines       =   1
      BackColorBkg    =   -2147483628
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmHilados.frx":0746
      Column(2)       =   "frmHilados.frx":08DE
      Column(3)       =   "frmHilados.frx":0A3A
      Column(4)       =   "frmHilados.frx":0B92
      SortKeysCount   =   1
      SortKey(1)      =   "frmHilados.frx":0CE6
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmHilados.frx":0D4E
      FormatStyle(2)  =   "frmHilados.frx":0E2E
      FormatStyle(3)  =   "frmHilados.frx":0F56
      FormatStyle(4)  =   "frmHilados.frx":1006
      FormatStyle(5)  =   "frmHilados.frx":10BA
      FormatStyle(6)  =   "frmHilados.frx":1192
      FormatStyle(7)  =   "frmHilados.frx":124A
      ImageCount      =   3
      ImagePicture(1) =   "frmHilados.frx":12F6
      ImagePicture(2) =   "frmHilados.frx":1408
      ImagePicture(3) =   "frmHilados.frx":1722
      PrinterProperties=   "frmHilados.frx":1A3C
   End
End
Attribute VB_Name = "frmHilados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vNumCotizacion As Long

'Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
'    If KeyCode = vbkeyesc Then Unload Me
'End Sub

Private Sub Form_Load()
Dim S As String
Dim RsUp As New ADODB.Recordset
    RsUp.ActiveConnection = cCONNECT
    RsUp.CursorType = adOpenStatic
    RsUp.CursorLocation = adUseClient
    RsUp.LockType = adLockReadOnly
    
    RsUp.Open "EXEC UP_REFRESCA_COTIZACION " & vNumCotizacion

S = "select A.cod_hiltel, B.des_hiltel, A.rep_predolar, A.rea_predolar  " & _
    "from Tg_Cotizacion_Hilados A " & _
    "inner join IT_Hilado B ON (A.cod_hiltel=B.cod_hiltel) " & _
    "WHERE A.num_solicitud_cons=" & vNumCotizacion & ""

InitGridEx gexHilados, S
Set RsUp = Nothing
End Sub


Private Sub gexHilados_DblClick()
If gexHilados.RowCount = 0 Then Exit Sub
    With frmModHilados
        .vNumCotizacion = Me.vNumCotizacion
        .vmarCod_Hilado = gexHilados.Value(1)
        .vmarDes_Hilado = gexHilados.Value(2)
        .vmarPrecioReal = gexHilados.Value(4)
        .Show 1
        RefreshGridEx gexHilados
    End With
End Sub

Private Sub gexHilados_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then gexHilados_DblClick
End Sub

