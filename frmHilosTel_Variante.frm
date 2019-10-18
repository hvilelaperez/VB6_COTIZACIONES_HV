VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmHilosTel_Variante 
   Caption         =   "Hilados de la Tela / Variante"
   ClientHeight    =   3510
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9465
   LinkTopic       =   "Form1"
   ScaleHeight     =   3510
   ScaleWidth      =   9465
   StartUpPosition =   3  'Windows Default
   Begin GridEX20.GridEX gexDetalle 
      Height          =   3465
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9405
      _ExtentX        =   16589
      _ExtentY        =   6112
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GridLineStyle   =   2
      ColumnAutoResize=   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      ContScroll      =   -1  'True
      Options         =   8
      RecordsetType   =   1
      ForeColorHeader =   -2147483624
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      ColumnHeaderHeight=   285
      SortKeysCount   =   1
      SortKey(1)      =   "frmHilosTel_Variante.frx":0000
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmHilosTel_Variante.frx":0068
      FormatStyle(2)  =   "frmHilosTel_Variante.frx":0148
      FormatStyle(3)  =   "frmHilosTel_Variante.frx":0270
      FormatStyle(4)  =   "frmHilosTel_Variante.frx":0320
      FormatStyle(5)  =   "frmHilosTel_Variante.frx":03D4
      FormatStyle(6)  =   "frmHilosTel_Variante.frx":04AC
      FormatStyle(7)  =   "frmHilosTel_Variante.frx":0564
      ImageCount      =   0
      PrinterProperties=   "frmHilosTel_Variante.frx":0670
   End
End
Attribute VB_Name = "frmHilosTel_Variante"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vNumCotizacion As Long
Public vCod_Variante As String
Public vCodTela As String
Public vCod_Comb As String

Public Sub CARGA_DATOS()
Dim rs As ADODB.Recordset

Set rs = New ADODB.Recordset
rs.ActiveConnection = cCONNECT
rs.CursorLocation = adUseClient
rs.CursorType = adOpenStatic

rs.Open "EXEC UP_SEL_HILOSTEL_COT_VARIANTE  '" & vNumCotizacion & "','" & vCod_Variante & "','" & vCodTela & "','" & vCod_Comb & "'"

Set gexDetalle.ADORecordset = rs

Set rs = Nothing

End Sub

Private Sub gexDETALLE_DblClick()
If gexDetalle.RowCount = 0 Then Exit Sub
    With frmModHilados_Variante
        .vNumCotizacion = Me.vNumCotizacion
        .vCod_Variante = Me.vCod_Variante
        .vCodTela = Me.vCodTela
        .vCod_Comb = Me.vCod_Comb
        .vmarNum_Secuencia = gexDetalle.Value(gexDetalle.Columns("Num_Secuencia").Index) ' .Value(1)
        .vmarcod_hilado = gexDetalle.Value(gexDetalle.Columns("Codigo").Index) ' .Value(1)
        .vmarDes_Hilado = gexDetalle.Value(gexDetalle.Columns("Descripcion").Index) ' gexDetalle.Value(2)
        .vmarPrecioReal = gexDetalle.Value(gexDetalle.Columns("rea_predolar").Index) ' gexDetalle.Value(4)
        .Show 1
    End With
    CARGA_DATOS
End Sub

