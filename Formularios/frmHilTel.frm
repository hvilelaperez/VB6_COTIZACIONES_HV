VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmHilTel 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Detalle de Hilados de la tela"
   ClientHeight    =   3540
   ClientLeft      =   3915
   ClientTop       =   3585
   ClientWidth     =   7725
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3540
   ScaleWidth      =   7725
   Begin GridEX20.GridEX gexDetalle 
      Height          =   3465
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   7665
      _ExtentX        =   13520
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
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      ColumnHeaderHeight=   285
      SortKeysCount   =   1
      SortKey(1)      =   "frmHilTel.frx":0000
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmHilTel.frx":0068
      FormatStyle(2)  =   "frmHilTel.frx":0148
      FormatStyle(3)  =   "frmHilTel.frx":0270
      FormatStyle(4)  =   "frmHilTel.frx":0320
      FormatStyle(5)  =   "frmHilTel.frx":03D4
      FormatStyle(6)  =   "frmHilTel.frx":04AC
      FormatStyle(7)  =   "frmHilTel.frx":0564
      ImageCount      =   0
      PrinterProperties=   "frmHilTel.frx":0670
   End
End
Attribute VB_Name = "frmHilTel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vCodTela As String
Public vNumCotizacion As Long
Public vCod_Comb As String
Public vCod_Estpro As String, vCod_Version As String

Public Sub CARGA_DATOS()
Dim Rs As ADODB.Recordset

Set Rs = New ADODB.Recordset
Rs.ActiveConnection = cCONNECT
Rs.CursorLocation = adUseClient
Rs.CursorType = adOpenStatic


'''''Rs.Open "EXEC UP_SEL_HILOSTEL_COT '" & vCodTela & "" - " & vCod_Comb ""'," & vNumCotizacion
Rs.Open "EXEC UP_SEL_HILOSTEL_COT '" & vCodTela & " " & vCod_Comb & "'," & vNumCotizacion & ",'" & vCod_Estpro & "','" & vCod_Version & "'"

Set gexDetalle.ADORecordset = Rs

Set Rs = Nothing

End Sub

Private Sub gexDETALLE_DblClick()
If gexDetalle.RowCount = 0 Then Exit Sub
    With frmModHilados
        .vNumCotizacion = Me.vNumCotizacion
        .vmarcod_hilado = gexDetalle.Value(gexDetalle.Columns("Codigo").Index) ' .Value(1)
        .vmarDes_Hilado = gexDetalle.Value(gexDetalle.Columns("Descripcion").Index) ' gexDetalle.Value(2)
        .vmarPrecioReal = gexDetalle.Value(gexDetalle.Columns("rea_predolar").Index) ' gexDetalle.Value(4)

        .sEstilo = vCod_Estpro
        .sVersion = vCod_Version
        .Show 1
    End With
    CARGA_DATOS
End Sub
