VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmSeleccionCot 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Seleccione un número de Cotización"
   ClientHeight    =   3825
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4800
   Icon            =   "frmSeleccionCot.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3825
   ScaleWidth      =   4800
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexList 
      Height          =   3375
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   4500
      _ExtentX        =   7938
      _ExtentY        =   5953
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
      ImagePicture1   =   "frmSeleccionCot.frx":2E7A
      ImagePicture2   =   "frmSeleccionCot.frx":2F8C
      ImagePicture3   =   "frmSeleccionCot.frx":3166
      DataMode        =   1
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      GridLines       =   1
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      ColumnsCount    =   5
      Column(1)       =   "frmSeleccionCot.frx":3480
      Column(2)       =   "frmSeleccionCot.frx":35F4
      Column(3)       =   "frmSeleccionCot.frx":37AC
      Column(4)       =   "frmSeleccionCot.frx":390C
      Column(5)       =   "frmSeleccionCot.frx":3A60
      SortKeysCount   =   1
      SortKey(1)      =   "frmSeleccionCot.frx":3BA8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmSeleccionCot.frx":3C10
      FormatStyle(2)  =   "frmSeleccionCot.frx":3CF0
      FormatStyle(3)  =   "frmSeleccionCot.frx":3E18
      FormatStyle(4)  =   "frmSeleccionCot.frx":3EC8
      FormatStyle(5)  =   "frmSeleccionCot.frx":3F7C
      FormatStyle(6)  =   "frmSeleccionCot.frx":4054
      ImageCount      =   3
      ImagePicture(1) =   "frmSeleccionCot.frx":410C
      ImagePicture(2) =   "frmSeleccionCot.frx":421E
      ImagePicture(3) =   "frmSeleccionCot.frx":43F8
      PrinterProperties=   "frmSeleccionCot.frx":4712
   End
End
Attribute VB_Name = "frmSeleccionCot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Cliente, ClienteTem As String
Public vNumCotizacion As Long
Public STIPO As String

Private Sub Form_Load()
Dim S As String
vNumCotizacion = 99999

If STIPO <> "C" Then
    S = "SELECT Num_solicitud_cons,fec_entrega,fec_creacion,Observaciones " & _
        "FROM TG_COTIZACION " & _
        "WHERE cod_cliente='" & Cliente & "' and cod_temcli='" & ClienteTem & "'"
Else
    S = "TG_MUESTRA_COTIZACION '1', '" & Cliente & "','" & ClienteTem & "'"
    
End If

InitGridEx gexList, S
End Sub

Private Sub Form_Resize()
    gexList.Top = 0
    gexList.Left = 0
    gexList.Width = ScaleWidth
    gexList.Height = ScaleHeight
End Sub

Private Sub gexList_DblClick()
    If gexList.RowIndex(gexList.Row) = 0 Then Exit Sub
    vNumCotizacion = gexList.Value(2)
    Unload Me
End Sub

Private Sub gexList_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then gexList_DblClick
End Sub
