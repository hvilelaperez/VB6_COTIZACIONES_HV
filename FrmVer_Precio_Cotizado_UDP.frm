VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form FrmVer_Precio_Cotizado_UDP 
   Caption         =   "Precios Cotizados UDP"
   ClientHeight    =   4515
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9195
   LinkTopic       =   "Form1"
   ScaleHeight     =   4515
   ScaleWidth      =   9195
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   495
      Left            =   3960
      TabIndex        =   1
      Top             =   3960
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   873
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~1~~0~Falso~Falso~&Salir~"
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3855
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   6800
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmVer_Precio_Cotizado_UDP.frx":0000
      Column(2)       =   "FrmVer_Precio_Cotizado_UDP.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmVer_Precio_Cotizado_UDP.frx":016C
      FormatStyle(2)  =   "FrmVer_Precio_Cotizado_UDP.frx":02A4
      FormatStyle(3)  =   "FrmVer_Precio_Cotizado_UDP.frx":0354
      FormatStyle(4)  =   "FrmVer_Precio_Cotizado_UDP.frx":0408
      FormatStyle(5)  =   "FrmVer_Precio_Cotizado_UDP.frx":04E0
      FormatStyle(6)  =   "FrmVer_Precio_Cotizado_UDP.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmVer_Precio_Cotizado_UDP.frx":0678
   End
End
Attribute VB_Name = "FrmVer_Precio_Cotizado_UDP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public varCod_item As String

Public Sub CARGAR_DATOS()
Dim strSQL As String
strSQL = "EXEC UP_SEL_ITEMPROV '" & varCod_item & "'" '& varCod_Proveedor & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.Columns("Des_Proveedor").Width = 2200
    GridEX1.Columns("Cod_ItemProv").Width = 1200
    GridEX1.Columns("Cod_UniMedProv").Width = 600
    GridEX1.Columns("Pre_Cotizado").Width = 1400
    GridEX1.Columns("Observaciones").Width = 1800
    
    GridEX1.Columns("Des_Proveedor").Caption = "Proveedor"
    GridEX1.Columns("Cod_ItemProv").Caption = "Item Prov"
    GridEX1.Columns("Cod_UniMedProv").Caption = "U.M."
    GridEX1.Columns("Pre_Cotizado").Caption = "Precio Cotizado"
    GridEX1.Columns("Observaciones").Caption = "Observaciones"
    GridEX1.Columns("Cod_Item").Width = 0
    GridEX1.Columns("Cod_Proveedor").Width = 0
    GridEX1.Columns("Fac_EquiProv").Width = 0
    GridEX1.Columns("Precio").Width = 0
        
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "SALIR"
            Unload Me
    End Select
End Sub
