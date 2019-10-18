VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Begin VB.Form frmCotizacionCostos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cotizacion Costos"
   ClientHeight    =   6765
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10560
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6765
   ScaleWidth      =   10560
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   7800
      TabIndex        =   2
      Top             =   6120
      Width           =   2550
      _ExtentX        =   4498
      _ExtentY        =   900
      Custom          =   $"frmCotizacionCostos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   10335
      Begin GridEX20.GridEX gexList 
         Height          =   5655
         Left            =   120
         TabIndex        =   1
         Top             =   120
         Width           =   10095
         _ExtentX        =   17806
         _ExtentY        =   9975
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         BackColorBkg    =   -2147483624
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmCotizacionCostos.frx":00B7
         Column(2)       =   "frmCotizacionCostos.frx":017F
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmCotizacionCostos.frx":0223
         FormatStyle(2)  =   "frmCotizacionCostos.frx":035B
         FormatStyle(3)  =   "frmCotizacionCostos.frx":040B
         FormatStyle(4)  =   "frmCotizacionCostos.frx":04BF
         FormatStyle(5)  =   "frmCotizacionCostos.frx":0597
         FormatStyle(6)  =   "frmCotizacionCostos.frx":064F
         ImageCount      =   0
         PrinterProperties=   "frmCotizacionCostos.frx":072F
      End
   End
End
Attribute VB_Name = "frmCotizacionCostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vFecInicio As Date
Public vCod_Cliente As String
Public vTip_PO As String
Dim StrSql As String

Sub CARGA_GRID()
On Error GoTo hand

StrSql = "Exec SM_COSTOS_POR_COLOCACIONES_MENSUALES '" & Year(vFecInicio) & "','" & Right(("0" & Month(vFecInicio)), 2) & "','" & vCod_Cliente & "','" & vTip_PO & "'"

Set Me.gexList.ADORecordset = CargarRecordSetDesconectado(StrSql, cCONNECT)

gexList.Columns("cod_fabrica").Visible = False

Exit Sub
hand:
ErrorHandler Err, "CARGA_GRID"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
If gexList.RowCount = 0 Then Exit Sub
Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "ASIGVERCOS"
        If Trim(gexList.Value(gexList.Columns("OP").Index)) = "" Then
            MsgBox "El registro no OP asignada", vbInformation, Me.Caption
            Exit Sub
        Else
            With frmAsignaVersionCosteo
                .vCod_Fabrica = Trim(gexList.Value(gexList.Columns("cod_fabrica").Index))
                .vCod_OrdPro = Trim(gexList.Value(gexList.Columns("OP").Index))
                .Show 1
            End With
        End If
End Select
End Sub

Private Sub Reporte()
Dim oo As Object
Dim Ruta As String
Dim RutaLogo, StrSql As String
'On Error GoTo AceptarErr

    StrSql = "SELECT  Ruta_Logo FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA ='" & vemp & "'"
    RutaLogo = DevuelveCampo(StrSql, cCONNECT)
    
    Set oo = CreateObject("excel.application")
    Ruta = vRuta & "\Cotizacion-Costos.xlt"
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.Run "reporte", CStr(Year(vFecInicio)), Right(("0" & Month(vFecInicio)), 2), vCod_Cliente, vTip_PO, cCONNECT, IIf(RutaLogo = "", "", RutaLogo)
    'oo.Run "Reporte", "2003", "03", "  ", "MU", cCONNECT, ""
    oo.Visible = True
    Set oo = Nothing
'AceptarErr:
'    ErrorHandler Err, "Aceptar"
'    Set oo = Nothing
End Sub

