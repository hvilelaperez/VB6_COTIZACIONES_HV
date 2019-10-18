VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form FrmManteParametrosExec 
   Caption         =   "Parametros Excepcionales"
   ClientHeight    =   4860
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9105
   LinkTopic       =   "Form1"
   ScaleHeight     =   4860
   ScaleWidth      =   9105
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   855
      Left            =   1560
      TabIndex        =   2
      Top             =   3960
      Width           =   5895
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   480
         TabIndex        =   3
         Top             =   240
         Width           =   4995
         _ExtentX        =   8811
         _ExtentY        =   900
         Custom          =   $"FrmManteParametrosExec.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame Frame1 
      Height          =   3615
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   8895
      Begin GridEX20.GridEX GridEX1 
         Height          =   3255
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   5741
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "FrmManteParametrosExec.frx":012C
         Column(2)       =   "FrmManteParametrosExec.frx":01F4
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmManteParametrosExec.frx":0298
         FormatStyle(2)  =   "FrmManteParametrosExec.frx":03D0
         FormatStyle(3)  =   "FrmManteParametrosExec.frx":0480
         FormatStyle(4)  =   "FrmManteParametrosExec.frx":0534
         FormatStyle(5)  =   "FrmManteParametrosExec.frx":060C
         FormatStyle(6)  =   "FrmManteParametrosExec.frx":06C4
         ImageCount      =   0
         PrinterProperties=   "FrmManteParametrosExec.frx":07A4
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   4320
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmManteParametrosExec"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSql As String
Public i As Integer


Private Sub Form_Load()
CARGA_GRID
End Sub



Sub CARGA_GRID()
On Error GoTo ErrCargaGrid
    strSql = "EXEC TG_COTIZACION_MAN_PARAMETROS_EXCEPCIONALES 'S'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    
    
    GridEX1.Columns("nom_cliente").Width = 3000
    GridEX1.Columns("nom_cliente").Caption = "Cliente"
    
    GridEX1.Columns("cod_cliente").Width = 1000
    GridEX1.Columns("cod_cliente").Caption = "Codigo"
    
    GridEX1.Columns("por_gastosadm").Width = 1000
    GridEX1.Columns("por_gastosadm").Caption = "% Gasto Adm"
    
    GridEX1.Columns("por_drawback").Width = 1000
    GridEX1.Columns("por_drawback").Caption = "% DrawBack"
    
    GridEX1.Columns("porc_proteccion_telas").Width = 1200
    GridEX1.Columns("porc_proteccion_telas").Caption = "% Protec Telas"
    
    GridEX1.Columns("por_utilidad").Width = 1000
    GridEX1.Columns("por_utilidad").Caption = "Utilidad"
    
    GridEX1.Columns("Precio_minimo_tela").Width = 1400
    GridEX1.Columns("Precio_minimo_tela").Caption = "Prec Minimo Tela"
    
    GridEX1.Columns("Precio_maximo_tela").Width = 1400
    GridEX1.Columns("Precio_maximo_tela").Caption = "Prec Maximo Tela"
    
    
    GridEX1.AllowEdit = False
Exit Sub
ErrCargaGrid:
ErrorHandler Err, "Carga_Grid"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName

Case "ADICIONAR"
    With FrmAdicionarParametos
         .opcion = "adicionar"
    End With
    FrmAdicionarParametos.Show 1
    GridEX1.RowSelected(1) = True
    CARGA_GRID
Case "MODIFICAR"
     With FrmAdicionarParametos
         .txtCliente.Enabled = False
         .DesCliente.Enabled = False
         .txtCliente.Text = GridEX1.Value(GridEX1.Columns("cod_cliente").Index)
         .DesCliente.Text = DevuelveCampo("SELECT NOM_CLIENTE FROM dbo.TG_Cliente WHERE Cod_Cliente = '" & GridEX1.Value(GridEX1.Columns("cod_cliente").Index) & "'", cCONNECT)
         .txtGastoAdministrativo.Text = GridEX1.Value(GridEX1.Columns("por_gastosadm").Index)
         .txtDrawBack.Text = GridEX1.Value(GridEX1.Columns("por_drawback").Index)
         .txtProteccionTelas.Text = GridEX1.Value(GridEX1.Columns("porc_proteccion_telas").Index)
         
         If GridEX1.Value(GridEX1.Columns("flg_Actualiza_consumos_brutos").Index) = "S" Then
        .optSi.Value = True
         End If
         
        
         If GridEX1.Value(GridEX1.Columns("flg_Actualiza_consumos_brutos").Index) = "N" Then
        .OptNo.Value = True
         End If
         
         .opcion = "modificar"
         .txtUtilidad.Text = GridEX1.Value(GridEX1.Columns("por_utilidad").Index)
         .txtPrecioMinimoTela = GridEX1.Value(GridEX1.Columns("precio_minimo_tela").Index)
         .txtMaximoTela.Text = GridEX1.Value(GridEX1.Columns("precio_maximo_tela").Index)
    End With
    FrmAdicionarParametos.Show 1
    GridEX1.RowSelected(1) = True
    CARGA_GRID
Case "ELIMINAR"
Dim valor As String
valor = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
If valor = vbYes Then
   Eliminar
   CARGA_GRID
   GridEX1.RowSelected(i) = True
End If
    
Case "SALIR"
    Unload Me
End Select
End Sub


Sub Eliminar()
    On Error GoTo Salvar_DatosErr
    Dim strSql As String
    Screen.MousePointer = vbHourglass
    
    strSql = "EXEC TG_COTIZACION_MAN_PARAMETROS_EXCEPCIONALES 'D','" & GridEX1.Value(GridEX1.Columns("cod_cliente").Index) & "'," & GridEX1.Value(GridEX1.Columns("por_gastosadm").Index) & "," & GridEX1.Value(GridEX1.Columns("por_drawback").Index) & "," & GridEX1.Value(GridEX1.Columns("porc_proteccion_telas").Index) & ",'" & GridEX1.Value(GridEX1.Columns("flg_actualiza_consumos_brutos").Index) & "'," & GridEX1.Value(GridEX1.Columns("por_utilidad").Index) & "," & GridEX1.Value(GridEX1.Columns("precio_minimo_tela").Index) & "," & GridEX1.Value(GridEX1.Columns("precio_maximo_tela").Index) & ",'" & vusu & "','" & ComputerName & "'"
    

    ExecuteSQL cCONNECT, strSql

    
    Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
  Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler Err, "Salvar_Datos"
End Sub

Private Sub GridEX1_Click()
   i = GridEX1.Row
End Sub
