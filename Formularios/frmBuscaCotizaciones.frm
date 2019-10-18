VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmBuscaCotizaciones 
   Caption         =   "Busqueda de Cotizaciones"
   ClientHeight    =   7500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12645
   Icon            =   "frmBuscaCotizaciones.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7500
   ScaleWidth      =   12645
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frmActPorc 
      Height          =   1815
      Left            =   4080
      TabIndex        =   42
      Top             =   2760
      Width           =   3735
      Begin VB.CommandButton cmdSalir 
         Caption         =   "Salir"
         Height          =   495
         Left            =   1920
         TabIndex        =   46
         Top             =   1080
         Width           =   1095
      End
      Begin VB.CommandButton cmdActualiza 
         Caption         =   "Actualiza"
         Height          =   495
         Left            =   720
         TabIndex        =   45
         Top             =   1080
         Width           =   1095
      End
      Begin VB.TextBox txtPorcentaje 
         Height          =   375
         Left            =   1680
         TabIndex        =   44
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label9 
         Caption         =   "Porcentaje:"
         Height          =   255
         Left            =   600
         TabIndex        =   43
         Top             =   480
         Width           =   855
      End
   End
   Begin VB.Frame FraBuscar 
      Caption         =   "Buscar por:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1950
      Left            =   720
      TabIndex        =   12
      Top             =   165
      Width           =   10395
      Begin VB.TextBox TxtCot 
         Height          =   285
         Left            =   2040
         TabIndex        =   0
         Top             =   360
         Width           =   855
      End
      Begin VB.TextBox txtAbr_Cliente 
         Height          =   285
         Left            =   1470
         TabIndex        =   32
         Top             =   720
         Width           =   615
      End
      Begin VB.TextBox txtCod_TemCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   6030
         MaxLength       =   3
         TabIndex        =   31
         Top             =   720
         Width           =   675
      End
      Begin VB.CommandButton cmdBusca_Temporada 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   285
         Left            =   6705
         TabIndex        =   30
         Top             =   735
         Width           =   315
      End
      Begin VB.TextBox txtDes_Cliente 
         Height          =   285
         Left            =   2310
         Locked          =   -1  'True
         TabIndex        =   29
         Top             =   720
         Width           =   2370
      End
      Begin VB.TextBox txtNom_TemCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   7005
         Locked          =   -1  'True
         TabIndex        =   28
         Top             =   735
         Width           =   3015
      End
      Begin VB.CommandButton cmdBusCliente 
         Caption         =   "..."
         Height          =   285
         Left            =   2070
         TabIndex        =   27
         Tag             =   "..."
         Top             =   720
         Width           =   300
      End
      Begin VB.OptionButton OptCliente 
         Height          =   345
         Left            =   240
         TabIndex        =   26
         Top             =   690
         Width           =   255
      End
      Begin VB.OptionButton OptCotizacion 
         Height          =   435
         Left            =   240
         TabIndex        =   25
         Top             =   240
         Value           =   -1  'True
         Width           =   255
      End
      Begin VB.OptionButton OptEstilo 
         Height          =   225
         Left            =   240
         TabIndex        =   24
         Top             =   1155
         Width           =   255
      End
      Begin VB.CommandButton cmdClienteB 
         Caption         =   "..."
         Height          =   285
         Left            =   2085
         TabIndex        =   23
         Tag             =   "..."
         Top             =   1095
         Width           =   300
      End
      Begin VB.TextBox TxtDesClienteB 
         Height          =   285
         Left            =   2325
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   1095
         Width           =   2370
      End
      Begin VB.TextBox TxtCod_Estilo 
         Height          =   285
         Left            =   6030
         TabIndex        =   21
         Top             =   1095
         Width           =   990
      End
      Begin VB.TextBox TxtDes_Estilo 
         BackColor       =   &H80000004&
         Enabled         =   0   'False
         Height          =   285
         Left            =   7035
         TabIndex        =   20
         Top             =   1095
         Width           =   2985
      End
      Begin VB.TextBox txtAbrClienteB 
         Height          =   285
         Left            =   1470
         TabIndex        =   19
         Top             =   1095
         Width           =   615
      End
      Begin VB.TextBox txtCod_Ordpro 
         Height          =   285
         Left            =   6030
         TabIndex        =   18
         Top             =   1500
         Width           =   885
      End
      Begin VB.TextBox txtcod_Fabrica 
         Height          =   285
         Left            =   1455
         TabIndex        =   17
         Top             =   1500
         Width           =   885
      End
      Begin VB.TextBox txtNom_Fabrica 
         Height          =   285
         Left            =   2655
         TabIndex        =   16
         Top             =   1500
         Width           =   2010
      End
      Begin VB.CommandButton cmdBuscaFabrica 
         Caption         =   "..."
         Height          =   285
         Left            =   2340
         TabIndex        =   15
         Top             =   1500
         Width           =   300
      End
      Begin VB.OptionButton optOP 
         Height          =   225
         Left            =   240
         TabIndex        =   14
         Top             =   1515
         Width           =   255
      End
      Begin VB.TextBox txtFec_Ultimo_Proceso 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   8940
         TabIndex        =   13
         Top             =   1500
         Width           =   1080
      End
      Begin FunctionsButtons.FunctButt FBBuscar 
         Height          =   495
         Left            =   8835
         TabIndex        =   33
         Top             =   165
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label3 
         Caption         =   "Nº de Cotización:"
         Height          =   315
         Left            =   600
         TabIndex        =   41
         Top             =   360
         Width           =   1305
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
         Height          =   195
         Left            =   630
         TabIndex        =   40
         Top             =   765
         Width           =   480
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Temporada"
         Height          =   195
         Left            =   5100
         TabIndex        =   39
         Top             =   810
         Width           =   990
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
         Height          =   195
         Left            =   645
         TabIndex        =   38
         Top             =   1140
         Width           =   480
      End
      Begin VB.Label Label5 
         Caption         =   "Estilo Cliente"
         Height          =   180
         Left            =   5115
         TabIndex        =   37
         Top             =   1155
         Width           =   1005
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "O/P"
         Height          =   195
         Left            =   5115
         TabIndex        =   36
         Top             =   1515
         Width           =   300
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica :"
         Height          =   195
         Left            =   660
         TabIndex        =   35
         Top             =   1500
         Width           =   615
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Ultima Evaluación"
         Height          =   195
         Left            =   7065
         TabIndex        =   34
         Top             =   1515
         Width           =   1770
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   720
      Left            =   0
      TabIndex        =   2
      Top             =   6720
      Width           =   12630
      _ExtentX        =   22278
      _ExtentY        =   1270
      Custom          =   $"frmBuscaCotizaciones.frx":030A
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   700
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX gexCotizaciones 
      Height          =   3840
      Left            =   600
      TabIndex        =   3
      Top             =   2280
      Width           =   11265
      _ExtentX        =   19870
      _ExtentY        =   6773
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      GridLineStyle   =   2
      HideSelection   =   2
      HeaderStyle     =   3
      ContScroll      =   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmBuscaCotizaciones.frx":0793
      RowHeaders      =   -1  'True
      DataMode        =   99
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      ColumnHeaderHeight=   285
      SortKeysCount   =   1
      SortKey(1)      =   "frmBuscaCotizaciones.frx":0AAD
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmBuscaCotizaciones.frx":0B15
      FormatStyle(2)  =   "frmBuscaCotizaciones.frx":0BF5
      FormatStyle(3)  =   "frmBuscaCotizaciones.frx":0D1D
      FormatStyle(4)  =   "frmBuscaCotizaciones.frx":0DCD
      FormatStyle(5)  =   "frmBuscaCotizaciones.frx":0E81
      FormatStyle(6)  =   "frmBuscaCotizaciones.frx":0F59
      FormatStyle(7)  =   "frmBuscaCotizaciones.frx":1011
      ImageCount      =   1
      ImagePicture(1) =   "frmBuscaCotizaciones.frx":111D
      PrinterProperties=   "frmBuscaCotizaciones.frx":1437
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   0
      TabIndex        =   1
      Top             =   6120
      Width           =   12645
      _ExtentX        =   22304
      _ExtentY        =   1005
      Custom          =   $"frmBuscaCotizaciones.frx":1607
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1050
      ControlHeigth   =   550
      ControlSeparator=   0
   End
   Begin VB.Frame fraCotizadoReal 
      Caption         =   "Opciones del Reporte"
      Height          =   2985
      Left            =   3045
      TabIndex        =   4
      Top             =   4410
      Visible         =   0   'False
      Width           =   5685
      Begin VB.Frame Frame1 
         Caption         =   "Tipo de Evaluación :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   90
         TabIndex        =   9
         Top             =   1275
         Width           =   5490
         Begin VB.OptionButton optEvalReal 
            Caption         =   "Real"
            Height          =   255
            Left            =   3060
            TabIndex        =   11
            Top             =   375
            Width           =   1140
         End
         Begin VB.OptionButton optEvalEstimada 
            Caption         =   "Estimada"
            Height          =   210
            Left            =   825
            TabIndex        =   10
            Top             =   375
            Value           =   -1  'True
            Width           =   1410
         End
      End
      Begin VB.Frame fraDetallado 
         Caption         =   "Detallado por :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   930
         Left            =   90
         TabIndex        =   5
         Top             =   300
         Width           =   5490
         Begin VB.OptionButton optSimple 
            Caption         =   "Cotizado/Real x N/P"
            Height          =   210
            Left            =   810
            TabIndex        =   7
            Top             =   210
            Value           =   -1  'True
            Width           =   3390
         End
         Begin VB.OptionButton optAgrupada 
            Caption         =   "Cotizado/Real Global- Incluye N/Ps Asociadas"
            Height          =   255
            Left            =   810
            TabIndex        =   6
            Top             =   525
            Width           =   3960
         End
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   1620
         TabIndex        =   8
         Top             =   2280
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmBuscaCotizaciones.frx":1A1E
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   11640
      Top             =   6840
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmBuscaCotizaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo, Descripcion As String
Dim Rs_Cot As ADODB.Recordset
Dim StrSQL As String
Dim TipoBusq As String
Public varNumCotizacion As Integer
Public varCod_Cliente As String
Public varCod_TemCli As String
Public sTipoEvaluacion As String


Private Sub cmdActualiza_Click()
ModificarPorcConsumo
End Sub

Private Sub cmdClienteB_Click()
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "SELECT Abr_Cliente as Código, nom_cliente as Descripción FROM TG_Cliente ORDER BY Abr_Cliente"
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If Codigo <> "" Then
        txtAbrClienteB.Text = Codigo
        varCod_Cliente = Codigo
        TxtDesClienteB.Text = Descripcion
        TxtCod_Estilo.Enabled = True
        TxtCod_Estilo.Text = ""
        TxtCod_Estilo.SetFocus
        Codigo = ""
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub

Private Sub CmdSalir_Click()
frmActPorc.Visible = False
End Sub

Private Sub FBBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim rs As New ADODB.Recordset
    Select Case TipoBusq
        Case "C"
                StrSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente LIKE '" & Trim(txtAbr_Cliente.Text) & "%'"
                varCod_Cliente = DevuelveCampo(StrSQL, cCONNECT)
                If varCod_Cliente = "" Then Exit Sub
                varCod_TemCli = txtCod_TemCli
                StrSQL = "TG_MUESTRA_COTIZACION '1', '" & varCod_Cliente & "','" & varCod_TemCli & "'"
                rs.Open StrSQL, cCONNECT
                If Not (rs.BOF And rs.EOF) Then
                    frmSeleccionCot_Cliente.Cliente = varCod_Cliente
                    frmSeleccionCot_Cliente.ClienteTem = varCod_TemCli
                    frmSeleccionCot_Cliente.STIPO = "C"
                    frmSeleccionCot_Cliente.Show 1
                    If frmSeleccionCot_Cliente.vNumCotizacion = 99999 Then Exit Sub
                    varNumCotizacion = frmSeleccionCot_Cliente.vNumCotizacion
                Else
                    varNumCotizacion = Int(Val(DevuelveCampo(StrSQL, cCONNECT)))
                End If
                TxtCot.Text = varNumCotizacion
                If varNumCotizacion = 0 Then
                    MsgBox "No se encontraron cotizaciones para su búsqueda", vbInformation, "Cotizacion"
                    Exit Sub
                Else
                    If txtDes_Cliente.Text <> "" And txtNom_TemCli.Text <> "" Then
                        Call CARGAGRID
                    End If
                End If
        Case "N"
            If TxtCot.Text <> "" Then
                StrSQL = "SELECT Num_solicitud_cons,Cod_cliente,Cod_TemCli FROM TG_COTIZACION WHERE Num_solicitud_cons=" & TxtCot.Text
                rs.Open StrSQL, cCONNECT, adOpenStatic
                
                If rs.RecordCount > 0 Then
                    varNumCotizacion = rs("Num_solicitud_cons")
                    varCod_Cliente = rs("Cod_Cliente")
                    varCod_TemCli = rs("Cod_TemCli")
                Else
                    Call LIMPIAGRID
                    MsgBox "Número de cotización no existe", vbInformation, Me.Caption
                    Exit Sub
                End If
                rs.Close
                
                StrSQL = "SELECT Abr_cliente, Des_cliente FROM TG_Cliente WHERE Cod_Cliente='" & varCod_Cliente & "'"
                rs.Open StrSQL, cCONNECT, adOpenStatic
                If rs.RecordCount > 0 Then
                    txtAbr_Cliente.Text = rs("Abr_cliente")
                    txtDes_Cliente.Text = rs("Des_cliente")
                End If
                rs.Close
                
                StrSQL = "SELECT Cod_TemCli, Nom_TemCli FROM TG_TemCli WHERE Cod_Cliente='" & varCod_Cliente & "' AND Cod_TemCli='" & varCod_TemCli & "'"
                rs.Open StrSQL, cCONNECT, adOpenStatic
                If rs.RecordCount > 0 Then
                txtCod_TemCli.Text = rs("Cod_TemCli")
                txtNom_TemCli.Text = rs("Nom_temCli")
                End If
                rs.Close
                Call CARGAGRID
            Else
                MsgBox "Debe ingresar un número de Cotización", vbInformation, "Cotización"
                TxtCot.SetFocus
            End If
        Case "E"
                If varCod_Cliente = "" Then Exit Sub
                
                Dim oTipo As New frmBusqGeneral
                Set oTipo.oParent = Me
                oTipo.sQuery = "EXEC sm_muestra_cotizaciones_por_estilocliente'" & varCod_Cliente & "','" & Trim(TxtCod_Estilo) & "'"
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    varNumCotizacion = Codigo
                    Codigo = ""
                Else
                    varNumCotizacion = 0
                End If
                Set oTipo = Nothing
                Set rs = Nothing
                
                TxtCot.Text = varNumCotizacion
                                
                If varNumCotizacion = 0 Then
                    MsgBox "No se encontraron cotizaciones para su búsqueda", vbInformation, "Cotizacion"
                    Exit Sub
                Else
                        Call CARGAGRID
                        
                        StrSQL = "SELECT Num_solicitud_cons,Cod_cliente,Cod_TemCli FROM TG_COTIZACION WHERE Num_solicitud_cons=" & TxtCot.Text
                        rs.Open StrSQL, cCONNECT, adOpenStatic
                        
                        If rs.RecordCount > 0 Then
                            varNumCotizacion = rs("Num_solicitud_cons")
                            varCod_Cliente = rs("Cod_Cliente")
                            varCod_TemCli = rs("Cod_TemCli")
                            
                            txtAbr_Cliente.Text = txtAbrClienteB.Text
                            txtDes_Cliente.Text = TxtDesClienteB.Text
                            
                            txtCod_TemCli.Text = varCod_TemCli
                            StrSQL = "SELECT Nom_TemCli FROM TG_TemCli WHERE Cod_Cliente='" & varCod_Cliente & "' AND Cod_TemCli='" & varCod_TemCli & "'"
                            txtNom_TemCli.Text = DevuelveCampo(StrSQL, cCONNECT)
                        End If
                        
                        Set rs = Nothing
                End If
        Case "O"
            If txtCod_Ordpro <> "" Then
                
            End If
    End Select
'    CmdVerCuadro.SetFocus
    FunctButt1.SetFocus
Set rs = Nothing
End Sub

Private Sub Form_Load()
'cCONNECT = "Provider=sqloledb;Server=SERVIDOR;Database=lives;UID=sa;pwd=;"
'cSEGURIDAD = "Provider=sqloledb;Server=servidor;Database=seguridad;UID=sa;pwd=;"
    Me.FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    Me.FunctButt2.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
DActivaControles Me, "D", "Txtabr_cliente/txtDes_Cliente/txtCod_TemCli/txtNom_TemCli/cmdBusCliente/cmdBusca_Temporada"
DActivaControles Me, "D", "TxtabrclienteB/TxtDesclienteB/txtCod_estilo/cmdClienteB"
TipoBusq = "N"
LIMPIAGRID
VerificaFabrica txtcod_Fabrica, txtNom_Fabrica
frmActPorc.Visible = False
sTipoEvaluacion = "E"
End Sub

Public Sub CARGAGRID()
Dim colTemp As JSColumn
Dim vl As JSValueList
Dim sCod_Fabrica As String, sCod_OrdPro As String

    Set Rs_Cot = New ADODB.Recordset
    Rs_Cot.ActiveConnection = cCONNECT
    Rs_Cot.CursorType = adOpenStatic
    Rs_Cot.CursorLocation = adUseClient
    Rs_Cot.LockType = adLockReadOnly

    If optOP.Value Then
        sCod_Fabrica = txtcod_Fabrica.Text
        sCod_OrdPro = txtCod_Ordpro.Text
    Else
        sCod_Fabrica = ""
        sCod_OrdPro = ""
    End If
    
    Rs_Cot.Open "EXEC SM_BUSCA_COTIZACION " & varNumCotizacion & ",'" & sCod_Fabrica & "','" & sCod_OrdPro & "'", cCONNECT, adOpenStatic
    
    If Rs_Cot.RecordCount > 0 Then
        Set gexCotizaciones.ADORecordset = Rs_Cot
        
        'Se le pone la descripcion a la columna estado
        Set colTemp = gexCotizaciones.Columns("Status Avios")
        colTemp.HasValueList = True
        Set vl = colTemp.ValueList
        vl.Add "O", "Operativo"
        vl.Add "P", "Planeado"
    
        Set colTemp = gexCotizaciones.Columns("Status Telas")
        colTemp.HasValueList = True
        Set vl = colTemp.ValueList
        vl.Add "O", "Operativo"
        vl.Add "P", "Planeado"
    Else
        LIMPIAGRID
    End If
    
End Sub

Private Sub LIMPIAGRID()
    Set Rs_Cot = Nothing
    Set Rs_Cot = New ADODB.Recordset
    Rs_Cot.ActiveConnection = cCONNECT
    Rs_Cot.CursorType = adOpenStatic
    Rs_Cot.CursorLocation = adUseClient
    Rs_Cot.LockType = adLockReadOnly
    Rs_Cot.Open "EXEC SM_BUSCA_COTIZACION " & 99999 & "", cCONNECT, adOpenStatic
    
    Set gexCotizaciones.ADORecordset = Rs_Cot
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim vBookmark As Variant
Dim Reg As New ADODB.Recordset
    Select Case ActionName
        Case "MODIFICAR"
            If gexCotizaciones.RowCount = 0 Then Exit Sub
            With frmManVersion
                .mvarCod_cliente = varCod_Cliente
                .mvarAbr_Cliente = txtAbr_Cliente.Text
                .mvarDes_cliente = txtDes_Cliente.Text
                .mvarCotizacion = varNumCotizacion
                
                .mvarCod_TemCli = varCod_TemCli
                .mvarDes_Temcli = txtNom_TemCli.Text
                
                .mvarCod_EstCli = gexCotizaciones.Value(gexCotizaciones.Columns("Est.Cliente").Index)
                .mvarDes_EstCli = gexCotizaciones.Value(gexCotizaciones.Columns("Descripcion").Index)
                .mvarCod_EstPro = gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index)
                .mvarCod_Version = gexCotizaciones.Value(gexCotizaciones.Columns("Version").Index)
                vBookmark = gexCotizaciones.RowBookmark(gexCotizaciones.RowIndex(gexCotizaciones.Row))
                frmManVersion.Show 1
                CARGAGRID
                gexCotizaciones.Row = vBookmark
            End With
        Case "TELAS"
            frmTelas.vNumCotizacion = varNumCotizacion
            frmTelas.mvarCod_EstPro = gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index)
            frmTelas.mvarCod_Version = gexCotizaciones.Value(gexCotizaciones.Columns("Version").Index)

            frmTelas.Show 1
            CARGAGRID
        Case "AVIOSESP"
            
            frmAvios.vNumCotizacion = varNumCotizacion
            frmAvios.mvarCod_EstPro = gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index)
            frmAvios.mvarCod_Version = gexCotizaciones.Value(gexCotizaciones.Columns("Version").Index)
            frmAvios.Show 1
        Case "AVIOSGEN"
            frmAviosGenericos.vNumCotizacion = varNumCotizacion
            frmAviosGenericos.Show 1
        Case "HILADOS"
            frmHilados.vNumCotizacion = Me.varNumCotizacion
            frmHilados.Show 1
        Case "CUADRO"
            frmCotizaciones.vNomCliente = txtDes_Cliente
            frmCotizaciones.vDesTemporada = txtNom_TemCli
            frmCotizaciones.vNumCotizacion = varNumCotizacion
            frmCotizaciones.sCod_Fabrica = gexCotizaciones.Value(gexCotizaciones.Columns("Cod_Fabrica").Index)
            frmCotizaciones.sCod_OrdPro = gexCotizaciones.Value(gexCotizaciones.Columns("Cod_OrdPro").Index)
            frmCotizaciones.vCod_EstPro = gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index)
            frmCotizaciones.vCod_Version = gexCotizaciones.Value(gexCotizaciones.Columns("Version").Index)

            frmCotizaciones.Show 1
        Case "PARAMETROS"
            Reg.Open "SELECT A.COD_ESTCLI,A.DES_ESTCLI,ISNULL(B.COD_ESTPRO,'') AS COD_ESTPRO,ISNULL(B.COD_VERSION_COSTEO,'') AS COD_VERSION_COSTEO, ISNULL(B.NUM_VECES,0)  AS NUM_VECES " & _
                    "FROM TG_ESTCLITEM A,TG_ESTCLIEST B WHERE A.COD_CLIENTE+A.COD_TEMCLI+A.COD_ESTCLI =  B.COD_CLIENTE+B.COD_TEMCLI+B.COD_ESTCLI AND " & _
                    "A.NUM_SOLICITUD_CONS = " & varNumCotizacion & " AND COD_VERSION_COSTEO='" & gexCotizaciones.Value(gexCotizaciones.Columns("version").Index) & "'", cCONNECT, adOpenStatic
                    
            If Reg.RecordCount = 0 Then
                MsgBox "La cotizacion no tiene version", vbInformation, Me.Caption
                Set Reg = Nothing
                Exit Sub
            End If
            With frmModParametros
                .vNumCotizacion = varNumCotizacion
                .vCodVersion = gexCotizaciones.Value(gexCotizaciones.Columns("version").Index)
                .vCodEstPro = gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index)
                .Show 1
                If .vEstado = 1 Then
                    CARGAGRID
                End If
            End With
            Set Reg = Nothing
        Case "IMPRIMIR"
                GeneraReportes
        Case "MUEVAR"
            With Frm_MuesVar
                .vNum_Solicitud_Cons = TxtCot
                .Frame1.Visible = False
                .Buscar
                .Show 1
            End With
        Case "HOJACOT"
            If gexCotizaciones.RowCount > 0 Then
                HOJACOT
            Else
                MsgBox "Debe seleccionar un registro.", vbInformation
            End If
            
        Case "COPIARMERMA"
        If gexCotizaciones.RowCount > 0 Then
            Load FrmCopiar_Merma_Prod
                Set FrmCopiar_Merma_Prod.oParent = Me
                FrmCopiar_Merma_Prod.sNUM_SOLICITUD_CONS = varNumCotizacion
                 FrmCopiar_Merma_Prod.sCOD_VERSION_DESTINO = gexCotizaciones.Value(gexCotizaciones.Columns("version").Index)
                FrmCopiar_Merma_Prod.sCOD_ESTPRO = gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index)
                FrmCopiar_Merma_Prod.Show 1
            Set FrmCopiar_Merma_Prod = Nothing
            
        Else
            MsgBox "Debe Seleccionar un Registro"
        End If
        
        Case "SALIR"
            Unload Me
    End Select

End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ESTADO"
            Dim mMessage As Integer
            If Me.gexCotizaciones.RowCount = 0 Then Exit Sub
            If gexCotizaciones.Value(gexCotizaciones.Columns("Estado Cotizacion").Index) = "C" Then
'              If MsgBox("Esta seguro que desea cambiar de estado a la Cotizacion Nº " & _
'              Str(varNumCotizacion), vbYesNo + vbQuestion, "Cotizacion") = vbNo Then Exit Sub
'              mMessage = MsgBox("Esta seguro que desea cambiar de estado a TODA la Cotizacion?", vbYesNo + vbQuestion, "Cotizacion")
'              If mMessage = vbYes Then
'                  If MsgBox("¿Desea guardar esta cotizacion?", vbYesNo, "Cotizacion") = vbYes Then
'                      CAMBIOESTADOTOTAL ("S")
'                  Else
'                      CAMBIOESTADOTOTAL ("N")
'                  End If
'              Else
'                  If MsgBox("¿Desea guardar esta cotizacion?", vbYesNo, "Cotizacion") = vbYes Then
'                      CAMBIOESTADO ("S")
'                  Else
'                      CAMBIOESTADO ("N")
'                  End If
'              End If
              If MsgBox("Esta seguro que desea cambiar de estado al estilo seleccionado ? ", vbYesNo + vbQuestion, "Confirmacion") = vbNo Then Exit Sub
              CAMBIOESTADO ("N")
              CARGAGRID
            End If
        Case "ADDESTILOS"
            If Me.gexCotizaciones.RowCount = 0 Then Exit Sub
            AGREGA_ESTILO
        Case "IMPRESUMEN"
            If Me.gexCotizaciones.RowCount = 0 Then Exit Sub
            ImprimirResumen
        Case "IMPEST"
            If gexCotizaciones.RowCount = 0 Then Exit Sub
            ImprimirEstilo
        Case "VERANT"
            If gexCotizaciones.RowCount = 0 Then Exit Sub
            frmVerAnt.vNum_Cotizacion = varNumCotizacion
            frmVerAnt.vCod_EstCli = gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index)
            frmVerAnt.Caption = "Versiones Anteriores Cotizacion: " & varNumCotizacion & _
                                " Estilo: " & frmVerAnt.vCod_EstCli & " - " & gexCotizaciones.Value(gexCotizaciones.Columns("Descripcion").Index)
            frmVerAnt.CARGA_GRID
            frmVerAnt.Show vbModal
        Case "COSTSHEET"
            RptCostSheet
        Case "COTIZREAL"
            If Me.gexCotizaciones.RowCount = 0 Then
                Aviso "Np no tiene Cotización asignada!!", 1
                Exit Sub
            End If
            Me.fraCotizadoReal.Visible = True

        Case "CONSUMO"
            If gexCotizaciones.RowCount = 0 Then Exit Sub
            Load FrmVerConsumos
            FrmVerConsumos.iCOTIZACION = varNumCotizacion
            FrmVerConsumos.sCOD_ESTPRO = gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index)
            FrmVerConsumos.sCod_Version = gexCotizaciones.Value(gexCotizaciones.Columns("version").Index)
            FrmVerConsumos.CARGA_GRID
            FrmVerConsumos.Show 1
        Case "RESUMENCOSTOS"
            Load FrmResumenMensualCostos
            FrmResumenMensualCostos.TxtAno = Format(Now, "YYYY")
            FrmResumenMensualCostos.Show 1
        Case "ELIEST"
            If Not OptCotizacion.Value Then Exit Sub
            If gexCotizaciones.RowCount = 0 Then Exit Sub
            If EliminarEstilo Then Call FBBuscar_ActionClick(0, 0, "")
        Case "GRAANCHDIF"
            If gexCotizaciones.RowCount = 0 Then Exit Sub
            frmCotizacionValidaIgualdadGramajeAncho.varNumCotizacion = varNumCotizacion
            frmCotizacionValidaIgualdadGramajeAncho.CargarGrilla
            frmCotizacionValidaIgualdadGramajeAncho.Show 1
        Case "MODPRT"
            If gexCotizaciones.RowCount > 0 Then
                frmActPorc.Visible = True
                txtPorcentaje.SetFocus
                txtPorcentaje.Text = DevuelveCampo("SELECT Porcentaje_Proteccion_Consumos_Tizados_Excepcional FROM Tg_Cotizacion_EstilosPropios WHERE   NUM_SOLICITUD_CONS =" & CInt(TxtCot.Text) & "  AND COD_ESTPRO = '" & gexCotizaciones.Value(gexCotizaciones.Columns("estilo propio").Index) & "' AND COD_VERSION = '" & gexCotizaciones.Value(gexCotizaciones.Columns("version").Index) & "'", cCONNECT)
            Else
                MsgBox "Haga Una Busqueda ", vbInformation, "Mensaje"
                Exit Sub
            End If
        Case "INICOMICOG"
        If gexCotizaciones.RowCount > 0 Then
            Call inicializarMinuto
            Call CARGAGRID
        Else
            MsgBox "Seleccione los Datos", vbExclamation, "Mensaje"
            Exit Sub
        End If
    
        Case "SALIR"
            Unload Me
    End Select
End Sub

Sub inicializarMinuto()
On Error GoTo errGrabar
Dim Cliente As String
Dim num As Long
Dim codEsp As String
Dim Version As String

Dim vMessage As Variant
Dim StrSQL As String

num = Trim(TxtCot.Text)
codEsp = gexCotizaciones.Value(gexCotizaciones.Columns("estilo propio").Index)
Version = gexCotizaciones.Value(gexCotizaciones.Columns("version").Index)
        
vMessage = MsgBox("Desea Inicializar costo minuto congelado ? ", 48 + 4, "Inicializar costo minuto congelado de la Cotización")
    If vMessage = vbYes Then
        StrSQL = "TG_COTIZACION_INICIALIZA_COSTO_MINUTO_SECTOR_DIFICULTAD_CONGELADO " & num & ",'" & codEsp & "','" & Version & "'"
        Call ExecuteSQL(cCONNECT, StrSQL)
        MsgBox "Transaccion Realizada con Exito", vbInformation, "Mensaje"
        Exit Sub
    End If
Exit Sub
errGrabar:
    MsgBox Err.Description, vbCritical, "cerrarCarta"
End Sub


Sub ModificarPorcConsumo()
On Error GoTo errGrabar
Dim StrSQL As String
  

StrSQL = "TG_COTIZACION_MOD_PORCENTAJE_PROTECCION_CONSUMO_TIZADOS_EXCEPCIONAL  " & CInt(TxtCot.Text) & ",'" & gexCotizaciones.Value(gexCotizaciones.Columns("estilo propio").Index) & "','" & gexCotizaciones.Value(gexCotizaciones.Columns("version").Index) & "'," & CDbl(txtPorcentaje.Text) & ",'" & vusu & "'"
ExecuteSQL cCONNECT, StrSQL
frmActPorc.Visible = False
Exit Sub
errGrabar:
    ErrorHandler Err, "Modificar Consumo"
End Sub

Private Sub RptCostSheet()
On Error GoTo Fin
Dim Ruta As String, oo As Object, vAux As Variant
    
    If gexCotizaciones.RowCount = 0 Then Exit Sub
    
    Ruta = vRuta & "\CostSheet.XLT"
    
    Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    vAux = gexCotizaciones.Value(gexCotizaciones.Columns("Fecha").Index)
    
    oo.Run "Reporte", Format(IIf(IsNull(vAux), "", vAux), "dd/mm/yyyy"), _
        txtNom_TemCli.Text, _
        CStr(gexCotizaciones.Value(gexCotizaciones.Columns("Est.Cliente").Index)), _
        CStr(gexCotizaciones.Value(gexCotizaciones.Columns("Descripcion").Index)), _
        CStr(gexCotizaciones.Value(gexCotizaciones.Columns("Version").Index)), _
        CStr(gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index)), _
        "", cCONNECT, TxtCot
    Set oo = Nothing
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Ver Cost Sheet"
End Sub



Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
                    Call Reporte
        Case "CANCELAR"
            Me.fraCotizadoReal.Visible = False
    End Select
End Sub

Private Sub OptCliente_Click()
TipoBusq = "C"
varNumCotizacion = 0
LimpiaTexto
DActivaControles Me, "A", "txtAbr_Cliente/txtDes_Cliente/txtCod_TemCli/txtNom_TemCli/cmdBusCliente/cmdBusca_Temporada"
DActivaControles Me, "D", "TxtCot"
DActivaControles Me, "D", "TxtabrclienteB/TxtDesclienteB/txtCod_estilo/cmdClienteB"
txtAbr_Cliente.SetFocus
End Sub

Private Sub OptCotizacion_Click()
TipoBusq = "N"
varNumCotizacion = 0
'LimpiaTexto
DActivaControles Me, "A", "TxtCot"
DActivaControles Me, "D", "Txtabr_cliente/txtDes_Cliente/txtCod_TemCli/txtNom_TemCli/cmdBusCliente/cmdBusca_Temporada"
DActivaControles Me, "D", "TxtabrclienteB/TxtDesclienteB/txtCod_Estilo/cmdClienteB"
TxtCot.SetFocus
End Sub
Private Sub LimpiaTexto()
TxtCot.Text = ""
txtAbr_Cliente.Text = ""
txtDes_Cliente.Text = ""
txtCod_TemCli.Text = ""
txtNom_TemCli.Text = ""
txtAbrClienteB.Text = ""
TxtDesClienteB.Text = ""
TxtCod_Estilo.Text = ""
TxtDes_Estilo.Text = ""
Call LIMPIAGRID
End Sub

Private Sub OptEstilo_Click()
TipoBusq = "E"
varNumCotizacion = 0
LimpiaTexto
DActivaControles Me, "D", "TxtCot"
DActivaControles Me, "D", "Txtabr_cliente/txtDes_Cliente/txtCod_TemCli/txtNom_TemCli/cmdBusCliente/cmdBusca_Temporada"
DActivaControles Me, "A", "TxtabrclienteB/TxtDesclienteB/txtCod_estilo/cmdClienteB"
txtAbrClienteB.SetFocus
End Sub

Private Sub optEvalEstimada_Click()
    sTipoEvaluacion = "E"
End Sub

Private Sub optEvalReal_Click()
    sTipoEvaluacion = "R"
End Sub

Private Sub optOP_Click()
    txtCod_Ordpro.SetFocus
    txtFec_Ultimo_Proceso.Text = ""
End Sub

Private Sub txtAbr_Cliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtAbr_Cliente.Text) = "" Then
            cmdBusCliente_Click
        Else
            StrSQL = "SELECT Nom_Cliente FROM TG_CLIENTE WHERE Abr_Cliente LIKE '" & Trim(txtAbr_Cliente.Text) & "%'"
            txtDes_Cliente.Text = DevuelveCampo(StrSQL, cCONNECT)
            txtCod_TemCli.Enabled = True
            txtNom_TemCli.Enabled = True
            cmdBusca_Temporada.Enabled = True
            txtCod_TemCli.SetFocus
            
          
        End If
        txtCod_TemCli.Text = ""
        txtNom_TemCli.Text = ""
    End If
End Sub
Private Sub cmdBusCliente_Click()
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "SELECT Abr_Cliente as Código, nom_cliente as Descripción FROM TG_Cliente ORDER BY Abr_Cliente"
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If Codigo <> "" Then
        txtAbr_Cliente.Text = Codigo
        varCod_Cliente = Codigo
        txtDes_Cliente.Text = Descripcion
        txtCod_TemCli.Enabled = True
        txtNom_TemCli.Enabled = True
        cmdBusca_Temporada.Enabled = True
        txtCod_TemCli.Text = ""
        txtNom_TemCli.Text = ""
        txtCod_TemCli.SetFocus
        Codigo = ""
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub



Private Sub txtAbrClienteB_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtAbrClienteB.Text) = "" Then
            cmdClienteB_Click
        Else
            StrSQL = "SELECT Nom_Cliente FROM TG_CLIENTE WHERE Abr_Cliente LIKE '" & Trim(txtAbrClienteB.Text) & "%'"
            TxtDesClienteB.Text = DevuelveCampo(StrSQL, cCONNECT)
            TxtCod_Estilo.Enabled = True
            TxtCod_Estilo.SetFocus
        End If
        TxtCod_Estilo.Text = ""
    End If
End Sub

Private Sub TxtCod_Estilo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        StrSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbrClienteB.Text) & "'"
        varCod_Cliente = DevuelveCampo(StrSQL, cCONNECT)
        If DevuelveCampo("select count(*) from tg_estclitem where cod_cliente='" & varCod_Cliente & "' and cod_EstCli ='" & Trim(TxtCod_Estilo.Text) & "'", cCONNECT) <= 0 Then
            MsgBox "Estilo no existe", vbInformation
            TxtCod_Estilo.Text = ""
            Exit Sub
        Else
            TxtDes_Estilo = DevuelveCampo("select Des_EstCli from tg_estclitem where cod_cliente='" & varCod_Cliente & "' and cod_EstCli ='" & Trim(TxtCod_Estilo.Text) & "'", cCONNECT)
            FBBuscar.SetFocus
        End If
    End If
End Sub

Private Sub txtCod_TemCli_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_TemCli.Text) = "" Then
            cmdBusca_Temporada_Click
        Else
            StrSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'"
            varCod_Cliente = DevuelveCampo(StrSQL, cCONNECT)
            StrSQL = "SELECT Nom_TemCli FROM TG_TemCli WHERE Cod_Cliente='" & varCod_Cliente & "' AND Cod_TemCli='" & txtCod_TemCli.Text & "'"
            txtNom_TemCli.Text = DevuelveCampo(StrSQL, cCONNECT)
            
            StrSQL = "SELECT Cod_TemCli FROM TG_TemCli WHERE Cod_Cliente='" & varCod_Cliente & "' AND Cod_TemCli='" & txtCod_TemCli.Text & "'"
            varCod_TemCli = DevuelveCampo(StrSQL, cCONNECT)
            
'            HabilitaMant Me.FBEstCli, ""
'            HabilitaMant Me.FBEstPro, ""
            
        End If
            FBBuscar.SetFocus
    End If
End Sub
Private Sub cmdBusca_Temporada_Click()
    Dim oTipo As New frmBusqGeneral
    Set oTipo.oParent = Me
    StrSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'"
    oTipo.sQuery = "SELECT  Cod_TemCli as Código, Nom_TemCli as Descripción FROM TG_TemCli WHERE Cod_Cliente='" & DevuelveCampo(StrSQL, cCONNECT) & "'"
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If Codigo <> "" Then
        txtCod_TemCli.Text = Codigo
        txtNom_TemCli.Text = Descripcion
    End If
    Codigo = ""
    Descripcion = ""
    Set oTipo = Nothing
End Sub


Private Sub TxtCot_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(TxtCot.Text) = "" Then
            TipoBusq = ""
            MsgBox "Debe ingresar un número de Cotización", vbInformation, "Cotización"
        Else
            FBBuscar.SetFocus
'            HabilitaMant Me.FBEstCli, ""
'            HabilitaMant Me.FBEstPro, ""
            
        End If
    Else
         SoloNumeros TxtCot, KeyAscii, False, 0, 5
    End If
End Sub

Sub GeneraReportes()
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim Usu As String
Dim StrSQL As String
    StrSQL = "select tip_fabrica from tg_control"
    If DevuelveCampo(StrSQL, cCONNECT) = 1 Then
        'Ruta = App.Path & "\prototipo.xlt"
        Ruta = vRuta & "\prototipo.xlt"
    Else
        'Ruta = App.Path & "\prototipoD.xlt"
        Ruta = vRuta & "\prototipoD.xlt"
    End If
    StrSQL = "SELECT  isnull(observaciones,'') as Observaciones FROM TG_COTIZACION WHERE Num_Solicitud_Cons=" & TxtCot.Text
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", varCod_Cliente, varCod_TemCli, TxtCot.Text, cCONNECT, vemp, txtDes_Cliente, txtNom_TemCli, DevuelveCampo(StrSQL, cCONNECT), vusu, "", "", ""
    Set oo = Nothing
Exit Sub
hand:
    ErrorHandler Err, "GeneraReportes"
    Set oo = Nothing
End Sub

Sub ImprimirResumen()
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim Usu As String
Dim StrSQL As String
        'Ruta = "C:\Archivos de programa\Gestion de Pedidos\ResumenPrecios.xlt"
        Ruta = vRuta & "\ResumenPrecios.xlt"
    
    StrSQL = "SELECT  isnull(observaciones,'') as Observaciones FROM TG_COTIZACION WHERE Num_Solicitud_Cons=" & TxtCot.Text
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", cCONNECT, TxtCot.Text, txtDes_Cliente, txtNom_TemCli, vemp
    Set oo = Nothing
Exit Sub
hand:
    ErrorHandler Err, "ImprimirResumen"
    Set oo = Nothing
End Sub

Sub ImprimirEstilo()
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim Usu As String
Dim StrSQL As String
        'Ruta = "C:\Archivos de programa\Gestion de Pedidos\ResumenPrecios.xlt"
        Ruta = vRuta & "\Estilo.xlt"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", varCod_Cliente, varCod_TemCli, TxtCot.Text, cCONNECT, vemp, Trim(gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index)), Trim(gexCotizaciones.Value(gexCotizaciones.Columns("version").Index))
    Set oo = Nothing
Exit Sub
hand:
    ErrorHandler Err, "ImprimirEstilo"
    Set oo = Nothing
End Sub

Sub CAMBIOESTADO(ByVal rpta As String)
On Error GoTo hand
Dim rs As New ADODB.Recordset

rs.Open "EXEC UP_CAMBIA_ESTADO_COTIZACION " & varNumCotizacion & ",'" & gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index) & "','" & gexCotizaciones.Value(gexCotizaciones.Columns("Version").Index) & "','" & rpta & "'", cCONNECT, adOpenStatic

MsgBox "El cambio se realizó satisfactoriamente", vbInformation, "Cotizacion"
Exit Sub
hand:
    ErrorHandler Err, "CAMBIOESTADO"
    Set rs = Nothing
End Sub

Function EliminarEstilo() As Boolean
On Error GoTo hand
Dim rs As New ADODB.Recordset


If (MsgBox("Desea Eliminar el Registro", vbYesNo + vbDefaultButton2, "Confirmacion")) = vbYes Then
    ExecuteSQL cCONNECT, "EXEC TG_ELIMINA_ESTILO_CLIENTE_DE_COTIZACION " & TxtCot.Text & ",'" & Trim(gexCotizaciones.Value(gexCotizaciones.Columns("Est.Cliente").Index)) & "','" & gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index) & "','" & gexCotizaciones.Value(gexCotizaciones.Columns("Version").Index) & "'"
    'rs.Open "EXEC TG_ELIMINA_ESTILO_CLIENTE_DE_COTIZACION " & TxtCot.Text & ",'" & Trim(gexCotizaciones.Value(gexCotizaciones.Columns("Est.Cliente").Index)) & "'", cCONNECT, adOpenStatic
    EliminarEstilo = True
    MsgBox "Se elimino satisfactoriamente", vbInformation, "Cotizacion"
End If
Exit Function
hand:
    EliminarEstilo = False
    MsgBox Err.Description, vbCritical, "Mensaje del Sistema"
    'Set rs = Nothing
End Function


Sub CAMBIOESTADOTOTAL(ByVal rpta As String)
On Error GoTo hand
Dim rs As New ADODB.Recordset

rs.Open "EXEC UP_CAMBIA_ESTADO_COTIZACION_TOTAL " & varNumCotizacion & ",'" & rpta & "'", cCONNECT, adOpenStatic

MsgBox "El cambio se realizó satisfactoriamente", vbInformation, "Cotizacion"
Exit Sub
hand:
    ErrorHandler Err, "CAMBIOESTADO"
    Set rs = Nothing
End Sub

Sub AGREGA_ESTILO()
On Error GoTo hand
    Dim rs As ADODB.Recordset
    Dim oTipo As New frmBusqGeneral
    Set oTipo.oParent = Me
    oTipo.sQuery = "select cod_estcli AS Codigo,des_estcli as Descripcion from tg_estclitem where cod_cliente='" & varCod_Cliente & "' and cod_TemCli='" & varCod_TemCli & "' and num_solicitud_cons=0"
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If Codigo <> "" Then
        Set rs = New ADODB.Recordset
        rs.Open "exec UP_GENERA_COTIZACION " & varNumCotizacion & ",'" & varCod_Cliente & "','" & varCod_TemCli & "','" & Trim(Codigo) & "',NULl,NULL,NULL,'',''", cCONNECT, adOpenStatic
        CARGAGRID
    End If
    Codigo = ""
    Descripcion = ""
    Set oTipo = Nothing
    Set rs = Nothing
    
Exit Sub
hand:
    ErrorHandler Err, "CAMBIOESTADO"
    Set rs = Nothing
End Sub



Private Sub CmdBuscaFabrica_Click()
    Call Me.BUSCA_FABRICA(3)
End Sub

Private Sub txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(Me.txtcod_Fabrica.Text) = "" Then
        Call Me.BUSCA_FABRICA(3)
    Else
        Call Me.BUSCA_FABRICA(1)
    End If
End If

End Sub

Private Sub TxtCod_ordpro_KeyPress(KeyAscii As Integer)
    txtFec_Ultimo_Proceso.Text = ""
    If KeyAscii = 13 Then
        If txtCod_Ordpro = "" Then
        Else
            Me.txtCod_Ordpro = Right("00000" & Trim(txtCod_Ordpro.Text), 5)
            TxtCot = FixNulos(DevuelveCampo("SM_BUSCA_COTIZACION_OP '" & txtcod_Fabrica.Text & "','" & txtCod_Ordpro.Text & "'", cCONNECT), vbString)
            TipoBusq = "O"
            varNumCotizacion = Val(TxtCot.Text)
            txtFec_Ultimo_Proceso.Text = DevuelveCampo("SELECT ISNULL(FEC_ULTIMO_PROCESO,'') FROM TG_Costos_OrdPro WHERE COD_FABRICA = '" & txtcod_Fabrica.Text & "' AND Cod_OrdPro = '" & txtCod_Ordpro.Text & "'", cCONNECT)
            If RTrim(txtFec_Ultimo_Proceso.Text) = "" Then txtFec_Ultimo_Proceso.Text = "Ninguna"
            CARGAGRID
            
        End If
    End If
End Sub



Public Sub BUSCA_OP(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    StrSQL = "SELECT cod_estpro FROM ES_ORDPRO WHERE COD_ORDPRO='" & Trim(Me.txtCod_Ordpro.Text) & "'"
                    StrSQL = DevuelveCampo(StrSQL, cCONNECT)
                    StrSQL = "SELECT Des_estpro FROM ES_ESTPRO WHERE COD_ESTPRO = '" & StrSQL & "'"
        Case 2, 3:
    End Select

End Sub

Public Sub BUSCA_FABRICA(Tipo As Integer)
    
    Select Case Tipo
        Case 1:
                    StrSQL = "SELECT Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE cod_Fabrica = '" & Trim(Me.txtcod_Fabrica.Text) & "' ORDER BY cod_Fabrica"
                    Me.txtNom_Fabrica.Text = Trim(DevuelveCampo(StrSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Nom_Fabrica LIKE '%" & Trim(Me.txtNom_Fabrica.Text) & "%' ORDER BY Abr_Fabrica"
                    Else
                        oTipo.sQuery = "SELECT cod_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA ORDER BY cod_Fabrica"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtcod_Fabrica.Text = Trim(Codigo)
                        Me.txtNom_Fabrica.Text = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    Me.txtCod_Ordpro.SetFocus
End Sub



Private Sub VerificaFabrica(ByRef objFabrica As TextBox, ByRef objNombreFabrica As TextBox)
    Dim sSQL As String
    Dim iRet As String
    
    sSQL = "SELECT count(*) FROM TG_Fabrica "
    iRet = DevuelveCampo(sSQL, cCONNECT)
    If iRet = 1 Then
        sSQL = "SELECT Cod_Fabrica FROM TG_Fabrica "
        objFabrica.Text = DevuelveCampo(sSQL, cCONNECT)
        
        sSQL = "SELECT Nom_Fabrica FROM TG_Fabrica "
        objNombreFabrica.Text = DevuelveCampo(sSQL, cCONNECT)
        objFabrica.Enabled = False
        objNombreFabrica.Enabled = False
        
    End If
End Sub



Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim cotizacion As Integer
Dim vMessage As Variant
Dim vRecalculo As String
Dim vCalculaGlobal As String

vRecalculo = "N"
'Dim sNombreEmpresa  As String

    'sNombreEmpresa = DevuelveCampo("select Des_Empresa from seguridad..seg_empresas where cod_empresa = '" & vemp & "'", cCONNECT)

    If RTrim(gexCotizaciones.Value(gexCotizaciones.Columns("COD_ORDPRO").Index)) <> "COD_ORDPRO" Then
        If DevuelveCampo("SELECT ISNULL(FEC_ULTIMO_PROCESO,'') FROM TG_Costos_OrdPro WHERE COD_FABRICA = '" & txtcod_Fabrica.Text & "' AND Cod_OrdPro = '" & txtCod_Ordpro.Text & "'", cCONNECT) <> "" Then
            If DateDiff("d", DevuelveCampo("SELECT ISNULL(FEC_ULTIMO_PROCESO,'') FROM TG_Costos_OrdPro WHERE COD_FABRICA = '" & txtcod_Fabrica.Text & "' AND Cod_OrdPro = '" & txtCod_Ordpro.Text & "'", cCONNECT), Date) >= 60 Then
                vMessage = MsgBox("Han pasado mas de 60 dias desde el último cálculo de ésta NP. Desea ReCalcular nuevamente esta NP", vbYesNo, "Cotizacion")
                
                If vMessage = vbYes Then
                    vRecalculo = "S"
                Else
                    vRecalculo = "N"
                End If
            Else
              vRecalculo = "S"
            End If
        Else
           vRecalculo = "S"
        End If
        
        vCalculaGlobal = "N"
        If optAgrupada Then
            vCalculaGlobal = "S"
        End If
        
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\CotizadoReal.xlt"
        oo.Visible = True
        oo.DisplayAlerts = False
        'cotizacion = DevuelveCampo("SM_BUSCA_COTIZACION_OP '" & gexCotizaciones.Value(gexCotizaciones.Columns("COD_FABRICA").Index) & "','" & gexCotizaciones.Value(gexCotizaciones.Columns("COD_ORDPRO").Index) & "'", cCONNECT)
        
        oo.Run "Reporte", varNumCotizacion, gexCotizaciones.Value(gexCotizaciones.Columns("COD_FABRICA").Index), gexCotizaciones.Value(gexCotizaciones.Columns("COD_ORDPRO").Index), gexCotizaciones.Value(gexCotizaciones.Columns("Est.Cliente").Index), vRecalculo, vCalculaGlobal, sTipoEvaluacion, cCONNECT, "", "", "", ""
        
        Set oo = Nothing
    Else
        'Aviso "Debe Seleccionar una N/P", 1
    End If
    fraCotizadoReal.Visible = False
    
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion" & Err.Description, vbCritical, "Impresion"
End Sub


Private Sub txtPorcentaje_GotFocus()
SelectionText txtPorcentaje
End Sub

Private Sub txtPorcentaje_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
cmdActualiza.SetFocus
End If
SoloNumeros txtPorcentaje, KeyAscii, True, 2
End Sub



Private Sub HOJACOT()
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim RutaLogo As String
Dim Usu As String
Dim StrSQL As String
Dim rs As ADODB.Recordset
Dim vNumCotizacion  As Long
Dim vCod_EstProHoja As String
Dim vCod_VersionHoja As String

    vCod_EstProHoja = gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index)
    vCod_VersionHoja = gexCotizaciones.Value(gexCotizaciones.Columns("Version").Index)
    
    Set rs = CargarRecordSetDesconectado("Exec SM_GENERA_MATRIZ_COTIZACION_NUEVA_IMPRESION " & gexCotizaciones.Value(gexCotizaciones.Columns("cotiz").Index) & ",'" & vCod_EstProHoja & "','" & vCod_VersionHoja & "','" & "" & "','" & "" & "'", cCONNECT)
    
    
    StrSQL = "SELECT Ruta_Logo FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA = '" & vemp & "'"
    RutaLogo = DevuelveCampo(StrSQL, cCONNECT)
    
    'Ruta = vRuta & "\cotizacion.xlt"
    Ruta = vRuta & "\CotizacionVariantesImpresion.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
       
    vNumCotizacion = gexCotizaciones.Value(gexCotizaciones.Columns("cotiz").Index)
    
    
    oo.Run "reporte", rs, RutaLogo, vNumCotizacion, cCONNECT, _
                      vemp, vusu, vper, App.Path, "", cCONNECT, cSEGURIDAD, CInt(GetSetting("Visuales", "Settings", "Language", "1")), False
    Set oo = Nothing
    
Exit Sub
hand:
    ErrorHandler Err, "GeneraReportes"
    Set oo = Nothing
End Sub

