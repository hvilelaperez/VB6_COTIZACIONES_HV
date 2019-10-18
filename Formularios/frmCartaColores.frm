VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmCartaColores 
   Caption         =   "Carta de Colores"
   ClientHeight    =   7890
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9780
   Icon            =   "frmCartaColores.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7890
   ScaleWidth      =   9780
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command5 
      Caption         =   "..."
      Enabled         =   0   'False
      Height          =   315
      Left            =   2670
      TabIndex        =   13
      Top             =   6030
      Width           =   405
   End
   Begin VB.Frame Frame3 
      Height          =   2385
      Left            =   90
      TabIndex        =   33
      Top             =   4530
      Width           =   9525
      Begin VB.TextBox txtDes_Fam 
         Enabled         =   0   'False
         Height          =   315
         Left            =   3000
         TabIndex        =   17
         Top             =   1950
         Width           =   2595
      End
      Begin VB.CommandButton Command6 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   2580
         TabIndex        =   16
         Top             =   1950
         Width           =   405
      End
      Begin VB.TextBox txtNom_Cliente 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   315
         Left            =   3000
         TabIndex        =   11
         Top             =   1110
         Width           =   2595
      End
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   345
         Left            =   2580
         TabIndex        =   10
         Top             =   1080
         Width           =   405
      End
      Begin VB.TextBox TxtAbr_Cliente 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1470
         MaxLength       =   5
         TabIndex        =   9
         Top             =   1110
         Width           =   1095
      End
      Begin VB.TextBox txtCorrelativo 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Enabled         =   0   'False
         Height          =   315
         Left            =   1470
         Locked          =   -1  'True
         TabIndex        =   36
         Top             =   330
         Width           =   1485
      End
      Begin VB.TextBox txtDesc_CarCol 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1470
         TabIndex        =   8
         Top             =   690
         Width           =   4155
      End
      Begin VB.TextBox txtDes_TemCli 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   315
         Left            =   3000
         TabIndex        =   14
         Top             =   1530
         Width           =   2595
      End
      Begin VB.TextBox txtCod_TemCli 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1470
         MaxLength       =   4
         TabIndex        =   12
         Top             =   1500
         Width           =   1095
      End
      Begin VB.Frame FraTipo 
         Caption         =   "Tipo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   825
         Left            =   6450
         TabIndex        =   18
         Top             =   1320
         Width           =   2745
         Begin VB.OptionButton OpH 
            Caption         =   "Hilo"
            Enabled         =   0   'False
            Height          =   255
            Left            =   420
            TabIndex        =   35
            Top             =   360
            Value           =   -1  'True
            Width           =   795
         End
         Begin VB.OptionButton OpT 
            Caption         =   "Tela"
            Enabled         =   0   'False
            Height          =   345
            Left            =   1590
            TabIndex        =   34
            Top             =   360
            Width           =   1005
         End
      End
      Begin VB.TextBox txtCod_Fam 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1470
         TabIndex        =   15
         Top             =   1950
         Width           =   1095
      End
      Begin MSComCtl2.DTPicker DtFecCreacion 
         Height          =   315
         Left            =   7680
         TabIndex        =   37
         Top             =   720
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         CheckBox        =   -1  'True
         Format          =   17170433
         CurrentDate     =   37273
      End
      Begin VB.Label Label2 
         Caption         =   "Correlativo"
         Height          =   255
         Left            =   210
         TabIndex        =   43
         Top             =   420
         Width           =   855
      End
      Begin VB.Label Label3 
         Caption         =   "Descripción"
         Height          =   255
         Left            =   210
         TabIndex        =   42
         Top             =   810
         Width           =   1005
      End
      Begin VB.Label Label4 
         Caption         =   "Fec. Creación"
         Height          =   225
         Left            =   6450
         TabIndex        =   41
         Top             =   810
         Width           =   1065
      End
      Begin VB.Label Label1 
         Caption         =   "Cliente:"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   40
         Top             =   1170
         Width           =   765
      End
      Begin VB.Label Label5 
         Caption         =   "Temporada"
         Height          =   225
         Left            =   210
         TabIndex        =   39
         Top             =   1560
         Width           =   915
      End
      Begin VB.Label Label6 
         Caption         =   "Familia"
         Height          =   195
         Left            =   240
         TabIndex        =   38
         Top             =   1980
         Width           =   855
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Resutado"
      Height          =   2625
      Left            =   90
      TabIndex        =   21
      Top             =   1770
      Width           =   9525
      Begin GridEX20.GridEX gexColor 
         Height          =   2205
         Left            =   210
         TabIndex        =   7
         Top             =   330
         Width           =   9225
         _ExtentX        =   16272
         _ExtentY        =   3889
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         HoldSortSettings=   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         GridLineStyle   =   2
         HideSelection   =   2
         HeaderStyle     =   3
         ContScroll      =   -1  'True
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ImageCount      =   2
         ImagePicture1   =   "frmCartaColores.frx":030A
         ImagePicture2   =   "frmCartaColores.frx":0624
         RowHeaders      =   -1  'True
         DataMode        =   99
         HeaderFontName  =   "Tahoma"
         FontName        =   "Tahoma"
         ColumnHeaderHeight=   285
         SortKeysCount   =   1
         SortKey(1)      =   "frmCartaColores.frx":093E
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmCartaColores.frx":09A6
         FormatStyle(2)  =   "frmCartaColores.frx":0A86
         FormatStyle(3)  =   "frmCartaColores.frx":0BAE
         FormatStyle(4)  =   "frmCartaColores.frx":0C5E
         FormatStyle(5)  =   "frmCartaColores.frx":0D12
         FormatStyle(6)  =   "frmCartaColores.frx":0DEA
         FormatStyle(7)  =   "frmCartaColores.frx":0EA2
         ImageCount      =   2
         ImagePicture(1) =   "frmCartaColores.frx":0FAE
         ImagePicture(2) =   "frmCartaColores.frx":12C8
         PrinterProperties=   "frmCartaColores.frx":15E2
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Buscar Por:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1605
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   9495
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   480
         Left            =   8475
         Picture         =   "frmCartaColores.frx":17B2
         ScaleHeight     =   480
         ScaleWidth      =   600
         TabIndex        =   44
         Top             =   195
         Width           =   600
      End
      Begin VB.OptionButton OptCliente 
         Caption         =   "Cliente"
         Height          =   225
         Left            =   4860
         TabIndex        =   5
         Top             =   390
         Width           =   1155
      End
      Begin VB.OptionButton OptNumero 
         Caption         =   "Número"
         Height          =   225
         Left            =   2040
         TabIndex        =   4
         Top             =   420
         Value           =   -1  'True
         Width           =   1095
      End
      Begin FunctionsButtons.FunctButt FunctBuscar 
         Height          =   495
         Left            =   8130
         TabIndex        =   6
         Top             =   795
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
      Begin VB.Frame FraNumero 
         Height          =   795
         Left            =   180
         TabIndex        =   1
         Top             =   630
         Width           =   7755
         Begin VB.TextBox TxtDescripcion 
            Height          =   345
            Left            =   2370
            TabIndex        =   32
            Top             =   330
            Width           =   3975
         End
         Begin VB.CommandButton Command2 
            Caption         =   "..."
            Height          =   375
            Left            =   2010
            TabIndex        =   31
            Top             =   300
            Width           =   345
         End
         Begin VB.TextBox TxtNumero 
            Height          =   315
            Left            =   1200
            TabIndex        =   3
            Top             =   330
            Width           =   825
         End
         Begin VB.Label Label1 
            Caption         =   "Número:"
            Height          =   225
            Index           =   0
            Left            =   420
            TabIndex        =   2
            Top             =   360
            Width           =   705
         End
      End
      Begin VB.Frame FraCliente 
         Height          =   825
         Left            =   180
         TabIndex        =   22
         Top             =   600
         Width           =   7755
         Begin VB.TextBox TxtNomCliente 
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   315
            Left            =   2190
            TabIndex        =   28
            Top             =   390
            Width           =   1485
         End
         Begin VB.TextBox TxtNomTemp 
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   315
            Left            =   5970
            TabIndex        =   27
            Top             =   360
            Width           =   1485
         End
         Begin VB.CommandButton Command1 
            Caption         =   "..."
            Height          =   315
            Left            =   1770
            TabIndex        =   26
            Top             =   390
            Width           =   405
         End
         Begin VB.TextBox TxtCliente 
            Height          =   315
            Left            =   1020
            MaxLength       =   5
            TabIndex        =   25
            Top             =   390
            Width           =   735
         End
         Begin VB.TextBox TxtCodTemcli 
            Height          =   315
            Left            =   4890
            MaxLength       =   3
            TabIndex        =   24
            Top             =   360
            Width           =   735
         End
         Begin VB.CommandButton Command4 
            Caption         =   "..."
            Height          =   315
            Left            =   5580
            TabIndex        =   23
            Top             =   360
            Width           =   405
         End
         Begin VB.Label Label1 
            Caption         =   "Cliente:"
            Height          =   315
            Index           =   2
            Left            =   150
            TabIndex        =   30
            Top             =   360
            Width           =   765
         End
         Begin VB.Label Label1 
            Caption         =   "Temporada:"
            Height          =   315
            Index           =   4
            Left            =   3930
            TabIndex        =   29
            Top             =   360
            Width           =   885
         End
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5250
      TabIndex        =   20
      Top             =   7080
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmCartaColores.frx":1ABC
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   1260
      TabIndex        =   19
      Top             =   7140
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmCartaColores.frx":1B9D
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   9300
      Top             =   7170
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmCartaColores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Rs_Color As ADODB.Recordset
Dim vOpc As Integer
Dim Estado As String
Dim Strsql As String
Public Codigo, Descripcion As String
Dim vCodCliente As String

Private Sub Command1_Click()
    Set frmBusqGeneral.oParent = Me
    frmBusqGeneral.sQuery = "select Abr_cliente AS Codigo,nom_cliente as Descripcion from tg_cliente order by 2"
    frmBusqGeneral.CARGAR_DATOS
    frmBusqGeneral.Show 1
    TxtNomCliente.Text = Descripcion
    TxtCliente.Text = Codigo
    If Codigo <> "" Then Me.TxtCodTemcli.SetFocus
End Sub

Private Sub Command2_Click()
    Set frmBusqGeneral.oParent = Me
    frmBusqGeneral.sQuery = "select corr_carta AS Codigo,Descripcion from LB_CARTACOL_DG "
    frmBusqGeneral.CARGAR_DATOS
    frmBusqGeneral.Show 1
    txtDescripcion.Text = Descripcion
    TxtNumero.Text = Codigo
End Sub

Private Sub Command3_Click()
    Set frmBusqGeneral.oParent = Me
    frmBusqGeneral.sQuery = "select abr_cliente AS Codigo,nom_cliente as Descripcion from tg_cliente  order by 1"
    frmBusqGeneral.CARGAR_DATOS
    frmBusqGeneral.Show 1
    txtNom_Cliente.Text = Descripcion
    txtAbr_Cliente.Text = Codigo
    vCodCliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente='" & Codigo & "'", cCONNECT)
    Descripcion = ""
    Codigo = ""
    TxtNomTemp.Text = ""
    TxtCodTemcli.Text = ""
End Sub

Private Sub Command4_Click()
Dim CodCliente As String
    If Trim(TxtCliente.Text) <> "" Then
    CodCliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente='" & TxtCliente.Text & "'", cCONNECT)
        Set frmBusqGeneral.oParent = Me
        frmBusqGeneral.sQuery = "select cod_temcli AS Codigo,nom_temcli as Descripcion from TG_TEMCLI where cod_cliente='" & CodCliente & "'"
        frmBusqGeneral.CARGAR_DATOS
        frmBusqGeneral.Show 1
        TxtNomTemp.Text = Descripcion
        TxtCodTemcli.Text = Codigo
        Descripcion = ""
        Codigo = ""
    End If
End Sub

Private Sub Command5_Click()
Dim CodCliente As String
    If Trim(txtAbr_Cliente.Text) <> "" Then
    CodCliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente='" & txtAbr_Cliente.Text & "'", cCONNECT)
        Set frmBusqGeneral.oParent = Me
        frmBusqGeneral.sQuery = "select cod_temcli AS Codigo,nom_temcli as Descripcion from TG_TEMCLI where cod_cliente='" & CodCliente & "'"
        frmBusqGeneral.CARGAR_DATOS
        frmBusqGeneral.Show 1
        txtDes_TemCli.Text = Descripcion
        txtCod_TemCli.Text = Codigo
        Descripcion = ""
        Codigo = ""
    End If
End Sub

Private Sub Command6_Click()
    If OpT.Value = True Then
        Set frmBusqGeneral.oParent = Me
        frmBusqGeneral.sQuery = "select cod_famtela AS Codigo,des_famtela as Descripcion from tx_famtela"
        frmBusqGeneral.CARGAR_DATOS
        frmBusqGeneral.Show 1
        txtDes_Fam.Text = Descripcion
        txtCod_Fam.Text = Codigo
        Descripcion = ""
        Codigo = ""
    End If
End Sub

Private Sub Form_Load()
    OptNumero.Value = True
    OptCliente.Value = False
    FraCliente.Visible = False
    FunctBuscar.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    Me.FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    Me.MantFunc1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    vOpc = 1
    Call CARGA_GRID(vOpc, 0, "", "")
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim CodCliente As String
If vOpc = 1 Then
    Call CARGA_GRID(1, Int(Val(TxtNumero.Text)), "", "")
Else
    CodCliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente='" & TxtCliente.Text & "'", cCONNECT)
    Call CARGA_GRID(2, 0, CodCliente, TxtCodTemcli.Text)
End If
FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
FunctButt1.SetFocus
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
If Not Rs_Color.EOF And Not Rs_Color.BOF Then
    Select Case ActionName
        Case "COLORES"
            frmColores.vNumCarta = gexColor.Value(gexColor.Columns("Correlativo").Index)
            frmColores.varTip_Carta = gexColor.Value(gexColor.Columns("Tipo Carta").Index)
            
            frmColores.varCod_Cliente = gexColor.Value(gexColor.Columns("Cod_Cliente").Index)
            frmColores.varCod_TemCli = gexColor.Value(gexColor.Columns("Cod_TemCli").Index)
            
            frmColores.CARGA_GRID
            frmColores.Caption = "Colores de Carta # " & gexColor.Value(gexColor.Columns("Correlativo").Index)
            frmColores.Show 1
        Case "COPIAR"
            frmSeleccionColor.vNumCarta = gexColor.Value(gexColor.Columns("Correlativo").Index)
            frmSeleccionColor.vTipoCarta = gexColor.Value(gexColor.Columns("Tipo Carta").Index)
            frmSeleccionColor.Show 1
        Case "IMPRIMIR"
            If gexColor.RowCount > 0 Then Reporte
        Case "SALIR"
            Unload Me
    End Select

End If
End Sub

Private Sub gexColor_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    If gexColor.RowCount = 0 Then Exit Sub
    
    txtCorrelativo.Text = gexColor.Value(gexColor.Columns("Correlativo").Index)
    txtDesc_CarCol.Text = gexColor.Value(gexColor.Columns("Descripcion").Index)
    txtAbr_Cliente.Text = gexColor.Value(gexColor.Columns("Cliente-Abr").Index)
    txtNom_Cliente.Text = DevuelveCampo("select nom_cliente From tg_cliente where cod_cliente='" & gexColor.Value(gexColor.Columns("cod_cliente").Index) & "'", cCONNECT)
    txtCod_TemCli.Text = gexColor.Value(gexColor.Columns("cod_temcli").Index)
    txtDes_TemCli.Text = gexColor.Value(gexColor.Columns("Temporada").Index)
    If gexColor.Value(gexColor.Columns("Tipo Carta").Index) = "H" Then
        OpH.Value = True
        OpT.Value = False
        Call Ver_Familia(False)
    Else
        OpH.Value = False
        OpT.Value = True
        Call Ver_Familia(True)
        txtCod_Fam.Text = gexColor.Value(gexColor.Columns("cod_famTela").Index)
        txtDes_Fam.Text = gexColor.Value(gexColor.Columns("Familia").Index)
    End If

'    DtFecCreacion.Value = Date
    
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo hand
Select Case ActionName
    Case "ADICIONAR"
        HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Estado = "NUEVO"
        Call Limpia_Campos
        Call HABILITA_CAMPOS(True)
        
        If OptCliente.Value = True Then
            Me.txtAbr_Cliente.Text = Me.TxtCliente.Text
            Me.txtNom_Cliente.Text = Me.TxtNomCliente.Text
            Me.txtCod_TemCli.Text = Me.TxtCodTemcli.Text
            Me.txtDes_TemCli.Text = Me.TxtNomTemp.Text
        End If
        
        txtDesc_CarCol.SetFocus
    Case "MODIFICAR"
        HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Estado = "MODIFICAR"
        Call HABILITA_CAMPOS(True)
    Case "ELIMINAR"
'        If ValidaFlag And ValidaItem Then
'            Datos "b", True
'            LIMPIA
'            Datos "v", False
'            Deshabilita
'        End If

        If VALIDA_ELIMINACION = True Then
            Call ELIMINA_DATOS
        End If

    Case "GRABAR"
        If Validar = False Then Exit Sub
        SALVAR_DATOS
        Call Limpia_Campos
        Call HABILITA_CAMPOS(False)
        HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
        
    Case "DESHACER"
        HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
        Limpia_Campos
        Call FunctBuscar_ActionClick(0, 0, "")
        Call HABILITA_CAMPOS(False)
    Case "SALIR"
        Unload Me
End Select
Exit Sub
hand:
ErrorHandler Err, "MantFunc1_ActionClick"

End Sub

Private Sub OpH_Click()
    Ver_Familia False
End Sub

Private Sub OpT_Click()
    Ver_Familia True
End Sub

Private Sub OptCliente_Click()
    vOpc = 2
    FraNumero.Visible = False
    FraCliente.Visible = True
    LIMPIA_CABECERA
End Sub

Private Sub OptNumero_Click()
    vOpc = 1
    FraCliente.Visible = False
    FraNumero.Visible = True
    LIMPIA_CABECERA
End Sub

Private Sub txtAbr_Cliente_KeyPress(KeyAscii As Integer)
On Error GoTo hand
    If KeyAscii = 13 Then
        If Trim(txtAbr_Cliente.Text) = "" Then
            Command3_Click
        Else
            Strsql = "SELECT Nom_Cliente FROM TG_CLIENTE WHERE Abr_Cliente LIKE '" & Trim(txtAbr_Cliente.Text) & "%'"
            txtNom_Cliente.Text = DevuelveCampo(Strsql, cCONNECT)
        End If
    End If
            vCodCliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente='" & txtAbr_Cliente & "'", cCONNECT)
Exit Sub
hand:
ErrorHandler Err, "txtAbr_Cliente_KeyPress"

End Sub

Private Sub TxtCliente_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        TxtNomCliente.Text = DevuelveCampo("select nom_cliente from tg_cliente where abr_cliente='" & TxtCliente.Text & "'", cCONNECT)
        If Trim(TxtNomCliente.Text) = "" Then
            MsgBox "Código no existe", vbCritical, "Carta Colores"
            LIMPIA_CABECERA
        Else
            TxtCodTemcli.SetFocus
        End If
    End If
End Sub


Private Sub txtCod_Fam_KeyPress(KeyAscii As Integer)
On Error GoTo hand
    If KeyAscii = 13 Then
        If Trim(txtCod_Fam.Text) = "" Then
            Command6_Click
        Else
            If DevuelveCampo("select Count(*) from tx_famtela where cod_famtela='" & Trim(txtCod_Fam.Text) & "'", cCONNECT) <= 0 Then
                 MsgBox "La Familia no existe", vbInformation
                 txtCod_Fam = ""
                 txtDes_Fam = ""
                 Exit Sub
             Else
                Strsql = "SELECT des_famtela FROM tx_Famtela WHERE cod_famtela='" & Trim(txtCod_Fam.Text) & "'"
                txtDes_Fam.Text = DevuelveCampo(Strsql, cCONNECT)
            End If
        End If
    End If
Exit Sub
hand:
ErrorHandler Err, "txtCod_Fam_KeyPress"

End Sub

Private Sub txtCod_TemCli_KeyPress(KeyAscii As Integer)
On Error GoTo hand
    If KeyAscii = 13 Then
        If Trim(txtCod_TemCli.Text) = "" Then
            Command5_Click
        Else
            If DevuelveCampo("select Count(*) from tg_temcli where cod_temcli='" & Trim(txtCod_TemCli.Text) & "' and cod_cliente='" & vCodCliente & "'", cCONNECT) <= 0 Then
                 MsgBox "Temporada no existe", vbInformation
                 txtCod_TemCli = ""
                 txtDes_TemCli = ""
                 Exit Sub
             Else
                Strsql = "SELECT Nom_temcli FROM TG_TEMCLI WHERE cod_temcli='" & Trim(txtCod_TemCli.Text) & "' and cod_cliente='" & vCodCliente & "'"
                txtDes_TemCli.Text = DevuelveCampo(Strsql, cCONNECT)
            End If
        End If
    End If
Exit Sub
hand:
ErrorHandler Err, "txtCod_TemCli_KeyPress"
End Sub

Private Sub TxtCodTemcli_KeyDown(KeyCode As Integer, Shift As Integer)
Dim CodCliente As String
    If KeyCode = vbKeyReturn Then
        If Trim(TxtCliente.Text) <> "" Then
            CodCliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente='" & TxtCliente.Text & "'", cCONNECT)
            TxtNomTemp.Text = DevuelveCampo("select nom_temcli from TG_TEMCLI where cod_cliente='" & CodCliente & "' and cod_temcli='" & Trim(TxtCodTemcli.Text) & "'", cCONNECT)
            FunctBuscar.SetFocus
        Else
            MsgBox "No ha seleccionado el cliente", vbCritical, "Carta Colores"
        End If
    End If
End Sub

Private Sub txtDes_Fam_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Len(txtDes_Fam) > 4 Then
         If DevuelveCampo("select count(*) from tx_Famtela where des_famTela like '" & txtDes_Fam & "%'", cCONNECT) > 1 Then
             frmBusqGeneral.sQuery = "select cod_famtela as Codigo, des_famtela as Descripcion from tx_famtela where des_famtela like '" & txtDes_Fam & "%'  order by 2 "
             Set frmBusqGeneral.oParent = Me
             frmBusqGeneral.CARGAR_DATOS
             frmBusqGeneral.Show 1
             txtCod_Fam.Text = Codigo
             txtDes_Fam.Text = Descripcion
             Codigo = ""
             Descripcion = ""
         Else
             If DevuelveCampo("select count(*) from tx_Famtela where des_famTela like '" & txtDes_Fam & "%'", cCONNECT) <= 0 Then
                 MsgBox "Familia no existe", vbInformation
                 Exit Sub
             Else
                 txtDes_Fam.Text = DevuelveCampo("select des_famTela from tx_Famtela where des_famTela like '" & txtDes_Fam.Text & "%'", cCONNECT)
                 txtCod_Fam.Text = DevuelveCampo("select cod_famtela from tx_Famtela where des_famTela like '" & txtDes_Fam.Text & "%'", cCONNECT)
             End If
         End If
    Else
        MsgBox "El Texto Ingresado debe contar con un mínimo de 5 caracteres", vbInformation
        txtDes_Fam.SetFocus
    End If

End If

End Sub

Private Sub txtDes_TemCli_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 '   If ExisteCampo("Des_EstCli", "tg_estclitem", TxtEstiloCli, cCONNECT, True) = False Then MsgBox "El estilo no existe", vbInformation: Exit Sub
    If Len(txtDes_TemCli) > 4 Then
         If DevuelveCampo("select count(*) from tg_temcli where Nom_TemCli like '" & txtDes_TemCli & "%' and cod_cliente='" & vCodCliente & "'", cCONNECT) > 1 Then
             frmBusqGeneral.sQuery = "select Cod_TemCli as Codigo, Nom_TemCli as Descripcion from tg_temcli where Nom_TemCli like '" & txtDes_TemCli & "%' and cod_cliente='" & vCodCliente & "'  order by 2 "
             Set frmBusqGeneral.oParent = Me
             frmBusqGeneral.CARGAR_DATOS
             frmBusqGeneral.Show 1
             txtCod_TemCli.Text = Codigo
             txtDes_TemCli.Text = Descripcion
             Codigo = ""
             Descripcion = ""
         Else
             If DevuelveCampo("select Count(*) from tg_temcli where Nom_TemCli LIKE '" & txtDes_TemCli.Text & "%' and cod_cliente='" & vCodCliente & "'", cCONNECT) <= 0 Then
                 MsgBox "Temporada no existe", vbInformation
                 Exit Sub
             Else
                 txtDes_TemCli.Text = DevuelveCampo("select nom_temcli from tg_temcli where Nom_TemCli like '" & txtDes_TemCli.Text & "%' and cod_cliente='" & vCodCliente & "' ", cCONNECT)
                 txtCod_TemCli.Text = DevuelveCampo("select cod_temcli from tg_temcli where Nom_TemCli like '" & txtDes_TemCli.Text & "%' and cod_cliente='" & vCodCliente & "' ", cCONNECT)
             End If
         End If
    Else
        MsgBox "El Texto Ingresado debe contar con un mínimo de 5 caracteres", vbInformation
        txtDes_TemCli.SetFocus
    End If

End If
End Sub

Private Sub txtNom_Cliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Len(txtNom_Cliente) > 4 Then
            Strsql = "SELECT Abr_Cliente FROM TG_CLIENTE WHERE Nom_Cliente LIKE '" & Trim(txtNom_Cliente.Text) & "%'"
            If DevuelveCampo(Strsql, cCONNECT) > 1 Then
                Set frmBusqGeneral.oParent = Me
                frmBusqGeneral.sQuery = "SELECT Abr_Cliente as Codigo, nom_cliente as Descripcion FROM TG_CLIENTE WHERE Nom_Cliente LIKE '" & Trim(txtNom_Cliente.Text) & "%'"
                frmBusqGeneral.CARGAR_DATOS
                frmBusqGeneral.Show 1
                txtAbr_Cliente.Text = Codigo
                txtNom_Cliente.Text = Descripcion
                Codigo = ""
                Descripcion = ""
            Else
                If DevuelveCampo("select Count(*) from TG_CLIENTE where Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'", cCONNECT) <= 0 Then
                     MsgBox "Temporada no existe", vbInformation
                     Exit Sub
                 Else
                    txtAbr_Cliente.Text = DevuelveCampo(Strsql, cCONNECT)
                    Strsql = "SELECT Nom_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'"
                    txtNom_Cliente.Text = DevuelveCampo(Strsql, cCONNECT)
                End If
            End If
            vCodCliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente='" & Trim(txtAbr_Cliente.Text) & "'", cCONNECT)
        Else
            MsgBox "El Texto Ingresado debe contar con un mínimo de 5 caracteres", vbInformation
            txtNom_Cliente.SetFocus
        End If
    End If

End Sub


Private Sub TxtNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        txtDescripcion.Text = DevuelveCampo("select descripcion from LB_CARTACOL_DG where corr_Carta=" & Trim(TxtNumero.Text), cCONNECT)
        If Trim(txtDescripcion.Text) = "" Then
            MsgBox "Código no existe", vbCritical, "Carta de Colores"
            LIMPIA_CABECERA
        Else
            FunctBuscar.SetFocus
        End If
    End If
End Sub

Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
    Call SoloNumeros(TxtNumero, KeyAscii)
End Sub

Private Sub CARGA_GRID(Opcion As Integer, Correlativo As Integer, Cliente As String, Temporada As String)
    Set Rs_Color = New ADODB.Recordset
    Rs_Color.ActiveConnection = cCONNECT
    Rs_Color.CursorType = adOpenStatic
    Rs_Color.CursorLocation = adUseClient
    Rs_Color.LockType = adLockReadOnly

    Rs_Color.Open "EXEC UP_SEL_CARTACOLOR " & Opcion & "," & Correlativo & ",'" & Cliente & "','" & Temporada & "'"
    
    Set gexColor.ADORecordset = Rs_Color

    Configurar_Grid
    Call gexColor_RowColChange(0, 0)
End Sub

Private Sub LIMPIA_CABECERA()
    TxtCliente.Text = ""
    TxtNomCliente.Text = ""
    TxtCodTemcli.Text = ""
    TxtNomTemp.Text = ""
    TxtNumero.Text = ""
    txtDescripcion.Text = ""
End Sub

Private Sub Limpia_Campos()
    txtCorrelativo.Text = 0
    txtAbr_Cliente.Text = ""
    txtNom_Cliente.Text = ""
    txtDesc_CarCol.Text = ""
    txtCod_TemCli.Text = ""
    txtDes_TemCli.Text = ""
    txtCod_Fam.Text = ""
    txtDes_Fam.Text = ""
    OpH.Value = True
    OpT.Value = False
    DtFecCreacion.Value = Date
    Ver_Familia False
    
End Sub
Private Sub Ver_Familia(Valor As Boolean)
    txtCod_Fam.Visible = Valor
    txtDes_Fam.Visible = Valor
    Command6.Visible = Valor
    Label6.Visible = Valor
End Sub

Private Sub HABILITA_CAMPOS(Valor As Boolean)
    txtCorrelativo.Enabled = Valor
    txtAbr_Cliente.Enabled = Valor
    txtNom_Cliente.Enabled = Valor
    txtDesc_CarCol.Enabled = Valor
    txtCod_TemCli.Enabled = Valor
    txtDes_TemCli.Enabled = Valor
    txtCod_Fam.Enabled = Valor
    txtDes_Fam.Enabled = Valor
    txtCod_Fam.Enabled = Valor
    txtDes_Fam.Enabled = Valor
    OpT.Enabled = Valor
    OpH.Enabled = Valor
    
    Command3.Enabled = Valor
    Command5.Enabled = Valor
    Command6.Enabled = Valor
End Sub

Private Function Validar() As Boolean
If Trim(txtDesc_CarCol.Text) = "" Then
    Validar = False
    MsgBox "Ingrese la Descripción", vbCritical, Me.Caption
    txtDesc_CarCol.SetFocus
    Exit Function
End If

If Trim(txtAbr_Cliente.Text) = "" Then
    Validar = False
    MsgBox "Ingrese el Cliente", vbCritical, Me.Caption
    txtAbr_Cliente.SetFocus
    Exit Function
End If

If Trim(txtCod_TemCli.Text) = "" Then
    Validar = False
    MsgBox "Ingrese la Temporada", vbCritical, Me.Caption
    txtCod_TemCli.SetFocus
    Exit Function
End If

Validar = True
End Function

Private Function VALIDA_ELIMINACION() As Boolean
    Dim Strsql As String
    VALIDA_ELIMINACION = True
    
    Strsql = "SELECT COUNT(*) FROM lb_cartacol_det WHERE Corr_Carta = '" & Me.txtCorrelativo.Text & "'"
    If DevuelveCampo(Strsql, cCONNECT) > 0 Then
        VALIDA_ELIMINACION = False
        MsgBox "No se puede eliminar la Carta de Color, por que " & Chr(13) & " posee Colores relacionados. Sirvase verificar", vbInformation, "Mensaje"
        Exit Function
    End If
    
End Function

Private Sub SALVAR_DATOS()
Dim Reg As ADODB.Recordset
Dim Rs As New ADODB.Recordset
Dim vTipo As String
Dim Corr As Integer
On Error GoTo hand

    If OpT.Value = True Then
        vTipo = "T"
    Else
        vTipo = "H"
        txtCod_Fam.Text = ""
    End If
    
    Set Reg = New ADODB.Recordset
    Reg.CursorLocation = adUseClient

    If Estado = "NUEVO" Then
       Reg.Open "UP_MAN_CARTACOLOR 'I',0,'" & txtDesc_CarCol.Text & "','" & DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente='" & txtAbr_Cliente.Text & "'", cCONNECT) & "','" & txtCod_TemCli & "','" & vTipo & "','" & txtCod_Fam.Text & "'", cCONNECT
       Rs.Open "select correlativo_carta from tg_control", cCONNECT, adOpenStatic
       Corr = Rs(0).Value
    End If
    
    If Estado = "MODIFICAR" Then
       Reg.Open "UP_MAN_CARTACOLOR 'U'," & txtCorrelativo.Text & ",'" & txtDesc_CarCol.Text & "','" & DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente='" & txtAbr_Cliente.Text & "'", cCONNECT) & "','" & txtCod_TemCli & "','" & vTipo & "','" & txtCod_Fam.Text & "'", cCONNECT
       Corr = Trim(txtCorrelativo.Text)
    End If
    
    OptNumero.Value = True
    TxtNumero.Text = Corr
    Call TxtNumero_KeyDown(13, 0)
    Call FunctBuscar_ActionClick(0, 0, "")
    
Exit Sub
hand:
ErrorHandler Err, "SALVAR_DATOS"

End Sub

Private Sub ELIMINA_DATOS()
Dim Reg As ADODB.Recordset
Dim Rs As New ADODB.Recordset
Dim vTipo As String
Dim Corr As Integer
On Error GoTo hand

'    If OpT.Value = True Then
'        vTipo = "T"
'    Else
'        vTipo = "H"
'        txtCod_Fam.Text = ""
'    End If
    
    Set Reg = New ADODB.Recordset
    Reg.CursorLocation = adUseClient

    'If Estado = "MODIFICAR" Then
       Reg.Open "UP_MAN_CARTACOLOR 'D'," & txtCorrelativo.Text & ",'" & txtDesc_CarCol.Text & "','" & DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente='" & txtAbr_Cliente.Text & "'", cCONNECT) & "','" & txtCod_TemCli & "','" & vTipo & "','" & txtCod_Fam.Text & "'", cCONNECT
       'Corr = Trim(txtCorrelativo.Text)
    'End If
    
    'OptNumero.Value = True
    'TxtNumero.Text = Corr
    'Call TxtNumero_KeyDown(13, 0)
    Call FunctBuscar_ActionClick(0, 0, "")
    
Exit Sub
hand:
ErrorHandler Err, "SALVAR_DATOS"

End Sub


Private Sub Configurar_Grid()

    gexColor.Columns("cod_cliente").Visible = False
    gexColor.Columns("cod_temcli").Visible = False
    gexColor.Columns("cod_famTela").Visible = False
    
    gexColor.Columns("Correlativo").ColumnType = jgexIconAndText
    gexColor.Columns("Correlativo").HeaderIcon = 1
    gexColor.Columns("Correlativo").DefaultIcon = 1

    gexColor.Columns("Cliente-Abr").ColumnType = jgexIconAndText
    'gexColor.Columns("Cliente-Abr").HeaderIcon = 2
    gexColor.Columns("Cliente-Abr").DefaultIcon = 2

End Sub

Private Sub Reporte()
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim Usu As String

    frmSelecImpCarCol.Show 1
    If frmSelecImpCarCol.vModoImp <> "" Then
        If frmSelecImpCarCol.vModoImp = "R" Then
            Ruta = vRuta & "\CartaColoresResumen.XLT"
            'Ruta = "F:\LIVES_NUEVO\PEDIDOS\CartaColoresResumen.XLT"
        Else
            Ruta = vRuta & "\CartaColores.xlt"
            'Ruta = "F:\LIVES_NUEVO\PEDIDOS\CartaColores.xlt"
        End If
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open Ruta
        oo.Visible = True
        oo.DisplayAlerts = False
            
        oo.Run "reporte", cCONNECT, gexColor.Value(gexColor.Columns("Correlativo").Index), txtNom_Cliente.Text, txtDes_TemCli.Text, txtDesc_CarCol.Text, IIf(OpH.Value = True, "Hilo", "Tela"), txtDes_Fam.Text
    End If
    Set oo = Nothing
Exit Sub
hand:
    ErrorHandler Err, "GeneraReportes"
    Set oo = Nothing
End Sub
