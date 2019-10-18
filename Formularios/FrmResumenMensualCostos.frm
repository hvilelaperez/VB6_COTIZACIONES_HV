VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmResumenMensualCostos 
   Caption         =   "Resumen Mensual Costos x NP"
   ClientHeight    =   4710
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5865
   LinkTopic       =   "Form1"
   ScaleHeight     =   4710
   ScaleWidth      =   5865
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1680
      TabIndex        =   2
      Top             =   4095
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmResumenMensualCostos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   3915
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   5775
      Begin VB.Frame Frame3 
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
         Left            =   135
         TabIndex        =   23
         Top             =   2955
         Width           =   5490
         Begin VB.OptionButton optEvalEstimada 
            Caption         =   "Estimada"
            Height          =   210
            Left            =   825
            TabIndex        =   25
            Top             =   375
            Value           =   -1  'True
            Width           =   1410
         End
         Begin VB.OptionButton optEvalReal 
            Caption         =   "Real"
            Height          =   255
            Left            =   3060
            TabIndex        =   24
            Top             =   375
            Width           =   1140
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
         Height          =   1215
         Left            =   120
         TabIndex        =   20
         Top             =   1665
         Width           =   5520
         Begin VB.OptionButton optAgrupada 
            Caption         =   "Resumen Global- Incluye N/Ps Sin Asociación y N/Ps Asociadas"
            Height          =   465
            Left            =   810
            TabIndex        =   22
            Top             =   525
            Width           =   3960
         End
         Begin VB.OptionButton optSimple 
            Caption         =   "Resumen de Cada N/P Independientemente"
            Height          =   210
            Left            =   810
            TabIndex        =   21
            Top             =   255
            Value           =   -1  'True
            Width           =   3870
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Opciones"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         Left            =   120
         TabIndex        =   4
         Top             =   120
         Width           =   1600
         Begin VB.OptionButton OptCliente 
            Caption         =   "Cliente - Est. Cli."
            Height          =   255
            Left            =   120
            TabIndex        =   7
            Top             =   1080
            Width           =   1455
         End
         Begin VB.OptionButton OptRelNps 
            Caption         =   "Relacion Nps"
            Height          =   255
            Left            =   120
            TabIndex        =   6
            Top             =   720
            Width           =   1335
         End
         Begin VB.OptionButton OptAnoMes 
            Caption         =   "Año - Mes"
            Height          =   255
            Left            =   120
            TabIndex        =   5
            Top             =   360
            Value           =   -1  'True
            Width           =   1095
         End
      End
      Begin VB.Frame FraRelNps 
         Height          =   1455
         Left            =   1800
         TabIndex        =   10
         Top             =   120
         Visible         =   0   'False
         Width           =   3855
         Begin VB.ListBox LstRelNps 
            Height          =   1035
            ItemData        =   "FrmResumenMensualCostos.frx":0090
            Left            =   2280
            List            =   "FrmResumenMensualCostos.frx":0092
            TabIndex        =   13
            Top             =   240
            Width           =   1455
         End
         Begin VB.TextBox TxtNp 
            Height          =   320
            Left            =   1200
            TabIndex        =   11
            Top             =   240
            Width           =   975
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Relacion Nps"
            Height          =   195
            Left            =   120
            TabIndex        =   12
            Top             =   360
            Width           =   960
         End
      End
      Begin VB.Frame FraCliente 
         Height          =   1095
         Left            =   1800
         TabIndex        =   14
         Top             =   120
         Visible         =   0   'False
         Width           =   3855
         Begin VB.TextBox TxtNomCliente 
            Enabled         =   0   'False
            Height          =   320
            Left            =   1440
            TabIndex        =   16
            Top             =   240
            Width           =   2295
         End
         Begin VB.TextBox TxtCodCliente 
            Height          =   320
            Left            =   720
            TabIndex        =   15
            Top             =   240
            Width           =   735
         End
         Begin VB.TextBox TxtEstCli 
            Height          =   320
            Left            =   720
            TabIndex        =   17
            Top             =   600
            Width           =   1335
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Cliente"
            Height          =   195
            Left            =   120
            TabIndex        =   19
            Top             =   360
            Width           =   480
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Est. Cli."
            Height          =   195
            Left            =   120
            TabIndex        =   18
            Top             =   720
            Width           =   525
         End
      End
      Begin VB.Frame FraAnoMes 
         Height          =   735
         Left            =   1800
         TabIndex        =   8
         Top             =   120
         Width           =   3855
         Begin VB.TextBox TxtMes 
            Height          =   320
            Left            =   2880
            TabIndex        =   1
            Top             =   240
            Width           =   855
         End
         Begin VB.TextBox TxtAno 
            Height          =   320
            Left            =   1560
            TabIndex        =   0
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Año - Mes"
            Height          =   195
            Left            =   360
            TabIndex        =   9
            Top             =   360
            Width           =   720
         End
      End
   End
End
Attribute VB_Name = "FrmResumenMensualCostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Dim sOpcion As String
Dim sNps As String

Public Codigo As String
Public Descripcion As String
Public sTipoEvaluacion As String

Private Sub Form_Load()
    sTipoEvaluacion = "E"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Reporte()
Dim oo As Object
Dim Ruta As String
Dim sEmpresa, strSQL As String
Dim sResumenNPsAsociadas As String
On Error GoTo AceptarErr

    strSQL = "SELECT Des_empresa FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA ='" & vemp & "'"
    sEmpresa = DevuelveCampo(strSQL, cCONNECT)
    
    Set oo = CreateObject("Excel.Application")
    
    Ruta = vRuta & "\ResumenMensualCostos.xlt"
    
    
    If OptAnoMes Then
        sOpcion = 1
    ElseIf OptRelNps Then
        Call lst_nps
        sOpcion = 2
    Else
        sOpcion = 3
    End If
    
    If optSimple.Value Then
        sResumenNPsAsociadas = "N"
    Else
        sResumenNPsAsociadas = "S"
    End If
    
    oo.Workbooks.Open Ruta
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", sOpcion, Trim(TxtAno.Text), Trim(TxtMes.Text), "001", sNps, Trim(TxtCodCliente.Tag), Trim(TxtEstCli.Text), sResumenNPsAsociadas, sTipoEvaluacion, cCONNECT, sEmpresa
    oo.Visible = True
    Set oo = Nothing
    Exit Sub
AceptarErr:
    ErrorHandler Err, "REPORTE"
    Set oo = Nothing
End Sub


Sub Habilita()
If OptAnoMes Then
    FraAnoMes.Visible = True
    FraRelNps.Visible = False
    FraCliente.Visible = False
ElseIf OptRelNps Then
    FraRelNps.Visible = True
    FraAnoMes.Visible = False
    FraCliente.Visible = False
Else
    FraAnoMes.Visible = False
    FraRelNps.Visible = False
    FraCliente.Visible = True
End If
LstRelNps.Clear
TxtMes.Text = ""
Me.TxtEstCli.Text = ""
End Sub

Private Sub OptAnoMes_Click()
Habilita
End Sub

Private Sub OptCliente_Click()
Habilita
End Sub

Private Sub optEvalEstimada_Click()
    sTipoEvaluacion = "E"
End Sub

Private Sub optEvalReal_Click()
    sTipoEvaluacion = "R"
End Sub

Private Sub OptRelNps_Click()
Habilita
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub TxtCodCliente_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(TxtCodCliente.Text) = "" Then
        Call BUSCA_CLIENTE
    Else
        TxtNomCliente.Text = DevuelveCampo("select nom_cliente from tg_cliente where abr_cliente ='" & TxtCodCliente.Text & "'", cCONNECT)
        SendKeys "{TAB}"
    End If
    Me.TxtCodCliente.Tag = DevuelveCampo("SELECT COD_CLIENTE FROM TG_CLIENTE WHERE ABR_CLIENTE='" & TxtCodCliente.Text & "'", cCONNECT)
End If
End Sub

Private Sub TxtEstCli_GotFocus()
If Trim(TxtCodCliente.Text) = "" Then
    MsgBox "Debe ingresar Cod. Cliente", vbInformation
    TxtCodCliente.SetFocus
End If
End Sub

Private Sub TxtEstCli_KeyPress(KeyAscii As Integer)
Dim cont As Integer
If KeyAscii = 13 Then
    If Trim(TxtEstCli.Text) = "" Then
        Call AYUDA_ESTCLI
    Else
        If Not ExisteCampo("cod_estcli", "es_ordpro", Trim(TxtEstCli.Text), cCONNECT) Then
            Aviso "Est. Cliente Inválido o Inexistente ", 2
            SelectionText TxtEstCli
            Exit Sub
        End If
        cont = DevuelveCampo("SELECT COUNT(*) FROM ES_ORDPRO WHERE COD_CLIENTE='" & TxtCodCliente.Tag & "' AND COD_ESTCLI='" & Trim(TxtEstCli.Text) & "'", cCONNECT)
        If cont = 0 Then
            Aviso "Est. Cliente no valido para cliente seleccionado", 2
            SelectionText TxtEstCli
            Exit Sub
        End If
        FunctButt1.SetFocus
    End If
End If
End Sub

Private Sub TxtMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub TxtMes_LostFocus()
TxtMes.Text = Right("00" & TxtMes.Text, 2)
End Sub

Private Sub TxtNp_GotFocus()
SelectionText TxtNp
End Sub

Private Sub TxtNp_KeyPress(KeyAscii As Integer)
Dim cont As Integer
If KeyAscii = vbKeyReturn Then
        If IsNumeric(TxtNp.Text) And Len(RTrim(TxtNp.Text)) > 0 Then
            TxtNp.Text = LPad(TxtNp, 5, "0")
        End If

        If Not ExisteCampo("cod_ordpro", "es_ordpro", Trim(TxtNp.Text) & "' AND COD_CLAPURORD='PO", cCONNECT) Then
            Aviso "Np Inválida o Inexistente ", 2
            SelectionText TxtNp
            Exit Sub
        End If
        LstRelNps.AddItem TxtNp
        TxtNp.Text = ""
        TxtNp.SetFocus
End If
End Sub

Sub lst_nps()
Dim i As Integer
    If LstRelNps.ListCount <= 0 Then
        Aviso "Debe seleccionar " & Me.OptRelNps.Caption, 1
        Exit Sub
    End If

    sNps = ""
    For i = 0 To LstRelNps.ListCount - 1
        LstRelNps.ListIndex = i
        sNps = sNps & LstRelNps.Text
        If i <> LstRelNps.ListCount - 1 Then
            sNps = sNps & ","
        End If
    Next
End Sub

Sub AYUDA_ESTCLI()
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset
Set oTipo.oParent = Me

oTipo.sQuery = "SELECT DISTINCT(COD_ESTCLI) AS Codigo From ES_ORDPRO WHERE COD_CLIENTE ='" & TxtCodCliente.Tag & "' AND  COD_CLAPURORD='PO' AND COD_ESTCLI IS NOT NULL"

oTipo.CARGAR_DATOS
oTipo.Show 1
If Codigo <> "" Then
    Me.TxtEstCli.Text = Trim(Codigo)
    Codigo = "": Descripcion = ""
    FunctButt1.SetFocus
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub


Sub BUSCA_CLIENTE()
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset
Set oTipo.oParent = Me

oTipo.sQuery = "SELECT abr_cliente AS 'Código', nom_cliente AS 'Descripción' FROM tg_cliente order by abr_cliente"

oTipo.CARGAR_DATOS
oTipo.Show 1
If Codigo <> "" Then
     Me.TxtCodCliente.Text = Trim(Codigo)
     Me.TxtNomCliente.Text = Trim(Descripcion)
     SendKeys "{TAB}"
     Codigo = "": Descripcion = ""
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub
