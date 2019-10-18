VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmTotCapVendida 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Capacidad Vendida Mensual"
   ClientHeight    =   2370
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9180
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2370
   ScaleWidth      =   9180
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3315
      TabIndex        =   4
      Top             =   1695
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~IMPRIMIR~True~True~&Imprimir~0~0~1~~0~True~False~&Imprimir~~1~0~SALIR~True~True~&Salir~0~0~2~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame FraBuscar 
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
      Height          =   1500
      Left            =   15
      TabIndex        =   5
      Top             =   0
      Width           =   9105
      Begin VB.TextBox txtAbr_Cliente 
         Height          =   285
         Left            =   1485
         MaxLength       =   4
         TabIndex        =   1
         Top             =   660
         Width           =   1005
      End
      Begin VB.TextBox txtNom_Cliente 
         Height          =   285
         Left            =   2865
         MaxLength       =   50
         TabIndex        =   2
         Top             =   660
         Width           =   4200
      End
      Begin VB.CommandButton cmdBusCliente 
         Caption         =   "..."
         Height          =   330
         Left            =   2505
         TabIndex        =   6
         Tag             =   "..."
         Top             =   645
         Width           =   360
      End
      Begin VB.ComboBox cboOrdenacion 
         Height          =   315
         Left            =   1485
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   1035
         Width           =   2370
      End
      Begin MSComCtl2.DTPicker dtpMesAño 
         Height          =   315
         Left            =   1485
         TabIndex        =   0
         Top             =   285
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "yyyy/MM"
         Format          =   59768835
         CurrentDate     =   37347
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Cliente :"
         Height          =   195
         Left            =   270
         TabIndex        =   9
         Top             =   750
         Width           =   570
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Ordenado por:"
         Height          =   195
         Left            =   270
         TabIndex        =   8
         Top             =   1125
         Width           =   1020
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes Inicial :"
         Height          =   195
         Left            =   270
         TabIndex        =   7
         Top             =   360
         Width           =   1200
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   8370
      Top             =   1605
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmTotCapVendida"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String, Descripcion As String
Dim strSQL As String

Private Sub Form_Load()
    dtpMesAño = Date
    CARGA_COMBOS
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "SALIR"
        Unload Me
    End Select
End Sub

Private Sub txtAbr_Cliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCA_CLIENTE(1)
    End If
End Sub

Private Sub txtNom_Cliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCA_CLIENTE(2)
    End If
End Sub

Private Sub cmdBusCliente_Click()
    Call BUSCA_CLIENTE(3)
End Sub

Sub BUSCA_CLIENTE(Tipo As Integer)
    Select Case Tipo
        Case 1:
            strSQL = "SELECT Nom_Cliente FROM TG_CLIENTE WHERE Abr_Cliente = '" & Trim(Me.txtAbr_Cliente.Text) & "'"
            txtNom_Cliente = DevuelveCampo(strSQL, cCONNECT)
        Case 2, 3:
            Dim oTipo As New frmBusqGeneral
            Dim rs As New ADODB.Recordset
            Set oTipo.oParent = Me
            
            If Tipo = 2 Then
                oTipo.sQuery = "SELECT Abr_Cliente as Código, Nom_Cliente " & _
                "as Descripción FROM TG_CLIENTE WHERE Nom_Cliente like '%" _
                & Trim(txtNom_Cliente) & "%'  order by Abr_Cliente "
            Else
                oTipo.sQuery = "SELECT Abr_Cliente as Código, Nom_Cliente " & _
                "as Descripción FROM TG_CLIENTE order by Abr_Cliente"
            End If
            
            oTipo.Cargar_Datos
            oTipo.Show 1
            If Codigo <> "" Then
                txtAbr_Cliente = Trim(Codigo)
                txtNom_Cliente = Trim(Descripcion)
            End If
            Set oTipo = Nothing
            Set rs = Nothing
    End Select
End Sub

Sub CARGA_COMBOS()
    cboOrdenacion.Clear
    cboOrdenacion.AddItem "" & Space(100) & "0", 0
    cboOrdenacion.AddItem "Cliente y PO" & Space(100) & "1", 1
    cboOrdenacion.AddItem "O/P" & Space(100) & "2", 2
    cboOrdenacion.AddItem "Fechas y O/P" & Space(100) & "3", 3
    cboOrdenacion.ListIndex = 0
End Sub

Private Sub Reporte()
Dim oo As Object
Dim Ruta As String, vCod_Cliente As Variant
Dim RutaLogo, strSQL As String
On Error GoTo AceptarErr

    Screen.MousePointer = 11
    strSQL = "SELECT  Ruta_Logo FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA ='" & vemp & "'"
    RutaLogo = DevuelveCampo(strSQL, cCONNECT)
    RutaLogo = CStr(IIf(IsNull(RutaLogo), "", RutaLogo))
    
    strSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente = '" & _
             txtAbr_Cliente & "'"
    vCod_Cliente = DevuelveCampo(strSQL, cCONNECT)
    vCod_Cliente = CStr(IIf(IsNull(vCod_Cliente), "", vCod_Cliente))
    
    Set oo = CreateObject("excel.application")
    Ruta = vRuta & "\TotCapVendida.xlt"
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.Run "Reporte", CStr(vCod_Cliente), Format(dtpMesAño, "yyyy"), _
           Format(dtpMesAño, "mm"), CStr(cboOrdenacion.ListIndex), CStr(RutaLogo), cCONNECT
    Screen.MousePointer = 0
    oo.Visible = True
    Set oo = Nothing
Exit Sub
AceptarErr:
    ErrorHandler Err, "Aceptar"
    Set oo = Nothing
End Sub
