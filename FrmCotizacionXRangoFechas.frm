VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmCotizacionXRangoFechas 
   Caption         =   "Cotización Por Rango de Fechas - Relacion de Pedidos"
   ClientHeight    =   3120
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7710
   LinkTopic       =   "Form1"
   ScaleHeight     =   3120
   ScaleWidth      =   7710
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdRevisarAprobFob 
      Caption         =   "Revisar Aprobacion FOB"
      Height          =   495
      Left            =   5400
      TabIndex        =   15
      Top             =   2520
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000A&
      ForeColor       =   &H80000008&
      Height          =   2295
      Left            =   120
      TabIndex        =   2
      Top             =   0
      Width           =   7455
      Begin VB.Frame Frame2 
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   2520
         TabIndex        =   10
         Top             =   240
         Width           =   4815
         Begin MSComCtl2.DTPicker dtpinicio 
            Height          =   315
            Left            =   840
            TabIndex        =   11
            Top             =   0
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "yyyy/MM"
            Format          =   19333121
            CurrentDate     =   37347
         End
         Begin MSComCtl2.DTPicker dtpfin 
            Height          =   315
            Left            =   3120
            TabIndex        =   12
            Top             =   0
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "yyyy/MM"
            Format          =   19333121
            CurrentDate     =   37347
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Desde :"
            Height          =   195
            Left            =   120
            TabIndex        =   14
            Top             =   120
            Width           =   555
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Hasta :"
            Height          =   195
            Left            =   2520
            TabIndex        =   13
            Top             =   120
            Width           =   510
         End
      End
      Begin VB.Frame FraRelacion 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         Caption         =   "RELACION PEDIDOS"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   1425
         Left            =   2640
         TabIndex        =   6
         Top             =   720
         Visible         =   0   'False
         Width           =   4425
         Begin VB.ListBox lstOps 
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   840
            ItemData        =   "FrmCotizacionXRangoFechas.frx":0000
            Left            =   2040
            List            =   "FrmCotizacionXRangoFechas.frx":0002
            TabIndex        =   1
            Top             =   240
            Width           =   1845
         End
         Begin VB.TextBox TxtNp 
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   765
            Left            =   360
            MultiLine       =   -1  'True
            TabIndex        =   0
            Top             =   240
            Width           =   1050
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackColor       =   &H00E0E0E0&
            Caption         =   ">>"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   1440
            TabIndex        =   9
            Top             =   195
            Width           =   480
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "(Doble Click en Np para sacar de Lista)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   210
            Left            =   720
            TabIndex        =   8
            Top             =   1155
            Width           =   3150
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackColor       =   &H00E0E0E0&
            Caption         =   "NP"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   120
            TabIndex        =   7
            Top             =   277
            Width           =   195
         End
      End
      Begin VB.OptionButton optRangoFechas 
         Caption         =   "Por Rango de Fechas"
         Height          =   375
         Left            =   240
         TabIndex        =   5
         Top             =   240
         Value           =   -1  'True
         Width           =   1935
      End
      Begin VB.OptionButton OptListaPedidos 
         Caption         =   "Lista de Pedidos"
         Height          =   375
         Left            =   240
         TabIndex        =   4
         Top             =   720
         Width           =   1815
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   960
      TabIndex        =   3
      Top             =   2520
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"FrmCotizacionXRangoFechas.frx":0004
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1080
      Top             =   4200
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmCotizacionXRangoFechas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String, Descripcion As String
Dim strSql As String
Dim sNPs As String
Public sOpcion As String

Private Sub cmdRevisarAprobFob_Click()

    frmRevisarAprobFOB.sFecha1 = dtpinicio.Value
    frmRevisarAprobFOB.sFecha2 = dtpfin.Value
    frmRevisarAprobFOB.Buscar
    frmRevisarAprobFOB.Show 1
    
End Sub

Private Sub Form_Load()
dtpfin.Value = Date
dtpinicio.Value = Date
cmdRevisarAprobFob.Enabled = True
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "IMPRIMIR"
        Reporte ""
    Case "IMPRES"
        Reporte "S"
    Case "SALIR"
        Unload Me
    End Select
End Sub


Private Sub Reporte(ByVal Resumen As String)
    On Error GoTo SALTO_ERROR
    
    Dim oRs As New Recordset
    

    
    If optRangoFechas.Value = True Then
    sOpcion = "1"
    Else
    sOpcion = "2"
    Call lst_nps
    End If
    
    If sOpcion = "1" Then
    
    strSql = "EXEC tg_muestra_cotizaciones_realizadas_rango_fecha '" & dtpinicio.Value & "','" & dtpfin.Value & "','1','',''"
    
    Else
    
    strSql = "EXEC tg_muestra_cotizaciones_realizadas_rango_fecha null,null,'2','001','" & sNPs & "'"
        
    End If
    
    If Resumen = "S" Then
        strSql = strSql + ",'S'"
    End If
    
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs Is Nothing Or oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la consulta" & vbNewLine & _
               "e impresión solicitada.....", vbExclamation, Me.Caption
        Exit Sub
    End If
    Dim oo As Object
    Dim sRutaLogo As String
    
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    Set oo = CreateObject("excel.application")
    
    If Resumen = "S" Then
        oo.Workbooks.Open vRuta & "\rptCotizadoXRangoFechasResumen.XLT"
    Else
        oo.Workbooks.Open vRuta & "\rptCotizadoXRangoFechas.XLT"
    End If
    
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, "Rango de Fechas Desde: " & dtpinicio.Value & " Hasta : " & dtpfin.Value, sOpcion, sNPs
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
        MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub lstOps_DblClick()
lstOps.RemoveItem lstOps.ListIndex
End Sub


Private Sub OptListaPedidos_Click()
    FraRelacion.Visible = True
    TxtNp.SetFocus
    Frame2.Visible = False
    cmdRevisarAprobFob.Enabled = False
End Sub

Private Sub optRangoFechas_Click()
    lstOps.Clear
    FraRelacion.Visible = False
    Frame2.Visible = True
    cmdRevisarAprobFob.Enabled = True
End Sub

Private Sub TxtNp_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Call AgregarLista
'        If lstOps.ListCount > 501 Then
'            MsgBox "Ha llegado el limite de OP (500) en la lista, no" & vbNewLine & "puede seguir agregando alguna OP...", vbExclamation
'            Exit Sub
'        End If
'
'        If IsNumeric(TxtNp.Text) And Len(RTrim(TxtNp.Text)) > 0 Then
'            TxtNp.Text = LPad(TxtNp, 5, "0")
'        End If
'
'        If Not ExisteCampo("cod_ordpro", "es_ordpro", Trim(TxtNp.Text), cCONNECT) Then
'            Aviso "Np Inválida o Inexistente ", 2
'            SelectionText TxtNp
'            Exit Sub
'        Else
'            lstOps.AddItem TxtNp
'            TxtNp.Text = ""
'            TxtNp.SetFocus
'        End If
    End If
      
End Sub


Sub lst_nps()
Dim i As Integer
    If lstOps.ListCount <= 0 Then
        MsgBox "Debe seleccionar una NP ", vbCritical, "Seleccionar NP "
        Exit Sub
    End If
     
    sNPs = ""
    For i = 0 To lstOps.ListCount - 1
        lstOps.ListIndex = i
        sNPs = sNPs & lstOps.Text
        If i <> lstOps.ListCount - 1 Then
            sNPs = sNPs & ","
        End If
    Next
End Sub

Sub AgregarLista()
On Error GoTo SALTO_ERROR
    Dim cadNP() As String
    Dim cadNP2() As String
    Dim i As Integer
    Dim t As Integer
    Dim flg As Boolean
    Dim NoPasa As String
    flg = False
    
    If Trim(TxtNp.Text) <> "" Then
        TxtNp = Trim(TxtNp.Text)
        cadNP = Split(TxtNp, vbNewLine)
        'ReDim cadNP2(UBound(cadNP) - 1)
        If UBound(cadNP) > 500 Then
            MsgBox "Ha llegado el limite de OP (500) en la lista, no" & vbNewLine & "puede seguir agregando alguna OP...", vbExclamation
            Exit Sub
        End If
    
        t = 0
        For i = 0 To UBound(cadNP)
            If IsNumeric(cadNP(i)) And Len(RTrim(cadNP(i))) > 0 Then
                cadNP(i) = LPad(cadNP(i), 5, "0")
            End If
        
            If Not ExisteCampo("cod_ordpro", "es_ordpro", Trim(cadNP(i)), cCONNECT) Then
                't = t + 1
                'NoPasa = NoPasa + "," + cadNP(i)
                If NoPasa <> "" Then
                    NoPasa = NoPasa + vbNewLine
                End If
                NoPasa = cadNP(i)
                flg = True
            Else
                lstOps.AddItem cadNP(i)
            End If
        Next
        
        cadNP2 = Split(NoPasa, ",")
        
        If flg = True Then
'            Dim y As Integer
'            For y = 0 To UBound(cadNP2) - 1
'                'cadNP = Split(Trim(TxtNp.Text), vbNewLine)
'                TxtNp.Text = cadNP2(y) + vbNewLine
'            Next
        Else
            
        End If
        TxtNp = Empty
        TxtNp.SetFocus
        TxtNp = NoPasa
    End If
Exit Sub
SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub
