VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmFactDetalle 
   Caption         =   "Colocaciones Mensuales"
   ClientHeight    =   3165
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6150
   LinkTopic       =   "Form1"
   ScaleHeight     =   3165
   ScaleWidth      =   6150
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1800
      TabIndex        =   7
      Top             =   2520
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~SALIR~True~True~&Salir~0~0~2~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   2235
      Left            =   150
      TabIndex        =   0
      Top             =   120
      Width           =   5865
      Begin VB.Frame Frame3 
         Height          =   615
         Left            =   3000
         TabIndex        =   11
         Top             =   840
         Width           =   2655
         Begin VB.OptionButton OptProduccion 
            Caption         =   "Produccion"
            Height          =   255
            Left            =   1320
            TabIndex        =   13
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton OptMuestras 
            Caption         =   "Muestras"
            Height          =   255
            Left            =   120
            TabIndex        =   12
            Top             =   240
            Value           =   -1  'True
            Width           =   1095
         End
      End
      Begin VB.Frame Frame2 
         Height          =   615
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   5535
         Begin VB.OptionButton OptCostos 
            Caption         =   "Costos"
            Height          =   255
            Left            =   4200
            TabIndex        =   14
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton OptDetallada 
            Caption         =   "Detallada"
            Height          =   255
            Left            =   2160
            TabIndex        =   10
            Top             =   240
            Width           =   1095
         End
         Begin VB.OptionButton OptResumida 
            Caption         =   "Resumida"
            Height          =   255
            Left            =   360
            TabIndex        =   9
            Top             =   240
            Value           =   -1  'True
            Width           =   1095
         End
      End
      Begin MSComCtl2.DTPicker dtAnoMes 
         Height          =   405
         Left            =   1440
         TabIndex        =   6
         Top             =   1020
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   714
         _Version        =   393216
         CustomFormat    =   "yyyy/MM"
         Format          =   59768835
         CurrentDate     =   37403
      End
      Begin VB.TextBox TxtCliente 
         Enabled         =   0   'False
         Height          =   375
         Left            =   1455
         TabIndex        =   3
         Top             =   1620
         Width           =   810
      End
      Begin VB.CommandButton cmdCliente 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2280
         TabIndex        =   2
         Tag             =   "..."
         Top             =   1620
         Width           =   330
      End
      Begin VB.TextBox TxtDesCliente 
         Enabled         =   0   'False
         Height          =   375
         Left            =   2610
         TabIndex        =   1
         Top             =   1620
         Width           =   3000
      End
      Begin VB.Label Label2 
         Caption         =   "Año / Mes :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   180
         TabIndex        =   5
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Cliente:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   195
         TabIndex        =   4
         Tag             =   "Client:"
         Top             =   1680
         Width           =   1125
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   4560
      Top             =   2520
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmFactDetalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo, Descripcion As String
Private Sub cmdCliente_Click()
Dim oTipo As New frmBusqGeneral
    Set oTipo.oParent = Me
    oTipo.sQuery = "Select Abr_Cliente as Abreviature, Nom_Cliente as Name from tg_cliente order by 1"
    oTipo.Cargar_Datos
    oTipo.Show 1
    If Codigo <> "" Then
        TxtCliente = Codigo
        TxtDesCliente = Descripcion
    End If
    Set oTipo = Nothing
End Sub


Private Sub Form_Initialize()
Me.dtAnoMes.Value = Date
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            If OptCostos.Value Then
                frmCotizacionCostos.vFecInicio = Me.dtAnoMes.Value
                frmCotizacionCostos.vCod_Cliente = Trim(Me.TxtCliente.Text)
                frmCotizacionCostos.vTip_PO = IIf(OptMuestras.Value, "MU", "PR")
                frmCotizacionCostos.CARGA_GRID
                frmCotizacionCostos.Show 1
            Else
                Reporte
            End If
        Case "SALIR"
                Unload Me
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
    If Me.OptDetallada.Value Then
        Ruta = vRuta & "\Colocaciones.xlt"
    Else
        Ruta = vRuta & "\Colocaciones-Resumen.xlt"
    End If
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.Run "reporte", Year(Me.dtAnoMes.Value), Month(Me.dtAnoMes.Value), TxtCliente, IIf(OptMuestras.Value, "MU", "PR"), cCONNECT, IIf(RutaLogo = "", "", RutaLogo)
    oo.Visible = True
    Set oo = Nothing
'AceptarErr:
'    ErrorHandler Err, "Aceptar"
'    Set oo = Nothing
End Sub

