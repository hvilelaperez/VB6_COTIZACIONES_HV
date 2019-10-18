VERSION 5.00
Begin VB.Form frmMenuPrincipal 
   Caption         =   "Form1"
   ClientHeight    =   7515
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4095
   LinkTopic       =   "Form1"
   ScaleHeight     =   7515
   ScaleWidth      =   4095
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command14 
      Caption         =   "ANALISIS COTIZACION HILADOS"
      Height          =   735
      Left            =   2280
      TabIndex        =   13
      Top             =   1920
      Width           =   1455
   End
   Begin VB.CommandButton Command13 
      Caption         =   "mantenimiento parametros excepcionales"
      Height          =   615
      Left            =   2280
      TabIndex        =   12
      Top             =   1080
      Width           =   1455
   End
   Begin VB.CommandButton Command12 
      Caption         =   "Estilos Cerrados por Año - Mes"
      Height          =   495
      Left            =   2160
      TabIndex        =   11
      Top             =   360
      Width           =   1635
   End
   Begin VB.CommandButton Command11 
      Caption         =   "Cotizacion por Rango de Fechas"
      Height          =   495
      Left            =   240
      TabIndex        =   10
      Top             =   6000
      Width           =   1635
   End
   Begin VB.CommandButton Command10 
      Caption         =   "Purcharse Order [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   240
      TabIndex        =   9
      Top             =   5280
      Width           =   1635
   End
   Begin VB.CommandButton Command9 
      Caption         =   "Consolidacion Exportaciones"
      Height          =   495
      Left            =   240
      TabIndex        =   8
      Top             =   4680
      Width           =   1635
   End
   Begin VB.CommandButton Command8 
      Caption         =   "Total Capacidad Vendida"
      Height          =   495
      Left            =   270
      TabIndex        =   7
      Top             =   4020
      Width           =   1635
   End
   Begin VB.CommandButton Command7 
      Caption         =   "Carta Color"
      Height          =   495
      Left            =   240
      TabIndex        =   6
      Top             =   3420
      Width           =   1635
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Costos Confeccion"
      Height          =   495
      Left            =   270
      TabIndex        =   5
      Top             =   2820
      Width           =   1605
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Busq. Grupo"
      Height          =   465
      Left            =   270
      TabIndex        =   4
      Top             =   1590
      Width           =   1635
   End
   Begin VB.CommandButton Command4 
      Caption         =   "REporte Factura"
      Height          =   495
      Left            =   270
      TabIndex        =   3
      Top             =   2190
      Width           =   1635
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Salir"
      Height          =   555
      Left            =   240
      TabIndex        =   2
      Top             =   6720
      Width           =   1725
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Busquedas"
      Height          =   435
      Left            =   240
      TabIndex        =   1
      Top             =   990
      Width           =   1665
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cotizaciones"
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   390
      Width           =   1695
   End
End
Attribute VB_Name = "frmMenuPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
    frmBuscaCotizaciones.Show 1
End Sub

Private Sub Command10_Click()
    frmConsolidadoExp.Show 1
End Sub

Private Sub Command11_Click()
FrmCotizacionXRangoFechas.Show 1
End Sub

Private Sub Command12_Click()
frmEstilosCerrados.Show 1
End Sub

Private Sub Command13_Click()
FrmManteParametrosExec.Show 1
End Sub

Private Sub Command14_Click()
FrmAnalisisCotizacion.Show 1
End Sub

Private Sub Command2_Click()
    frmBusquedaTelas.Show 1
End Sub

Private Sub Command3_Click()
    Unload Me
End Sub

Private Sub Command4_Click()
    frmFactDetalle.Show 1
End Sub

Private Sub Command5_Click()
    frmBusqGrupo.Show 1
End Sub

Private Sub Command6_Click()
    frmBusqCostConf.Show 1
End Sub

Private Sub Command7_Click()
frmCartaColores.Show 1
End Sub

Private Sub Command8_Click()
frmTotCapVendida.Show 1
End Sub

Private Sub Command9_Click()
frmConsolidadoExp.Show 1
End Sub

Private Sub Form_Load()
'cCONNECT = "Provider=sqloledb;Server=SERVERDATA;Database=PRECOTEX_TEXTIL;Integrated Security=SSPI;"
'cSEGURIDAD = "Provider=sqloledb;Server=SERVERDATA;Database=seguridad;Integrated Security=SSPI;"
cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=PRECOTEX_TEXTIL;Data Source=SERVERDATA"
cSEGURIDAD = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=SEGURIDAD;Data Source=SERVERDATA"


vper = "0001"
vemp = "07"
vusu = "sistemas"



vper = "0001"
vemp = "07"
vusu = "sistemas"
'vRuta = App.Path
vRuta = App.Path  '"C:\Archivos de Programa\Gestion de Pedidos"

End Sub
