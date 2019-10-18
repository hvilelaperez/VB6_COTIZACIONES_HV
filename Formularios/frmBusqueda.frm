VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmBusquedaTelas 
   Caption         =   "Busquedas de Telas"
   ClientHeight    =   8715
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10275
   Icon            =   "frmBusqueda.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8715
   ScaleWidth      =   10275
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame4 
      Caption         =   "Resultado de busqueda:"
      Height          =   5205
      Left            =   150
      TabIndex        =   20
      Top             =   3360
      Width           =   9855
      Begin VB.CommandButton cmdPrintPreview 
         Caption         =   "Vista Preliminar"
         Height          =   645
         Left            =   8160
         Picture         =   "frmBusqueda.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   4380
         Width           =   1335
      End
      Begin GridEX20.GridEX gexResultado 
         Height          =   3885
         Left            =   390
         TabIndex        =   8
         Top             =   360
         Width           =   9255
         _ExtentX        =   16325
         _ExtentY        =   6853
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         GridLineStyle   =   2
         MethodHoldFields=   -1  'True
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   1
         GridLines       =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   8
         Column(1)       =   "frmBusqueda.frx":2004
         Column(2)       =   "frmBusqueda.frx":2154
         Column(3)       =   "frmBusqueda.frx":2288
         Column(4)       =   "frmBusqueda.frx":2354
         Column(5)       =   "frmBusqueda.frx":2438
         Column(6)       =   "frmBusqueda.frx":2510
         Column(7)       =   "frmBusqueda.frx":25DC
         Column(8)       =   "frmBusqueda.frx":26A8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmBusqueda.frx":276C
         FormatStyle(2)  =   "frmBusqueda.frx":28A4
         FormatStyle(3)  =   "frmBusqueda.frx":2954
         FormatStyle(4)  =   "frmBusqueda.frx":2A08
         FormatStyle(5)  =   "frmBusqueda.frx":2AE0
         FormatStyle(6)  =   "frmBusqueda.frx":2B98
         ImageCount      =   0
         PrinterProperties=   "frmBusqueda.frx":2C78
      End
      Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
         Left            =   210
         Top             =   4620
         _cx             =   847
         _cy             =   847
         PassiveMode     =   0   'False
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Ingrese los criterios a buscar"
      Height          =   2985
      Left            =   180
      TabIndex        =   1
      Top             =   210
      Width           =   9765
      Begin VB.CommandButton CmdBuscar 
         Caption         =   "Buscar"
         Height          =   795
         Left            =   7590
         Picture         =   "frmBusqueda.frx":2F60
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   660
         Width           =   1485
      End
      Begin VB.TextBox txtMateriaPrima 
         Height          =   375
         Left            =   1920
         TabIndex        =   2
         Top             =   1020
         Width           =   2265
      End
      Begin VB.TextBox txtDescripcion 
         Height          =   375
         Left            =   1920
         TabIndex        =   0
         Top             =   540
         Width           =   4965
      End
      Begin VB.Frame Frame3 
         Caption         =   "Rango de Peso"
         Height          =   855
         Left            =   5130
         TabIndex        =   15
         Top             =   1830
         Width           =   3315
         Begin MSComCtl2.UpDown UpDown4 
            Height          =   315
            Left            =   2700
            TabIndex        =   22
            Top             =   330
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   556
            _Version        =   393216
            OrigLeft        =   2790
            OrigTop         =   330
            OrigRight       =   3030
            OrigBottom      =   705
            Max             =   999
            Wrap            =   -1  'True
            Enabled         =   -1  'True
         End
         Begin MSComCtl2.UpDown UpDown3 
            Height          =   315
            Left            =   1020
            TabIndex        =   21
            Top             =   360
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   556
            _Version        =   393216
            OrigLeft        =   1110
            OrigTop         =   360
            OrigRight       =   1350
            OrigBottom      =   705
            Max             =   999
            Wrap            =   -1  'True
            Enabled         =   -1  'True
         End
         Begin VB.TextBox txtCantidad 
            Height          =   315
            Index           =   2
            Left            =   420
            TabIndex        =   5
            Text            =   "0"
            Top             =   360
            Width           =   615
         End
         Begin VB.TextBox txtCantidad 
            Height          =   315
            Index           =   3
            Left            =   2130
            TabIndex        =   6
            Text            =   "0"
            Top             =   330
            Width           =   585
         End
         Begin VB.Label Label6 
            Caption         =   "De:"
            Height          =   225
            Left            =   120
            TabIndex        =   17
            Top             =   390
            Width           =   285
         End
         Begin VB.Label Label5 
            Caption         =   "Hasta:"
            Height          =   255
            Left            =   1590
            TabIndex        =   16
            Top             =   390
            Width           =   465
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Rango de Ancho"
         Height          =   855
         Left            =   1140
         TabIndex        =   12
         Top             =   1800
         Width           =   3015
         Begin MSComCtl2.UpDown UpDown2 
            Height          =   315
            Left            =   1020
            TabIndex        =   19
            Top             =   360
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   556
            _Version        =   393216
            OrigLeft        =   1080
            OrigTop         =   360
            OrigRight       =   1320
            OrigBottom      =   675
            Max             =   9999
            Wrap            =   -1  'True
            Enabled         =   -1  'True
         End
         Begin MSComCtl2.UpDown UpDown1 
            Height          =   315
            Left            =   2626
            TabIndex        =   18
            Top             =   360
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   556
            _Version        =   393216
            OrigLeft        =   2610
            OrigTop         =   360
            OrigRight       =   2850
            OrigBottom      =   675
            Max             =   9999
            Wrap            =   -1  'True
            Enabled         =   -1  'True
         End
         Begin VB.TextBox txtCantidad 
            Height          =   315
            Index           =   1
            Left            =   2040
            TabIndex        =   4
            Text            =   "0"
            Top             =   360
            Width           =   585
         End
         Begin VB.TextBox txtCantidad 
            Height          =   315
            Index           =   0
            Left            =   420
            TabIndex        =   3
            Text            =   "0"
            Top             =   360
            Width           =   585
         End
         Begin VB.Label Label4 
            Caption         =   "Hasta:"
            Height          =   255
            Left            =   1470
            TabIndex        =   14
            Top             =   390
            Width           =   465
         End
         Begin VB.Label Label3 
            Caption         =   "De:"
            Height          =   225
            Left            =   120
            TabIndex        =   13
            Top             =   390
            Width           =   285
         End
      End
      Begin VB.Label Label2 
         Caption         =   "Materia Prima:"
         Height          =   225
         Left            =   300
         TabIndex        =   11
         Top             =   1140
         Width           =   1155
      End
      Begin VB.Label Label1 
         Caption         =   "Descripción de tejido:"
         Height          =   225
         Left            =   270
         TabIndex        =   10
         Top             =   600
         Width           =   1575
      End
   End
End
Attribute VB_Name = "frmBusquedaTelas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim sSQL As String

Private Sub CmdBuscar_Click()
Dim Rs As ADODB.Recordset
    sSQL = "SELECT cod_tela as Codigo, rtrim(des_tela) as Descripcion, tip_tinto as Tipo,cod_matpri1 as [Codigo Mat.Pri.], por_matpri1 [% Mat.Pri.], Diametro, Tolerancia,AnchoCrudo,Ancho, Peso,LargoMalla,Galga " & _
          "FROM BX_DDART WHERE "
    VB.Screen.MousePointer = 11
    Set Rs = New ADODB.Recordset
    
    If Validacion <> "" Then
        sSQL = sSQL & Validacion
        Rs.Open sSQL, cCONNECT, adOpenStatic
    Else
        sSQL = sSQL & "cod_tela=''"
        Rs.Open sSQL, cCONNECT, adOpenStatic
    End If
        
    Set gexResultado.ADORecordset = Rs
    ConfigurarGrid
    VB.Screen.MousePointer = 0
        
    cmdPrintPreview.Enabled = Rs.RecordCount
    Set Rs = Nothing
End Sub

Private Function Validacion() As String
Dim Cadena As String
    If txtDescripcion.Text <> "" Then
        Cadena = Cadena & " des_tela like '%" & txtDescripcion.Text & "%'"
    End If
    
    If txtMateriaPrima.Text <> "" Then
        If Cadena <> "" Then Cadena = Cadena & "  AND "
        Cadena = Cadena & "cod_matpri1 like'%" & txtMateriaPrima.Text & "%'"
    End If
    
    If txtCantidad(0).Text <> "" And txtCantidad(1).Text <> "" Then
        If txtCantidad(1).Text > 0 Then
            If Val(txtCantidad(0).Text) > Val(txtCantidad(1).Text) Then
                MsgBox "El rango inicial del ancho debe ser menor que el rango final", vbCritical, Me.Caption
                Validacion = ""
                Exit Function
            End If
            If Cadena <> "" Then Cadena = Cadena & " AND"
            Cadena = Cadena & " ancho BETWEEN " & txtCantidad(0).Text & " AND " & txtCantidad(1).Text
        End If
    End If
    
    If txtCantidad(2).Text <> "" And txtCantidad(3).Text <> "" Then
        If txtCantidad(3).Text > 0 Then
            If Val(txtCantidad(2).Text) > Val(txtCantidad(3).Text) Then
                MsgBox "El rango inicial del peso debe ser menor que el rango final", vbCritical, Me.Caption
                Validacion = ""
                Exit Function
            End If
            If Cadena <> "" Then Cadena = Cadena & " AND"
            Cadena = Cadena & " peso BETWEEN " & txtCantidad(2).Text & " AND " & txtCantidad(3).Text
        End If
    End If
    
    Validacion = Cadena
End Function

Private Sub cmdPrintPreview_Click()
    Load frmPreview2
    frmPreview2.Move Me.Left, Me.Top, Me.Width, Me.Height
    gexResultado.PrintPreview frmPreview2.grPrev
    frmPreview2.Show 1
    'Me.Hide
End Sub

Private Sub Form_Load()
    cmdPrintPreview.Enabled = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub txtCantidad_KeyPress(Index As Integer, KeyAscii As Integer)
    Call SoloNumeros(txtCantidad(Index), KeyAscii, False, 0, 5)
End Sub

Private Sub ConfigurarGrid()
    gexResultado.Columns("Codigo").Width = 800
    gexResultado.Columns("Descripcion").Width = 3000
    gexResultado.Columns("Tipo").Width = 700
    gexResultado.Columns("Codigo Mat.Pri.").Width = 1200
    gexResultado.Columns("% Mat.Pri.").Width = 900
    gexResultado.Columns("Peso").Width = 900
    gexResultado.Columns("Ancho").Width = 900
    gexResultado.Columns("AnchoCrudo").Width = 900
    gexResultado.Columns("LargoMalla").Width = 900
    gexResultado.Columns("Diametro").Width = 900
    gexResultado.Columns("Tolerancia").Width = 1000
    gexResultado.Columns("Galga").Width = 900
End Sub
