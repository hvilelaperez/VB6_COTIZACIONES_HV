VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Begin VB.Form FrmMantProv 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Proveedores"
   ClientHeight    =   6150
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5820
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6150
   ScaleWidth      =   5820
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Fralista 
      Caption         =   "Lista"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3315
      Left            =   60
      TabIndex        =   14
      Tag             =   "List"
      Top             =   60
      Width           =   5655
      Begin MSDataGridLib.DataGrid DGridlista 
         Height          =   2865
         Left            =   180
         TabIndex        =   15
         Top             =   345
         Width           =   5340
         _ExtentX        =   9419
         _ExtentY        =   5054
         _Version        =   393216
         AllowUpdate     =   0   'False
         ColumnHeaders   =   -1  'True
         HeadLines       =   1
         RowHeight       =   17
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "Codigo"
            Caption         =   "Codigo"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   10250
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "des_proveedor"
            Caption         =   "Proveedor"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3082
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "precio"
            Caption         =   "Precio ($)"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   10250
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   0
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
            BeginProperty Column02 
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame Fradetalle 
      Caption         =   "Detalle"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1845
      Left            =   75
      TabIndex        =   12
      Tag             =   "Detail"
      Top             =   3435
      Width           =   5655
      Begin VB.TextBox txtPrecio 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1560
         TabIndex        =   19
         Text            =   "0.00"
         Top             =   1230
         Width           =   1515
      End
      Begin VB.ComboBox cmbProveedor 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   360
         Width           =   2715
      End
      Begin VB.TextBox TxtColorProv 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1560
         MaxLength       =   20
         TabIndex        =   1
         Top             =   810
         Width           =   2685
      End
      Begin VB.Label Label1 
         Caption         =   "Precio ($)"
         Height          =   255
         Left            =   360
         TabIndex        =   20
         Top             =   1260
         Width           =   975
      End
      Begin VB.Label Etiqueta 
         AutoSize        =   -1  'True
         Caption         =   "Proveedor"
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
         Index           =   4
         Left            =   360
         TabIndex        =   18
         Top             =   450
         Width           =   750
      End
      Begin VB.Label Etiqueta 
         AutoSize        =   -1  'True
         Caption         =   "Color Proveedor"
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
         Index           =   2
         Left            =   360
         TabIndex        =   13
         Tag             =   "Description:"
         Top             =   810
         Width           =   1170
      End
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   645
      Left            =   105
      TabIndex        =   0
      Top             =   5340
      Width           =   1965
      Begin VB.CommandButton cmdPrevious 
         Height          =   495
         Left            =   480
         Picture         =   "FrmMantProv.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Anterior"
         Top             =   120
         Width           =   495
      End
      Begin VB.CommandButton cmdNext 
         Height          =   495
         Left            =   960
         Picture         =   "FrmMantProv.frx":0172
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Siguiente"
         Top             =   120
         Width           =   495
      End
      Begin VB.CommandButton cmdFirst 
         Height          =   495
         Left            =   0
         Picture         =   "FrmMantProv.frx":02E4
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Primero"
         Top             =   120
         Width           =   495
      End
      Begin VB.CommandButton cmdLast 
         Height          =   495
         Left            =   1440
         Picture         =   "FrmMantProv.frx":0456
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Ultimo"
         Top             =   120
         Width           =   495
      End
      Begin VB.CommandButton cmdUndo 
         Height          =   495
         Left            =   4080
         Picture         =   "FrmMantProv.frx":05C8
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Deshacerundo"
         Top             =   120
         Width           =   495
      End
      Begin VB.CommandButton cmdSave 
         Height          =   495
         Left            =   3600
         Picture         =   "FrmMantProv.frx":073A
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Grabar"
         Top             =   120
         Width           =   495
      End
      Begin VB.CommandButton cmdDelete 
         Height          =   495
         Left            =   3120
         Picture         =   "FrmMantProv.frx":08AC
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Eliminar"
         Top             =   120
         Width           =   495
      End
      Begin VB.CommandButton cmdEdit 
         Height          =   495
         Left            =   2640
         Picture         =   "FrmMantProv.frx":0A1E
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Editar"
         Top             =   120
         Width           =   495
      End
      Begin VB.CommandButton cmdNew 
         Height          =   495
         Left            =   2160
         Picture         =   "FrmMantProv.frx":0B90
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Nuevo"
         Top             =   120
         Width           =   495
      End
      Begin VB.CommandButton cmdClose 
         Height          =   495
         Left            =   4575
         Picture         =   "FrmMantProv.frx":0D02
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Cerrar"
         Top             =   120
         Width           =   495
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   570
      Left            =   2085
      TabIndex        =   16
      Top             =   5415
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"FrmMantProv.frx":0E74
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
End
Attribute VB_Name = "FrmMantProv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Estado As String
Dim Reg As New ADODB.Recordset
Public vNumCorr As Integer
Public Color As String
Sub Cargar_Data()
Set Reg = Nothing

Reg.CursorLocation = adUseClient
Reg.Open "UP_SEL_LG_CARTACOL_DET_PROV " & vNumCorr & ",'" & Color & "'", cCONNECT

Set DGridlista.DataSource = Reg
If Reg.RecordCount > 0 Then DGridlista_RowColChange 0, 0

End Sub


Sub Habilita(pModo As Boolean)
Me.cmbProveedor.Enabled = pModo
Me.TxtColorProv.Enabled = pModo
Me.txtPrecio.Enabled = pModo
End Sub

Sub Inserta(pTipo As String, nCarta As Integer, pCodColor As String, pProveedor As String, pCodColorProv As String, nPrecio As Double)
Dim Rs As ADODB.Recordset
On Error GoTo hand
Set Rs = New ADODB.Recordset
Rs.CursorLocation = adUseClient
Rs.CursorType = adOpenStatic
Rs.ActiveConnection = cCONNECT

Rs.Open "UP_MAN_LG_CARTACOL_DET_PROV '" & pTipo & "'," & nCarta & ",'" & pCodColor & "','" & pProveedor & "','" & pCodColorProv & "'," & nPrecio & ""
Limpia
Cargar_Data
Exit Sub
hand:
ErrorHandler Err, "Inserta"
End Sub

Sub Limpia()
Me.cmbProveedor.ListIndex = -1
Me.TxtColorProv = ""
Me.txtPrecio = "0.00"
End Sub


Private Sub DGridlista_RowColChange(LastRow As Variant, ByVal LastCol As Integer)

If (Not Reg.EOF) And (Not Reg.BOF) Then
    BuscaCombo DGridlista.Columns(1).Text, 1, cmbProveedor
    Me.TxtColorProv = Trim(DGridlista.Columns(0).Text)
    Me.txtPrecio = Format(DGridlista.Columns(2).Text, "#,##0.00#")

End If
End Sub



Private Sub Form_Load()

Limpia
FormateaGrid Me.DGridlista
Call FormSet(Me)

LlenaCombo Me.cmbProveedor, "Select des_proveedor+space(100)+cod_proveedor from lg_proveedor order by des_proveedor", cCONNECT

Cargar_Data

End Sub


Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo hand:
Select Case ActionName
    Case "ADICIONAR"
        Estado = "nuevo"
        Limpia
        Habilita True
        Me.cmbProveedor.SetFocus
    Case "MODIFICAR"
        Estado = "modificar"
        Habilita True
        Me.cmbProveedor.Enabled = False
    Case "ELIMINAR"
        Call Inserta("D", vNumCorr, Color, Trim(Right(Me.cmbProveedor, 12)), "", 0)
        Limpia
        Cargar_Data
    Case "GRABAR"
        If Estado = "nuevo" Then
            Call Inserta("I", vNumCorr, Color, Trim(Right(Me.cmbProveedor, 12)), Trim(TxtColorProv.Text), Format(txtPrecio, "#,##0.000"))
        Else
            Call Inserta("U", vNumCorr, Color, Trim(Right(Me.cmbProveedor, 12)), Trim(TxtColorProv.Text), Format(txtPrecio, "#,##0.000"))
        End If
        Limpia
        Habilita False
        Cargar_Data
    Case "DESHACER"
        Habilita False
        Cargar_Data
    
    Case "SALIR"
    
        Unload Me
End Select
Exit Sub
hand:
ErrorHandler Err, "MantFunc1_ActionClick"

End Sub


Private Sub txtPrecio_KeyPress(KeyAscii As Integer)
    Call SoloNumeros(txtPrecio, KeyAscii, True, 3)
End Sub
