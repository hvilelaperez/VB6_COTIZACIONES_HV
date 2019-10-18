VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRevisarAprobFOB 
   Caption         =   "Revisar Aprobacion FOB"
   ClientHeight    =   5370
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9375
   LinkTopic       =   "Form1"
   ScaleHeight     =   5370
   ScaleWidth      =   9375
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   630
      Left            =   3360
      TabIndex        =   2
      Top             =   4560
      Width           =   2760
      _ExtentX        =   4868
      _ExtentY        =   1111
      Custom          =   $"frmRevisarAprobFOB.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   600
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   4215
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   9135
      Begin GridEX20.GridEX GridEX1 
         Height          =   3855
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   8895
         _ExtentX        =   15690
         _ExtentY        =   6800
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmRevisarAprobFOB.frx":00B0
         Column(2)       =   "frmRevisarAprobFOB.frx":0178
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmRevisarAprobFOB.frx":021C
         FormatStyle(2)  =   "frmRevisarAprobFOB.frx":0354
         FormatStyle(3)  =   "frmRevisarAprobFOB.frx":0404
         FormatStyle(4)  =   "frmRevisarAprobFOB.frx":04B8
         FormatStyle(5)  =   "frmRevisarAprobFOB.frx":0590
         FormatStyle(6)  =   "frmRevisarAprobFOB.frx":0648
         ImageCount      =   0
         PrinterProperties=   "frmRevisarAprobFOB.frx":0728
      End
   End
End
Attribute VB_Name = "frmRevisarAprobFOB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSql As String
Public sFecha1 As String
Public sFecha2 As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    
        Case "ACTFOB"
        
            If GridEX1.RowCount = 0 Then Exit Sub
            
            Call Actualizar
        
        Case "SALIR"
    
            Unload Me
    
    End Select
End Sub

Public Sub Actualizar()
On Error GoTo Salvar_DatosErr
Dim iPos As Integer
    
    iPos = GridEX1.Row

    strSql = "EXEC tg_actualiza_status_aprobacion_cotizacion_gerencia_comercial '" & GridEX1.Value(GridEX1.Columns("Num_Solicitud_Cons").Index) & "','" & Trim(Mid(GridEX1.Value(GridEX1.Columns("Estilo_Propio").Index), 1, 5)) & "','" & Trim(Mid(GridEX1.Value(GridEX1.Columns("Estilo_Propio").Index), 7, 2)) & "','" & vusu & "'"
        
    ExecuteSQL cCONNECT, strSql
    
    Screen.MousePointer = vbDefault
    
    MsgBox "Los Datos se Actualizaron con Exito", vbInformation, "Mensaje"
    
    Call Buscar
    
    GridEX1.Row = iPos
    
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler Err, "Salvar_Datos"
End Sub


Public Sub Buscar()
On Error GoTo ErrCargaGrid

    strSql = "EXEC tg_muestra_cotizaciones_realizadas_rango_fecha '" & sFecha1 & "','" & sFecha2 & "','1','',''"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    
    GridEX1.Columns("Num_Solicitud_Cons").Width = 1400
    GridEX1.Columns("Num_Solicitud_Cons").Caption = "Num. Solic. Cons."
    
    GridEX1.Columns("Nom_Cliente").Width = 1700
    GridEX1.Columns("Nom_Cliente").Caption = "Cliente"
    
    GridEX1.Columns("Temporada").Width = 1700
    GridEX1.Columns("Temporada").Caption = "Temporada"
    
    GridEX1.Columns("Estilo_Propio").Width = 950
    GridEX1.Columns("Estilo_Propio").Caption = "Est. Propio"
    
    GridEX1.Columns("Nombre").Width = 3000
    GridEX1.Columns("Nombre").Caption = "Nombre"
    
    GridEX1.Columns("cod_ordpro").Width = 800
    GridEX1.Columns("cod_ordpro").Caption = "OP"
    
    GridEX1.Columns("flg_status_aprobacion_gerencia_comercial").Width = 2000
    GridEX1.Columns("flg_status_aprobacion_gerencia_comercial").Caption = "Flg Status Aprob. Geren. Comerc."

    GridEX1.Columns("fec_aprobacion_gerencia_comercial").Width = 1100
    GridEX1.Columns("fec_aprobacion_gerencia_comercial").Caption = "Fec. Aprob. Geren. Comerc."
    
    GridEX1.Columns("cod_usuario_aprobacion_gerencia_comercial").Width = 1600
    GridEX1.Columns("cod_usuario_aprobacion_gerencia_comercial").Caption = "Usu. Aprob. Geren. Comerc."

'    GridEX1.Columns("").Width = 0
'    GridEX1.Columns("").Caption = ""
    
    GridEX1.AllowEdit = False
Exit Sub
ErrCargaGrid:
ErrorHandler Err, "Carga_Grid"
End Sub
