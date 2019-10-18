VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Begin VB.Form frmCostosxGrupo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Costos X Grupo"
   ClientHeight    =   6600
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7815
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6600
   ScaleWidth      =   7815
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexResumen 
      Height          =   5715
      Left            =   450
      TabIndex        =   0
      Top             =   210
      Width           =   6675
      _ExtentX        =   11774
      _ExtentY        =   10081
      Version         =   "2.0"
      HoldSortSettings=   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      GridLineStyle   =   2
      ColumnAutoResize=   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      ContScroll      =   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      FontBold        =   -1  'True
      FontWeight      =   700
      ColumnHeaderHeight=   285
      SortKeysCount   =   1
      SortKey(1)      =   "frmCostosxGrupo.frx":0000
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmCostosxGrupo.frx":0068
      FormatStyle(2)  =   "frmCostosxGrupo.frx":0148
      FormatStyle(3)  =   "frmCostosxGrupo.frx":0290
      FormatStyle(4)  =   "frmCostosxGrupo.frx":0340
      FormatStyle(5)  =   "frmCostosxGrupo.frx":03F4
      FormatStyle(6)  =   "frmCostosxGrupo.frx":04CC
      FormatStyle(7)  =   "frmCostosxGrupo.frx":0584
      ImageCount      =   0
      PrinterProperties=   "frmCostosxGrupo.frx":0690
   End
End
Attribute VB_Name = "frmCostosxGrupo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public CodGrupo As String

Public Sub CARGA_GRID()
Dim Rs As ADODB.Recordset


Set Rs = New ADODB.Recordset
    Rs.ActiveConnection = cCONNECT
    Rs.CursorType = adOpenStatic
    Rs.CursorLocation = adUseClient
    Rs.LockType = adLockReadOnly
Rs.Open "exec SM_GENERA_RESUMEN_FACTURACION '" & CodGrupo & "'"
If Rs.RecordCount > 0 Then
    Set gexResumen.ADORecordset = Rs
End If
ConfigurarGrid
End Sub

Private Sub ConfigurarGrid()
Dim fmtCon As JSFmtConditions

'   With gexResumen.FmtConditions
'    .ApplyGroupCondition = True
'    .ShowGroupConditionCount = True
'    .GroupConditionCountTitle = "Tipo_dato"
'     Set fmtCon = .GroupCondition
'    End With
    
    With gexResumen
'    Set fmtCon = .FmtConditions.Add(1, jgexEqual, "Total")
'        fmtCon.FormatStyle.BackColor = &HC0FFFF
    
        .Columns("Descripcion").Width = 3500
        .Columns("Monto").Width = 1500
         .Columns("Monto").Format = "#,###,###,##0.00"
        
        .Columns("Tipo").Visible = False
    End With
    
End Sub

Private Sub gexResumen_DblClick()
Dim Sql As String
Dim vCaption As String
Dim Rs As ADODB.Recordset
    If gexResumen.RowCount = 0 Then Exit Sub
    Select Case gexResumen.Value(3)
        Case 1
            Sql = "EXEC UP_SEL_FACTURACION_PREVIA '" & CodGrupo & "'"
        Case 2
            Sql = "EXEC UP_SEL_HILADOS_DETALLE '" & CodGrupo & "'"
            vCaption = " - HILADOS"
        Case 3
            Sql = "EXEC UP_SEL_TELAS_DETALLE '" & CodGrupo & "'"
            vCaption = " - TELAS"
        Case 4
            Sql = "EXEC UP_SEL_AVIOS_DETALLE '" & CodGrupo & "'"
            vCaption = " - AVIOS"
    End Select
    If Sql <> "" Then
       Set Rs = New ADODB.Recordset
            Rs.ActiveConnection = cCONNECT
            Rs.CursorType = adOpenStatic
            Rs.CursorLocation = adUseClient
            Rs.LockType = adLockReadOnly
        Rs.Open Sql
        If Rs.RecordCount = 0 Then
            MsgBox "No exiten datos a mostrar", vbInformation, Me.Caption
            Exit Sub
        End If
        Set frmDetCostxGrup.Rs_Lista = Rs
        frmDetCostxGrup.CARGA_GRID
        frmDetCostxGrup.Caption = frmDetCostxGrup.Caption & vCaption
        frmDetCostxGrup.Show 1
    End If
End Sub

Private Sub gexResumen_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        gexResumen_DblClick
    End If
End Sub
