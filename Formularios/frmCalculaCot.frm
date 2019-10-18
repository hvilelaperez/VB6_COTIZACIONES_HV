VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmCalculaCot 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Seleccione un tipo para la cotización"
   ClientHeight    =   5220
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9030
   Icon            =   "frmCalculaCot.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5220
   ScaleWidth      =   9030
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   3945
      Left            =   120
      TabIndex        =   1
      Top             =   1080
      Width           =   8715
      Begin VB.CommandButton CmdAceptar 
         Caption         =   "&Aceptar"
         Height          =   825
         Left            =   7260
         Picture         =   "frmCalculaCot.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   2880
         Width           =   1185
      End
      Begin VB.CommandButton CmdEliminar 
         Caption         =   "Eliminar"
         Height          =   405
         Left            =   1350
         TabIndex        =   3
         Top             =   240
         Width           =   1065
      End
      Begin VB.CommandButton CmdAnadir 
         Caption         =   "Añadir"
         Height          =   405
         Left            =   180
         TabIndex        =   2
         Top             =   240
         Width           =   1035
      End
      Begin GridEX20.GridEX gexCostos 
         Height          =   1845
         Left            =   210
         TabIndex        =   8
         Top             =   840
         Width           =   8265
         _ExtentX        =   14579
         _ExtentY        =   3254
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         HoldSortSettings=   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         GridLineStyle   =   2
         MethodHoldFields=   -1  'True
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         GridLines       =   2
         ColumnHeaderHeight=   285
         ColumnsCount    =   9
         Column(1)       =   "frmCalculaCot.frx":0614
         Column(2)       =   "frmCalculaCot.frx":07B8
         Column(3)       =   "frmCalculaCot.frx":0930
         Column(4)       =   "frmCalculaCot.frx":0AC0
         Column(5)       =   "frmCalculaCot.frx":0C0C
         Column(6)       =   "frmCalculaCot.frx":0D58
         Column(7)       =   "frmCalculaCot.frx":0EF8
         Column(8)       =   "frmCalculaCot.frx":1054
         Column(9)       =   "frmCalculaCot.frx":1190
         SortKeysCount   =   1
         SortKey(1)      =   "frmCalculaCot.frx":12C0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmCalculaCot.frx":1328
         FormatStyle(2)  =   "frmCalculaCot.frx":1460
         FormatStyle(3)  =   "frmCalculaCot.frx":1510
         FormatStyle(4)  =   "frmCalculaCot.frx":15C4
         FormatStyle(5)  =   "frmCalculaCot.frx":169C
         FormatStyle(6)  =   "frmCalculaCot.frx":1754
         ImageCount      =   0
         PrinterProperties=   "frmCalculaCot.frx":1834
      End
   End
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8745
      Begin VB.TextBox TxtVersion 
         Height          =   345
         Left            =   4800
         Locked          =   -1  'True
         TabIndex        =   7
         Text            =   "Text2"
         Top             =   270
         Width           =   675
      End
      Begin VB.TextBox TxtEstilo 
         Height          =   315
         Left            =   1230
         Locked          =   -1  'True
         TabIndex        =   6
         Text            =   "Text1"
         Top             =   270
         Width           =   1665
      End
      Begin VB.Label Label2 
         Caption         =   "Versión:"
         Height          =   195
         Left            =   3930
         TabIndex        =   5
         Top             =   330
         Width           =   705
      End
      Begin VB.Label Label1 
         Caption         =   "Estilo:"
         Height          =   225
         Left            =   390
         TabIndex        =   4
         Top             =   330
         Width           =   615
      End
   End
End
Attribute VB_Name = "frmCalculaCot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rs As New ADODB.Recordset
Dim RsTotales As New ADODB.Recordset
Dim RsDet As New ADODB.Recordset
Public vNumCotizacion As Long
Public Estilo, Version As String
Public vEstado As Integer
Dim Con As ADODB.Connection

Public Function CARGA()
Set Con = New ADODB.Connection

    Con.CursorLocation = adUseClient
    Con.Open cCONNECT
    Con.CommandTimeout = 1800

    Set RsTotales = Nothing
    RsTotales.CursorLocation = adUseClient
    RsTotales.Open "Exec SM_EXTRAE_MONTOS_TOTALES_COTIZACIONES '" & Estilo & "','" & Version & "'," & vNumCotizacion & "", Con
    RsTotales.MoveFirst
    Set rs = Nothing
    rs.CursorLocation = adUseClient
    Set rs.ActiveConnection = Nothing

    rs.Fields.Append "Costo Telas", adDouble
    rs.Fields.Append "Costo Avios", adDouble
    rs.Fields.Append "Costo Confec.", adDouble
    rs.Fields.Append "Porc. Segundas", adDouble
    rs.Fields.Append "Costo Directo", adDouble
    rs.Fields.Append "Gastos Admin.%", adDouble
    rs.Fields.Append "Gastos Financ.%", adDouble
    rs.Fields.Append "Tipo", adVarChar, 1
    rs.Fields.Append "Precio", adDouble
    rs.Fields.Append "Utilidad %", adDouble
    rs.Fields.Append "Costo Total", adDouble
    rs.Fields.Append "Comision Agente", adDouble
    rs.Fields.Append "CostoMObra", adDouble
    rs.Fields.Append "MObra_CORTE", adDouble
    rs.Fields.Append "MObra_CONFEC", adDouble
    rs.Fields.Append "MObra_ACABADO", adDouble
    rs.Fields.Append "MObra_ASEGURAMIENTO", adDouble
    rs.Open
    TxtEstilo.Text = Estilo
    TxtVersion.Text = Version
    NuevaCotizacion
    vEstado = 0
    
    Me.Show 1

End Function

Private Sub NuevaCotizacion()
Dim vTemTot As Double

rs.AddNew
    rs.Fields("Costo Telas").Value = RsTotales.Fields("TotalTelas").Value
    rs.Fields("Costo Avios").Value = RsTotales.Fields("TotalItem").Value
    rs.Fields("Costo Confec.").Value = Round((RsTotales.Fields("cos_minconfecc").Value * RsTotales.Fields("Min_CosCosteo").Value), 2)
    rs.Fields("Porc. Segundas").Value = RsTotales.Fields("Por_segundas").Value
    vTemTot = (RsTotales.Fields("TotalTelas").Value + RsTotales.Fields("TotalItem").Value + (RsTotales.Fields("CostoMObra").Value)) / (1 - (RsTotales.Fields("Por_segundas").Value / 100))
    rs.Fields("Costo Directo").Value = Round(vTemTot, 2)
    rs.Fields("Gastos Admin.%").Value = RsTotales.Fields("Por_GastosAdm").Value
    rs.Fields("Gastos Financ.%").Value = RsTotales.Fields("Por_GastosFin").Value
    rs.Fields("Precio").Value = FixNulos(RsTotales.Fields("Precio").Value, vbDouble)
    rs.Fields("Utilidad %").Value = 0
    'vTemTot = (RsTotales.Fields("TotalTelas").Value + RsTotales.Fields("TotalItem").Value + (RsTotales.Fields("cos_minconfecc").Value * RsTotales.Fields("Min_CosCosteo").Value)) / (1 - (RsTotales.Fields("Por_segundas").Value / 100))
    rs.Fields("Costo Total").Value = Round((vTemTot * (1 + ((RsTotales.Fields("Por_GastosAdm").Value + RsTotales.Fields("Por_GastosFin").Value) / 100))), 2)
    rs.Fields("Comision Agente").Value = RsTotales.Fields("Comision_agente").Value
    rs.Fields("CostoMObra").Value = RsTotales.Fields("CostoMObra").Value
    rs.Fields("MOBRA_CORTE").Value = RsTotales.Fields("MOBRA_CORTE").Value
    rs.Fields("MOBRA_CONFEC").Value = RsTotales.Fields("MOBRA_CONFEC").Value
    rs.Fields("MOBRA_ACABADO").Value = RsTotales.Fields("MOBRA_ACABADO").Value
    rs.Fields("MObra_ASEGURAMIENTO").Value = RsTotales.Fields("MOBRA_ASEGURAMIENTO").Value
rs.Update

Set gexCostos.ADORecordset = rs
 ConfigurarGrid
    'gexCostos.Columns("Precio").Selectable = True
    
    rs.Fields("Tipo").Value = 0
    
End Sub

Private Sub ConfigurarGrid()
Dim fs As JSFormatStyle
Dim vl As JSValueList
Dim colTemp As JSColumn

    Set colTemp = gexCostos.Columns("tipo")
    colTemp.HasValueList = True
    Set vl = colTemp.ValueList

    vl.Add 0, "Precio"
    vl.Add 1, "Utilidad"
    colTemp.ColumnType = jgexIconAndText
    colTemp.EditType = jgexEditDropDown

    
    
With gexCostos
    .Columns("Porc. Segundas").Format = "##0.0#"
    .Columns("Gastos Admin.%").Format = "##0.0#"
    .Columns("Gastos Financ.%").Format = "##0.0#"
    .Columns("Precio").Format = "#,###,##0.000"
    .Columns("Utilidad %").Format = "#,###,##0.0#"
    .Columns("Costo Total").Format = "#,###,##0.0#"
    .Columns("costo confec.").Visible = False
    .Columns("Comision Agente").Format = "#,###,##0.000"

'    Set fs = .FormatStyles.Add("Costo Total")
'    fs.FontBold = True
'    fs.ForeColor = &HFF0000

    .Columns("Costo Telas").Selectable = False
    .Columns("Costo Avios").Selectable = False
    .Columns("Costo Confec.").Selectable = False
    .Columns("Costo Total").Selectable = False
    .Columns("Costo Directo").Selectable = False

    .Columns("Costo Telas").Width = 1000
    .Columns("Costo Avios").Width = 1000
    .Columns("Costo Confec.").Width = 1000
    .Columns("Costo Total").Width = 1000
    .Columns("Porc. Segundas").Width = 1300
    .Columns("Gastos Admin.%").Width = 1300
    .Columns("Gastos Financ.%").Width = 1300
    
    
    .Columns("Gastos Admin.%").Visible = False
    .Columns("Gastos Financ.%").Visible = False
    
    .Columns("Precio").Width = 1000
    .Columns("Utilidad %").Width = 1000
    .Columns("Costo Total").Width = 1000
    .Columns("Precio").Selectable = True
    .Columns("Utilidad %").Selectable = False
    .Columns("CostoMObra").Selectable = False
    
    .Columns("MObra_CORTE").Selectable = False
    .Columns("MObra_CONFEC").Selectable = False
    .Columns("MObra_ACABADO").Selectable = False
    .Columns("MObra_ASEGURAMIENTO").Selectable = False
End With
End Sub

Private Sub cmdAceptar_Click()
Dim RsActualiza As New ADODB.Recordset
Dim Tipo As String
Dim vMessage As Variant
Dim vFlg_Operativa As String

On Error GoTo Aceptar_err
    If gexCostos.RowCount = 0 Then Exit Sub
    If gexCostos.Value(PORC_SEGUNDAS) = "" Or gexCostos.Value(GASTOS_ADMINISTRATIVOS) = "" Or gexCostos.Value(GASTOS_FINANCIEROS) = "" Or gexCostos.Value(8) = "" Or Val(gexCostos.Value(precio)) <= 0 Or Val(gexCostos.Value(UTILIDAD)) < 0 Then
        MsgBox "Falta ingresar algún dato o ingresó alguno errado, verifique", vbCritical, Me.Caption
        Exit Sub
    End If
        
    vMessage = MsgBox("Desea poner Operativa esta Cotizacion", vbYesNo, "Cotizacion")
    If vMessage = vbYes Then
        vFlg_Operativa = "S"
    Else
        vFlg_Operativa = "N"
    End If
        
    RsActualiza.ActiveConnection = Con
    RsActualiza.CursorType = adOpenStatic
    RsActualiza.CursorLocation = adUseClient
    RsActualiza.LockType = adLockReadOnly
    If gexCostos.Value(8) = 0 Then
        Tipo = "P"
    Else
        Tipo = "U"
    End If
    RsActualiza.Open "EXEC UP_ACT_COTIZACION " & vNumCotizacion & ",'" & Estilo & "','" & Version & "'," & gexCostos.Value(PORC_SEGUNDAS) & "," & gexCostos.Value(GASTOS_ADMINISTRATIVOS) & "," & _
                    "" & gexCostos.Value(GASTOS_FINANCIEROS) & ",'" & Tipo & "'," & gexCostos.Value(precio) & "," & gexCostos.Value(UTILIDAD) & "," & gexCostos.Value(COMISION_AGENTE) & "," & _
                    "" & gexCostos.Value(COSTO_TELAS) & "," & gexCostos.Value(COSTO_AVIOS) & ",'" & vFlg_Operativa & "'," & gexCostos.Value(MOBRA_CORTE) & "," & gexCostos.Value(MOBRA_CONFEC) & "," & gexCostos.Value(MOBRA_ACABADO) & "," & gexCostos.Value(MOBRA_ASEGURAMIENTO), Con, adOpenStatic
    Set RsActualiza = Nothing
    vEstado = 1
    Unload Me
    Exit Sub
Aceptar_err:
    ErrorHandler Err, "CmdAceptar_Click"
End Sub

Private Sub CmdAnadir_Click()
Dim i As Integer
    
    For i = 1 To gexCostos.RowCount
        If gexCostos.Value(Tipo) = "" Or gexCostos.Value(precio) <= 0 Or _
            gexCostos.Value(precio) = "" Or gexCostos.Value(UTILIDAD) <= 0 Or _
            gexCostos.Value(UTILIDAD) = "" Then
                MsgBox "Falta ingresar algún dato o ingresó alguno errado, verifique", vbCritical, Me.Caption
                Exit Sub
        End If
    Next
    
    NuevaCotizacion
    EditedForm
End Sub

Private Sub CmdEliminar_Click()
Dim vBookmark As Variant
    If gexCostos.RowIndex(gexCostos.Row) = 0 Then Exit Sub
    rs.Bookmark = gexCostos.RowBookmark(gexCostos.RowIndex(gexCostos.Row))
    rs.Delete
    Set gexCostos.ADORecordset = rs
    ConfigurarGrid
    EditedForm
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set rs = Nothing
    Set RsTotales = Nothing
    Set RsDet = Nothing
End Sub


Private Sub gexCostos_BeforeColUpdate(ByVal Row As Long, ByVal ColIndex As Integer, ByVal OldValue As String, ByVal Cancel As GridEX20.JSRetBoolean)

Select Case ColIndex
    Case PORC_SEGUNDAS, GASTOS_ADMINISTRATIVOS, GASTOS_FINANCIEROS
        If Not IsNumeric(gexCostos.Value(ColIndex)) Then
            MsgBox "Ingrese un valor numérico correcto", vbCritical, Me.Caption
            Cancel = True
            Exit Sub
        End If
        If ColIndex = PORC_SEGUNDAS Then
            gexCostos.Value(COSTO_DIRECTO) = Round((gexCostos.Value(COSTO_TELAS) + gexCostos.Value(COSTO_AVIOS) + (gexCostos.Value(COSTO_MOBRA))) / (1 - (gexCostos.Value(PORC_SEGUNDAS) / 100)), 2)
        End If
         gexCostos.Value(COSTO_TOTAL) = Round((gexCostos.Value(COSTO_DIRECTO) * (1 + (Val(gexCostos.Value(GASTOS_ADMINISTRATIVOS)) + Val(gexCostos.Value(GASTOS_FINANCIEROS))) / 100)), 2)
         ActualizaPrecio
    Case Tipo
        If gexCostos.Value(ColIndex) = 0 Then
            gexCostos.Columns("Utilidad %").Selectable = False
            gexCostos.Columns("Precio").Selectable = True
        Else
            gexCostos.Columns("Utilidad %").Selectable = True
            gexCostos.Columns("Precio").Selectable = False
        End If
    
    Case precio, UTILIDAD
        If gexCostos.Value(Tipo) = "" Then
            MsgBox "Seleccione el Tipo primero", vbCritical, Me.Caption
            Cancel = True
            Exit Sub
        End If
        If gexCostos.Value(UTILIDAD) > 100 Then
            MsgBox "El porcentaje de la Utilidad no puede exceder de 100%", vbCritical, Me.Caption
            Cancel = True
            Exit Sub
        End If
        If Not IsNumeric(gexCostos.Value(ColIndex)) Then
            MsgBox "Ingrese un valor numérico correcto", vbCritical, Me.Caption
            Cancel = True
            Exit Sub
        End If
        
        If gexCostos.Value(precio) > 0 And gexCostos.Value(Tipo) = 0 And ColIndex = precio Then
            Dim Rpt As Boolean
            Rpt = ActualizaUtilidad
            If Rpt = False Then
                Cancel = True
                Exit Sub
            End If
        End If
        If gexCostos.Value(UTILIDAD) > 0 And gexCostos.Value(Tipo) = "1" And ColIndex = UTILIDAD Then
            ActualizaPrecio
        End If

    Case COMISION_AGENTE
        If Not IsNumeric(gexCostos.Value(ColIndex)) Then
            MsgBox "Ingrese un valor numérico correcto", vbCritical, Me.Caption
            Cancel = True
            Exit Sub
        End If
        If gexCostos.Value(precio) > 0 Then
            ActualizaUtilidad
        End If
        If gexCostos.Value(UTILIDAD) > 0 Then
            ActualizaPrecio
        End If
End Select
    Cancel = False
End Sub

Private Sub ActualizaPrecio()
    'gexCostos.Value(precio) = Round((gexCostos.Value(COSTO_TOTAL) / (1 - gexCostos.Value(COMISION_AGENTE) / 100 - (gexCostos.Value(UTILIDAD) / (100 - RsTotales.Fields("Por_Impuesto").Value)))), 3)
    'gexCostos.Value(precio) = Round((gexCostos.Value(COSTO_TOTAL) / (1 - (gexCostos.Value(UTILIDAD) / (100 - RsTotales.Fields("Por_Impuesto").Value)))), 3)
End Sub

Function ActualizaUtilidad() As Boolean
Dim vUtil As Double
    
    'vUtil = ((gexCostos.Value(precio) - gexCostos.Value(COSTO_TOTAL) - (gexCostos.Value(COMISION_AGENTE) * gexCostos.Value(precio)) / 100) * (1 - (RsTotales.Fields("Por_Impuesto").Value / 100))) / gexCostos.Value(precio)
    vUtil = ((gexCostos.Value(precio) - gexCostos.Value(COSTO_TOTAL) - gexCostos.Value(COMISION_AGENTE)) * (1 - (RsTotales.Fields("Por_Impuesto").Value / 100))) / gexCostos.Value(precio)
        
        If vUtil < 0 Or vUtil > 100 Then
            MsgBox "El precio ingresado genera una Utilidad fuera del rango (0-100)%, ingrese un Precio correcto", vbCritical, Me.Caption
            ActualizaUtilidad = False
            'Cancel = True
            Exit Function
        Else
           gexCostos.Value(UTILIDAD) = Round((vUtil * 100), 2)
        End If
        
        ActualizaUtilidad = True
End Function

Private Sub EditedForm()
    CmdEliminar.Enabled = (rs.RecordCount)
    CmdAceptar.Enabled = (rs.RecordCount)
End Sub


