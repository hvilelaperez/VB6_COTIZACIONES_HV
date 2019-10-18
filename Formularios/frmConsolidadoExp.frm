VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmConsolidadoExp 
   Caption         =   "Purchase Order - Consolidacion Exportaciones"
   ClientHeight    =   6060
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10230
   Icon            =   "frmConsolidadoExp.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6060
   ScaleWidth      =   10230
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexCotizaciones 
      Height          =   3840
      Left            =   0
      TabIndex        =   5
      Top             =   1440
      Width           =   10185
      _ExtentX        =   17965
      _ExtentY        =   6773
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      GridLineStyle   =   2
      HideSelection   =   2
      HeaderStyle     =   3
      ContScroll      =   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmConsolidadoExp.frx":030A
      RowHeaders      =   -1  'True
      DataMode        =   99
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      ColumnHeaderHeight=   285
      SortKeysCount   =   1
      SortKey(1)      =   "frmConsolidadoExp.frx":0624
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmConsolidadoExp.frx":068C
      FormatStyle(2)  =   "frmConsolidadoExp.frx":076C
      FormatStyle(3)  =   "frmConsolidadoExp.frx":0894
      FormatStyle(4)  =   "frmConsolidadoExp.frx":0944
      FormatStyle(5)  =   "frmConsolidadoExp.frx":09F8
      FormatStyle(6)  =   "frmConsolidadoExp.frx":0AD0
      FormatStyle(7)  =   "frmConsolidadoExp.frx":0B88
      ImageCount      =   1
      ImagePicture(1) =   "frmConsolidadoExp.frx":0C94
      PrinterProperties=   "frmConsolidadoExp.frx":0FAE
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2085
      TabIndex        =   4
      Top             =   5400
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   900
      Custom          =   $"frmConsolidadoExp.frx":117E
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame FraBuscar 
      Caption         =   "Buscar por:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1350
      Left            =   30
      TabIndex        =   0
      Top             =   45
      Width           =   10155
      Begin VB.OptionButton OptEstilo 
         Height          =   225
         Left            =   240
         TabIndex        =   12
         Top             =   795
         Width           =   255
      End
      Begin VB.TextBox txtCod_Ordpro 
         Height          =   285
         Left            =   6030
         MaxLength       =   20
         TabIndex        =   10
         Top             =   780
         Width           =   1725
      End
      Begin VB.TextBox txtAbrClienteB 
         Height          =   285
         Left            =   1470
         TabIndex        =   9
         Top             =   735
         Width           =   615
      End
      Begin VB.TextBox TxtDesClienteB 
         Height          =   285
         Left            =   2325
         Locked          =   -1  'True
         TabIndex        =   7
         Top             =   735
         Width           =   2370
      End
      Begin VB.CommandButton cmdClienteB 
         Caption         =   "..."
         Height          =   285
         Left            =   2085
         TabIndex        =   6
         Tag             =   "..."
         Top             =   735
         Width           =   300
      End
      Begin VB.OptionButton OptPendiente 
         Height          =   345
         Left            =   240
         TabIndex        =   3
         Top             =   330
         Value           =   -1  'True
         Width           =   255
      End
      Begin FunctionsButtons.FunctButt FBBuscar 
         Height          =   495
         Left            =   8835
         TabIndex        =   1
         Top             =   165
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "PO"
         Height          =   195
         Left            =   5115
         TabIndex        =   11
         Top             =   795
         Width           =   225
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
         Height          =   195
         Left            =   645
         TabIndex        =   8
         Top             =   780
         Width           =   480
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Pendiente"
         Height          =   195
         Left            =   630
         TabIndex        =   2
         Top             =   405
         Width           =   945
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   8760
      Top             =   5400
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmConsolidadoExp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo, Descripcion As String
Dim Rs_Cot As ADODB.Recordset
Dim strSQL As String
Dim TipoBusq As String
Public TipoBusq1 As String
Public TipoBusq2 As String
Public varNumCotizacion As Integer
Public varCod_Cliente As String
Public varCod_TemCli As String
Public sTipoEvaluacion As String


Private Sub cmdClienteB_Click()
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "SELECT Abr_Cliente as Código, nom_cliente as Descripción FROM TG_Cliente ORDER BY Abr_Cliente"
    oTipo.Cargar_Datos
    oTipo.Show 1
    If Codigo <> "" Then
        txtAbrClienteB.Text = Codigo
        varCod_Cliente = Codigo
        TxtDesClienteB.Text = Descripcion
'        TxtCod_Estilo.Enabled = True
'        TxtCod_Estilo.Text = ""
'        TxtCod_Estilo.SetFocus
        Codigo = ""
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub

Sub CARGA_GRID_1()

If OptEstilo.Value = True Then
    TipoBusq1 = 2
    strSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente LIKE '" & Trim(txtAbrClienteB.Text) & "%'"
    varCod_Cliente = DevuelveCampo(strSQL, cCONNECT)
Else
    TipoBusq1 = 1
End If

strSQL = "TG_SM_MUESTRA_POS_POR_CONSOLIDAR_EXPORTACIONES  '" & TipoBusq1 & "','" & varCod_Cliente & "','" & Trim(txtCod_Ordpro.Text) & "'"
Set gexCotizaciones.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)


    gexCotizaciones.Columns("cod_cliente").Visible = False

    gexCotizaciones.Columns("Sel").Caption = "Sel."
    gexCotizaciones.Columns("Sel").ColumnType = jgexCheckBox
    gexCotizaciones.Columns("Sel").Visible = True
    gexCotizaciones.Columns("Sel").EditType = jgexEditCheckBox
    gexCotizaciones.Columns("Sel").Width = 500
    
End Sub

Private Sub FBBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
CARGA_GRID_1
End Sub

Private Sub Form_Load()

Dim sSeguridad  As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt1.FunctionsUser = sSeguridad
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim vBookmark As Variant
Dim Reg As New ADODB.Recordset
    Select Case ActionName
        
    Case "CONSOLIDAR"
            If gexCotizaciones.RowCount = 0 Then
            Call MsgBox("No hay registro seleccionado en la lista. ¡Vefifique..!", vbOKOnly + vbInformation, "Consolidado")
            Exit Sub
            End If
            Consolidar1
    Case "REVERTIR"
            If gexCotizaciones.RowCount = 0 Then
            Call MsgBox("No hay registro seleccionado en la lista. ¡Vefifique..!", vbOKOnly + vbInformation, "Consolidado")
            Exit Sub
            End If
            Revertir1
    Case "BITACORA"
            If gexCotizaciones.RowCount = 0 Then Exit Sub
            frmMantenimientoUnidad_Referencial_Detalle.sCliente = gexCotizaciones.Value(gexCotizaciones.Columns("COD_CLIENTE").Index)
            frmMantenimientoUnidad_Referencial_Detalle.sOP = gexCotizaciones.Value(gexCotizaciones.Columns("cod_purord").Index)
            frmMantenimientoUnidad_Referencial_Detalle.mostrar
            frmMantenimientoUnidad_Referencial_Detalle.Show 1
            
    Case "IMPRIMIR"
            Call Imprimir
    
    Case "SALIR"
            Unload Me
    End Select

End Sub

Private Sub Revertir1()
    Dim iCol As Long
    Dim i As Integer
    Dim NroLiqs As String
    Dim strSQL As String
    On Error GoTo Fin
    If MsgBox("Esta seguro que desea procesar", vbInformation + vbYesNo, "Consolidar") = vbYes Then
        gexCotizaciones.Row = 1
            For i = 1 To gexCotizaciones.RowCount
                If gexCotizaciones.Value(gexCotizaciones.Columns("Sel").Index) <> "0" Then
                    strSQL = "TG_up_man_POS_POR_CONSOLIDAR_EXPORTACIONES 'R','" & Trim(gexCotizaciones.Value(gexCotizaciones.Columns("COD_CLIENTE").Index)) & "','" & Trim(gexCotizaciones.Value(gexCotizaciones.Columns("cod_purord").Index)) & "','" & Trim(gexCotizaciones.Value(gexCotizaciones.Columns("PRENDAS").Index)) & "','" & Trim(gexCotizaciones.Value(gexCotizaciones.Columns("importe").Index)) & "','" & Trim(gexCotizaciones.Value(gexCotizaciones.Columns("MONEDA").Index)) & "','" & vusu & "'"
                    Call ExecuteSQL(cCONNECT, strSQL)
                    
                End If
                gexCotizaciones.MoveNext
            Next
            Aviso "Proceso Culminó Satisfactoriamente", 2
            CARGA_GRID_1

    End If
    Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Consolidar1()
    Dim iCol As Long
    Dim i As Integer
    Dim NroLiqs As String
    Dim strSQL As String
    On Error GoTo Fin
    If MsgBox("Esta seguro que desea procesar", vbInformation + vbYesNo, "Consolidar") = vbYes Then
        gexCotizaciones.Row = 1
            For i = 1 To gexCotizaciones.RowCount
                If gexCotizaciones.Value(gexCotizaciones.Columns("Sel").Index) <> "0" Then
                    strSQL = "TG_up_man_POS_POR_CONSOLIDAR_EXPORTACIONES 'C','" & Trim(gexCotizaciones.Value(gexCotizaciones.Columns("COD_CLIENTE").Index)) & "','" & Trim(gexCotizaciones.Value(gexCotizaciones.Columns("cod_purord").Index)) & "','" & Trim(gexCotizaciones.Value(gexCotizaciones.Columns("PRENDAS").Index)) & "','" & Trim(gexCotizaciones.Value(gexCotizaciones.Columns("importe").Index)) & "','" & Trim(gexCotizaciones.Value(gexCotizaciones.Columns("MONEDA").Index)) & "','" & vusu & "'"
                    Call ExecuteSQL(cCONNECT, strSQL)
                    
                End If
                gexCotizaciones.MoveNext
            Next
            Aviso "Proceso Culminó Satisfactoriamente", 2
            CARGA_GRID_1

    End If
    Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub
Private Sub LimpiaTexto()
txtAbrClienteB.Text = ""
TxtDesClienteB.Text = ""
txtCod_Ordpro.Text = ""
End Sub


Private Sub gexCotizaciones_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If gexCotizaciones.Columns("Sel").Index = ColIndex Then
        Cancel = False
    Else
        Cancel = True
    End If
End Sub

Private Sub OptEstilo_Click()
TipoBusq = "E"
varNumCotizacion = 0
LimpiaTexto
DActivaControles Me, "D", "TxtCot"
DActivaControles Me, "D", "Txtabr_cliente/txtDes_Cliente/txtCod_TemCli/txtNom_TemCli/cmdBusCliente/cmdBusca_Temporada"
DActivaControles Me, "A", "TxtabrclienteB/TxtDesclienteB/txtCod_estilo/cmdClienteB"
txtAbrClienteB.SetFocus
End Sub

'Private Sub cmdBusCliente_Click()
'    Dim oTipo As New frmBusqGeneral
'    Dim rs As New ADODB.Recordset
'    Set oTipo.oParent = Me
'    oTipo.sQuery = "SELECT Abr_Cliente as Código, nom_cliente as Descripción FROM TG_Cliente ORDER BY Abr_Cliente"
'    oTipo.Cargar_Datos
'    oTipo.Show 1
'    If Codigo <> "" Then
'        txtAbr_Cliente.Text = Codigo
'        varCod_Cliente = Codigo
'        txtDes_Cliente.Text = Descripcion
'        txtCod_TemCli.Enabled = True
'        txtNom_TemCli.Enabled = True
'        cmdBusca_Temporada.Enabled = True
'        txtCod_TemCli.Text = ""
'        txtNom_TemCli.Text = ""
'        txtCod_TemCli.SetFocus
'        Codigo = ""
'    End If
'    Set oTipo = Nothing
'    Set rs = Nothing
'End Sub



Private Sub txtAbrClienteB_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtAbrClienteB.Text) = "" Then
            cmdClienteB_Click
        Else
            strSQL = "SELECT Nom_Cliente FROM TG_CLIENTE WHERE Abr_Cliente LIKE '" & Trim(txtAbrClienteB.Text) & "%'"
            TxtDesClienteB.Text = DevuelveCampo(strSQL, cCONNECT)
            txtCod_Ordpro.Enabled = True
            txtCod_Ordpro.SetFocus
        End If
        txtCod_Ordpro.Text = ""
    End If
End Sub

Private Sub TxtCod_Estilo_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then
'        strSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbrClienteB.Text) & "'"
'        varCod_Cliente = DevuelveCampo(strSQL, cCONNECT)
'        If DevuelveCampo("select count(*) from tg_estclitem where cod_cliente='" & varCod_Cliente & "' and cod_EstCli ='" & Trim(TxtCod_Estilo.Text) & "'", cCONNECT) <= 0 Then
'            MsgBox "Estilo no existe", vbInformation
'            TxtCod_Estilo.Text = ""
'            Exit Sub
'        Else
'            TxtDes_Estilo = DevuelveCampo("select Des_EstCli from tg_estclitem where cod_cliente='" & varCod_Cliente & "' and cod_EstCli ='" & Trim(TxtCod_Estilo.Text) & "'", cCONNECT)
'            FBBuscar.SetFocus
'        End If
'    End If
End Sub

Private Sub txtCod_TemCli_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then
'        If Trim(txtCod_TemCli.Text) = "" Then
'            cmdBusca_Temporada_Click
'        Else
'            strSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'"
'            varCod_Cliente = DevuelveCampo(strSQL, cCONNECT)
'            strSQL = "SELECT Nom_TemCli FROM TG_TemCli WHERE Cod_Cliente='" & varCod_Cliente & "' AND Cod_TemCli='" & txtCod_TemCli.Text & "'"
'            txtNom_TemCli.Text = DevuelveCampo(strSQL, cCONNECT)
'
'            strSQL = "SELECT Cod_TemCli FROM TG_TemCli WHERE Cod_Cliente='" & varCod_Cliente & "' AND Cod_TemCli='" & txtCod_TemCli.Text & "'"
'            varCod_TemCli = DevuelveCampo(strSQL, cCONNECT)
'
''            HabilitaMant Me.FBEstCli, ""
''            HabilitaMant Me.FBEstPro, ""
'
'        End If
'            FBBuscar.SetFocus
'    End If
End Sub
Private Sub cmdBusca_Temporada_Click()
'    Dim oTipo As New frmBusqGeneral
'    Set oTipo.oParent = Me
'    strSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'"
'    oTipo.sQuery = "SELECT  Cod_TemCli as Código, Nom_TemCli as Descripción FROM TG_TemCli WHERE Cod_Cliente='" & DevuelveCampo(strSQL, cCONNECT) & "'"
'    oTipo.Cargar_Datos
'    oTipo.Show 1
'    If Codigo <> "" Then
'        txtCod_TemCli.Text = Codigo
'        txtNom_TemCli.Text = Descripcion
'    End If
'    Codigo = ""
'    Descripcion = ""
'    Set oTipo = Nothing
End Sub


Private Sub TxtCot_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then
'        If Trim(TxtCot.Text) = "" Then
'            TipoBusq = ""
'            MsgBox "Debe ingresar un número de Cotización", vbInformation, "Cotización"
'        Else
'            FBBuscar.SetFocus
''            HabilitaMant Me.FBEstCli, ""
''            HabilitaMant Me.FBEstPro, ""
'
'        End If
'    Else
'         SoloNumeros TxtCot, KeyAscii, False, 0, 5
'    End If
End Sub

Sub GeneraReportes()
'On Error GoTo hand
'Dim oo As Object
'Dim Ruta As String
'Dim Usu As String
'Dim strSQL As String
'    strSQL = "select tip_fabrica from tg_control"
'    If DevuelveCampo(strSQL, cCONNECT) = 1 Then
'        'Ruta = App.Path & "\prototipo.xlt"
'        Ruta = vRuta & "\prototipo.xlt"
'    Else
'        'Ruta = App.Path & "\prototipoD.xlt"
'        Ruta = vRuta & "\prototipoD.xlt"
'    End If
'    strSQL = "SELECT  isnull(observaciones,'') as Observaciones FROM TG_COTIZACION WHERE Num_Solicitud_Cons=" & TxtCot.Text
'    Set oo = CreateObject("excel.application")
'    oo.Workbooks.Open Ruta
'    oo.Visible = True
'    oo.DisplayAlerts = False
'    oo.Run "Reporte", varCod_Cliente, varCod_TemCli, TxtCot.Text, cCONNECT, vemp, txtDes_Cliente, txtNom_TemCli, DevuelveCampo(strSQL, cCONNECT), vusu, "", "", ""
'    Set oo = Nothing
'Exit Sub
'hand:
'    ErrorHandler Err, "GeneraReportes"
'    Set oo = Nothing
End Sub

Sub ImprimirResumen()
'On Error GoTo hand
'Dim oo As Object
'Dim Ruta As String
'Dim Usu As String
'Dim strSQL As String
'        'Ruta = "C:\Archivos de programa\Gestion de Pedidos\ResumenPrecios.xlt"
'        Ruta = vRuta & "\ResumenPrecios.xlt"
'
'    strSQL = "SELECT  isnull(observaciones,'') as Observaciones FROM TG_COTIZACION WHERE Num_Solicitud_Cons=" & TxtCot.Text
'    Set oo = CreateObject("excel.application")
'    oo.Workbooks.Open Ruta
'    oo.Visible = True
'    oo.DisplayAlerts = False
'    oo.Run "Reporte", cCONNECT, TxtCot.Text, txtDes_Cliente, txtNom_TemCli, vemp
'    Set oo = Nothing
'Exit Sub
'hand:
'    ErrorHandler Err, "ImprimirResumen"
'    Set oo = Nothing
End Sub

Sub ImprimirEstilo()
'On Error GoTo hand
'Dim oo As Object
'Dim Ruta As String
'Dim Usu As String
'Dim strSQL As String
'        'Ruta = "C:\Archivos de programa\Gestion de Pedidos\ResumenPrecios.xlt"
'        Ruta = vRuta & "\Estilo.xlt"
'
'    Set oo = CreateObject("excel.application")
'    oo.Workbooks.Open Ruta
'    oo.Visible = True
'    oo.DisplayAlerts = False
'    oo.Run "Reporte", varCod_Cliente, varCod_TemCli, TxtCot.Text, cCONNECT, vemp, Trim(gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index)), Trim(gexCotizaciones.Value(gexCotizaciones.Columns("version").Index))
'    Set oo = Nothing
'Exit Sub
'hand:
'    ErrorHandler Err, "ImprimirEstilo"
'    Set oo = Nothing
End Sub

Sub CAMBIOESTADO(ByVal rpta As String)
'On Error GoTo hand
'Dim rs As New ADODB.Recordset
'
'rs.Open "EXEC UP_CAMBIA_ESTADO_COTIZACION " & varNumCotizacion & ",'" & gexCotizaciones.Value(gexCotizaciones.Columns("Estilo Propio").Index) & "','" & gexCotizaciones.Value(gexCotizaciones.Columns("Version").Index) & "','" & rpta & "'", cCONNECT, adOpenStatic
'
'MsgBox "El cambio se realizó satisfactoriamente", vbInformation, "Cotizacion"
'Exit Sub
'hand:
'    ErrorHandler Err, "CAMBIOESTADO"
'    Set rs = Nothing
End Sub

Sub CAMBIOESTADOTOTAL(ByVal rpta As String)
'On Error GoTo hand
'Dim rs As New ADODB.Recordset
'
'rs.Open "EXEC UP_CAMBIA_ESTADO_COTIZACION_TOTAL " & varNumCotizacion & ",'" & rpta & "'", cCONNECT, adOpenStatic
'
'MsgBox "El cambio se realizó satisfactoriamente", vbInformation, "Cotizacion"
'Exit Sub
'hand:
'    ErrorHandler Err, "CAMBIOESTADO"
'    Set rs = Nothing
End Sub

Sub AGREGA_ESTILO()
'On Error GoTo hand
'    Dim rs As ADODB.Recordset
'    Dim oTipo As New frmBusqGeneral
'    Set oTipo.oParent = Me
'    oTipo.sQuery = "select cod_estcli AS Codigo,des_estcli as Descripcion from tg_estclitem where cod_cliente='" & varCod_Cliente & "' and cod_TemCli='" & varCod_TemCli & "' and num_solicitud_cons=0"
'    oTipo.Cargar_Datos
'    oTipo.Show 1
'    If Codigo <> "" Then
'        Set rs = New ADODB.Recordset
'        rs.Open "exec UP_GENERA_COTIZACION " & varNumCotizacion & ",'" & varCod_Cliente & "','" & varCod_TemCli & "','" & Trim(Codigo) & "',NULl,NULL,NULL,'',''", cCONNECT, adOpenStatic
'        CARGAGRID
'    End If
'    Codigo = ""
'    Descripcion = ""
'    Set oTipo = Nothing
'    Set rs = Nothing
'
'Exit Sub
'hand:
'    ErrorHandler Err, "CAMBIOESTADO"
'    Set rs = Nothing
End Sub



Private Sub CmdBuscaFabrica_Click()
'    Call Me.BUSCA_FABRICA(3)
End Sub

Private Sub txtcod_Fabrica_KeyPress(KeyAscii As Integer)
'If KeyAscii = 13 Then
'    If Trim(Me.txtcod_Fabrica.Text) = "" Then
'        Call Me.BUSCA_FABRICA(3)
'    Else
'        Call Me.BUSCA_FABRICA(1)
'    End If
'End If

End Sub

Private Sub TxtCod_ordpro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If txtCod_Ordpro = "" Then
        Else
'            Me.txtCod_Ordpro = Right("00000" & Trim(txtCod_Ordpro.Text), 5)
            FBBuscar.SetFocus
        End If
    End If
End Sub



Public Sub BUSCA_OP(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT cod_estpro FROM ES_ORDPRO WHERE COD_ORDPRO='" & Trim(Me.txtCod_Ordpro.Text) & "'"
                    strSQL = DevuelveCampo(strSQL, cCONNECT)
                    strSQL = "SELECT Des_estpro FROM ES_ESTPRO WHERE COD_ESTPRO = '" & strSQL & "'"
        Case 2, 3:
    End Select

End Sub

Public Sub BUSCA_FABRICA(Tipo As Integer)
    
'    Select Case Tipo
'        Case 1:
'                    strSQL = "SELECT Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE cod_Fabrica = '" & Trim(Me.txtcod_Fabrica.Text) & "' ORDER BY cod_Fabrica"
'                    Me.txtNom_Fabrica.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
'        Case 2, 3:
'                    Dim oTipo As New frmBusqGeneral
'                    Dim rs As New ADODB.Recordset
'                    Set oTipo.oParent = Me
'
'                    If Tipo = 2 Then
'                        oTipo.sQuery = "SELECT cod_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Nom_Fabrica LIKE '%" & Trim(Me.txtNom_Fabrica.Text) & "%' ORDER BY Abr_Fabrica"
'                    Else
'                        oTipo.sQuery = "SELECT cod_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA ORDER BY cod_Fabrica"
'                    End If
'
'                    oTipo.Cargar_Datos
'                    oTipo.Show 1
'                    If Codigo <> "" Then
'                        Me.txtcod_Fabrica.Text = Trim(Codigo)
'                        Me.txtNom_Fabrica.Text = Trim(Descripcion)
'                        Codigo = "": Descripcion = ""
'                    End If
'                    Set oTipo = Nothing
'                    Set rs = Nothing
'    End Select
'    Me.txtCod_Ordpro.SetFocus
End Sub



Private Sub VerificaFabrica(ByRef objFabrica As TextBox, ByRef objNombreFabrica As TextBox)
    Dim sSQL As String
    Dim iRet As String
    
    sSQL = "SELECT count(*) FROM TG_Fabrica "
    iRet = DevuelveCampo(sSQL, cCONNECT)
    If iRet = 1 Then
        sSQL = "SELECT Cod_Fabrica FROM TG_Fabrica "
        objFabrica.Text = DevuelveCampo(sSQL, cCONNECT)
        
        sSQL = "SELECT Nom_Fabrica FROM TG_Fabrica "
        objNombreFabrica.Text = DevuelveCampo(sSQL, cCONNECT)
        objFabrica.Enabled = False
        objNombreFabrica.Enabled = False
        
    End If
End Sub



Sub Reporte()
'On Error GoTo ErrorImpresion
'Dim oo As Object
'Dim cotizacion As Integer
'Dim vMessage As Variant
'Dim vRecalculo As String
'Dim vCalculaGlobal As String
'
'vRecalculo = "N"
''Dim sNombreEmpresa  As String
'
'    'sNombreEmpresa = DevuelveCampo("select Des_Empresa from seguridad..seg_empresas where cod_empresa = '" & vemp & "'", cCONNECT)
'
'    If RTrim(gexCotizaciones.Value(gexCotizaciones.Columns("COD_ORDPRO").Index)) <> "COD_ORDPRO" Then
'        If DevuelveCampo("SELECT ISNULL(FEC_ULTIMO_PROCESO,'') FROM TG_Costos_OrdPro WHERE COD_FABRICA = '" & txtcod_Fabrica.Text & "' AND Cod_OrdPro = '" & txtCod_Ordpro.Text & "'", cCONNECT) <> "" Then
'            If DateDiff("d", DevuelveCampo("SELECT ISNULL(FEC_ULTIMO_PROCESO,'') FROM TG_Costos_OrdPro WHERE COD_FABRICA = '" & txtcod_Fabrica.Text & "' AND Cod_OrdPro = '" & txtCod_Ordpro.Text & "'", cCONNECT), Date) >= 60 Then
'                vMessage = MsgBox("Han pasado mas de 60 dias desde el último cálculo de ésta NP. Desea ReCalcular nuevamente esta NP", vbYesNo, "Cotizacion")
'
'                If vMessage = vbYes Then
'                    vRecalculo = "S"
'                Else
'                    vRecalculo = "N"
'                End If
'            Else
'              vRecalculo = "S"
'            End If
'        Else
'           vRecalculo = "S"
'        End If
'
'        vCalculaGlobal = "N"
'        If optAgrupada Then
'            vCalculaGlobal = "S"
'        End If
'
'        Set oo = CreateObject("excel.application")
'        oo.Workbooks.Open vRuta & "\CotizadoReal.xlt"
'        oo.Visible = True
'        oo.DisplayAlerts = False
'        'cotizacion = DevuelveCampo("SM_BUSCA_COTIZACION_OP '" & gexCotizaciones.Value(gexCotizaciones.Columns("COD_FABRICA").Index) & "','" & gexCotizaciones.Value(gexCotizaciones.Columns("COD_ORDPRO").Index) & "'", cCONNECT)
'
'        oo.Run "Reporte", varNumCotizacion, gexCotizaciones.Value(gexCotizaciones.Columns("COD_FABRICA").Index), gexCotizaciones.Value(gexCotizaciones.Columns("COD_ORDPRO").Index), gexCotizaciones.Value(gexCotizaciones.Columns("Est.Cliente").Index), vRecalculo, vCalculaGlobal, sTipoEvaluacion, cCONNECT, "", "", "", ""
'
'        Set oo = Nothing
'    Else
'        'Aviso "Debe Seleccionar una N/P", 1
'    End If
'    fraCotizadoReal.Visible = False
'
'    Exit Sub
'ErrorImpresion:
'    Set oo = Nothing
'    MsgBox "Hubo error en la impresion" & Err.Description, vbCritical, "Impresion"
End Sub


Private Sub Imprimir()
   On Error GoTo ERROR
      
   If gexCotizaciones.ADORecordset.RecordCount > 0 Then
        Dim oo As Object, vRutaLogo As Variant
        Dim sRutaLogo As String
        Dim sOpcion As String
        Dim sCliente As String
        Dim sOP As String
    
        strSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
        sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
        sRutaLogo = CStr(IIf(IsNull(sRutaLogo), "", sRutaLogo))
        
        Select Case OptPendiente.Value
            Case True
                sOpcion = "PENDIENTE"
                sCliente = Empty
                sOP = Empty
            Case False
                sOpcion = "Por Cliente"
                sCliente = TxtDesClienteB.Text & " [" & txtAbrClienteB.Text & "]"
                sOP = Trim(txtCod_Ordpro.Text)
                
        End Select
        
        
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\rptPurcharseOrderConsolidacion.XLT"
        oo.DisplayAlerts = False
        oo.Visible = True
        
        oo.Run "REPORTE", CStr(sRutaLogo), gexCotizaciones.ADORecordset, sOpcion, sCliente, sOP
        Set oo = Nothing
   Else
        MsgBox "No se han encontrado datos para imprirmir....", vbInformation
   End If
   Exit Sub
   
ERROR:
    ErrorHandler Err, "[VENTAS] : Ranking de Ventas por Pais-Destino"
End Sub
