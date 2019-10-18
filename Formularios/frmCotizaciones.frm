VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmCotizaciones 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Preliminar de Cotización:"
   ClientHeight    =   9960
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12495
   Icon            =   "frmCotizaciones.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9960
   ScaleWidth      =   12495
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdVC 
      Caption         =   "VC"
      Height          =   735
      Left            =   11760
      TabIndex        =   6
      Top             =   8880
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   795
      Left            =   10200
      Picture         =   "frmCotizaciones.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   7755
      Width           =   1425
   End
   Begin VB.CommandButton CmdGeneraCot 
      Caption         =   "Iniciar Cálculo de Cotización"
      Height          =   765
      Left            =   10200
      Picture         =   "frmCotizaciones.frx":2AAC
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   8865
      Width           =   1425
   End
   Begin VB.Frame Frame1 
      Caption         =   "Estilos Propios:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2265
      Left            =   300
      TabIndex        =   3
      Top             =   7530
      Width           =   8145
      Begin GridEX20.GridEX gexEstilosPropios 
         Height          =   1695
         Left            =   390
         TabIndex        =   0
         Top             =   330
         Width           =   7365
         _ExtentX        =   12991
         _ExtentY        =   2990
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmCotizaciones.frx":2C76
         Column(2)       =   "frmCotizaciones.frx":2D3E
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmCotizaciones.frx":2DE2
         FormatStyle(2)  =   "frmCotizaciones.frx":2F1A
         FormatStyle(3)  =   "frmCotizaciones.frx":2FCA
         FormatStyle(4)  =   "frmCotizaciones.frx":307E
         FormatStyle(5)  =   "frmCotizaciones.frx":3156
         FormatStyle(6)  =   "frmCotizaciones.frx":320E
         ImageCount      =   0
         PrinterProperties=   "frmCotizaciones.frx":32EE
      End
   End
   Begin GridEX20.GridEX gexCotizacion 
      Height          =   7125
      Left            =   150
      TabIndex        =   2
      Top             =   150
      Width           =   12225
      _ExtentX        =   21564
      _ExtentY        =   12568
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GridLineStyle   =   2
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      ColumnHeaders   =   0   'False
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmCotizaciones.frx":34C6
      Column(2)       =   "frmCotizaciones.frx":358E
      Column(3)       =   "frmCotizaciones.frx":3632
      Column(4)       =   "frmCotizaciones.frx":36D6
      FmtConditionsCount=   3
      FmtCondition(1) =   "frmCotizaciones.frx":377A
      FmtCondition(2) =   "frmCotizaciones.frx":38D2
      FmtCondition(3) =   "frmCotizaciones.frx":399A
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmCotizaciones.frx":3A62
      FormatStyle(2)  =   "frmCotizaciones.frx":3B9A
      FormatStyle(3)  =   "frmCotizaciones.frx":3C4A
      FormatStyle(4)  =   "frmCotizaciones.frx":3CFE
      FormatStyle(5)  =   "frmCotizaciones.frx":3DD6
      FormatStyle(6)  =   "frmCotizaciones.frx":3E8E
      ImageCount      =   0
      PrinterProperties=   "frmCotizaciones.frx":3F6E
   End
   Begin VB.Label lblUtilizacion_Tela 
      BackColor       =   &H80000018&
      Caption         =   "Utilizacion de Tela:"
      Height          =   435
      Left            =   8640
      TabIndex        =   5
      Top             =   7830
      Width           =   1050
   End
End
Attribute VB_Name = "frmCotizaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Rs_Cot As ADODB.Recordset, strSQL As String
Dim RsEstilos As New ADODB.Recordset
Public vNumCotizacion As Long
Public vNomCliente, vDesTemporada As String
Public vCod_EstPro As String, vCod_Version As String
Public sCod_Fabrica As String
Public sCod_OrdPro As String

Private Sub CmdGeneraCot_Click()
Dim RowPosition As Long
    If gexEstilosPropios.RowIndex(gexEstilosPropios.Row) = 0 Then Exit Sub
    RowPosition = gexEstilosPropios.Row
    frmCalculaCot.vNumCotizacion = Me.vNumCotizacion
    frmCalculaCot.Estilo = gexEstilosPropios.Value(1)
    frmCalculaCot.Version = gexEstilosPropios.Value(2)
    frmCalculaCot.CARGA
    'aqui actualizamos la grilla
    If frmCalculaCot.vEstado = 1 Then
        ActualizaGridCotizaciones
        gexEstilosPropios.Row = RowPosition
    End If
End Sub

Private Sub cmdImprimir_Click()
'    Load frmPreview
'    frmPreview.Move Me.Left, Me.Top, Me.Width, Me.Height
'    gexCotizacion.PrintPreview frmPreview.grPrev
'    frmPreview.Show 1
    Reporte
    Unload Me
End Sub

Private Sub cmdVC_Click()
    Reporte1
    Unload Me
End Sub

Private Sub Form_Load()
     ActualizaGridCotizaciones
     lblUtilizacion_Tela.Visible = False
End Sub

Private Sub ActualizaGridCotizaciones()
On Error GoTo lblError
    Set Rs_Cot = New Recordset
    
    VB.Screen.MousePointer = 11
    'Rs_Cot.CursorLocation = adUseClient
    'Rs_Cot.Open "Exec SM_GENERA_MATRIZ_COTIZACION " & vNumCotizacion & ",'" & sCod_Fabrica & "','" & sCod_OrdPro & "'", cCONNECT
    
    'Set Rs_Cot = CargarRecordSetDesconectado("Exec SM_GENERA_MATRIZ_COTIZACION " & vNumCotizacion & ",'" & sCod_Fabrica & "','" & sCod_OrdPro & "'", cCONNECT)
    Set gexCotizacion.ADORecordset = CargarRecordSetDesconectado("Exec SM_GENERA_MATRIZ_COTIZACION_NUEVA " & vNumCotizacion & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & sCod_Fabrica & "','" & sCod_OrdPro & "'", cCONNECT)
    
    ConfiguraGridCotizaciones
    CargaGridEstilos
    VB.Screen.MousePointer = 0
    Exit Sub
lblError:
    MsgBox Err.Description, vbExclamation, "Mensaje del sistema"
    VB.Screen.MousePointer = 0
    Exit Sub
End Sub

Private Sub ConfiguraGridCotizaciones()
Dim fmtCon As JSFmtCondition
Dim i As Integer

With gexCotizacion.FmtConditions
        .ApplyGroupCondition = True
        .ShowGroupConditionCount = True
        .GroupConditionCountTitle = "Tipo_dato"
        Set fmtCon = .GroupCondition
End With
Set fmtCon = gexCotizacion.FmtConditions.Add(3, jgexEqual, "T")

    fmtCon.FormatStyle.BackColor = &HC0FFFF
    fmtCon.SetCondition 3, jgexEqual, "T"
    fmtCon.FormatStyle.BackColor = &HC0FFFF
    fmtCon.FormatStyle.FontBold = True

Set fmtCon = gexCotizacion.FmtConditions.Add(3, jgexEqual, "H")
    fmtCon.SetCondition 3, jgexEqual, "H"
    fmtCon.FormatStyle.BackColor = &H8000000F
    fmtCon.FormatStyle.FontBold = True

Set fmtCon = gexCotizacion.FmtConditions.Add(3, jgexEqual, "C")
    fmtCon.SetCondition 3, jgexEqual, "C"
    fmtCon.FormatStyle.ForeColor = &HFF0000
    fmtCon.FormatStyle.FontBold = True

Set fmtCon = gexCotizacion.FmtConditions.Add(3, jgexEqual, "P")
    fmtCon.SetCondition 3, jgexEqual, "P"
    fmtCon.FormatStyle.BackColor = &HC0FFC0
    fmtCon.FormatStyle.FontBold = True


'OCULTANDO COLUMNAS
gexCotizacion.Columns("ASPECTO").Visible = False
gexCotizacion.Columns("ORDEN").Visible = False
gexCotizacion.Columns("TIPO_DATO").Visible = False
gexCotizacion.Columns("TIPO_ITEM").Visible = False
gexCotizacion.Columns("COD_COMP").Visible = False
gexCotizacion.Columns("TIP_VALOR").Visible = False
'ANCHO DE COLUMNAS
gexCotizacion.Columns("DES_COMPEST").Width = 2450
gexCotizacion.Columns("COD_ITEM").Width = 900
gexCotizacion.Columns("DES_ITEM").Width = 1900
gexCotizacion.Columns("VALOR").Width = 600
gexCotizacion.Columns("VALOR").TextAlignment = jgexAlignCenter

For i = 11 To gexCotizacion.Columns.Count
    gexCotizacion.Columns(i).Width = 800
Next

End Sub

Private Sub CargaGridEstilos()

    Set RsEstilos = New ADODB.Recordset
    RsEstilos.ActiveConnection = cCONNECT
    RsEstilos.CursorType = adOpenStatic
    RsEstilos.CursorLocation = adUseClient
    RsEstilos.LockType = adLockReadOnly

    RsEstilos.Open "EXEC SM_BUSCA_COTIZACIONES " & vNumCotizacion & "", cCONNECT, adOpenStatic
    If RsEstilos.RecordCount > 0 Then
        Set gexEstilosPropios.ADORecordset = RsEstilos
    End If
    
    CmdGeneraCot.Enabled = RsEstilos.RecordCount

End Sub


Private Sub gexCotizacion_BeforePrintPage(ByVal PageNumber As Long, ByVal nPages As Long)
    gexCotizacion.PrinterProperties.HeaderString(jgexHFLeft) = "CLIENTE: " & vNomCliente & Space(20) & "TEMPORADA: " & vDesTemporada
    gexCotizacion.PrinterProperties.HeaderString(jgexHFRight) = "COTIZACION Nº: " & Str(vNumCotizacion)
End Sub

Private Sub Reporte()
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim RutaLogo As String
Dim Usu As String
Dim strSQL As String
    
    strSQL = "SELECT Ruta_Logo FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA = '" & vemp & "'"
    RutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    'Ruta = vRuta & "\cotizacion.xlt"
    Ruta = vRuta & "\CotizacionVariantes.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
       
    
    oo.Run "reporte", gexCotizacion.ADORecordset, RutaLogo, vNumCotizacion, cCONNECT, _
                      vemp, vusu, vper, App.Path, "", cCONNECT, cSEGURIDAD, CInt(GetSetting("Visuales", "Settings", "Language", "1")), True
    Set oo = Nothing
    
Exit Sub
hand:
    ErrorHandler Err, "GeneraReportes"
    Set oo = Nothing
End Sub

Private Sub gexCotizacion_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo Fin
Dim iCol As Integer, sRes As String
    lblUtilizacion_Tela.Visible = False
    If gexCotizacion.RowCount = 0 Then Exit Sub
    If gexCotizacion.Value(gexCotizacion.Columns("TIPO_DATO").Index) <> "D" Then Exit Sub
    iCol = gexCotizacion.Col
    If iCol > gexCotizacion.Columns("VALOR").Index Then
        
        With gexCotizacion
        strSQL = "SELECT b.Cod_TipCompEst + CONVERT(VARCHAR(20), ISNULL(a.Utilizacion_Tela, 0)) " & _
                 "FROM ES_ESTPROCOMP a, ES_COMPEST b " & _
                 "WHERE a.Cod_EstPro = '" & Left(.Columns(iCol).Key, 5) & _
                 "' AND a.Cod_Version = '" & Mid(.Columns(iCol).Key, 7) & _
                 "' AND a.Cod_CompEst = '" & .Value(.Columns("COD_COMP").Index) _
                 & "' AND b.Cod_CompEst = a.Cod_CompEst"
        End With
        sRes = DevuelveCampo(strSQL, cCONNECT)
        If UCase(Left(sRes, 1)) <> "T" Then Exit Sub
        
        lblUtilizacion_Tela = " % Utlizacion de Tela: " & _
                              Format(Mid(sRes, 2), "0.00")
        lblUtilizacion_Tela.Visible = True
    End If
Exit Sub
Fin:
    
End Sub

Private Sub Reporte1()
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim RutaLogo As String
Dim Usu As String
Dim strSQL As String
    
    strSQL = "SELECT Ruta_Logo FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA = '" & vemp & "'"
    RutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    Ruta = vRuta & "\CotizacionVariantes.xlt"
    'Ruta = "c:\archivos de programa\gestion de pedidos\cotizacion.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
       
    
    oo.Run "reporte", gexCotizacion.ADORecordset, RutaLogo, vNumCotizacion, cCONNECT, _
                      vemp, vusu, vper, App.Path, "", cCONNECT, cSEGURIDAD, CInt(GetSetting("Visuales", "Settings", "Language", "1"))
    Set oo = Nothing
    
Exit Sub
hand:
    ErrorHandler Err, "GeneraReportes"
    Set oo = Nothing
End Sub

