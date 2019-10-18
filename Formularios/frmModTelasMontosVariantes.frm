VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmModTelasMontosVariantes 
   Caption         =   "Telas Variantes"
   ClientHeight    =   7515
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6810
   LinkTopic       =   "Form1"
   ScaleHeight     =   7515
   ScaleWidth      =   6810
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   3870
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   6735
      Begin VB.TextBox txtCodigo 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1230
         TabIndex        =   16
         Top             =   300
         Width           =   1365
      End
      Begin VB.TextBox txtDescripcion 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1230
         TabIndex        =   15
         Top             =   630
         Width           =   5325
      End
      Begin VB.TextBox txtMTejido 
         Alignment       =   1  'Right Justify
         Height          =   345
         Left            =   1830
         TabIndex        =   14
         Top             =   2190
         Width           =   1125
      End
      Begin VB.TextBox txtMTen 
         Alignment       =   1  'Right Justify
         Height          =   345
         Left            =   1830
         TabIndex        =   13
         Top             =   2550
         Width           =   1125
      End
      Begin VB.TextBox txtMTenHil 
         Alignment       =   1  'Right Justify
         Height          =   345
         Left            =   1830
         TabIndex        =   12
         Top             =   2910
         Width           =   1125
      End
      Begin VB.TextBox txtPrecioTej 
         Alignment       =   1  'Right Justify
         Height          =   345
         Left            =   1830
         TabIndex        =   11
         Top             =   3270
         Width           =   1125
      End
      Begin VB.TextBox txtPrecioTen 
         Alignment       =   1  'Right Justify
         Height          =   345
         Left            =   5430
         TabIndex        =   10
         Top             =   2190
         Width           =   1125
      End
      Begin VB.TextBox txtPrecioTenHil 
         Alignment       =   1  'Right Justify
         Height          =   345
         Left            =   5430
         TabIndex        =   9
         Top             =   2550
         Width           =   1125
      End
      Begin VB.TextBox txtAncho_cotizado 
         Alignment       =   1  'Right Justify
         Height          =   345
         Left            =   5430
         TabIndex        =   8
         Top             =   3270
         Width           =   1125
      End
      Begin VB.TextBox txtGramaje_Cotizado 
         Alignment       =   1  'Right Justify
         Height          =   345
         Left            =   5430
         TabIndex        =   7
         Top             =   2910
         Width           =   1125
      End
      Begin VB.TextBox txtruta 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1830
         TabIndex        =   6
         Top             =   960
         Width           =   4725
      End
      Begin VB.TextBox txtCodRuta 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1230
         TabIndex        =   5
         Top             =   960
         Width           =   585
      End
      Begin VB.TextBox txtTip_Merma_Tela_Acabada 
         Height          =   315
         Left            =   1230
         TabIndex        =   4
         Top             =   1650
         Width           =   585
      End
      Begin VB.TextBox txtdes_Merma_Tela_Acabada 
         Height          =   315
         Left            =   1830
         TabIndex        =   3
         Top             =   1650
         Width           =   4725
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Código:"
         Height          =   195
         Left            =   180
         TabIndex        =   29
         Top             =   360
         Width           =   540
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Descripción:"
         Height          =   195
         Left            =   180
         TabIndex        =   28
         Top             =   690
         Width           =   885
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "% Merma Tejido:"
         Height          =   195
         Left            =   180
         TabIndex        =   27
         Top             =   2265
         Width           =   1170
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "% Merma Teñido:"
         Height          =   195
         Left            =   180
         TabIndex        =   26
         Top             =   2625
         Width           =   1230
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "% Merma Teñido Hilo:"
         Height          =   195
         Left            =   180
         TabIndex        =   25
         Top             =   2985
         Width           =   1545
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Precio Teñido + Lav. Paños:"
         Height          =   195
         Left            =   3150
         TabIndex        =   24
         Top             =   2265
         Width           =   2025
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Precio Tejido:"
         Height          =   195
         Left            =   210
         TabIndex        =   23
         Top             =   3345
         Width           =   975
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Precio Teñido Hilos:"
         Height          =   195
         Left            =   3150
         TabIndex        =   22
         Top             =   2625
         Width           =   1425
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Peso Cotizado:"
         Height          =   195
         Left            =   3165
         TabIndex        =   21
         Top             =   2985
         Width           =   1065
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Ancho Cotizado:"
         Height          =   195
         Left            =   3165
         TabIndex        =   20
         Top             =   3345
         Width           =   1170
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Ruta"
         Height          =   195
         Left            =   180
         TabIndex        =   19
         Top             =   1020
         Width           =   345
      End
      Begin VB.Label Label12 
         Caption         =   "Tipo Merma Teñido:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   435
         Left            =   180
         TabIndex        =   18
         Top             =   1650
         Width           =   1050
      End
      Begin VB.Label Label13 
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   45
         Left            =   180
         TabIndex        =   17
         Top             =   1410
         Width           =   6360
      End
   End
   Begin VB.CommandButton CmdAceptar 
      Caption         =   "&Aceptar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4410
      TabIndex        =   1
      Top             =   7050
      Width           =   1125
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5550
      TabIndex        =   0
      Top             =   7050
      Width           =   1185
   End
   Begin GridEX20.GridEX grxDatos 
      Height          =   2805
      Left            =   0
      TabIndex        =   30
      Top             =   4200
      Width           =   6735
      _ExtentX        =   11880
      _ExtentY        =   4948
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      TabKeyBehavior  =   1
      HideSelection   =   2
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmModTelasMontosVariantes.frx":0000
      DataMode        =   1
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmModTelasMontosVariantes.frx":031A
      Column(2)       =   "frmModTelasMontosVariantes.frx":03E2
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmModTelasMontosVariantes.frx":0486
      FormatStyle(2)  =   "frmModTelasMontosVariantes.frx":05BE
      FormatStyle(3)  =   "frmModTelasMontosVariantes.frx":066E
      FormatStyle(4)  =   "frmModTelasMontosVariantes.frx":0722
      FormatStyle(5)  =   "frmModTelasMontosVariantes.frx":07FA
      FormatStyle(6)  =   "frmModTelasMontosVariantes.frx":08B2
      ImageCount      =   1
      ImagePicture(1) =   "frmModTelasMontosVariantes.frx":0992
      PrinterProperties=   "frmModTelasMontosVariantes.frx":0CAC
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      Caption         =   "PROCESOS POST-TEÑIDO"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   60
      TabIndex        =   31
      Top             =   3960
      Width           =   2370
   End
End
Attribute VB_Name = "frmModTelasMontosVariantes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vmarCod_Telas, vmarDes_tela As String
Public vCod_Comb As String, vDes_Comb As String
Public vNumCotizacion As Integer
Public vCod_Variante As String
Public vmarMTej, vmarMTen, vmarMTenHil, vmarPrecioTen, vmarPrecioTej, vmarPrecioTenHilo As Double
Public vmarGramaje_Cotizado As Double, vmarAncho_cotizado As Double

Public vmarEvaluaTipoMerma As String, vmarTip_Merma_Tela_Acabada As String, vmardes_Merma_Tela_Acabada As String

Public Codigo As String, Cod_Ruta As String
Public Descripcion As String
Public dPrecioCalculado As Double



Private Sub cmdCancelar_Click()
    Unload Me
End Sub



Private Sub txtAncho_cotizado_GotFocus()
    SelectionText txtAncho_cotizado
End Sub

Private Sub txtAncho_cotizado_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        cmdaceptar.SetFocus
    End If

End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCodRuta.SetFocus
End Sub

Private Sub txtGramaje_Cotizado_GotFocus()
    SelectionText txtGramaje_Cotizado
End Sub

Private Sub txtGramaje_Cotizado_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtAncho_cotizado.SetFocus
    End If

End Sub

Private Sub txtMTejido_GotFocus()
    SelectionText txtMTejido
End Sub

'Private Sub txtMerma_KeyPress(KeyAscii As Integer)
'
'End Sub
'
'Private Sub txtPrecioReal_KeyPress(KeyAscii As Integer)
'    Call SoloNumeros(txtPrecioReal, KeyAscii, True, 4, 6)
'End Sub


Private Sub txtMTejido_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtMTen.SetFocus
    Else
        Call SoloNumeros(txtMTejido, KeyAscii, True, 4, 3)
    End If
End Sub

Private Sub txtMTen_GotFocus()
    SelectionText txtMTen
End Sub

Private Sub txtMTen_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtMTenHil.SetFocus
    Else
        Call SoloNumeros(txtMTen, KeyAscii, True, 4, 3)
    End If
End Sub

Private Sub txtMTenHil_GotFocus()
    SelectionText txtMTenHil
End Sub

Private Sub txtMTenHil_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtPrecioTej.SetFocus
    Else
        Call SoloNumeros(txtMTenHil, KeyAscii, True, 4, 3)
    End If
End Sub


Private Sub txtPrecioTej_GotFocus()
    SelectionText txtPrecioTej
End Sub

Private Sub txtPrecioTej_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtPrecioTen.SetFocus
    Else
        Call SoloNumeros(txtPrecioTej, KeyAscii, True, 4, 6)
    End If
End Sub

Private Sub txtPrecioTen_GotFocus()
    SelectionText txtPrecioTen
End Sub

Private Sub txtPrecioTen_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtPrecioTenHil.SetFocus
    Else
        Call SoloNumeros(txtPrecioTen, KeyAscii, True, 4, 6)
    End If
End Sub

Private Sub txtPrecioTenHil_GotFocus()
    SelectionText txtPrecioTenHil
End Sub

Private Sub txtPrecioTenHil_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtGramaje_Cotizado.SetFocus
    Else
        Call SoloNumeros(txtPrecioTenHil, KeyAscii, True, 4, 6)
    End If
End Sub

Function VALIDACAMPOS() As Boolean
VALIDACAMPOS = True
    If txtMTejido.Text = "" Then
        MsgBox "Ingrese el % de Merma de Tejido", vbCritical, Me.Caption
        VALIDACAMPOS = False
        txtMTejido.SetFocus
        Exit Function
    End If

    If txtMTen.Text = "" Then
        MsgBox "Ingrese el % de Merma de Teñido", vbCritical, Me.Caption
        VALIDACAMPOS = False
        txtMTen.SetFocus
        Exit Function
    End If

    If txtMTenHil.Text = "" Then
        MsgBox "Ingrese el % de Merma del Hilo Teñido", vbCritical, Me.Caption
        VALIDACAMPOS = False
        txtMTenHil.SetFocus
        Exit Function
    End If

    If txtPrecioTej.Text = "" Then
        MsgBox "Ingrese el precio de Tejido", vbCritical, Me.Caption
        VALIDACAMPOS = False
        txtPrecioTej.SetFocus
        Exit Function
    End If

    If txtPrecioTen.Text = "" Then
        MsgBox "Ingrese el precio de Teñido", vbCritical, Me.Caption
        VALIDACAMPOS = False
        txtPrecioTen.SetFocus
        Exit Function
    End If

    If txtPrecioTenHil.Text = "" Then
        MsgBox "Ingrese el precio del Hilo Teñido", vbCritical, Me.Caption
        VALIDACAMPOS = False
        txtPrecioTenHil.SetFocus
        Exit Function
    End If
End Function



Private Sub txtcodruta_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyReturn Then
    BUSCA_RUTA
    txtMTejido.SetFocus
  End If
End Sub

Private Sub txtTip_Merma_Tela_Acabada_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyReturn Then
    TIPO_MERMA
    txtMTejido.SetFocus
  End If
End Sub
Public Sub TIPO_MERMA()
  Dim oTipo As New frmBusqGeneral
  Dim rs As New ADODB.Recordset
  Set oTipo.oParent = Me
  
  oTipo.sQuery = "SELECT (Tip_Merma_Tela_Acabada+' - '+ Des_Merma_Tela_Acabada) AS Codigo, Porcentaje FROM TG_Tipo_Merma_Tela_Acabada WHERE Tip_Merma_Tela_Acabada like '" & Trim(txtTip_Merma_Tela_Acabada.Text) & "%'"
  oTipo.CARGAR_DATOS
  oTipo.DGridLista.Columns(0).Width = 4500
  oTipo.DGridLista.Columns(1).Width = 700
  oTipo.Show 1
  If Codigo <> "" Then
       Me.txtTip_Merma_Tela_Acabada.Text = Trim(Mid(Codigo, 1, 3))
       Me.txtdes_Merma_Tela_Acabada.Text = Trim(Mid(Codigo, 4, Len(Codigo)))
       Me.txtMTen.Text = Trim(Descripcion)
       Codigo = "": Descripcion = ""
  End If
  Set oTipo = Nothing
  Set rs = Nothing
    
End Sub


Public Sub BUSCA_RUTA()
  Dim oTipo As New frmBusqGeneralRuta
  Dim rs As New ADODB.Recordset
  Set oTipo.oParent = Me
  
  oTipo.sQuery = "EXEC tx_sm_muestra_Tela_DatTecnicos_cabecera '" & Trim(Txtcodigo) & "'"
  oTipo.CARGAR_DATOS
  oTipo.DGridLista.Columns(2).Width = 3500
  oTipo.Show 1
  If Cod_Ruta <> "" Then
       Me.txtCodRuta.Text = Trim(Cod_Ruta)
       Me.txtruta.Text = Trim(Descripcion)
       
       Cod_Ruta = "": Descripcion = ""
  End If
  Set oTipo = Nothing
  Set rs = Nothing
    
End Sub

Sub CargaDatos()
    Txtcodigo.Text = vmarCod_Telas
    TxtDescripcion.Text = vmarDes_tela
    txtMTejido.Text = vmarMTej
    txtMTen.Text = vmarMTen
    txtMTenHil.Text = vmarMTenHil
    txtPrecioTej.Text = vmarPrecioTej
    txtPrecioTen.Text = vmarPrecioTen
    txtPrecioTenHil.Text = vmarPrecioTenHilo
    txtGramaje_Cotizado = vmarGramaje_Cotizado
    txtAncho_cotizado = vmarAncho_cotizado
    
    If vmarEvaluaTipoMerma = "S" Then
        txtTip_Merma_Tela_Acabada.Text = Trim(vmarTip_Merma_Tela_Acabada)
        txtdes_Merma_Tela_Acabada.Text = Trim(vmardes_Merma_Tela_Acabada)
        txtMTen.Locked = True
        If Val(txtMTejido.Text) <> 1 Then
            txtMTejido.Locked = False
        Else
            txtMTejido.Locked = True
        End If
    Else
        txtTip_Merma_Tela_Acabada.Enabled = False
        txtdes_Merma_Tela_Acabada.Enabled = False
        txtMTejido.Locked = False
    End If
    Call CargaProcesosGrilla
End Sub


Private Sub cmdAceptar_Click()
    On Error GoTo ERRX
    Dim rsX As ADODB.Recordset
        
    If VALIDACAMPOS = False Then Exit Sub
    '--+------------------------------------------------------------------------------+--
    '==> DETALLE
    '--+------------------------------------------------------------------------------+--
    If grxDatos.RowCount > 0 Then
        Dim oRs As New Recordset
        Dim strSQL As String
        Dim sCodProceso As String
        Dim dblPU As Double
        
        grxDatos.Update
        Set oRs = grxDatos.ADORecordset
        oRs.MoveFirst
        Do While Not oRs.EOF
            sCodProceso = oRs.Fields("cod_proceso_tex").Value
            
            If RTrim(oRs.Fields("Estampado_All_Over").Value) = "" And oRs.Fields("Tip_Precio").Value = "M" Then
                Aviso "Debe Seleccionar Tipo de Estampado", 2
                Exit Sub
            End If
                        
            dblPU = CDbl(Val(oRs.Fields("Rea_PreDolar").Value))
            strSQL = "EXEC TG_COTIZACION_VARIANTE_ACTUALIZA_PRECIO_REAL_PROCESO_POST_TINTO '" & vNumCotizacion & "','" & vCod_Variante & "','" & vmarCod_Telas & "', '" & vCod_Comb & "', '" & Cod_Ruta & "', '" & sCodProceso & "', " & CStr(dblPU) & ",'" & Left(oRs.Fields("Estampado_All_Over").Value, 1) & "'"
            Call ExecuteSQL(cCONNECT, strSQL)
            oRs.MoveNext
        Loop
    End If
    '--+------------------------------------------------------------------------------+--
    dPrecioCalculado = 0
    Set rsX = GetRecordset(cCONNECT, "EXEC UP_ACT_COTIZACION_TELAS_VARIANTE '" & vNumCotizacion & "','" & vCod_Variante & "','" & vmarCod_Telas & "'," & txtMTejido.Text & "," & txtMTen.Text & "," & txtPrecioTej.Text & "," & txtPrecioTen.Text & "," & txtMTenHil.Text & "," & txtPrecioTenHil.Text & "," & _
        txtGramaje_Cotizado.Text & "," & txtAncho_cotizado.Text & ",'" & vCod_Comb & "', '" & txtCodRuta.Text & "','" & txtTip_Merma_Tela_Acabada.Text & "','" & vusu & "','" & ComputerName & "'")
    If Not rsX Is Nothing Then
        dPrecioCalculado = rsX!Costo_Kilo_Calculado
        rsX.Close
        Set rsX = Nothing
    End If
    cmdCancelar_Click
    Exit Sub
ERRX:
    MsgBox Err.Description
End Sub


Private Sub CargaProcesosGrilla()
    On Error GoTo SALTO_ERROR
    Dim strSQL As String

    strSQL = "EXEC TG_COTIZACION_VARIANTE_MUESTRA_PROCESOS_TEXTILES '" & vNumCotizacion & "','" & vCod_Variante & "','" & vmarCod_Telas & "', '" & vCod_Comb & "', '" & Cod_Ruta & "'"
    With grxDatos
        Set .ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
        With .Columns("cod_proceso_tex")
            .Caption = "Cod.Pro."
            .Width = 400
            .Visible = False
        End With
        With .Columns("Descripcion")
            .Caption = "Proceso"
            .Width = 1900
        End With
        With .Columns("Rea_PreDolar")
            .Caption = "Pre.Real"
            .Width = 700
        End With
        With .Columns("Tip_Precio")
            .Caption = "Tip.Pre"
            .Width = 650
        End With
        With .Columns("cod_ruta_acabados")
            .Caption = "Cod.Ruta"
            .Width = 400
            .Visible = False
        End With
        With .Columns("Descripcion_Ruta_Acabado")
            .Caption = "Ruta Acabado"
            .Width = 1500
        End With
        
        With .Columns("Estampado_All_Over")
            .Caption = "Estampado All Over"
            .ButtonStyle = jgexButtonEllipsis
            .Width = 2500
        End With
                    
        'With .Columns("Tip_Estampado_All_Over")
        '    .Width = 300
        'End With
        
        'With .Columns("Des_Estampado_All_Over")
        '    .Width = 1500
        'End With

        With .Columns("Costo_Adicional_Dolares")
            .Width = 1200
        End With
        
        With .Columns("Porcentaje_Merma")
            .Width = 1200
        End With



    End With
    Exit Sub
    
SALTO_ERROR:
    MsgBox Err.Description, vbCritical, Me.Caption
End Sub

Private Sub grxDatos_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If ColIndex = grxDatos.Columns("Rea_PreDolar").Index Or ColIndex = grxDatos.Columns("Estampado_All_Over").Index Then
        Cancel = False
    Else
        Cancel = True
    End If
End Sub

Private Sub grxDatos_ColButtonClick(ByVal ColIndex As Integer)
    If ColIndex = grxDatos.Columns("Estampado_All_Over").Index Then
        If grxDatos.Value(grxDatos.Columns("Tip_Precio").Index) = "M" Then
            Elegir_TipoEstampadoAllOver
        Else
            Aviso "Válido solo para procesos cotizados en unidad de medida Metros", 2
        End If
    End If
End Sub

Private Sub Elegir_TipoEstampadoAllOver()
  Dim oTipo As New frmBusqGeneral
  Dim rs As New ADODB.Recordset
  Set oTipo.oParent = Me
  
  oTipo.sQuery = "TG_MUESTRA_Tg_Estampados_All_Over "
  oTipo.CARGAR_DATOS
  oTipo.DGridLista.Columns(0).Width = 500
  oTipo.DGridLista.Columns(1).Width = 1500
  oTipo.DGridLista.Columns(2).Width = 1200
  oTipo.DGridLista.Columns(3).Width = 1200
  
  oTipo.Show 1
  If Codigo <> "" Then
       grxDatos.Value(grxDatos.Columns("Estampado_All_Over").Index) = Codigo & " " & Descripcion
       Codigo = "": Descripcion = ""
  End If
  Set oTipo = Nothing
  Set rs = Nothing
End Sub

