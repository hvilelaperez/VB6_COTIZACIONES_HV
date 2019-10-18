VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmAdicionarParametos 
   Caption         =   "Adicionar - Modificar"
   ClientHeight    =   4095
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7965
   LinkTopic       =   "Form1"
   ScaleHeight     =   4095
   ScaleWidth      =   7965
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   2805
      Left            =   240
      TabIndex        =   10
      Top             =   240
      Width           =   7455
      Begin VB.Frame Frame1 
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   2400
         TabIndex        =   24
         Top             =   2280
         Width           =   1335
         Begin VB.OptionButton OptNoGto 
            Caption         =   "No"
            Height          =   255
            Left            =   600
            TabIndex        =   25
            Top             =   0
            Width           =   975
         End
         Begin VB.OptionButton OptSiGto 
            Caption         =   "Si"
            Height          =   255
            Left            =   0
            TabIndex        =   26
            Top             =   0
            Width           =   975
         End
      End
      Begin VB.TextBox txtPorAfectacionMermaProd 
         Height          =   285
         Left            =   5760
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   22
         Top             =   1920
         Width           =   885
      End
      Begin VB.TextBox txtMaximoTela 
         Height          =   285
         Left            =   5760
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   7
         Top             =   1560
         Width           =   885
      End
      Begin VB.TextBox txtPrecioMinimoTela 
         Height          =   285
         Left            =   5760
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         Top             =   1200
         Width           =   885
      End
      Begin VB.TextBox txtUtilidad 
         Height          =   285
         Left            =   5760
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         Top             =   840
         Width           =   885
      End
      Begin VB.OptionButton OptNo 
         Caption         =   "No"
         Height          =   255
         Left            =   3000
         TabIndex        =   17
         Top             =   1920
         Width           =   735
      End
      Begin VB.OptionButton optSi 
         Caption         =   "Si"
         Height          =   255
         Left            =   2400
         TabIndex        =   16
         Top             =   1920
         Width           =   975
      End
      Begin VB.TextBox txtDrawBack 
         Height          =   285
         Left            =   2400
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   4
         Top             =   1200
         Width           =   885
      End
      Begin VB.TextBox txtProteccionTelas 
         Height          =   285
         Left            =   2400
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   6
         Top             =   1560
         Width           =   885
      End
      Begin VB.TextBox txtGastoAdministrativo 
         Height          =   285
         Left            =   2400
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   2
         Top             =   840
         Width           =   885
      End
      Begin VB.TextBox DesCliente 
         Height          =   285
         Left            =   3720
         TabIndex        =   1
         Top             =   360
         Width           =   2895
      End
      Begin VB.TextBox txtCliente 
         Height          =   285
         Left            =   2400
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   0
         Top             =   360
         Width           =   885
      End
      Begin VB.Label Label10 
         Caption         =   "Por Afectacion Merma Producción :"
         Height          =   375
         Left            =   3720
         TabIndex        =   23
         Top             =   1920
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Valida Gastos Adm Calculo"
         Height          =   255
         Left            =   360
         TabIndex        =   21
         Top             =   2280
         Width           =   2295
      End
      Begin VB.Label Label9 
         Caption         =   "Precio Maximo Tela :"
         Height          =   255
         Left            =   3720
         TabIndex        =   20
         Top             =   1560
         Width           =   1575
      End
      Begin VB.Label Label8 
         Caption         =   "Precio Minimo Tela :"
         Height          =   255
         Left            =   3720
         TabIndex        =   19
         Top             =   1200
         Width           =   1575
      End
      Begin VB.Label Label7 
         Caption         =   "% Utilidad :"
         Height          =   255
         Left            =   3720
         TabIndex        =   18
         Top             =   840
         Width           =   1575
      End
      Begin VB.Label Label6 
         Caption         =   "Actualiza Consumo Bruto :"
         Height          =   255
         Left            =   360
         TabIndex        =   15
         Top             =   1920
         Width           =   2295
      End
      Begin VB.Label Label2 
         Caption         =   "% Gasto Adminstrativo: "
         Height          =   255
         Left            =   360
         TabIndex        =   14
         Top             =   840
         Width           =   1755
      End
      Begin VB.Label Label3 
         Caption         =   "% DrawBack :"
         Height          =   255
         Left            =   360
         TabIndex        =   13
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label Label4 
         Caption         =   "% Proteccion Telas :"
         Height          =   255
         Left            =   360
         TabIndex        =   12
         Top             =   1560
         Width           =   1575
      End
      Begin VB.Label Label5 
         Caption         =   "Cliente : "
         Height          =   255
         Left            =   360
         TabIndex        =   11
         Top             =   360
         Width           =   1275
      End
   End
   Begin VB.Frame Frame3 
      Height          =   855
      Left            =   1800
      TabIndex        =   8
      Top             =   3120
      Width           =   4215
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   960
         TabIndex        =   9
         Top             =   240
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmAdicionarParametos.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
End
Attribute VB_Name = "FrmAdicionarParametos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private strSQL As String
Public opcion As String
Public Codigo As String
Public Descripcion As String

Private Sub DesCliente_GotFocus()
SelectionText DesCliente
End Sub

Private Sub DesCliente_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 And DesCliente.Text <> "" Then
BUSCA_CLIENTE 3
txtGastoAdministrativo.SetFocus
End If
End Sub





Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
Dim valor As String

If opcion = "adicionar" Then
If txtCliente.Text = "" Then
MsgBox "Ingrese el Cliente ", vbExclamation, "mensaje"
txtCliente.SetFocus
Exit Sub
End If



If txtGastoAdministrativo.Text = "" Then
MsgBox "Ingrese el Gasto Administrativo ", vbExclamation, "mensaje"
txtGastoAdministrativo.SetFocus
Exit Sub
End If


If txtUtilidad.Text = "" Then
MsgBox "Ingrese La Utilidad ", vbExclamation, "mensaje"
txtUtilidad.SetFocus
Exit Sub
End If

If txtDrawBack.Text = "" Then
MsgBox "Ingrese el DrawBack ", vbExclamation, "mensaje"
txtDrawBack.SetFocus
Exit Sub
End If


If txtPrecioMinimoTela.Text = "" Then
MsgBox "Ingrese el Precio Minimo ", vbExclamation, "mensaje"
txtPrecioMinimoTela.SetFocus
Exit Sub
End If

If txtProteccionTelas.Text = "" Then
MsgBox "Ingrese el % Proteccion Telas ", vbExclamation, "mensaje"
txtProteccionTelas.SetFocus
Exit Sub
End If


If txtMaximoTela.Text = "" Then
MsgBox "Ingrese el Precio Maximo ", vbExclamation, "mensaje"
txtMaximoTela.SetFocus
Exit Sub

End If
End If


If opcion = "modificar" Then


If txtGastoAdministrativo.Text = "" Then
MsgBox "Ingrese el Gasto Administrativo ", vbExclamation, "mensaje"
txtGastoAdministrativo.SetFocus
Exit Sub
End If


If txtUtilidad.Text = "" Then
MsgBox "Ingrese La Utilidad ", vbExclamation, "mensaje"
txtUtilidad.SetFocus
Exit Sub
End If

If txtDrawBack.Text = "" Then
MsgBox "Ingrese el DrawBack ", vbExclamation, "mensaje"
txtDrawBack.SetFocus
Exit Sub
End If


If txtPrecioMinimoTela.Text = "" Then
MsgBox "Ingrese el Precio Minimo ", vbExclamation, "mensaje"
txtPrecioMinimoTela.SetFocus
Exit Sub
End If


If txtProteccionTelas.Text = "" Then
MsgBox "Ingrese el % Proteccion Telas ", vbExclamation, "mensaje"
txtProteccionTelas.SetFocus
Exit Sub
End If



If txtMaximoTela.Text = "" Then
MsgBox "Ingrese el Precio Maximo ", vbExclamation, "mensaje"
txtMaximoTela.SetFocus
Exit Sub
End If
End If


    valor = MsgBox("¿Esta usted seguro de realizar la transaccion?", vbInformation + vbYesNo, "Mensaje")
     If valor = vbYes Then
        grabar
        Unload Me
     End If
     
Case "SALIR"
    Unload Me
End Select
End Sub


Sub grabar()
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim valor As String, valorGto As String
    Screen.MousePointer = vbHourglass
    
    If optSi.Value = True Then
        valor = "S"
    End If
    
    If OptNo.Value = True Then
        valor = "N"
    End If
    
    If OptSiGto.Value = True Then
        valorGto = "S"
    End If
    
    If OptNoGto.Value = True Then
        valorGto = "N"
    End If
    
    
    
    If opcion = "adicionar" Then
   
        strSQL = "EXEC TG_COTIZACION_MAN_PARAMETROS_EXCEPCIONALES 'I','" & Trim(txtCliente.Text) & "'," & CDbl(txtGastoAdministrativo.Text) & "," & CDbl(txtDrawBack.Text) & "," & CDbl(txtProteccionTelas.Text) & ",'" & valor & "'," & CDbl(txtUtilidad.Text) & "," & CDbl(txtPrecioMinimoTela.Text) & "," & CDbl(txtMaximoTela.Text) & ",'" & vusu & "','" & ComputerName & "','" & valorGto & "'," & CDbl(txtPorAfectacionMermaProd.Text) & ""


    ElseIf opcion = "modificar" Then
    
   
        strSQL = "EXEC TG_COTIZACION_MAN_PARAMETROS_EXCEPCIONALES 'U','" & Trim(txtCliente.Text) & "'," & CDbl(txtGastoAdministrativo.Text) & "," & CDbl(txtDrawBack.Text) & "," & CDbl(txtProteccionTelas.Text) & ",'" & valor & "'," & CDbl(txtUtilidad.Text) & "," & CDbl(txtPrecioMinimoTela.Text) & "," & CDbl(txtMaximoTela.Text) & ",'" & vusu & "','" & ComputerName & "','" & valorGto & "'," & CDbl(txtPorAfectacionMermaProd.Text) & ""

   End If
    
    ExecuteSQL cCONNECT, strSQL

    
    Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
  Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler Err, "Salvar_Datos"
End Sub

Private Sub txtCliente_GotFocus()
SelectionText txtCliente
End Sub


Private Sub txtCliente_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 And txtCliente.Text <> "" Then
BUSCA_CLIENTE 1
txtGastoAdministrativo.SetFocus
End If

If KeyAscii = 13 And txtCliente.Text = "" Then
BUSCA_CLIENTE 4
txtGastoAdministrativo.SetFocus
End If

End Sub

Private Sub txtDrawBack_GotFocus()
SelectionText txtDrawBack
End Sub

Private Sub txtDrawBack_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtPrecioMinimoTela.SetFocus
End If
SoloNumeros txtDrawBack, KeyAscii, True, 2
End Sub


Private Sub txtGastoAdministrativo_GotFocus()
SelectionText txtGastoAdministrativo
End Sub



Private Sub txtGastoAdministrativo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtUtilidad.SetFocus
End If
SoloNumeros txtGastoAdministrativo, KeyAscii, True, 2
End Sub

Private Sub txtMaximoTela_GotFocus()
SelectionText txtMaximoTela
End Sub


Private Sub txtMaximoTela_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtPorAfectacionMermaProd.SetFocus
End If
SoloNumeros txtMaximoTela, KeyAscii, True, 2

End Sub


Private Sub txtPorAfectacionMermaProd_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
FunctButt2.SetFocus
End If
SoloNumeros txtPorAfectacionMermaProd, KeyAscii, True, 2
End Sub

Private Sub txtPrecioMinimoTela_GotFocus()
SelectionText txtPrecioMinimoTela
End Sub


Private Sub txtPrecioMinimoTela_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtProteccionTelas.SetFocus
End If
SoloNumeros txtPrecioMinimoTela, KeyAscii, True, 2
End Sub

Private Sub txtProteccionTelas_GotFocus()
SelectionText txtProteccionTelas
End Sub


Private Sub txtProteccionTelas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtMaximoTela.SetFocus
End If
SoloNumeros txtProteccionTelas, KeyAscii, True, 2
End Sub


Private Sub txtUtilidad_GotFocus()
SelectionText txtUtilidad
End Sub


Private Sub BUSCA_CLIENTE(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT Cod_Cliente as 'Código', NOM_CLIENTE as 'Descripción' " & _
                 "FROM TG_Cliente WHERE Cod_Cliente  like '" & Trim(txtCliente.Text) & "%' ORDER BY Cod_Cliente "
                
    Case 2, 3:
            strSQL = "SELECT Cod_Cliente AS 'Código', " & _
            " NOM_CLIENTE as 'Descripción' " & _
            "FROM TG_Cliente  " & _
            "WHERE NOM_CLIENTE LIKE '%" & Trim(Me.DesCliente.Text) _
            & "%' ORDER BY 2"
            
    Case 4:
             strSQL = "SELECT Cod_Cliente as 'Código', NOM_CLIENTE as 'Descripción' FROM dbo.TG_Cliente ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Cliente"
        .sQuery = strSQL
        .CARGAR_DATOS
        Set .oParent = Me
        
        .gexLista.Columns("Código").Caption = "Código"
        .gexLista.Columns("Descripción").Caption = "Descripcion"
        
        .gexLista.Columns("Descripción").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            Codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCliente = Codigo
            DesCliente = Descripcion
            Codigo = "": Descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores Err.Number
End Sub

Private Sub txtUtilidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtDrawBack.SetFocus
End If
SoloNumeros txtUtilidad, KeyAscii, True, 2
End Sub
