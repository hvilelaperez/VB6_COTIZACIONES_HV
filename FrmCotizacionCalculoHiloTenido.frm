VERSION 5.00
Begin VB.Form FrmCotizacionCalculoHiloTenido 
   Caption         =   "Form1"
   ClientHeight    =   4620
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   7710
   LinkTopic       =   "Form1"
   ScaleHeight     =   4620
   ScaleWidth      =   7710
   StartUpPosition =   3  'Windows Default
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
      Left            =   3840
      TabIndex        =   33
      Top             =   4200
      Width           =   1185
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
      Left            =   2760
      TabIndex        =   32
      Top             =   4200
      Width           =   1125
   End
   Begin VB.Frame Frame3 
      Height          =   735
      Left            =   0
      TabIndex        =   27
      Top             =   3360
      Width           =   7695
      Begin VB.TextBox txtCalculado 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   4560
         TabIndex        =   28
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label8 
         Caption         =   "Precio Calculado :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   360
         Width           =   2535
      End
      Begin VB.Line Line3 
         X1              =   0
         X2              =   7680
         Y1              =   720
         Y2              =   720
      End
      Begin VB.Line Line4 
         X1              =   0
         X2              =   7685
         Y1              =   0
         Y2              =   0
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2655
      Left            =   0
      TabIndex        =   5
      Top             =   720
      Width           =   7695
      Begin VB.TextBox txtPrecioC 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3720
         TabIndex        =   11
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox txtPorc2 
         Height          =   285
         Left            =   4800
         TabIndex        =   0
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox txtPrecioM 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3720
         TabIndex        =   10
         Top             =   960
         Width           =   615
      End
      Begin VB.TextBox txtPorc3 
         Height          =   285
         Left            =   4800
         TabIndex        =   1
         Top             =   960
         Width           =   615
      End
      Begin VB.TextBox txtPrecioO 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3720
         TabIndex        =   9
         Top             =   1320
         Width           =   615
      End
      Begin VB.TextBox txtPorc4 
         Height          =   285
         Left            =   4800
         TabIndex        =   2
         Top             =   1320
         Width           =   615
      End
      Begin VB.TextBox txtPrecioI 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3720
         TabIndex        =   8
         Top             =   1680
         Width           =   615
      End
      Begin VB.TextBox txtPorc5 
         Height          =   285
         Left            =   4800
         TabIndex        =   3
         Top             =   1680
         Width           =   615
      End
      Begin VB.TextBox txtPrecioE 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3720
         TabIndex        =   7
         Top             =   2040
         Width           =   615
      End
      Begin VB.TextBox txtPorc6 
         Height          =   285
         Left            =   4800
         TabIndex        =   4
         Top             =   2040
         Width           =   615
      End
      Begin VB.TextBox txttotal 
         Height          =   285
         Left            =   6480
         TabIndex        =   6
         Text            =   "0"
         Top             =   2040
         Width           =   615
      End
      Begin VB.Label Label2 
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   26
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label3 
         Caption         =   "Descripcion"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1680
         TabIndex        =   25
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label4 
         Caption         =   "Precio"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3720
         TabIndex        =   24
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label5 
         Caption         =   "Porcentaje"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4800
         TabIndex        =   23
         Top             =   240
         Width           =   975
      End
      Begin VB.Label lblc 
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   22
         Top             =   600
         Width           =   975
      End
      Begin VB.Label desc 
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1680
         TabIndex        =   21
         Top             =   600
         Width           =   2055
      End
      Begin VB.Label lblm 
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   20
         Top             =   960
         Width           =   975
      End
      Begin VB.Label desm 
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1680
         TabIndex        =   19
         Top             =   960
         Width           =   2055
      End
      Begin VB.Label lblo 
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   18
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label deso 
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1680
         TabIndex        =   17
         Top             =   1320
         Width           =   2055
      End
      Begin VB.Label lbli 
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   16
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label desi 
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1680
         TabIndex        =   15
         Top             =   1680
         Width           =   2055
      End
      Begin VB.Label lble 
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   14
         Top             =   2040
         Width           =   975
      End
      Begin VB.Label dese 
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1680
         TabIndex        =   13
         Top             =   2040
         Width           =   2055
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   7680
         Y1              =   3480
         Y2              =   3480
      End
      Begin VB.Line Line6 
         X1              =   0
         X2              =   7685
         Y1              =   100
         Y2              =   100
      End
      Begin VB.Label Label9 
         Caption         =   "Total"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5760
         TabIndex        =   12
         Top             =   2040
         Width           =   735
      End
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      Caption         =   "CALCULO PRECIO HILO TEÑIDO"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   2280
      TabIndex        =   31
      Top             =   0
      Width           =   3345
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "(EXPRESADO EN USD)"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   0
      TabIndex        =   30
      Top             =   360
      Width           =   2160
   End
End
Attribute VB_Name = "FrmCotizacionCalculoHiloTenido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public i As Integer
Public strSQL As String
Public solicitud As Integer
Public tela As String, sRuta As String
Public combo As String
Public adicional As Double
Public paños As Double
Public oparent As Object
Public vCod_Estpro As String, vCod_Version As String
Dim scantidad As Integer

Sub ValidarUsuario()
Dim rs As New ADODB.Recordset

strSQL = "select * from TG_Cotizacion_Telas_Seguridad_Intensidad_Color where cod_usuario= '" & vusu & "'"
Set rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

    If rs.RecordCount = 0 Then
        
        txtPorc2.Enabled = False
        txtPorc3.Enabled = False
        txtPorc4.Enabled = False
        txtPorc5.Enabled = False
        txtPorc6.Enabled = False
        txttotal.Enabled = False
    End If
End Sub

Sub obtenerGamas()
On Error GoTo errCambio
Dim rs As New ADODB.Recordset

strSQL = "tg_muestra_cotizacion_gamas_HiloTenido " & solicitud & ",'" & vCod_Estpro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & ComputerName & "','" & sRuta & "'"
Set rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

scantidad = rs.RecordCount

If rs.RecordCount > 0 Then
rs.MoveFirst
     Do While Not rs.EOF
        

       
      If rs("cod_gama_cotizacion").Value = "C" Then
            lblc = rs("cod_gama_cotizacion").Value
            desc = rs("descripcion").Value
            txtPrecioC.Text = rs("precio_kg_dolar").Value
            txtPorc2.Text = rs("porcentaje").Value
       End If
       
        If rs("cod_gama_cotizacion").Value = "M" Then
            lblm = rs("cod_gama_cotizacion").Value
            desm = rs("descripcion").Value
            txtPrecioM.Text = rs("precio_kg_dolar").Value
            txtPorc3.Text = rs("porcentaje").Value
       End If
       
        If rs("cod_gama_cotizacion").Value = "O" Then
            lblo = rs("cod_gama_cotizacion").Value
            deso = rs("descripcion").Value
            txtPrecioO.Text = rs("precio_kg_dolar").Value
            txtPorc4.Text = rs("porcentaje").Value
       End If
       
       
        If rs("cod_gama_cotizacion").Value = "I" Then
            lbli = rs("cod_gama_cotizacion").Value
            desi = rs("descripcion").Value
            txtPrecioI.Text = rs("precio_kg_dolar").Value
            txtPorc5.Text = rs("porcentaje").Value
       End If
       
       
      If rs("cod_gama_cotizacion").Value = "E" Then
            lble = rs("cod_gama_cotizacion").Value
            dese = rs("descripcion").Value
            txtPrecioE.Text = rs("precio_kg_dolar").Value
            txtPorc6.Text = rs("porcentaje").Value
       End If
       
     
       
        i = i + 1
        rs.MoveNext
    Loop
Else
    MsgBox "Ruta no tiene procesos asignados, revisar con desarrollo textil."
    
End If
    calcular_precio
    Suma_Total
    Call ValidaPorcentajes
    Exit Sub
errCambio:
    ErrorHandler Err, "Obtener Gamas"
End Sub


Sub ValidaPorcentajes()
    If Trim(txttotal.Text) < 100 Then
        txtPorc2.Text = DevuelveCampo("select Porcentaje_Intensidad_Claro from tg_control", cCONNECT)
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_HiloTenido_Gamas_auxiliar " & solicitud & ",'" & vCod_Estpro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lblc & "'," & CDbl(txtPorc2.Text) & ",'" & ComputerName & "'"
    End If
    If Trim(txttotal.Text) < 100 Then
        txtPorc3.Text = DevuelveCampo("select Porcentaje_Intensidad_Medio from tg_control", cCONNECT)
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_HiloTenido_Gamas_auxiliar " & solicitud & ",'" & vCod_Estpro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lblm & "'," & CDbl(txtPorc3.Text) & ",'" & ComputerName & "'"
    End If
    If Trim(txttotal.Text) < 100 Then
        txtPorc4.Text = DevuelveCampo("select Porcentaje_Intensidad_Oscuro from tg_control", cCONNECT)
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_HiloTenido_Gamas_auxiliar " & solicitud & ",'" & vCod_Estpro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lblo & "'," & CDbl(txtPorc4.Text) & ",'" & ComputerName & "'"
    End If
End Sub

Private Sub CmdAceptar_Click()
If txttotal.Text <> 100 Then
    MsgBox "El porcentaje total debe ser 100 % verificar."
    Exit Sub
End If


'oparent.sprecio = txtCalculado.Text
oparent.txtPrecioTenHil.Text = txtCalculado.Text

Unload Me
End Sub

Sub calcular_precio()
   txtCalculado.Text = DevuelveCampo("select  dbo.TG_COTIZACION_ENCUENTRA_PRECIO_CALCULADO_HILOTENIDO_TOTAL_DOLARES  (" & solicitud & ",'" & vCod_Estpro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "')", cCONNECT)
End Sub


Private Sub cmdCancelar_Click()
Unload Me
End Sub

Private Sub txtPorc2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Or KeyAscii = -1 Then
On Error GoTo Fall
        Suma_Total
    If (txttotal.Text) > 100 Then
        MsgBox "La suma de los porcentajes no puede ser mayor a 100 %."
        
        If KeyAscii <> -1 Then txtPorc2.SetFocus
        
        Exit Sub
    End If
        Suma_Total
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_HiloTenido_Gamas_auxiliar " & solicitud & ",'" & vCod_Estpro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lblc & "'," & CDbl(txtPorc2.Text) & ",'" & ComputerName & "'"
        calcular_precio
        
        If KeyAscii <> -1 Then txtPorc3.SetFocus
        
    Exit Sub
Fall:
    MsgBox Err.Description
Else
    'SoloNumeros txtPorc2, KeyAscii, True, 2, 3

End If
End Sub


Private Sub Suma_Total()
    txttotal.Text = Val(txtPorc2.Text) + Val(txtPorc3.Text) + Val(txtPorc4.Text) + Val(txtPorc5.Text) + Val(txtPorc6.Text)
End Sub

Private Sub txtPorc2_LostFocus()
    Call txtPorc2_KeyPress(-1)
End Sub

Private Sub txtPorc3_LostFocus()
    Call txtPorc3_KeyPress(-1)
End Sub

Private Sub txtPorc4_LostFocus()
    Call txtPorc4_KeyPress(-1)
End Sub

Private Sub txtPorc5_LostFocus()
    Call txtPorc5_KeyPress(-1)
End Sub



Private Sub txtPorc6_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Or KeyAscii = -1 Then
On Error GoTo Fall
Suma_Total
    If txttotal.Text > 100 Then
        MsgBox "La suma de los porcentajes no puede ser mayor a 100 %."
        
        If KeyAscii <> -1 Then txtPorc6.SetFocus
        
        Exit Sub
    End If
        Suma_Total
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_HiloTenido_Gamas_auxiliar " & solicitud & ",'" & vCod_Estpro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lble & "'," & CDbl(txtPorc6.Text) & ",'" & ComputerName & "'"
        calcular_precio
        
        'If KeyAscii <> -1 Then txtCalculado.SetFocus
            
        
    Exit Sub
Fall:
    MsgBox Err.Description
Else
    'SoloNumeros txtPorc6, KeyAscii, True, 2, 3
End If

End Sub

Private Sub txtPorc5_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Or KeyAscii = -1 Then
On Error GoTo Fall
Suma_Total
    If txttotal.Text > 100 Then
        MsgBox "La suma de los porcentajes no puede ser mayor a 100 %."
        
        If KeyAscii <> -1 Then txtPorc5.SetFocus
        
        Exit Sub
    End If
        Suma_Total
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_HiloTenido_Gamas_auxiliar " & solicitud & ",'" & vCod_Estpro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lbli & "'," & CDbl(txtPorc5.Text) & ",'" & ComputerName & "'"
        calcular_precio
        
        If KeyAscii <> -1 Then txtPorc6.SetFocus
        
    Exit Sub
Fall:
    MsgBox Err.Description
Else
    'SoloNumeros txtPorc5, KeyAscii, True, 2, 3
End If
End Sub

Private Sub txtPorc3_GotFocus()
SelectionText txtPorc3
End Sub

Private Sub txtPorc6_LostFocus()
    Call txtPorc6_KeyPress(-1)
End Sub



Private Sub txtPorc3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Or KeyAscii = -1 Then
On Error GoTo Fall
Suma_Total
    If txttotal.Text > 100 Then
        MsgBox "La suma de los porcentajes no puede ser mayor a 100 %."
        
        If KeyAscii <> -1 Then txtPorc3.SetFocus
        
        Exit Sub
    End If
        Suma_Total
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_HiloTenido_Gamas_auxiliar " & solicitud & ",'" & vCod_Estpro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lblm & "'," & CDbl(txtPorc3.Text) & ",'" & ComputerName & "'"
        calcular_precio
        
        If KeyAscii <> -1 Then txtPorc4.SetFocus
        
    Exit Sub
Fall:
    MsgBox Err.Description
Else
    'SoloNumeros txtPorc3, KeyAscii, True, 2, 3
End If

End Sub

Private Sub txtPorc4_GotFocus()
SelectionText txtPorc4
End Sub

Private Sub txtPorc6_GotFocus()
SelectionText txtPorc6
End Sub

Private Sub txtPorc5_GotFocus()
SelectionText txtPorc5
End Sub

Private Sub txtPorc2_GotFocus()
SelectionText txtPorc2
End Sub

Private Sub txtPorc4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Or KeyAscii = -1 Then
On Error GoTo Fall
Suma_Total
    If txttotal.Text > 100 Then
        MsgBox "La suma de los porcentajes no puede ser mayor a 100 %."
        
        If KeyAscii <> -1 Then txtPorc4.SetFocus
        
        Exit Sub
    End If
        Suma_Total
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_HiloTenido_Gamas_auxiliar " & solicitud & ",'" & vCod_Estpro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lblo & "'," & CDbl(txtPorc4.Text) & ",'" & ComputerName & "'"
        calcular_precio
        
        If KeyAscii <> -1 Then txtPorc5.SetFocus
        
    Exit Sub
Fall:
    MsgBox Err.Description
Else
    'SoloNumeros txtPorc4, KeyAscii, True, 2, 3
End If

End Sub

Private Sub txtPrecioC_GotFocus()
SelectionText txtPrecioC
End Sub


Private Sub txtPrecioM_GotFocus()
SelectionText txtPrecioM
End Sub


Private Sub txtPrecioO_GotFocus()
SelectionText txtPrecioO
End Sub

Private Sub txtPrecioI_GotFocus()
SelectionText txtPrecioI
End Sub

Private Sub txtPrecioE_GotFocus()
SelectionText txtPrecioE
End Sub

