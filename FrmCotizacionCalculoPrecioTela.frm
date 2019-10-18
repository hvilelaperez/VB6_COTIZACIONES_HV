VERSION 5.00
Begin VB.Form FrmCotizacionCalculoPrecioTela 
   Caption         =   "Form1"
   ClientHeight    =   7200
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   7740
   LinkTopic       =   "Form1"
   ScaleHeight     =   7200
   ScaleWidth      =   7740
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   3735
      Left            =   0
      TabIndex        =   9
      Top             =   720
      Width           =   7695
      Begin VB.TextBox txtPrecioB 
         Enabled         =   0   'False
         Height          =   285
         Left            =   9480
         TabIndex        =   26
         Top             =   600
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.TextBox txtPorc1 
         Height          =   285
         Left            =   10560
         TabIndex        =   25
         Top             =   600
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.TextBox txtPrecioC 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3720
         TabIndex        =   24
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox txtPorc2 
         Enabled         =   0   'False
         Height          =   285
         Left            =   4800
         TabIndex        =   23
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox txtPrecioM 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3720
         TabIndex        =   22
         Top             =   960
         Width           =   615
      End
      Begin VB.TextBox txtPorc3 
         Enabled         =   0   'False
         Height          =   285
         Left            =   4800
         TabIndex        =   21
         Top             =   960
         Width           =   615
      End
      Begin VB.TextBox txtPrecioO 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3720
         TabIndex        =   20
         Top             =   1320
         Width           =   615
      End
      Begin VB.TextBox txtPorc4 
         Enabled         =   0   'False
         Height          =   285
         Left            =   4800
         TabIndex        =   19
         Top             =   1320
         Width           =   615
      End
      Begin VB.TextBox txtPrecioI 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3720
         TabIndex        =   18
         Top             =   1680
         Width           =   615
      End
      Begin VB.TextBox txtPorc5 
         Enabled         =   0   'False
         Height          =   285
         Left            =   4800
         TabIndex        =   17
         Top             =   1680
         Width           =   615
      End
      Begin VB.TextBox txtPrecioE 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3720
         TabIndex        =   16
         Top             =   2400
         Width           =   615
      End
      Begin VB.TextBox txtPorc6 
         Enabled         =   0   'False
         Height          =   285
         Left            =   4800
         TabIndex        =   15
         Top             =   2400
         Width           =   615
      End
      Begin VB.TextBox txttotal 
         Height          =   285
         Left            =   6480
         TabIndex        =   14
         Text            =   "0"
         Top             =   2760
         Width           =   615
      End
      Begin VB.TextBox txtPorc7 
         Enabled         =   0   'False
         Height          =   285
         Left            =   4800
         TabIndex        =   13
         Top             =   2760
         Width           =   615
      End
      Begin VB.TextBox txtprecioA 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3720
         TabIndex        =   12
         Top             =   2760
         Width           =   615
      End
      Begin VB.TextBox txtPorc8 
         Enabled         =   0   'False
         Height          =   285
         Left            =   4800
         TabIndex        =   11
         Top             =   2040
         Width           =   615
      End
      Begin VB.TextBox txtpreciod 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3720
         TabIndex        =   10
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
         TabIndex        =   47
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
         TabIndex        =   46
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
         TabIndex        =   45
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
         TabIndex        =   44
         Top             =   240
         Width           =   975
      End
      Begin VB.Label lblb 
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
         Left            =   6360
         TabIndex        =   43
         Top             =   600
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label desb 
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
         Left            =   7440
         TabIndex        =   42
         Top             =   600
         Visible         =   0   'False
         Width           =   2055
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
         TabIndex        =   41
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
         TabIndex        =   40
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
         TabIndex        =   39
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
         TabIndex        =   38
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
         TabIndex        =   37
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
         TabIndex        =   36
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
         TabIndex        =   35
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
         TabIndex        =   34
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
         TabIndex        =   33
         Top             =   2400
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
         TabIndex        =   32
         Top             =   2400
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
         TabIndex        =   31
         Top             =   2760
         Width           =   735
      End
      Begin VB.Label desa 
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
         TabIndex        =   30
         Top             =   2760
         Width           =   2055
      End
      Begin VB.Label lbla 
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
         TabIndex        =   29
         Top             =   2760
         Width           =   975
      End
      Begin VB.Label desd 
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
         TabIndex        =   28
         Top             =   2040
         Width           =   2055
      End
      Begin VB.Label lbld 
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
         TabIndex        =   27
         Top             =   2040
         Width           =   975
      End
   End
   Begin VB.TextBox txtLavado 
      Height          =   285
      Left            =   4560
      TabIndex        =   8
      Top             =   4560
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      Height          =   735
      Left            =   0
      TabIndex        =   5
      Top             =   4920
      Width           =   7695
      Begin VB.TextBox txtAdicional 
         Enabled         =   0   'False
         Height          =   285
         Left            =   4560
         TabIndex        =   6
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label7 
         Caption         =   "Proceso Adicional :"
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
         TabIndex        =   7
         Top             =   360
         Width           =   2535
      End
      Begin VB.Line Line2 
         X1              =   0
         X2              =   7680
         Y1              =   720
         Y2              =   720
      End
      Begin VB.Line Line5 
         X1              =   0
         X2              =   7685
         Y1              =   100
         Y2              =   100
      End
   End
   Begin VB.Frame Frame3 
      Height          =   735
      Left            =   0
      TabIndex        =   2
      Top             =   5760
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
         TabIndex        =   3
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
         TabIndex        =   4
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
         Y1              =   100
         Y2              =   100
      End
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
      Left            =   3720
      TabIndex        =   1
      Top             =   6720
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
      Left            =   2640
      TabIndex        =   0
      Top             =   6720
      Width           =   1125
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      Caption         =   "CALCULO PRECIO TELA"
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
      Left            =   2640
      TabIndex        =   50
      Top             =   0
      Width           =   2460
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
      TabIndex        =   49
      Top             =   360
      Width           =   2160
   End
   Begin VB.Label Label6 
      Caption         =   "Lavado En Paño (Kg) :"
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
      TabIndex        =   48
      Top             =   4680
      Width           =   2535
   End
End
Attribute VB_Name = "FrmCotizacionCalculoPrecioTela"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public i As Integer
Public StrSQL As String
Public solicitud As Integer
Public tela As String, sRuta As String
Public combo As String
Public adicional As Double
Public paños As Double
Public oParent As Object
Public vCod_EstPro As String, vCod_Version As String
Dim scantidad As Integer

Sub ValidarUsuario()
Dim rs As New ADODB.Recordset

StrSQL = "select * from TG_Cotizacion_Telas_Seguridad_Intensidad_Color where cod_usuario= '" & vusu & "'"
Set rs = CargarRecordSetDesconectado(StrSQL, cCONNECT)

    If rs.RecordCount = 0 Then
        txtPorc1.Enabled = False
        txtPorc2.Enabled = False
        txtPorc3.Enabled = False
        txtPorc4.Enabled = False
        txtPorc5.Enabled = False
        txtPorc6.Enabled = False
        txtPorc7.Enabled = False
        txtPorc8.Enabled = False
        txttotal.Enabled = False
    End If
End Sub
Sub ValidaListado()
Dim xReg As Integer
xReg = DevuelveCampo("select count(*) from tx_tela where Cod_TipTela='L' and cod_tela='" & tela & "'", cCONNECT)

If xReg = 0 Then


txtPorc2.Enabled = True
txtPorc3.Enabled = True
txtPorc4.Enabled = True
txtPorc5.Enabled = True
txtPorc8.Enabled = True
txtPorc6.Enabled = True

Else
    txtPorc7.Enabled = True
    txtPorc7.Text = "100"
    Call txtPorc7_KeyPress(13)
    txtLavado.SetFocus
End If

End Sub
Sub obtenerGamas()
On Error GoTo errCambio
Dim rs As New ADODB.Recordset

StrSQL = "tg_muestra_cotizacion_gamas_telas " & solicitud & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & ComputerName & "','" & sRuta & "'"
Set rs = CargarRecordSetDesconectado(StrSQL, cCONNECT)

scantidad = rs.RecordCount

If rs.RecordCount > 0 Then
rs.MoveFirst
     Do While Not rs.EOF
        
       If rs("cod_gama_cotizacion").Value = "A" Then
            lbla = rs("cod_gama_cotizacion").Value
            desa = rs("descripcion").Value
            txtprecioA.Text = rs("precio_kg_dolar").Value
            txtPorc7.Text = rs("porcentaje").Value
       End If
        
       If rs("cod_gama_cotizacion").Value = "B" Then
            lblb = rs("cod_gama_cotizacion").Value
            desb = rs("descripcion").Value
            txtPrecioB.Text = rs("precio_kg_dolar").Value
            txtPorc1.Text = rs("porcentaje").Value
       End If
       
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
       
       If rs("cod_gama_cotizacion").Value = "D" Then
            lbld = rs("cod_gama_cotizacion").Value
            desd = rs("descripcion").Value
            txtpreciod.Text = rs("precio_kg_dolar").Value
            txtPorc8.Text = rs("porcentaje").Value
       End If
       
      If rs("cod_gama_cotizacion").Value = "E" Then
            lble = rs("cod_gama_cotizacion").Value
            dese = rs("descripcion").Value
            txtPrecioE.Text = rs("precio_kg_dolar").Value
            txtPorc6.Text = rs("porcentaje").Value
       End If
       
     '  adicional = rs("procesos_adicionales").Value
       paños = rs("kg_lavado_panos").Value
        i = i + 1
        rs.MoveNext
    Loop
Else
    MsgBox "Ruta no tiene procesos asignados, revisar con desarrollo textil."
    
End If
    txtAdicional.Text = DevuelveCampo("select dbo.SM_Calcula_Total_Procesos_Tinto_Adicioanles_Tela_Ruta_Cotizacion ('" & tela & "','" & combo & "','" & sRuta & "')", cCONNECT)
    txtLavado.Text = paños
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
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_Telas_Gamas_auxiliar " & solicitud & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lblc & "'," & CDbl(txtPorc2.Text) & ",'" & ComputerName & "'"
    End If
    If Trim(txttotal.Text) < 100 Then
        txtPorc3.Text = DevuelveCampo("select Porcentaje_Intensidad_Medio from tg_control", cCONNECT)
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_Telas_Gamas_auxiliar " & solicitud & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lblm & "'," & CDbl(txtPorc3.Text) & ",'" & ComputerName & "'"
    End If
    If Trim(txttotal.Text) < 100 Then
        txtPorc4.Text = DevuelveCampo("select Porcentaje_Intensidad_Oscuro from tg_control", cCONNECT)
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_Telas_Gamas_auxiliar " & solicitud & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lblo & "'," & CDbl(txtPorc4.Text) & ",'" & ComputerName & "'"
    End If
End Sub

Private Sub CmdAceptar_Click()
If txttotal.Text <> 100 Then
    MsgBox "El porcentaje total debe ser 100 % verificar."
    Exit Sub
End If
oParent.slavado = txtLavado.Text
oParent.sprecio = txtCalculado.Text
oParent.txtPrecioTen.Text = txtCalculado.Text

Unload Me
End Sub

Sub calcular_precio()
   txtCalculado.Text = DevuelveCampo("select  dbo.TG_COTIZACION_ENCUENTRA_PRECIO_CALCULADO_TELA_TOTAL_DOLARES  (" & solicitud & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & tela & "','" & combo & "'," & CDbl(txtLavado.Text) & ",'" & sRuta & "')", cCONNECT)
End Sub


Private Sub cmdCancelar_Click()
Unload Me
End Sub

Private Sub txtLavado_GotFocus()

SelectionText txtLavado
End Sub

Private Sub txtLavado_KeyPress(KeyAscii As Integer)
On Error GoTo Fall
If KeyAscii = 13 Or KeyAscii = -1 Then
        Suma_Total
        calcular_precio
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_Telas_kgs_lavado_panos_tinto_proc_adicionales " & solicitud & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & CDbl(txtLavado.Text) & "','" & CDbl(txtAdicional.Text) & "'"
    
        If KeyAscii <> -1 Then CmdAceptar.SetFocus

Else
    'SoloNumeros txtPorc1, KeyAscii, True, 2, 3
End If
    Exit Sub
Fall:
    MsgBox Err.Description
    
End Sub

Private Sub txtLavado_LostFocus()
    Call txtLavado_KeyPress(-1)
End Sub

'Private Sub txtPorc1_Change()
'    Suma_Total
'End Sub

Private Sub txtPorc1_GotFocus()
SelectionText txtPorc1
End Sub

Private Sub txtPorc1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Or KeyAscii = -1 Then
    On Error GoTo Fall
    Suma_Total
    If (txttotal.Text) > 100 Then
        MsgBox "La suma de los porcentajes no puede ser mayor a 100 %."
        
        If KeyAscii <> -1 Then txtPorc1.SetFocus
        Exit Sub
    End If
    
    Suma_Total
    ExecuteSQL cCONNECT, "tg_act_Cotizacion_Telas_Gamas_auxiliar " & solicitud & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lblb & "'," & CDbl(txtPorc1.Text) & ",'" & ComputerName & "'"
    calcular_precio
    
    If KeyAscii <> -1 Then txtPorc2.SetFocus
    
    Exit Sub
Fall:
    MsgBox Err.Description
Else
    'SoloNumeros txtPorc1, KeyAscii, True, 2, 3
End If
End Sub

Private Sub txtPorc1_LostFocus()
    Call txtPorc1_KeyPress(-1)
End Sub

'Private Sub txtPorc2_Change()
'Suma_Total
'
'End Sub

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
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_Telas_Gamas_auxiliar " & solicitud & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lblc & "'," & CDbl(txtPorc2.Text) & ",'" & ComputerName & "'"
        calcular_precio
        
        If KeyAscii <> -1 Then txtPorc3.SetFocus
        
    Exit Sub
Fall:
    MsgBox Err.Description
Else
    'SoloNumeros txtPorc2, KeyAscii, True, 2, 3

End If
End Sub

'
'Private Sub txtPorc3_Change()
'Suma_Total
'
'End Sub

'Private Sub txtPorc4_Change()
'Suma_Total
'
'End Sub
'
'Private Sub txtPorc5_Change()
'Suma_Total
'
'End Sub

Private Sub Suma_Total()
    txttotal.Text = Val(txtPorc1.Text) + Val(txtPorc2.Text) + Val(txtPorc3.Text) + Val(txtPorc4.Text) + Val(txtPorc5.Text) + Val(txtPorc6.Text) + Val(txtPorc7.Text) + Val(txtPorc8.Text)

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

'Private Sub txtPorc6_Change()
'Suma_Total
'
'End Sub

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
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_Telas_Gamas_auxiliar " & solicitud & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lble & "'," & CDbl(txtPorc6.Text) & ",'" & ComputerName & "'"
        calcular_precio
        
        'If KeyAscii <> -1 Then txtLavado.SetFocus
        If KeyAscii <> -1 And txtPorc7.Enabled = True Then
            txtPorc7.SetFocus
        Else
            txtLavado.SetFocus
        End If
        
        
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
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_Telas_Gamas_auxiliar " & solicitud & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lbli & "'," & CDbl(txtPorc5.Text) & ",'" & ComputerName & "'"
        calcular_precio
        
        If KeyAscii <> -1 Then txtPorc8.SetFocus
        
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

'Private Sub txtPorc7_Change()
'Suma_Total
'End Sub

'Private Sub txtPorc8_Change()
'Suma_Total
'End Sub

Private Sub txtPorc7_GotFocus()
SelectionText txtPorc7
End Sub

Private Sub txtPorc7_LostFocus()
    Call txtPorc7_KeyPress(-1)
End Sub

Private Sub txtPorc8_GotFocus()
SelectionText txtPorc8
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
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_Telas_Gamas_auxiliar " & solicitud & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lblm & "'," & CDbl(txtPorc3.Text) & ",'" & ComputerName & "'"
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
        ExecuteSQL cCONNECT, "tg_act_Cotizacion_Telas_Gamas_auxiliar " & solicitud & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lblo & "'," & CDbl(txtPorc4.Text) & ",'" & ComputerName & "'"
        calcular_precio
        
        If KeyAscii <> -1 Then txtPorc5.SetFocus
        
    Exit Sub
Fall:
    MsgBox Err.Description
Else
    'SoloNumeros txtPorc4, KeyAscii, True, 2, 3
End If

End Sub

Private Sub txtPorc7_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Or KeyAscii = -1 Then
Suma_Total
    If (txttotal.Text) > 100 Then
        MsgBox "La suma de los porcentajes no puede ser mayor a 100 %."
        
        If KeyAscii <> -1 Then txtPorc7.SetFocus
        
        Exit Sub
    End If
    On Error GoTo Fall
    Suma_Total
    ExecuteSQL cCONNECT, "tg_act_Cotizacion_Telas_Gamas_auxiliar " & solicitud & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lbla & "'," & CDbl(txtPorc7.Text) & ",'" & ComputerName & "'"
    calcular_precio
    
    'If KeyAscii <> -1 Then txtPorc1.SetFocus
    If KeyAscii <> -1 Then txtLavado.SetFocus
    
    Exit Sub
Fall:
    MsgBox Err.Description
Else
    'SoloNumeros txtPorc7, KeyAscii, True, 2, 3
End If

End Sub

Private Sub txtPorc8_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Or KeyAscii = -1 Then
Suma_Total
    If txttotal.Text > 100 Then
        MsgBox "La suma de los porcentajes no puede ser mayor a 100 %."
        
        If KeyAscii <> -1 Then txtPorc8.SetFocus
        
        Exit Sub
    End If
    On Error GoTo Fall
    Suma_Total
    ExecuteSQL cCONNECT, "tg_act_Cotizacion_Telas_Gamas_auxiliar " & solicitud & ",'" & vCod_EstPro & "','" & vCod_Version & "','" & tela & "','" & combo & "','" & sRuta & "','" & lbld & "'," & CDbl(txtPorc8.Text) & ",'" & ComputerName & "'"
    calcular_precio
    
    If KeyAscii <> -1 Then txtPorc6.SetFocus
    
    Exit Sub
Fall:
    MsgBox Err.Description
Else
    'SoloNumeros txtPorc8, KeyAscii, True, 2, 3
End If

End Sub

Private Sub txtPorc8_LostFocus()
    Call txtPorc8_KeyPress(-1)
End Sub

Private Sub txtPrecioB_GotFocus()
SelectionText txtPrecioB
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

