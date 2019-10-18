VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmModAvios 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mantenimiento de Avios"
   ClientHeight    =   3540
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5775
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3540
   ScaleWidth      =   5775
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1680
      TabIndex        =   16
      Top             =   2880
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmModAvios.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   2625
      Left            =   150
      TabIndex        =   2
      Top             =   120
      Width           =   5505
      Begin VB.Frame fraKilos 
         Height          =   1365
         Left            =   2550
         TabIndex        =   11
         Top             =   1065
         Width           =   2685
         Begin VB.TextBox txtRea_Prendas_Kilo 
            Alignment       =   1  'Right Justify
            Height          =   345
            Left            =   1095
            TabIndex        =   14
            Top             =   705
            Width           =   1245
         End
         Begin VB.TextBox txtRea_PreDolar_Kilo 
            Alignment       =   1  'Right Justify
            Height          =   345
            Left            =   1095
            TabIndex        =   12
            Top             =   240
            Width           =   1245
         End
         Begin VB.Label Label5 
            Caption         =   "Prendas por Kilo"
            Height          =   510
            Left            =   135
            TabIndex        =   15
            Top             =   675
            Width           =   975
         End
         Begin VB.Label Label3 
            Caption         =   "Precio Kilo"
            Height          =   285
            Left            =   135
            TabIndex        =   13
            Top             =   300
            Width           =   975
         End
      End
      Begin VB.TextBox txtestpro 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3600
         TabIndex        =   10
         Top             =   270
         Width           =   1515
      End
      Begin VB.TextBox Txtcodigo 
         Enabled         =   0   'False
         Height          =   315
         Index           =   0
         Left            =   1140
         TabIndex        =   5
         Top             =   240
         Width           =   1245
      End
      Begin VB.TextBox TxtDescripcion 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1140
         TabIndex        =   4
         Top             =   690
         Width           =   4065
      End
      Begin VB.TextBox txtPrecioReal 
         Height          =   345
         Left            =   1170
         TabIndex        =   0
         Top             =   1170
         Width           =   1245
      End
      Begin VB.Label Label2 
         Caption         =   "Esilo :"
         Height          =   255
         Index           =   1
         Left            =   2955
         TabIndex        =   9
         Top             =   255
         Width           =   885
      End
      Begin VB.Label Label1 
         Caption         =   "Descripción:"
         Height          =   255
         Left            =   180
         TabIndex        =   8
         Top             =   720
         Width           =   1065
      End
      Begin VB.Label Label2 
         Caption         =   "Código:"
         Height          =   255
         Index           =   0
         Left            =   210
         TabIndex        =   7
         Top             =   270
         Width           =   885
      End
      Begin VB.Label Label4 
         Caption         =   "Precio Real por Prenda:"
         Height          =   465
         Left            =   210
         TabIndex        =   6
         Top             =   1170
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      Height          =   435
      Left            =   1080
      TabIndex        =   1
      Top             =   4650
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   405
      Left            =   2730
      TabIndex        =   3
      Top             =   4650
      Visible         =   0   'False
      Width           =   1335
   End
End
Attribute VB_Name = "frmModAvios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vTipoAvios As String
Public vmarCodigo, vmarDescripcion As String
Public vmarPrecioReal As Double
Public vmarCodEstPro As String
Public vNumCotizacion As Integer


Private Sub cmdAceptar_Click()
If VALIDACAMPOS = False Then Exit Sub
Dim RsUp As New ADODB.Recordset
    RsUp.ActiveConnection = cCONNECT
    RsUp.CursorType = adOpenStatic
    RsUp.CursorLocation = adUseClient
    RsUp.LockType = adLockReadOnly
    If vTipoAvios = "E" Then
        RsUp.Open "EXEC UP_ACT_COTIZACION_AVIOS " & vNumCotizacion & ",'" & vmarCodigo & "'," & txtPrecioReal.Text & ",'" & txtRea_PreDolar_Kilo.Text & "','" & txtRea_Prendas_Kilo.Text & "'"
    Else
        RsUp.Open "EXEC UP_ACT_COTIZACION_AVIOS_GENERICOS " & vNumCotizacion & ",'" & vmarCodigo & "'," & txtPrecioReal.Text & "" & ",'" & vmarCodEstPro & "'"
    End If
    Set RsUp = Nothing
    ''''cmdCancelar_Click
     Call FunctButt1_ActionClick(0, 0, "CANCELAR")
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub Form_Load()
FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    TxtDescripcion.Text = vmarDescripcion
    Txtcodigo(0).Text = vmarCodigo
    txtPrecioReal.Text = vmarPrecioReal
    txtestpro.Text = vmarCodEstPro
'    txtPrecioReal.SetFocus
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo errorProc
    Select Case ActionName
        Case "ACEPTAR"

            If VALIDACAMPOS = False Then Exit Sub
'            Dim RsUp As New ADODB.Recordset
'            RsUp.ActiveConnection = cCONNECT
'            RsUp.CursorType = adOpenStatic
'            RsUp.CursorLocation = adUseClient
'            RsUp.LockType = adLockReadOnly
            If vTipoAvios = "E" Then
                ExecuteSQL cCONNECT, "EXEC UP_ACT_COTIZACION_AVIOS " & vNumCotizacion & ",'" & vmarCodigo & "'," & IIf(Trim(txtPrecioReal.Text) = "", 0, Replace(txtPrecioReal.Text, ",", ".")) & ",'" & txtRea_PreDolar_Kilo.Text & "','" & txtRea_Prendas_Kilo.Text & "'"
                'RsUp.Open "EXEC UP_ACT_COTIZACION_AVIOS " & vNumCotizacion & ",'" & vmarCodigo & "'," & IIf(Trim(txtPrecioReal.Text) = "", 0, Replace(txtPrecioReal.Text, ",", ".")) & ",'" & txtRea_PreDolar_Kilo.Text & "','" & txtRea_Prendas_Kilo.Text & "'"
            Else
                ExecuteSQL cCONNECT, "EXEC UP_ACT_COTIZACION_AVIOS_GENERICOS " & vNumCotizacion & ",'" & vmarCodigo & "'," & txtPrecioReal.Text & "" & ",'" & vmarCodEstPro & "'"
                'RsUp.Open "EXEC UP_ACT_COTIZACION_AVIOS_GENERICOS " & vNumCotizacion & ",'" & vmarCodigo & "'," & txtPrecioReal.Text & "" & ",'" & vmarCodEstPro & "'"
            End If
            'Set RsUp = Nothing
            ''''''cmdCancelar_Click
            Call FunctButt1_ActionClick(0, 0, "CANCELAR")

        Case "CANCELAR"
            Unload Me
    End Select

Exit Sub
errorProc:
'Screen.MousePointer = vbDefault
MsgBox Err.Description, vbCritical
End Sub


Private Sub txtPrecioReal_KeyPress(KeyAscii As Integer)
    Call SoloNumeros(txtPrecioReal, KeyAscii, True, 5, 6)
End Sub

Function VALIDACAMPOS() As Boolean
VALIDACAMPOS = True
    If txtPrecioReal.Text = "" Then
        MsgBox "Ingrese el Precio Real", vbCritical, Me.Caption
        VALIDACAMPOS = False
        txtPrecioReal.SetFocus
        Exit Function
    End If
End Function

Private Sub txtRea_PreDolar_Kilo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Val(txtRea_Prendas_Kilo.Text) > 0 Then
            txtPrecioReal.Text = Round(txtRea_PreDolar_Kilo / txtRea_Prendas_Kilo, 5)
            
        End If
        txtRea_Prendas_Kilo.SetFocus
    End If
End Sub

Private Sub txtRea_Prendas_Kilo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Val(txtRea_Prendas_Kilo.Text) > 0 Then
            txtPrecioReal.Text = Round(txtRea_PreDolar_Kilo / txtRea_Prendas_Kilo, 5)
            
        End If
        ''''cmdAceptar.SetFocus
        FunctButt1.SetFocus
    End If
End Sub
