VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Begin VB.Form frmColores 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Colores"
   ClientHeight    =   5685
   ClientLeft      =   3465
   ClientTop       =   2700
   ClientWidth     =   8475
   Icon            =   "frmColores.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5685
   ScaleWidth      =   8475
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtDescripcion 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1260
      MaxLength       =   60
      TabIndex        =   1
      Top             =   3630
      Width           =   3195
   End
   Begin VB.Frame Frame4 
      BorderStyle     =   0  'None
      Height          =   480
      Left            =   105
      TabIndex        =   10
      Top             =   4440
      Visible         =   0   'False
      Width           =   8040
      Begin VB.ComboBox cmbGama 
         Height          =   315
         Left            =   1155
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   90
         Width           =   2445
      End
      Begin VB.ComboBox cmbIntensidad 
         Height          =   315
         Left            =   5535
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   120
         Width           =   2430
      End
      Begin VB.Label Label1 
         Caption         =   "Gama"
         Height          =   315
         Index           =   5
         Left            =   135
         TabIndex        =   12
         Top             =   150
         Width           =   495
      End
      Begin VB.Label Label1 
         Caption         =   "Intensidad:"
         Height          =   315
         Index           =   6
         Left            =   4545
         TabIndex        =   11
         Top             =   210
         Width           =   855
      End
   End
   Begin VB.Frame Frame3 
      BorderStyle     =   0  'None
      Height          =   585
      Left            =   120
      TabIndex        =   8
      Top             =   3930
      Visible         =   0   'False
      Width           =   8055
      Begin VB.TextBox TxtComentario 
         Height          =   435
         Left            =   1140
         MultiLine       =   -1  'True
         TabIndex        =   5
         Top             =   90
         Width           =   6795
      End
      Begin VB.Label Label1 
         Caption         =   "Comentario"
         Height          =   315
         Index           =   10
         Left            =   120
         TabIndex        =   9
         Top             =   60
         Width           =   795
      End
   End
   Begin VB.TextBox txtStandar 
      Enabled         =   0   'False
      Height          =   315
      Left            =   7905
      MaxLength       =   20
      TabIndex        =   2
      Top             =   3585
      Visible         =   0   'False
      Width           =   150
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   6030
      TabIndex        =   7
      Top             =   5085
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~PROVEEDORES~Verdadero~Verdadero~&Proveedores~0~0~1~~0~Falso~Falso~&Proveedores~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX gexDetColor 
      Height          =   3225
      Left            =   240
      TabIndex        =   0
      Top             =   150
      Width           =   7785
      _ExtentX        =   13732
      _ExtentY        =   5689
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      IntProp1        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmColores.frx":030A
      FormatStyle(2)  =   "frmColores.frx":0442
      FormatStyle(3)  =   "frmColores.frx":04F2
      FormatStyle(4)  =   "frmColores.frx":05A6
      FormatStyle(5)  =   "frmColores.frx":067E
      FormatStyle(6)  =   "frmColores.frx":0736
      ImageCount      =   0
      PrinterProperties=   "frmColores.frx":0816
   End
   Begin Mantenimientos.MantFunc MantFunc2 
      Height          =   540
      Left            =   990
      TabIndex        =   6
      Top             =   5010
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmColores.frx":09EE
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin VB.Label Label1 
      Caption         =   "Desc. Color"
      Height          =   315
      Index           =   7
      Left            =   240
      TabIndex        =   14
      Top             =   3660
      Width           =   945
   End
   Begin VB.Label Label1 
      Caption         =   "Cod. Standar"
      Height          =   315
      Index           =   12
      Left            =   6885
      TabIndex        =   13
      Top             =   3615
      Visible         =   0   'False
      Width           =   1020
   End
End
Attribute VB_Name = "frmColores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vNumCarta As Integer
Dim Estado As String
Dim RsCarta As ADODB.Recordset

'Esto son datos para el ingreso autom de CliColtem
Public varCod_Cliente As String
Public varCod_TemCli As String

Public varTip_Carta As String
Public varCod_Color As String
Public varDes_Color As String
Public varAccion As String

Public Sub CARGA_GRID()
    Set RsCarta = New ADODB.Recordset
    RsCarta.CursorLocation = adUseClient
    RsCarta.CursorType = adOpenStatic
    RsCarta.ActiveConnection = cCONNECT
    
    RsCarta.Open "EXEC UP_SEL_CARTACOLOR_DET " & vNumCarta
    Set gexDetColor.ADORecordset = RsCarta
    Configurar_Grid
End Sub

Private Sub Form_Load()
'LlenaCombo CmbStatus, "Select des_status + space(100)+flg_status from tg_stades order by des_status", cCONNECT
LlenaCombo cmbIntensidad, "SELECT DES_INTCOL+SPACE(100)+COD_INTCOL FROM LB_INTCOL", cCONNECT
LlenaCombo cmbGama, "SELECT DES_GAMCOL+SPACE(100)+COD_GAMCOL FROM LB_GAMCOL", cCONNECT

MantFunc2.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "PROVEEDORES"
            If Not RsCarta.EOF And Not RsCarta.BOF Then
                FrmMantProv.vNumCorr = Me.vNumCarta
                FrmMantProv.Color = gexDetColor.Value(gexDetColor.Columns("Codigo").Index)
                FrmMantProv.Show 1
            End If
    End Select
End Sub

Private Sub Configurar_Grid()
    gexDetColor.Columns("Codigo").Width = 1500
    gexDetColor.Columns("Descripcion").Width = 4600
    
    gexDetColor.Columns("Color Std.").Visible = False
    
End Sub

'Private Sub cmbGama_DropDown()
'LlenaCombo cmbGama, "SELECT DES_GAMCOL+SPACE(100)+COD_GAMCOL FROM LB_GAMCOL", cCONNECT
'End Sub


'Private Sub cmbIntensidad_DropDown()
'LlenaCombo cmbIntensidad, "SELECT DES_INTCOL+SPACE(100)+COD_INTCOL FROM LB_INTCOL", cCONNECT
'End Sub


'Private Sub CmbStatus_DropDown()
'LlenaCombo CmbStatus, "Select des_status + space(100)+flg_status from tg_stades order by des_status", cCONNECT
'End Sub

Sub Limpia()
Me.cmbGama.ListIndex = -1
Me.cmbIntensidad.ListIndex = -1
Me.txtDescripcion = ""
'Me.CmbStatus.ListIndex = -1
Me.TxtComentario = ""
Me.txtStandar = ""
End Sub

Private Sub gexDetColor_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
If (Not RsCarta.EOF) And (Not RsCarta.BOF) Then
    Me.txtDescripcion = Trim(gexDetColor.Value(gexDetColor.Columns("Descripcion").Index))
    Me.txtStandar = Trim(gexDetColor.Value(gexDetColor.Columns("Color Std.").Index))
    'Me.DtFecha = gexDetColor.Value(gexDetColor.Columns("fec_aprobacion").Index)
    Me.TxtComentario = Trim(gexDetColor.Value(gexDetColor.Columns("comentario").Index))
    'BuscaCombo gexDetColor.Value(gexDetColor.Columns("status").Index), 1, Me.CmbStatus
End If

End Sub

Function Valida() As Boolean
Valida = True
    If Trim(txtDescripcion) = "" Then
        MsgBox "Llene la descripcion", vbInformation
        Valida = False
        Exit Function
    End If
    
    If Trim(cmbGama.Text) = "" Then
        MsgBox "Llene la Gama", vbInformation
        Valida = False
        Exit Function
    End If

    If Trim(cmbIntensidad.Text) = "" Then
        MsgBox "Llene la Intensidad", vbInformation
        Valida = False
        Exit Function
    End If
    

End Function

Private Sub SALVAR_DATOS()
Dim Rs As ADODB.Recordset

Set Rs = New ADODB.Recordset
Rs.CursorLocation = adUseClient
Rs.CursorType = adOpenStatic
Rs.ActiveConnection = cCONNECT
If Estado = "NUEVO" Then

    If Me.varAccion = "A" Then
        Rs.Open "EXEC UP_MAN_CARTACOL_DET 'I'," & vNumCarta & ",'" & gexDetColor.Value(gexDetColor.Columns("Codigo").Index) & "'," _
                & "'" & txtDescripcion.Text & "'," & Trim(Right(cmbGama, 3)) & "," & Trim(Right(cmbIntensidad, 3)) & ", " _
                & "'" & txtStandar.Text & "', '" & TxtComentario.Text & "','" & Me.varCod_Color & "','" & Me.varDes_Color & "'"
    Else
        Rs.Open "EXEC UP_MAN_CARTACOL_DET 'I'," & vNumCarta & ",'" & gexDetColor.Value(gexDetColor.Columns("Codigo").Index) & "'," _
                & "'" & txtDescripcion.Text & "'," & Trim(Right(cmbGama, 3)) & "," & Trim(Right(cmbIntensidad, 3)) & ", " _
                & "'" & txtStandar.Text & "', '" & TxtComentario.Text & "'"
    
    End If
    
End If

If Estado = "MODIFICAR" Then
    Rs.Open "EXEC UP_MAN_CARTACOL_DET 'U'," & vNumCarta & ",'" & gexDetColor.Value(gexDetColor.Columns("Codigo").Index) & "'," _
            & "'" & txtDescripcion.Text & "',0,0, " _
            & "'" & txtStandar.Text & "','" & TxtComentario.Text & "'"
End If

If Estado = "ELIMINAR" Then
    Rs.Open "EXEC UP_MAN_CARTACOL_DET 'D'," & vNumCarta & ",'" & gexDetColor.Value(gexDetColor.Columns("Codigo").Index) & "'," _
            & "'',0,0, " _
            & "''"
End If

End Sub

Private Sub MantFunc2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ADICIONAR"
        HabilitaMant Me.MantFunc2, "GRABAR/DESHACER"
        Call Habilita(True)
        Me.txtDescripcion = ""
        Me.txtDescripcion.SetFocus
        Limpia
        Frame3.Visible = True
        Frame4.Visible = True
        Estado = "NUEVO"
    Case "MODIFICAR"
        HabilitaMant Me.MantFunc2, "GRABAR/DESHACER"
        txtDescripcion.Enabled = True
        txtDescripcion.SetFocus
        Me.txtStandar.Enabled = True
        Frame3.Visible = True
        Frame4.Visible = False
        Estado = "MODIFICAR"
    Case "GRABAR"
        If Estado = "NUEVO" Then If Valida = False Then Exit Sub
       
        Dim varEleccion As Integer
        If varTip_Carta = "T" Then
            'Aqui asumimos que no se quiere ingresar el color a nivel clitem
'            Me.varAccion = "C"
            
            'varEleccion = MsgBox("Desea generar Color Cliente a nivel Temporada?", vbInformation + vbYesNo + vbDefaultButton2, "Mensaje")
'            If varEleccion = vbYes Then
'                Load frmAddColCliTem
'                frmAddColCliTem.varCod_Cliente = Me.varCod_Cliente
'                frmAddColCliTem.varCod_TemCli = Me.varCod_TemCli
'
'                frmAddColCliTem.txtCod_Color = Me.txtDescripcion.Text
'                frmAddColCliTem.txtDes_Color = Me.txtDescripcion.Text
'
'                Set frmAddColCliTem.oParent = Me
'                frmAddColCliTem.Show 1
'
'                Set frmAddColCliTem = Nothing
'
'                'Esto implica que cancelo en la pantalla anterior
'                If Me.varAccion = "C" Then
'                    Exit Sub
'                End If
'
'            End If
        End If
        
        
        HabilitaMant Me.MantFunc2, "ADICIONAR/MODIFICAR/ELIMINAR"
        SALVAR_DATOS
        Frame4.Visible = False
        Frame3.Visible = False
        CARGA_GRID
        Habilita (False)
    Case "DESHACER"
        HabilitaMant Me.MantFunc2, "ADICIONAR/MODIFICAR/ELIMINAR"
        Limpia
        Call CARGA_GRID
        Call Habilita(False)
    Case "ELIMINAR"
        Estado = "ELIMINAR"
        SALVAR_DATOS
        Frame4.Visible = False
        Frame3.Visible = False
        Limpia
        CARGA_GRID
        Call gexDetColor_RowColChange(0, 0)
        Habilita (False)
    Case "SALIR"
        Unload Me
End Select
End Sub

Private Sub Habilita(Modo As Boolean)
     Me.txtDescripcion.Enabled = Modo
     Me.txtStandar.Enabled = Modo
End Sub
