VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmSeleccionColor 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Seleccione las caracteristicas a copiar"
   ClientHeight    =   6225
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7260
   Icon            =   "frmSeleccionColor.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6225
   ScaleWidth      =   7260
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   "Copiar de:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   120
      TabIndex        =   11
      Top             =   210
      Width           =   6915
      Begin VB.TextBox txtNumCarta 
         Height          =   375
         Left            =   1950
         TabIndex        =   0
         Top             =   390
         Width           =   1245
      End
      Begin VB.CommandButton CmdBuscar 
         Caption         =   "&Buscar"
         Height          =   525
         Left            =   5040
         TabIndex        =   1
         Top             =   270
         Width           =   1515
      End
      Begin VB.Label Label1 
         Caption         =   "Número de carta:"
         Height          =   285
         Left            =   420
         TabIndex        =   12
         Top             =   450
         Width           =   1245
      End
   End
   Begin VB.CommandButton CmdAceptar 
      Caption         =   "&Aceptar"
      Enabled         =   0   'False
      Height          =   555
      Left            =   1530
      Picture         =   "frmSeleccionColor.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   5400
      Width           =   1635
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   525
      Left            =   3540
      Picture         =   "frmSeleccionColor.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   5430
      Width           =   1665
   End
   Begin VB.Frame Frame1 
      Height          =   3765
      Left            =   150
      TabIndex        =   2
      Top             =   1410
      Width           =   6885
      Begin VB.CommandButton CmdAdd 
         Caption         =   ">"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   3450
         TabIndex        =   3
         Top             =   630
         Width           =   525
      End
      Begin VB.CommandButton CmdAddAll 
         Caption         =   ">>"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   3450
         TabIndex        =   4
         Top             =   1200
         Width           =   525
      End
      Begin VB.CommandButton CmdDel 
         Caption         =   "<"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   3450
         TabIndex        =   5
         Top             =   2040
         Width           =   525
      End
      Begin VB.CommandButton CmdDelAll 
         Caption         =   "<<"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   3450
         TabIndex        =   6
         Top             =   2610
         Width           =   525
      End
      Begin MSDataGridLib.DataGrid DG_Origen 
         Height          =   3225
         Left            =   300
         TabIndex        =   9
         Top             =   270
         Width           =   2895
         _ExtentX        =   5106
         _ExtentY        =   5689
         _Version        =   393216
         AllowUpdate     =   -1  'True
         BackColor       =   -2147483624
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Caption         =   "Origen"
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "cod_color"
            Caption         =   "Código"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   10250
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "des_color"
            Caption         =   "Descripción"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   10250
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               Object.Visible         =   -1  'True
               ColumnWidth     =   900.284
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1500.095
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DG_Destino 
         Height          =   3255
         Left            =   4230
         TabIndex        =   10
         Top             =   300
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   5741
         _Version        =   393216
         AllowUpdate     =   -1  'True
         BackColor       =   -2147483624
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Caption         =   "Destino"
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "cod_color"
            Caption         =   "Código"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   10250
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "des_color"
            Caption         =   "Descripción"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   10250
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               Object.Visible         =   0   'False
               ColumnWidth     =   599.811
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   2009.764
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "frmSeleccionColor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vNumCarta As Integer
Public vTipoCarta As String
Dim rsOrigen As New ADODB.Recordset
Dim rsDestino As New ADODB.Recordset

Public Sub CARGA_DATA()
Dim Rs As New ADODB.Recordset
Dim srtSql As String
    Rs.ActiveConnection = cCONNECT
    Rs.CursorType = adOpenStatic
    Rs.CursorLocation = adUseClient
    Rs.LockType = adLockOptimistic

    'Extrae los estilos que no tienen cotizaciones
    srtSql = "select a.cod_color,b.des_color,b.cod_gamcol,cod_intcol from LB_CARTACOL_DET a, Lb_Color b where a.cod_color=b.cod_color and corr_carta=" & Trim(txtNumCarta.Text)
    Rs.Open srtSql
         Set rsOrigen = grsCopy(Rs)
         Set DG_Origen.DataSource = rsOrigen
         EstadoBotones 0, False
         
         If rsOrigen.RecordCount > 0 Then
             CmdAdd.Enabled = True
             CmdAddAll.Enabled = True
         End If
         
         Set rsDestino = New ADODB.Recordset
         
        'Creamos los campos la grilla destino
         rsDestino.Fields.Append rsOrigen.Fields(0).Name, rsOrigen.Fields(0).Type, rsOrigen.Fields(0).DefinedSize
         rsDestino.Fields.Append rsOrigen.Fields(1).Name, rsOrigen.Fields(1).Type, rsOrigen.Fields(1).DefinedSize
         rsDestino.Fields.Append rsOrigen.Fields(2).Name, rsOrigen.Fields(2).Type, rsOrigen.Fields(2).DefinedSize
         rsDestino.Fields.Append rsOrigen.Fields(3).Name, rsOrigen.Fields(3).Type, rsOrigen.Fields(3).DefinedSize
         rsDestino.Open
    If Rs.RecordCount > 0 Then
        CmdAceptar.Enabled = True
        DG_Origen.Caption = "Origen: Carta # " & Trim(txtNumCarta.Text)
        DG_Destino.Caption = "Destino: Carta # " & vNumCarta
    Else
        MsgBox "No existen datos para el número de carta ingresado", vbInformation, "Selección de Colores"
        txtNumCarta.SetFocus
        CmdAceptar.Enabled = False
    End If
    
     Set DG_Destino.DataSource = rsDestino

End Sub

Private Sub EstadoBotones(TIPO As Integer, Valor As Boolean)
Select Case TIPO
    Case 0
        CmdAdd.Enabled = Valor
        CmdAddAll.Enabled = Valor
        CmdDel.Enabled = Valor
        CmdDelAll.Enabled = Valor
        CmdAceptar.Enabled = Valor
    Case 1
        CmdAdd.Enabled = Valor
        CmdAddAll.Enabled = Valor
        CmdDel.Enabled = Not Valor
        CmdDelAll.Enabled = Not Valor
        CmdAceptar.Enabled = Not Valor
End Select
End Sub

Private Sub CmdAceptar_Click()
Dim Rs As New ADODB.Recordset
        
    If rsDestino.RecordCount = 0 Then
        MsgBox "Seleccione algun color", vbInformation, Me.Caption
        Exit Sub
    End If
    Set Rs = New ADODB.Recordset
    Rs.ActiveConnection = cCONNECT
    Rs.CursorLocation = adUseClient
    Rs.CursorType = adOpenStatic
    
    rsDestino.MoveFirst
    If rsDestino.RecordCount > 0 Then
        Do While Not rsDestino.EOF
            If rsDestino.EOF Then Exit Sub
            Rs.Open "EXEC UP_MAN_CARTACOL_DET 'C'," & vNumCarta & ",'" & rsDestino.Fields("Cod_color").Value & "'," _
                    & "'" & rsDestino.Fields("des_color").Value & "'," & rsDestino.Fields("cod_gamcol").Value & "," & rsDestino.Fields("cod_intcol").Value & ",null, " _
                    & "'', '',''"
            rsDestino.MoveNext
        Loop
    End If
CmdCancelar_Click
End Sub

Private Sub CmdAdd_Click()
    
    rsDestino.AddNew
    rsDestino.Fields("COD_color").Value = rsOrigen.Fields("COD_color").Value
    rsDestino.Fields("DES_color").Value = rsOrigen.Fields("DES_color").Value
    rsDestino.Fields("cod_gamcol").Value = rsOrigen.Fields("cod_gamcol").Value
    rsDestino.Fields("cod_intcol").Value = rsOrigen.Fields("cod_intcol").Value

    rsDestino.Update

    rsOrigen.Delete

    If (rsOrigen.RecordCount > 0 And rsDestino.RecordCount = 0) Then EstadoBotones 1, True
    If (rsDestino.RecordCount > 0 And rsOrigen.RecordCount > 0) Then EstadoBotones 0, True

    If rsOrigen.RecordCount = 0 Then EstadoBotones 1, False
End Sub

Private Sub CmdAdd_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then CmdAdd_Click
End Sub

Private Sub CmdAddAll_Click()
  
 If rsOrigen.RecordCount > 0 Then
    rsOrigen.MoveFirst
    While Not rsOrigen.EOF
        rsDestino.AddNew
        rsDestino.Fields("COD_color").Value = rsOrigen.Fields("COD_color").Value
        rsDestino.Fields("DES_color").Value = rsOrigen.Fields("DES_color").Value
        rsDestino.Fields("cod_gamcol").Value = rsOrigen.Fields("cod_gamcol").Value
        rsDestino.Fields("cod_intcol").Value = rsOrigen.Fields("cod_intcol").Value
        rsDestino.Update
        rsOrigen.Delete
        rsOrigen.MoveFirst
    Wend
    EstadoBotones 1, False
 End If
    
End Sub

Private Sub CmdBuscar_Click()
If Trim(txtNumCarta.Text) <> "" Then
    CARGA_DATA
Else
    MsgBox "Ingrese el número de Carta a buscar", vbExclamation, "Carta Color"
    txtNumCarta.SetFocus
End If
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdDel_Click()
If rsDestino.RecordCount > 0 Then
    rsOrigen.AddNew
    rsOrigen.Fields("COD_color").Value = rsDestino.Fields("COD_color").Value
    rsOrigen.Fields("DES_color").Value = rsDestino.Fields("DES_color").Value
    rsOrigen.Fields("cod_gamcol").Value = rsDestino.Fields("cod_gamcol").Value
    rsOrigen.Fields("cod_intcol").Value = rsDestino.Fields("cod_intcol").Value

    rsOrigen.Update

    rsDestino.Delete

    If (rsDestino.RecordCount > 0 And rsOrigen.RecordCount > 0) Then EstadoBotones 0, True
    If (rsOrigen.RecordCount > 0 And rsDestino.RecordCount = 0) Then EstadoBotones 1, False
    If rsDestino.RecordCount = 0 Then EstadoBotones 1, True
End If
End Sub

Private Sub CmdDelAll_Click()

 
 If rsDestino.RecordCount > 0 Then
    rsDestino.MoveFirst
    While Not rsDestino.EOF
        rsOrigen.AddNew
        rsOrigen.Fields("COD_color").Value = rsDestino.Fields("COD_color").Value
        rsOrigen.Fields("DES_color").Value = rsDestino.Fields("DES_color").Value
        rsOrigen.Fields("cod_gamcol").Value = rsDestino.Fields("cod_gamcol").Value
        rsOrigen.Fields("cod_intcol").Value = rsDestino.Fields("cod_intcol").Value
        rsOrigen.Update
        rsDestino.Delete
        rsDestino.MoveFirst
        'rsDestino.MoveNext
    Wend
    EstadoBotones 1, True
 End If

    

End Sub

Private Function grsCopy(ByRef SourceRecordset As ADODB.Recordset, Optional ByVal Records As Long = -1) As ADODB.Recordset

  Dim Rs As ADODB.Recordset
  Dim fld As ADODB.FIELD

  Set Rs = New Recordset
  With Rs
'+++ copio los campos
    For Each fld In SourceRecordset.Fields
      .Fields.Append fld.Name, fld.Type, fld.DefinedSize, fld.Attributes
      .Fields(fld.Name).NumericScale = fld.NumericScale
      .Fields(fld.Name).Precision = fld.Precision
    Next
'--- copio los campos

'+++ copio los valores
    .Open
    While (Not SourceRecordset.EOF) And (Records <> 0)
      .AddNew
      For Each fld In SourceRecordset.Fields
        .Fields(fld.Name).Value = fld.Value
      Next
      .Update
      SourceRecordset.MoveNext
      Records = Records - 1
    Wend
'--- copio los valores
    
'+++ me muevo al inicio del recordset
    If Not (Rs.EOF And Rs.BOF) Then Rs.MoveFirst
'--- me muevo al inicio del recordset

  End With
  Set grsCopy = Rs

End Function

Private Sub Form_Unload(Cancel As Integer)
    Set rsOrigen = Nothing
    Set rsDestino = Nothing
End Sub

Private Sub txtNumCarta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then CmdBuscar.SetFocus
End Sub

Private Sub txtNumCarta_KeyPress(KeyAscii As Integer)
    Call SoloNumeros(txtNumCarta, KeyAscii, False, 0)
End Sub

Private Sub txtNumCarta_LostFocus()
    If Trim(txtNumCarta.Text) = "" Then Exit Sub
        If DevuelveCampo("select count(*) from LB_CARTACOL_DG where corr_carta=" & Trim(txtNumCarta.Text) & " and tip_carta='" & Trim(vTipoCarta) & "'", cCONNECT) = 0 Then
            MsgBox "El tipo de carta no coincide o la carta no existe", vbInformation, Me.Caption
            txtNumCarta.Text = ""
            txtNumCarta.SetFocus
        End If
End Sub
