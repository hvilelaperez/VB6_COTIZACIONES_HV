VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm_MuesVar 
   Caption         =   "Muestra de Variantes"
   ClientHeight    =   4485
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7530
   LinkTopic       =   "Form1"
   ScaleHeight     =   4485
   ScaleWidth      =   7530
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   2040
      TabIndex        =   2
      Top             =   2520
      Width           =   3375
      Begin VB.CommandButton cmdcancelar 
         Caption         =   "Cancelar"
         Height          =   375
         Left            =   1800
         TabIndex        =   6
         Top             =   1200
         Width           =   1335
      End
      Begin VB.CommandButton cmdaceptar 
         Caption         =   "Aceptar"
         Height          =   375
         Left            =   240
         TabIndex        =   5
         Top             =   1200
         Width           =   1335
      End
      Begin VB.TextBox txt_nombre 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         MaxLength       =   27
         TabIndex        =   4
         Top             =   600
         Width           =   3135
      End
      Begin VB.Label Label1 
         Caption         =   "Nombre de la Hoja:"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   360
         Width           =   1455
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1710
      Left            =   6240
      TabIndex        =   1
      Top             =   120
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   3016
      Custom          =   $"Frm_MuesVar.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4215
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6015
      _ExtentX        =   10610
      _ExtentY        =   7435
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_MuesVar.frx":00DE
      Column(2)       =   "Frm_MuesVar.frx":01A6
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_MuesVar.frx":024A
      FormatStyle(2)  =   "Frm_MuesVar.frx":0382
      FormatStyle(3)  =   "Frm_MuesVar.frx":0432
      FormatStyle(4)  =   "Frm_MuesVar.frx":04E6
      FormatStyle(5)  =   "Frm_MuesVar.frx":05BE
      FormatStyle(6)  =   "Frm_MuesVar.frx":0676
      ImageCount      =   0
      PrinterProperties=   "Frm_MuesVar.frx":0756
   End
End
Attribute VB_Name = "Frm_MuesVar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public vNum_Solicitud_Cons As String
Public SID As String

Sub Buscar()
Dim strSQL As String
strSQL = "TG_COTIZACIONES_MUESTRA_VARIANTES '" & vNum_Solicitud_Cons & "'"
Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

Me.GridEX1.Columns("cod_variante").Caption = "VARIANTE"
Me.GridEX1.Columns("Nom_hoja").Caption = "NOMBRE HOJA"
Me.GridEX1.Columns("Nom_hoja").Width = 2000
End Sub

Private Sub cmdaceptar_Click()
Dim strSQL As String
Dim vCod_Variante As String
Dim vNom_Hoja As String
On Error GoTo Fall
SID = Me.txt_nombre.Text
vCod_Variante = Me.GridEX1.Value(Me.GridEX1.Columns("cod_variante").Index)
vNom_Hoja = Trim(Me.txt_nombre.Text)
strSQL = "TG_COTIZACIONES_MODIF_NOMBRE_VARIANTE " & vNum_Solicitud_Cons & "," & vCod_Variante & ",'" & vNom_Hoja & "'"

    ExecuteSQL cCONNECT, strSQL
    MsgBox "PROCESO CONCLUYO SATISFACTORIAMENTE", vbOKOnly
    Me.Frame1.Visible = False
    Call Buscar
    Call GridEX1.Find(Me.GridEX1.Columns("Nom_hoja").Index, jgexEqual, SID)
Exit Sub
Fall:
MsgBox Err.Description
End Sub

Private Sub cmdcancelar_Click()
Me.txt_nombre.Text = ""
Me.Frame1.Visible = False

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "SALIR"
        Unload Me
    Case "MODIFICAR"
        Me.Frame1.Visible = True
        Me.txt_nombre.Text = Me.GridEX1.Value(Me.GridEX1.Columns("Nom_hoja").Index)
        Me.txt_nombre.SetFocus
    Case "ELIMINAR"
        If MsgBox("Seguro que Desea Eliminar Variante", vbYesNo, "Mensaje del Sistemas") = vbYes Then
            Eliminar_Variante
            Call Buscar
        End If
End Select
End Sub

Private Sub txt_nombre_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Me.cmdaceptar.SetFocus
End If
End Sub

Sub Eliminar_Variante()
Dim strSQL As String
Dim vCod_Variante As String
On Error GoTo Fall
vCod_Variante = Me.GridEX1.Value(Me.GridEX1.Columns("cod_variante").Index)
strSQL = "TG_COTIZACIONES_ELIMINA_VARIANTE '" & vNum_Solicitud_Cons & "','" & vCod_Variante & "'"
ExecuteSQL cCONNECT, strSQL
Exit Sub
Fall:
    MsgBox Err.Description
End Sub
