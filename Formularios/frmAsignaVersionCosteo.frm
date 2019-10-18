VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Begin VB.Form frmAsignaVersionCosteo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Asigna Costeo-Version"
   ClientHeight    =   4395
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6960
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4395
   ScaleWidth      =   6960
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1440
      TabIndex        =   12
      Top             =   3720
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmAsignaVersionCosteo.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame2 
      Height          =   1335
      Left            =   120
      TabIndex        =   7
      Top             =   2160
      Width           =   6735
      Begin VB.TextBox TxtCod_Version 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2880
         TabIndex        =   14
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox TxtNum_Cotizacion 
         Height          =   285
         Left            =   1920
         TabIndex        =   13
         Top             =   840
         Width           =   975
      End
      Begin VB.TextBox TxtDes_EstPro 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2880
         TabIndex        =   11
         Top             =   480
         Width           =   3495
      End
      Begin VB.TextBox TxtCod_EstPro 
         Height          =   285
         Left            =   1920
         TabIndex        =   0
         Top             =   480
         Width           =   975
      End
      Begin VB.Label Label5 
         Caption         =   "Alternativa :"
         Height          =   255
         Left            =   960
         TabIndex        =   10
         Top             =   860
         Width           =   975
      End
      Begin VB.Label Label4 
         Caption         =   "Estilo :"
         Height          =   255
         Left            =   960
         TabIndex        =   9
         Top             =   500
         Width           =   615
      End
      Begin VB.Label Label3 
         Caption         =   "Modificar A :"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   6735
      Begin VB.TextBox TxtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   840
         TabIndex        =   4
         Text            =   "Text1"
         Top             =   240
         Width           =   3135
      End
      Begin VB.TextBox TxtCod_OrdPro 
         Enabled         =   0   'False
         Height          =   285
         Left            =   5520
         TabIndex        =   3
         Text            =   "Text2"
         Top             =   240
         Width           =   1095
      End
      Begin GridEX20.GridEX gexVerCos 
         Height          =   975
         Left            =   120
         TabIndex        =   2
         Top             =   720
         Width           =   6495
         _ExtentX        =   11456
         _ExtentY        =   1720
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         GridLineStyle   =   2
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         GridLines       =   0
         BackColorBkg    =   -2147483624
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmAsignaVersionCosteo.frx":00DC
         Column(2)       =   "frmAsignaVersionCosteo.frx":01A4
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmAsignaVersionCosteo.frx":0248
         FormatStyle(2)  =   "frmAsignaVersionCosteo.frx":0380
         FormatStyle(3)  =   "frmAsignaVersionCosteo.frx":0430
         FormatStyle(4)  =   "frmAsignaVersionCosteo.frx":04E4
         FormatStyle(5)  =   "frmAsignaVersionCosteo.frx":05BC
         FormatStyle(6)  =   "frmAsignaVersionCosteo.frx":0674
         ImageCount      =   0
         PrinterProperties=   "frmAsignaVersionCosteo.frx":0754
      End
      Begin VB.Label Label1 
         Caption         =   "Fabrica :"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "O.P.:"
         Height          =   255
         Left            =   5040
         TabIndex        =   5
         Top             =   240
         Width           =   495
      End
   End
End
Attribute VB_Name = "frmAsignaVersionCosteo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public vCod_Fabrica As String
Public vCod_OrdPro As String

Public Codigo As String
Public Descripcion As String
Dim StrSql As String

Private Sub Form_Load()
    StrSql = "select Titulo_Abr_Orden from tg_control"
    Label2.Caption = DevuelveCampo(StrSql, cCONNECT)
    
    StrSql = "select Nom_Fabrica from tg_fabrica where cod_fabrica='" & vCod_Fabrica & "'"
    TxtNom_Fabrica.Text = DevuelveCampo(StrSql, cCONNECT)
    
    TxtCod_OrdPro.Text = vCod_OrdPro
    
    StrSql = "exec SM_MUESTRA_DATOS_VERSION_COSTEO_ASIGNADA '" & vCod_Fabrica & "','" & vCod_OrdPro & "'"
    Set gexVerCos.ADORecordset = CargarRecordSetDesconectado(StrSql, cCONNECT)
    
    StrSql = "exec sm_extrae_estilo_costeo '" & vCod_Fabrica & "','" & vCod_OrdPro & "'"
    TxtCod_EstPro.Text = Trim(DevuelveCampo(StrSql, cCONNECT))
    
    If Trim(TxtCod_EstPro.Text) <> "" Then
        TxtDes_EstPro.Text = DevuelveCampo("select rtrim(Des_estpro) from es_estpro where Cod_EstPro='" & Format(TxtCod_EstPro, "#00000") & "'", cCONNECT)
    End If
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Call SALVAR_DATOS
            Unload Me
        Case "ELIMINAR"
            If Me.gexVerCos.RowCount = 0 Then
                MsgBox "Aun no se ha asignado ninguna Version", vbInformation, Me.Caption
                Exit Sub
            End If
            If (MsgBox("Desea Eliminar el Registro", vbYesNo, "Confirmacion")) = vbYes Then
                StrSql = "up_man_es_ordpro_cotizacionasignada 'E','" & vCod_Fabrica & "','" & vCod_OrdPro & "'," & gexVerCos.Value(gexVerCos.Columns("NUM_SOLICITUD_CONS").Index) & ",'" & Trim(TxtCod_EstPro.Text) & "','" & gexVerCos.Value(gexVerCos.Columns("COD_VERSION").Index) & "'"
                Call ExecuteSQL(cCONNECT, StrSql)
                
                StrSql = "exec SM_MUESTRA_DATOS_VERSION_COSTEO_ASIGNADA '" & vCod_Fabrica & "','" & vCod_OrdPro & "'"
                Set gexVerCos.ADORecordset = CargarRecordSetDesconectado(StrSql, cCONNECT)
            End If
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub TxtCod_EstPro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(TxtCod_EstPro.Text) = "" Then
            MsgBox "Ingrese el Codigo de Estilo", vbInformation, Me.Caption
        Else
            StrSql = "select count(*) from es_estpro where cod_estpro='" & Format(Trim(TxtCod_EstPro.Text), "#00000") & "'"
            If DevuelveCampo(StrSql, cCONNECT) > 0 Then
                StrSql = "select cod_estpro from es_estpro where cod_estpro='" & Format(Trim(TxtCod_EstPro.Text), "#00000") & "'"
                TxtCod_EstPro.Text = DevuelveCampo(StrSql, cCONNECT)
                TxtDes_EstPro.Text = DevuelveCampo("select rtrim(Des_estpro) from es_estpro where Cod_EstPro='" & Format(TxtCod_EstPro, "#00000") & "'", cCONNECT)
                TxtNum_Cotizacion.SetFocus
            Else
                MsgBox "Codigo no existe", vbInformation, Me.Caption
            End If
        End If
    Else
        Call SoloNumeros(TxtCod_EstPro, KeyAscii, False)
    End If
End Sub

Private Sub TxtNum_Cotizacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(TxtCod_EstPro.Text) = "" Then
            MsgBox "Seleccion primero el Codigo de estilo", vbInformation, Me.Caption
            TxtCod_EstPro.SetFocus
            Exit Sub
        End If
    
        Dim oTipo As New frmBusqGeneral
        Set oTipo.oParent = Me
        oTipo.sQuery = "EXEC SM_MUESTRA_COTIZACIONES_POR_ESTILO '" & Format(TxtCod_EstPro, "#00000") & "'"
        oTipo.Cargar_Datos
        oTipo.Show 1
        If Codigo <> "" Then
            TxtNum_Cotizacion.Text = Codigo
            TxtCod_Version.Text = Descripcion
            Me.FunctButt1.SetFocus
        End If
        Set oTipo = Nothing
   
    End If
End Sub

Sub SALVAR_DATOS()
On Error GoTo hand

If Trim(TxtCod_EstPro.Text) = "" Then
    MsgBox "Seleccione el Estilo", vbInformation, Me.Caption
    TxtCod_EstPro.SetFocus
    Exit Sub
End If

If Trim(TxtCod_EstPro.Text) = "" Then
    MsgBox "Seleccione la Cotizacion y la Version", vbInformation, Me.Caption
    TxtNum_Cotizacion.SetFocus
    Exit Sub
End If

StrSql = "up_man_es_ordpro_cotizacionasignada 'M','" & vCod_Fabrica & "','" & vCod_OrdPro & "'," & Trim(TxtNum_Cotizacion.Text) & ",'" & Trim(TxtCod_EstPro.Text) & "','" & Trim(TxtCod_Version.Text) & "'"
Call ExecuteSQL(cCONNECT, StrSql)

Exit Sub
hand:
ErrorHandler Err, "SALVAR_DATOS"
End Sub

