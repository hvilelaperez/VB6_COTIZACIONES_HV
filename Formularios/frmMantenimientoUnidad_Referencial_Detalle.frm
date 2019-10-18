VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmMantenimientoUnidad_Referencial_Detalle 
   Caption         =   "Detalle Purchase Order - Consolidacion Exportaciones"
   ClientHeight    =   4365
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10485
   LinkTopic       =   "Form1"
   ScaleHeight     =   4365
   ScaleWidth      =   10485
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   3615
      Left            =   165
      TabIndex        =   1
      Top             =   60
      Width           =   10170
      Begin GridEX20.GridEX GridEX1 
         Height          =   3255
         Left            =   180
         TabIndex        =   2
         Top             =   210
         Width           =   9885
         _ExtentX        =   17436
         _ExtentY        =   5741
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
         Column(1)       =   "frmMantenimientoUnidad_Referencial_Detalle.frx":0000
         Column(2)       =   "frmMantenimientoUnidad_Referencial_Detalle.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmMantenimientoUnidad_Referencial_Detalle.frx":016C
         FormatStyle(2)  =   "frmMantenimientoUnidad_Referencial_Detalle.frx":02A4
         FormatStyle(3)  =   "frmMantenimientoUnidad_Referencial_Detalle.frx":0354
         FormatStyle(4)  =   "frmMantenimientoUnidad_Referencial_Detalle.frx":0408
         FormatStyle(5)  =   "frmMantenimientoUnidad_Referencial_Detalle.frx":04E0
         FormatStyle(6)  =   "frmMantenimientoUnidad_Referencial_Detalle.frx":0598
         ImageCount      =   0
         PrinterProperties=   "frmMantenimientoUnidad_Referencial_Detalle.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   495
      Left            =   4665
      TabIndex        =   0
      Top             =   3765
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   873
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~1~~0~Falso~Falso~&Salir~"
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmMantenimientoUnidad_Referencial_Detalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public scliente    As String, SFECHA As Date, Sop As String
Dim strSQL As String
Public Saccion As String



Private Sub Form_Load()

Dim sSeguridad  As String
'sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
'FunctButt1.FunctionsUser = sSeguridad

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
        
    Case "SALIR"
        Unload Me

End Select
End Sub
Public Sub mostrar()
On Error GoTo Fin

   strSQL = "tg_sm_muestra_Puord_Bitacora_Consolidaciones_Exportaciones '" & scliente & "','" & Sop & "'"

   Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
'   GridEX1.Columns("Operacion").Width = 1500
'   GridEX1.Columns("Operacion").Caption = "Operacion"
'   GridEX1.Columns("Nombre_Variante").Width = 3000
'   GridEX1.Columns("Nombre_Variante").Caption = "Nombre Variante"
'   GridEX1.Columns("Maquina").Width = 1000
'   GridEX1.Columns("Maquina").Caption = "Maquina"
'   GridEX1.Columns("Tie_Std_Min").Width = 1000
'   GridEX1.Columns("Tie_Std_Min").Caption = "Tie Std Min"
'   GridEX1.Columns("Num_Prendas").Width = 1000
'   GridEX1.Columns("Num_Prendas").Caption = "Num Prendas"
'   GridEX1.Columns("OP").Width = 1000
'   GridEX1.Columns("OP").Caption = "OP"
'   GridEX1.Columns("Estilo_Propio").Width = 1000
'   GridEX1.Columns("Estilo_Propio").Caption = "Estilo Propio"
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



