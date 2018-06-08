VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmVerPaquetes 
   Caption         =   "Ver Paquetes"
   ClientHeight    =   5250
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10560
   LinkTopic       =   "Form1"
   ScaleHeight     =   5250
   ScaleWidth      =   10560
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexLista 
      Height          =   4605
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10500
      _ExtentX        =   18521
      _ExtentY        =   8123
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmVerPaquetes.frx":0000
      DataMode        =   1
      BackColorBkg    =   -2147483639
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmVerPaquetes.frx":031A
      Column(2)       =   "frmVerPaquetes.frx":03E2
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmVerPaquetes.frx":0486
      FormatStyle(2)  =   "frmVerPaquetes.frx":05BE
      FormatStyle(3)  =   "frmVerPaquetes.frx":066E
      FormatStyle(4)  =   "frmVerPaquetes.frx":0722
      FormatStyle(5)  =   "frmVerPaquetes.frx":07FA
      FormatStyle(6)  =   "frmVerPaquetes.frx":08B2
      ImageCount      =   1
      ImagePicture(1) =   "frmVerPaquetes.frx":0992
      PrinterProperties=   "frmVerPaquetes.frx":0CAC
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3600
      TabIndex        =   1
      Top             =   4710
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmVerPaquetes.frx":0E84
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmVerPaquetes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varNum_SecOrd As String
Public varGrupo As String

Sub CARGA_GRID()
    Strsql = "EXEC CF_MUESTRA_ORDPRO_GRUPOS_HABILITADO_PAQ '" & Me.varCod_Fabrica & "','" & varCod_OrdPro & "','" & varNum_SecOrd & "','" & varGrupo & "'"
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
End Sub

Private Sub Form_Load()
    Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    
    'Me.FunctBuscar.FunctionsUser = sSeguridad
    Me.FunctButt1.FunctionsUser = sSeguridad

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    Load frmAddGrupo_Habilitado
    frmAddGrupo_Habilitado.sCod_Fabrica = varCod_Fabrica
    frmAddGrupo_Habilitado.sCod_OrdPro = varCod_OrdPro
    frmAddGrupo_Habilitado.sNUm_SecOrd = varNum_SecOrd
    frmAddGrupo_Habilitado.CargarPaquetes
    frmAddGrupo_Habilitado.sGrupo = varGrupo
    frmAddGrupo_Habilitado.Label1.Visible = False
    frmAddGrupo_Habilitado.txtObservacion.Visible = False
    frmAddGrupo_Habilitado.Show vbModal
    CARGA_GRID
Case "ELIMINAR"
    If MsgBox("¿Seguro que desea eliminar?", vbYesNo, "Mensaje del Sistema") = vbNo Then Exit Sub
    Eliminar
    CARGA_GRID
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Eliminar()
On Error GoTo errores
Dim ssql As String
    ssql = "CF_MAN_ORDPRO_GRUPOS_HABILITADO_PAQ '$','$','$','$',$,'$'"
    ssql = VBsprintf(ssql, "D", varCod_Fabrica, varCod_OrdPro, varNum_SecOrd, varGrupo, gexLista.Value(gexLista.Columns("NUM_PAQUETE").Index))
    ExecuteCommandSQL cCONNECT, ssql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

Exit Sub

errores:
    errores err.Number
End Sub

