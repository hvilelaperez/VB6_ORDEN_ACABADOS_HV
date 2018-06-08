VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmGrupoHabilitado 
   Caption         =   "Grupos de Habilitados"
   ClientHeight    =   5385
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10830
   LinkTopic       =   "Form1"
   ScaleHeight     =   5385
   ScaleWidth      =   10830
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexLista 
      Height          =   4605
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   10650
      _ExtentX        =   18785
      _ExtentY        =   8123
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmGrupoHabilitado.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmGrupoHabilitado.frx":031A
      Column(2)       =   "frmGrupoHabilitado.frx":03E2
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmGrupoHabilitado.frx":0486
      FormatStyle(2)  =   "frmGrupoHabilitado.frx":05BE
      FormatStyle(3)  =   "frmGrupoHabilitado.frx":066E
      FormatStyle(4)  =   "frmGrupoHabilitado.frx":0722
      FormatStyle(5)  =   "frmGrupoHabilitado.frx":07FA
      FormatStyle(6)  =   "frmGrupoHabilitado.frx":08B2
      ImageCount      =   1
      ImagePicture(1) =   "frmGrupoHabilitado.frx":0992
      PrinterProperties=   "frmGrupoHabilitado.frx":0CAC
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2288
      TabIndex        =   1
      Top             =   4770
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   900
      Custom          =   $"frmGrupoHabilitado.frx":0E84
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmGrupoHabilitado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varNum_SecOrd As String
Public VARORDCORTE As String


Public Sub CARGA_GRID()
    Strsql = "EXEC CF_MUESTRA_ORDPRO_GRUPOS_HABILITADO '" & Me.varCod_Fabrica & "','" & varCod_OrdPro & "','" & varNum_SecOrd & "'"
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
    CONFIGURAR_GRID
End Sub

Public Sub CONFIGURAR_GRID()
    Me.gexLista.Columns("GRUPO").Width = 1500
    Me.gexLista.Columns("FEC_CREACION").Width = 2000
    Me.gexLista.Columns("OBSERVACION").Width = 5000
    Me.gexLista.Columns("fLG_STATUS_AVIOS").Width = 1500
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
    frmAddGrupo_Habilitado.sGrupo = ""
    frmAddGrupo_Habilitado.Label1.Visible = True
    frmAddGrupo_Habilitado.txtObservacion.Visible = True
    frmAddGrupo_Habilitado.CargarPaquetes
    frmAddGrupo_Habilitado.Show vbModal
    CARGA_GRID
Case "VERPAQ"
    If gexLista.RowCount = 0 Then Exit Sub
    Load frmVerPaquetes
    frmVerPaquetes.varCod_Fabrica = varCod_Fabrica
    frmVerPaquetes.varCod_OrdPro = varCod_OrdPro
    frmVerPaquetes.varNum_SecOrd = varNum_SecOrd
    
    frmVerPaquetes.varGrupo = gexLista.Value(gexLista.Columns("GRUPO").Index)
    frmVerPaquetes.CARGA_GRID
    frmVerPaquetes.Show vbModal
    CARGA_GRID
Case "VERAVIOS"
    If gexLista.RowCount = 0 Then Exit Sub
    Load frmVerAvios
    frmVerAvios.varCod_Fabrica = varCod_Fabrica
    frmVerAvios.varCod_OrdPro = varCod_OrdPro
    frmVerAvios.varNum_SecOrd = varNum_SecOrd
    Set frmVerAvios.oParent = Me
    frmVerAvios.varObservacion = gexLista.Value(gexLista.Columns("observacion").Index)
    frmVerAvios.varGrupo = gexLista.Value(gexLista.Columns("GRUPO").Index)
    frmVerAvios.VARORDCORTE = VARORDCORTE
    frmVerAvios.CARGA_GRID
    frmVerAvios.Show vbModal
Case "IMPRIMIR"
        If gexLista.RowCount = 0 Then Exit Sub
        Load frmRepOrdProAviosGrupos
        frmRepOrdProAviosGrupos.varCod_Fabrica = varCod_Fabrica
        frmRepOrdProAviosGrupos.varOrden = varCod_OrdPro
        frmRepOrdProAviosGrupos.varSec = varNum_SecOrd
        frmRepOrdProAviosGrupos.sFlg_Status_Ticket = gexLista.Value(gexLista.Columns("fLG_STATUS_AVIOS").Index)
        frmRepOrdProAviosGrupos.sGrupo = gexLista.Value(gexLista.Columns("GRUPO").Index)
        frmRepOrdProAviosGrupos.sDesGrupo = gexLista.Value(gexLista.Columns("OBSERVACION").Index)
        frmRepOrdProAviosGrupos.STIPO = 1
        frmRepOrdProAviosGrupos.Show 1
        Set frmRepOrdProAviosGrupos = Nothing
Case "APROBADO"
        If gexLista.RowCount = 0 Then Exit Sub
        Load frmRepOrdProAviosGrupos
        frmRepOrdProAviosGrupos.varCod_Fabrica = varCod_Fabrica
        frmRepOrdProAviosGrupos.varOrden = varCod_OrdPro
        frmRepOrdProAviosGrupos.varSec = varNum_SecOrd
        frmRepOrdProAviosGrupos.sFlg_Status_Ticket = gexLista.Value(gexLista.Columns("fLG_STATUS_AVIOS").Index)
        frmRepOrdProAviosGrupos.sGrupo = gexLista.Value(gexLista.Columns("GRUPO").Index)
        frmRepOrdProAviosGrupos.sDesGrupo = gexLista.Value(gexLista.Columns("OBSERVACION").Index)
        frmRepOrdProAviosGrupos.STIPO = 2
        frmRepOrdProAviosGrupos.Show 1
        Set frmRepOrdProAviosGrupos = Nothing
Case "SALIR"
    Unload Me
End Select
End Sub
