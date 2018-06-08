VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmVerAvios 
   Caption         =   "Ver Avios"
   ClientHeight    =   5265
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9795
   LinkTopic       =   "Form1"
   ScaleHeight     =   5265
   ScaleWidth      =   9795
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexLista 
      Height          =   4605
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9750
      _ExtentX        =   17198
      _ExtentY        =   8123
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmVerAvios.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmVerAvios.frx":031A
      Column(2)       =   "frmVerAvios.frx":03E2
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmVerAvios.frx":0486
      FormatStyle(2)  =   "frmVerAvios.frx":05BE
      FormatStyle(3)  =   "frmVerAvios.frx":066E
      FormatStyle(4)  =   "frmVerAvios.frx":0722
      FormatStyle(5)  =   "frmVerAvios.frx":07FA
      FormatStyle(6)  =   "frmVerAvios.frx":08B2
      ImageCount      =   1
      ImagePicture(1) =   "frmVerAvios.frx":0992
      PrinterProperties=   "frmVerAvios.frx":0CAC
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1770
      TabIndex        =   1
      Top             =   4680
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   900
      Custom          =   $"frmVerAvios.frx":0E84
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmVerAvios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varNum_SecOrd As String
Public VarNum_numerado As String
Public varObservacion As String
Public varGrupo As String
Public VARORDCORTE As String
Public oParent As Object

Sub CARGA_GRID()
    Strsql = "EXEC UP_SEL_CF_ORDPRO_GRUPOS_HABILITADO_AVIOS '" & Me.varCod_Fabrica & "','" & varCod_OrdPro & "','" & varNum_SecOrd & "','" & varGrupo & "','T'"
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
    CONFIGURAR_GRID
End Sub

Public Sub CONFIGURAR_GRID()

    Me.gexLista.Columns("Cod_Fabrica").Visible = False
    Me.gexLista.Columns("Cod_OrdPro").Visible = False
    
    Me.gexLista.Columns("Num_SecOrd").Visible = False
    Me.gexLista.Columns("Cod_Item").Visible = False
    Me.gexLista.Columns("Des_Item").Visible = False
    Me.gexLista.Columns("Cod_Comb").Visible = False
    Me.gexLista.Columns("Des_Comb").Visible = False
    Me.gexLista.Columns("Cod_Color").Visible = False
    Me.gexLista.Columns("DES_COLOR").Visible = False
    Me.gexLista.Columns("Cod_Medida").Visible = False
    Me.gexLista.Columns("Descripcion").Visible = False
    
    Me.gexLista.Columns("GRUPO").Width = 500

    Me.gexLista.Columns("ITEM").Caption = "Avios"
    Me.gexLista.Columns("ITEM").Width = 2500
    Me.gexLista.Columns("Cod_UniMed").Caption = "U.M."
    Me.gexLista.Columns("Cod_UniMed").Width = 500
    Me.gexLista.Columns("COMBINACION").Caption = "Combinación"
    Me.gexLista.Columns("COMBINACION").Width = 1500
    Me.gexLista.Columns("COLOR").Caption = "Color"
    Me.gexLista.Columns("COLOR").Width = 1500
    Me.gexLista.Columns("MEDIDA").Caption = "Medida"
    Me.gexLista.Columns("MEDIDA").Width = 1500
    Me.gexLista.Columns("Cod_Estcli").Caption = "Est. Cliente"
    Me.gexLista.Columns("Cod_Estcli").Width = 1000
    Me.gexLista.Columns("Cod_Destino").Caption = "Destino"
    Me.gexLista.Columns("Cod_Destino").Width = 1000
    Me.gexLista.Columns("Can_Requerida").Caption = "Cant. Req"
    Me.gexLista.Columns("Can_Requerida").Width = 1500
    Me.gexLista.Columns("Can_Entregada").Caption = "Cant. Ent"
    Me.gexLista.Columns("Can_Entregada").Width = 1500
    Me.gexLista.Columns("Fec_1ra_Entrega").Caption = "F. 1era Entrega"
    Me.gexLista.Columns("Fec_1ra_Entrega").Width = 1000
    Me.gexLista.Columns("Fec_Ult_Entrega").Caption = "F. Ult. Entrega"
    Me.gexLista.Columns("Fec_Ult_Entrega").Width = 1000

End Sub


Private Sub Form_Load()
    Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    
    'Me.FunctBuscar.FunctionsUser = sSeguridad
    Me.FunctButt1.FunctionsUser = sSeguridad

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Dim Strsql As String

Case "GENERAR"
            Strsql = "SELECT COUNT(*) FROM CF_ORDPRO_GRUPOS_HABILITADO WHERE Cod_Fabrica = '" & Me.varCod_Fabrica & "' AND Cod_OrdPro = '" & Me.varCod_OrdPro & "' AND Num_SecOrd = '" & Me.varNum_SecOrd & "' AND Flg_Status_Avios = 'E'"
            If DevuelveCampo(Strsql, cCONNECT) = 0 Then
                Call Me.EXPLOSION_DATOS
                Call Me.CARGA_GRID
                Call oParent.CARGA_GRID
            Else
                MsgBox "La Orden de Produccion ya se encuentra explosionada. Sirvase verificar", vbInformation, "Mensaje"
                Exit Sub
            End If
Case "REVERTIR"
'            Strsql = "SELECT COUNT(*) FROM CF_ORDPRO WHERE Cod_Fabrica = '" & Me.varCod_Fabrica & "' AND Cod_OrdPro = '" & Me.varCod_OrdPro & "' AND Num_SecOrd = '" & Me.varNum_SecOrd & "' AND Flg_Status_Avios = 'P'"
'            If DevuelveCampo(Strsql, cCONNECT) = 0 Then
                Call Me.REVERSION_DATOS
                Call Me.CARGA_GRID
'                Call oParent.BUSCAR
'            Else
'                MsgBox "La Orden de Produccion no se encuentra explosionada. Sirvase verificar", vbInformation, "Mensaje"
'                Exit Sub
'            End If

    
Case "IMPRIMIR"
    Call Reporte
    
Case "APROBADO"
    Call Reporte1
    
Case "SALIR"
    Unload Me
End Select
End Sub

Sub EXPLOSION_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    'Con.ConnectionString = cCONNECT
    Con.Open cCONNECT
    Con.CommandTimeout = 1800
    
        Con.BeginTrans

        Strsql = "EXEC UP_GENERA_REQ_AVIOS_ORDEN_GRUPO '" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varNum_SecOrd & "','" & _
        Me.varGrupo & "','" & _
        vusu & "'"
        
        Con.Execute Strsql
       
        Con.CommitTrans
        
        MsgBox "La explosión de datos se realizó con éxito.", vbInformation, "Mensaje"
            
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub

Sub REVERSION_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans

        Strsql = "EXEC UP_REVIERTE_REQ_AVIOS_ORDEN_GRUPO '" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varNum_SecOrd & "','" & _
        Me.varGrupo & "'"
        Con.Execute Strsql
       
        Con.CommitTrans
        
        MsgBox "La reversión de datos se realizó con éxito", vbInformation, "Mensaje"
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub


Public Sub Reporte()
On Error GoTo ErrorImpresion
    Dim oo As Object
    Set oo = CreateObject("excel.application")
    'oo.Workbooks.Open App.Path & "\RptCfOrdProAvios.xlt"
    oo.Workbooks.Open vRuta & "\RptCfOrdProAvios_grupo.xlt"
    oo.Visible = True
    'If Me.optCliTem.Value Then
        oo.Run "REPORTE", Me.varCod_Fabrica, Me.varCod_OrdPro, Me.varNum_SecOrd, Me.varCod_OrdPro, Me.varNum_SecOrd, Me.varCod_OrdPro, Me.VarNum_numerado, Me.varObservacion, cCONNECT, Me.gexLista.Value(gexLista.Columns("grupo").Index), Me.VARORDCORTE
    'Else
    'oo.Run "REPORTE", Me.txtCod_EstPro.Text, gexLista.Value(gexLista.Columns("Cod_Variante_Tarifado").Index), Me.txtCod_EstPro.Text & "-" & Me.txtDes_EstPro.Text, gexLista.Value(gexLista.Columns("Cod_Variante_Tarifado").Index) & "-" & gexLista.Value(gexLista.Columns("Des_Tarifado").Index), vusu, cConnect
    'End If
    Screen.MousePointer = vbNormal
    oo.Visible = True
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de OrdPro de Avios " & err.Description, vbCritical, "Impresion"
End Sub


Public Sub Reporte1()
On Error GoTo ErrorImpresion
    Dim oo As Object
    Set oo = CreateObject("excel.application")
    'oo.Workbooks.Open App.Path & "\RptCfOrdProAvios.xlt"
    oo.Workbooks.Open vRuta & "\RptCfOrdProAvios_grupo1.xlt"
    oo.Visible = True
    'If Me.optCliTem.Value Then
        oo.Run "REPORTE", Me.varCod_Fabrica, Me.varCod_OrdPro, Me.varNum_SecOrd, Me.varCod_OrdPro, Me.varNum_SecOrd, Me.varCod_OrdPro, Me.VarNum_numerado, Me.varObservacion, cCONNECT, Me.gexLista.Value(gexLista.Columns("grupo").Index), Me.VARORDCORTE
    'Else
    'oo.Run "REPORTE", Me.txtCod_EstPro.Text, gexLista.Value(gexLista.Columns("Cod_Variante_Tarifado").Index), Me.txtCod_EstPro.Text & "-" & Me.txtDes_EstPro.Text, gexLista.Value(gexLista.Columns("Cod_Variante_Tarifado").Index) & "-" & gexLista.Value(gexLista.Columns("Des_Tarifado").Index), vusu, cConnect
    'End If
    Screen.MousePointer = vbNormal
    oo.Visible = True
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de OrdPro de Avios " & err.Description, vbCritical, "Impresion"
End Sub
