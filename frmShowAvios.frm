VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowAvios 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Avios de Orden de Confección"
   ClientHeight    =   8175
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12015
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8175
   ScaleWidth      =   12015
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   7785
      Left            =   22
      TabIndex        =   4
      Top             =   0
      Width           =   11970
      Begin VB.Frame frmCortesXHabDesp 
         Caption         =   "Reporte Control Habilitado/Despacho Avios "
         Height          =   1935
         Left            =   3480
         TabIndex        =   3
         Top             =   2520
         Width           =   4575
         Begin FunctionsButtons.FunctButt FunctButt2 
            Height          =   510
            Left            =   960
            TabIndex        =   2
            Top             =   1200
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"frmShowAvios.frx":0000
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
         Begin VB.OptionButton optPorDespachar 
            Caption         =   "Por Despachar"
            Height          =   375
            Left            =   720
            TabIndex        =   0
            Top             =   720
            Width           =   2895
         End
         Begin VB.OptionButton optPorHabilitar 
            Caption         =   "Por Habilitar"
            Height          =   255
            Left            =   720
            TabIndex        =   1
            Top             =   360
            Width           =   3135
         End
      End
      Begin VB.TextBox txtNum_Numerado 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   4230
         TabIndex        =   13
         Top             =   555
         Width           =   1485
      End
      Begin VB.TextBox txtCo_CodOrdPro 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1545
         TabIndex        =   12
         Top             =   570
         Width           =   1215
      End
      Begin VB.TextBox txtNum_SecOrd 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   4230
         TabIndex        =   8
         Top             =   225
         Width           =   1485
      End
      Begin VB.TextBox txtCod_OrdPro 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1545
         TabIndex        =   6
         Top             =   240
         Width           =   1215
      End
      Begin GridEX20.GridEX gexLista 
         Height          =   6165
         Left            =   120
         TabIndex        =   9
         Top             =   960
         Width           =   10395
         _ExtentX        =   18336
         _ExtentY        =   10874
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmShowAvios.frx":0099
         Column(2)       =   "frmShowAvios.frx":0161
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmShowAvios.frx":0205
         FormatStyle(2)  =   "frmShowAvios.frx":033D
         FormatStyle(3)  =   "frmShowAvios.frx":03ED
         FormatStyle(4)  =   "frmShowAvios.frx":04A1
         FormatStyle(5)  =   "frmShowAvios.frx":0579
         FormatStyle(6)  =   "frmShowAvios.frx":0631
         ImageCount      =   0
         PrinterProperties=   "frmShowAvios.frx":0711
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   6855
         Left            =   10560
         TabIndex        =   10
         Top             =   240
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   12091
         Custom          =   $"frmShowAvios.frx":08E9
         Orientacion     =   1
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1300
         ControlHeigth   =   560
         ControlSeparator=   10
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Nro Numerado"
         Height          =   195
         Left            =   3090
         TabIndex        =   14
         Top             =   600
         Width           =   1035
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Nro. Orden Corte"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   615
         Width           =   1200
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Secuencia"
         Height          =   195
         Left            =   3090
         TabIndex        =   7
         Top             =   270
         Width           =   765
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Orden Producción:"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   285
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmShowAvios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varNum_SecOrd As String
Public varObservacion As String

Public varCodPresent As String

Public varBusqueda As String
Public oParent As Object
Dim sOpcion As String


Public Sub CARGA_OTROSDATOS()
    strSQL = "SELECT ISNULL(Co_CodOrdPro,'') FROM CF_ORDPRO WHERE Cod_Fabrica = '" & Me.varCod_Fabrica & "' AND Cod_OrdPro = '" & Me.varCod_OrdPro & "' AND Num_SecOrd = '" & Me.varNum_SecOrd & "'"
    Me.txtCo_CodOrdPro.Text = DevuelveCampo(strSQL, cCONNECT)
    
    strSQL = "SELECT ISNULL(Num_Numerado,'') FROM CF_ORDPRO WHERE Cod_Fabrica = '" & Me.varCod_Fabrica & "' AND Cod_OrdPro = '" & Me.varCod_OrdPro & "' AND Num_SecOrd = '" & Me.varNum_SecOrd & "'"
    Me.txtNum_Numerado.Text = DevuelveCampo(strSQL, cCONNECT)
End Sub

Public Sub CARGA_GRID()
   
    If Me.gexLista.RowCount = 0 Then
        Me.varBusqueda = ""
    End If
    
    'Esta cadena es para devolver el Codigo de Cliente
    strSQL = "EXEC UP_SEL_CFORDPRO_AVIOS '" & Me.varCod_Fabrica & "','" & Me.varCod_OrdPro & "','" & Me.varNum_SecOrd & "'"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    SetGeneralGridEX gexLista, 0, 1
    
    Call Me.gexLista.Find(7, jgexEqual, varBusqueda)
    
    Call CONFIGURAR_GRID
    
    If gexLista.RowCount > 0 Then
        gexLista.Enabled = True
        'HabilitaMant Me.FunctButt1, "GENERAR/REVERTIR/IMPRIMIR/DETALLEAVIOSPROV/DETALLESERVICIOS/DETAAVIOS/SALIR"
    Else
        gexLista.Enabled = False
        'HabilitaMant Me.FunctButt1, "GENERAR/REVERTIR/IMPRIMIR/DETALLEAVIOSPROV/DETALLESERVICIOS/DETAAVIOS/SALIR"
    End If

End Sub

Sub EXPLOSION_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    
    'Con.ConnectionString = cCONNECT
    Con.Open cCONNECT
    Con.CommandTimeout = 1800
    
        Con.BeginTrans

        strSQL = "EXEC UP_GENERA_REQ_AVIOS_ORDEN '" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varNum_SecOrd & "','" & _
        vusu & "'"
        
        Con.Execute strSQL
       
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
    Dim strSQL As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans

        strSQL = "EXEC UP_REVIERTE_REQ_AVIOS_ORDEN '" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varNum_SecOrd & "'"
        
        Con.Execute strSQL
       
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
    
    
    Dim EsOpen As Integer
    
    With frmExcelCal
        .Show 1
        EsOpen = .Opcion
    End With
    
    If EsOpen = 0 Then
        Set oo = CreateObject("excel.application")
        'oo.Workbooks.Open App.Path & "\RptCfOrdProAvios.xlt"
        oo.Workbooks.Open vRuta & "\RptCfOrdProAvios.xlt"
        oo.Visible = True
        'If Me.optCliTem.Value Then
            oo.run "REPORTE", Me.varCod_Fabrica, Me.varCod_OrdPro, Me.varNum_SecOrd, Me.txtCod_OrdPro.Text, Me.txtNum_SecOrd.Text, Me.txtCo_CodOrdPro.Text, Me.txtNum_Numerado.Text, Me.varObservacion, cCONNECT
        'Else
        'oo.Run "REPORTE", Me.txtCod_EstPro.Text, gexLista.Value(gexLista.Columns("Cod_Variante_Tarifado").Index), Me.txtCod_EstPro.Text & "-" & Me.txtDes_EstPro.Text, gexLista.Value(gexLista.Columns("Cod_Variante_Tarifado").Index) & "-" & gexLista.Value(gexLista.Columns("Des_Tarifado").Index), vusu, cConnect
        'End If
        Screen.MousePointer = vbNormal
        oo.Visible = True
    Else
        Dim Ruta As String
        
        Dim oConexOo As String
        Dim UsuOo As String
        Dim PswOo As String

        
        strSQL = "SELECT ConexRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
        oConexOo = DevuelveCampo(strSQL, cSEGURIDAD)
        
        strSQL = "SELECT UsuRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
        UsuOo = DevuelveCampo(strSQL, cSEGURIDAD)
        
        strSQL = "SELECT PswRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
        PswOo = DevuelveCampo(strSQL, cSEGURIDAD)
        
        Ruta = vRuta & "\RptCfOrdProAvios.ots"
        
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = Ruta
        oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "Reporte"
        
        oo.run Me.varCod_Fabrica, Me.varCod_OrdPro, Me.varNum_SecOrd, Me.txtCod_OrdPro.Text, Me.txtNum_SecOrd.Text, Me.txtCo_CodOrdPro.Text, Me.txtNum_Numerado.Text, Me.varObservacion, oConexOo, UsuOo, PswOo
    End If
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de OrdPro de Avios " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub Form_Load()
    Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    
    Me.FunctButt1.FunctionsUser = sSeguridad
    frmCortesXHabDesp.Visible = False
    Call Me.CARGA_GRID
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GENERAR"
                    strSQL = "SELECT COUNT(*) FROM CF_ORDPRO WHERE Cod_Fabrica = '" & Me.varCod_Fabrica & "' AND Cod_OrdPro = '" & Me.varCod_OrdPro & "' AND Num_SecOrd = '" & Me.varNum_SecOrd & "' AND Flg_Status_Avios = 'E'"
                    If DevuelveCampo(strSQL, cCONNECT) = 0 Then
                        Call Me.EXPLOSION_DATOS
                        Call Me.CARGA_GRID
                        Call oParent.BUSCAR
                    Else
                        MsgBox "La Orden de Produccion ya se encuentra explosionada. Sirvase verificar", vbInformation, "Mensaje"
                        Exit Sub
                    End If
        Case "REVERTIR"
                    strSQL = "SELECT COUNT(*) FROM CF_ORDPRO WHERE Cod_Fabrica = '" & Me.varCod_Fabrica & "' AND Cod_OrdPro = '" & Me.varCod_OrdPro & "' AND Num_SecOrd = '" & Me.varNum_SecOrd & "' AND Flg_Status_Avios = 'P'"
                    If DevuelveCampo(strSQL, cCONNECT) = 0 Then
                        Call Me.REVERSION_DATOS
                        Call Me.CARGA_GRID
                        Call oParent.BUSCAR
                    Else
                        MsgBox "La Orden de Produccion no se encuentra explosionada. Sirvase verificar", vbInformation, "Mensaje"
                        Exit Sub
                    End If
        Case "IMPRIMIR"
                    Call Reporte
        Case "DETALLEAVIOSPROV"
                   Load FrmAviosProv
                   With FrmAviosProv
                        .varCod_Fabrica = Me.varCod_Fabrica
                        .varCod_OrdPro = Me.varCod_OrdPro
                        .varNum_SecOrd = Me.varNum_SecOrd
                        .var_Item = Me.gexLista.Value(Me.gexLista.Columns("cod_item").Index)
                        .var_Comb = Me.gexLista.Value(Me.gexLista.Columns("cod_comb").Index)
                        .var_Color = Me.gexLista.Value(Me.gexLista.Columns("cod_color").Index)
                        .var_EstCli = Me.gexLista.Value(Me.gexLista.Columns("cod_estcli").Index)
                        .var_Medida = Me.gexLista.Value(Me.gexLista.Columns("medida").Index)
                        .var_Destino = Me.gexLista.Value(Me.gexLista.Columns("cod_destino").Index)
                        .CARGA_GRID
                        .Show 1
                   End With
        Case "DETALLESERVICIOS"
            Load FrmDetalleServiciosPreCostura
            With FrmDetalleServiciosPreCostura
                .varCod_Fabrica = Me.varCod_Fabrica
                .varCod_OrdPro = Me.varCod_OrdPro
                .varNum_SecOrd = Me.varNum_SecOrd
                .varCod_Comb = Me.gexLista.Value(Me.gexLista.Columns("cod_comb").Index)
                .varCod_Item = Me.gexLista.Value(Me.gexLista.Columns("cod_item").Index)
                .sCodPresent = Me.varCodPresent
                .CARGA_GRID
                .Show 1
                Call Me.CARGA_GRID
            End With
            Set FrmDetalleServiciosPreCostura = Nothing
        Case "DETAAVIOS"
                Frm_Detalle_Avios.varCod_Fabrica = varCod_Fabrica
                Frm_Detalle_Avios.varCod_OrdPro = varCod_OrdPro
                Frm_Detalle_Avios.varNum_SecOrd = varNum_SecOrd
                Frm_Detalle_Avios.CARGA_GRID
                Frm_Detalle_Avios.Show 1
 
        Case "CERRAR"
            If MsgBox("¿Esta usted seguro de cerrar", vbInformation + vbYesNo, "Combinación-Detalle") = vbYes Then
            'MsgBox ("Cierrate")
                ActualizaStatus (2)
            End If
        Case "ABRIR"
            If MsgBox("¿Esta usted seguro de Abrir", vbInformation + vbYesNo, "Combinación-Detalle") = vbYes Then
            'MsgBox ("Cierrate")
                ActualizaStatus (3)
            End If
        Case "HABILITAR"
            If MsgBox("¿Esta usted seguro de Habilitar", vbInformation + vbYesNo, "Combinación-Detalle") = vbYes Then
            'MsgBox ("Cierrate")
                ActualizaStatus (1)
            End If
        Case "CORTESXHABDES"
            
            frmCortesXHabDesp.Visible = True
            Me.optPorHabilitar.SetFocus
            
        Case "IMPDETPOTALLA"
            Call ImprimirDetallePOporTALLA
            
        Case "SALIR"
                    Unload Me
    End Select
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



Sub ActualizaStatus(Opcion As Integer)
    Dim Con As New ADODB.Connection
    
    Dim strSQL As String
    
    
    On Error GoTo Actualiza_StatusErr


    Screen.MousePointer = vbHourglass

    Con.ConnectionString = cCONNECT
    Con.CommandTimeout = 10000
    Con.Open

        Con.BeginTrans
        strSQL = "EXEC CF_ACTUALIZA_STATUS_AVIOS_ORDEN_CONFECCION '" & _
        Opcion & "','" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varNum_SecOrd & "'"



        ExecuteCommandSQL cCONNECT, strSQL
        Con.CommitTrans
        Screen.MousePointer = vbDefault
        If Opcion = 2 Then
            MsgBox ("Cerrado.Avio Orden de Confeccion  Orden : " & Me.varCod_OrdPro & " Secuencia : " & Me.varNum_SecOrd)
        ElseIf Opcion = 3 Then
            MsgBox ("Abierto.Avio Orden de Confeccion  Orden : " & Me.varCod_OrdPro & " Secuencia : " & Me.varNum_SecOrd)
        Else
            MsgBox ("Habilitado.Avio Orden de Confeccion  Orden : " & Me.varCod_OrdPro & " Secuencia : " & Me.varNum_SecOrd)
        End If
        

    Exit Sub
Actualiza_StatusErr:
    'ErrorHandler err, "Salvar_Datos"
    errores err.Number
    Con.RollbackTrans
    Set Con = Nothing
    Screen.MousePointer = vbNormal
    
    
    'ErrorHandler err, "Salvar_Datos"
End Sub


Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        ReporteC
    Case "CANCELAR"
        Me.frmCortesXHabDesp.Visible = False
End Select
End Sub

Sub ReporteC()
Dim sEmpresa As String
Dim rs As New ADODB.Recordset
Dim oo As Object

On Error GoTo ErrorImpresion
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptCortesPorHabilitarDespachar.XLT"
    
    oo.Visible = True
    oo.run "REPORTE", sOpcion, cCONNECT, sEmpresa
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub optPorDespachar_Click()
    sOpcion = "2"
End Sub

Private Sub optPorHabilitar_Click()
    sOpcion = "1"
End Sub


Private Sub ImprimirDetallePOporTALLA()
    Dim oo As Object
    Dim oRs As New Recordset
    Dim sRutaLogo As String
    Dim sTitulo As String
    Dim sITEM As String
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    sITEM = Me.gexLista.Value(Me.gexLista.Columns("cod_item").Index)
    strSQL = "exec cf_muestra_distribucion_detalle_avio_por_talla '" & Me.varCod_Fabrica & "', '" & varCod_OrdPro & "', '" & txtNum_SecOrd & "', '" & sITEM & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han econtrado datos....", vbExclamation
        Exit Sub
    End If
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\rptDetallePO_TALLA.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    sTitulo = "[ OP : " & varCod_OrdPro & " ] [ SEC. ORD. : " & txtNum_SecOrd & " ] [ ITEM : " & sITEM & " ]"
    oo.run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    Exit Sub

Errox:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

