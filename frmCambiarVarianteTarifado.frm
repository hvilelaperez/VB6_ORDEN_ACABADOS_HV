VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmCambiarVarianteTarifado 
   Caption         =   "Cambiar Variante Tarifado"
   ClientHeight    =   5175
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10785
   LinkTopic       =   "Form1"
   ScaleHeight     =   5175
   ScaleWidth      =   10785
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   5055
      Left            =   0
      TabIndex        =   0
      Top             =   -60
      Width           =   10680
      Begin VB.TextBox txtDes_Tarifado 
         Height          =   315
         Left            =   7540
         TabIndex        =   12
         Top             =   3720
         Width           =   3015
      End
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   330
         Left            =   7200
         TabIndex        =   11
         Top             =   3720
         Width           =   330
      End
      Begin VB.TextBox txtCod_Variante_Tarifado 
         Height          =   315
         Left            =   6360
         MaxLength       =   1
         TabIndex        =   10
         Top             =   3720
         Width           =   855
      End
      Begin VB.CommandButton cmdAddPaq 
         Caption         =   ">"
         Height          =   480
         Left            =   4830
         TabIndex        =   4
         Top             =   1320
         Width           =   510
      End
      Begin VB.CommandButton cmdDelPaq 
         Caption         =   "<"
         Height          =   480
         Left            =   4830
         TabIndex        =   3
         Top             =   1785
         Width           =   510
      End
      Begin VB.CommandButton cmdDelAllPaq 
         Caption         =   "<<"
         Height          =   480
         Left            =   4830
         TabIndex        =   2
         Top             =   2280
         Width           =   510
      End
      Begin VB.CommandButton cmdAddAllPaq 
         Caption         =   ">>"
         Height          =   480
         Left            =   4830
         TabIndex        =   1
         Top             =   855
         Width           =   510
      End
      Begin GridEX20.GridEX GridEXDispon 
         Height          =   3150
         Left            =   90
         TabIndex        =   5
         Top             =   375
         Width           =   4620
         _ExtentX        =   8149
         _ExtentY        =   5556
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         HideSelection   =   2
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmCambiarVarianteTarifado.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmCambiarVarianteTarifado.frx":031A
         Column(2)       =   "frmCambiarVarianteTarifado.frx":03E2
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmCambiarVarianteTarifado.frx":0486
         FormatStyle(2)  =   "frmCambiarVarianteTarifado.frx":05BE
         FormatStyle(3)  =   "frmCambiarVarianteTarifado.frx":066E
         FormatStyle(4)  =   "frmCambiarVarianteTarifado.frx":0722
         FormatStyle(5)  =   "frmCambiarVarianteTarifado.frx":07FA
         FormatStyle(6)  =   "frmCambiarVarianteTarifado.frx":08B2
         ImageCount      =   1
         ImagePicture(1) =   "frmCambiarVarianteTarifado.frx":0992
         PrinterProperties=   "frmCambiarVarianteTarifado.frx":0CAC
      End
      Begin GridEX20.GridEX GridEXSelec 
         Height          =   3150
         Left            =   5400
         TabIndex        =   6
         Top             =   360
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   5556
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         OLEDropMode     =   1
         HideSelection   =   2
         MethodHoldFields=   -1  'True
         Options         =   8
         RecordsetType   =   1
         AllowDelete     =   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmCambiarVarianteTarifado.frx":0E84
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmCambiarVarianteTarifado.frx":119E
         Column(2)       =   "frmCambiarVarianteTarifado.frx":1266
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmCambiarVarianteTarifado.frx":130A
         FormatStyle(2)  =   "frmCambiarVarianteTarifado.frx":1442
         FormatStyle(3)  =   "frmCambiarVarianteTarifado.frx":14F2
         FormatStyle(4)  =   "frmCambiarVarianteTarifado.frx":15A6
         FormatStyle(5)  =   "frmCambiarVarianteTarifado.frx":167E
         FormatStyle(6)  =   "frmCambiarVarianteTarifado.frx":1736
         ImageCount      =   1
         ImagePicture(1) =   "frmCambiarVarianteTarifado.frx":1816
         PrinterProperties=   "frmCambiarVarianteTarifado.frx":1B30
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   7650
         TabIndex        =   7
         Top             =   4200
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmCambiarVarianteTarifado.frx":1D08
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Variante Tarifado :"
         Height          =   195
         Left            =   4920
         TabIndex        =   13
         Top             =   3720
         Width           =   1305
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   " Actual:"
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   135
         Width           =   540
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "A Cambiar Variante Tarifado:"
         Height          =   195
         Left            =   5505
         TabIndex        =   8
         Top             =   135
         Width           =   2025
      End
   End
End
Attribute VB_Name = "frmCambiarVarianteTarifado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public oParent As Object

Public cod_Fabrica As String
Public cod_OrdPro As String

Public Codigo As String
Public Descripcion As String
Public TipoAdd As String


Dim rsGridDisponibles As ADODB.Recordset
Dim rsGridSeleccionados As ADODB.Recordset
Dim strSQL As String



Private Sub cmdAddAllPaq_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTendido As String

    iRowSave = GridEXDispon.Row

    If GridEXDispon.RowCount > 0 Then
        GridEXDispon.Row = 1
    End If

    iRowactual = GridEXDispon.Row

    Do While True
        GridEXDispon.Row = 1
        cmdAddpaq_Click
        If GridEXDispon.Row = 0 Then
            Exit Sub
        End If
    Loop
    GridEXDispon.Row = iRowSave
End Sub
Private Sub cmdAddpaq_Click()
    GridEX_To_GridEX GridEXDispon, GridEXSelec, rsGridDisponibles, rsGridSeleccionados
End Sub

Public Function Cargar()
On Error GoTo errores
Dim ssql As String
Dim vBookmark As Variant



ssql = "SM_MUESTRA_ORDENES_CONFECCION '$', '$' , '$' , '$' ,'$','$', '$' , '$' , '$' ,'$'"
ssql = VBsprintf(ssql, cod_Fabrica, cod_OrdPro, "", "", "", "", "", "", "", "")
Set GridEXDispon.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)
Set rsGridDisponibles = GridEXDispon.ADORecordset
RefrescaGrid GridEXDispon, rsGridDisponibles

Exit Function
errores:
    errores err.Number
End Function

Private Sub RefrescaGrid(ByRef GridEx As GridEx, ByRef rsGrid As ADODB.Recordset)
    Dim oGroup As JSGroup
    
    Set GridEx.ADORecordset = rsGrid
    GridEx.Refresh
        
    GridEx.ColumnHeaderHeight = 500
    GridEx.Columns("Orden").Width = 600
    GridEx.Columns("Sec").Width = 400

    GridEx.ContinuousScroll = True
    GridEx.FrozenColumns = 3
        
    GridEx.Refresh
End Sub

Private Sub GridEX_To_GridEX(ByRef GridexOrg As GridEx, ByRef GridexDst As GridEx, ByRef rsGridOrg As ADODB.Recordset, ByRef rsGridDst As ADODB.Recordset)
    Dim iRow As Long
    iRow = GridexOrg.Row
    If GridexOrg.RowCount > 0 Then
        If Not GridexDst.Find(GridexDst.Columns("Key").Index, jgexEqual, GridexOrg.Value(GridexOrg.Columns("Key").Index)) Then
            
            If RTrim(GridexOrg.Value(GridexOrg.Columns("Key").Index)) <> "" Then
                rsGridOrg.Find "Key = " & GridexOrg.Value(GridexOrg.Columns("Key").Index), , , 1
                'rsGridOrg.Find "Key = " & "0001", , , 1
            End If
            
            Set GridexDst.ADORecordset = Nothing
            rsGridDst.AddNew
                           
            rsGridDst("Orden").Value = GridexOrg.Value(GridexOrg.Columns("Orden").Index)
            rsGridDst("Sec").Value = GridexOrg.Value(GridexOrg.Columns("Sec").Index)

            rsGridDst("Numerado").Value = GridexOrg.Value(GridexOrg.Columns("Numerado").Index)
            rsGridDst("Estilo").Value = GridexOrg.Value(GridexOrg.Columns("Estilo").Index)
            rsGridDst("Presentac.").Value = GridexOrg.Value(GridexOrg.Columns("Presentac.").Index)
            rsGridDst("Descrip.Presentac.").Value = GridexOrg.Value(GridexOrg.Columns("Descrip.Presentac.").Index)
            rsGridDst("Estilo Cli").Value = GridexOrg.Value(GridexOrg.Columns("Estilo Cli").Index)
            rsGridDst("Prendas").Value = GridexOrg.Value(GridexOrg.Columns("Prendas").Index)
            rsGridDst("Mermas").Value = GridexOrg.Value(GridexOrg.Columns("Mermas").Index)

'
            rsGridDst("Key").Value = GridexOrg.Value(GridexOrg.Columns("Key").Index)
'            rsGridDst("Cod_CAlidad").Value = GridexOrg.Value(GridexOrg.Columns("Cod_CAlidad").Index)
'

            
            Set GridexDst.ADORecordset = rsGridDst
            
            RefrescaGrid GridexDst, rsGridDst
            
            If GridexOrg.RowCount > 0 Then
                
                rsGridOrg.Delete
                Set GridexOrg.ADORecordset = Nothing
                RefrescaGrid GridexOrg, rsGridOrg
            End If
            

        Else
            If GridexOrg.RowCount > 0 Then
                If RTrim(GridexOrg.Value(GridexOrg.Columns("Key").Index)) <> "" Then
                    rsGridOrg.Find "Key = " & GridexOrg.Value(GridexOrg.Columns("Key").Index), , , 1
                End If
            
                rsGridOrg.Delete
                Set GridexOrg.ADORecordset = Nothing
                RefrescaGrid GridexOrg, rsGridOrg
            End If
        
        End If
    End If
End Sub

Private Sub cmdDelAllpaq_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTend As String

iRowSave = GridEXSelec.Row
sTend = GridEXSelec.Value(GridEXSelec.Columns("key").Index)

If GridEXSelec.RowCount > 0 Then
    GridEXSelec.Row = 1
End If

iRowactual = GridEXSelec.Row

Do While True
    GridEXSelec.Row = 1
    cmdDelpaq_Click
    If GridEXSelec.RowCount > 0 Then
        GridEXSelec.Row = 1
        iRowactual = GridEXSelec.Row
    End If

    If GridEXSelec.RowCount = 0 Then
        GridEXSelec.Row = iRowSave
        Exit Sub
    End If
Loop
GridEXSelec.Row = iRowSave

End Sub

Private Sub cmdDelpaq_Click()
    GridEX_To_GridEX GridEXSelec, GridEXDispon, GridEXSelec.ADORecordset, GridEXDispon.ADORecordset
End Sub

Private Sub Form_Load()
    strSQL = "SM_MUESTRA_ORDENES_CONFECCION '', '' , '' , '' ,'','', '' , '' , '' ,''"

    Set GridEXDispon.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set GridEXSelec.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    'VerificaFabrica txtAbr_Fabrica, Me.txtNom_Fabrica
    
    Set rsGridDisponibles = GridEXDispon.ADORecordset
    Set rsGridSeleccionados = GridEXSelec.ADORecordset
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    On Error GoTo errorx
    
    Dim ssql As String
    Dim iReg As Integer
    
    Select Case ActionName
        Case "ACEPTAR"
            For iReg = 1 To GridEXSelec.RowCount
                GridEXSelec.Row = iReg
                ssql = "CF_ORDPRO_CAMBIAR_VARIANTE_TARIFADO '$','$','$','$','$','$'"
                
                ssql = VBsprintf(ssql, cod_Fabrica, cod_OrdPro, _
                GridEXSelec.Value(GridEXSelec.Columns("Sec").Index), _
                Me.txtCod_Variante_Tarifado, _
                vusu, _
                ComputerName())
                
                ExecuteCommandSQL cCONNECT, ssql
            Next
            oParent.BUSCAR
            Call cmdDelAllpaq_Click
            txtCod_Variante_Tarifado.Text = Empty
            txtDes_Tarifado.Text = Empty
            'Unload Me
        Case "CANCELAR"
            Unload Me
    End Select
    Exit Sub
errorx:
    errores err.Number
    GridEXSelec.Redraw = True
    'Buscar
End Sub

Private Sub txtCod_Variante_Tarifado_GotFocus()
    SelectionText txtCod_Variante_Tarifado
End Sub

Private Sub txtCod_Variante_Tarifado_KeyPress(KeyAscii As Integer)
Dim sRet As String
Dim oTipo As New frmBusqGeneralNew
Dim rs As New ADODB.Recordset

    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_Variante_Tarifado.Text) = "" Then
            'ssql = " SELECT Cod_Variante_Tarifado as Código, Des_Tarifado as Descripción FROM Cf_Tarifado_Variantes where Cod_Tarifado = '" & txtCod_Tarifado.Text & "'"
            'strSQL = "exec cf_muestra_variantes_tarifado_ordpro '" & cod_Fabrica & "','" & cod_OrdPro & "'"
            strSQL = "exec cf_muestra_variantes_tarifado_ordpro_POR_CAMBIO '" & cod_Fabrica & "','" & cod_OrdPro & "'"
            Set oTipo.oParent = Me
            oTipo.sQuery = strSQL
            
            oTipo.Cargar_Datos
            oTipo.DGridLista.Columns(2).Width = 3000
            oTipo.Show vbModal
            If Codigo <> "" Then
                txtCod_Variante_Tarifado.Text = Trim(Codigo)
                txtDes_Tarifado = Trim(Descripcion)
                Me.FunctButt1.SetFocus
            End If
            Set oTipo = Nothing
            Set rs = Nothing
            
        Else
'            sRet = DevuelveCampo("select ISNULL(min(Des_Tarifado),'') FROM Cf_Tarifado_Variantes WHERE Cod_Tarifado ='" & txtCod_Tarifado.Text & "' AND Cod_Variante_Tarifado = '" & txtCod_Variante_Tarifado.Text & "'", cCONNECT)
'            If sRet = "" Then
'                Aviso "Variante de Tarifado Inexistente", 2
'                Exit Sub
'                txtCod_Variante_Tarifado.SetFocus
'            Else
'               txtDes_Tarifado.Text = sRet
'               txtObservacion.SetFocus
'            End If
        End If
        'txtObservacion.SetFocus
    End If
End Sub

