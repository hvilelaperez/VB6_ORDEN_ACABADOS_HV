VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "gridex20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmOCPrendas_CambioLinea 
   Caption         =   "Cambio de Linea Paq. O/Confecc Prendas"
   ClientHeight    =   6360
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10320
   LinkTopic       =   "Form1"
   ScaleHeight     =   6360
   ScaleWidth      =   10320
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1635
      Left            =   45
      TabIndex        =   17
      Top             =   0
      Width           =   10200
      Begin VB.TextBox txtPresent 
         BackColor       =   &H8000000E&
         Enabled         =   0   'False
         Height          =   285
         Left            =   8160
         Locked          =   -1  'True
         MaxLength       =   5
         TabIndex        =   32
         Top             =   480
         Width           =   555
      End
      Begin VB.TextBox txtCodVarianteTarifado 
         BackColor       =   &H8000000E&
         Enabled         =   0   'False
         Height          =   285
         Left            =   6000
         Locked          =   -1  'True
         MaxLength       =   5
         TabIndex        =   30
         Top             =   480
         Width           =   915
      End
      Begin VB.TextBox txtCodTarifado 
         BackColor       =   &H8000000E&
         Enabled         =   0   'False
         Height          =   285
         Left            =   3600
         Locked          =   -1  'True
         MaxLength       =   5
         TabIndex        =   28
         Top             =   480
         Width           =   915
      End
      Begin VB.TextBox txtDes_LinProDst 
         Height          =   315
         Left            =   2400
         TabIndex        =   1
         Top             =   1185
         Width           =   4155
      End
      Begin VB.TextBox txtCod_LinProDst 
         Height          =   315
         Left            =   1575
         MaxLength       =   3
         TabIndex        =   0
         Top             =   1185
         Width           =   855
      End
      Begin VB.ComboBox cmbSector 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1575
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   810
         Width           =   5025
      End
      Begin VB.TextBox txtCod_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1575
         TabIndex        =   21
         Top             =   150
         Width           =   480
      End
      Begin VB.TextBox txtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2115
         TabIndex        =   20
         Top             =   150
         Width           =   2490
      End
      Begin VB.TextBox txtCod_OrdPro 
         BackColor       =   &H8000000E&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1575
         Locked          =   -1  'True
         MaxLength       =   5
         TabIndex        =   19
         Top             =   480
         Width           =   915
      End
      Begin VB.TextBox txtNum_Ord 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         Enabled         =   0   'False
         Height          =   285
         Left            =   6225
         Locked          =   -1  'True
         MaxLength       =   3
         TabIndex        =   18
         Top             =   145
         Visible         =   0   'False
         Width           =   780
      End
      Begin FunctionsButtons.FunctButt FunctBuscar 
         Height          =   495
         Left            =   8910
         TabIndex        =   2
         Top             =   195
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~4~~0~Verdadero~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Cod. Present:"
         Height          =   195
         Left            =   7080
         TabIndex        =   33
         Top             =   480
         Width           =   960
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Cod. Var Tarifado:"
         Height          =   195
         Left            =   4680
         TabIndex        =   31
         Top             =   495
         Width           =   1290
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Cod. Tarifado:"
         Height          =   195
         Left            =   2520
         TabIndex        =   29
         Top             =   525
         Width           =   1005
      End
      Begin VB.Label Label1 
         Caption         =   "Sector"
         Height          =   225
         Left            =   105
         TabIndex        =   27
         Top             =   885
         Width           =   1290
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Nueva Linea:"
         Height          =   195
         Left            =   105
         TabIndex        =   26
         Top             =   1215
         Width           =   960
      End
      Begin VB.Label lblFabrica 
         Caption         =   "F·brica"
         Height          =   195
         Left            =   105
         TabIndex        =   25
         Top             =   195
         Width           =   1110
      End
      Begin VB.Label lblOrdPro 
         AutoSize        =   -1  'True
         Caption         =   "Orden ConfecciÛn:"
         Height          =   195
         Left            =   105
         TabIndex        =   24
         Top             =   525
         Width           =   1335
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "N˙mero Orden :"
         Height          =   195
         Left            =   5010
         TabIndex        =   23
         Top             =   150
         Visible         =   0   'False
         Width           =   1185
      End
   End
   Begin VB.Frame Frame2 
      Height          =   4590
      Left            =   45
      TabIndex        =   3
      Top             =   1680
      Width           =   10200
      Begin VB.CommandButton cmdAddAllPaq 
         Caption         =   ">>"
         Height          =   480
         Left            =   4830
         TabIndex        =   10
         Top             =   375
         Width           =   510
      End
      Begin VB.CommandButton cmdDelAllPaq 
         Caption         =   "<<"
         Height          =   480
         Left            =   4830
         TabIndex        =   9
         Top             =   1800
         Width           =   510
      End
      Begin VB.CommandButton cmdDelPaq 
         Caption         =   "<"
         Height          =   480
         Left            =   4830
         TabIndex        =   8
         Top             =   1305
         Width           =   510
      End
      Begin VB.CommandButton cmdAddPaq 
         Caption         =   ">"
         Height          =   480
         Left            =   4830
         TabIndex        =   7
         Top             =   840
         Width           =   510
      End
      Begin VB.CommandButton cmdAllPaqLineaSel 
         Caption         =   "=>> Linea"
         Height          =   480
         Left            =   4830
         TabIndex        =   6
         Top             =   2760
         Width           =   510
      End
      Begin VB.TextBox txtTotalPrendas 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   8880
         TabIndex        =   5
         Top             =   3630
         Width           =   1200
      End
      Begin VB.CommandButton cmdAllPaqTallaSel 
         Caption         =   "=>> Talla"
         Height          =   480
         Left            =   4830
         TabIndex        =   4
         Top             =   2280
         Width           =   510
      End
      Begin GridEX20.GridEX GridEXDispon 
         Height          =   3150
         Left            =   90
         TabIndex        =   11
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
         ImagePicture1   =   "frmOCPrendas_CambioLinea.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmOCPrendas_CambioLinea.frx":031A
         Column(2)       =   "frmOCPrendas_CambioLinea.frx":03E2
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmOCPrendas_CambioLinea.frx":0486
         FormatStyle(2)  =   "frmOCPrendas_CambioLinea.frx":05BE
         FormatStyle(3)  =   "frmOCPrendas_CambioLinea.frx":066E
         FormatStyle(4)  =   "frmOCPrendas_CambioLinea.frx":0722
         FormatStyle(5)  =   "frmOCPrendas_CambioLinea.frx":07FA
         FormatStyle(6)  =   "frmOCPrendas_CambioLinea.frx":08B2
         ImageCount      =   1
         ImagePicture(1) =   "frmOCPrendas_CambioLinea.frx":0992
         PrinterProperties=   "frmOCPrendas_CambioLinea.frx":0CAC
      End
      Begin GridEX20.GridEX GridEXSelec 
         Height          =   3150
         Left            =   5460
         TabIndex        =   12
         Top             =   375
         Width           =   4620
         _ExtentX        =   8149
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
         ImagePicture1   =   "frmOCPrendas_CambioLinea.frx":0E84
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmOCPrendas_CambioLinea.frx":119E
         Column(2)       =   "frmOCPrendas_CambioLinea.frx":1266
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmOCPrendas_CambioLinea.frx":130A
         FormatStyle(2)  =   "frmOCPrendas_CambioLinea.frx":1442
         FormatStyle(3)  =   "frmOCPrendas_CambioLinea.frx":14F2
         FormatStyle(4)  =   "frmOCPrendas_CambioLinea.frx":15A6
         FormatStyle(5)  =   "frmOCPrendas_CambioLinea.frx":167E
         FormatStyle(6)  =   "frmOCPrendas_CambioLinea.frx":1736
         ImageCount      =   1
         ImagePicture(1) =   "frmOCPrendas_CambioLinea.frx":1816
         PrinterProperties=   "frmOCPrendas_CambioLinea.frx":1B30
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   5520
         TabIndex        =   13
         Top             =   3960
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmOCPrendas_CambioLinea.frx":1D08
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Paquetes Seleccionados para Cambiar de LÌnea:"
         Height          =   195
         Left            =   5505
         TabIndex        =   16
         Top             =   135
         Width           =   3480
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Paquetes Disponibles en Linea Actual:"
         Height          =   195
         Left            =   120
         TabIndex        =   15
         Top             =   135
         Width           =   2730
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Total Prendas Seleccionadas :"
         Height          =   195
         Left            =   5490
         TabIndex        =   14
         Top             =   3660
         Width           =   2175
      End
   End
End
Attribute VB_Name = "frmOCPrendas_CambioLinea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public cod_Fabrica As String
Public cod_OrdPro As String
Public cod_Tarifado As String
Public cod_Variante_Tarifado As String
Public cod_Present As String
Dim rsGridDisponibles As ADODB.Recordset
Dim rsGridSeleccionados As ADODB.Recordset
Dim strSQL As String
Public dTotalPrendas As Double

Public Codigo As String
Public Descripcion As String

Public oParent As Object


Private Sub FillSector()
Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT Cod_SecConf, Des_SecConf FROM Cf_Sectores_Confeccion " & _
             "WHERE  Cod_SecConf = 'CS'"
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    cmbSector.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            cmbSector.AddItem !Cod_SecConf & " " & !Des_SecConf
            .MoveNext
        Loop
        .Close
    End With
    If cmbSector.ListCount > 0 Then cmbSector.ListIndex = 0
    Set rstAux = Nothing
End Sub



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

Private Sub cmdAllPaqLineaSel_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTendido As String
Dim sLinPro As String
Dim iL As Long

    iRowSave = GridEXDispon.Row
    sLinPro = GridEXDispon.Value(GridEXDispon.Columns("Cod_LinProConfec").Index)
    
    If GridEXDispon.RowCount > 0 Then
        GridEXDispon.Row = 1
    End If

    iRowactual = GridEXDispon.Row
    
    For iL = GridEXDispon.RowCount To 1 Step -1
        If iL <= GridEXDispon.RowCount Then
            GridEXDispon.Row = iL
            If sLinPro = GridEXDispon.Value(GridEXDispon.Columns("Cod_LinProConfec").Index) Then
                cmdAddpaq_Click
                If GridEXDispon.Row = 0 Then
                    Exit Sub
                End If
            End If
        End If
    Next
    GridEXDispon.Row = iRowSave

End Sub

Private Sub cmdAllPaqTallaSel_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTendido As String
Dim sTalla As String
Dim iL As Long

    iRowSave = GridEXDispon.Row
    sTalla = GridEXDispon.Value(GridEXDispon.Columns("Cod_Talla").Index)
    
    If GridEXDispon.RowCount > 0 Then
        GridEXDispon.Row = 1
    End If

    iRowactual = GridEXDispon.Row
    
    For iL = GridEXDispon.RowCount To 1 Step -1
        If iL <= GridEXDispon.RowCount Then
            GridEXDispon.Row = iL
            If sTalla = GridEXDispon.Value(GridEXDispon.Columns("Cod_Talla").Index) Then
                cmdAddpaq_Click
                If GridEXDispon.Row = 0 Then
                    Exit Sub
                End If
            End If
        End If
    Next
    GridEXDispon.Row = iRowSave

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
    FillSector
    'Me.cmbSector.
    Me.txtCod_Fabrica = cod_Fabrica
    Me.txtNom_Fabrica = DevuelveCampo("SELECT Nom_Fabrica FROM TG_Fabrica where cod_fabrica='" & cod_Fabrica & "'", cCONNECT)
    strSQL = "CF_SM_Cf_OrdPro_Paquetes_Prendas '', '' , '' , '' ,''"

    Set GridEXDispon.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set GridEXSelec.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    'VerificaFabrica txtAbr_Fabrica, Me.txtNom_Fabrica
    
    Set rsGridDisponibles = GridEXDispon.ADORecordset
    Set rsGridSeleccionados = GridEXSelec.ADORecordset
    
End Sub



Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    BUSCAR
End Sub

Public Function BUSCAR()
On Error GoTo errores
Dim ssql As String
Dim vBookmark As Variant

If cmbSector.ListIndex = -1 Then
    Exit Function
End If

ssql = "CF_SM_Cf_OrdPro_Paquetes_Prendas '$', '$' , '$' , '$' ,'$'"
ssql = VBsprintf(ssql, txtCod_Fabrica, cod_OrdPro, cod_Tarifado, cod_Variante_Tarifado, cod_Present)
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
    GridEx.Columns("Cod_Fabrica").Width = 0
    GridEx.Columns("Cod_OrdPro").Width = 0
    GridEx.Columns("Cod_Tarifado").Width = 0
    GridEx.Columns("Cod_Variante_Tarifado").Width = 0
    GridEx.Columns("Cod_Present").Width = 0
    GridEx.Columns("Fec_Habilitado").Width = 0
    
    GridEx.Columns("Num_Paquete_Origen").Width = 0
    GridEx.Columns("Num_Paquete_Destino").Width = 0
    GridEx.Columns("Cod_EstPro").Width = 0
    GridEx.Columns("Num_a_saldos").Width = 0
    GridEx.Columns("Num_Ajuste_Terceros").Width = 0
    GridEx.Columns("Cod_Usuario_A_Saldos").Width = 0
    GridEx.Columns("Fec_Registro_A_Saldos").Width = 0
    GridEx.Columns("PC_Registro_A_Saldos").Width = 0
    GridEx.Columns("Cod_Usuario_Ajuste_Terceros").Width = 0
    GridEx.Columns("Fec_Registro_Ajuste_Terceros").Width = 0
    GridEx.Columns("PC_Registro_Ajuste_Terceros").Width = 0
    GridEx.Columns("CorrelativoTicket").Width = 0
    GridEx.Columns("FLG_DESPACHO_DIRECTO_ACABADO").Width = 0
    
    GridEx.Columns("Num_Paquete").Caption = "Num.Paq"
    GridEx.Columns("Num_Paquete").Width = 800
      
        
      
    GridEx.Columns("Cod_Talla").Caption = "Cod.Talla"
    GridEx.Columns("Cod_Talla").Width = 800
    
    GridEx.Columns("Num_Prendas").Caption = "Num.Prendas"
    GridEx.Columns("Num_Prendas").Width = 1100
    
    GridEx.Columns("Num_Mermas").Caption = "Num.Mermas"
    GridEx.Columns("Num_Mermas").Width = 1000
    
    GridEx.Columns("Fec_Despacho_Acabado").Caption = "Fec.Despacho Acabado"
    GridEx.Columns("Fec_Despacho_Acabado").Width = 1150
    
    GridEx.Columns("Cod_SectorConfec").Caption = "Cod.Sector Confecc."
    GridEx.Columns("Cod_SectorConfec").Width = 950
    
    
    GridEx.Columns("Cod_LinProConfec").Caption = "Cod.LinPro Confecc."
    GridEx.Columns("Cod_LinProConfec").Width = 950
    
    
    GridEx.Columns("Cod_ProveedorConfec").Caption = "Cod.Prov Confecc."
    GridEx.Columns("Cod_ProveedorConfec").Width = 850
    
    
    GridEx.Columns("Flg_Status_Ubic_Actual").Caption = "Status Ubi.Actual"
    GridEx.Columns("Flg_Status_Ubic_Actual").Width = 900
    
    
    
    GridEx.Columns("Fec_Registro_A_Saldos").Caption = "Fec.Registro A Saldos"
    GridEx.Columns("Fec_Registro_A_Saldos").Width = 1000
    
    
    GridEx.Columns("Fec_Ingr_Linea").Caption = "Fec.Ingreso Linea"
    GridEx.Columns("Fec_Ingr_Linea").Width = 1000
    
    GridEx.Columns("Fec_Asig_LineaConfec").Caption = "Fec.Asig LineaConfec"
    GridEx.Columns("Fec_Asig_LineaConfec").Width = 1000
    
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
                           
            rsGridDst("Cod_Fabrica").Value = GridexOrg.Value(GridexOrg.Columns("Cod_Fabrica").Index)
            rsGridDst("Cod_OrdPro").Value = GridexOrg.Value(GridexOrg.Columns("Cod_OrdPro").Index)

            rsGridDst("Num_Paquete").Value = GridexOrg.Value(GridexOrg.Columns("Num_Paquete").Index)
            rsGridDst("Cod_Talla").Value = GridexOrg.Value(GridexOrg.Columns("Cod_Talla").Index)
            rsGridDst("Num_Prendas").Value = GridexOrg.Value(GridexOrg.Columns("Num_Prendas").Index)
            rsGridDst("Num_Mermas").Value = GridexOrg.Value(GridexOrg.Columns("Num_Mermas").Index)
            rsGridDst("Fec_Despacho_Acabado").Value = GridexOrg.Value(GridexOrg.Columns("Fec_Despacho_Acabado").Index)
            rsGridDst("Cod_SectorConfec").Value = GridexOrg.Value(GridexOrg.Columns("Cod_SectorConfec").Index)
            rsGridDst("Cod_LinProConfec").Value = GridexOrg.Value(GridexOrg.Columns("Cod_LinProConfec").Index)
            rsGridDst("Cod_ProveedorConfec").Value = GridexOrg.Value(GridexOrg.Columns("Cod_ProveedorConfec").Index)
            rsGridDst("Flg_Status_Ubic_Actual").Value = GridexOrg.Value(GridexOrg.Columns("Flg_Status_Ubic_Actual").Index)
            rsGridDst("Fec_Registro_A_Saldos").Value = GridexOrg.Value(GridexOrg.Columns("Fec_Registro_A_Saldos").Index)
            rsGridDst("Fec_Ingr_Linea").Value = GridexOrg.Value(GridexOrg.Columns("Fec_Ingr_Linea").Index)
            rsGridDst("Fec_Asig_LineaConfec").Value = GridexOrg.Value(GridexOrg.Columns("Fec_Asig_LineaConfec").Index)



'
            rsGridDst("Key").Value = GridexOrg.Value(GridexOrg.Columns("Key").Index)
'            rsGridDst("Cod_CAlidad").Value = GridexOrg.Value(GridexOrg.Columns("Cod_CAlidad").Index)
'
            If GridexDst.Name = "GridEXSelec" Then
                dTotalPrendas = dTotalPrendas + GridexOrg.Value(GridexOrg.Columns("Num_Prendas").Index)
            End If
            
            If GridexDst.Name = "GridEXDispon" Then
                dTotalPrendas = dTotalPrendas - GridexOrg.Value(GridexOrg.Columns("Num_Prendas").Index)
            End If
            
            txtTotalPrendas.Text = dTotalPrendas
            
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

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo errorx
Dim ssql As String
Dim iReg As Integer
    Select Case ActionName
    Case "ACEPTAR"
    
        For iReg = 1 To GridEXSelec.RowCount
            GridEXSelec.Row = iReg
            ssql = "CF_ORDPRO_PAQ_PRENDAS_CAMBIAR_DE_LINEA '$','$','$','$','$','$','$',$"
            
            ssql = VBsprintf(ssql, txtCod_Fabrica.Text, txtCod_OrdPro.Text, _
            cod_Tarifado, _
            cod_Variante_Tarifado, _
            GridEXSelec.Value(GridEXSelec.Columns("Num_Paquete").Index), Mid(cmbSector.Text, 1, 2), _
            txtCod_LinProDst, txtPresent.Text)
            
            ExecuteCommandSQL cCONNECT, ssql
        Next
        oParent.BUSCAR
        Unload Me
        
    Case "CANCELAR"
        Unload Me
    End Select
    
Exit Sub
errorx:
    errores err.Number
    GridEXSelec.Redraw = True
    'Buscar
End Sub

Private Sub txtCod_LinProDst_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCod_LinProDst.Text) = "" Then
            Call Me.BuscaLinea(3)
        Else
            Call Me.BuscaLinea(1)
        End If
    End If
End Sub

Private Sub txtDes_LinProDst_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(txtDes_LinProDst.Text) = "" Then
        Call Me.BuscaLinea(3)
      Else
         Call Me.BuscaLinea(2)
      End If
    End If
End Sub

Public Sub BuscaLinea(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(Cod_LinPro) as 'Codigo' , RTRIM(Descripcion) AS 'DescripciÛn' FROM CF_Lineas_Produccion WHERE Cod_SecConf='CS' and"
    
    Me.txtCod_LinProDst = Trim(Me.txtCod_LinProDst)
    Me.txtDes_LinProDst = Trim(Me.txtDes_LinProDst)

    Select Case Opcion
    Case 1: strSQL = strSQL & " Cod_LinPro   like '%" & Trim(Me.txtCod_LinProDst) & "%'  "
    Case 2: strSQL = strSQL & " Descripcion  like '%" & Trim(Me.txtDes_LinProDst) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_LinPro) as 'Codigo' , RTRIM(Descripcion) AS 'DescripciÛn' FROM CF_Lineas_Produccion  where  Cod_SecConf='CS'"
    End Select
    
    
    Me.txtCod_LinProDst = ""
    Me.txtDes_LinProDst = ""
    With frmBusqGeneralNew
        frmBusqGeneralNew.Ancho = 4000
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        frmBusqGeneralNew.DGridLista.Columns(2).Width = 1500
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIÛN").Index)
        End If
        
        If Codigo <> "" Then
            Me.txtCod_LinProDst = RTrim(Codigo)
            Me.txtDes_LinProDst = RTrim(Descripcion)
            Me.FunctBuscar.SetFocus
        End If
        
            'FunctButt1.SetFocus
    End With
    Unload frmBusqGeneralNew
    Set frmBusqGeneralNew = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

