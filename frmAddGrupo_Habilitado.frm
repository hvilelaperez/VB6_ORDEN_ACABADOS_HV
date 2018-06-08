VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmAddGrupo_Habilitado 
   Caption         =   "Adicionar Grupo Habilitado"
   ClientHeight    =   4620
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10590
   LinkTopic       =   "Form1"
   ScaleHeight     =   4620
   ScaleWidth      =   10590
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtObservacion 
      Height          =   315
      Left            =   1110
      TabIndex        =   9
      Top             =   3630
      Width           =   9375
   End
   Begin VB.Frame Frame1 
      Caption         =   "Paquetes                                                                                 Paquetes a Generar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3540
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10515
      Begin VB.CommandButton cmdDelAllPaq 
         Caption         =   "<<"
         Height          =   480
         Left            =   5040
         TabIndex        =   4
         Top             =   2385
         Width           =   480
      End
      Begin VB.CommandButton cmdDelPaq 
         Caption         =   "<"
         Height          =   480
         Left            =   5040
         TabIndex        =   3
         Top             =   1920
         Width           =   480
      End
      Begin VB.CommandButton cmdAddPaq 
         Caption         =   ">"
         Height          =   480
         Left            =   5040
         TabIndex        =   2
         Top             =   1455
         Width           =   480
      End
      Begin VB.CommandButton cmdAddAllPaq 
         Caption         =   ">>"
         Height          =   480
         Left            =   5040
         TabIndex        =   1
         Top             =   990
         Width           =   480
      End
      Begin GridEX20.GridEX GridEX2 
         Height          =   3240
         Left            =   120
         TabIndex        =   5
         Top             =   195
         Width           =   4890
         _ExtentX        =   8625
         _ExtentY        =   5715
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmAddGrupo_Habilitado.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmAddGrupo_Habilitado.frx":031A
         Column(2)       =   "frmAddGrupo_Habilitado.frx":03E2
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmAddGrupo_Habilitado.frx":0486
         FormatStyle(2)  =   "frmAddGrupo_Habilitado.frx":05BE
         FormatStyle(3)  =   "frmAddGrupo_Habilitado.frx":066E
         FormatStyle(4)  =   "frmAddGrupo_Habilitado.frx":0722
         FormatStyle(5)  =   "frmAddGrupo_Habilitado.frx":07FA
         FormatStyle(6)  =   "frmAddGrupo_Habilitado.frx":08B2
         ImageCount      =   1
         ImagePicture(1) =   "frmAddGrupo_Habilitado.frx":0992
         PrinterProperties=   "frmAddGrupo_Habilitado.frx":0CAC
      End
      Begin GridEX20.GridEX GridEX4 
         Height          =   3240
         Left            =   5565
         TabIndex        =   6
         Top             =   225
         Width           =   4890
         _ExtentX        =   8625
         _ExtentY        =   5715
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmAddGrupo_Habilitado.frx":0E84
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmAddGrupo_Habilitado.frx":119E
         Column(2)       =   "frmAddGrupo_Habilitado.frx":1266
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmAddGrupo_Habilitado.frx":130A
         FormatStyle(2)  =   "frmAddGrupo_Habilitado.frx":1442
         FormatStyle(3)  =   "frmAddGrupo_Habilitado.frx":14F2
         FormatStyle(4)  =   "frmAddGrupo_Habilitado.frx":15A6
         FormatStyle(5)  =   "frmAddGrupo_Habilitado.frx":167E
         FormatStyle(6)  =   "frmAddGrupo_Habilitado.frx":1736
         ImageCount      =   1
         ImagePicture(1) =   "frmAddGrupo_Habilitado.frx":1816
         PrinterProperties=   "frmAddGrupo_Habilitado.frx":1B30
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3990
      TabIndex        =   7
      Top             =   4020
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmAddGrupo_Habilitado.frx":1D08
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Observacion"
      Height          =   195
      Left            =   120
      TabIndex        =   8
      Top             =   3720
      Width           =   900
   End
End
Attribute VB_Name = "frmAddGrupo_Habilitado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sCod_Fabrica As String
Public sCod_OrdPro As String
Public sNUm_SecOrd As String

Public sGrupo As String

Dim rsGridDisponiblesPaq As ADODB.Recordset
Dim rsGridSeleccionadosPaq As ADODB.Recordset

Public Sub CargarPaquetes()
Dim ssql As String
Dim vBookmark As Variant

ssql = "CF_MUESTRA_ORDPRO_GRUPOS_HABILITADO_PAQ_POR_HABILITAR   '$','$','$'"
ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd)

vBookmark = GridEX2.Row
GridEX2.ClearFields


Set GridEX2.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)
Set rsGridDisponiblesPaq = GridEX2.ADORecordset
RefrescaGridPaq GridEX2, rsGridDisponiblesPaq

'GridEX2.Columns("Cod_Present").Visible = False
'GridEX2.Columns("Paquete").Width = 405
'GridEX2.Columns("Cod_Present").Width = 400
'GridEX2.Columns("Presentación").Width = 2000
'GridEX2.Columns("Talla").Width = 1310
'GridEX2.Columns("Prendas").Width = 795
'GridEX2.Columns("Mermas").Width = 795
'GridEX2.Columns("Desde").Width = 630
'GridEX2.Columns("Hasta").Width = 675
GridEX2.Row = vBookmark
GridEX2.ContinuousScroll = True


ssql = "CF_MUESTRA_ORDPRO_GRUPOS_HABILITADO_PAQ_POR_HABILITAR   '$','$','$'"
ssql = VBsprintf(ssql, "", "", "")

GridEX4.ClearFields
  
Set GridEX4.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)
Set rsGridSeleccionadosPaq = GridEX4.ADORecordset
RefrescaGridPaq GridEX4, rsGridSeleccionadosPaq


'Set rsGridDisponiblesPaq = GridEXDispon.ADORecordset
'RefrescaGrid GridEXDispon, rsGridDisponibles

'GridEX2.Columns("Nro Autorización").ColumnType = jgexIconAndText
'GridEX2.Columns("Nro Autorización").HeaderIcon = 2
'GridEX2.Columns("Nro Autorización").DefaultIcon = 2


End Sub

Private Sub RefrescaGridPaq(ByRef GridEx As GridEx, ByRef rsGrid As ADODB.Recordset)
    Dim oGroup As JSGroup
    
    Set GridEx.ADORecordset = rsGrid
    GridEx.Refresh
    
'    GridEx.Columns("Cod_Present").Visible = False
'    GridEx.Columns("Paquete").Width = 405
'    GridEx.Columns("Cod_Present").Width = 400
'    GridEx.Columns("Presentación").Width = 2000
'    GridEx.Columns("Talla").Width = 1310
'    GridEx.Columns("Prendas").Width = 795
'    GridEx.Columns("Mermas").Width = 795
'    GridEx.Columns("Desde").Width = 630
'    GridEx.Columns("Hasta").Width = 675
'    GridEx.Columns("Key").Width = 0
    
    
    GridEx.ContinuousScroll = True
    GridEx.FrozenColumns = 3
        
    GridEx.Refresh
End Sub



Private Sub cmdAddAllPaq_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTendido As String

    iRowSave = GridEX2.Row

    If GridEX2.RowCount > 0 Then
        GridEX2.Row = 1
    End If

    iRowactual = GridEX2.Row

    Do While True
        GridEX2.Row = 1
        cmdAddpaq_Click
        If GridEX2.Row = 0 Then
            Exit Sub
        End If
    Loop
    GridEX2.Row = iRowSave
End Sub

Private Sub cmdAddpaq_Click()
    GridEX_To_GridEXPaq GridEX2, GridEX4, rsGridDisponiblesPaq, rsGridSeleccionadosPaq
End Sub

Private Sub GridEX_To_GridEXPaq(ByRef GridexOrg As GridEx, ByRef GridexDst As GridEx, ByRef rsGridOrg As ADODB.Recordset, ByRef rsGridDst As ADODB.Recordset)
    Dim iRow As Long
    iRow = GridexOrg.Row
    If GridexOrg.RowCount > 0 Then
        If Not GridexDst.Find(GridexDst.Columns("NUM_PAQUETE").Index, jgexEqual, GridexOrg.Value(GridexOrg.Columns("NUM_PAQUETE").Index)) Then
            
            If RTrim(GridexOrg.Value(GridexOrg.Columns("NUM_PAQUETE").Index)) <> "" Then
                rsGridOrg.Find "NUM_PAQUETE = " & GridexOrg.Value(GridexOrg.Columns("NUM_PAQUETE").Index), , , 1
            End If
            
            Set GridexDst.ADORecordset = Nothing
            rsGridDst.AddNew
                                       
            rsGridDst("NUM_PAQUETE").Value = GridexOrg.Value(GridexOrg.Columns("NUM_PAQUETE").Index)
            rsGridDst("NUM_PRENDAS").Value = GridexOrg.Value(GridexOrg.Columns("NUM_PRENDAS").Index)
            rsGridDst("NUM_MERMAS").Value = GridexOrg.Value(GridexOrg.Columns("NUM_MERMAS").Index)
            rsGridDst("Num_Prendas_Inicial").Value = GridexOrg.Value(GridexOrg.Columns("Num_Prendas_Inicial").Index)
            rsGridDst("Num_Prendas_FINAL").Value = GridexOrg.Value(GridexOrg.Columns("Num_Prendas_FINAL").Index)
 
            Set GridexDst.ADORecordset = rsGridDst
            
            RefrescaGridPaq GridexDst, rsGridDst
            
            If GridexOrg.RowCount > 0 Then
                
                rsGridOrg.Delete
                Set GridexOrg.ADORecordset = Nothing
                RefrescaGridPaq GridexOrg, rsGridOrg
            End If
            

        Else
            If GridexOrg.RowCount > 0 Then
                If RTrim(GridexOrg.Value(GridexOrg.Columns("NUM_PAQUETE").Index)) <> "" Then
                    rsGridOrg.Find "NUM_PAQUETE = " & GridexOrg.Value(GridexOrg.Columns("NUM_PAQUETE").Index), , , 1
                End If
            
                rsGridOrg.Delete
                Set GridexOrg.ADORecordset = Nothing
                RefrescaGridPaq GridexOrg, rsGridOrg
            End If
        
        End If
    End If
End Sub

Private Sub cmdDelAllpaq_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTend As String

iRowSave = GridEX4.Row
sTend = GridEX4.Value(GridEX4.Columns("NUM_PAQUETE").Index)

If GridEX4.RowCount > 0 Then
    GridEX4.Row = 1
End If

iRowactual = GridEX4.Row

Do While True
    GridEX4.Row = 1
    cmdDelpaq_Click
    If GridEX4.RowCount > 0 Then
        GridEX4.Row = 1
        iRowactual = GridEX4.Row
    End If

    If GridEX4.RowCount = 0 Then
        GridEX4.Row = iRowSave
        Exit Sub
    End If
Loop
GridEX4.Row = iRowSave

End Sub




Private Sub cmdDelpaq_Click()
    GridEX_To_GridEXPaq GridEX4, GridEX2, GridEX4.ADORecordset, GridEX2.ADORecordset
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "GUARDAR"
        Call Generar
    Case "CANCELAR"
        Unload Me
End Select
End Sub

Private Sub Generar()
On Error GoTo errores
Dim ssql As String
Dim sPaquetes As String
Dim adoRs As New ADODB.Recordset
Dim adoRsGrilla As Recordset

Dim strGrupo As String
Dim strAccion As String
Dim i As Long


If sGrupo = "" Then
    ssql = "CF_MAN_ORDPRO_GRUPOS_HABILITADO   '$','$','$','$',$,'$'"
    ssql = VBsprintf(ssql, "I", sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd, 0, txtObservacion.Text)
    Set adoRs = CargarRecordSetDesconectado(ssql, cCONNECT)
    strGrupo = adoRs(0).Value
    strAccion = "I"
Else
    strGrupo = sGrupo
    strAccion = "I"
End If

sPaquetes = ""

Set adoRsGrilla = GridEX4.ADORecordset

For i = 1 To GridEX4.RowCount
    GridEX4.Row = i
    ssql = "CF_MAN_ORDPRO_GRUPOS_HABILITADO_PAQ '$','$','$','$',$,'$'"
    ssql = VBsprintf(ssql, strAccion, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd, strGrupo, GridEX4.Value(GridEX4.Columns("NUM_PAQUETE").Index))
    ExecuteCommandSQL cCONNECT, ssql
    
    adoRsGrilla.Find "NUM_PAQUETE = " & GridEX4.Value(GridEX4.Columns("NUM_PAQUETE").Index), , , 1
    adoRsGrilla.Delete
    RefrescaGridPaq GridEX4, adoRsGrilla
    
Next



    

Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Unload Me
Exit Sub

errores:
    errores err.Number

End Sub

