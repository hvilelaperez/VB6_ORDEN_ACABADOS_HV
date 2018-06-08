VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmCF_OrdPro_Operaciones 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Operaciones de la Orden"
   ClientHeight    =   7065
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12615
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7065
   ScaleWidth      =   12615
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraFiltro 
      Caption         =   "Filtro"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   187
      TabIndex        =   4
      Top             =   -15
      Width           =   12240
      Begin VB.TextBox txtCod_OrdPro 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1365
         TabIndex        =   8
         Top             =   195
         Width           =   1500
      End
      Begin VB.TextBox txtCo_CodOrdPro 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1365
         TabIndex        =   7
         Top             =   555
         Width           =   1500
      End
      Begin VB.TextBox txtNum_SecOrd 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   6360
         TabIndex        =   6
         Top             =   195
         Width           =   1380
      End
      Begin VB.TextBox txtNum_Numerado 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   6360
         TabIndex        =   5
         Top             =   555
         Width           =   1365
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Orden:"
         Height          =   195
         Left            =   405
         TabIndex        =   12
         Top             =   285
         Width           =   480
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "O/C:"
         Height          =   195
         Left            =   390
         TabIndex        =   11
         Top             =   615
         Width           =   345
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Secuencia:"
         Height          =   195
         Left            =   5115
         TabIndex        =   10
         Top             =   285
         Width           =   810
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Nro. Numerado:"
         Height          =   195
         Left            =   5115
         TabIndex        =   9
         Top             =   615
         Width           =   1125
      End
   End
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Salir"
      Height          =   270
      Left            =   10950
      TabIndex        =   3
      Top             =   6720
      Width           =   1550
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   660
      Left            =   0
      TabIndex        =   2
      Top             =   5940
      Width           =   12510
      _ExtentX        =   22066
      _ExtentY        =   1164
      Custom          =   $"frmCF_OrdPro_Operaciones.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1550
      ControlHeigth   =   630
      ControlSeparator=   10
   End
   Begin VB.Frame fraLista 
      Height          =   4935
      Left            =   30
      TabIndex        =   0
      Top             =   930
      Width           =   12465
      Begin GridEX20.GridEX gexLista 
         Height          =   4590
         Left            =   120
         TabIndex        =   1
         Top             =   180
         Width           =   12255
         _ExtentX        =   21616
         _ExtentY        =   8096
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
         Column(1)       =   "frmCF_OrdPro_Operaciones.frx":037F
         Column(2)       =   "frmCF_OrdPro_Operaciones.frx":0447
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmCF_OrdPro_Operaciones.frx":04EB
         FormatStyle(2)  =   "frmCF_OrdPro_Operaciones.frx":0623
         FormatStyle(3)  =   "frmCF_OrdPro_Operaciones.frx":06D3
         FormatStyle(4)  =   "frmCF_OrdPro_Operaciones.frx":0787
         FormatStyle(5)  =   "frmCF_OrdPro_Operaciones.frx":085F
         FormatStyle(6)  =   "frmCF_OrdPro_Operaciones.frx":0917
         ImageCount      =   0
         PrinterProperties=   "frmCF_OrdPro_Operaciones.frx":09F7
      End
   End
End
Attribute VB_Name = "frmCF_OrdPro_Operaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varNum_SecOrd As String
Public varParent As Object
Dim strSQL As String
Public SID As String
Public SID1 As String
'ACTIVARDESACTOPERTERCERO
Sub ACTIVARDESACTOPERTERCERO()
    On Error GoTo Salvar_DatosErr
    
        strSQL = "EXEC UP_MAN_CAMBIAESTADO_CFORDPROOPERACIONES_TERCEROS'" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varNum_SecOrd & "','" & _
        gexLista.Value(gexLista.Columns("Cod_BlqPre").Index) & "','" & _
        gexLista.Value(gexLista.Columns("Secuencia").Index) & "'"
                
    ExecuteSQL cCONNECT, strSQL

    Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
    
Salvar_DatosErr:

    ErrorHandler err, "Salvar_Datos"
End Sub

Sub ACTIVARDESACTHABMOD()
    On Error GoTo Salvar_DatosErr
    
        strSQL = "EXEC UP_MAN_CAMBIAESTADO_CFORDPROHABILATAMODULOS'" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varNum_SecOrd & "','" & _
        gexLista.Value(gexLista.Columns("Cod_BlqPre").Index) & "','" & _
        gexLista.Value(gexLista.Columns("Secuencia").Index) & "'"
                
    ExecuteSQL cCONNECT, strSQL

    Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
    
Salvar_DatosErr:

    ErrorHandler err, "Salvar_Datos"
End Sub


Sub CAMBIAR_ESTADO()
    Dim Con As New ADODB.Connection
    On Error GoTo Salvar_DatosErr
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans

        strSQL = "EXEC UP_MAN_CAMBIAESTADO_CFORDPROOPERACIONES '" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varNum_SecOrd & "','" & _
        gexLista.Value(gexLista.Columns("Cod_BlqPre").Index) & "','" & _
        gexLista.Value(gexLista.Columns("Secuencia").Index) & "'"
        
        Con.Execute strSQL
       
        Con.CommitTrans
        
    Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub

Public Sub CargarOperaciones()

Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle

Dim fmtCon As JSFmtCondition
Dim c As JSColumn
Dim vl As JSValueList
Dim rsGridCopia As ADODB.Recordset
Dim oData As Object

strSQL = "EXEC UP_SEL_CFORDPRO_OPERACIONES  '" & Me.varCod_Fabrica & "','" & Me.varCod_OrdPro & "','" & Me.varNum_SecOrd & "'"

gexLista.ClearFields
  
Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

Call CONFIGURAR_GRID

Set oGroup = gexLista.Groups.Add(gexLista.Columns("BLOQUE").Index, jgexSortAscending)

gexLista.BackColorRowGroup = &H80000005

gexLista.DefaultGroupMode = jgexDGMCollapsed
gexLista.CollapseAll

gexLista.FrozenColumns = 3

gexLista.ContinuousScroll = True
  
'Strsql = "SM_MUESTRA_OPERACIONES_A_IMPRIMIR  '$','$','$'"
'Strsql = VBsprintf(Strsql, "", "", "")

'GridEX3.ClearFields
  
'Set GridEX3.ADORecordset = CargarRecordSetDesconectado(Strsql, cConnect)
'Set rsGridOperaciones = GridEX3.ADORecordset
'RefrescaGridOperaciones

End Sub


Public Sub CONFIGURAR_GRID()

    Me.gexLista.Columns("Cod_Fabrica").Visible = False
    Me.gexLista.Columns("Cod_OrdPro").Visible = False
    Me.gexLista.Columns("Num_SecOrd").Visible = False
    Me.gexLista.Columns("Cod_BlqPre").Visible = False
    Me.gexLista.Columns("BLOQUE").Visible = False
    Me.gexLista.Columns("Secuencia").Visible = False
    Me.gexLista.Columns("Cod_Operacion_Costura").Visible = False
    Me.gexLista.Columns("Cod_Variante_Operacion").Visible = False
    Me.gexLista.Columns("Cod_FamMaq_Costura").Visible = False
    Me.gexLista.Columns("Cod_GruFamMaq_Costura").Visible = False
    Me.gexLista.Columns("Cod_Marcada").Visible = False

    Me.gexLista.Columns("OPERACION_COSTURA").Caption = "Ope. Costura"
    Me.gexLista.Columns("OPERACION_COSTURA").Width = 3000
    Me.gexLista.Columns("VARIANTE").Caption = "Variante"
    Me.gexLista.Columns("VARIANTE").Width = 2000
    Me.gexLista.Columns("Tie_Estandar_Ope").Caption = "T/S"
    Me.gexLista.Columns("Tie_Estandar_Ope").Width = 825
    Me.gexLista.Columns("FAMMAQ").Caption = "Fam. Máquina"
    Me.gexLista.Columns("FAMMAQ").Width = 1500
    Me.gexLista.Columns("GRUFAM").Caption = "Grupo Máquina"
    Me.gexLista.Columns("GRUFAM").Width = 1500
    Me.gexLista.Columns("Flg_Status_Operacion").Caption = "Status"
    Me.gexLista.Columns("Flg_Status_Operacion").Width = 645
    
    Me.gexLista.Columns("Num_Prendas_Terminadas").Caption = "Pren. Term."
    Me.gexLista.Columns("Num_Prendas_Terminadas").Width = 1000
    Me.gexLista.Columns("Num_Prendas_Anuladas").Caption = "Pren. Anul."
    Me.gexLista.Columns("Num_Prendas_Anuladas").Width = 1000
    Me.gexLista.Columns("Num_Mermas").Caption = "Mermas"
    Me.gexLista.Columns("Num_Mermas").Width = 1000
    
    Me.gexLista.Columns("Num_Operacion_Generada").Caption = "N. Oper. Gen"
    Me.gexLista.Columns("Num_Operacion_Generada").Width = 810
    
    
    
End Sub


Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    
    Me.FunctButt1.FunctionsUser = sSeguridad
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    If Not gexLista.IsGroupItem(gexLista.Row) Then
        Dim Eliminar As Integer
        Select Case ActionName
            Case "ANULACION-REVERSION"
                        If MsgBox("Esta usted seguro de acceder a esta opcion?.", vbQuestion + vbYesNo + vbDefaultButton2, "Mensaje") = vbYes Then
                            Call Me.CAMBIAR_ESTADO
                            Call Me.CargarOperaciones
                        End If
                        
            Case "INCORPORAR"
                        Load frmAddOperacionVariante
                        frmAddOperacionVariante.varCod_Fabrica = Me.varCod_Fabrica
                        frmAddOperacionVariante.varCod_OrdPro = Me.varCod_OrdPro
                        frmAddOperacionVariante.varNum_SecOrd = Me.varNum_SecOrd
                        frmAddOperacionVariante.varCod_BlqPre = gexLista.Value(gexLista.Columns("Cod_BlqPre").Index)
                        frmAddOperacionVariante.Show 1
                        
                        Set frmAddOperacionVariante = Nothing
                        Call Me.CargarOperaciones
                        
            Case "VERTICKETS"
                        Load frmVerTickets
                        frmVerTickets.varCod_Fabrica = Me.varCod_Fabrica
                        frmVerTickets.varCod_OrdPro = Me.varCod_OrdPro
                        frmVerTickets.varNum_SecOrd = Me.varNum_SecOrd
                        frmVerTickets.varCod_BlqPre = gexLista.Value(gexLista.Columns("Cod_BlqPre").Index)
                        frmVerTickets.varSecuencia = gexLista.Value(gexLista.Columns("Secuencia").Index)
                        frmVerTickets.varOperacion = gexLista.Value(gexLista.Columns("OPERACION_COSTURA").Index)
                        frmVerTickets.varVariante = gexLista.Value(gexLista.Columns("VARIANTE").Index)
                        frmVerTickets.varNumerado = txtNum_Numerado.Text
                        frmVerTickets.CARGA_GRID
                        frmVerTickets.Show 1
                        Set frmVerTickets = Nothing
            Case "ADICIONAR-BLOQUE"
                        Load frmIncorporarBloque
                        frmIncorporarBloque.varCod_Fabrica = Me.varCod_Fabrica
                        frmIncorporarBloque.varCod_OrdPro = Me.varCod_OrdPro
                        frmIncorporarBloque.varNum_SecOrd = Me.varNum_SecOrd
                        frmIncorporarBloque.Show 1
                        Set frmIncorporarBloque = Nothing
                        Call Me.CargarOperaciones
            Case "OPERMASIVA"
                Load FrmAddOperacionMasiva
                FrmAddOperacionMasiva.sFabrica = Me.varCod_Fabrica
                FrmAddOperacionMasiva.sCod_OrdPro = Me.varCod_OrdPro
                FrmAddOperacionMasiva.sNUm_SecOrd = Me.varNum_SecOrd
                FrmAddOperacionMasiva.varCod_BlqPre = Mid(gexLista.Value(gexLista.Columns("BLOQUE").Index), 1, 4)
                FrmAddOperacionMasiva.TxtBloque = gexLista.Value(gexLista.Columns("BLOQUE").Index)
                FrmAddOperacionMasiva.Show 1
                Set FrmAddOperacionMasiva = Nothing
                Call Me.CargarOperaciones
            Case "ACTDESOPTERC"
                        If MsgBox("Esta usted seguro de acceder a esta opcion?.", vbQuestion + vbYesNo + vbDefaultButton2, "Mensaje") = vbYes Then
                            Call Me.ACTIVARDESACTOPERTERCERO
                            Call Me.CargarOperaciones
                        End If
            Case "ACTDESHABMOD"
                        If MsgBox("Esta usted seguro de acceder a esta opcion?.", vbQuestion + vbYesNo + vbDefaultButton2, "Mensaje") = vbYes Then
                            Call Me.ACTIVARDESACTHABMOD
                            Call Me.CargarOperaciones
                        End If
            Case "CAMCODOPE"
                SID = Me.gexLista.Value(Me.gexLista.Columns("BLOQUE").Index)
                SID1 = Me.gexLista.Value(Me.gexLista.Columns("Cod_Operacion_Costura").Index)
                Load Frm_CambioCodOperacion
                Frm_CambioCodOperacion.sFabrica = Me.varCod_Fabrica
                Frm_CambioCodOperacion.sCod_OrdPro = Me.varCod_OrdPro
                Frm_CambioCodOperacion.sNUm_SecOrd = Me.varNum_SecOrd
                Frm_CambioCodOperacion.varCod_BlqPre = Mid(Me.gexLista.Value(Me.gexLista.Columns("BLOQUE").Index), 1, 4)
                Frm_CambioCodOperacion.TxtBloque = Me.gexLista.Value(Me.gexLista.Columns("BLOQUE").Index)
                Frm_CambioCodOperacion.TxtCod_OpeCostura = Me.gexLista.Value(Me.gexLista.Columns("Cod_Operacion_Costura").Index)
                Frm_CambioCodOperacion.TxtDes_OpeCostura = Me.gexLista.Value(Me.gexLista.Columns("OPERACION_COSTURA").Index)
                Frm_CambioCodOperacion.vSecuencia = Me.gexLista.Value(Me.gexLista.Columns("Secuencia").Index)
                Frm_CambioCodOperacion.TxtCod_VarianteOperacion = Me.gexLista.Value(Me.gexLista.Columns("Cod_Variante_Operacion").Index)
                Frm_CambioCodOperacion.iBloque = Me.gexLista.Columns("BLOQUE").Index
                
                Frm_CambioCodOperacion.Show 1
                Set Frm_CambioCodOperacion = Nothing
        End Select
    Else
        Select Case ActionName
            Case "ADICIONAR-BLOQUE"
                        Load frmIncorporarBloque
                        frmIncorporarBloque.varCod_Fabrica = Me.varCod_Fabrica
                        frmIncorporarBloque.varCod_OrdPro = Me.varCod_OrdPro
                        frmIncorporarBloque.varNum_SecOrd = Me.varNum_SecOrd
                        frmIncorporarBloque.Show 1
                        Set frmIncorporarBloque = Nothing
                        Call Me.CargarOperaciones
            Case "OPERMASIVA"
                Load FrmAddOperacionMasiva
                FrmAddOperacionMasiva.sFabrica = Me.varCod_Fabrica
                FrmAddOperacionMasiva.sCod_OrdPro = Me.varCod_OrdPro
                FrmAddOperacionMasiva.sNUm_SecOrd = Me.varNum_SecOrd
                FrmAddOperacionMasiva.TxtBloque = gexLista.Value(gexLista.Columns("BLOQUE").Index)
                FrmAddOperacionMasiva.Show 1
                Set FrmAddOperacionMasiva = Nothing
                Call Me.CargarOperaciones
        End Select
        
        
    End If
End Sub

Public Sub CargarOperaciones1()

Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle

Dim fmtCon As JSFmtCondition
Dim c As JSColumn
Dim vl As JSValueList
Dim rsGridCopia As ADODB.Recordset
Dim oData As Object

strSQL = "EXEC UP_SEL_CFORDPRO_OPERACIONES  '" & Me.varCod_Fabrica & "','" & Me.varCod_OrdPro & "','" & Me.varNum_SecOrd & "'"

gexLista.ClearFields
  
Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
Call CONFIGURAR_GRID
Set oGroup = gexLista.Groups.Add(gexLista.Columns("BLOQUE").Index, jgexSortAscending)

gexLista.BackColorRowGroup = &H80000005
gexLista.DefaultGroupMode = jgexDGMCollapsed
gexLista.CollapseAll
gexLista.FrozenColumns = 3
gexLista.ContinuousScroll = True
  
'Call gexLista.Find(jGrupo, jgexEqual, frmCF_OrdPro_Operaciones.SID)
'If Me.gexLista.Groups(gexLista.Columns("BLOQUE").Index) = jGrupo Then
    'MsgBox "Numero:" & Me.gexLista.Groups(jGrupo).Index
'End If
'Set oGroup = Nothing
'Set Me.gexLista.ADORecordset = Nothing
End Sub

