VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmOCPrendas_Operaciones 
   Caption         =   "Operaciones de O/C Prendas"
   ClientHeight    =   6690
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11190
   LinkTopic       =   "Form1"
   ScaleHeight     =   6690
   ScaleWidth      =   11190
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraLista 
      Height          =   4935
      Left            =   45
      TabIndex        =   11
      Top             =   915
      Width           =   11070
      Begin GridEX20.GridEX gexLista 
         Height          =   4590
         Left            =   120
         TabIndex        =   12
         Top             =   180
         Width           =   10845
         _ExtentX        =   19129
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
         Column(1)       =   "frmOCPrendas_Operaciones.frx":0000
         Column(2)       =   "frmOCPrendas_Operaciones.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmOCPrendas_Operaciones.frx":016C
         FormatStyle(2)  =   "frmOCPrendas_Operaciones.frx":02A4
         FormatStyle(3)  =   "frmOCPrendas_Operaciones.frx":0354
         FormatStyle(4)  =   "frmOCPrendas_Operaciones.frx":0408
         FormatStyle(5)  =   "frmOCPrendas_Operaciones.frx":04E0
         FormatStyle(6)  =   "frmOCPrendas_Operaciones.frx":0598
         ImageCount      =   0
         PrinterProperties=   "frmOCPrendas_Operaciones.frx":0678
      End
   End
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Salir"
      Height          =   525
      Left            =   9735
      TabIndex        =   9
      Top             =   5955
      Width           =   1395
   End
   Begin VB.Frame fraFiltro 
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
      Left            =   45
      TabIndex        =   0
      Top             =   -30
      Width           =   11070
      Begin VB.TextBox txtCod_OrdPro 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1365
         TabIndex        =   4
         Top             =   195
         Width           =   1500
      End
      Begin VB.TextBox txtCo_CodOrdPro 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1365
         TabIndex        =   3
         Top             =   555
         Width           =   1500
      End
      Begin VB.TextBox txtNum_SecOrd 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   6360
         TabIndex        =   2
         Top             =   195
         Width           =   1380
      End
      Begin VB.TextBox txtNum_Numerado 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   6360
         TabIndex        =   1
         Top             =   570
         Width           =   1365
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Orden:"
         Height          =   195
         Left            =   405
         TabIndex        =   8
         Top             =   285
         Width           =   480
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "O/C:"
         Height          =   195
         Left            =   390
         TabIndex        =   7
         Top             =   615
         Width           =   345
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Secuencia:"
         Height          =   195
         Left            =   5115
         TabIndex        =   6
         Top             =   285
         Width           =   810
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Nro. Numerado:"
         Height          =   195
         Left            =   5115
         TabIndex        =   5
         Top             =   615
         Width           =   1125
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   135
      TabIndex        =   10
      Top             =   5970
      Width           =   6240
      _ExtentX        =   11007
      _ExtentY        =   1191
      Custom          =   $"frmOCPrendas_Operaciones.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1150
      ControlHeigth   =   650
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmOCPrendas_Operaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varcodTarifado As String
Public varcodVarianteTarifado As String
Public varCod_present As Long
Public varParent As Object
Dim Strsql As String

Public Sub CargarOperaciones()

Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle

Dim fmtCon As JSFmtCondition
Dim c As JSColumn
Dim vl As JSValueList
Dim rsGridCopia As ADODB.Recordset
Dim oData As Object

Strsql = "EXEC UP_SEL_CFORDPRO_OPERACIONES_PRENDAS  '" & Me.varCod_Fabrica & "','" & Me.varCod_OrdPro & "','" & Me.varcodTarifado & "','" & Me.varcodVarianteTarifado & "','" & Me.varCod_present & "'"

gexLista.ClearFields
  
Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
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
    Me.gexLista.Columns("Cod_Tarifado").Visible = False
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

 
txtCod_OrdPro.Text = varCod_OrdPro
txtNum_Numerado.Text = varcodTarifado

'            frmCF_OrdPro_Operaciones.varCod_Fabrica = txtCod_Fabrica.Text
'            frmCF_OrdPro_Operaciones.varCod_OrdPro = GridEX1.Value(GridEX1.Columns("Orden").Index)
'            frmCF_OrdPro_Operaciones.varNum_SecOrd = GridEX1.Value(GridEX1.Columns("Sec").Index)
'
'            frmCF_OrdPro_Operaciones.txtCod_OrdPro = GridEX1.Value(GridEX1.Columns("Orden").Index)
'            frmCF_OrdPro_Operaciones.txtNum_SecOrd = GridEX1.Value(GridEX1.Columns("Sec").Index)
'            frmCF_OrdPro_Operaciones.txtCo_CodOrdPro = GridEX1.Value(GridEX1.Columns("O/Corte").Index)
'            frmCF_OrdPro_Operaciones.txtNum_Numerado = GridEX1.Value(GridEX1.Columns("Numerado").Index)

'
'3   Cod_Fabrica Cod_Fabrica (char)  3   0
'2   Cod_OrdPro  Cod_OrdPro (char)   5   0
'2   Num_SecOrd  char    3   0
'2   Cod_BlqPre  char    4   0
'
'
'3   Cod_Fabrica Cod_Fabrica (char)  3   0
'2   Cod_OrdPro  Cod_OrdPro (char)   5   0
'2   Cod_Tarifado    Cod_EstPro (char)   5   0
'2   Cod_Variante_Tarifado   char    1   0
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    
    If Not gexLista.IsGroupItem(gexLista.Row) Then
  
        Dim ELIMINAR As Integer
        Select Case ActionName
            Case "ANULACION-REVERSION"
                If MsgBox("Esta usted seguro de acceder a esta opcion?.", vbQuestion + vbYesNo + vbDefaultButton2, "Mensaje") = vbYes Then
                    Call Me.CAMBIAR_ESTADO
                    Call Me.CargarOperaciones
                End If
                
            Case "INCORPORAR"
          
                  Load frmOCPrendas_AddOperacionVariante
                  frmOCPrendas_AddOperacionVariante.varCod_Fabrica = Me.varCod_Fabrica
                  frmOCPrendas_AddOperacionVariante.varCod_OrdPro = Me.varCod_OrdPro
                  frmOCPrendas_AddOperacionVariante.varCod_present = Me.varCod_present
                  frmOCPrendas_AddOperacionVariante.varcodTarifado = Me.varcodTarifado
                  frmOCPrendas_AddOperacionVariante.varcodVarianteTarifado = Me.varcodVarianteTarifado
                  frmOCPrendas_AddOperacionVariante.varCod_BlqPre = gexLista.Value(gexLista.Columns("Cod_BlqPre").Index)
                  frmOCPrendas_AddOperacionVariante.Show 1
                        
                  Set frmOCPrendas_AddOperacionVariante = Nothing
                  Call Me.CargarOperaciones
                        
                
            Case "VERTICKETS"
                       
                        frmVerTicketsPrendas.varCod_Fabrica = Me.varCod_Fabrica
                        frmVerTicketsPrendas.varCod_OrdPro = Me.varCod_OrdPro
                        frmVerTicketsPrendas.varCod_Tarifado = Me.varcodTarifado
                        frmVerTicketsPrendas.varCod_Variante_Tarifado = Me.varcodVarianteTarifado
                        frmVerTicketsPrendas.varCod_present = Me.varCod_present
                        frmVerTicketsPrendas.varCod_BlqPre = gexLista.Value(gexLista.Columns("Cod_BlqPre").Index)
                        frmVerTicketsPrendas.varSecuencia = gexLista.Value(gexLista.Columns("Secuencia").Index)
                        frmVerTicketsPrendas.varOperacion = gexLista.Value(gexLista.Columns("OPERACION_COSTURA").Index)
                        frmVerTicketsPrendas.varVariante = gexLista.Value(gexLista.Columns("VARIANTE").Index)
                        frmVerTicketsPrendas.varNumerado = txtNum_Numerado.Text
                        frmVerTicketsPrendas.CARGA_GRID
                        frmVerTicketsPrendas.Show 1
                        Set frmVerTicketsPrendas = Nothing
            Case "ADICIONAR-BLOQUE"
                        Load frmOCPrendas_IncorporarBloque
                        frmOCPrendas_IncorporarBloque.varCod_Fabrica = Me.varCod_Fabrica
                        frmOCPrendas_IncorporarBloque.varCod_OrdPro = Me.varCod_OrdPro
                        frmOCPrendas_IncorporarBloque.varCod_present = Me.varCod_present
                        frmOCPrendas_IncorporarBloque.varcodTarifado = Me.varcodTarifado
                        frmOCPrendas_IncorporarBloque.varcodVarianteTarifado = Me.varcodVarianteTarifado
                        frmOCPrendas_IncorporarBloque.Show 1
                        Set frmOCPrendas_IncorporarBloque = Nothing
                        Call Me.CargarOperaciones
            Case "OPERMASIVA"
       
                
        End Select
    Else
        
        Select Case ActionName
            Case "ADICIONAR-BLOQUE"
                         Load frmOCPrendas_IncorporarBloque
                        frmOCPrendas_IncorporarBloque.varCod_Fabrica = Me.varCod_Fabrica
                        frmOCPrendas_IncorporarBloque.varCod_OrdPro = Me.varCod_OrdPro
                        frmOCPrendas_IncorporarBloque.varCod_present = Me.varCod_present
                        frmOCPrendas_IncorporarBloque.varcodTarifado = Me.varcodTarifado
                        frmOCPrendas_IncorporarBloque.varcodVarianteTarifado = Me.varcodVarianteTarifado
                        frmOCPrendas_IncorporarBloque.Show 1
                        Set frmOCPrendas_IncorporarBloque = Nothing
                        Call Me.CargarOperaciones
            Case "OPERMASIVA"
 
        End Select
        
    End If
End Sub

Sub CAMBIAR_ESTADO()
    Dim Con As New ADODB.Connection
    On Error GoTo Salvar_DatosErr
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans

        Strsql = "EXEC UP_MAN_CAMBIAESTADO_CFORDPROOPERACIONES_PRENDAS '" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varCod_present & "','" & _
        Me.varcodTarifado & "','" & _
        Me.varcodVarianteTarifado & "','" & _
        gexLista.Value(gexLista.Columns("Cod_BlqPre").Index) & "','" & _
        gexLista.Value(gexLista.Columns("Secuencia").Index) & "'"
        
        Con.Execute Strsql
       
        Con.CommitTrans
        
    Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub




