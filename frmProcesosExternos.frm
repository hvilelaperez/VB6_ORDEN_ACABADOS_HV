VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmProcesosExternos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Procesos Externos"
   ClientHeight    =   5910
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7515
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5910
   ScaleWidth      =   7515
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Salir"
      Height          =   480
      Left            =   5970
      TabIndex        =   3
      Top             =   5250
      Width           =   1155
   End
   Begin VB.Frame fraDatos 
      Caption         =   "Datos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5115
      Left            =   45
      TabIndex        =   1
      Top             =   30
      Width           =   7290
      Begin GridEX20.GridEX gexLista 
         Height          =   4665
         Left            =   180
         TabIndex        =   2
         Top             =   285
         Width           =   6960
         _ExtentX        =   12277
         _ExtentY        =   8229
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmProcesosExternos.frx":0000
         Column(2)       =   "frmProcesosExternos.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmProcesosExternos.frx":016C
         FormatStyle(2)  =   "frmProcesosExternos.frx":02A4
         FormatStyle(3)  =   "frmProcesosExternos.frx":0354
         FormatStyle(4)  =   "frmProcesosExternos.frx":0408
         FormatStyle(5)  =   "frmProcesosExternos.frx":04E0
         FormatStyle(6)  =   "frmProcesosExternos.frx":0598
         ImageCount      =   0
         PrinterProperties=   "frmProcesosExternos.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   225
      TabIndex        =   0
      Top             =   5250
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmProcesosExternos.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmProcesosExternos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String

Dim strBusqueda As String

Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varNum_SecOrd As String

Sub CARGA_GRID()
    
    If Me.gexLista.RowCount > 0 Then
        'strBusqueda = gexListaBloque.Value(gexListaBloque.Columns("Cod_BlqPre").Index)
    Else
        strBusqueda = ""
    End If
    
    'Esta cadena es para devolver el Codigo de Cliente
    Strsql = "EXEC UP_SEL_CFORDPROPROCESOS '" & Me.varCod_Fabrica & "','" & Me.varCod_OrdPro & "','" & Me.varNum_SecOrd & "'"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cConnect)
    
    SetGeneralGridEX gexLista, 0, 1
    
    Call Me.gexLista.Find(4, jgexEqual, strBusqueda)
    
    Call CONFIGURAR_GRID
    
    If gexLista.RowCount > 0 Then
        gexLista.Enabled = True
        HabilitaMant Me.FunctButt1, "ADICIONAR/MODIFICAR/ELIMINAR"
    Else
        gexLista.Enabled = False
        HabilitaMant Me.FunctButt1, "ADICIONAR"
    End If

End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
                    Load frmAddProExternos
                    frmAddProExternos.varCod_Fabrica = Me.varCod_Fabrica
                    frmAddProExternos.varCod_OrdPro = Me.varCod_OrdPro
                    frmAddProExternos.varNum_SecOrd = Me.varNum_SecOrd
                    frmAddProExternos.sTipo = "I"
                    
                    'frmAddProExternos.txtCod_item = gexLista.Value(gexLista.Columns("Cod_Item").Index)
                    'frmAddProExternos.txtDes_Item = gexLista.Value(gexLista.Columns("Des_Item").Index)
                    'Call BuscaCampo(frmAddProExternos.cboUni_MedidaControl, 2, gexLista.Value(gexLista.Columns("Uni_MedidaControl").Index))
                    
                    frmAddProExternos.CARGA_DATOS
                    frmAddProExternos.Show 1
                    Set frmAddProExternos = Nothing
                    
                    Call Me.CARGA_GRID
                    
        Case "MODIFICAR"
        
                    strBusqueda = gexLista.Value(gexLista.Columns("Cod_Item").Index)
        
                    Load frmAddProExternos
                    frmAddProExternos.varCod_Fabrica = Me.varCod_Fabrica
                    frmAddProExternos.varCod_OrdPro = Me.varCod_OrdPro
                    frmAddProExternos.varNum_SecOrd = Me.varNum_SecOrd
                    frmAddProExternos.sTipo = "U"
                    
                    frmAddProExternos.txtCod_item = gexLista.Value(gexLista.Columns("Cod_Item").Index)
                    frmAddProExternos.txtDes_Item = gexLista.Value(gexLista.Columns("Des_Item").Index)
                    Call BuscaCombo1(gexLista.Value(gexLista.Columns("Uni_MedidaControl").Index), 2, frmAddProExternos.cboUni_MedidaControl)
                    
                    frmAddProExternos.CARGA_DATOS
                    frmAddProExternos.Show 1
                    Set frmAddProExternos = Nothing
                    
                    Call Me.CARGA_GRID
                    
        Case "ELIMINAR"
                    
    End Select
End Sub


Public Sub CONFIGURAR_GRID()
    
    Me.gexLista.Columns("Cod_Fabrica").Visible = False
    Me.gexLista.Columns("Cod_OrdPro").Visible = False
    Me.gexLista.Columns("Num_SecOrd").Visible = False
    Me.gexLista.Columns("Cod_Item").Visible = False
    
    Me.gexLista.Columns("ITEM").Caption = "Item"
    Me.gexLista.Columns("ITEM").Width = 5000
    Me.gexLista.Columns("Uni_MedidaControl").Caption = "U.M."
    Me.gexLista.Columns("Uni_MedidaControl").Width = 1000

End Sub
