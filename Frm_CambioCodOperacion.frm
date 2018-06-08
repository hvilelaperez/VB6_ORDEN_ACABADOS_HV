VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_CambioCodOperacion 
   Caption         =   "Cambio de Codigo de Operación"
   ClientHeight    =   2130
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6885
   LinkTopic       =   "Form1"
   ScaleHeight     =   2130
   ScaleWidth      =   6885
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2040
      TabIndex        =   4
      Top             =   1560
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_CambioCodOperacion.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   6855
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   265
         Left            =   2700
         TabIndex        =   1
         Top             =   600
         Width           =   270
      End
      Begin VB.TextBox TxtBloque 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1680
         TabIndex        =   8
         Top             =   240
         Width           =   3855
      End
      Begin VB.TextBox TxtCod_VarianteOperacion 
         Height          =   285
         Left            =   1680
         TabIndex        =   3
         Top             =   960
         Width           =   975
      End
      Begin VB.TextBox TxtDes_OpeCostura 
         Height          =   285
         Left            =   3000
         TabIndex        =   2
         Top             =   600
         Width           =   3735
      End
      Begin VB.TextBox TxtCod_OpeCostura 
         Height          =   285
         Left            =   1680
         TabIndex        =   0
         Top             =   600
         Width           =   975
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Bloque"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   315
         Width           =   495
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Variante Costura"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   1080
         Width           =   1170
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Operacion Costura"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   680
         Width           =   1320
      End
   End
End
Attribute VB_Name = "Frm_CambioCodOperacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public sFabrica As String
Public sCod_OrdPro As String
Public sNUm_SecOrd As String
Public varCod_BlqPre As String
Public vSecuencia As String
Public iBloque As Integer

Private Sub Command1_Click()
Call BUSCA_OPERACIONCOSTURA
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    If VALIDA_DATOS = False Then Exit Sub
    Call INCORPORAR_OPERACIONES
    Call frmCF_OrdPro_Operaciones.CargarOperaciones1
    'Call frmCF_OrdPro_Operaciones.CargarOperaciones1(iBloque)
    'gexLista.IsGroupItem(gexLista.Row)
    
    'If frmCF_OrdPro_Operaciones.gexLista.Value(frmCF_OrdPro_Operaciones.gexLista.Columns("SECUENCIA").Index) <> "NULL" Then
        'Call frmCF_OrdPro_Operaciones.gexLista.Find(frmCF_OrdPro_Operaciones.gexLista.Columns("BLOQUE").Index, jgexEqual, frmCF_OrdPro_Operaciones.SID)
    'Call frmCF_OrdPro_Operaciones.gexLista.Find(iBloque, jgexEqual, frmCF_OrdPro_Operaciones.SID)
    'Call frmCF_OrdPro_Operaciones.gexLista.Find(frmCF_OrdPro_Operaciones.gexLista.Columns("Cod_Operacion_Costura").Index, jgexEqual, frmCF_OrdPro_Operaciones.SID1)
    'End If
    Unload Me
Case "SALIR"
    Unload Me
End Select
End Sub


Sub INCORPORAR_OPERACIONES()
Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans
   
        strSQL = "EXEC cf_up_actualiza_cod_operacion_ordpro_operaciones '" & _
        sFabrica & "','" & _
        sCod_OrdPro & "','" & _
        sNUm_SecOrd & "','" & _
        varCod_BlqPre & "','" & _
        vSecuencia & "','" & _
        Trim(TxtCod_OpeCostura.Text) & "','" & _
        Trim(TxtCod_VarianteOperacion.Text) & "','" & _
        vusu & "','" & _
        ComputerName & "'"
        
        
        Con.Execute strSQL
       
        Con.CommitTrans
        
        Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "INCORPORAR_OPERACIONES"
End Sub

Function VALIDA_DATOS() As Boolean
Dim sContador As Integer
If Trim(TxtCod_OpeCostura) = "" Then
    MsgBox "Ingrese Operacion Costura", vbCritical
    VALIDA_DATOS = False
    Exit Function
Else
    sContador = DevuelveCampo("select count(*) from Cf_Tarifado_Operaciones where cod_operacion_costura='" & Trim(TxtCod_OpeCostura) & "'", cCONNECT)
    If sContador = 0 Then
        MsgBox "Cod. Operacion Costura no válido", vbCritical
        VALIDA_DATOS = False
        Exit Function
    End If
End If

If Trim(TxtCod_VarianteOperacion) = "" Then
    MsgBox "Ingrese Variante Operacion", vbCritical
    VALIDA_DATOS = False
    Exit Function
Else
    sContador = DevuelveCampo("select count(*) from Cf_Tarifado_Operaciones where cod_operacion_costura='" & Trim(TxtCod_OpeCostura) & "' and cod_variante_operacion ='" & TxtCod_VarianteOperacion & "'", cCONNECT)
    If sContador = 0 Then
        MsgBox "Cod. Variante Operacion no válido", vbCritical
        VALIDA_DATOS = False
        Exit Function
    End If
End If
VALIDA_DATOS = True
End Function

Private Sub TxtCod_OpeCostura_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(TxtCod_OpeCostura) = "" Then
        Call BUSCA_OPERACIONCOSTURA
    Else
        TxtDes_OpeCostura = DevuelveCampo("SELECT ISNULL(DES_OPERACION_COSTURA,'') FROM CF_OPERACION_COSTURA WHERE COD_OPERACION_COSTURA='" & Trim(TxtCod_OpeCostura) & "'", cCONNECT)
        TxtCod_VarianteOperacion.SetFocus
    End If
End If
End Sub

Public Sub BUSCA_OPERACIONCOSTURA()
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset
Set oTipo.oParent = Me

oTipo.sQuery = "SELECT DISTINCT a.COD_OPERACION_COSTURA AS 'Código', b.DES_OPERACION_COSTURA AS 'Descripción' FROM Cf_Tarifado_Operaciones a, cf_operacion_costura b where a.cod_operacion_costura = b.cod_operacion_costura ORDER BY a.COD_OPERACION_COSTURA"

oTipo.Cargar_Datos
oTipo.Show 1
If Codigo <> "" Then
    TxtCod_OpeCostura.Text = Trim(Codigo)
    TxtDes_OpeCostura.Text = Trim(Descripcion)
    Codigo = "": Descripcion = ""
    TxtCod_VarianteOperacion.SetFocus
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub

Private Sub TxtCod_VarianteOperacion_GotFocus()
If Trim(TxtCod_OpeCostura) = "" Then
    MsgBox "Ingrese Cod. Operacion costura", vbInformation
    TxtCod_OpeCostura.SetFocus
End If
End Sub

Private Sub TxtCod_VarianteOperacion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(TxtCod_VarianteOperacion) = "" Then
        Call BUSCA_VARIANTEOPERACION
    End If
    SendKeys "{TAB}"
End If
End Sub

Public Sub BUSCA_VARIANTEOPERACION()
Dim oTipo As New frmBusqGeneralOP
Dim rs As New ADODB.Recordset
Set oTipo.oParent = Me

oTipo.sQuery = "SELECT DISTINCT COD_VARIANTE_OPERACION AS 'Código' FROM Cf_Tarifado_Operaciones WHERE COD_OPERACION_COSTURA='" & TxtCod_OpeCostura.Text & "' ORDER BY COD_VARIANTE_OPERACION"

oTipo.CARGAR_DATOS1
oTipo.Show 1
If Codigo <> "" Then
    TxtCod_VarianteOperacion.Text = Trim(Codigo)
    Codigo = "": Descripcion = ""
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub

