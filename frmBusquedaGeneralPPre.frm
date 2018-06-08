VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmBusquedaGeneralPPre 
   Caption         =   "Busqueda"
   ClientHeight    =   3915
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7305
   LinkTopic       =   "Form1"
   ScaleHeight     =   3915
   ScaleWidth      =   7305
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   6000
      TabIndex        =   1
      Tag             =   "&Cancel"
      Top             =   3360
      Width           =   1215
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   4680
      TabIndex        =   0
      Tag             =   "&OK"
      Top             =   3360
      Width           =   1215
   End
   Begin GridEX20.GridEX DGridLista 
      Height          =   3300
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   7260
      _ExtentX        =   12806
      _ExtentY        =   5821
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
      Column(1)       =   "frmBusquedaGeneralPPre.frx":0000
      Column(2)       =   "frmBusquedaGeneralPPre.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmBusquedaGeneralPPre.frx":016C
      FormatStyle(2)  =   "frmBusquedaGeneralPPre.frx":02A4
      FormatStyle(3)  =   "frmBusquedaGeneralPPre.frx":0354
      FormatStyle(4)  =   "frmBusquedaGeneralPPre.frx":0408
      FormatStyle(5)  =   "frmBusquedaGeneralPPre.frx":04E0
      FormatStyle(6)  =   "frmBusquedaGeneralPPre.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmBusquedaGeneralPPre.frx":0678
   End
End
Attribute VB_Name = "frmBusquedaGeneralPPre"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public oParent As Object
Public sQuery As String
Public Campo As Integer
Public Ancho As String
Dim Rs_Carga As New ADODB.Recordset

Sub CARGAR_DATOS()
On Error GoTo Cargar_DatosErr
'Rs_Carga.ActiveConnection = cConnect
'Rs_Carga.CursorType = adOpenStatic
'Rs_Carga.CursorLocation = adUseClient
'Rs_Carga.LockType = adLockReadOnly
'Rs_Carga.Open sQuery
'Set DGridLista.ADORecordset = Rs_Carga ' .DataSource = Rs_Carga
'Set Rs_Carga = CargarRecordSetDesconectado(sQuery, cConnect)


Set DGridLista.ADORecordset = CargarRecordSetDesconectado(sQuery, cCONNECT)
DGridLista.MoveFirst


With oParent
    .codigo = ""
    
        .Descripcion = ""
    
    If DGridLista.Columns.Count = 3 Then
        .TipoAdd = ""
    End If
    
End With
Exit Sub
Cargar_DatosErr:
    Set Rs_Carga = Nothing
    ErrorHandler err, "Cargar_Datos"
End Sub

Private Sub DGridlista_DblClick()
    With oParent
        .codigo = DGridLista.Value(DGridLista.Columns(1).Index)
        
        If DGridLista.Columns.Count > 1 Then
            If IsNull(DGridLista.Value(DGridLista.Columns(2).Index)) Then
                .cod_Present = ""
            Else
                .cod_Present = DGridLista.Value(DGridLista.Columns(2).Index)
                
            End If
        End If
        
        If DGridLista.Columns.Count > 2 Then
            .cod_Tarifado = DGridLista.Value(DGridLista.Columns(3).Index)
            .cod_Variante_Tarifado = DGridLista.Value(DGridLista.Columns(4).Index)
        End If
        
    End With

Unload Me
End Sub
Private Sub DGridLista_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        DGridlista_DblClick
    Else
        If DGridLista.RowCount > 0 Then
            Dim rs As New ADODB.Recordset
            Set rs = DGridLista.ADORecordset
            rs.MoveFirst
            Call BuscaCampo(rs, rs(Campo).Name, UCase(Chr(KeyAscii)))
            DGridLista.MoveToBookmark rs.Bookmark
    '        Call DGridLista.Find(1, jgexContains, UCase(Chr(KeyAscii)))
            Set rs = Nothing
        End If
    End If
End Sub

Private Sub DGridLista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        DGridlista_DblClick
    End If
End Sub

Private Sub Form_Activate()
    DGridLista.SetFocus
    Campo = 0
    If Ancho <> "" Then
        DGridLista.Columns("Descripción").Width = Ancho
    End If
End Sub

Private Sub Form_Load()
Call FormSet(Me)
   SetGeneralGridEX DGridLista, 0, 1
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Set Rs_Carga = Nothing
End Sub
Private Sub cmdAceptar_Click()
    DGridlista_DblClick
End Sub
Private Sub cmdCancelar_Click()
oParent.codigo = ""
Unload Me
End Sub

