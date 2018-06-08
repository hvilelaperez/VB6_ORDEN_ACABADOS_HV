VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Begin VB.Form frmMantPesosXComponentes 
   Caption         =   "Pesos por Componentes"
   ClientHeight    =   6120
   ClientLeft      =   60
   ClientTop       =   360
   ClientWidth     =   7005
   LinkTopic       =   "Form1"
   ScaleHeight     =   6120
   ScaleWidth      =   7005
   StartUpPosition =   1  'CenterOwner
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
      Height          =   1110
      Left            =   0
      TabIndex        =   3
      Top             =   4320
      Width           =   6945
      Begin VB.TextBox txtPeso_RealEnt 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1785
         TabIndex        =   6
         Top             =   645
         Width           =   1470
      End
      Begin VB.TextBox txtDes_Compest 
         Height          =   285
         Left            =   2640
         TabIndex        =   5
         Top             =   285
         Width           =   4200
      End
      Begin VB.TextBox txtCod_Compest 
         Height          =   285
         Left            =   1785
         TabIndex        =   4
         Top             =   285
         Width           =   810
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Peso real entregado :"
         Height          =   195
         Left            =   195
         TabIndex        =   8
         Top             =   720
         Width           =   1515
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Componente :"
         Height          =   195
         Left            =   180
         TabIndex        =   7
         Top             =   345
         Width           =   990
      End
   End
   Begin VB.Frame fraLista 
      Caption         =   "Lista"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3525
      Left            =   0
      TabIndex        =   1
      Top             =   750
      Width           =   6960
      Begin GridEX20.GridEX gexLista 
         Height          =   3135
         Left            =   90
         TabIndex        =   2
         Top             =   255
         Width           =   6750
         _ExtentX        =   11906
         _ExtentY        =   5530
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
         Column(1)       =   "frmMantPesosXComponentes.frx":0000
         Column(2)       =   "frmMantPesosXComponentes.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmMantPesosXComponentes.frx":016C
         FormatStyle(2)  =   "frmMantPesosXComponentes.frx":02A4
         FormatStyle(3)  =   "frmMantPesosXComponentes.frx":0354
         FormatStyle(4)  =   "frmMantPesosXComponentes.frx":0408
         FormatStyle(5)  =   "frmMantPesosXComponentes.frx":04E0
         FormatStyle(6)  =   "frmMantPesosXComponentes.frx":0598
         ImageCount      =   0
         PrinterProperties=   "frmMantPesosXComponentes.frx":0678
      End
   End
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
      Height          =   705
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6975
      Begin VB.TextBox txtSecuencia 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   3030
         Locked          =   -1  'True
         TabIndex        =   13
         Top             =   270
         Width           =   1275
      End
      Begin VB.TextBox txtOrd 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   510
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   270
         Width           =   1275
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Secuencia."
         Height          =   195
         Left            =   2070
         TabIndex        =   11
         Top             =   330
         Width           =   810
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Ord."
         Height          =   195
         Left            =   150
         TabIndex        =   10
         Top             =   330
         Width           =   300
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   1590
      TabIndex        =   9
      Top             =   5490
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmMantPesosXComponentes.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
End
Attribute VB_Name = "frmMantPesosXComponentes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String
Dim sTipo As String

Public varCod_Fabrica As String
Public varCod_OrdPro As String
Public varNum_SecOrd As String


Public Codigo As String, Descripcion As String
Public varBusqueda As String

Private Sub Form_Load()
    Call INHABILITA_DATOS
End Sub

Public Sub INHABILITA_DATOS()
    Me.txtCod_Compest.Enabled = False
    Me.txtDes_Compest.Enabled = False
    Me.txtPeso_RealEnt.Enabled = False
End Sub

Sub CARGA_GRID()
    Strsql = "EXEC cf_muestra_cf_ordpro_peso_componentes '" & Me.varCod_Fabrica & "','" & txtOrd.Text & "','" & txtSecuencia.Text & "'"
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
    If gexLista.RowCount > 0 Then
        gexLista.Enabled = True
    Else
        gexLista.Enabled = False
    End If
End Sub

Private Sub gexLista_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call Me.CARGA_DATOS
End Sub

Public Sub CARGA_DATOS()
    If Me.gexLista.RowCount > 0 Then
        Me.txtCod_Compest.Text = gexLista.Value(gexLista.Columns("COmponente").Index)
        Me.txtDes_Compest.Text = gexLista.Value(gexLista.Columns("Nombre_Componente").Index)
        Me.txtPeso_RealEnt.Text = gexLista.Value(gexLista.Columns("Peso_Entregado").Index)
    Else
        Call LIMPIA_DATOS
    End If
End Sub

Public Sub LIMPIA_DATOS()
    txtCod_Compest.Text = ""
    txtDes_Compest.Text = ""
    txtPeso_RealEnt.Text = ""
End Sub

Private Sub txtCod_Compest_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_COMPONENTE
    End If
End Sub

Private Sub txtDes_Compest_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Me.BUSCA_COMPONENTE
    End If
End Sub

Private Sub txtPeso_RealEnt_KeyPress(KeyAscii As Integer)
If KeyAscii <> 13 Then
    Call SoloNumeros(Me.txtPeso_RealEnt, KeyAscii, True, 2, 18)
Else
    MantFunc1.SetFocus
End If
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim ELIMINAR As Integer
    Dim vRow As Long

    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Me.txtCod_Compest.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            sTipo = "U"
            Call HABILITA_DATOS
            Me.txtPeso_RealEnt.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            ELIMINAR = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
            If ELIMINAR = vbYes Then
                sTipo = "D"
                If VALIDA_DATOS Then
                    Call ELIMINAR_DATOS
                    Call CARGA_GRID
                    sTipo = ""
                End If
            End If
        Case "GRABAR"
            If VALIDA_DATOS Then
                Call SALVAR_DATOS
                Call CARGA_GRID
                Call INHABILITA_DATOS
                HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                sTipo = ""
                
            End If
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            sTipo = ""
         Case "SALIR"
            Unload Me
    End Select
End Sub

Public Sub BUSCA_COMPONENTE()
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "CO_Muestra_Componentes_AvaCor '" & varCod_Fabrica & "','" & varCod_OrdPro & "'"
    oTipo.Cargar_Datos
    oTipo.Show 1
    If Codigo <> "" Then
        Me.txtCod_Compest.Text = Trim(Codigo)
        Me.txtDes_Compest.Text = Trim(Descripcion)
        Codigo = "": Descripcion = ""
    End If
    Set oTipo = Nothing
    Set rs = Nothing
    txtPeso_RealEnt.SetFocus
End Sub

Public Sub HABILITA_DATOS()
    If sTipo <> "U" Then
        Me.txtCod_Compest.Enabled = True
        Me.txtDes_Compest.Enabled = True
        Me.txtPeso_RealEnt.Enabled = True
    Else
        Me.txtPeso_RealEnt.Enabled = True
    End If
 End Sub





Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    
    If sTipo <> "D" Then

        If sTipo = "I" Then
            If Trim(Me.txtCod_Compest.Text) = "" Then
                VALIDA_DATOS = False
                MsgBox "El Componente no puede estar vacio. Sirvase verificar", vbInformation, "Mensaje"
                Exit Function
            End If
            If Trim(Me.txtPeso_RealEnt.Text) = "" Then
                VALIDA_DATOS = False
                MsgBox "El Peso no puede estar vacio. Sirvase verificar", vbInformation, "Mensaje"
                Exit Function
            End If
        End If
    Else
    End If
    

End Function

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    Con.ConnectionString = cCONNECT
    Con.Open

        Strsql = "EXEC  cf_up_man_cf_ordpro_peso_componentes '" & _
        sTipo & "','" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varNum_SecOrd & "','" & _
        Me.txtCod_Compest.Text & "'," & _
        Me.txtPeso_RealEnt.Text & ""
        
        Con.Execute Strsql
       
        Mensaje kMESSAGE_INF_DATA_SAVE
        
    Exit Sub
Salvar_DatosErr:
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub

Sub ELIMINAR_DATOS()
 Dim Con As New ADODB.Connection
    On Error GoTo Eliminar_DatosErr
   
    Con.ConnectionString = cCONNECT
    Con.Open
       
        Strsql = "EXEC  cf_up_man_cf_ordpro_peso_componentes '" & _
        sTipo & "','" & _
        Me.varCod_Fabrica & "','" & _
        Me.varCod_OrdPro & "','" & _
        Me.varNum_SecOrd & "','" & _
        Me.txtCod_Compest.Text & "'," & _
        Me.txtPeso_RealEnt.Text & ""
        
        Con.Execute Strsql
    
    Mensaje kMESSAGE_INF_DATA_DELETE
    
Exit Sub
Eliminar_DatosErr:
    Set Con = Nothing
    ErrorHandler err, "Eliminar_Datos"
End Sub








