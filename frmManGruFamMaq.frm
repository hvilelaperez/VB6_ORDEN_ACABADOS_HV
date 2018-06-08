VERSION 5.00
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmManGruFamMaq 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mantenimiento de Grupo Fam. Maquina"
   ClientHeight    =   4545
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5355
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4545
   ScaleWidth      =   5355
   StartUpPosition =   2  'CenterScreen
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
      Height          =   2670
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5235
      Begin MSDataGridLib.DataGrid DGridLista 
         Height          =   2220
         Left            =   135
         TabIndex        =   1
         Top             =   315
         Width           =   4965
         _ExtentX        =   8758
         _ExtentY        =   3916
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "Cod_GruFam_Costura"
            Caption         =   "Codigo"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "Des_GruFam_Costura"
            Caption         =   "Descripcion"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   1365.165
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   3060.284
            EndProperty
         EndProperty
      End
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
      Height          =   1095
      Left            =   0
      TabIndex        =   2
      Top             =   2700
      Width           =   5235
      Begin VB.TextBox txtCod_GruFam_Costura 
         Height          =   285
         Left            =   1350
         TabIndex        =   7
         Top             =   630
         Width           =   825
      End
      Begin VB.TextBox txtDes_GruFam_Costura 
         Height          =   285
         Left            =   2160
         TabIndex        =   8
         Top             =   630
         Width           =   2940
      End
      Begin VB.TextBox txtCod_FamMaq_Costura 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1350
         TabIndex        =   4
         Top             =   270
         Width           =   825
      End
      Begin VB.TextBox txtDes_FamMaq_Costura 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         TabIndex        =   5
         Top             =   270
         Width           =   2940
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fam. Maquina"
         Height          =   195
         Left            =   135
         TabIndex        =   3
         Top             =   360
         Width           =   1005
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Grupo Maquina"
         Height          =   195
         Left            =   135
         TabIndex        =   6
         Top             =   675
         Width           =   1095
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   765
      TabIndex        =   9
      Top             =   3915
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmManGruFamMaq.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
End
Attribute VB_Name = "frmManGruFamMaq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String
Dim sTipo As String
Dim Rs_Lista As ADODB.Recordset

Public varCod_FamMaq_Costura As String
Public Codigo As String, Descripcion As String

Public Sub HABILITA_DATOS()
    Me.txtCod_GruFam_Costura.Enabled = True
    Me.txtDes_GruFam_Costura.Enabled = True
End Sub

Public Sub INHABILITA_DATOS()
    Me.txtCod_GruFam_Costura.Enabled = False
    Me.txtDes_GruFam_Costura.Enabled = False
End Sub

Sub CARGA_GRID()
    Set Rs_Lista = New ADODB.Recordset
    Rs_Lista.ActiveConnection = cCONNECT
    Rs_Lista.CursorType = adOpenStatic
    Rs_Lista.CursorLocation = adUseClient
    Rs_Lista.LockType = adLockReadOnly
    
    'Esta cadena es para devolver el Codigo de Cliente
    Strsql = "EXEC UP_SEL_CFGRUFAMMAQ_COSTURA '" & Trim(Me.varCod_FamMaq_Costura) & "'"
    
    Rs_Lista.Open Strsql
    Set DGridLista.DataSource = Rs_Lista

    If Rs_Lista.RecordCount > 0 Then
        HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
        Call CARGA_DATOS
    Else
        HabilitaMant Me.MantFunc1, "ADICIONAR"
        Call LIMPIA_DATOS
    End If

End Sub

Public Sub CARGA_DATOS()
    If Not Rs_Lista.BOF And Not Rs_Lista.EOF Then
        Me.txtCod_GruFam_Costura.Text = Rs_Lista("Cod_GRuFam_Costura").Value
        Me.txtDes_GruFam_Costura.Text = Rs_Lista("Des_GRuFam_Costura").Value
    End If
End Sub

Public Sub LIMPIA_DATOS()
    Me.txtCod_GruFam_Costura.Text = ""
    Me.txtDes_GruFam_Costura.Text = ""
End Sub

Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    If sTipo <> "U" Then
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
    
        Con.BeginTrans

        Strsql = "EXEC UP_MAN_CFGRUFAMMAQ_COSTURA '" & _
        sTipo & "','" & _
        Me.varCod_FamMaq_Costura & "','" & _
        Me.txtCod_GruFam_Costura & "','" & _
        Me.txtDes_GruFam_Costura & "'"
        
        Con.Execute Strsql
       
        Con.CommitTrans
        
        Mensaje kMESSAGE_INF_DATA_SAVE
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler Err, "Salvar_Datos"
End Sub

Sub ELIMINAR_DATOS()
 Dim Con As New ADODB.Connection
    On Error GoTo Eliminar_DatosErr
   
    Con.ConnectionString = cCONNECT
    Con.Open
    Con.BeginTrans
       
        Strsql = "EXEC UP_MAN_CFGRUFAMMAQ_COSTURA '" & _
        sTipo & "','" & _
        Me.varCod_FamMaq_Costura & "','" & _
        Me.txtCod_GruFam_Costura & "','" & _
        Me.txtDes_GruFam_Costura & "'"
        
        Con.Execute Strsql
    
    Con.CommitTrans
    
    Mensaje kMESSAGE_INF_DATA_DELETE
    
Exit Sub
Eliminar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler Err, "Eliminar_Datos"

End Sub

Private Sub DGridLista_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    Call Me.CARGA_DATOS
End Sub

Private Sub Form_Load()
    Call FormateaGrid(DGridLista)
    Call INHABILITA_DATOS
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim eliminar As Integer
    Dim vRow As Long
    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Me.txtCod_GruFam_Costura.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
        
'            If Not Rs_Lista.EOF And Not Rs_Lista.BOF Then
'                If Rs_Lista("Cod_StaOrdComp").Value <> "P" Then
'                    MsgBox "El estado del registro no permite la modificación. Sirvase verificar", vbInformation, "Ordenes de Compra"
'                    Exit Sub
'                End If
'            End If
        
            sTipo = "U"
            Call HABILITA_DATOS
            Me.txtCod_GruFam_Costura.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
        
'            If Not Rs_Lista.EOF And Not Rs_Lista.BOF Then
'                If Rs_Lista("Cod_StaOrdComp").Value <> "P" Then
'                    MsgBox "El estado del registro no permite la eliminación. Sirvase verificar", vbInformation, "Ordenes de Compra"
'                    Exit Sub
'                End If
'            End If
        
            eliminar = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Combinación-Detalle")
            If eliminar = vbYes Then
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

Private Sub txtCod_GruFam_Costura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtDes_GruFam_Costura.SetFocus
    End If
End Sub

Private Sub txtDes_GruFam_Costura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        MantFunc1.SetFocus
    End If
End Sub
