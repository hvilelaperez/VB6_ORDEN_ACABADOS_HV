VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "gridex20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "numbox.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmCF_OrdPro 
   Caption         =   "Orden de Confección"
   ClientHeight    =   9060
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6840
   Icon            =   "frmCF_OrdPro.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9060
   ScaleWidth      =   6840
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   9180
      Left            =   -15
      TabIndex        =   9
      Top             =   -105
      Width           =   6840
      Begin VB.Frame fraDatos 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   8445
         Left            =   75
         TabIndex        =   10
         Top             =   120
         Width           =   6675
         Begin VB.CheckBox ChkCorteAdicional 
            Alignment       =   1  'Right Justify
            Caption         =   "Corte Adicional"
            Height          =   285
            Left            =   3240
            TabIndex        =   48
            Top             =   840
            Width           =   1425
         End
         Begin VB.TextBox txtCod_Variante_Tarifado 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1890
            TabIndex        =   47
            Top             =   2970
            Width           =   915
         End
         Begin VB.ComboBox cbTurno 
            Height          =   315
            ItemData        =   "frmCF_OrdPro.frx":014A
            Left            =   4260
            List            =   "frmCF_OrdPro.frx":0157
            Style           =   2  'Dropdown List
            TabIndex        =   46
            Top             =   7605
            Width           =   915
         End
         Begin VB.TextBox txtDesModulo 
            Height          =   315
            Left            =   2610
            TabIndex        =   44
            Top             =   7950
            Width           =   3915
         End
         Begin VB.TextBox txtCodModulo 
            Height          =   315
            Left            =   1710
            TabIndex        =   43
            Top             =   7950
            Width           =   900
         End
         Begin VB.TextBox txtNum_Ord 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000F&
            Enabled         =   0   'False
            Height          =   285
            Left            =   1905
            MaxLength       =   3
            TabIndex        =   39
            Top             =   510
            Width           =   1300
         End
         Begin VB.TextBox txtCod_OrdPro 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000E&
            Height          =   285
            Left            =   1905
            MaxLength       =   5
            TabIndex        =   38
            Top             =   180
            Width           =   1300
         End
         Begin VB.TextBox txtCod_Tarifado 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1905
            MaxLength       =   5
            TabIndex        =   37
            Top             =   2595
            Width           =   1300
         End
         Begin VB.TextBox txtCod_Present 
            Height          =   315
            Left            =   1905
            MaxLength       =   3
            TabIndex        =   36
            Top             =   1875
            Width           =   1300
         End
         Begin VB.TextBox txtCod_OrdCorte 
            Height          =   315
            Left            =   1905
            MaxLength       =   5
            TabIndex        =   35
            Top             =   1140
            Width           =   1300
         End
         Begin VB.TextBox txtDes_LinProConfec 
            Height          =   315
            Left            =   3225
            TabIndex        =   5
            Top             =   3750
            Width           =   3255
         End
         Begin VB.CommandButton Command3 
            Caption         =   "..."
            Height          =   330
            Left            =   2865
            TabIndex        =   32
            Top             =   3750
            Width           =   330
         End
         Begin VB.TextBox txtCod_LinProConfec 
            Height          =   315
            Left            =   1905
            MaxLength       =   3
            TabIndex        =   4
            Top             =   3750
            Width           =   900
         End
         Begin VB.TextBox txtDes_LinProCorte 
            Height          =   315
            Left            =   3225
            TabIndex        =   3
            Top             =   3360
            Width           =   3255
         End
         Begin VB.CommandButton Command2 
            Caption         =   "..."
            Height          =   330
            Left            =   2865
            TabIndex        =   30
            Top             =   3360
            Width           =   330
         End
         Begin VB.TextBox txtCod_LinProCorte 
            Height          =   315
            Left            =   1905
            MaxLength       =   3
            TabIndex        =   2
            Top             =   3360
            Width           =   900
         End
         Begin VB.Frame fraGrillas 
            Caption         =   "Tendidos Por Asociar                                            Tendidos Asociados"
            Height          =   2175
            Left            =   150
            TabIndex        =   22
            Top             =   5325
            Width           =   6390
            Begin VB.CommandButton cmdDelAllPaq 
               Caption         =   "<<"
               Height          =   480
               Left            =   2940
               TabIndex        =   29
               Top             =   1620
               Width           =   480
            End
            Begin VB.CommandButton cmdDelPaq 
               Caption         =   "<"
               Height          =   480
               Left            =   2940
               TabIndex        =   28
               Top             =   1155
               Width           =   480
            End
            Begin VB.CommandButton cmdAddPaq 
               Caption         =   ">"
               Height          =   480
               Left            =   2940
               TabIndex        =   27
               Top             =   690
               Width           =   480
            End
            Begin VB.CommandButton cmdAddAllPaq 
               Caption         =   ">>"
               Height          =   480
               Left            =   2940
               TabIndex        =   26
               Top             =   225
               Width           =   480
            End
            Begin GridEX20.GridEX GridEX1 
               Height          =   1845
               Left            =   45
               TabIndex        =   24
               Top             =   255
               Width           =   2850
               _ExtentX        =   5027
               _ExtentY        =   3254
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               Options         =   8
               RecordsetType   =   1
               GroupByBoxVisible=   0   'False
               ImageCount      =   1
               ImagePicture1   =   "frmCF_OrdPro.frx":0167
               DataMode        =   1
               ColumnHeaderHeight=   285
               ColumnsCount    =   2
               Column(1)       =   "frmCF_OrdPro.frx":0481
               Column(2)       =   "frmCF_OrdPro.frx":0549
               FormatStylesCount=   6
               FormatStyle(1)  =   "frmCF_OrdPro.frx":05ED
               FormatStyle(2)  =   "frmCF_OrdPro.frx":0725
               FormatStyle(3)  =   "frmCF_OrdPro.frx":07D5
               FormatStyle(4)  =   "frmCF_OrdPro.frx":0889
               FormatStyle(5)  =   "frmCF_OrdPro.frx":0961
               FormatStyle(6)  =   "frmCF_OrdPro.frx":0A19
               ImageCount      =   1
               ImagePicture(1) =   "frmCF_OrdPro.frx":0AF9
               PrinterProperties=   "frmCF_OrdPro.frx":0E13
            End
            Begin GridEX20.GridEX GridEX2 
               Height          =   1845
               Left            =   3480
               TabIndex        =   25
               Top             =   240
               Width           =   2850
               _ExtentX        =   5027
               _ExtentY        =   3254
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               Options         =   8
               RecordsetType   =   1
               GroupByBoxVisible=   0   'False
               ImageCount      =   1
               ImagePicture1   =   "frmCF_OrdPro.frx":0FEB
               DataMode        =   1
               ColumnHeaderHeight=   285
               ColumnsCount    =   2
               Column(1)       =   "frmCF_OrdPro.frx":1305
               Column(2)       =   "frmCF_OrdPro.frx":13CD
               FormatStylesCount=   6
               FormatStyle(1)  =   "frmCF_OrdPro.frx":1471
               FormatStyle(2)  =   "frmCF_OrdPro.frx":15A9
               FormatStyle(3)  =   "frmCF_OrdPro.frx":1659
               FormatStyle(4)  =   "frmCF_OrdPro.frx":170D
               FormatStyle(5)  =   "frmCF_OrdPro.frx":17E5
               FormatStyle(6)  =   "frmCF_OrdPro.frx":189D
               ImageCount      =   1
               ImagePicture(1) =   "frmCF_OrdPro.frx":197D
               PrinterProperties=   "frmCF_OrdPro.frx":1C97
            End
         End
         Begin VB.TextBox txtObservacion 
            Height          =   1035
            Left            =   150
            MultiLine       =   -1  'True
            ScrollBars      =   3  'Both
            TabIndex        =   6
            Top             =   4200
            Width           =   6375
         End
         Begin VB.TextBox txtCod_Variante_Tarifado_p 
            Enabled         =   0   'False
            Height          =   315
            Left            =   5160
            MaxLength       =   1
            TabIndex        =   1
            Top             =   2400
            Width           =   900
         End
         Begin VB.CommandButton Command1 
            Caption         =   "..."
            Height          =   330
            Left            =   2865
            TabIndex        =   14
            Top             =   2955
            Width           =   330
         End
         Begin VB.TextBox txtDes_Presentacion 
            Height          =   315
            Left            =   3225
            MaxLength       =   8
            TabIndex        =   13
            Top             =   1890
            Width           =   3255
         End
         Begin VB.TextBox txtDes_Tarifado 
            Enabled         =   0   'False
            Height          =   315
            Left            =   3225
            TabIndex        =   12
            Top             =   2955
            Width           =   3255
         End
         Begin VB.CheckBox chkOrdenCorte 
            Alignment       =   1  'Right Justify
            Caption         =   "Asociada con O/Corte"
            Height          =   285
            Left            =   150
            TabIndex        =   0
            Top             =   840
            Value           =   1  'Checked
            Width           =   1950
         End
         Begin VB.TextBox txtDes_OrdPro 
            Enabled         =   0   'False
            Height          =   285
            Left            =   3225
            TabIndex        =   11
            Top             =   180
            Width           =   3255
         End
         Begin MSComCtl2.DTPicker dtpFec_Corte 
            Height          =   315
            Left            =   1725
            TabIndex        =   7
            Top             =   7605
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MM/yyyy"
            Format          =   84738049
            CurrentDate     =   37565
         End
         Begin NumBoxProject.NumBox numPrendas 
            Height          =   300
            Left            =   1905
            TabIndex        =   40
            Top             =   2250
            Width           =   1300
            _ExtentX        =   2302
            _ExtentY        =   529
            TypeVal         =   1
            Mask            =   "9999999999"
            Formato         =   "#,###,###,###"
            AllowedMask     =   0
            MaskLen         =   10
            Aling           =   3
            Text            =   "0"
            CanEmpty        =   -1
            ShowError       =   0
            Locked          =   0   'False
            Enabled         =   -1  'True
            BackColor       =   -2147483633
            ForeColor       =   -2147483630
            DecimalNumber   =   0
         End
         Begin NumBoxProject.NumBox numNumeradoCorte 
            Height          =   300
            Left            =   1905
            TabIndex        =   41
            Top             =   1515
            Width           =   1300
            _ExtentX        =   2302
            _ExtentY        =   529
            TypeVal         =   1
            Mask            =   "9999999999"
            Formato         =   "#,###,###,###"
            AllowedMask     =   0
            MaskLen         =   10
            Aling           =   3
            Text            =   "0"
            CanEmpty        =   -1
            ShowError       =   0
            Locked          =   0   'False
            Enabled         =   -1  'True
            BackColor       =   -2147483633
            ForeColor       =   -2147483630
            DecimalNumber   =   0
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Turno"
            Height          =   195
            Left            =   3780
            TabIndex        =   45
            Top             =   7650
            Width           =   420
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Modulo"
            Height          =   195
            Left            =   150
            TabIndex        =   42
            Top             =   8070
            Width           =   525
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Fecha de Corte:"
            Height          =   195
            Left            =   150
            TabIndex        =   34
            Top             =   7665
            Width           =   1140
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Linea de Confección:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   150
            TabIndex        =   33
            Top             =   3802
            Width           =   1530
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Linea de Corte:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   150
            TabIndex        =   31
            Top             =   3412
            Width           =   1095
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Numerado de Corte :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   150
            TabIndex        =   23
            Top             =   1560
            Width           =   1485
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Variante Tarifado :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   150
            TabIndex        =   21
            Top             =   3007
            Width           =   1350
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Orden de Corte :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   150
            TabIndex        =   20
            Top             =   1192
            Width           =   1200
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Presentación :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   150
            TabIndex        =   19
            Top             =   1927
            Width           =   1035
         End
         Begin VB.Label lblOrdPro 
            AutoSize        =   -1  'True
            Caption         =   "Orden Confección:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   150
            TabIndex        =   18
            Top             =   217
            Width           =   1365
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Número Orden :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   150
            TabIndex        =   17
            Top             =   547
            Width           =   1140
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Tarifado :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   150
            TabIndex        =   16
            Top             =   2647
            Width           =   690
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Número de Prendas :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   150
            TabIndex        =   15
            Top             =   2295
            Width           =   1515
         End
         Begin VB.Image Image1 
            Height          =   315
            Left            =   6180
            Picture         =   "frmCF_OrdPro.frx":1E6F
            Stretch         =   -1  'True
            Top             =   735
            Width           =   315
         End
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   450
         Left            =   2250
         TabIndex        =   8
         Top             =   8640
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   794
         Custom          =   $"frmCF_OrdPro.frx":1FB9
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1200
         ControlHeigth   =   420
         ControlSeparator=   10
      End
   End
End
Attribute VB_Name = "frmCF_OrdPro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ssql As String
Public sCod_Fabrica As String
Public oParent As Object
Public sAccion As String
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public bOk As Boolean
Public rsGrid2 As ADODB.Recordset
Public rsGrid1 As ADODB.Recordset

Dim Flg_Programado As String
Dim MsgPregunta As Variant
Dim sFlg_Corte_adicional As String



Private Sub chkOrdenCorte_Click()
    If chkOrdenCorte.Value = "0" Then
        txtCod_OrdCorte.Text = ""
        txtCod_OrdCorte.Enabled = False
        numNumeradoCorte.Text = "0"
        numNumeradoCorte.Enabled = True
        If Me.Visible Then
            numNumeradoCorte.SetFocus
        End If
        fraGrillas.Enabled = False
        LimpiaGrids
    Else
        txtCod_OrdCorte.Enabled = True
        numNumeradoCorte.Enabled = True
        fraGrillas.Enabled = True
        If Me.Visible Then
            txtCod_OrdCorte.SetFocus
        End If
        LimpiaGrids
    End If
End Sub

Private Sub chkOrdenCorte_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If chkOrdenCorte.Value = "0" Then
            If numNumeradoCorte.Enabled Then
                numNumeradoCorte.SetFocus
            End If
        Else
            If txtCod_OrdCorte.Enabled Then
                txtCod_OrdCorte.SetFocus
            End If
        End If
    End If
End Sub



Private Sub Command1_Click()
    txtCod_Variante_Tarifado = ""
    txtCod_Variante_Tarifado_KeyPress (13)
End Sub

'Private Sub CmdDel_Click()
'If GridEX2.RowCount = 0 Then Exit Sub
'Call ELIMINA_TENDIDO
'End Sub

Private Sub dtpFec_Corte_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub Form_Load()
    dtpFec_Corte.Value = Date
    dtpFec_Corte.CheckBox = True
    dtpFec_Corte.Value = ""
    cbTurno.ListIndex = 0
    txtCod_Variante_Tarifado.Enabled = False
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo Errox
Dim ssql As String
Dim sCod_OrdPro As String
Dim sNUm_SecOrd  As String
Dim sCod_Tarifado As String
Dim sCod_VarTArifado As String
Dim sCod_OrdCorte As String
Dim iNum_Prendas As Long
Dim sCod_Present As String
Dim sFlg_Corte As String
Dim iNumerado_Corte As Long
Dim sOBservaciones As String
Dim sDatosGenerarPaqConfec As String
Dim sRet As String
Dim i As Integer
Dim mRS As ADODB.Recordset
Dim omess As clsMessages


    Select Case ActionName
        Case "ACEPTAR"
            sCod_OrdPro = txtCod_OrdPro.Text
            sNUm_SecOrd = txtNum_Ord.Text
            sCod_Tarifado = txtCod_Tarifado.Text
            sCod_VarTArifado = txtCod_Variante_Tarifado.Text
            sCod_OrdCorte = txtCod_OrdCorte.Text
            iNum_Prendas = Val(numPrendas.Text)
            sCod_Present = txtCod_Present.Text
            sOBservaciones = txtObservacion.Text
            iNumerado_Corte = numNumeradoCorte.Text
            
            If chkOrdenCorte.Value Then
                sFlg_Corte = "S"
            Else
                sFlg_Corte = "N"
            End If
            
            If ChkCorteAdicional.Value Then
                sFlg_Corte_adicional = "S"
            Else
                sFlg_Corte_adicional = "N"
            End If
            
            
            If sAccion = "D" Then
                Set omess = New clsMessages
                omess.Codigo = MESSAGECODE.kMESSAGE_ASK_PROCESS
                omess.OptionalText = "Eliminación de " & lblOrdPro.Caption
                
                
                If Not omess.ShowMesage(iLanguage) Then
                    Exit Sub
                End If
            Else
                sRet = DevuelveCampo("select Cod_OrdPRo from ES_OrdPro where Cod_ORdPro ='" & txtCod_OrdPro.Text & "'", cCONNECT)
                If sRet = "" Then
                    Aviso lblOrdPro.Caption & "NO EXISTE !!", 2
                    txtCod_OrdPro.SetFocus
                    Exit Sub
                End If
                
                If Not ValidarOCorte(txtCod_OrdCorte.Text) Then
                    Aviso "O/Corte NO EXISTE", 2
                    txtCod_OrdCorte.SetFocus
                    Exit Sub
                End If
                                            
                
               sDatosGenerarPaqConfec = DevuelveCampo("select ISNULL(DatosGenerarPaqConfec,'') from cf_control ", cCONNECT)
               
                'If sFlg_Corte = "S" And iNumerado_Corte <= 0 Then
                '    Aviso "Númerado de Corte debe ser mayor a Cero", 2
                '    numNumeradoCorte.SetFocus
                '    Exit Sub
                'End If
                            
                'If iNum_Prendas <= 0 Then
                '    Aviso "Número de Prendas debe ser mayor a Cero", 2
                '    Exit Sub
                '    numPrendas.SetFocus
                'End If
                
                sRet = DevuelveCampo("select Cod_Variante_Tarifado from Cf_Tarifado_Variantes where Cod_Tarifado ='" & txtCod_Tarifado.Text & "' and Cod_Variante_Tarifado = '" & txtCod_Variante_Tarifado.Text & "'", cCONNECT)
                If sRet = "" Then
                    Aviso "Variante de Tarifado NO EXISTE !!", 2
                    If txtCod_Variante_Tarifado.Enabled Then
                        txtCod_Variante_Tarifado.SetFocus
                    End If
                    Exit Sub
                End If
                
                sRet = DevuelveCampo("select Flg_Status_Tarifado from Cf_Tarifado_Variantes where Cod_Tarifado ='" & txtCod_Tarifado.Text & "' and Cod_Variante_Tarifado = '" & txtCod_Variante_Tarifado.Text & "'", cCONNECT)
                If sRet <> "D" Then
                    Aviso "Variante de Tarifado NO DEFINIDA !!", 2
                    If txtCod_Variante_Tarifado.Enabled Then
                        txtCod_Variante_Tarifado.SetFocus
                        Exit Sub
                    End If
                End If
                
                If txtCod_Present.Text <> "" Then
                    txtCod_Present_KeyPress vbKeyReturn
                End If
                
                If txtCod_Present <> "0" And RTrim(txtCod_Present) <> "" Then
                    If Not ValidaPresentacion Then
                        txtCod_Present.SetFocus
                        Exit Sub
                    End If
                End If
                
                If sDatosGenerarPaqConfec = "S" Then
                
                    If sFlg_Corte = "S" And GridEX2.RowCount = 0 Then
                        Aviso "Debe Asociar un Tendido de la Orden de Corte", 2
                        GridEX1.SetFocus
                        Exit Sub
                    End If
                    
                End If
                
                If RTrim(txtCod_LinProCorte.Text) = "" Then
                    Aviso "Linea de Corte es Obligatoria", 2
                    txtCod_LinProCorte.SetFocus
                    Exit Sub
                End If
                
                If RTrim(txtCod_LinProCorte.Text) <> "" Then
                    If Not VALIDALINEA("CO", txtCod_LinProCorte) Then
                        Aviso "Linea de Corte Inexistente", 2
                        txtCod_LinProCorte.SetFocus
                        Exit Sub
                    End If
                End If
                
                If RTrim(txtCod_LinProConfec.Text) <> "" Then
                    If Not VALIDALINEA("CS", txtCod_LinProConfec) Then
                        Aviso "Linea de Confección Inexistente", 2
                        txtCod_LinProConfec.SetFocus
                        Exit Sub
                    End If
                End If
                
                If sFlg_Corte = "S" Then
                    If GridEX2.RowCount = 0 Then
                        Aviso "No existen tendidos asociados", 2
                        Exit Sub
                    End If
                End If
                
                If FixNulos(dtpFec_Corte.Value, vbString) = "" Then
                        Aviso "Fecha de Corte es Obligatoria", 2
                        dtpFec_Corte.SetFocus
                        Exit Sub
                End If
                
                
                If sFlg_Corte = "S" Then
                    

                    If GridEX2.RowCount > 0 Then
                        For i = 1 To GridEX2.RowCount
                            GridEX2.Row = i
                            
                            If Val(GridEX2.Value(GridEX2.Columns("#Capas").Index)) <= 0 Then
                                Aviso "Nro de Capas del Tendido debe ser mayor a Cero", 2
                                Exit Sub
                            End If
                            
                            If Val(GridEX2.Value(GridEX2.Columns("Ord").Index)) <= 0 Then
                                Aviso "Orden asocciado al Tendido debe ser mayor a Cero", 2
                                Exit Sub
                            End If
                        Next
                    End If
                End If
                
            End If
            
            Flg_Programado = "S"
            
            If sAccion = "I" Then
                If VALIDA(sCod_OrdPro, txtCod_LinProConfec.Text) = False Then
                    MsgPregunta = MsgBox("¿Desea crear el corte de todos modos?", vbYesNo)
                    If MsgPregunta = vbNo Then Exit Sub
                    Load FrmContraseña
                    FrmContraseña.Show 1
                    If FrmContraseña.vOk = False Then Exit Sub
                    Flg_Programado = "N"
                End If
            End If
            
            ssql = "UP_MAN_ORDEN_CONFECCION '$','$','$','$','$','$','$',$,'$','$','$',$ ,'$','$' , $, '$', '$','$', '$', '$','$'"
            ssql = VBsprintf(ssql, sAccion, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd, sCod_Tarifado, sCod_VarTArifado, sCod_OrdCorte, iNum_Prendas, sCod_Present, sFlg_Corte, sOBservaciones, iNumerado_Corte, txtCod_LinProCorte.Text, txtCod_LinProConfec.Text, IIf(RTrim(FixNulos(dtpFec_Corte.Value, vbString)) = "", "NULL", Chr(39) & dtpFec_Corte.Value & Chr(39)), "S", Flg_Programado, vusu, txtCodModulo, Right(cbTurno.Text, 1), sFlg_Corte_adicional)
            
            If sAccion = "I" Then
                Set mRS = GetDataSet(cCONNECT, ssql)
                If Not mRS.EOF Then
                    sNUm_SecOrd = mRS!Num_SecOrd
                    txtNum_Ord.Text = sNUm_SecOrd
                End If
            Else
                ExecuteCommandSQL cCONNECT, ssql
            End If
            
            If sAccion <> "D" Then
                If GridEX2.RowCount > 0 Then
                    For i = 1 To GridEX2.RowCount
                        GridEX2.Row = i
                        ssql = "UP_MAN_ORDEN_CONFECCION_TENDIDOS '$','$','$','$','$',$,$"
                        ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd, sCod_OrdCorte, GridEX2.Value(GridEX2.Columns("Tend").Index), GridEX2.Value(GridEX2.Columns("#Capas").Index), GridEX2.Value(GridEX2.Columns("Ord").Index))
                        ExecuteCommandSQL cCONNECT, ssql
                    Next
                End If
            End If
            bOk = True
            oParent.txtCod_OrdPro.Text = sCod_OrdPro
            oParent.BUSCAR
            Unload Me
        Case "CANCELAR"
            Unload Me
    End Select
    Exit Sub
Errox:
    errores err.Number
End Sub


Private Sub GridEX1_KeyPress(KeyAscii As Integer)
    If GridEX1.RowCount > 0 Then
        If KeyAscii = vbKeySpace Then
            cmdAddPaq.Value = True
        End If
    End If
End Sub

Private Sub GridEX2_KeyPress(KeyAscii As Integer)
    If GridEX2.RowCount > 0 Then
        If KeyAscii = vbKeySpace Then
            cmdDelPaq.Value = True
        End If
    End If
    
    If KeyAscii = vbKeyTab Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub numNumeradoCorte_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If txtCod_Present.Enabled Then
            txtCod_Present.SetFocus
        Else
            numPrendas.SetFocus
        End If
    End If
End Sub

Private Sub numPrendas_KeyPress(KeyAscii As Integer)
On Error GoTo errx
Dim sRet As String
    If KeyAscii = vbKeyReturn Then
        
        If DevuelveCampo("SELECT COD_CLAPURORD  FROM ES_ORDPRO WHERE COD_ORDPRO = '" & txtCod_OrdPro.Text & "'", cCONNECT) <> "MU" Then
            'sRet = DevuelveCampo("select ISNULL(min(Des_Tarifado),'') FROM Cf_Tarifado_Variantes WHERE Cod_Tarifado ='" & txtCod_Tarifado.Text & "' AND Cod_Variante_Tarifado = '" & txtCod_Variante_Tarifado.Text & "'", cCONNECT)
            'If sRet = "" Then
            '    Aviso "Variante de Tarifado Inexistente", 2
            '    Exit Sub
            'Else
               'txtDes_Tarifado.Text = sRet
               'txtCod_LinProCorte.SetFocus
               If txtCod_Variante_Tarifado.Enabled Then
                    txtCod_Variante_Tarifado.SetFocus
               Else
                If txtCod_LinProCorte.Enabled Then
                    txtCod_LinProCorte.SetFocus
                End If
               End If
            'End If
        End If
    End If
    Exit Sub
errx:
    errores err.Number
End Sub

Private Sub txtCod_OrdCorte_Change()
    LimpiaGrids
End Sub

Private Sub txtCod_OrdCorte_GotFocus()
    SelectionText txtCod_OrdCorte
End Sub

Private Sub txtCod_OrdCorte_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        If IsNumeric(txtCod_OrdCorte.Text) And Len(RTrim(txtCod_OrdCorte.Text)) > 0 Then
            txtCod_OrdCorte.Text = LPad(txtCod_OrdCorte, 5, "0")
        End If
        
        If Not ValidarOCorte(txtCod_OrdCorte.Text) Then
            Aviso "Orden de Corte Inexistente o Inválida para esta Fábrica", 2
            Exit Sub
        Else
            CargaTendidosORdenCorte
            CargaTendidosOrdenConfec
            numNumeradoCorte.SetFocus
            fraGrillas.Enabled = True
        End If
    End If
End Sub

Private Sub txtCod_OrdPro_Change()
LimpiaGrids
End Sub

Private Sub txtCod_Present_GotFocus()
    SelectionText txtCod_Present
End Sub

Private Sub txtCod_Present_KeyPress(KeyAscii As Integer)
On Error GoTo Errox
Dim iRet As String
Dim sRet As String
Dim mRS As ADODB.Recordset

Dim ssql As String
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset


    If KeyAscii = vbKeyReturn Then
      If txtCod_Present.Text = "0" Or txtCod_Present.Text = "" Then
        If chkOrdenCorte.Value = "1" Then
            iRet = DevuelveCampo("select count(*) FROM CO_ORDPRO_TENDIDOS WHERE Co_CodOrdPro = '" & txtCod_OrdCorte.Text & "' and Cod_Fabrica = '" & sCod_Fabrica & "' and Cod_ORdPro = '" & txtCod_OrdPro.Text & "'", cCONNECT)
            If iRet = 0 Then
                Aviso "No existen Presentaciones para la Orden de Corte Ingresada", 2
                Exit Sub
            Else
                If iRet = 1 Then
                    txtCod_Present.Text = DevuelveCampo("select Cod_Present FROM CO_ORDPRO_TENDIDOS WHERE Co_CodOrdPro = '" & txtCod_OrdCorte.Text & "' and Cod_Fabrica = '" & sCod_Fabrica & "'  and Cod_ORdPro = '" & txtCod_OrdPro.Text & "'", cCONNECT)
                    sRet = DevuelveCampo("select Cod_EstPro  FROM ES_ORDPRO  WHERE Cod_Fabrica = '" & sCod_Fabrica & "' AND Cod_OrdPro = '" & txtCod_OrdPro.Text & "'", cCONNECT)
                    txtDes_Presentacion.Text = DevuelveCampo("select Des_Present  FROM ES_ESTPROPRE  WHERE Cod_EstPro = '" & sRet & "' AND Cod_PResent = '" & txtCod_Present.Text & "'", cCONNECT)
                    numPrendas.SetFocus
                Else
                    ssql = "SM_CF_Present_x_OC '" & sCod_Fabrica & "','" & txtCod_OrdCorte.Text & "' , '" & txtCod_OrdPro.Text & "'"
                    Set oTipo.oParent = Me
                    oTipo.sQuery = ssql
                    
                    oTipo.Cargar_Datos
                    oTipo.Show vbModal
                    If Codigo <> "" Then
                        txtCod_Present.Text = Trim(Codigo)
                        txtDes_Presentacion.Text = Trim(Descripcion)
                        numPrendas.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                End If
            End If
        Else
            ssql = "SM_CF_Present_x_OP '" & sCod_Fabrica & "','" & txtCod_OrdPro.Text & "',''"
            Set oTipo.oParent = Me
            oTipo.sQuery = ssql
            
            oTipo.Cargar_Datos
            oTipo.Show vbModal
            If Codigo <> "" Then
                txtCod_Present.Text = Trim(Codigo)
                txtDes_Presentacion.Text = Trim(Descripcion)
                numPrendas.SetFocus
            End If
            Set oTipo = Nothing
            Set rs = Nothing
            
        End If
     Else
        If ValidaPresentacion Then
            numPrendas.SetFocus
        End If
     End If
     numPrendas.SetFocus
    End If
    Exit Sub
Errox:
    errores err.Number
End Sub

Private Function ValidarOCorte(ByVal sCod_OrdCorte As String) As Boolean
On Error GoTo errx
Dim sRet As String
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset

    If chkOrdenCorte.Value = "0" Then
        ValidarOCorte = True
    Else
        If RTrim(sCod_OrdCorte) = "" Then
            Codigo = ""
            Descripcion = ""
            
            ssql = "SM_MUESTRA_CO_ORDPRO_X_ORDENCONFEC '$' , '$'"
            ssql = VBsprintf(ssql, sCod_Fabrica, txtCod_OrdPro.Text)
            
            Set oTipo.oParent = Me
            oTipo.sQuery = ssql
            
            oTipo.Cargar_Datos
            oTipo.Show vbModal
            If Codigo <> "" Then
                txtCod_OrdCorte.Text = Trim(Codigo)
                numNumeradoCorte.SetFocus
                ValidarOCorte = True
                sRet = txtCod_OrdCorte.Text
            End If
            Set oTipo = Nothing
            Set rs = Nothing
            
        Else
            sRet = DevuelveCampo("select Co_CodOrdPro FROM CO_ORDPRO_TENDIDOS WHERE Co_CodOrdPro = '" & txtCod_OrdCorte.Text & "' and Cod_Fabrica = '" & sCod_Fabrica & "' and Cod_ORdPro = '" & txtCod_OrdPro.Text & "'", cCONNECT)
        End If
        If sRet = "" Then
            ValidarOCorte = False
            Exit Function
        End If
    End If
    ValidarOCorte = True
Exit Function
errx:
    err.Raise err.Number, err.Source, err.Description
End Function
'jjj

Private Sub txtCod_Tarifado_GotFocus()
    SelectionText txtCod_Tarifado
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
            ssql = "exec cf_muestra_variantes_tarifado_ordpro '" & sCod_Fabrica & "','" & txtCod_OrdPro & "'"
            Set oTipo.oParent = Me
            oTipo.sQuery = ssql
            
            oTipo.Cargar_Datos
            oTipo.DGridLista.Columns(2).Width = 6000
            oTipo.Show vbModal
            If Codigo <> "" Then
                txtCod_Variante_Tarifado.Text = Trim(Codigo)
                txtDes_Tarifado = Trim(Descripcion)
                txtObservacion.SetFocus
            End If
            Set oTipo = Nothing
            Set rs = Nothing
            
        Else
            sRet = DevuelveCampo("select ISNULL(min(Des_Tarifado),'') FROM Cf_Tarifado_Variantes WHERE Cod_Tarifado ='" & txtCod_Tarifado.Text & "' AND Cod_Variante_Tarifado = '" & txtCod_Variante_Tarifado.Text & "'", cCONNECT)
            If sRet = "" Then
                Aviso "Variante de Tarifado Inexistente", 2
                Exit Sub
                txtCod_Variante_Tarifado.SetFocus
            Else
               txtDes_Tarifado.Text = sRet
               txtObservacion.SetFocus
            End If
        End If
        txtObservacion.SetFocus
    End If
End Sub


Private Sub txtCod_OrdPro_GotFocus()
    SelectionText txtCod_OrdPro
End Sub

Private Sub txtCod_OrdPro_KeyPress(KeyAscii As Integer)
    Dim iLen As Integer
    Dim ssql As String
    
    
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_OrdPro.Text) <> "" Then
            
            txtCod_OrdPro.Text = LPad(txtCod_OrdPro, 5, "0")
        
            If BuscaPedido(txtCod_OrdPro.Text) Then
                If chkOrdenCorte.Enabled Then
                    chkOrdenCorte.SetFocus
                End If
            End If
        End If
    End If

End Sub

Private Function BuscaPedido(ByVal sCod_Pedido As String) As Boolean
    Dim ssql As String
    Dim mRS As ADODB.Recordset
    
    ssql = "SM_MUESTRA_Cod_OrdPro '" & sCod_Fabrica & "', '" & sCod_Pedido & "'"
    Set mRS = GetDataSet(cCONNECT, ssql)
    
    If mRS.EOF Then
        Aviso RTrim(lblOrdPro.Caption) & " NO EXISTE", 1
        txtCod_OrdPro.SetFocus
        mRS.Close
        Set mRS = Nothing
        Exit Function
    Else
        txtCod_OrdPro.Text = mRS!cod_OrdPro
        txtDes_OrdPro.Text = mRS!Des_EstPro
        'txtCod_Tarifado.Text = MRS!Cod_EstPro
        'txtCod_Variante_Tarifado.Text = MRS!cod_Variante_Tarifado
    End If
    mRS.Close
    Set mRS = Nothing
    BuscaPedido = True
End Function


Private Function ValidaPresentacion() As Boolean
Dim sRet As String
Dim mRS As ADODB.Recordset

        If chkOrdenCorte.Value = "1" Then
            sRet = DevuelveCampo("select Cod_Present FROM CO_ORDPRO_TENDIDOS WHERE Co_CodOrdPro = '" & txtCod_OrdCorte.Text & "' and Cod_Fabrica = '" & sCod_Fabrica & "'  and Cod_ORdPro = '" & txtCod_OrdPro.Text & "' and Cod_Present =" & CStr(Val(txtCod_Present.Text)) & "", cCONNECT)
            If sRet <> "" Then
                sRet = DevuelveCampo("select Cod_EstPro  FROM ES_ORDPRO  WHERE Cod_Fabrica = '" & sCod_Fabrica & "' AND Cod_OrdPro = '" & txtCod_OrdPro.Text & "'", cCONNECT)
                txtDes_Presentacion.Text = DevuelveCampo("select Des_Present  FROM ES_ESTPROPRE  WHERE Cod_EstPro = '" & sRet & "' AND Cod_PResent = '" & txtCod_Present.Text & "'", cCONNECT)
                ValidaPresentacion = True
                Exit Function
            Else
                Aviso "Presentación ingresada no Existe ", 2
                Exit Function
            End If
        Else
            ssql = "SM_CF_Present_x_OP '" & sCod_Fabrica & "','" & txtCod_OrdPro.Text & "','" & txtCod_Present & "'"
            Set mRS = GetDataSet(cCONNECT, ssql)
            
            If Not mRS.EOF Then
                txtCod_Present.Text = mRS!cod_Present
                txtDes_Presentacion.Text = mRS!Des_Present
                ValidaPresentacion = True
                mRS.Close
                Set mRS = Nothing
                Exit Function
                
            Else
                Aviso "Presentación ingresada no Existe ", 2
                Exit Function
            End If
            
            mRS.Close
            Set mRS = Nothing
            
        
        End If
        
End Function

Private Sub cmdAddAllPaq_Click()
Dim iRowSave As Long
Dim iRowactual As Long
Dim iRowSave2 As Long
Dim sTendido As String

    iRowSave = GridEX1.Row

    If GridEX1.RowCount > 0 Then
        GridEX1.Row = 1
    End If

    iRowactual = GridEX1.Row

    Do While True
        GridEX1.Row = 1
        cmdAddpaq_Click
        If GridEX1.Row = 0 Then
            Exit Sub
        End If
    Loop
    GridEX1.Row = iRowSave
End Sub


Private Sub cmdAddpaq_Click()
    GridEX_To_GridEX GridEX1, GridEX2, rsGrid1, rsGrid2
End Sub

Private Sub GridEX_To_GridEX(ByRef GridexOrg As GridEx, ByRef GridexDst As GridEx, rsGridOrg As ADODB.Recordset, rsGridDst As ADODB.Recordset)
    Dim iRow As Long
    iRow = GridexOrg.Row
    If GridexOrg.RowCount > 0 Then
        If Not GridexDst.Find(GridexDst.Columns("Key").Index, jgexEqual, GridexOrg.Value(GridexOrg.Columns("Key").Index)) Then
            
            If RTrim(GridexOrg.Value(GridexOrg.Columns("Key").Index)) <> "" Then
                rsGridOrg.Find "Key = " & GridexOrg.Value(GridexOrg.Columns("Key").Index), , , 1
            End If
            
            Set GridexDst.ADORecordset = Nothing
            rsGridDst.AddNew
                           
            rsGridDst("Tend").Value = GridexOrg.Value(GridexOrg.Columns("Tend").Index)
            rsGridDst("Cod_Present").Value = GridexOrg.Value(GridexOrg.Columns("Cod_Present").Index)
            rsGridDst("Present").Value = GridexOrg.Value(GridexOrg.Columns("Present").Index)
            rsGridDst("#Capas").Value = GridexOrg.Value(GridexOrg.Columns("#Capas").Index)
            rsGridDst("Ord").Value = GridexOrg.Value(GridexOrg.Columns("Ord").Index)
            
            rsGridDst("Componente").Value = GridexOrg.Value(GridexOrg.Columns("Componente").Index)
            rsGridDst("Tela").Value = GridexOrg.Value(GridexOrg.Columns("Tela").Index)
            rsGridDst("Key").Value = GridexOrg.Value(GridexOrg.Columns("Key").Index)
                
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

iRowSave = GridEX2.Row
sTend = GridEX2.Value(GridEX2.Columns("key").Index)

If GridEX2.RowCount > 0 Then
    GridEX2.Row = 1
End If

iRowactual = GridEX2.Row

Do While True
    GridEX2.Row = 1
    cmdDelpaq_Click
    If GridEX2.RowCount > 0 Then
        GridEX2.Row = 1
        iRowactual = GridEX2.Row
    End If

    If GridEX2.RowCount = 0 Then
        GridEX2.Row = iRowSave
        Exit Sub
    End If
Loop
GridEX2.Row = iRowSave

End Sub

Private Sub cmdDelpaq_Click()
    GridEX_To_GridEX GridEX2, GridEX1, rsGrid2, rsGrid1
End Sub


Public Sub CargaTendidosORdenCorte()
On Error GoTo Errox
Dim ssql As String

ssql = "SM_MUESTRA_TENDIDOS_ORDCORTE '$','$','$' ,'$'"
ssql = VBsprintf(ssql, sCod_Fabrica, txtCod_OrdPro.Text, RTrim(txtNum_Ord.Text), txtCod_OrdCorte.Text)

GridEX1.ClearFields


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

Set rsGrid1 = GridEX1.ADORecordset


GridEX1.ContinuousScroll = True
GridEX1.Columns("Cod_Present").Visible = False
GridEX1.Columns("Tend").Visible = False

GridEX1.Columns("Componente").Width = 800
GridEX1.Columns("Tela").Width = 900
GridEX1.Columns("Cod_Present").Visible = False
GridEX1.Columns("Present").Visible = False
GridEX1.Columns("#Capas").Width = 600
GridEX1.Columns("Ord").Width = 435
GridEX1.Columns("Key").Visible = False

    Exit Sub
Errox:
    errores err.Number

End Sub

Public Sub CargaTendidosOrdenConfec()
On Error GoTo Errox
Dim ssql As String

ssql = "SM_MUESTRA_TENDIDOS_ORDCONFEC '$','$','$'"
ssql = VBsprintf(ssql, sCod_Fabrica, txtCod_OrdPro.Text, txtNum_Ord.Text)

GridEX2.ClearFields


Set GridEX2.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

GridEX2.ContinuousScroll = True
GridEX2.Columns("Tend").Visible = False
GridEX2.Columns("Present").Width = 915
GridEX2.Columns("#Capas").Width = 600
GridEX2.Columns("Ord").Width = 435

GridEX2.Columns("Componente").Width = 800
GridEX2.Columns("Tela").Width = 900
GridEX2.Columns("Cod_Present").Visible = False
GridEX2.Columns("Present").Visible = False
GridEX2.Columns("Key").Visible = False
Set rsGrid2 = GridEX2.ADORecordset

    Exit Sub
Errox:
    errores err.Number
End Sub



Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To ActiveControl.Columns.Count
        Debug.Print ActiveControl.Name & ".Columns(" & Chr(34) & ActiveControl.Columns(i).Caption & Chr(34) & ").width = " & CStr(ActiveControl.Columns(i).Width)
    Next
End Sub


Private Sub GridEX2_DblClick()
    Dim i As Integer
    For i = 1 To ActiveControl.Columns.Count
        Debug.Print ActiveControl.Name & ".Columns(" & Chr(34) & ActiveControl.Columns(i).Caption & Chr(34) & ").width = " & CStr(ActiveControl.Columns(i).Width)
    Next
End Sub


Private Sub RefrescaGrid(ByRef GridEx As GridEx, rsGrid As ADODB.Recordset)
    Dim oGroup As JSGroup
    
    If GridEx.Groups.Count > 0 Then
        GridEx.Groups.Remove GridEx.Groups.Count
        GridEx.Refresh
    End If
    Set GridEx.ADORecordset = rsGrid
    
    GridEx.Columns("Cod_Present").Visible = False
    
    GridEx.Columns("Cod_Present").Visible = False
    GridEx.Columns("Tend").Visible = False
    GridEx.Columns("Cod_Present").Width = 0
    GridEx.Columns("Present").Visible = False
    GridEx.Columns("#Capas").Width = 500
    GridEx.Columns("Ord").Width = 435
    GridEx.Columns("Componente").Width = 800
    GridEx.Columns("Tela").Width = 900
    GridEx.Columns("Key").Visible = False
    
    GridEx.ContinuousScroll = True
    
    GridEx.FrozenColumns = 3
    
    GridEx.RefreshGroups
    GridEx.Refresh
End Sub

Private Sub txtDes_Tarifado_KeyPress(KeyAscii As Integer)
    txtCod_Variante_Tarifado = ""
    txtCod_Variante_Tarifado_KeyPress (13)
End Sub

Private Sub txtObservacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn And Len(RTrim(txtObservacion.Text)) = 0 Then
        KeyAscii = 0
        If fraGrillas.Enabled Then
            If GridEX1.RowCount > 0 Then
                GridEX1.SetFocus
            Else
                GridEX2.SetFocus
            End If
        Else
            dtpFec_Corte.SetFocus
        End If
    End If
End Sub

Private Sub LimpiaGrids()
    Set GridEX1.ADORecordset = Nothing
    Set GridEX2.ADORecordset = Nothing
    GridEX1.ClearFields
    GridEX2.ClearFields
    Set rsGrid1 = Nothing
    Set rsGrid2 = Nothing
End Sub

Private Function VALIDALINEA(ByVal sCOD_SECTOR As String, ByVal sCod_LinPro As String)
On Error GoTo errx
Dim ssql As String
Dim sValor As String

    ssql = "SELECT COD_LINPRO FROM CF_LINEAS_PRODUCCION WHERE Cod_SecConf = '" & sCOD_SECTOR & "' AND Cod_LinPro = '" & sCod_LinPro & "'"
    sValor = DevuelveCampo(ssql, cCONNECT)
    If RTrim(FixNulos(sValor, vbString)) <> "" Then
        VALIDALINEA = True
    End If
    
    Exit Function

errx:
    errores err.Number
End Function



Private Sub txtCod_LinProconfec_KeyPress(KeyAscii As Integer)
    On Error GoTo Errox
    Dim iRet As String
    Dim sRet As String
    Dim mRS As ADODB.Recordset

    Dim ssql As String
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset

    If KeyAscii = vbKeyReturn Then
        If chkOrdenCorte.Value = "0" Then
            If RTrim(txtCod_LinProConfec.Text) <> "" Then
                     Set mRS = GetDataSet(cCONNECT, "EXEC SM_MUESTRA_LINEAS_DEL_SECTOR 'CS' , '" & txtCod_LinProConfec & "'")
                     If Not mRS.EOF Then
                          txtCod_LinProConfec.Text = mRS!cod_LinPro
                          txtDes_LinProConfec.Text = mRS!Descripcion
                     End If
                     mRS.Close
                     Set mRS = Nothing
                     txtObservacion.SetFocus
            Else
                ssql = "EXEC SM_MUESTRA_LINEAS_DEL_SECTOR 'CS' , ''"
                Set oTipo.oParent = Me
                oTipo.sQuery = ssql
                
                oTipo.Cargar_Datos
                oTipo.Show vbModal
                If Codigo <> "" Then
                    txtCod_LinProConfec.Text = Trim(Codigo)
                    txtDes_LinProConfec.Text = Trim(Descripcion)
                    txtObservacion.SetFocus
                End If
                Set oTipo = Nothing
                Set rs = Nothing
                
            End If
        Else
            If RTrim(txtCod_LinProConfec.Text) <> "" Then
                     Set mRS = GetDataSet(cCONNECT, "EXEC SM_MUESTRA_LINEAS_DEL_SECTOR 'CS' , '" & txtCod_LinProConfec & "','" & sCod_Fabrica & "','" & txtCod_OrdPro.Text & "'")
                     If Not mRS.EOF Then
                          txtCod_LinProConfec.Text = mRS!cod_LinPro
                          txtDes_LinProConfec.Text = mRS!Descripcion
                     End If
                     mRS.Close
                     Set mRS = Nothing
                     txtObservacion.SetFocus
            Else
                ssql = "EXEC SM_MUESTRA_LINEAS_DEL_SECTOR 'CS' , '','" & sCod_Fabrica & "','" & txtCod_OrdPro.Text & "'"
                Set oTipo.oParent = Me
                oTipo.sQuery = ssql
                
                oTipo.Cargar_Datos
                oTipo.Show vbModal
                If Codigo <> "" Then
                    txtCod_LinProConfec.Text = Trim(Codigo)
                    txtDes_LinProConfec.Text = Trim(Descripcion)
                    txtObservacion.SetFocus
                End If
                Set oTipo = Nothing
                Set rs = Nothing
            End If
        End If
        
    End If
    Exit Sub
Errox:
    errores err.Number
End Sub


Private Sub txtCod_LinProCorte_KeyPress(KeyAscii As Integer)
On Error GoTo Errox
Dim iRet As String
Dim sRet As String
Dim mRS As ADODB.Recordset

Dim ssql As String
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset


    If KeyAscii = vbKeyReturn Then
          If RTrim(txtCod_LinProCorte.Text) <> "" Then
                   Set mRS = GetDataSet(cCONNECT, "EXEC SM_MUESTRA_LINEAS_DEL_SECTOR 'CO' , '" & txtCod_LinProCorte & "'")
                   If Not mRS.EOF Then
                        txtCod_LinProCorte.Text = mRS!cod_LinPro
                        txtDes_LinProCorte.Text = mRS!Descripcion
                   End If
                   mRS.Close
                   Set mRS = Nothing
                   txtCod_LinProConfec.SetFocus
          Else
              ssql = "EXEC SM_MUESTRA_LINEAS_DEL_SECTOR 'CO' , ''"
              Set oTipo.oParent = Me
              oTipo.sQuery = ssql
              
              oTipo.Cargar_Datos
              oTipo.Show vbModal
              If Codigo <> "" Then
                  txtCod_LinProCorte.Text = Trim(Codigo)
                  txtDes_LinProCorte.Text = Trim(Descripcion)
                  txtCod_LinProConfec.SetFocus
              End If
              Set oTipo = Nothing
              Set rs = Nothing
              
          End If
    End If
    Exit Sub
Errox:
    errores err.Number
End Sub

'Sub ELIMINA_TENDIDO()
' Dim mensaje  As Variant
'On Error GoTo ErrElimina
'
'mensaje = MsgBox("¿Está seguro de eliminar?", vbYesNo)
'If mensaje = vbYes Then
'    ssql = "UP_ADD_CF_ORDPRO_TENDIDOS 'D','" & Me.sCod_Fabrica & "','" & Trim(txtCod_OrdPro.Text) & "','" & Trim(txtNum_Ord.Text) & "','" & Trim(txtCod_OrdCorte.Text) & "','" & GridEX2.Value(GridEX2.Columns("Tend").Index) & "'"
'    ExecuteCommandSQL cCONNECT, ssql
'End If
'CargaTendidosORdenCorte
'CargaTendidosOrdenConfec
'
'Exit Sub
'ErrElimina:
'ErrorHandler err, "ELIMINA_TENDIDO"
'End Sub

Function VALIDA(ByVal cod_OrdPro As String, ByVal cod_LinPro As String) As Boolean
Dim ssql  As String
Dim sCod_ClaPurOrd As String
On Error GoTo erroresV


sCod_ClaPurOrd = DevuelveCampo("Select cod_clapurord from es_ordpro where cod_ordpro='" & cod_OrdPro & "'", cCONNECT)

If sCod_ClaPurOrd = "PO" Then
    ssql = "UP_MAN_VALIDA_ORDEN_CONFECCION '" & cod_OrdPro & "','" & cod_LinPro & "'"
    ExecuteCommandSQL cCONNECT, ssql
End If
VALIDA = True
Exit Function
erroresV:
    VALIDA = False
    ErrorHandler err, "Valida"
End Function


Private Sub txtCodModulo_KeyPress(KeyAscii As Integer)
    BUSCA_MODULO
End Sub

Sub BUSCA_MODULO()
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    
    Set oTipo.oParent = Me
    oTipo.sQuery = "select Cod_Modulo_Corte, des_modulo_corte from co_modulos WHERE Cod_Fabrica = '001' ORDER BY Cod_Modulo_Corte"
    oTipo.Cargar_Datos
    oTipo.Show 1
    
    If Codigo <> "" Then
         txtCodModulo.Text = Trim(Codigo)
         txtDesModulo.Text = Trim(Descripcion)
         Codigo = "": Descripcion = ""
         FunctButt1.SetFocus
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub


