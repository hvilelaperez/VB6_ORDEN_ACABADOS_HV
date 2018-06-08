VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "numbox.ocx"
Begin VB.Form frmPaquetes 
   Caption         =   "Paquetes de la Orden de Confección"
   ClientHeight    =   9780
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10395
   Icon            =   "frmPaquetes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9780
   ScaleWidth      =   10395
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraCalidad 
      Caption         =   "Cambio Calidad"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2175
      Left            =   1800
      TabIndex        =   20
      Top             =   3120
      Visible         =   0   'False
      Width           =   5895
      Begin VB.TextBox TxtNum_Paquete 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         TabIndex        =   28
         Top             =   360
         Width           =   495
      End
      Begin VB.TextBox TxtDescripcion 
         Height          =   285
         Left            =   2160
         TabIndex        =   27
         Top             =   1080
         Width           =   3375
      End
      Begin VB.TextBox TxtCod_Calidad 
         Height          =   285
         Left            =   1680
         TabIndex        =   26
         Top             =   1080
         Width           =   495
      End
      Begin VB.TextBox TxtDes_Calidad 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         TabIndex        =   25
         Top             =   720
         Width           =   3375
      End
      Begin VB.TextBox TxtCalidad 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         TabIndex        =   24
         Top             =   720
         Width           =   495
      End
      Begin FunctionsButtons.FunctButt FunctButt5 
         Height          =   510
         Left            =   1680
         TabIndex        =   23
         Top             =   1440
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmPaquetes.frx":0442
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Num.Paquete:"
         Height          =   195
         Left            =   360
         TabIndex        =   29
         Top             =   480
         Width           =   1020
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Calidad Final:"
         Height          =   195
         Left            =   360
         TabIndex        =   22
         Top             =   1200
         Width           =   945
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Calidad Actual:"
         Height          =   195
         Left            =   360
         TabIndex        =   21
         Top             =   840
         Width           =   1065
      End
   End
   Begin VB.Frame fraCambioTalla 
      Caption         =   "Cambio de Talla"
      Height          =   1755
      Left            =   3195
      TabIndex        =   16
      Top             =   6990
      Visible         =   0   'False
      Width           =   3495
      Begin VB.TextBox txtCod_Talla 
         Height          =   330
         Left            =   1695
         TabIndex        =   17
         Top             =   420
         Width           =   945
      End
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   510
         Left            =   510
         TabIndex        =   18
         Top             =   975
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmPaquetes.frx":04CF
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label3 
         Caption         =   "Nueva Talla"
         Height          =   390
         Left            =   180
         TabIndex        =   19
         Top             =   420
         Width           =   1500
      End
   End
   Begin VB.CommandButton CmdRenumerar 
      Caption         =   "Renumerar Paquetes"
      Height          =   495
      Left            =   7920
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   4995
      Width           =   1095
   End
   Begin VB.Frame fraParticion 
      Caption         =   "Partición de Paquete Nro: "
      Height          =   1755
      Left            =   3195
      TabIndex        =   11
      Top             =   5505
      Visible         =   0   'False
      Width           =   3495
      Begin VB.TextBox txtNum_PrendasPaq 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   1695
         TabIndex        =   12
         Text            =   "0"
         Top             =   420
         Width           =   945
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   510
         TabIndex        =   13
         Top             =   975
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmPaquetes.frx":0566
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label2 
         Caption         =   "Reingrese Prendas Para este Paquete"
         Height          =   390
         Left            =   180
         TabIndex        =   14
         Top             =   420
         Width           =   1500
      End
   End
   Begin VB.Frame fraPrendas 
      Caption         =   "Número de Prendas"
      Height          =   1755
      Left            =   3195
      TabIndex        =   7
      Top             =   3405
      Visible         =   0   'False
      Width           =   3495
      Begin VB.TextBox txtPrendas 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   1695
         TabIndex        =   10
         Text            =   "0"
         Top             =   420
         Width           =   945
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   495
         TabIndex        =   8
         Top             =   975
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmPaquetes.frx":05FD
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label lblPrendas 
         Caption         =   "Prendas"
         Height          =   390
         Left            =   810
         TabIndex        =   9
         Top             =   480
         Width           =   1080
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Resumen de Prendas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3255
      Left            =   0
      TabIndex        =   3
      Top             =   5640
      Width           =   8985
      Begin NumBoxProject.NumBox numTotal 
         Height          =   300
         Left            =   7200
         TabIndex        =   6
         Top             =   2805
         Width           =   1665
         _ExtentX        =   2937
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
      Begin GridEX20.GridEX GridEX2 
         Height          =   2385
         Left            =   150
         TabIndex        =   4
         Top             =   225
         Width           =   8715
         _ExtentX        =   15372
         _ExtentY        =   4207
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmPaquetes.frx":0694
         Column(2)       =   "frmPaquetes.frx":075C
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmPaquetes.frx":0800
         FormatStyle(2)  =   "frmPaquetes.frx":0938
         FormatStyle(3)  =   "frmPaquetes.frx":09E8
         FormatStyle(4)  =   "frmPaquetes.frx":0A9C
         FormatStyle(5)  =   "frmPaquetes.frx":0B74
         FormatStyle(6)  =   "frmPaquetes.frx":0C2C
         ImageCount      =   0
         PrinterProperties=   "frmPaquetes.frx":0D0C
      End
      Begin VB.Label Label1 
         Caption         =   "TOTAL "
         Height          =   240
         Left            =   5640
         TabIndex        =   5
         Top             =   2850
         Width           =   1455
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   9540
      Left            =   9090
      TabIndex        =   0
      Top             =   60
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   16828
      Custom          =   $"frmPaquetes.frx":0EE4
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   550
      ControlSeparator=   10
   End
   Begin VB.Frame FraLista 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4920
      Left            =   15
      TabIndex        =   2
      Top             =   -60
      Width           =   8985
      Begin GridEX20.GridEX GridEX1 
         Height          =   4605
         Left            =   45
         TabIndex        =   1
         Top             =   165
         Width           =   8850
         _ExtentX        =   15610
         _ExtentY        =   8123
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmPaquetes.frx":153D
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmPaquetes.frx":1857
         Column(2)       =   "frmPaquetes.frx":191F
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmPaquetes.frx":19C3
         FormatStyle(2)  =   "frmPaquetes.frx":1AFB
         FormatStyle(3)  =   "frmPaquetes.frx":1BAB
         FormatStyle(4)  =   "frmPaquetes.frx":1C5F
         FormatStyle(5)  =   "frmPaquetes.frx":1D37
         FormatStyle(6)  =   "frmPaquetes.frx":1DEF
         ImageCount      =   1
         ImagePicture(1) =   "frmPaquetes.frx":1ECF
         PrinterProperties=   "frmPaquetes.frx":21E9
      End
   End
End
Attribute VB_Name = "frmPaquetes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_Fabrica As String
Public sCod_OrdPro As String
Public sNUm_SecOrd As String
Public sFlg_Corte As String
Public sCod_PresentDefault  As String
Public sDes_PresentDefault  As String
Public sFlg_Status_Ticketss As String
Public oParent As Object
Public sCo_CodOrdPro As String
Public varBusqueda As String
Dim STIPO As String
Dim iNum_PrendasPAqOLD As Integer
Dim i As Integer
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String

Dim sCod_TallaOld As String
Dim strSQL As String

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "SALIR"
            Unload Me
    End Select
End Sub

Public Function BUSCAR() As Boolean
Dim ssql As String
Dim vBookmark As Variant
Dim colTemp  As JSColumn

ssql = "SM_MUESTRA_PAQUETES_ORDEN_CONFECCION '$','$','$'"
ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd)

vBookmark = GridEX1.Row
GridEX1.ClearFields


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

GridEX1.Row = vBookmark

GridEX1.ContinuousScroll = True

GridEX1.Columns("Num_Paquete").Width = 1185
GridEX1.Columns("Cod_Present").Width = 0
GridEX1.Columns("Cod_Present").Visible = False
GridEX1.Columns("Des_Present").Width = 2580
GridEX1.Columns("Cod_Talla").Width = 1260
GridEX1.Columns("Num_Prendas").Width = 1200
GridEX1.Columns("Num_Prendas_Inicial").Width = 705
GridEX1.Columns("Num_Prendas_Final").Width = 690
GridEX1.Columns("Num_Mermas").Width = 800
GridEX1.Columns("Fec_Habilitado").Width = 1500
GridEX1.Columns("Fec_Despacho_Acabado").Width = 1500
GridEX1.Columns("Cod_Proveedor").Width = 1500
GridEX1.Columns("Des_Proveedor").Width = 1500
GridEX1.Columns("Cod_OrdProv").Width = 1500
GridEX1.Columns("Cod_OrdTra").Width = 1500
GridEX1.Columns("Num_Paquete_Origen").Width = 1500
GridEX1.Columns("Num_Paquete_Destino").Width = 1500
GridEX1.Columns("Cod_EstPro").Width = 1500
GridEX1.Columns("Num_Tendido").Width = 1500
GridEX1.Columns("Flg_ParaRecuperar").Width = 1000
GridEX1.Columns("Flg_ParaRecuperar").Caption = "Para Recuperado"

GridEX1.FrozenColumns = 4

'GridEX2.Columns("").Visible = False
'GridEX2.Columns("").Width = 2500
'GridEX2.Columns("").CellStyle = ""

'GridEX2.Columns("").ColumnType = jgexIconAndText
'GridEX2.Columns("").HeaderIcon = 1
'GridEX2.Columns("").DefaultIcon = 1

GridEX1.Columns("NUM_PAQUETE").ColumnType = jgexIconAndText
GridEX1.Columns("NUM_PAQUETE").DefaultIcon = 1

Call Me.GridEX1.Find(1, jgexEqual, varBusqueda)

ssql = "SM_MUESTRA_CF_ORDCNFPAQ_TOTALES '$','$','$'"
ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd)

vBookmark = GridEX2.Row
GridEX2.ClearFields

Set GridEX2.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

GridEX2.Columns("Presentacion").Width = 1000
GridEX2.Columns("Descrip Presentac").Width = 4000
GridEX2.Columns("Talla").Width = 2000
GridEX2.Columns("Prendas").Width = 1650

GridEX2.Row = vBookmark

GridEX2.ContinuousScroll = True
If GridEX2.RowCount > 0 Then
    numTotal.Text = GridEX2.Value(GridEX2.Columns("TOTAL").Index)
Else
    numTotal.Text = 0
End If

GridEX2.Columns("TOTAL").Visible = False
GridEX2.Columns("TOTAL").Width = 0

End Function

Private Sub CmdRenumerar_Click()
If GridEX1.RowCount = 0 Then Exit Sub
'If Me.sFlg_Status_Ticketss = "P" Then
Call RENUMERAR_CAJAS
'Else
'    MsgBox "No se puede renumerar paquetes", vbCritical
'End If
End Sub

Private Sub Form_Load()
    Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    Me.FunctButt1.FunctionsUser = sSeguridad
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "ADICIONAR"
        If sFlg_Status_Ticketss = "P" Then
            Load frmPaquetesMant
            Set frmPaquetesMant.oParent = Me
            frmPaquetesMant.sAccion = "I"
            frmPaquetesMant.sCod_Fabrica = sCod_Fabrica
            frmPaquetesMant.sCod_OrdPro = sCod_OrdPro
            frmPaquetesMant.sNUm_SecOrd = sNUm_SecOrd
            frmPaquetesMant.sFlg_Corte = sFlg_Corte
            frmPaquetesMant.sCod_PresentDefault = sCod_PresentDefault
            frmPaquetesMant.sDes_PresentDefault = sDes_PresentDefault
            If sCo_CodOrdPro = "" Then
                frmPaquetesMant.txtCod_OrdTra.Text = ""
                frmPaquetesMant.lblPartida.Visible = False
                frmPaquetesMant.txtCod_OrdTra.Visible = False
                frmPaquetesMant.lblTendido.Visible = False
                frmPaquetesMant.txtNum_Tendido.Visible = False
            Else
                frmPaquetesMant.txtCod_OrdTra.Visible = True
                frmPaquetesMant.lblTendido.Visible = True
                frmPaquetesMant.txtNum_Tendido.Visible = True
                
            End If
            If RTrim(sCod_PresentDefault) <> "0" Then
                frmPaquetesMant.txtCod_Present.Text = sCod_PresentDefault
                frmPaquetesMant.txtDes_Presentacion.Text = sDes_PresentDefault
                frmPaquetesMant.txtCod_Present.Enabled = False
                frmPaquetesMant.txtDes_Presentacion.Enabled = False
            End If
            frmPaquetesMant.Show vbModal
            Set frmPaquetesMant = Nothing
        Else
            Aviso "Orden se encuentra Explosionada", 2
            Exit Sub
        End If
    Case "MODIFICAR"
        If GridEX1.RowCount > 0 Then
            If sFlg_Status_Ticketss = "P" Then
                Load frmPaquetesMant
                Set frmPaquetesMant.oParent = Me
                frmPaquetesMant.sAccion = "U"
                frmPaquetesMant.fraDatos.Enabled = True
                frmPaquetesMant.sCod_Fabrica = sCod_Fabrica
                frmPaquetesMant.sCod_OrdPro = sCod_OrdPro
                frmPaquetesMant.sNUm_SecOrd = sNUm_SecOrd
                frmPaquetesMant.sFlg_Corte = sFlg_Corte
                frmPaquetesMant.sCod_PresentDefault = sCod_PresentDefault
                frmPaquetesMant.TxtNum_Paquete.Text = GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index)
                frmPaquetesMant.txtCod_Present.Text = GridEX1.Value(GridEX1.Columns("Cod_PResent").Index)
                frmPaquetesMant.txtDes_Presentacion = GridEX1.Value(GridEX1.Columns("Des_Present").Index)
                frmPaquetesMant.txtCod_Talla = GridEX1.Value(GridEX1.Columns("Cod_Talla").Index)
                frmPaquetesMant.numPrendas.Text = GridEX1.Value(GridEX1.Columns("Num_Prendas").Index)
                frmPaquetesMant.numPrendas.Text = GridEX1.Value(GridEX1.Columns("Num_Prendas").Index)
                
                
                frmPaquetesMant.numCopia.Enabled = False
                If sCo_CodOrdPro = "" Then
                    frmPaquetesMant.txtCod_OrdTra.Text = ""
                    frmPaquetesMant.lblPartida.Visible = False
                    frmPaquetesMant.txtCod_OrdTra.Visible = False
                    frmPaquetesMant.lblTendido.Visible = False
                    frmPaquetesMant.txtNum_Tendido.Visible = False
                    
                Else
                    frmPaquetesMant.txtNum_Tendido.Text = GridEX1.Value(GridEX1.Columns("Num_Tendido").Index)
                
                    frmPaquetesMant.txtCod_OrdTra = GridEX1.Value(GridEX1.Columns("Partida").Index)
                    frmPaquetesMant.txtCod_OrdTra.Visible = True
                    frmPaquetesMant.lblTendido.Visible = True
                    frmPaquetesMant.txtNum_Tendido.Visible = True
                End If
                
                If RTrim(sCod_PresentDefault) <> "0" Then
                    frmPaquetesMant.txtCod_Present.Enabled = False
                    frmPaquetesMant.txtDes_Presentacion.Enabled = False
                End If
    
                frmPaquetesMant.Show vbModal
            
                Set frmPaquetesMant = Nothing
            Else
                Aviso "Orden se encuentra Explosionada", 2
                Exit Sub
            End If
            
        End If
    Case "ELIMINAR"
        If GridEX1.RowCount > 0 Then
            If sFlg_Status_Ticketss = "P" Then
                If GridEX1.Row = GridEX1.RowCount Then
                    Load frmPaquetesMant
                    Set frmPaquetesMant.oParent = Me
                    frmPaquetesMant.fraDatos.Enabled = False
                    frmPaquetesMant.sAccion = "D"
                    frmPaquetesMant.sCod_Fabrica = sCod_Fabrica
                    frmPaquetesMant.sCod_OrdPro = sCod_OrdPro
                    frmPaquetesMant.sNUm_SecOrd = sNUm_SecOrd
                    frmPaquetesMant.sFlg_Corte = sFlg_Corte
                    frmPaquetesMant.sCod_PresentDefault = sCod_PresentDefault
                    frmPaquetesMant.TxtNum_Paquete.Text = GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index)
                    frmPaquetesMant.txtCod_Present.Text = GridEX1.Value(GridEX1.Columns("Cod_PResent").Index)
                    frmPaquetesMant.txtDes_Presentacion = GridEX1.Value(GridEX1.Columns("Des_Present").Index)
                    frmPaquetesMant.txtCod_Talla = GridEX1.Value(GridEX1.Columns("Cod_Talla").Index)
                    frmPaquetesMant.numPrendas.Text = GridEX1.Value(GridEX1.Columns("Num_Prendas").Index)
                    
                    frmPaquetesMant.fraDatos.Enabled = False
                    frmPaquetesMant.numCopia.Enabled = False
                    If sCo_CodOrdPro = "" Then
                        frmPaquetesMant.txtCod_OrdTra.Text = ""
                        frmPaquetesMant.lblPartida.Visible = False
                        frmPaquetesMant.txtCod_OrdTra.Visible = False
                        frmPaquetesMant.lblTendido.Visible = False
                        frmPaquetesMant.txtNum_Tendido.Visible = False
                    Else
                        frmPaquetesMant.txtNum_Tendido.Text = GridEX1.Value(GridEX1.Columns("Num_Tendido").Index)
                        frmPaquetesMant.txtCod_OrdTra = GridEX1.Value(GridEX1.Columns("Partida").Index)
                        frmPaquetesMant.txtCod_OrdTra.Visible = True
                        frmPaquetesMant.lblTendido.Visible = True
                        frmPaquetesMant.txtNum_Tendido.Visible = True
                        
                    End If
                    
                    frmPaquetesMant.Show vbModal
                    Set frmPaquetesMant = Nothing
                Else
                    Aviso "Sólo se puede eliminar el último paquete", 2
                End If
            Else
                Aviso "Orden se encuentra Explosionada", 2
                Exit Sub
            End If
        End If
    Case "CONSULTAR"
        Load frmPaquetesMant
        Set frmPaquetesMant.oParent = Me
        frmPaquetesMant.fraDatos.Enabled = False
        frmPaquetesMant.sAccion = ""
        frmPaquetesMant.sCod_Fabrica = sCod_Fabrica
        frmPaquetesMant.sCod_OrdPro = sCod_OrdPro
        frmPaquetesMant.sNUm_SecOrd = sNUm_SecOrd
        frmPaquetesMant.sFlg_Corte = sFlg_Corte
        frmPaquetesMant.sCod_PresentDefault = sCod_PresentDefault
        frmPaquetesMant.TxtNum_Paquete.Text = GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index)
        frmPaquetesMant.txtCod_Present.Text = GridEX1.Value(GridEX1.Columns("Cod_PResent").Index)
        frmPaquetesMant.txtDes_Presentacion = GridEX1.Value(GridEX1.Columns("Des_Present").Index)
        frmPaquetesMant.txtCod_Talla = GridEX1.Value(GridEX1.Columns("Cod_Talla").Index)
        frmPaquetesMant.numPrendas.Text = GridEX1.Value(GridEX1.Columns("Num_Prendas").Index)
        frmPaquetesMant.txtNum_Tendido.Text = GridEX1.Value(GridEX1.Columns("Num_Tendido").Index)
        frmPaquetesMant.txtCod_OrdTra = GridEX1.Value(GridEX1.Columns("Partida").Index)
        frmPaquetesMant.numCopia.Enabled = False
        frmPaquetesMant.fraDatos.Enabled = False
        frmPaquetesMant.Show vbModal
        Set frmPaquetesMant = Nothing
    
    Case "GENERARPAQ"
        GenerarPaquetes
    Case "MERMAS"
        Load frmManMermas
        frmManMermas.varCod_Fabrica = sCod_Fabrica
        frmManMermas.varCod_OrdPro = sCod_OrdPro
        frmManMermas.varNum_SecOrd = sNUm_SecOrd
        frmManMermas.varNum_Paquete = GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index)
        frmManMermas.txtPaquete = GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index) & " - " & GridEX1.Value(GridEX1.Columns("Des_Present").Index)
        frmManMermas.CARGA_GRID
        frmManMermas.Show 1
        Set frmManMermas = Nothing
        
        If Me.GridEX1.RowCount > 0 Then
            varBusqueda = GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index)
        End If
        
        Call Me.BUSCAR
        
        varBusqueda = ""
    Case "SALDOSCOSTURA"
        If GridEX1.RowCount > 0 Then
            SALDOCOSTURA
        End If
    Case "AJUSTETERCEROS"
        If GridEX1.RowCount > 0 Then
            AJUSTETERCEROS
        End If
    Case "PARTICION"
        If GridEX1.RowCount > 0 Then
            iNum_PrendasPAqOLD = GridEX1.Value(GridEX1.Columns("NUM_PRENDAS").Index)
            txtNum_PrendasPaq.Text = iNum_PrendasPAqOLD
            FunctButt1.Visible = False
            fraParticion.Visible = True
        End If
    Case "SALIDASCC"
        Load FrmManMermas_CenCostos
        FrmManMermas_CenCostos.varCod_Fabrica = sCod_Fabrica
        FrmManMermas_CenCostos.varCod_OrdPro = sCod_OrdPro
        FrmManMermas_CenCostos.varNum_SecOrd = sNUm_SecOrd
        FrmManMermas_CenCostos.varNum_Paquete = GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index)
        FrmManMermas_CenCostos.txtPaquete = GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index) & " - " & GridEX1.Value(GridEX1.Columns("Des_Present").Index)
        FrmManMermas_CenCostos.CARGA_GRID
        FrmManMermas_CenCostos.Show 1
        Set FrmManMermas_CenCostos = Nothing
        
        If Me.GridEX1.RowCount > 0 Then
            varBusqueda = GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index)
        End If
        
        Call Me.BUSCAR
        
        varBusqueda = ""
    Case "REDUCCIONPRENDAS"
        Load FrmReduccionPrendasCortadas
        With FrmReduccionPrendasCortadas
            .TxtCodFabrica = Me.sCod_Fabrica
            .TxtDesFabrica = DevuelveCampo("select nom_fabrica from tg_fabrica where cod_fabrica='" & Me.sCod_Fabrica & "'", cCONNECT)
            .txtCod_OrdPro = Me.sCod_OrdPro
            .txtNum_SecOrd = Me.sNUm_SecOrd
            .TxtNum_Paquete = GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index)
            .TxtPrendas = GridEX1.Value(GridEX1.Columns("NUM_PRENDAS").Index)
            .Show vbModal
            Call BUSCAR
        End With
        Set FrmReduccionPrendasCortadas = Nothing
    Case "PARARECUPERADO"
        If GridEX1.RowCount = 0 Then Exit Sub
        Call PARA_RECUPERADO
    Case "PIEZASFALTANTES"
        If GridEX1.RowCount = 0 Then Exit Sub
        If Trim(GridEX1.Value(GridEX1.Columns("Flg_ParaRecuperar").Index)) <> "*" Then
            MsgBox "Paquete no seleccionado para recuperado", vbInformation
            Exit Sub
        End If
        Call ENTREGA_PIEZAS_FALTANTES
    Case "IMPPAQUETES"
        If GridEX1.RowCount = 0 Then Exit Sub
        Call IMPRIME_PAQUETES
    Case "CAMBIARTALLA"
        If GridEX1.RowCount = 0 Then Exit Sub
        sCod_TallaOld = RTrim(GridEX1.Value(GridEX1.Columns("COD_TALLA").Index))
        txtCod_Talla.Text = sCod_TallaOld
        Me.fraCambioTalla.Visible = True
    Case "CALIDAD"
        FraCalidad.Visible = True
        TxtCalidad.Text = GridEX1.Value(GridEX1.Columns("calidad").Index)
        TxtDes_Calidad.Text = DevuelveCampo("select descripcion from tg_calidad where cod_calidad ='" & GridEX1.Value(GridEX1.Columns("calidad").Index) & "'", cCONNECT)
        TxtNum_Paquete.Text = GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index)
        TxtCod_Calidad.Text = ""
        txtDescripcion.Text = ""
        TxtCod_Calidad.SetFocus
    Case "SALIR"
        Unload Me
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo errx
Dim ssql As String

    Select Case ActionName
    Case "ACEPTAR"
        If STIPO = "SALDOS" Then
            ssql = "UP_ACT_CF_ORDPRO_PAQ_PDAS_A_SALDOS '$' ,'$','$','$',$ ,'$','$'"
            ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd, GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index), TxtPrendas.Text, vusu, ComputerName())
        Else
            ssql = "UP_ACT_CF_ORDPRO_PAQ_PDAS_A_AJUSTE_TERCEROS '$' ,'$','$','$',$ ,'$','$'"
            ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd, GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index), TxtPrendas.Text, vusu, ComputerName())
        End If
        
        ExecuteCommandSQL cCONNECT, ssql
        Me.fraPrendas.Visible = False
        Me.FunctButt1.Visible = True
        
        BUSCAR
    Case "CANCELAR"
        Me.fraPrendas.Visible = False
        Me.FunctButt1.Visible = True
    End Select
    
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "ACEPTAR"
        ParticiondePaquete
    Case "CANCELAR"
        FunctButt1.Visible = True
        fraParticion.Visible = False
    End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            CambiarTalla
        Case "CANCELAR"
            Me.fraCambioTalla.Visible = False
    End Select
End Sub

Private Sub FunctButt5_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Call Cambia_Calidad
    FraCalidad.Visible = False
Case "SALIR"
    FraCalidad.Visible = False
End Select
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    Cancel = True
End Sub

Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Caption & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
End Sub

Private Sub GridEX2_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    Cancel = True
End Sub

Private Sub GenerarPaquetes()
On Error GoTo Errox
Dim oMessa As clsMessages
Dim ssql As String
Dim iRet As Integer
Dim sSiNO As String

Set oMessa = New clsMessages
oMessa.Codigo = MESSAGECODE.kMESSAGE_ASK_PROCESS
oMessa.OptionalText = "GENERACION DE PAQUETES"

If Not oMessa.ShowMesage(iLanguage) Then
    Exit Sub
End If

ssql = "EXEC SS_CONSULTA_TENDIDOS_ORDCONF '$','$','$'"
ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd)
iRet = DevuelveCampo(ssql, cCONNECT)

If iRet > 1 Then
    Set oMessa = New clsMessages
    oMessa.Codigo = MESSAGECODE.kMESSAGE_ASK_PROCESS
    oMessa.OptionalText = "O/C Tiene varios Colores. Desea numerar por Color ?"
    If oMessa.ShowMesage(iLanguage) Then
        sSiNO = "S"
    Else
        sSiNO = "N"
    End If
Else
    sSiNO = "S"
End If

ssql = "EXEC UP_GENERA_PAQUETES_ORDCONFEC '$' , '$' , '$' , '$'"
ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd, sSiNO)

ExecuteCommandSQL cCONNECT, ssql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

BUSCAR
oParent.BUSCAR
Exit Sub
Errox:
    errores err.Number
End Sub



Private Sub SALDOCOSTURA()
    lblPrendas.Caption = "Prendas Saldos Costura: "
    STIPO = "SALDOS"
    TxtPrendas.Text = GridEX1.Value(GridEX1.Columns("Num_A_Saldos").Index)
    fraPrendas.Visible = True
    FunctButt1.Visible = False
    
End Sub

Private Sub AJUSTETERCEROS()
    lblPrendas.Caption = "Prendas Ajuste Terceros: "
    STIPO = "AJUSTETERCEROS"
    TxtPrendas.Text = GridEX1.Value(GridEX1.Columns("Num_Ajuste_Terceros").Index)
    fraPrendas.Visible = True
    FunctButt1.Visible = False
End Sub

Private Sub ParticiondePaquete()
On Error GoTo Errox
Dim oMessa As clsMessages
Dim ssql As String
Dim iRet As Integer
Dim sSiNO As String
Dim sNum_Paquete As String
Dim sFlg_Sector As String

sFlg_Sector = DevuelveCampo("SELECT Flg_Sector FROM SEGURIDAD..SEG_PERFIL WHERE COD_PERFIL ='" & vper & "'", cSEGURIDAD)

sNum_Paquete = GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index)

If Val(txtNum_PrendasPaq.Text) <= 0 Then
    Mensaje kMESSAGE_ERR_NOTEMPTY
    txtNum_PrendasPaq.SetFocus
    Exit Sub
End If

If Val(txtNum_PrendasPaq.Text) >= iNum_PrendasPAqOLD Then
    Aviso "Número de Prendas deben ser menor que la cantidad original", 2
    txtNum_PrendasPaq.SetFocus
    Exit Sub
End If


Set oMessa = New clsMessages
oMessa.Codigo = MESSAGECODE.kMESSAGE_ASK_PROCESS
oMessa.OptionalText = "PARTICION DE PAQUETE"

If Not oMessa.ShowMesage(iLanguage) Then
    Exit Sub
End If


ssql = "EXEC UP_PARTICION_PAQUETES_ORDCONFEC '$' , '$' , '$' , '$' , $, '$','$'"
ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd, sNum_Paquete, Val(txtNum_PrendasPaq.Text), vusu, sFlg_Sector)

ExecuteCommandSQL cCONNECT, ssql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

FunctButt1.Visible = True
fraParticion.Visible = False

BUSCAR
oParent.BUSCAR
FunctButt1.Visible = True
fraParticion.Visible = False

Exit Sub
Errox:
    errores err.Number
    FunctButt1.Visible = True
    fraParticion.Visible = False
End Sub

Sub RENUMERAR_CAJAS()
Dim ssql As String
On Error GoTo erRenumera

ssql = "SM_RENUMERA_PAQUETES '" & Me.sCod_Fabrica & "','" & Me.sCod_OrdPro & "','" & Me.sNUm_SecOrd & "'"

ExecuteCommandSQL cCONNECT, ssql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

BUSCAR
Exit Sub
erRenumera:
    ErrorHandler err, "RENUMERAR_CAJAS"
End Sub

Sub PARA_RECUPERADO()
Dim ssql As String
Dim MensajeA As Variant
On Error GoTo ErrRecuperado

If GridEX1.Value(GridEX1.Columns("Flg_ParaRecuperar").Index) = "*" Then
    MensajeA = MsgBox("¿Esta seguro de DESMARCAR para recuperar?", vbYesNo)
    If MensajeA = vbNo Then Exit Sub
Else
    MensajeA = MsgBox("¿Esta seguro de MARCAR para recuperar?", vbYesNo)
    If MensajeA = vbNo Then Exit Sub
End If

ssql = "SM_Paq_ParaRecuperado '" & Me.sCod_Fabrica & "','" & Me.sCod_OrdPro & "','" & Me.sNUm_SecOrd & "','" & GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Flg_ParaRecuperar").Index)) & "'"
ExecuteCommandSQL cCONNECT, ssql

Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

BUSCAR
Exit Sub
ErrRecuperado:
    ErrorHandler err, "Para Recuperado"
End Sub

Sub ENTREGA_PIEZAS_FALTANTES()
Dim ssql As String
Dim MensajeA As Variant
On Error GoTo ErrRecuperado

If GridEX1.Value(GridEX1.Columns("Fec_CorteEntregaRecuperado").Index) <> "" Then
    MensajeA = MsgBox("¿Esta seguro de QUITAR piezas Faltantes?", vbYesNo)
    If MensajeA = vbNo Then Exit Sub
Else
    MensajeA = MsgBox("¿Esta seguro de ENTREGAR piezas faltantes?", vbYesNo)
    If MensajeA = vbNo Then Exit Sub
End If

ssql = "SM_Paq_EntregaPiezasFaltantes '" & Me.sCod_Fabrica & "','" & Me.sCod_OrdPro & "','" & Me.sNUm_SecOrd & "','" & GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index) & "','" & Format(GridEX1.Value(GridEX1.Columns("Fec_CorteEntregaRecuperado").Index), "dd/mm/yyyy") & "'"
ExecuteCommandSQL cCONNECT, ssql

Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

BUSCAR
Exit Sub
ErrRecuperado:
    ErrorHandler err, "Para Recuperado"

End Sub

Sub IMPRIME_PAQUETES()
Dim oo As Object

On Error GoTo errreporte
    
    
    Dim EsOpen As Integer
    
    With frmExcelCal
        .Show 1
        EsOpen = .Opcion
    End With
    
    If EsOpen = 0 Then
        Set oo = CreateObject("excel.application")
            
        oo.Workbooks.Open vRuta & "\RptPaquetes.xlt"
        oo.DisplayAlerts = False
        oo.Visible = True
        oo.Run "REPORTE", Me.sCod_Fabrica, Me.sCod_OrdPro, Me.sNUm_SecOrd, cCONNECT
        Screen.MousePointer = vbNormal
    Else
        Dim Ruta As String
        
        Dim oConexOo As String
        Dim UsuOo As String
        Dim PswOo As String

        
        strSQL = "SELECT ConexRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
        oConexOo = DevuelveCampo(strSQL, cSEGURIDAD)
        
        strSQL = "SELECT UsuRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
        UsuOo = DevuelveCampo(strSQL, cSEGURIDAD)
        
        strSQL = "SELECT PswRptOo FROM SEG_EMPRESAS WHERE cod_EMPRESA ='" & Trim(vemp) & "'"
        PswOo = DevuelveCampo(strSQL, cSEGURIDAD)
        
        Ruta = vRuta & "\RptPaquetes.ots"
        
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = Ruta
        oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "Reporte"
        
        oo.Run Me.sCod_Fabrica, Me.sCod_OrdPro, Me.sNUm_SecOrd, oConexOo, UsuOo, PswOo
    End If
    Set oo = Nothing
    
    Exit Sub
errreporte:
    errores err.Number
End Sub

Private Sub TxtCod_Calidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCA_CALIDAD(1)
End If
End Sub

Private Sub txtCod_Talla_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_Talla.Text) = "" Then
            BuscaPresentacion "2"
        Else
            FunctButt4.SetFocus
        End If
    End If
End Sub

Private Function BuscaPresentacion(ByVal STIPO As String) As Boolean
On Error GoTo errorx

Dim ssql As String
Dim sRet As String

Dim oTipo As New frmBusqGeneralNew
Dim rs As New ADODB.Recordset

ssql = "SM_MUESTRA_PRESENT_ORDPROCOLTAL '$' , '$' , '$' ,'$' , '$'"
ssql = VBsprintf(ssql, sCod_Fabrica, _
sCod_OrdPro, _
GridEX1.Value(GridEX1.Columns("COD_PRESENT").Index), _
sNUm_SecOrd, _
sFlg_Corte)

Set oTipo.oParent = Me
oTipo.sQuery = ssql

oTipo.Cargar_Datos
    oTipo.DGridLista.Columns("Cod_Talla").Caption = "Talla"

oTipo.Show vbModal
If Codigo <> "" Then
    txtCod_Talla.Text = Trim(Codigo)
    FunctButt4.SetFocus
End If

Set oTipo = Nothing
Set rs = Nothing
Exit Function

errorx:
    
    errores err.Number
End Function

Private Function CambiarTalla() As Boolean
On Error GoTo errorx
Dim ssql As String
Dim mRS As ADODB.Recordset

If txtCod_Talla = sCod_TallaOld Then
    Aviso "Nueva Talla debe ser diferente a la Actual", 1
    Exit Function
End If

If RTrim(txtCod_Talla) = "" Then
   Aviso "Código de Talla es Obligatorio", 2
   txtCod_Talla.SetFocus
   Exit Function
End If

ssql = "SM_VALIDA_PRESENT_TALLA '$','$','$','$','$' ,'$'"
ssql = VBsprintf(ssql, sCod_Fabrica, _
sCod_OrdPro, _
sNUm_SecOrd, _
GridEX1.Value(GridEX1.Columns("COD_PRESENT").Index), _
txtCod_Talla.Text, sFlg_Corte)
  
Set mRS = GetDataSet(cCONNECT, ssql)
If mRS.EOF Then
    mRS.Close
    Set mRS = Nothing
    Aviso "Talla NO VALIDA", 2
    If txtCod_Talla.Enabled Then
        txtCod_Talla.SetFocus
    End If
    Exit Function
End If
mRS.Close
Set mRS = Nothing


ssql = "UP_CAMBIA_TALLA_PAQUETE_ORDCONFECCION '$','$','$','$','$'"
ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd, GridEX1.Value(GridEX1.Columns("NUM_PAQUETE").Index), txtCod_Talla.Text)


ExecuteCommandSQL cCONNECT, ssql
Me.fraCambioTalla.Visible = False
BUSCAR
Exit Function
errorx:
    errores err.Number
End Function

Public Sub BUSCA_CALIDAD(Tipo As Integer)
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "SELECT Cod_Calidad AS 'Código', Descripcion AS 'Descripción' FROM tg_calidad WHERE cod_Calidad like '%" & Trim(TxtCod_Calidad.Text) & "%'"
Else
    oTipo.sQuery = "SELECT Cod_Calidad AS 'Código', Descripcion AS 'Descripción' FROM tg_calidad WHERE descripcion like '%" & Trim(txtDescripcion.Text) & "%'"
End If

oTipo.Cargar_Datos
oTipo.Show 1
If Codigo <> "" Then
    TxtCod_Calidad.Text = Trim(Codigo)
    txtDescripcion.Text = Trim(Descripcion)
    Codigo = "": Descripcion = ""
    FunctButt5.SetFocus
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub

Sub Cambia_Calidad()
On Error GoTo errCalidad

strSQL = "CF_UP_ACTUALIZA_CF_ORDPRO_PAQ_CALIDAD '" & sCod_Fabrica & "','" & sCod_OrdPro & "','" & sNUm_SecOrd & "','" & TxtNum_Paquete.Text & "','" & TxtCod_Calidad.Text & "'"
ExecuteCommandSQL cCONNECT, strSQL

Exit Sub
errCalidad:
    MsgBox err.Description, vbCritical, "Cambia Calidad"
End Sub

Private Sub TxtDescripcion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCA_CALIDAD(2)
End If
End Sub
