VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmOCPrendas_StocksporLinea 
   Caption         =   "Stocks por Linea"
   ClientHeight    =   5640
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10320
   LinkTopic       =   "Form1"
   ScaleHeight     =   5640
   ScaleWidth      =   10320
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   4785
      Left            =   75
      TabIndex        =   0
      Top             =   75
      Width           =   10140
      _ExtentX        =   17886
      _ExtentY        =   8440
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
      Column(1)       =   "frmOCPrendas_StocksporLinea.frx":0000
      Column(2)       =   "frmOCPrendas_StocksporLinea.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmOCPrendas_StocksporLinea.frx":016C
      FormatStyle(2)  =   "frmOCPrendas_StocksporLinea.frx":02A4
      FormatStyle(3)  =   "frmOCPrendas_StocksporLinea.frx":0354
      FormatStyle(4)  =   "frmOCPrendas_StocksporLinea.frx":0408
      FormatStyle(5)  =   "frmOCPrendas_StocksporLinea.frx":04E0
      FormatStyle(6)  =   "frmOCPrendas_StocksporLinea.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmOCPrendas_StocksporLinea.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt5 
      Height          =   510
      Left            =   8910
      TabIndex        =   1
      Top             =   4995
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~1~~0~Falso~Falso~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmOCPrendas_StocksporLinea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public cod_Fabrica As String
Public cod_OrdPro As String
Public cod_Tarifado As String
Public cod_Variante_Tarifado As String
Public cod_Present As String
Public oParent As Object
Dim strSQL As String
Dim sOpcion As String




Public Sub Cargar()
On Error GoTo Err_Buscar
    
strSQL = "EXEC CF_SM_Almacen_Costura_Prendas '" & _
           cod_Fabrica & "','" & _
           cod_OrdPro & "','" & _
           cod_Present & "','" & _
           cod_Tarifado & "','" & _
           cod_Variante_Tarifado & "'"

                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'GridEX1.FrozenColumns = 8
  
GridEX1.ColumnHeaderHeight = 500
GridEX1.Columns("Cod_Present").Caption = "Cod. Present"
GridEX1.Columns("Cod_Present").Width = 800

GridEX1.Columns("DES_PRESENT").Caption = "Desc. Present"
GridEX1.Columns("DES_PRESENT").Width = 800

GridEX1.Columns("Cod_Talla").Caption = "Cod. Talla"
GridEX1.Columns("Cod_Talla").Width = 800

GridEX1.Columns("Cod_SecConf").Caption = "Cod. SecConf"
GridEX1.Columns("Cod_SecConf").Width = 800

GridEX1.Columns("Cod_LinPro").Caption = "Cod. LinPro"
GridEX1.Columns("Cod_LinPro").Width = 800

GridEX1.Columns("DES_LINPRO").Caption = "Desc. LinPro"
GridEX1.Columns("DES_LINPRO").Width = 800

GridEX1.Columns("Cod_Proveedor").Caption = "Cod. Proveedor"
GridEX1.Columns("Cod_Proveedor").Width = 800

GridEX1.Columns("Num_Entradas").Caption = "Num. Entradas"
GridEX1.Columns("Num_Entradas").Width = 800

GridEX1.Columns("Num_Realizadas").Caption = "Num. Realizadas"
GridEX1.Columns("Num_Realizadas").Width = 800

GridEX1.Columns("Fec_PriEntrada").Caption = "Fec. Pri. Entrada"
GridEX1.Columns("Fec_PriEntrada").Width = 800

GridEX1.Columns("Fec_UltEntrada").Caption = "Fec. Ult. Entrada"
GridEX1.Columns("Fec_UltEntrada").Width = 800

GridEX1.Columns("Fec_PriRealizada").Caption = "Fec. Pri. Realizada"
GridEX1.Columns("Fec_PriRealizada").Width = 800

GridEX1.Columns("Fec_UltRealizada").Caption = "Fec. Ult. Realizada"
GridEX1.Columns("Fec_UltRealizada").Width = 800

GridEX1.Columns("Num_Mermas").Caption = "Num. Mermas"
GridEX1.Columns("Num_Mermas").Width = 800

GridEX1.Columns("Num_EnTerceros").Caption = "Num. En Terceros"
GridEX1.Columns("Num_EnTerceros").Width = 800

GridEX1.Columns("Num_EnReprocesos").Caption = "Num. En Reprocesos"
GridEX1.Columns("Num_EnReprocesos").Width = 800

GridEX1.Columns("Num_EnSaldos").Caption = "Num. En Saldos"
GridEX1.Columns("Num_EnSaldos").Width = 800

GridEX1.Columns("Num_Ajuste").Caption = "Num. Ajuste"
GridEX1.Columns("Num_Ajuste").Width = 800

GridEX1.Columns("Flg_Status").Caption = "Flg Status"
GridEX1.Columns("Flg_Status").Width = 800


Exit Sub
Err_Buscar:
    MsgBox err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub

Private Sub FunctButt5_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Select Case ActionName
          Case "SALIR"
            Unload Me
    End Select
  
End Sub
