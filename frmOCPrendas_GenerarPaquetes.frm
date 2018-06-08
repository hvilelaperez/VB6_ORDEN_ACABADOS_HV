VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmOCPrendas_GenerarPaquetes 
   Caption         =   "Generación de Paquetes O/Confec Prendas"
   ClientHeight    =   5940
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6750
   LinkTopic       =   "Form1"
   ScaleHeight     =   5940
   ScaleWidth      =   6750
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtDes_LinProDst 
      Height          =   315
      Left            =   1560
      TabIndex        =   1
      Top             =   75
      Width           =   5115
   End
   Begin VB.TextBox txtCod_LinProDst 
      Height          =   315
      Left            =   690
      MaxLength       =   3
      TabIndex        =   0
      Top             =   75
      Width           =   855
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4875
      Left            =   0
      TabIndex        =   3
      Top             =   480
      Width           =   6615
      _ExtentX        =   11668
      _ExtentY        =   8599
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmOCPrendas_GenerarPaquetes.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmOCPrendas_GenerarPaquetes.frx":0352
      Column(2)       =   "frmOCPrendas_GenerarPaquetes.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmOCPrendas_GenerarPaquetes.frx":04BE
      FormatStyle(2)  =   "frmOCPrendas_GenerarPaquetes.frx":05F6
      FormatStyle(3)  =   "frmOCPrendas_GenerarPaquetes.frx":06A6
      FormatStyle(4)  =   "frmOCPrendas_GenerarPaquetes.frx":075A
      FormatStyle(5)  =   "frmOCPrendas_GenerarPaquetes.frx":0832
      FormatStyle(6)  =   "frmOCPrendas_GenerarPaquetes.frx":08EA
      FormatStyle(7)  =   "frmOCPrendas_GenerarPaquetes.frx":09CA
      FormatStyle(8)  =   "frmOCPrendas_GenerarPaquetes.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmOCPrendas_GenerarPaquetes.frx":12CE
      PrinterProperties=   "frmOCPrendas_GenerarPaquetes.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4200
      TabIndex        =   4
      Top             =   5400
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "7~0~ACEPTAR~True~True~&Aceptar~0~0~4~~0~True~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~3~~0~False~True~&Cancelar~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Linea:"
      Height          =   195
      Left            =   90
      TabIndex        =   2
      Top             =   105
      Width           =   435
   End
End
Attribute VB_Name = "frmOCPrendas_GenerarPaquetes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_Fabrica As String
Public codOrdPro As String
Public codTarifado As String
Public codVarianteTarifado As String
Public codPresentacion As String
Public oParent As Object
Public codigo As String
Public Descripcion  As String

Dim strSQL As String


Sub Cargar()
On Error GoTo Err_Cargar
    
strSQL = "EXEC CF_SM_Cf_OrdPro_Prendas_Por_Generar_Paquetes '" & _
         sCod_Fabrica & "','" & codOrdPro & "','" & codPresentacion & "'"

                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.FrozenColumns = 4
  
GridEX1.ColumnHeaderHeight = 600
GridEX1.Columns("Cod_Talla").TextAlignment = jgexAlignRight
GridEX1.Columns("Cod_Talla").Caption = "Cod.Talla"
GridEX1.Columns("Cod_Talla").Width = 800

  
GridEX1.Columns("Cod_Talla").EditType = jgexEditNone
GridEX1.Columns("Por_Paquetear").EditType = jgexEditNone
GridEX1.Columns("Total").EditType = jgexEditNone
GridEX1.Columns("Num_Prendas_Paqueteadas").EditType = jgexEditNone


GridEX1.Columns("total").Caption = "Total Prendas"
GridEX1.Columns("Total").Width = 1200


GridEX1.Columns("Num_Prendas_Paqueteadas").Caption = "Prendas Paquetadas"
GridEX1.Columns("Num_Prendas_Paqueteadas").Width = 1000



GridEX1.Columns("Por_Paquetear").Caption = "Prendas Por Paquetear"
GridEX1.Columns("Por_Paquetear").Width = 1000


GridEX1.Columns("Prendas_x_cada_paquete").Caption = "Prendas Por Cada Paquete"
GridEX1.Columns("Prendas_x_cada_paquete").Width = 1200


GridEX1.Columns("Num_Paquetes_a_Generar").Caption = "Num Paquetes a Generar."
GridEX1.Columns("Num_Paquetes_a_Generar").Width = 1200
  
Exit Sub
Err_Cargar:
    MsgBox err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
            SALVAR_DATOS
            
    Case "CANCELAR"
        Unload Me
End Select
End Sub


Sub SALVAR_DATOS()
    Dim i As Integer
    
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String

    If RTrim(txtCod_LinProDst.Text) = "" Then
        MsgBox "Debe ingresar linea de Producción", vbCritical, "Error"
        Exit Sub
    End If
    
        For i = 1 To GridEX1.ADORecordset.RecordCount
            GridEX1.Row = i
            
            If GridEX1.Value(GridEX1.Columns("Prendas_x_cada_paquete").Index) < 0 Or GridEX1.Value(GridEX1.Columns("Prendas_x_cada_paquete").Index) < 0 Then
                MsgBox "Cantidades deben Ser Mayor que 0", vbCritical + vbOKOnly, "Generar Paquetes Prendas"
                Exit Sub
            End If
            
            If GridEX1.Value(GridEX1.Columns("Prendas_x_cada_paquete").Index) * GridEX1.Value(GridEX1.Columns("Num_Paquetes_a_Generar").Index) > GridEX1.Value(GridEX1.Columns("Por_Paquetear").Index) Then
                MsgBox "Cantidad de Paquetes a Generar Excede el Saldo de prendas. Revisar"  'Las Prenda por Paquete x El # de Paquetes a Generar debe Ser <= al # Prendas Por Paquetear", vbCritical + vbOKOnly, "Generar Paquetes Prendas"
                Exit Sub
            End If
                        
        Next
    
        For i = 1 To GridEX1.ADORecordset.RecordCount
            GridEX1.Row = i
            If GridEX1.Value(GridEX1.Columns("Prendas_x_cada_paquete").Index) > 0 And GridEX1.Value(GridEX1.Columns("Prendas_x_cada_paquete").Index) > 0 Then
                    strSQL = "EXEC CF_MAN_GENERAR_CF_ORDPRO_PAQ_PRENDAS '" & _
                    sCod_Fabrica & "','" & _
                    codOrdPro & "','" & _
                    codTarifado & "','" & _
                    codVarianteTarifado & "','" & _
                    codPresentacion & "','" & _
                    GridEX1.Value(GridEX1.Columns("cod_talla").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("Prendas_x_cada_paquete").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("Num_Paquetes_a_Generar").Index) & "','" & _
                    txtCod_LinProDst & "'"
                    ExecuteCommandSQL cCONNECT, strSQL
            End If
        Next

        oParent.BUSCAR
        Mensaje kMESSAGE_INF_DATA_SAVE
        Unload Me
    Exit Sub
Salvar_DatosErr:
    ErrorHandler err, "Salvar_Datos"
End Sub




Private Sub GridEX1_GotFocus()
    GridEX1.Col = 5
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    'GridEX1.MultiSelect
    LastCol = LastCol
End Sub

Private Sub txtCod_LinProDst_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCod_LinProDst.Text) = "" Then
            Call Me.BuscaLinea(3)
        Else
            Call Me.BuscaLinea(1)
        End If
    End If
End Sub

Private Sub txtDes_LinProDst_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(txtDes_LinProDst.Text) = "" Then
        Call Me.BuscaLinea(3)
      Else
         Call Me.BuscaLinea(2)
      End If
    End If
End Sub

Public Sub BuscaLinea(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(Cod_LinPro) as 'Codigo' , RTRIM(Descripcion) AS 'Descripción' FROM CF_Lineas_Produccion WHERE Cod_SecConf='CS' and"
    Me.txtCod_LinProDst = Trim(Me.txtCod_LinProDst)
    Me.txtDes_LinProDst = Trim(Me.txtDes_LinProDst)

    Select Case opcion
    Case 1: strSQL = strSQL & " Cod_LinPro   like '%" & Trim(Me.txtCod_LinProDst) & "%'  "
    Case 2: strSQL = strSQL & " Descripcion  like '%" & Trim(Me.txtDes_LinProDst) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_LinPro) as 'Codigo' , RTRIM(Descripcion) AS 'Descripción' FROM CF_Lineas_Produccion  where  Cod_SecConf='CS'"
    End Select
    
    
    Me.txtCod_LinProDst = ""
    Me.txtDes_LinProDst = ""
    With frmBusqGeneralNew
        frmBusqGeneralNew.Ancho = 4000
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        frmBusqGeneralNew.DGridLista.Columns(2).Width = 1500
        
        codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIóN").Index)
        End If
        
        If codigo <> "" Then
            Me.txtCod_LinProDst = RTrim(codigo)
            Me.txtDes_LinProDst = RTrim(Descripcion)
            Me.GridEX1.SetFocus
        End If
        
            'FunctButt1.SetFocus
    End With
    Unload frmBusqGeneralNew
    Set frmBusqGeneralNew = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub
