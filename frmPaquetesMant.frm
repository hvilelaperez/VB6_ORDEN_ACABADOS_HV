VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "numbox.ocx"
Begin VB.Form frmPaquetesMant 
   Caption         =   "Paquete de la Orden de Confección"
   ClientHeight    =   3855
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6690
   Icon            =   "frmPaquetesMant.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3855
   ScaleWidth      =   6690
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraDatos 
      Height          =   3165
      Left            =   30
      TabIndex        =   9
      Top             =   -60
      Width           =   6585
      Begin VB.TextBox txtNum_Tendido 
         Height          =   315
         Left            =   1845
         TabIndex        =   6
         Top             =   2190
         Width           =   855
      End
      Begin VB.TextBox txtCod_OrdTra 
         Height          =   315
         Left            =   1845
         TabIndex        =   5
         Top             =   1785
         Width           =   855
      End
      Begin NumBoxProject.NumBox numCopia 
         Height          =   330
         Left            =   1830
         TabIndex        =   7
         Top             =   2670
         Width           =   780
         _ExtentX        =   1376
         _ExtentY        =   582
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
      Begin VB.TextBox txtCod_Talla 
         Height          =   315
         Left            =   1845
         TabIndex        =   3
         Top             =   990
         Width           =   2340
      End
      Begin VB.TextBox txtDes_Presentacion 
         Height          =   315
         Left            =   2745
         MaxLength       =   8
         TabIndex        =   2
         Top             =   555
         Width           =   3615
      End
      Begin VB.TextBox txtCod_Present 
         Height          =   315
         Left            =   1845
         MaxLength       =   3
         TabIndex        =   1
         Top             =   555
         Width           =   855
      End
      Begin VB.TextBox txtNum_Paquete 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   315
         Left            =   1845
         MaxLength       =   5
         TabIndex        =   0
         Top             =   150
         Width           =   705
      End
      Begin NumBoxProject.NumBox numPrendas 
         Height          =   300
         Left            =   1845
         TabIndex        =   4
         Top             =   1395
         Width           =   1275
         _ExtentX        =   2249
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
      Begin VB.Label lblTendido 
         AutoSize        =   -1  'True
         Caption         =   "Nro de Tendido"
         Height          =   195
         Left            =   105
         TabIndex        =   16
         Top             =   2265
         Width           =   1275
      End
      Begin VB.Label lblPartida 
         AutoSize        =   -1  'True
         Caption         =   "Partida :"
         Height          =   195
         Left            =   105
         TabIndex        =   15
         Top             =   1875
         Width           =   585
      End
      Begin VB.Label Label5 
         Caption         =   "Nro Paquetes iguales Adicionales a Generar :"
         Height          =   420
         Left            =   90
         TabIndex        =   14
         Top             =   2625
         Width           =   1725
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Talla :"
         Height          =   195
         Left            =   105
         TabIndex        =   13
         Top             =   1080
         Width           =   435
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Presentación :"
         Height          =   195
         Left            =   105
         TabIndex        =   12
         Top             =   660
         Width           =   1020
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Número de Prendas :"
         Height          =   195
         Left            =   90
         TabIndex        =   11
         Top             =   1455
         Width           =   1500
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Paquete Nro :"
         Height          =   195
         Left            =   90
         TabIndex        =   10
         Top             =   270
         Width           =   990
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2100
      TabIndex        =   8
      Top             =   3255
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmPaquetesMant.frx":0442
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmPaquetesMant"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public oParent As Object
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public sCod_OrdProv As String

Dim ssql As String
Public sCod_Fabrica As String
Public sCod_OrdPro As String
Public sNUm_SecOrd As String
Public sFlg_Corte As String
Public sCod_PresentDefault As String
Public sDes_PresentDefault As String
Public sAccion As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo Errx

Dim iCod_Present As Integer
Dim sCod_TAlla As String
Dim iNum_Prendas As Long
Dim sNum_Paquete As String
Dim sRet   As String
Dim iRet As String
Dim mrs As ADODB.Recordset
Dim i As Integer
Dim sFlg_Sector As String

    Select Case ActionName
    Case "ACEPTAR"
             sFlg_Sector = DevuelveCampo("SELECT Flg_Sector FROM SEGURIDAD..SEG_PERFIL WHERE COD_PERFIL ='" & vper & "'", cSEGURIDAD)
 
             sNum_Paquete = txtNum_Paquete.Text
             iCod_Present = txtCod_Present.Text
             sCod_TAlla = txtCod_Talla.Text
             iNum_Prendas = numPrendas.Text
                          
             If Val(iCod_Present) = 0 Then
                Aviso "Código de Presentación es Obligatorio", 2
                If txtCod_Present.Enabled Then
                    txtCod_Present.SetFocus
                End If
                Exit Sub
             End If
                          
             If RTrim(sCod_TAlla) = "" Then
                Aviso "Código de Talla es Obligatorio", 2
                txtCod_Talla.SetFocus
                Exit Sub
             End If
                          
             If iNum_Prendas <= 0 Then
                Aviso "Número de Prendas debe ser mayor que Cero ", 2
                numPrendas.SetFocus
                Exit Sub
             End If
             
            ssql = "SM_VALIDA_PRESENT_TALLA '$','$','$','$','$' ,'$'"
            ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd, iCod_Present, sCod_TAlla, sFlg_Corte)
            Set mrs = GetDataSet(cCONNECT, ssql)
            If mrs.EOF Then
                mrs.Close
                Set mrs = Nothing
                Aviso "Presentación / Talla NO VALIDA", 2
                If sCod_PresentDefault = "0" Then
                    If txtCod_Present.Enabled Then
                        txtCod_Present.SetFocus
                    End If
                Else
                    If txtCod_Talla.Enabled Then
                        txtCod_Talla.SetFocus
                    End If
                End If
                Exit Sub
            End If
            mrs.Close
            Set mrs = Nothing

            If oParent.sCo_CodOrdPro <> "" Then
                If RTrim(txtCod_OrdTra.Text) <> "" Then
                    If Not ValidaOrdTra(oParent.sCo_CodOrdPro, txtCod_OrdTra.Text) Then
                        Aviso "Partida Inexistente", 1
                        txtCod_OrdTra.SetFocus
                        Exit Sub
                    End If
                Else
                    Aviso "Partida es obligatoria", 1
                    txtCod_OrdTra.SetFocus
                    Exit Sub
                End If
                
                If RTrim(txtNum_Tendido.Text) <> "" Then
                    If Not ValidaTendido(txtNum_Tendido.Text) Then
                        Aviso "Nro de Tendido Inexistente", 1
                        txtNum_Tendido.SetFocus
                       Exit Sub
                   End If
                Else
                    Aviso "Nro de Tendido es obligatorio", 1
                    txtNum_Tendido.SetFocus
                    Exit Sub
            End If
                
            End If
             
             ssql = "UP_CF_OrdPro_Paq '$','$','$','$',$,'$',$,'$', '$' ,'$' , '$' , '$', '$','$'"
             ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd, sNum_Paquete, iCod_Present, sCod_TAlla, iNum_Prendas, sAccion, txtCod_OrdTra.Text, sCod_OrdProv, oParent.sCo_CodOrdPro, txtNum_Tendido.Text, vusu, vper)
             ExecuteCommandSQL cCONNECT, ssql
             
             If sAccion = "I" Then
                If Val(numCopia.Text) > 0 Then
                    For i = 1 To Val(numCopia.Text)
                        ssql = "UP_CF_OrdPro_Paq '$','$','$','$',$,'$',$,'$', '$' , '$' , '$' , '$' ,'$','$'"
                        ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd, sNum_Paquete, iCod_Present, sCod_TAlla, iNum_Prendas, sAccion, txtCod_OrdTra.Text, sCod_OrdProv, oParent.sCo_CodOrdPro, txtNum_Tendido.Text, vusu, vper)
                        ExecuteCommandSQL cCONNECT, ssql
                    Next
                End If
             End If
             
             oParent.BUSCAR
             oParent.oParent.BUSCAR
             Unload Me
    Case "CANCELAR"
        Unload Me
    End Select
    
    Exit Sub
Errx:
    errores err.Number
End Sub

Private Sub numCopia_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub numPrendas_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If numCopia.Enabled Then
            If oParent.sCo_CodOrdPro = "" Then
                numCopia.SetFocus
            Else
                txtCod_OrdTra.SetFocus
            End If
        Else
            FunctButt1.SetFocus
        End If
    End If
End Sub

Private Sub txtCod_OrdTra_KeyPress(KeyAscii As Integer)
On Error GoTo Errx
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset

    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_OrdTra.Text) = "" Then
            Codigo = ""
            Descripcion = ""
            
            ssql = "SM_MUESTRA_CO_ORDPRO_TELAS2 '$' "
            ssql = VBsprintf(ssql, oParent.sCo_CodOrdPro)
                        
            Set oTipo.oParent = Me
            oTipo.sQuery = ssql
            
            oTipo.Cargar_Datos
            oTipo.Show vbModal
            If Codigo <> "" Then
                txtCod_OrdTra.Text = Trim(Codigo)
                sCod_OrdProv = Trim(Descripcion)
            Else
                sCod_OrdProv = ""
            End If
            
            Set oTipo = Nothing
            Set rs = Nothing
        End If
        
        If txtNum_Tendido.Enabled Then
            txtNum_Tendido.SetFocus
        End If

    End If
Exit Sub
Errx:
    err.Raise err.Number, err.Source, err.Description
End Sub

Private Sub txtCod_Present_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If txtCod_Present.Text = "" Then
            BuscaPresentacion "1"
        Else
            txtCod_Talla.SetFocus
        End If
    End If
End Sub


Private Function BuscaPresentacion(ByVal sTipo As String) As Boolean
On Error GoTo errorx

Dim ssql As String
Dim sRet As String

Dim oTipo As New frmBusqGeneralNew
Dim rs As New ADODB.Recordset

If sTipo = "1" Then
    txtCod_Present.Text = ""
End If

ssql = "SM_MUESTRA_PRESENT_ORDPROCOLTAL '$' , '$' , '$' ,'$' , '$'"
ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, txtCod_Present.Text, sNUm_SecOrd, sFlg_Corte)

Set oTipo.oParent = Me
oTipo.sQuery = ssql

oTipo.Cargar_Datos
If RTrim(txtCod_Present.Text) = "" Then
    oTipo.DGridLista.Columns("Cod_Present").Caption = "Present"
    oTipo.DGridLista.Columns("Cod_Present").Caption = "Nro Present."
    oTipo.DGridLista.Columns("Des_PResent").Caption = "Presentación"
    oTipo.DGridLista.Columns("Cod_Talla").Caption = "Talla"
    oTipo.DGridLista.Columns("Des_Present").Width = 2500
Else
    'oTipo.DGridLista.Columns(2).Width = 0
    oTipo.DGridLista.Columns("Cod_Talla").Caption = "Talla"
    
End If

oTipo.Show vbModal
If Codigo <> "" Then
    If RTrim(sCod_PresentDefault) = "0" Then
        If sTipo = "1" Then
            txtCod_Present.Text = Trim(Codigo)
            txtDes_Presentacion.Text = Trim(Descripcion)
            txtCod_Talla.Text = TipoAdd
        Else
            txtCod_Talla.Text = Trim(Codigo)
        End If
    Else
        If sTipo = "1" Then
            txtCod_Talla.Text = Codigo
        Else
            txtCod_Talla.Text = Codigo
        End If
    End If
    numPrendas.SetFocus
End If

Set oTipo = Nothing
Set rs = Nothing
Exit Function

errorx:
    
    errores err.Number
End Function

Private Sub txtCod_Talla_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_Talla.Text) = "" Then
            BuscaPresentacion "2"
        Else
            numPrendas.SetFocus
        End If
    End If
End Sub



Private Function ValidaTendido(ByVal sNum_Tendido As String) As Boolean
On Error GoTo errorx

Dim ssql As String
Dim mrs As ADODB.Recordset

    ssql = "SM_MUESTRA_TENDIDOS_ORDCONFEC_VALIDA '$'  , '$' , '$' , '$'"
    ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd, sNum_Tendido)

    Set mrs = GetDataSet(cCONNECT, ssql)

    If Not mrs.EOF Then
        ValidaTendido = True
    Else
        ValidaTendido = False
    End If
    
    Exit Function
errorx:
    
    errores err.Number
End Function


Private Function ValidaOrdTra(ByVal sCo_CodOrdPro As String, ByVal sCod_Ordtra As String) As Boolean
On Error GoTo errorx

Dim ssql As String
Dim mrs As ADODB.Recordset

    ssql = "EXEC SM_MUESTRA_CO_ORDPRO_TELAS1 '$', '$'"
    ssql = VBsprintf(ssql, sCo_CodOrdPro, txtCod_OrdTra.Text)
    
    Set mrs = GetDataSet(cCONNECT, ssql)
    If Not mrs.EOF Then
        sCod_OrdProv = mrs!Cod_OrdProv
        ValidaOrdTra = True
    Else
        ValidaOrdTra = False
    End If
    
    Exit Function
errorx:
    
    errores err.Number
End Function

Private Sub txtNum_Tendido_KeyPress(KeyAscii As Integer)

On Error GoTo Errx
Dim oTipo As New frmBusqGeneral
Dim rs As ADODB.Recordset

    If KeyAscii = vbKeyReturn Then
        If RTrim(txtNum_Tendido.Text) = "" Then
            Codigo = ""
            Descripcion = ""
            
            ssql = "SM_MUESTRA_TENDIDOS_ORDCONFEC '$'  , '$' , '$'"
            ssql = VBsprintf(ssql, sCod_Fabrica, sCod_OrdPro, sNUm_SecOrd)

            Set rs = GetDataSet(cCONNECT, ssql)

            If Not rs.EOF Then
                If rs.RecordCount = 1 Then
                    txtNum_Tendido.Text = rs!Tend
                    rs.Close
                    Set rs = Nothing
                    
                    If numCopia.Enabled Then
                        numCopia.SetFocus
                    Else
                        FunctButt1.SetFocus
                    End If
                    
                    Exit Sub
                End If
            End If

            Set oTipo.oParent = Me
            oTipo.sQuery = ssql

            oTipo.Cargar_Datos
            oTipo.Show vbModal
            
            If Codigo <> "" Then
                txtNum_Tendido.Text = Trim(Codigo)
            End If
            
            Set oTipo = Nothing
            Set rs = Nothing
        End If
               
        
        If numCopia.Enabled Then
            numCopia.SetFocus
        Else
            FunctButt1.SetFocus
        End If
    End If
Exit Sub
Errx:
    err.Raise err.Number, err.Source, err.Description

End Sub
