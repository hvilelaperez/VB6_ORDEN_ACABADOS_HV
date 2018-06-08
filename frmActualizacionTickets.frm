VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmActualizacionTickets 
   Caption         =   "Actualización de Tickets de Confección"
   ClientHeight    =   885
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4470
   Icon            =   "frmActualizacionTickets.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   885
   ScaleWidth      =   4470
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   1110
      Top             =   675
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   3
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmActualizacionTickets.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmActualizacionTickets.frx":0624
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmActualizacionTickets.frx":093E
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Timer Timer1 
      Left            =   3645
      Top             =   210
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   975
      TabIndex        =   0
      Top             =   120
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "7~0~PROCESAR~True~True~&Procesar~0~0~4~~0~True~False~&Procesar~~1~0~SALIR~True~True~&Salir~0~0~3~~0~False~True~&Salir~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3555
      Top             =   675
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   540
      Left            =   240
      Picture         =   "frmActualizacionTickets.frx":0D90
      Top             =   105
      Width           =   540
   End
End
Attribute VB_Name = "frmActualizacionTickets"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim iModoPicture As Integer

Private Sub Form_Load()
    
    iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))

    iModoPicture = 0
    Image1.Picture = ImageList1.ListImages(1).Picture  '  LoadPicture("C:\Iconos\nuevos\Etiquetas\LABEL03B.ICO")
End Sub

Private Sub Form_Unload(Cancel As Integer)

If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "PROCESAR"
        ProcesarTickets
    Case "SALIR"
        Timer1.Interval = 0
        Unload Me
    End Select
End Sub

Private Sub Timer1_Timer()
    If iModoPicture = 0 Then
        Image1.Picture = ImageList1.ListImages(2).Picture   ' LoadPicture("C:\Iconos\nuevos\Etiquetas\LABEL03A.ICO")
        iModoPicture = 1
    ElseIf iModoPicture = 1 Then
        Image1.Picture = ImageList1.ListImages(1).Picture  ' LoadPicture("C:\Iconos\nuevos\Etiquetas\LABEL03B.ICO")
        iModoPicture = 2
    ElseIf iModoPicture = 2 Then
        Image1.Picture = ImageList1.ListImages(3).Picture  ' LoadPicture("C:\Iconos\249.ICO")
        iModoPicture = 0
    End If
End Sub


Private Sub ProcesarTickets()
On Error GoTo errorx
Dim ssql As String

    Timer1.Interval = 300
    ssql = "EXEC UP_ACTUALIZACION_TICKETS_CONFEC '$','$'"
    ssql = VBsprintf(ssql, vusu, ComputerName())
    ExecuteCommandSQL cCONNECT, ssql
    Timer1.Interval = 0
    Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
    
    Unload Me
Exit Sub
errorx:
    errores Err.Number
End Sub
