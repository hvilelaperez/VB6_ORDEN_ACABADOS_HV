VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmLecturaTickets 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Lectura de Tickets"
   ClientHeight    =   1140
   ClientLeft      =   48
   ClientTop       =   336
   ClientWidth     =   6588
   LinkTopic       =   "Form1"
   ScaleHeight     =   1140
   ScaleWidth      =   6588
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   516
      Left            =   276
      TabIndex        =   0
      Top             =   168
      Width           =   6024
      _ExtentX        =   10626
      _ExtentY        =   910
      Custom          =   $"frmLecturaTickets.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   50
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   660
      Top             =   705
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmLecturaTickets"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Dim varRutaArchivo As String
Dim varLinea As String
Dim Nro_TicketsAntes As Integer
Dim Nro_TicketsAhora As Integer


Public Sub SUBIR_TICKETS()
On Error GoTo ErrLectura_Tickets
    strSQL = "select TOP 1 isnull(Ruta_Ticket,'') as 'Ruta_Ticket' from tg_control"
    varRutaArchivo = DevuelveCampo(strSQL, cCONNECT)
    
    If Trim(varRutaArchivo) <> "" Then

        
        Dim fs As Scripting.FileSystemObject
        Set fs = New Scripting.FileSystemObject
        
        Dim File1 As Scripting.TextStream
        
        If fs.FileExists(varRutaArchivo) Then
        
            'Contamos la cantidad de registro anteriores
            strSQL = "SELECT COUNT(*) FROM CF_BOLSA_TICKETS_LEIDOS WHERE SUBSTRING(Registro,1,1) = '2'"
            Nro_TicketsAntes = DevuelveCampo(strSQL, cCONNECT)
        
            'Aqui definimos un objeto connection
            Dim CadConn As ADODB.Connection
            Set CadConn = New ADODB.Connection
            
            CadConn.Open cCONNECT
        
            'Aqui leeremos el archivo
            Set File1 = fs.OpenTextFile(varRutaArchivo, ForReading, False, TristateFalse)
            While Not File1.AtEndOfStream
                varLinea = File1.ReadLine
                
                strSQL = "EXEC UP_MAN_CFBOLSATICKETSLEIDOS 'I','" & varLinea & "',''"
                CadConn.Execute strSQL
                
            Wend
            File1.Close
            
            'Aqui eliminamos el archivo
            Call fs.DeleteFile(varRutaArchivo, True)
            
            CadConn.Close
            Set CadConn = Nothing
            
            strSQL = "SELECT COUNT(*) FROM CF_BOLSA_TICKETS_LEIDOS WHERE SUBSTRING(Registro,1,1) = '2'"
            Nro_TicketsAhora = DevuelveCampo(strSQL, cCONNECT)
            
            MsgBox "Se han importado " & CStr(Nro_TicketsAhora - Nro_TicketsAntes) & " registros", vbInformation, "Mensaje"
            
        Else
            MsgBox "El archivo de tickets no se encuentra en la direccion especificada. Sirvase verificar", vbInformation, "Mensaje"
        End If
    Else
        MsgBox "La ruta del archivo de tickets se encuentra vacia. Sirvase verificar", vbInformation, "Mensaje"
    End If
Exit Sub
ErrLectura_Tickets:
    MsgBox err.Description, vbInformation, "Error SUBIENDO Tickets"
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "LECTURA"
                      Call Me.LECTURA_Tracker
        Case "LECTURATICKETS"
            Load frmLecturaManualTickets
            frmLecturaManualTickets.Show vbModal
            Set frmLecturaManualTickets = Nothing
        Case "SUBIRTICKETS"
                      Call Me.SUBIR_TICKETS
        Case "SUBIRBOLSATICKETS"
                      Load frmTXTTicketsLeidos
                      Set frmTXTTicketsLeidos.oParent = Me
                      frmTXTTicketsLeidos.Show vbModal
                      Set frmTXTTicketsLeidos = Nothing
        Case "SALIR"
                      Unload Me
    End Select
End Sub

Public Sub LECTURA_Tracker()
On Error GoTo ErrLectura_Tickets

strSQL = "select isnull(ProgrComunicacion,'') as 'ProgrComunicacion' From CF_control"
varRutaArchivo = DevuelveCampo(strSQL, cCONNECT)
    
If Trim(varRutaArchivo) <> "" Then
    
    Shell varRutaArchivo, vbMaximizedFocus
    
End If
    
Exit Sub
ErrLectura_Tickets:
    MsgBox err.Description, vbInformation, "Error Leyendo Tickets"

End Sub


