VERSION 5.00
Begin VB.Form frmMenuPrincipal 
   Caption         =   "Menu Principal"
   ClientHeight    =   6930
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7155
   LinkTopic       =   "Form1"
   ScaleHeight     =   6930
   ScaleWidth      =   7155
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command20 
      Caption         =   "Lectura Tickets v2"
      Height          =   735
      Left            =   4740
      TabIndex        =   20
      Top             =   1590
      Width           =   2205
   End
   Begin VB.CommandButton Command19 
      Caption         =   "Emision Despacho Corte Detalle Modulo [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   4740
      TabIndex        =   19
      Top             =   810
      Width           =   2205
   End
   Begin VB.CommandButton Command18 
      Caption         =   "Emision Habilitado Corte Detalle Modulo [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   4740
      TabIndex        =   18
      Top             =   60
      Width           =   2205
   End
   Begin VB.CommandButton cmdstockcostura 
      Caption         =   "stock costura "
      Height          =   675
      Left            =   2370
      TabIndex        =   17
      Top             =   6120
      Width           =   2205
   End
   Begin VB.CommandButton Command17 
      Caption         =   "Emision Produccion Corte Detalle Modulo [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2370
      TabIndex        =   16
      Top             =   3105
      Width           =   2205
   End
   Begin VB.CommandButton Command16 
      Caption         =   "Ordenes de Confeccion [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2370
      TabIndex        =   15
      Top             =   2355
      Width           =   2205
   End
   Begin VB.CommandButton Command15 
      Caption         =   "Stocks En Pre Inspección"
      Height          =   735
      Left            =   2370
      TabIndex        =   14
      Top             =   1590
      Width           =   2205
   End
   Begin VB.CommandButton Command14 
      Caption         =   "Stock Orden Acabados Prendas"
      Height          =   735
      Left            =   2370
      TabIndex        =   13
      Top             =   825
      Width           =   2205
   End
   Begin VB.CommandButton Command13 
      Caption         =   "Prendas Pre Inspección"
      Height          =   735
      Left            =   2370
      TabIndex        =   12
      Top             =   45
      Width           =   2205
   End
   Begin VB.CommandButton Command12 
      Caption         =   "Ord / Confecc. Prendas"
      Height          =   735
      Left            =   2370
      TabIndex        =   11
      Top             =   5310
      Width           =   2205
   End
   Begin VB.CommandButton Command11 
      Caption         =   "Lectura por Lotes - Tickets Confección"
      Height          =   735
      Left            =   2370
      TabIndex        =   10
      Top             =   4590
      Width           =   2205
   End
   Begin VB.CommandButton Command10 
      Caption         =   "Cortes a programar por Planeamiento Confecciones"
      Height          =   735
      Left            =   2370
      TabIndex        =   9
      Top             =   3840
      Width           =   2205
   End
   Begin VB.CommandButton Command9 
      Caption         =   "Subir Bolsa Tickets Ya Leidos"
      Height          =   735
      Left            =   45
      TabIndex        =   8
      Top             =   6105
      Width           =   2205
   End
   Begin VB.CommandButton Command8 
      Caption         =   "Lectura Tickets de Movim Confec"
      Height          =   735
      Left            =   45
      TabIndex        =   7
      Top             =   5340
      Width           =   2205
   End
   Begin VB.CommandButton Command7 
      Caption         =   "Reporte Costura"
      Height          =   735
      Left            =   45
      TabIndex        =   6
      Top             =   4590
      Width           =   2205
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Reporte Corte"
      Height          =   735
      Left            =   45
      TabIndex        =   5
      Top             =   3840
      Width           =   2205
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Lineas Produccion"
      Height          =   735
      Left            =   45
      TabIndex        =   4
      Top             =   3105
      Width           =   2205
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Lectura Tickets"
      Height          =   735
      Left            =   45
      TabIndex        =   3
      Top             =   2355
      Width           =   2205
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Proceso de Tickets"
      Height          =   735
      Left            =   45
      TabIndex        =   2
      Top             =   1590
      Width           =   2205
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Resumen Actualizacion"
      Height          =   735
      Left            =   45
      TabIndex        =   1
      Top             =   825
      Width           =   2205
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Ordenes de Confeccion"
      Height          =   735
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   2205
   End
End
Attribute VB_Name = "frmMenuPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdstockcostura_Click()
    frmRptStockCosturaNew.Show 1
End Sub

Private Sub Command1_Click()
    Load frmShowCF_OrdPro
    frmShowCF_OrdPro.Show vbModal
    Set frmShowCF_OrdPro = Nothing
End Sub

Private Sub Command10_Click()
    FrmCortesxProgramar.Show 1
End Sub

Private Sub Command11_Click()
    Load frmShowCF_LoteTicket
    frmShowCF_LoteTicket.Show vbModal
    Set frmShowCF_LoteTicket = Nothing
End Sub

Private Sub Command12_Click()
    Load frmOAPrendas
    frmOAPrendas.Show vbModal
    Set frmOAPrendas = Nothing
End Sub

Private Sub Command13_Click()
    frmShowPrendasPreInspeccion.Show 1
End Sub

Private Sub Command14_Click()
    Load frmStockOrdenAcabados
    frmStockOrdenAcabados.Show 1
End Sub

Private Sub Command15_Click()
    frmStocksEnPreInspeccion.Show 1
End Sub

Private Sub Command16_Click()
    frmShowCF_OrdPro.Show 1
End Sub

Private Sub Command17_Click()
    frmEmisionProduccionCorteDetallaModulo.Show 1
End Sub

Private Sub Command18_Click()
    frmEmisionHabilitadoCorteDetallaModulo.Show 1
End Sub

Private Sub Command19_Click()
    frmEmisionDespachoCorteDetallaModulo.Show 1
End Sub

Private Sub Command2_Click()
    Load frmResumenActualizacion
    frmResumenActualizacion.Show 1
End Sub

Private Sub Command20_Click()
    FrmLecturaTickets2.Show 1
End Sub

Private Sub Command3_Click()
    Load frmActualizacionTickets
    frmActualizacionTickets.Show vbModal
    Set frmActualizacionTickets = Nothing
End Sub

Private Sub Command4_Click()
    Load frmLecturaTickets
    frmLecturaTickets.Show 1
    Set frmLecturaTickets = Nothing
End Sub

Private Sub Command5_Click()
    Load frmLineasProducc
    frmLineasProducc.Show 1
End Sub

Private Sub Command6_Click()
    frmRptStockCorte.Show
End Sub

Private Sub Command7_Click()
    frmRptStockCosturaNew.Show
End Sub

Private Sub Command8_Click()
    Load frmLeeTicketsEspecMasiva
    frmLeeTicketsEspecMasiva.Show vbModal
    Set frmLeeTicketsEspecMasiva = Nothing
End Sub

Private Sub Command9_Click()
    Load frmTXTTicketsLeidos
    frmTXTTicketsLeidos.Show vbModal
    Set frmTXTTicketsLeidos = Nothing
End Sub

Private Sub Form_Load()

'cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;User ID=SA;Initial Catalog=ONLY_STAR;Data Source=SERVERDATA"
'cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;User ID=SA;Initial Catalog=ASISTENCIA_BK;Data Source=SERVERDATA"

cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;User ID=SA;Initial Catalog=ONLY_STAR;Data Source=SERVERDATA"
cSEGURIDAD = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;User ID=SA;Initial Catalog=SEGURIDAD;Data Source=SERVERDATA"


vusu = "SISTEMAS"
vper = "0001"
vemp = "01"
'vRuta = App.Path
vRuta = "C:\Program Files\Gestion de Pedidos"

iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))

If InStr(cCONNECT, "DESARROLLO") <> 0 Then
    MsgBox "UD ESTA INGRESANDO AL ENTORNO DE DESARROLLO", vbOKOnly
End If

End Sub
