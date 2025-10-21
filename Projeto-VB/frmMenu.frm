VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmMenu 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Desafio vb6"
   ClientHeight    =   2040
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   4575
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2040
   ScaleWidth      =   4575
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FramePrincipal 
      Height          =   1935
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   4335
      Begin VB.Frame FrameExportar 
         Caption         =   "Exportar"
         Height          =   855
         Left            =   2760
         TabIndex        =   3
         Top             =   480
         Width           =   1095
         Begin VB.CommandButton cmdExportarExcel 
            Height          =   550
            Left            =   240
            Picture         =   "frmMenu.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   4
            ToolTipText     =   "Exportar Excel"
            Top             =   240
            Width           =   550
         End
      End
      Begin VB.Frame FrameTransacoes 
         Caption         =   "Transações"
         Height          =   855
         Left            =   480
         TabIndex        =   1
         Top             =   480
         Width           =   1095
         Begin VB.CommandButton cmdConsultaTransacao 
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   550
            Left            =   240
            MaskColor       =   &H00E0E0E0&
            Picture         =   "frmMenu.frx":0C42
            Style           =   1  'Graphical
            TabIndex        =   2
            ToolTipText     =   "Transações"
            Top             =   240
            Width           =   550
         End
      End
      Begin MSComDlg.CommonDialog CommonDialog1 
         Left            =   3840
         Top             =   240
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
   End
End
Attribute VB_Name = "frmMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private rs As ADODB.Recordset

Private Sub cmdConsultaTransacao_Click()
    frmConsultaCardTransacoes.Show vbModal
End Sub

Private Sub cmdExportarExcel_Click()

    Dim sSQL As String
    

    Set rs = New ADODB.Recordset
    
    sSQL = " SELECT A.Id_Transacao AS ID, A.Numero_Cartao AS NumCartao, A.Valor_Transacao AS Valor, CONVERT(VARCHAR(10),A.Data_Transacao,103) + ' ' + CONVERT(VARCHAR(10),A.Data_Transacao,108) AS Data, "
    sSQL = sSQL & " A.Descricao AS 'Desc', CASE A.Status_Transacao WHEN 0 THEN 'Aprovada' WHEN 1 THEN 'Pendente' "
    sSQL = sSQL & " WHEN 2 THEN 'Cancelada' END AS Status FROM tb_card_transacoes A "
    sSQL = sSQL & " WHERE FORMAT(A.Data_Transacao, 'yyyy-MM') = FORMAT(DATEADD(MONTH,-1,GETDATE()), 'yyyy-MM') "
    
    Set rs = CriaRS(sSQL)
    
    Call ExportaExcel(rs, CommonDialog1)
    
    rs.Close
    Set rs = Nothing
    
End Sub

Public Sub ExportaExcel(rsAUX As ADODB.Recordset, JanelaDeSalvamento As CommonDialog)

    Dim i As Long
    Dim P As Long
    Dim newCell As String
    Dim xl As Excel.Application
    Dim pasta As New Workbook
    Dim planilha As New Worksheet
    Dim ultimaColuna As String
    Dim letraPlanilha As String
    
    Set xl = CreateObject("excel.application")
    Set pasta = xl.Workbooks.Add()
    'Set planilha = pasta.Worksheets("Plan1")
    Set planilha = pasta.Worksheets(1)
     'xl.Visible = True
     
     
    For P = 0 To rsAUX.Fields.Count - 1

        planilha.Range(Chr(P + 65) & "1").Value = rsAUX.Fields(P).Name

    Next

    rs.MoveFirst
    
    For i = 1 To rsAUX.RecordCount

        For P = 0 To rsAUX.Fields.Count - 1

            newCell = Chr(P + 65) & (i + 1)

            
            If IsDate(rsAUX.Fields(P).Value) = True Then
                planilha.Range(newCell).NumberFormat = "@"
            End If
            
            If IsNumeric(rsAUX.Fields(P).Value) = True Then
                planilha.Range(newCell).NumberFormat = "0"
            End If

            planilha.Range(newCell).Value = rsAUX.Fields(P).Value

        Next
        
        rs.MoveNext

    Next
        
    For i = 0 To rsAUX.Fields.Count - 1
        For P = 1 To rsAUX.Fields.Count - 1
            If (P + 1) > (rsAUX.Fields.Count - 1) Then
                planilha.Range(Chr(i + 65) & "1:" & Chr(i + 65) & (P + 1)).Columns.AutoFit
            End If
        Next
    Next
    
    'On Error GoTo cancel_error
    
    JanelaDeSalvamento.DialogTitle = "Salvando Planilha"
    JanelaDeSalvamento.Filter = "Pasta de Trabalho do Excel (*.xlsx) |*.xlsx| All Files (*.*) |*.*|"
    JanelaDeSalvamento.FileName = "Transacao_Ultimo_Mes.xlsx"
    JanelaDeSalvamento.ShowOpen
    
    pasta.SaveAs (JanelaDeSalvamento.FileName)
    pasta.Close False

    ' Liberamos a memória
    xl.Application.Quit
    Set planilha = Nothing
    Set pasta = Nothing
    Set xl = Nothing
    
    Exit Sub
        
'cancel_error:
'    If Err.Number <> vbCancel Then
'        MsgBox Err.Description
'    End If
     
End Sub


