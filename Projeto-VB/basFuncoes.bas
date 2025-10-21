Attribute VB_Name = "basFuncoes"
Public sConnectSQL As String
Public cn As ADODB.Connection
Public cnSQL As ADODB.Connection

Sub Main()

    CriaConexao

End Sub

Sub CriaConexao()

    Dim sNomeBD As String
    Dim sNomeServidor As String
    Dim sNomeUserID As String
    Dim sPassword As String
    
    sNomeBD = "fin_card"
    sNomeServidor = "PC-TRAB-VM"
    sNomeUserID = "teste"
    sPassword = "teste"

On Error GoTo TRATAERR

    sConnectSQL = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=" & sNomeUserID & ";pwd=" & sPassword & ";Initial Catalog=" & sNomeBD & ";Data Source=" & sNomeServidor & ""

    Set cnSQL = New ADODB.Connection
    With cnSQL
        .CommandTimeout = 0
        .ConnectionTimeout = 0
        .CursorLocation = adUseServer
    End With
    cnSQL.Open sConnectSQL

    If cnSQL.State <> 1 Then
    
        End
    
    End If
    frmMenu.Show
Exit Sub

TRATAERR:

    MsgBox "Erro: " & Err.Number & " - " & Err.Description & vbCrLf & "SERVIDOR=" & sNomeServidor & vbCrLf & "USER=" & sNomeUserID & vbCrLf & "BANCO DE DADOS=" & sNomeBD

End Sub

Public Function CriaRS(sSQL As String) As ADODB.Recordset
    Dim rs As ADODB.Recordset
    
On Error GoTo TRATAERRO
    
    ' create a recordset using the provided collection
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open sSQL, cnSQL, adOpenForwardOnly, adLockOptimistic
    If rs.EOF And rs.BOF Then 'Se não possui registro
        Set CriaRS = Nothing
    Else
        Set CriaRS = rs
    End If
    
    Set rs = Nothing
    Exit Function

TRATAERRO:
        
    Dim erros As String
    Dim oErr As ADODB.Error
    
    erros = Err.Number & " - " & Err.Description & vbCrLf
       
    For Each oErr In cnSQL.Errors
        If erros <> oErr.Number & " - " & oErr.Description & vbCrLf Then
            erros = erros & oErr.Number & " - " & oErr.Description & vbCrLf
        End If
    Next oErr
    
    MsgBox erros
    Set rs = Nothing

End Function


Sub EscreverLog(texto As String)

    Dim sDirLog As String
    sDirLog = App.Path & "\RegistrosGerados.log"

    On Error Resume Next
    Open sDirLog For Append As #1

    If Err.Number <> 0 Then

        MsgBox "Erro ao abrir arquivo de log: " & Err.Description, vbCritical
        Exit Sub
    End If

    Print #1, Now() & " - " & texto

    Close #1
End Sub
