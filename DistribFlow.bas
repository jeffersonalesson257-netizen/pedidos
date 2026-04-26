Attribute VB_Name = "DistribFlow"
' ============================================================
'  DistribFlow — Módulo VBA para Excel
'  Cole em: Desenvolvedor > Visual Basic > Inserir Módulo
'
'  CONFIGURAÇÃO OBRIGATÓRIA (linha 20):
'  Altere BASE_URL para o endereço do seu servidor.
' ============================================================

' ─── CONFIGURAÇÃO ────────────────────────────────────────────────────────────

Private Const BASE_URL As String = "http://localhost:3001/api"
Private Const TOKEN_CELL As String = "Config!B2"   ' Célula onde fica o token JWT
Private Const SHEET_PEDIDOS As String = "Pedidos"
Private Const SHEET_ESTOQUE As String = "Estoque"
Private Const SHEET_CONSOLIDADO As String = "Consolidado"
Private Const SHEET_CONFIG As String = "Config"

' ═══════════════════════════════════════════════════════════════════════════════
' PONTO DE ENTRADA PRINCIPAL — chame este sub pelo botão no Excel
' ═══════════════════════════════════════════════════════════════════════════════

Sub AtualizarSistemaCompleto()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim inicio As Double
    inicio = Timer

    Call MostrarStatus("Conectando à API...")

    If Not ValidarToken() Then
        MsgBox "Token JWT não encontrado ou expirado." & vbCrLf & _
               "Configure o token na aba 'Config' célula B2.", vbExclamation, "DistribFlow"
        GoTo Finalizar
    End If

    Call MostrarStatus("Importando pedidos aprovados...")
    Call ImportarPedidos("approved")

    Call MostrarStatus("Atualizando estoque...")
    Call ImportarEstoque

    Call MostrarStatus("Consolidando por produto...")
    Call ConsolidarEstoque

    Call MostrarStatus("Formatando planilhas...")
    Call FormatarTodasPlanilhas

    Dim tempo As String
    tempo = Format(Timer - inicio, "0.0")
    Call MostrarStatus("Concluído em " & tempo & "s")

    MsgBox "✅ Sistema atualizado com sucesso!" & vbCrLf & _
           "Tempo: " & tempo & " segundos", vbInformation, "DistribFlow"

Finalizar:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
End Sub

' ═══════════════════════════════════════════════════════════════════════════════
' IMPORTAR PEDIDOS DA API
' ═══════════════════════════════════════════════════════════════════════════════

Sub ImportarPedidos(Optional statusFiltro As String = "approved")
    Dim token As String
    token = ObterToken()

    ' Montar URL com filtros
    Dim de As String, ate As String
    de = Format(Date - 30, "yyyy-mm-dd")   ' últimos 30 dias por padrão
    ate = Format(Date, "yyyy-mm-dd")

    ' Verificar se há datas customizadas na aba Config
    On Error Resume Next
    Dim deCfg As String, ateCfg As String
    deCfg = ThisWorkbook.Sheets(SHEET_CONFIG).Range("B4").Value
    ateCfg = ThisWorkbook.Sheets(SHEET_CONFIG).Range("B5").Value
    If deCfg <> "" Then de = Format(CDate(deCfg), "yyyy-mm-dd")
    If ateCfg <> "" Then ate = Format(CDate(ateCfg), "yyyy-mm-dd")
    On Error GoTo 0

    Dim url As String
    url = BASE_URL & "/powerquery?token=" & token & _
          "&status=" & statusFiltro & _
          "&de=" & de & "&ate=" & ate

    ' Fazer requisição HTTP
    Dim json As String
    json = FazerGetRequest(url)

    If json = "" Or Left(json, 1) <> "[" Then
        MsgBox "Erro ao buscar pedidos. Verifique a conexão com o servidor.", vbCritical, "DistribFlow"
        Exit Sub
    End If

    ' Parsear e escrever na planilha
    Dim ws As Worksheet
    Set ws = ObterOuCriarAba(SHEET_PEDIDOS)

    ws.Cells.Clear

    ' Cabeçalho
    Dim cabecalho As Variant
    cabecalho = Array("Pedido #", "Filial", "Data", "Status", "Produto", _
                      "Código", "Quantidade", "Unidade", "Observações")

    Dim col As Integer
    For col = 0 To UBound(cabecalho)
        ws.Cells(1, col + 1).Value = cabecalho(col)
    Next col

    ' Parsear JSON simples (array de objetos)
    Dim linhas() As String
    linhas = ParseJsonArray(json)

    Dim linha As Integer
    linha = 2
    Dim i As Integer
    For i = 0 To UBound(linhas)
        If linhas(i) <> "" Then
            Dim obj As String
            obj = linhas(i)
            ws.Cells(linha, 1).Value = ExtrairValor(obj, "pedido_id")
            ws.Cells(linha, 2).Value = ExtrairValor(obj, "filial")
            ws.Cells(linha, 3).Value = ExtrairValor(obj, "data")
            ws.Cells(linha, 4).Value = TraduzirStatus(ExtrairValor(obj, "status"))
            ws.Cells(linha, 5).Value = ExtrairValor(obj, "produto")
            ws.Cells(linha, 6).Value = ExtrairValor(obj, "codigo")
            ws.Cells(linha, 7).Value = CDbl(ExtrairValor(obj, "quantidade"))
            ws.Cells(linha, 8).Value = ExtrairValor(obj, "unidade")
            ws.Cells(linha, 9).Value = ExtrairValor(obj, "obs")
            linha = linha + 1
        End If
    Next i

    ' Registrar última atualização
    ThisWorkbook.Sheets(SHEET_CONFIG).Range("B8").Value = "Pedidos: " & Now()

    Debug.Print "✅ " & (linha - 2) & " linhas de pedidos importadas."
End Sub

' ═══════════════════════════════════════════════════════════════════════════════
' IMPORTAR SALDO DE ESTOQUE
' ═══════════════════════════════════════════════════════════════════════════════

Sub ImportarEstoque()
    Dim token As String
    token = ObterToken()

    Dim url As String
    url = BASE_URL & "/produtos?token=" & token

    Dim json As String
    json = FazerGetRequest(BASE_URL & "/produtos", token)

    If json = "" Then Exit Sub

    Dim ws As Worksheet
    Set ws = ObterOuCriarAba(SHEET_ESTOQUE)
    ws.Cells.Clear

    Dim cab As Variant
    cab = Array("Código", "Produto", "Unidade", "Estoque Atual", "Estoque Mínimo", "Situação")

    Dim col As Integer
    For col = 0 To UBound(cab)
        ws.Cells(1, col + 1).Value = cab(col)
    Next col

    Dim linhas() As String
    linhas = ParseJsonArray(json)

    Dim linha As Integer
    linha = 2
    Dim i As Integer
    For i = 0 To UBound(linhas)
        If linhas(i) <> "" Then
            Dim obj As String
            obj = linhas(i)
            Dim estoqueAtual As Long
            Dim estoqueMin As Long
            estoqueAtual = CLng(ExtrairValor(obj, "estoque_atual"))
            estoqueMin = CLng(ExtrairValor(obj, "estoque_minimo"))

            ws.Cells(linha, 1).Value = ExtrairValor(obj, "codigo")
            ws.Cells(linha, 2).Value = ExtrairValor(obj, "nome")
            ws.Cells(linha, 3).Value = ExtrairValor(obj, "unidade")
            ws.Cells(linha, 4).Value = estoqueAtual
            ws.Cells(linha, 5).Value = estoqueMin
            ws.Cells(linha, 6).Value = IIf(estoqueAtual <= estoqueMin, "⚠ ALERTA", "✓ OK")

            ' Colorir alerta
            If estoqueAtual <= estoqueMin Then
                ws.Rows(linha).Interior.Color = RGB(252, 235, 235)
                ws.Cells(linha, 6).Font.Color = RGB(163, 45, 45)
            End If

            linha = linha + 1
        End If
    Next i

    ThisWorkbook.Sheets(SHEET_CONFIG).Range("B9").Value = "Estoque: " & Now()
End Sub

' ═══════════════════════════════════════════════════════════════════════════════
' CONSOLIDAR ESTOQUE POR PRODUTO (PIVÔ)
' ═══════════════════════════════════════════════════════════════════════════════

Sub ConsolidarEstoque()
    Dim wsPed As Worksheet
    Dim wsCons As Worksheet

    On Error Resume Next
    Set wsPed = ThisWorkbook.Sheets(SHEET_PEDIDOS)
    On Error GoTo 0

    If wsPed Is Nothing Then Exit Sub

    Set wsCons = ObterOuCriarAba(SHEET_CONSOLIDADO)
    wsCons.Cells.Clear

    ' Cabeçalho
    Dim cab As Variant
    cab = Array("Código", "Produto", "Unidade", "Total Solicitado", "Estoque Atual", "Saldo Estimado")
    Dim col As Integer
    For col = 0 To UBound(cab)
        wsCons.Cells(1, col + 1).Value = cab(col)
    Next col

    ' Agregar da aba Pedidos
    Dim ultimaLinha As Long
    ultimaLinha = wsPed.Cells(Rows.Count, 1).End(xlUp).Row

    ' Dicionário em memória: codigo -> (produto, unidade, total)
    Dim codigos() As String
    Dim nomes() As String
    Dim unidades() As String
    Dim totais() As Long
    Dim n As Integer
    n = 0

    ReDim codigos(0)
    ReDim nomes(0)
    ReDim unidades(0)
    ReDim totais(0)

    Dim r As Long
    For r = 2 To ultimaLinha
        Dim codigo As String
        Dim prodNome As String
        Dim unidade As String
        Dim qty As Long

        codigo = CStr(wsPed.Cells(r, 6).Value)   ' Coluna Código
        prodNome = CStr(wsPed.Cells(r, 5).Value)
        unidade = CStr(wsPed.Cells(r, 8).Value)
        qty = CLng(wsPed.Cells(r, 7).Value)

        If codigo = "" Then GoTo ProxLinha

        ' Verificar se já existe
        Dim encontrado As Boolean
        encontrado = False
        Dim k As Integer
        For k = 0 To n - 1
            If codigos(k) = codigo Then
                totais(k) = totais(k) + qty
                encontrado = True
                Exit For
            End If
        Next k

        If Not encontrado Then
            ReDim Preserve codigos(n)
            ReDim Preserve nomes(n)
            ReDim Preserve unidades(n)
            ReDim Preserve totais(n)
            codigos(n) = codigo
            nomes(n) = prodNome
            unidades(n) = unidade
            totais(n) = qty
            n = n + 1
        End If

ProxLinha:
    Next r

    ' Escrever consolidado
    Dim wsEst As Worksheet
    On Error Resume Next
    Set wsEst = ThisWorkbook.Sheets(SHEET_ESTOQUE)
    On Error GoTo 0

    Dim linhaOut As Integer
    linhaOut = 2
    For k = 0 To n - 1
        wsCons.Cells(linhaOut, 1).Value = codigos(k)
        wsCons.Cells(linhaOut, 2).Value = nomes(k)
        wsCons.Cells(linhaOut, 3).Value = unidades(k)
        wsCons.Cells(linhaOut, 4).Value = totais(k)

        ' Buscar estoque atual da aba Estoque
        Dim estoqueAtual As Long
        estoqueAtual = 0
        If Not wsEst Is Nothing Then
            Dim ultEst As Long
            ultEst = wsEst.Cells(Rows.Count, 1).End(xlUp).Row
            Dim e As Long
            For e = 2 To ultEst
                If CStr(wsEst.Cells(e, 1).Value) = codigos(k) Then
                    estoqueAtual = CLng(wsEst.Cells(e, 4).Value)
                    Exit For
                End If
            Next e
        End If

        wsCons.Cells(linhaOut, 5).Value = estoqueAtual
        Dim saldo As Long
        saldo = estoqueAtual - totais(k)
        wsCons.Cells(linhaOut, 6).Value = saldo

        ' Colorir saldo negativo
        If saldo < 0 Then
            wsCons.Cells(linhaOut, 6).Font.Color = RGB(163, 45, 45)
            wsCons.Cells(linhaOut, 6).Font.Bold = True
        End If

        linhaOut = linhaOut + 1
    Next k

    ThisWorkbook.Sheets(SHEET_CONFIG).Range("B10").Value = "Consolidado: " & Now()
End Sub

' ═══════════════════════════════════════════════════════════════════════════════
' FORMATAÇÃO VISUAL
' ═══════════════════════════════════════════════════════════════════════════════

Sub FormatarTodasPlanilhas()
    Call FormatarAba(SHEET_PEDIDOS, RGB(24, 95, 165))
    Call FormatarAba(SHEET_ESTOQUE, RGB(15, 110, 86))
    Call FormatarAba(SHEET_CONSOLIDADO, RGB(133, 79, 11))
End Sub

Sub FormatarAba(nomeAba As String, corCabecalho As Long)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(nomeAba)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub

    Dim ultima As Long
    ultima = ws.Cells(1, 1).End(xlToRight).Column

    ' Cabeçalho
    With ws.Rows(1)
        .Interior.Color = corCabecalho
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .RowHeight = 24
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ' Auto ajustar colunas
    ws.Columns.AutoFit

    ' Bordas leves
    Dim ultLinha As Long
    ultLinha = ws.Cells(Rows.Count, 1).End(xlUp).Row
    If ultLinha > 1 Then
        With ws.Range(ws.Cells(1, 1), ws.Cells(ultLinha, ultima)).Borders
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(200, 200, 200)
        End With
    End If

    ' Linhas alternadas
    Dim r As Long
    For r = 2 To ultLinha
        If r Mod 2 = 0 Then
            ws.Rows(r).Interior.Color = RGB(245, 248, 255)
        End If
    Next r

    ' Congelar cabeçalho
    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
End Sub

' ═══════════════════════════════════════════════════════════════════════════════
' CONFIGURAR ABA CONFIG (executar uma vez)
' ═══════════════════════════════════════════════════════════════════════════════

Sub ConfigurarAbas()
    ' Criar aba Config se não existir
    Dim wsConfig As Worksheet
    On Error Resume Next
    Set wsConfig = ThisWorkbook.Sheets(SHEET_CONFIG)
    On Error GoTo 0

    If wsConfig Is Nothing Then
        Set wsConfig = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsConfig.Name = SHEET_CONFIG
    End If

    wsConfig.Cells.Clear

    With wsConfig
        .Range("A1").Value = "DistribFlow — Configurações"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14
        .Range("A1").Font.Color = RGB(24, 95, 165)

        .Range("A2").Value = "Token JWT:"
        .Range("B2").Value = "COLE_SEU_TOKEN_AQUI"
        .Range("B2").Interior.Color = RGB(255, 255, 200)

        .Range("A3").Value = "URL do servidor:"
        .Range("B3").Value = BASE_URL

        .Range("A4").Value = "Data início (filtro):"
        .Range("B4").Value = Format(Date - 30, "dd/mm/yyyy")

        .Range("A5").Value = "Data fim (filtro):"
        .Range("B5").Value = Format(Date, "dd/mm/yyyy")

        .Range("A7").Value = "--- Última atualização ---"
        .Range("A7").Font.Bold = True

        .Range("A8").Value = "Pedidos:"
        .Range("A9").Value = "Estoque:"
        .Range("A10").Value = "Consolidado:"

        .Columns("A:B").AutoFit
    End With

    ' Criar abas de dados
    Call ObterOuCriarAba(SHEET_PEDIDOS)
    Call ObterOuCriarAba(SHEET_ESTOQUE)
    Call ObterOuCriarAba(SHEET_CONSOLIDADO)

    ' Criar botão de atualização na Config
    wsConfig.Activate
    Dim btn As Button
    Set btn = wsConfig.Buttons.Add(200, 20, 160, 30)
    btn.Caption = "▶ Atualizar Sistema"
    btn.OnAction = "AtualizarSistemaCompleto"
    btn.Font.Size = 11

    MsgBox "✅ Planilha configurada!" & vbCrLf & _
           "Cole seu Token JWT na célula B2 da aba Config.", vbInformation, "DistribFlow"
End Sub

' ═══════════════════════════════════════════════════════════════════════════════
' FUNÇÕES AUXILIARES
' ═══════════════════════════════════════════════════════════════════════════════

Function FazerGetRequest(url As String, Optional token As String = "") As String
    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")

    On Error GoTo ErrHttp
    http.Open "GET", url, False
    If token <> "" Then
        http.setRequestHeader "Authorization", "Bearer " & token
    End If
    http.setRequestHeader "Content-Type", "application/json"
    http.setRequestHeader "User-Agent", "DistribFlow-Excel-VBA/1.0"
    http.Send

    If http.Status = 200 Then
        FazerGetRequest = http.responseText
    Else
        Debug.Print "❌ HTTP " & http.Status & " — " & url
        FazerGetRequest = ""
    End If
    Exit Function

ErrHttp:
    Debug.Print "❌ Erro HTTP: " & Err.Description
    FazerGetRequest = ""
End Function

Function ObterToken() As String
    On Error Resume Next
    ObterToken = CStr(ThisWorkbook.Sheets(SHEET_CONFIG).Range("B2").Value)
    On Error GoTo 0
    If ObterToken = "COLE_SEU_TOKEN_AQUI" Then ObterToken = ""
End Function

Function ValidarToken() As Boolean
    Dim t As String
    t = ObterToken()
    ValidarToken = (Len(t) > 20 And InStr(t, ".") > 0)
End Function

Function ObterOuCriarAba(nome As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(nome)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = nome
    End If
    Set ObterOuCriarAba = ws
End Function

Sub MostrarStatus(msg As String)
    Application.StatusBar = "DistribFlow: " & msg
    DoEvents
End Sub

Function TraduzirStatus(s As String) As String
    Select Case s
        Case "pending":  TraduzirStatus = "Pendente"
        Case "approved": TraduzirStatus = "Aprovado"
        Case "rejected": TraduzirStatus = "Rejeitado"
        Case Else:       TraduzirStatus = s
    End Select
End Function

' Parser JSON simples (sem biblioteca externa)
Function ParseJsonArray(json As String) As String()
    ' Remove colchetes externos e divide objetos
    json = Trim(json)
    If Left(json, 1) = "[" Then json = Mid(json, 2)
    If Right(json, 1) = "]" Then json = Left(json, Len(json) - 1)

    ' Dividir por },{
    Dim resultado() As String
    Dim temp As String
    temp = json
    temp = Replace(temp, "},{", "}|{")
    resultado = Split(temp, "|")
    ParseJsonArray = resultado
End Function

Function ExtrairValor(obj As String, chave As String) As String
    ' Extrai valor de um objeto JSON simples
    Dim padrao As String
    padrao = """" & chave & """"

    Dim pos As Long
    pos = InStr(obj, padrao)
    If pos = 0 Then
        ExtrairValor = ""
        Exit Function
    End If

    pos = pos + Len(padrao) + 1  ' pular ":"
    ' pular espaços e ":"
    Do While Mid(obj, pos, 1) = " " Or Mid(obj, pos, 1) = ":"
        pos = pos + 1
    Loop

    Dim valStart As Long
    valStart = pos

    If Mid(obj, pos, 1) = """" Then
        ' String
        valStart = pos + 1
        Dim valEnd As Long
        valEnd = InStr(valStart, obj, """")
        ExtrairValor = Mid(obj, valStart, valEnd - valStart)
    ElseIf Mid(obj, pos, 1) = "n" Then
        ' null
        ExtrairValor = ""
    Else
        ' Número ou boolean
        Dim fim As Long
        fim = pos
        Do While fim <= Len(obj)
            Dim c As String
            c = Mid(obj, fim, 1)
            If c = "," Or c = "}" Or c = "]" Then Exit Do
            fim = fim + 1
        Loop
        ExtrairValor = Trim(Mid(obj, pos, fim - pos))
    End If
End Function
