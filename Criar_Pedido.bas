Attribute VB_Name = "Criar_Pedido"
Option Explicit
'=========================
' Helpers (SAP safe find)
'=========================
Private Function TryFind(ByVal Session As Object, ByVal ID As String, Optional ByRef o As Object) As Boolean
    On Error Resume Next
    Set o = Session.findById(ID)
    TryFind = (Err.Number = 0 And Not o Is Nothing)
    Err.Clear
    On Error GoTo 0
End Function
'Detecta se a tela está em SAPLMEGUI:0016 ou SAPLMEGUI:0013 (uma vez por pedido)
Private Function DetectGuiBlock(ByVal Session As Object) As String
    Dim o As Object
    
    'âncora 1: campo Cent.forn (SUPERFIELD)
    If TryFind(Session, "wnd[0]/usr/subSUB0:SAPLMEGUI:0016/subSUB0:SAPLMEGUI:0030/subSUB1:SAPLMEGUI:1105/ctxtMEPO_TOPLINE-SUPERFIELD", o) Then
        DetectGuiBlock = "0016": Exit Function
    End If
    If TryFind(Session, "wnd[0]/usr/subSUB0:SAPLMEGUI:0013/subSUB0:SAPLMEGUI:0030/subSUB1:SAPLMEGUI:1105/ctxtMEPO_TOPLINE-SUPERFIELD", o) Then
        DetectGuiBlock = "0013": Exit Function
    End If
    
    'âncora 2: combo BSART (fallback)
    If TryFind(Session, "wnd[0]/usr/subSUB0:SAPLMEGUI:0016/subSUB0:SAPLMEGUI:0030/subSUB1:SAPLMEGUI:1105/cmbMEPO_TOPLINE-BSART", o) Then
        DetectGuiBlock = "0016": Exit Function
    End If
    If TryFind(Session, "wnd[0]/usr/subSUB0:SAPLMEGUI:0013/subSUB0:SAPLMEGUI:0030/subSUB1:SAPLMEGUI:1105/cmbMEPO_TOPLINE-BSART", o) Then
        DetectGuiBlock = "0013": Exit Function
    End If
    
    DetectGuiBlock = ""
End Function

'=========================
' Limpeza de textos (remove aspas)
'=========================
Private Function LimpaTexto(ByVal v As Variant) As String
    Dim s As String
    s = CStr(v)
    s = Replace(s, """", "")        ' remove aspas duplas
    s = Trim(s)        ' remove espaços extras
    LimpaTexto = s
End Function

'=========================
' Clipboard sem MSForms (evita erro 429)
'=========================
Private Function GetTempClipSheet(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets("TMP_CLIP")
    On Error GoTo 0
    
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = "TMP_CLIP"
        'ws.Visible = xlSheetVeryHidden
    End If
    
    Set GetTempClipSheet = ws
End Function

Private Sub ClipboardSetText(ByVal s As String)
    Dim html As Object
    Set html = CreateObject("htmlfile")
    html.parentWindow.clipboardData.setData "text", s
End Sub
'=========================
' Foco SAP + Ctrl+V
'=========================
Private Sub ActivateSapWindow(ByVal Session As Object)
    Dim WshShell As Object
    Dim title As String
    Dim i As Long
    
    title = Session.findById("wnd[0]").Text
    Set WshShell = CreateObject("WScript.Shell")
    
    For i = 1 To 6
        If WshShell.AppActivate(title) Then Exit For
        DoEvents
        Application.Wait Now + TimeValue("0:00:01")
    Next i
End Sub

Private Sub PasteToSapCell(ByVal Session As Object, ByVal cellId As String, ByVal clipText As String)
    Dim o As Object
    
    If Len(clipText) = 0 Then Exit Sub
    
    'coloca no clipboard (via Excel.Copy)
    ClipboardSetText clipText
    
    'foca a célula no SAP
    Set o = Session.findById(cellId)
    o.SetFocus
    
    'garante SAP em foco e cola
    ActivateSapWindow Session
    CreateObject("WScript.Shell").SendKeys "^v", True
    
    'pequeno delay
    DoEvents
    Application.Wait Now + TimeValue("0:00:01")
End Sub
Function ColunaPorCabecalho(ws As Worksheet, linhaCab As Long, NomeCabecalho As String) As Long
Dim c As Range
    
For Each c In ws.Rows(linhaCab).Cells
    If Trim(CStr(c.Value)) = NomeCabecalho Then
        ColunaPorCabecalho = c.Column
        Exit Function
    End If
Next c

MsgBox "Cabeçalho não encontrado: " & NomeCabecalho, vbCritical
End
End Function
Function LinhaCabecalho(ws As Worksheet, NomeCabecalho As String) As Long
    Dim r As Range
    
    For Each r In ws.UsedRange.Rows
        If Application.CountIf(r, NomeCabecalho) > 0 Then
            LinhaCabecalho = r.Row
            Exit Function
        End If
    Next r
    
    MsgBox "Cabeçalho não encontrado: " & NomeCabecalho, vbCritical
    End
End Function

Sub Criar_Pedido()
    
    'SAP objects
    Dim SapGuiAuto As Object, SAPGuiApp As Object, Connection As Object, Session As Object
    
    'Excel
    Dim ws As Worksheet
    Dim linha As Long, ultimaLinha As Long, linhaCab As Long
    Dim colOrigem As Long, colDestino As Long, colMaterial As Long, colTipo As Long
    Dim colDeposito As Long, colQtd As Long, colData As Long, colTexto As Long, colPedido As Long
    Dim Qtd As Long
    
    'Campos
    Dim origem As String, TextoPedido As String, tipoCarga As String, Tipo As String
    Dim Material As String, destino As String, Deposito As String
    Dim QtdMaterial As Variant
    Dim DataPedido As Variant, DataFinal As Date
    
    'Pedido
    Dim sMsg As String, numPedido As String
    
    'Detect GUI block (0016/0013)
    Dim gui As String
    
    'Controle primeira linha visível
    Dim firstDataRow As Long
    Dim firstDataSet As Boolean
    
    'Buffers pra colar (uma “lista” por coluna)
    Dim bufMat As String, bufQtd As String, bufDat As String, bufDst As String, bufDep As String
    
    'Variaveis para da check nos materiais e salvar o pedido
    Dim UserArea    As Object
    Dim SubArea     As Object
    Dim SubName     As String
    Dim CodSAP      As String
    Dim CodSAP2     As Long
    Dim i           As Long
    Dim linhaItem   As Long
    
    'Salvar/checkbo e copiar status bar
    Dim obj As Object
    Dim ok As Boolean
    Dim chkId As String, chkId2 As String
    ok = False
    
    'detectar código do clique na aba fornecimento
    Dim CodSAP3 As String
    Dim minCod3 As Long, codAtual3 As Long
    minCod3 = 99999
    
    'Definindo a planilha
    Set ws = ThisWorkbook.Sheets("CONTROLE DE CARGAS")
    
    'Conectar com SAP
    Set SapGuiAuto = GetObject("SAPGUI")
    Set SAPGuiApp = SapGuiAuto.GetScriptingEngine
    Set Connection = SAPGuiApp.Children(0)
    Set Session = Connection.Children(0)
    
    ' Localiza a linha do cabeçalho
    linhaCab = LinhaCabecalho(ws, "Origem")
    
    ' Localiza colunas pelos cabeçalhos
    colOrigem = ColunaPorCabecalho(ws, linhaCab, "Origem")
    colDestino = ColunaPorCabecalho(ws, linhaCab, "Destino")
    colMaterial = ColunaPorCabecalho(ws, linhaCab, "Material")
    colDeposito = ColunaPorCabecalho(ws, linhaCab, "Depósito")
    colQtd = ColunaPorCabecalho(ws, linhaCab, "Qtde")
    colData = ColunaPorCabecalho(ws, linhaCab, "Data Pedido Carga")
    colTexto = ColunaPorCabecalho(ws, linhaCab, "Texto a ser inserido no Ped. Tranf.")
    colTipo = ColunaPorCabecalho(ws, linhaCab, "Tipo de Carga")
    colPedido = ColunaPorCabecalho(ws, linhaCab, "Pedido")
    
    'Última linha
    ultimaLinha = ws.Cells(ws.Rows.Count, colOrigem).End(xlUp).Row
    
    'Primeira linha visível
    firstDataSet = False
    For linha = linhaCab + 1 To ultimaLinha
        If ws.Rows(linha).EntireRow.Hidden = False Then
            firstDataRow = linha
            firstDataSet = True
            Exit For
        End If
    Next linha
    
    If Not firstDataSet Then
        MsgBox "Nenhuma linha visível para processar.", vbExclamation
        Exit Sub
    End If
      
    'Cabeçalho/texto baseados na primeira linha visível (limpos, sem aspas)
    origem = LimpaTexto(ws.Cells(firstDataRow, colOrigem).Value)
    TextoPedido = LimpaTexto(ws.Cells(firstDataRow, colTexto).Value)
    tipoCarga = LimpaTexto(ws.Cells(firstDataRow, colTipo).Value)
    
    If origem = "" Then
        MsgBox "Origem vazia na primeira linha visível (" & firstDataRow & ")", vbExclamation
        Exit Sub
    End If
    'Teste para saber se é ZBU4 ou ZBU1
    If tipoCarga = "Devolução" Then
        Tipo = "ZBU4"
    Else
        Tipo = "ZBU1"
    End If
    
    'Abrir ME21N
    Session.findById("wnd[0]").maximize
    Session.findById("wnd[0]/tbar[0]/okcd").Text = "/NME21N"
    Session.findById("wnd[0]").sendVKey 0
    
    'Detecta 0016 ou 0013 uma vez
    gui = DetectGuiBlock(Session)
    If gui = "" Then
        MsgBox "Não consegui detectar SAPLMEGUI:0016 ou 0013", vbCritical
        Exit Sub
    End If
    
    'Cabeçalho (Cent.forn + Tipo)
    Session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:" & gui & "/subSUB0:SAPLMEGUI:0030/subSUB1:SAPLMEGUI:1105/ctxtMEPO_TOPLINE-SUPERFIELD").Text = origem
    Session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:" & gui & "/subSUB0:SAPLMEGUI:0030/subSUB1:SAPLMEGUI:1105/ctxtMEPO_TOPLINE-SUPERFIELD").SetFocus
    Session.findById("wnd[0]").sendVKey 0
    
    'informa o Tipo no cabeçalho
    With Session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:" & gui & "/subSUB0:SAPLMEGUI:0030/subSUB1:SAPLMEGUI:1105/cmbMEPO_TOPLINE-BSART")
        .Key = Tipo
    End With
    
    'Abrir campo de texto no cabeçalho / visão completa
    Session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:" & gui & "/subSUB1:SAPLMEVIEWS:1100/subSUB1:SAPLMEVIEWS:4000/btnDYN_4000-BUTTON").press
    
    'Aba Textos (mantive IDs 0013)
    Session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:0013/subSUB1:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1102/tabsHEADER_DETAIL/tabpTABHDT3").Select
    Session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:0013/subSUB1:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1102/tabsHEADER_DETAIL/tabpTABHDT3/ssubTABSTRIPCONTROL2SUB:SAPLMEGUI:1230/subTEXTS:SAPLMMTE:0100/cntlTEXT_TYPES_0100/shell").selectedNode = "F17"
    Session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:0013/subSUB1:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1102/tabsHEADER_DETAIL/tabpTABHDT3/ssubTABSTRIPCONTROL2SUB:SAPLMEGUI:1230/subTEXTS:SAPLMMTE:0100/subEDITOR:SAPLMMTE:0101/cntlTEXT_EDITOR_0101/shellcont/shell").Text = TextoPedido & vbCr
    
    'MONTA BUFFERS (todas as linhas visíveis) - já sem aspas
    bufMat = "": bufQtd = "": bufDat = "": bufDst = "": bufDep = ""
    
    For linha = linhaCab + 1 To ultimaLinha        ' laço de repetição para as linhas visiveis
        
        If ws.Rows(linha).EntireRow.Hidden = False Then
            
            Material = LimpaTexto(ws.Cells(linha, colMaterial).Value)
            QtdMaterial = ws.Cells(linha, colQtd).Value
            destino = LimpaTexto(ws.Cells(linha, colDestino).Value)
            Deposito = LimpaTexto(ws.Cells(linha, colDeposito).Value)
            DataPedido = ws.Cells(linha, colData).Value
            
            'teste para verificar se algum dos campos está incorreto, exceto o campo Data
            If Material = "" Or destino = "" Or Deposito = "" Or Not IsNumeric(QtdMaterial) Or CDbl(QtdMaterial) <= 0 Then
                MsgBox "Campos em branco/invalidos na linha " & linha, vbExclamation
                Exit Sub
            End If
            
            If IsDate(DataPedido) Then        'teste para verifica se a data está vazia
            DataFinal = CDate(DataPedido) + 90
        Else
            DataFinal = Date + 90
        End If
        'Buffer com os dados a serem informados no SAP
        bufMat = bufMat & Material & vbCrLf
        bufQtd = bufQtd & CStr(QtdMaterial) & vbCrLf
        bufDat = bufDat & Format(DataFinal, "dd.mm.yyyy") & vbCrLf
        bufDst = bufDst & destino & vbCrLf
        bufDep = bufDep & Deposito & vbCrLf
        
    End If
    
    Next linha
    
    'Remove CRLF(quebra de linha \\r ou \\n) final (evita linha extra)
    If Right$(bufMat, 2) = vbCrLf Then bufMat = Left$(bufMat, Len(bufMat) - 2)
    If Right$(bufQtd, 2) = vbCrLf Then bufQtd = Left$(bufQtd, Len(bufQtd) - 2)
    If Right$(bufDat, 2) = vbCrLf Then bufDat = Left$(bufDat, Len(bufDat) - 2)
    If Right$(bufDst, 2) = vbCrLf Then bufDst = Left$(bufDst, Len(bufDst) - 2)
    If Right$(bufDep, 2) = vbCrLf Then bufDep = Left$(bufDep, Len(bufDep) - 2)
    
    '=== COLA NO SAP (Ctrl+V) - uma coluna por vez, sempre na linha 0
    PasteToSapCell Session, "wnd[0]/usr/subSUB0:SAPLMEGUI:0013/subSUB2:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1211/tblSAPLMEGUITC_1211/ctxtMEPO1211-EMATN[4,0]", bufMat
    PasteToSapCell Session, "wnd[0]/usr/subSUB0:SAPLMEGUI:0013/subSUB2:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1211/tblSAPLMEGUITC_1211/txtMEPO1211-MENGE[6,0]", bufQtd
    PasteToSapCell Session, "wnd[0]/usr/subSUB0:SAPLMEGUI:0013/subSUB2:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1211/tblSAPLMEGUITC_1211/ctxtMEPO1211-EEIND[9,0]", bufDat
    PasteToSapCell Session, "wnd[0]/usr/subSUB0:SAPLMEGUI:0013/subSUB2:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1211/tblSAPLMEGUITC_1211/ctxtMEPO1211-NAME1[11,0]", bufDst
    PasteToSapCell Session, "wnd[0]/usr/subSUB0:SAPLMEGUI:0013/subSUB2:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1211/tblSAPLMEGUITC_1211/ctxtMEPO1211-LGOBE[12,0]", bufDep
    Session.findById("wnd[0]").sendVKey 0
    
    'Contar quantas linhas estão visiveis para o Do While abaixo
    Qtd = ws.Range(ws.Cells(linhaCab + 1, colOrigem), ws.Cells(ultimaLinha, colOrigem)).SpecialCells(xlCellTypeVisible).Count
    
    'Detecta o sub dinamico (0016/0013/0019...)
    Set UserArea = Session.findById("wnd[0]/usr")
    For i = 0 To UserArea.Children.Count - 1
        If InStr(UserArea.Children(CInt(i)).Name, "SAPLMEGUI:") Then
            SubName = UserArea.Children(CInt(i)).Name
        End If
    Next i

    Set SubArea = Session.findById("wnd[0]/usr/sub" & SubName)
    CodSAP = SubArea.Name
    CodSAP2 = CLng(Right(CodSAP, 4))
    

    
    
   'Checkbox + salvar
    Do While Qtd <> 0
    
    'Detecta o sub do SELECT da aba (menor código SAPLMEGUI)
    
    For i = 0 To UserArea.Children.Count - 1
        If InStr(UserArea.Children(CInt(i)).Name, "SAPLMEGUI:") Then
            codAtual3 = CLng(Right(UserArea.Children(CInt(i)).Name, 4))
            If codAtual3 < minCod3 Then
                minCod3 = codAtual3
            End If
        End If
    Next i

    CodSAP3 = Format(minCod3, "0000")
    
        Session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:" & CodSAP3 & "/subSUB3:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1301/subSUB2:SAPLMEGUI:1303/tabsITEM_DETAIL/tabpTABIDT6").Select
        Session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:00" & CodSAP2 & "/subSUB3:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1301/subSUB2:SAPLMEGUI:1303/tabsITEM_DETAIL/tabpTABIDT6/ssubTABSTRIPCONTROL1SUB:SAPLMEGUI:1313/chkMEPO1313-WABWE").Selected = True
        Session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:00" & CodSAP2 & "/subSUB3:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1301/subSUB2:SAPLMEGUI:1303/tabsITEM_DETAIL/tabpTABIDT6/ssubTABSTRIPCONTROL1SUB:SAPLMEGUI:1313/chkMEPO1313-WABWE").SetFocus
        Session.findById("wnd[0]").sendVKey 0
        Qtd = Qtd - 1
    Loop
        Session.findById("wnd[0]/tbar[0]/btn[11]").press
        Session.findById("wnd[1]/usr/btnSPOP-VAROPTION1").press

    'Obter o numero do pedido
    sMsg = Session.findById("wnd[0]/sbar").Text
    numPedido = Right$(sMsg, 10)

    'Grava o pedido em TODAS as linhas visíveis
    For linha = linhaCab + 1 To ultimaLinha
        If ws.Rows(linha).EntireRow.Hidden = False Then
            ws.Cells(linha, colPedido).Value = numPedido
        End If
    Next linha
    
    'Reordenamento de pedido
        ActiveSheet.ListObjects("Table1").Range.AutoFilter Field:=14
    ActiveSheet.ListObjects("Table1").Range.AutoFilter Field:=19
    ActiveWorkbook.Worksheets("CONTROLE DE CARGAS").ListObjects("Table1").Sort. _
        SortFields.Clear
    ActiveWorkbook.Worksheets("CONTROLE DE CARGAS").ListObjects("Table1").Sort. _
        SortFields.Add2 Key:=Range("Table1[[#All],[Pedido]]"), SortOn:= _
        xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
    With ActiveWorkbook.Worksheets("CONTROLE DE CARGAS").ListObjects("Table1").Sort
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With

    MsgBox "Pedido criado: " & numPedido, vbInformation

End Sub






