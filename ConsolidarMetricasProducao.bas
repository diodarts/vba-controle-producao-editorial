Attribute VB_Name = "ConsolidarMetricasProducao"
Option Explicit

' ==============================================================================
' Módulo: Consolidação de Métricas de Produção Editorial
' Autor: Diego Rodrigo Silva Viana
' Descrição: Percorre registros de entregas diárias, calcula total de páginas
'            diagramadas por analista e sinaliza demandas fora do prazo.
' ==============================================================================

Sub GerarResumoProducaoEditorial()
    Dim wsDados As Worksheet
    Dim wsResumo As Worksheet
    Dim ultimaLinha As Long
    Dim i As Long
    Dim totalPaginas As Long
    Dim totalAtrasos As Long
    Dim statusPrazo As String
    
    Set wsDados = ThisWorkbook.Sheets("Producao_Diaria")
    
    On Error Resume Next
    Set wsResumo = ThisWorkbook.Sheets("Resumo_Gerencial")
    On Error GoTo 0
    
    If wsResumo Is Nothing Then
        Set wsResumo = ThisWorkbook.Sheets.Add(After:=wsDados)
        wsResumo.Name = "Resumo_Gerencial"
    Else
        wsResumo.Cells.Clear
    End If
    
    ultimaLinha = wsDados.Cells(wsDados.Rows.Count, "A").End(xlUp).Row
    totalPaginas = 0
    totalAtrasos = 0
    
    ' Cabeçalho do relatório gerencial
    wsResumo.Range("A1").Value = "RELATÓRIO CONSOLIDADO DE PRODUÇÃO EDITORIAL"
    wsResumo.Range("A1").Font.Bold = True
    wsResumo.Range("A1").Font.Size = 12
    
    wsResumo.Range("A3:D3").Value = Array("Material / Projeto", "Responsável", "Páginas Entregues", "Status de Prazo")
    wsResumo.Range("A3:D3").Font.Bold = True
    
    For i = 2 To ultimaLinha
        Dim paginasItem As Long
        Dim dataPrevista As Date
        Dim dataEntrega As Date
        
        paginasItem = CLng(wsDados.Cells(i, 3).Value)
        dataPrevista = CDate(wsDados.Cells(i, 4).Value)
        dataEntrega = CDate(wsDados.Cells(i, 5).Value)
        
        totalPaginas = totalPaginas + paginasItem
        
        If dataEntrega > dataPrevista Then
            statusPrazo = "Entregue com Atraso"
            totalAtrasos = totalAtrasos + 1
        Else
            statusPrazo = "No Prazo"
        End If
        
        wsResumo.Cells(i + 2, 1).Value = wsDados.Cells(i, 1).Value
        wsResumo.Cells(i + 2, 2).Value = wsDados.Cells(i, 2).Value
        wsResumo.Cells(i + 2, 3).Value = paginasItem
        wsResumo.Cells(i + 2, 4).Value = statusPrazo
    Next i
    
    ' Totalizadores
    wsResumo.Cells(ultimaLinha + 4, 1).Value = "TOTAL GERAL DE PÁGINAS DIAGRAMADAS:"
    wsResumo.Cells(ultimaLinha + 4, 3).Value = totalPaginas
    wsResumo.Cells(ultimaLinha + 5, 1).Value = "TOTAL DE ENTREGAS FORA DO PRAZO:"
    wsResumo.Cells(ultimaLinha + 5, 3).Value = totalAtrasos
    wsResumo.Range("A" & (ultimaLinha + 4) & ":C" & (ultimaLinha + 5)).Font.Bold = True
    
    wsResumo.Columns("A:D").AutoFit
    MsgBox "Resumo gerencial atualizado com sucesso! Total: " & totalPaginas & " páginas.", vbInformation, "Controle Editorial"
End Sub
