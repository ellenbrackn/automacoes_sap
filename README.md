# automacoes_sap

## Nesse código roda a automação completa de um processor de abrir Nota de Desmobilização e Ordem Desmob no SAP ECC dentro do código IW21 e Nota P3

import re
import subprocess
import time
import openpyxl
from openpyxl.utils import column_index_from_string
import pyautogui
import pyperclip

# Segurança: jogar o mouse no canto superior esquerdo (0, 0) aborta na hora
pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.35

# ==============================================================================
# 1. CONFIGURAÇÃO DO EXCEL E CONTROLE DE EXECUÇÃO
# ==============================================================================
ARQUIVO_EXCEL = r"C:\Users\CS460583\Downloads\RG CR CASAS E COMÉRCIO - VALE.xlsx"
ABA = "Base Vale"

# True = faz 1 linha completa e para (validação)
# False = roda todas as linhas "Executada" sem Nota/Ordem em sequência
RODAR_APENAS_UMA = True

COL_LOGRADOURO = column_index_from_string("G")   # Logradouro (Coluna G)
COL_NUMERO = column_index_from_string("H")       # N° (Coluna H)
COL_NOTA = column_index_from_string("P")         # Nota Desmob (Coluna P)
COL_ORDEM = column_index_from_string("Q")        # Ordem Desmob (Coluna Q)
COL_RESERVA = column_index_from_string("R")      # Reserva (Coluna R)
COL_STATUS = column_index_from_string("Z")       # Status de Execução (Coluna Z)
COL_STATUS_SAP = column_index_from_string("AC")  # Código bruto da fórmula (Coluna AC)

CODIGOS_EXECUTADA = {
    "EPRO MEXE PCLI",
    "EPRO MEXE",
    "EPRO MEXE REGM PCLI",
    "EXEC MEXE PCLI",
    "EXEC",
    "EXEC MEXE",
    "EXEC MEXE REGM PCLI",
}

# ==============================================================================
# 2. COORDENADAS ATUALIZADAS (SAP MAXIMIZADO)
# ==============================================================================
PONTOS = {
    "tipo_nota_p3": (316, 311),
    "grp_plnj": (270, 668),
    "aba_itens": (644, 355),
    "parte_objeto": (266, 551),
    "aba_renovacao": (252, 426),
    "cod_acao": (281, 744),
    "btn_criar_ordem": (434, 306),
    "campo_endereco": (721, 230),
    "aba_dds_cabec": (91, 353),
    "tipo_atv_mnt": (862, 509),
    "aba_componentes": (421, 351),
    "item_0010_comp": (177, 471),
    "btn_dados_gerais": (100, 941),
    "campo_reserva": (318, 667),
    "aba_localiz": (1143, 355),
    "cen_localiz": (276, 470),
    "btn_liberar": (414, 152),
    "btn_gravar": (351, 155),
    "barra_status": (204, 1091),
    "popup_texto": (145, 290),
    "popup_fechar": (235, 195),
}


def colar(texto: str):
    pyperclip.copy(str(texto))
    pyautogui.hotkey("ctrl", "v")


def digitar_enter(texto: str, espera: float = 0.6):
    pyautogui.write(str(texto))
    pyautogui.press("enter")
    time.sleep(espera)


def formatar_numero(valor) -> str:
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    return str(valor).strip()


def linha_esta_executada(ws_valores, linha: int) -> bool:
    status_z = str(ws_valores.cell(linha, COL_STATUS).value or "").strip().lower()
    if status_z == "executada":
        return True

    codigo_ac = str(ws_valores.cell(linha, COL_STATUS_SAP).value or "").strip().upper()
    return codigo_ac in CODIGOS_EXECUTADA


def salvar_via_excel_com(caminho_excel: str, aba: str, linha: int, nota: str, ordem: str, reserva: str):
    """Grava direto pelo Excel do Windows (funciona mesmo com a planilha aberta ou após edição manual)."""
    ps_script = f"""
    $ErrorActionPreference = 'Stop'
    $caminho = '{caminho_excel.replace("'", "''")}'
    $excel = $null
    $abriuNovo = $false
    try {{
        $excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
    }} catch {{
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $abriuNovo = $true
    }}
    $wb = $null
    foreach ($item in $excel.Workbooks) {{
        if ($item.FullName -eq $caminho) {{
            $wb = $item
            break
        }}
    }}
    $abriuWb = $false
    if ($null -eq $wb) {{
        $wb = $excel.Workbooks.Open($caminho)
        $abriuWb = $true
    }}
    $ws = $wb.Worksheets.Item('{aba.replace("'", "''")}')
    $ws.Cells.Item({linha}, {COL_NOTA}).Value2 = '{nota}'
    $ws.Cells.Item({linha}, {COL_ORDEM}).Value2 = '{ordem}'
    $ws.Cells.Item({linha}, {COL_RESERVA}).Value2 = '{reserva}'
    $wb.Save()
    if ($abriuWb) {{ $wb.Close($false) }}
    if ($abriuNovo) {{ $excel.Quit() }}
    """
    subprocess.run(
        ["powershell", "-NoProfile", "-Command", ps_script],
        check=True,
        capture_output=True,
        text=True,
    )


def salvar_linha_excel(linha: int, nota: str, ordem: str, reserva: str):
    try:
        wb_salvar = openpyxl.load_workbook(ARQUIVO_EXCEL)
        ws_salvar = wb_salvar[ABA]
        ws_salvar.cell(linha, COL_NOTA).value = nota
        ws_salvar.cell(linha, COL_ORDEM).value = ordem
        ws_salvar.cell(linha, COL_RESERVA).value = reserva
        wb_salvar.save(ARQUIVO_EXCEL)
        wb_salvar.close()
    except Exception:
        salvar_via_excel_com(ARQUIVO_EXCEL, ABA, linha, nota, ordem, reserva)


def executar_sap(endereco: str) -> tuple[str, str, str]:
    # 1. Clica direto no campo Tipo de Nota (tela inicial da IW21) e cria Nota P3
    pyautogui.click(PONTOS["tipo_nota_p3"])
    time.sleep(0.3)
    pyautogui.hotkey("ctrl", "a")
    digitar_enter("P3", 2.0)

    # 2. Cabeçalho da Nota (002 -> CG02 -> CGP0204 -> CG02)
    colar("Projeto Renovação CR Nuvem")
    pyautogui.click(PONTOS["grp_plnj"])
    pyautogui.write("002")
    pyautogui.press("tab")
    pyautogui.write("CG02")
    pyautogui.press("tab")
    pyautogui.write("CGP0204")
    pyautogui.press("tab")
    digitar_enter("CG02", 0.8)

    # 3. Aba Itens
    pyautogui.click(PONTOS["aba_itens"])
    time.sleep(0.6)
    pyautogui.click(PONTOS["parte_objeto"])
    digitar_enter("GR22", 0.5)
    pyautogui.press("tab")
    colar("Projeto Renovação CR - Vale")

    # 4. Aba Renovação de Estação
    pyautogui.click(PONTOS["aba_renovacao"])
    time.sleep(0.6)
    pyautogui.click(PONTOS["cod_acao"])
    digitar_enter("PO05", 0.5)
    pyautogui.write("DESMOB")
    pyautogui.press("tab")
    pyautogui.press("tab")
    pyautogui.write("01.12.2026")
    pyautogui.press("tab")
    pyautogui.write("08:00")
    pyautogui.press("tab")
    pyautogui.write("31.12.2026")
    pyautogui.press("tab")
    digitar_enter("18:00", 0.6)

    # 5. Rola a tela principal de volta para o topo e clica na folhinha (Criar Ordem OSRC)
    pyautogui.moveTo(500, 250)
    pyautogui.scroll(1000)
    time.sleep(0.5)
    pyautogui.click(PONTOS["btn_criar_ordem"])
    time.sleep(1.0)
    pyautogui.write("OSRC")
    pyautogui.press("tab")
    digitar_enter("0313", 1.5)

    # 6. Substituir título pelo Endereço da planilha
    pyautogui.click(PONTOS["campo_endereco"])
    pyautogui.hotkey("ctrl", "a")
    pyautogui.press("backspace")
    colar(endereco)

    # 7. Dds Cabeç. -> TipoAtvMnt = Y11
    pyautogui.click(PONTOS["aba_dds_cabec"])
    time.sleep(0.6)
    pyautogui.click(PONTOS["tipo_atv_mnt"])
    digitar_enter("Y11", 0.5)

    # 8. Componentes (linha 0010): Componente -> Cen. (CG99) -> Qtd (-1) -> TI (L) -> Dep. (M920)
    pyautogui.click(PONTOS["aba_componentes"])
    time.sleep(0.6)
    pyautogui.click(PONTOS["item_0010_comp"])
    pyautogui.write("730001416")
    for _ in range(5):
        pyautogui.press("tab")
    pyautogui.hotkey("ctrl", "a")
    digitar_enter("CG99", 0.8)

    pyautogui.click(PONTOS["item_0010_comp"])
    pyautogui.press("tab")
    pyautogui.press("tab")
    pyautogui.write("-1")
    pyautogui.press("tab")
    pyautogui.write("L")
    pyautogui.press("tab")
    digitar_enter("M920", 1.2)

    # 9. Pop-up Código do Equipamento: abre cada dropdown com Alt+Down
    pyautogui.hotkey("alt", "down")
    time.sleep(0.3)
    for _ in range(3):
        pyautogui.press("down")
    pyautogui.press("enter")
    time.sleep(0.3)

    pyautogui.press("tab")
    pyautogui.hotkey("alt", "down")
    time.sleep(0.3)
    for _ in range(2):
        pyautogui.press("down")
    pyautogui.press("enter")
    time.sleep(0.3)

    pyautogui.press("enter")
    time.sleep(0.8)

    # 10. Dados gerais -> copia o número da Reserva e volta com F3
    pyautogui.click(PONTOS["btn_dados_gerais"])
    time.sleep(0.8)
    pyperclip.copy("")
    pyautogui.click(PONTOS["campo_reserva"])
    time.sleep(0.2)
    pyautogui.hotkey("ctrl", "a")
    pyautogui.hotkey("ctrl", "c")
    time.sleep(0.3)

    texto_reserva = pyperclip.paste().strip()
    numeros_reserva = re.findall(r"\d+", texto_reserva)
    reserva = numeros_reserva[0] if numeros_reserva else texto_reserva

    pyautogui.press("f3")
    time.sleep(0.8)

    # 11. Aba Localiz. (2 Tabs após 4990 para pular "Em Garantia")
    pyautogui.click(PONTOS["aba_localiz"])
    time.sleep(0.6)
    pyautogui.click(PONTOS["cen_localiz"])
    pyautogui.write("CG02")
    pyautogui.press("tab")
    pyautogui.write("4990")
    pyautogui.press("tab")
    pyautogui.press("tab")
    pyautogui.write("008")
    pyautogui.press("tab")
    digitar_enter("CGP0204", 0.6)

    # 12. Liberar e Gravar
    pyautogui.click(PONTOS["btn_liberar"])
    time.sleep(1.2)
    pyautogui.click(PONTOS["btn_gravar"])
    time.sleep(2.0)

    # 13. Duplo clique no rodapé abre a janelinha amarela -> clica dentro, copia tudo e fecha no X
    pyperclip.copy("")
    pyautogui.doubleClick(PONTOS["barra_status"])
    time.sleep(0.6)
    pyautogui.click(PONTOS["popup_texto"])
    time.sleep(0.2)
    pyautogui.hotkey("ctrl", "a")
    time.sleep(0.2)
    pyautogui.hotkey("ctrl", "c")
    time.sleep(0.3)

    mensagem = pyperclip.paste()
    pyautogui.click(PONTOS["popup_fechar"])
    time.sleep(0.4)

    match_ordem = re.search(r"Ordem\s+(\d+)", mensagem, re.IGNORECASE)
    match_nota = re.search(r"nota\s+(\d+)", mensagem, re.IGNORECASE)

    if not match_ordem or not match_nota:
        raise RuntimeError(f"Não foi possível ler Ordem e Nota da janela: '{mensagem}'")

    ordem_gerada = match_ordem.group(1)
    nota_gerada = match_nota.group(1)
    return nota_gerada, ordem_gerada, reserva


def main():
    wb_valores = openpyxl.load_workbook(ARQUIVO_EXCEL, read_only=True, data_only=True)
    ws_valores = wb_valores[ABA]

    pendentes = []
    for num_linha, linha_tupla in enumerate(ws_valores.iter_rows(min_row=3, values_only=True), start=3):
        nota_atual = str(linha_tupla[COL_NOTA - 1] or "").strip() if len(linha_tupla) >= COL_NOTA else ""
        ordem_atual = str(linha_tupla[COL_ORDEM - 1] or "").strip() if len(linha_tupla) >= COL_ORDEM else ""

        status_z = str(linha_tupla[COL_STATUS - 1] or "").strip().lower() if len(linha_tupla) >= COL_STATUS else ""
        codigo_ac = str(linha_tupla[COL_STATUS_SAP - 1] or "").strip().upper() if len(linha_tupla) >= COL_STATUS_SAP else ""
        executada = (status_z == "executada") or (codigo_ac in CODIGOS_EXECUTADA)

        if executada and not nota_atual and not ordem_atual:
            logradouro = str(linha_tupla[COL_LOGRADOURO - 1] or "").strip() if len(linha_tupla) >= COL_LOGRADOURO else ""
            numero = formatar_numero(linha_tupla[COL_NUMERO - 1] if len(linha_tupla) >= COL_NUMERO else None)
            endereco = f"{logradouro} {numero}".strip()
            pendentes.append((num_linha, endereco))
            if RODAR_APENAS_UMA:
                break

    wb_valores.close()

    if not pendentes:
        print("Nenhuma linha 'Executada' pendente encontrada!")
        return

    print("Deixe o SAP MAXIMIZADO na tela inicial da IW21. Iniciando em 4 segundos...")
    time.sleep(4)

    processadas = 0
    for linha, endereco in pendentes:
        print(f"[Linha {linha}] Processando: {endereco}")
        nota, ordem, reserva = executar_sap(endereco)
        print(f"[Linha {linha}] Capturado -> Nota: {nota} | Ordem: {ordem} | Reserva: {reserva}")

        salvar_linha_excel(linha, nota, ordem, reserva)
        processadas += 1
        print(f"[Linha {linha}] Salvo no Excel com sucesso!")

    print(f"Finalizado! Total de linhas processadas: {processadas}")


if __name__ == "__main__":
    main()
