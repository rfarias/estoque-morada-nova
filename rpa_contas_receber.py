# -*- coding: utf-8 -*-
"""
RPA - Lancamento de Contas a Receber no Fortes AG (Nuvem) a partir da Planilha1.

Uso (no terminal, dentro desta pasta):
    python rpa_contas_receber.py listar          -> so mostra o que seria lancado (nao mexe no Fortes)
    python rpa_contas_receber.py teste           -> lanca 1 pedido e PARA antes do Ok final (voce confere e aperta F9)
    python rpa_contas_receber.py teste 144       -> idem, para a linha 144 (ou um nº de pedido)
    python rpa_contas_receber.py gravar 144      -> aperta Ok (F9) no documento preenchido e apaga J da linha 144
    python rpa_contas_receber.py rodar           -> lanca todos os pedidos que ainda tem a coluna J preenchida
    python rpa_contas_receber.py retomar 8 1     -> termina o documento ja aberto da linha 8 (1 item ja lancado) e segue com os demais

Seguranca:
  - Leve o mouse para o CANTO SUPERIOR ESQUERDO da tela para abortar na hora.
  - Depois de gravar cada documento o robo APAGA a coluna J daquela linha (= lancado).
  - Antes do Ok final de cada documento e salvo um print em prints_rpa/.

Pre-requisitos na tela:
  - Excel aberto com a planilha SAIDA ... (aba Planilha1).
  - Fortes AG maximizado, na tela "Contas a Receber - Documentos" (lista, sem documento aberto).
"""
import datetime as dt
import os
import re
import sys
import time

import pyautogui
import pyperclip
import win32api
import win32com.client
import win32console
import win32con
import win32gui
import win32process

# ----------------------------------------------------------------- CONFIGURACAO
ESTABELECIMENTO = "9"
CENTRO_RESULTADOS = "003"
RECEITA = "4.03.001"
DIAS_VENCIMENTO = None      # None = mesmo dia do mes seguinte a emissao; ou um numero de dias (ex.: 30)
AGENTE_COBRADOR = "1"       # 0001 CICRAC
TIPO_DOCUMENTO = "6"        # 006 Nota Promissoria

# 29/12/2026: esperas encurtadas a pedido do usuario (antes 0.5 / 1.5 / 2.5; ~67 s por pedido).
# Se o Fortes comecar a se perder, volte a esses valores. A digitacao NAO foi acelerada.
PAUSA = 0.35                # pausa entre acoes (s) - aumente se o acesso remoto estiver lento
PAUSA_LOOKUP = 1.0          # espera apos digitar um codigo (cliente, item...) para o Fortes buscar
PAUSA_TELA = 1.5            # espera para abrir/salvar formularios

# Coordenadas (tela 1920x1080, Fortes maximizado) - tiradas dos prints
P = {
    # Botao Novo (F2) da lista (mesma posicao do Ok (F9) quando o documento esta aberto)
    "novo_documento": (1862, 132),
    # Cabecalho do documento
    # Fortes 5.83 (29/12/2026): entrou o campo "Código" antes do Estabelecimento
    # (era estabelecimento x=31, cliente x=297 no 5.80)
    "estabelecimento": (123, 178),
    "cliente": (389, 178),
    "centro": (55, 223),
    "receita": (313, 222),
    "emissao": (50, 265),
    "obs": (230, 463),
    "ok_documento": (1867, 132),
}
# Painel de baixo: a altura do cabecalho varia, entao o painel sobe/desce.
# As posicoes abaixo valem com as abas em y=500; o robo procura as abas na tela
# (imagem ref_abas.png, topo em y=493 nessa posicao) e soma a diferenca.
PAINEL_BASE = {
    # Abas de baixo
    "aba_itens": (89, 500),
    "aba_venc": (153, 500),
    # Botao Novo / Ok do painel de baixo (mesma posicao)
    "novo_baixo": (1767, 531),
    "ok_baixo": (1767, 531),
    # Formulario do item
    # Fortes 5.83 (29/12/2026): entrou a aba "Produto" e o formulario do item desceu 24 px
    "item_codigo": (55, 577),
    # Fortes 5.80 (dez/2026): o formulario do item desceu 48 px abaixo do codigo
    # (era STA/STB 705, CFOP 661, Unidade/Qtd/Valor 793 no 5.51)
    "item_sta": (32, 777),
    "item_stb": (244, 777),
    "item_cfop": (40, 733),
    "item_unidade": (38, 865),
    "item_qtd": (302, 865),
    "item_valor": (393, 865),
    # Formulario do vencimento
    "venc_data": (50, 553),
    "venc_valor": (135, 553),
    "venc_agente": (186, 594),
    "venc_tipo": (429, 594),
}
REGIAO_OK_BAIXO = None  # regiao do icone do botao Novo/Ok do painel de baixo

# Outras telas (ex.: 1366x768): os campos da esquerda ficam no mesmo lugar, os botoes da
# direita andam junto com a borda direita (DX) e o painel de baixo e achado pelas abas.
LARGURA, ALTURA = pyautogui.size()
DX = LARGURA - 1920
for _nome in ("novo_documento", "ok_documento"):
    P[_nome] = (P[_nome][0] + DX, P[_nome][1])
for _nome in ("novo_baixo", "ok_baixo"):
    PAINEL_BASE[_nome] = (PAINEL_BASE[_nome][0] + DX, PAINEL_BASE[_nome][1])
# Tela baixa: o formulario do item nao cabe (CFOP, STA, STB, Unidade, Quantidade e Valor
# ficam escondidos), entao esses campos sao preenchidos andando com Tab em vez de clicar.
# Para testar o modo teclado na tela grande: set RPA_TECLADO=1 antes de rodar.
MODO_TECLADO = ALTURA < 1000 or os.environ.get("RPA_TECLADO") == "1"

PASTA = os.path.dirname(os.path.abspath(__file__))
PASTA_PRINTS = os.path.join(PASTA, "prints_rpa")
REF_ABAS = os.path.join(PASTA, "ref_abas.png")
REF_ABAS_TOPO = 493
REF_MSG_STA = os.path.join(PASTA, "ref_msg_sta.png")      # texto: Campo "STA" em branco.
REF_MSG_CAMPO_ST = os.path.join(PASTA, "ref_msg_campo_st.png")  # texto: Campo "ST
VALORES_ST = {"item_sta": "0", "item_stb": "40"}  # o que digitar quando o Fortes reclama do campo em branco
REF_MSG_NAO_CADASTRADO = os.path.join(PASTA, "ref_msg_nao_cadastrado.png")  # texto: Não cadastrado.
CFOP_NAO_CADASTRADO = "6949"  # quando o Fortes diz 'Não cadastrado.' no CFOP -> Ok e digita este CFOP


def achar_imagem_tolerante(arquivo, regiao, tol_media=6, tol_max=60):
    """Procura a imagem na regiao da tela aceitando pequena variacao de cor (o acesso remoto
    as vezes muda as cores em ate ~30 niveis - 11/12/2026). Devolve o y (topo) na tela ou None."""
    import numpy as np
    from PIL import Image
    ref = np.asarray(Image.open(arquivo).convert("RGB"), dtype=np.int16)
    tela = np.asarray(pyautogui.screenshot(region=regiao).convert("RGB"), dtype=np.int16)
    h, w, _ = ref.shape
    H, W, _ = tela.shape
    if H < h or W < w:
        return None
    # pre-filtro: alguns pixels-ancora precisam bater (rapido, vetorizado)
    cand = np.ones((H - h + 1, W - w + 1), dtype=bool)
    for ay, ax in ((0, 0), (h // 2, w // 4), (h // 2, w // 2), (h - 1, w - 1), (h // 2, 3 * w // 4)):
        janela = tela[ay:ay + H - h + 1, ax:ax + W - w + 1]
        cand &= (np.abs(janela - ref[ay, ax]).max(axis=2) <= tol_max)
    melhor = None
    for y, x in np.argwhere(cand):
        diff = np.abs(tela[y:y + h, x:x + w] - ref)
        media = diff.mean()
        if media <= tol_media and diff.max() <= tol_max and (melhor is None or media < melhor[0]):
            melhor = (media, y)
    return None if melhor is None else regiao[1] + int(melhor[1])


def ajustar_painel():
    """Procura as abas do painel de baixo na tela e acerta as posicoes."""
    global REGIAO_OK_BAIXO
    regiao = (0, 300, 700, min(600, ALTURA - 300))
    topo = None
    for _ in range(3):  # o Fortes pode estar redesenhando: tenta de novo
        topo = achar_imagem_tolerante(REF_ABAS, regiao)
        if topo is not None:
            break
        esperar(0.5)
    if topo is None:
        raise TelaErrada("Nao encontrei as abas Itens / Venc. Diversos na tela.")
    dy = topo - REF_ABAS_TOPO
    for nome, (x, y) in PAINEL_BASE.items():
        P[nome] = (x, y + dy)
    REGIAO_OK_BAIXO = (1733 + DX, 525 + dy, 16, 14)
    acao(f"painel de baixo encontrado (deslocamento {dy:+d} px)")

pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.1


# ----------------------------------------------------------------- LEITURA DA PLANILHA
def num(txt):
    """'1.720,00' -> 1720.0"""
    return float(str(txt).strip().replace(".", "").replace(",", "."))


def br(valor, casas=2):
    s = f"{valor:,.{casas}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", "")


def normaliza(nome):
    import unicodedata
    nome = unicodedata.normalize("NFKD", nome.upper()).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", nome).strip()


# Codigos de item que valem mais que a coluna I da planilha (nome normalizado -> codigo).
# 24/11/2026: a macro punha SOJA = 4, mas 4 e CASCA DE SOJA; SOJA / FARELO DE SOJA e 3.
CODIGOS_FIXOS = {
    "SOJA": "3",
    "FARELO DE SOJA": "3",
    "CASCA DE SOJA": "4",
    "SUINO REPRODUCAO": "5213",  # 18/12/2026, informado pelo usuario
    # 21/12/2026: a planilha de 18/12 veio com "CRESCIMENTO" sem codigo; o usuario disse que e
    # SUINO CRESCIMENTO, que sempre entrou como 1798 nos lancamentos anteriores
    "CRESCIMENTO": "1798",
    "SUINO CRESCIMENTO": "1798",
}

# Grafias do BOVIGOLD (cadastro 594) que ja apareceram na planilha (18/12/2026: "BOVILGODE").
PALAVRAS_BOVIGOLD = {"BOVIGOLD", "BOVIGOLDE", "BOVILGODE", "BOVILGOLD", "BOVILGOLDE", "BOVIGODE"}


def codigo_fixo(nome):
    """Codigo fixo para o nome do produto (ja normalizado), ou None. Alem da tabela acima,
    reconhece por palavra, para aceitar as variacoes de escrita da planilha:
      - qualquer nome com POSTURA (POSTURA, FRANGO POSTURA, POSTURA GALINHA...) -> 5850 (25-26/11/2026)
      - CAPRINO/OVINO (ou OUVINO, singular ou plural) + ENGORDA -> 3956 (26/11/2026)
      - BOVIGOLD e erros de escrita (BOVIGOLDE, BOVILGODE...) -> 594 (18/12/2026)"""
    palavras = set(re.findall(r"[A-Z0-9]+", nome))
    if "POSTURA" in palavras:
        return "5850"
    if PALAVRAS_BOVIGOLD & palavras:
        return "594"
    if "ENGORDA" in palavras and any(p.startswith(("CAPRIN", "OVIN", "OUVIN")) for p in palavras):
        return "3956"
    return CODIGOS_FIXOS.get(nome)

RE_TITULO = re.compile(r"^SAIDA DE (.+?)\s*\(", re.I)
RE_CABEC = re.compile(r"^(.*?) - (\d+) - (\d{2}/\d{2}/\d{2,4}) - (.*)$")
RE_ITEM = re.compile(r"^([\d.,]+) (SACOS?|KG) DE (.+?) A R\$ ([\d.,]+)$", re.I)
# Produtos vendidos por KG: forca a unidade KG mesmo se a descricao disser SACOS.
PALAVRAS_KG = {"CAROCO", "OLEO", "KG"}


def eh_boleto(texto):
    return "BOLET" in normaliza(texto)


def abrir_planilha():
    xl = win32com.client.GetActiveObject("Excel.Application")
    for wb in xl.Workbooks:
        for ws in wb.Worksheets:
            if ws.Name.strip().lower() == "planilha1":
                return wb.Name, ws
    raise SystemExit("Nao encontrei nenhuma planilha aberta com a aba 'Planilha1'.")


def ler_pedidos():
    nome_wb, ws = abrir_planilha()
    ultima = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    dados = ws.Range(f"A1:J{ultima}").Value  # tupla de tuplas

    def txt(v):
        if v is None:
            return ""
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return str(v).strip()

    # 1) mapa produto -> codigo do item (linhas de titulo "SAIDA DE ...", codigo na coluna I)
    produtos = {}
    for linha in dados:
        m = RE_TITULO.match(txt(linha[0]))
        if m and txt(linha[8]):
            produtos[normaliza(m.group(1))] = txt(linha[8])
    # codigo_fixo() vale mais que a coluna I (planilhas antigas vinham com SOJA = 4)

    # 2) pedidos (coluna J)
    pedidos, problemas = [], []
    for i, linha in enumerate(dados, start=1):
        j = txt(linha[9])
        if not j:
            continue
        cod_cli = txt(linha[8])
        m = RE_CABEC.match(j)
        if not m:
            problemas.append((i, "?", "Nao consegui ler a coluna J: " + j))
            continue
        nome, pedido, data, resto = m.groups()
        if "CANC" in normaliza(nome):
            continue  # cancelado: ignora
        partes = [p.strip() for p in resto.split(" - ")]
        forma = partes[-1] if partes and not RE_ITEM.match(partes[-1]) else ""
        if eh_boleto(forma) or eh_boleto(txt(linha[7])):
            problemas.append((i, pedido, f"{nome.strip()}: pago com BOLETO - nao lancar"))
            continue
        itens, erro = [], None
        for p in partes:
            mi = RE_ITEM.match(p)
            if not mi:
                continue
            qtd, un, prod, preco = mi.groups()
            cod_item = codigo_fixo(normaliza(prod)) or produtos.get(normaliza(prod))
            if not cod_item:
                erro = f"Produto sem codigo na planilha: {prod}"
            itens.append({
                "codigo": cod_item,
                "produto": prod,
                "unidade": "KG" if un.upper() == "KG" or PALAVRAS_KG & set(normaliza(prod).split()) else "SC",
                "qtd": num(qtd),
                "preco": num(preco),
            })
        if not cod_cli:
            erro = "Sem codigo de cliente na coluna I"
        elif not itens:
            erro = "Nenhum item encontrado na coluna J"
        d, mth, a = data.split("/")
        emissao = dt.date(2000 + int(a) if len(a) == 2 else int(a), int(mth), int(d))
        ped = {
            "linha": i, "pedido": pedido, "cliente": cod_cli, "nome": nome.strip(),
            "emissao": emissao, "forma": forma, "itens": itens, "obs": j,
            "total": round(sum(it["qtd"] * it["preco"] for it in itens), 2),
        }
        if erro:
            problemas.append((i, pedido, f"{nome.strip()}: {erro}"))
        else:
            pedidos.append(ped)
    return nome_wb, ws, pedidos, problemas


def vencimento(emissao):
    if DIAS_VENCIMENTO is not None:
        return emissao + dt.timedelta(days=DIAS_VENCIMENTO)
    ano, mes = (emissao.year + 1, 1) if emissao.month == 12 else (emissao.year, emissao.month + 1)
    import calendar
    dia = min(emissao.day, calendar.monthrange(ano, mes)[1])
    return dt.date(ano, mes, dia)


def apagar_j(ws, linha):
    ws.Cells(linha, 10).ClearContents()


# ----------------------------------------------------------------- ACOES NO FORTES
FORTES_PID = None
FORTES_HWND = None  # janela principal do Fortes (pode estar sem titulo)


def ativar_fortes(parar_se_falhar=True):
    """Acha a janela do Fortes (de novo - depois de reconectar o acesso remoto ela muda),
    maximiza e traz para a frente. parar_se_falhar=False: devolve True/False em vez de sair."""
    alvo = []
    win32gui.EnumWindows(lambda h, _: alvo.append(h) if "Fortes AG" in win32gui.GetWindowText(h)
                         and win32gui.IsWindowVisible(h) else None, None)
    if not alvo:
        # as vezes o acesso remoto abre a janela do Fortes sem titulo (so " (Remoto)", 18/11):
        # vale a janela sem titulo do acesso remoto que ocupa quase a tela toda
        def sem_titulo_grande(h, _):
            if not win32gui.IsWindowVisible(h):
                return
            t = win32gui.GetWindowText(h)
            if "(Remoto)" not in t or t.replace("(Remoto)", "").strip():
                return
            l, tp, r, b = win32gui.GetWindowRect(h)
            if (r - l) >= LARGURA * 0.9 and (b - tp) >= ALTURA * 0.85:
                alvo.append(h)
        win32gui.EnumWindows(sem_titulo_grande, None)
    if not alvo:
        if not parar_se_falhar:
            return False
        raise SystemExit("Janela do Fortes AG nao encontrada. Abra o Fortes pelo acesso remoto.")
    h = alvo[0]
    global FORTES_PID, FORTES_HWND
    FORTES_HWND = h
    FORTES_PID = pid_da_janela(h)
    if win32gui.IsIconic(h):
        win32gui.ShowWindow(h, win32con.SW_RESTORE)
    win32gui.ShowWindow(h, win32con.SW_MAXIMIZE)
    # ATENCAO: nao apertar Alt aqui - no Fortes o Alt abre o menu principal.
    if not fortes_na_frente():
        try:
            win32gui.SetForegroundWindow(h)
        except Exception:
            pass
    time.sleep(1.5)
    if not fortes_na_frente():
        # minimiza a janela que esta na frente (ex.: terminal) e clica na barra de titulo do Fortes
        frente = win32gui.GetForegroundWindow()
        if frente and frente != h and pode_minimizar(frente):
            win32gui.ShowWindow(frente, win32con.SW_MINIMIZE)
            time.sleep(1.0)
        x, y = LARGURA // 2, 19  # barra de titulo "CARNEIRO IND E COM LTDA"
        if pid_da_janela(win32gui.WindowFromPoint((x, y))) == FORTES_PID:
            pyautogui.click(x, y)
            time.sleep(1.0)
    if not fortes_na_frente():
        if not parar_se_falhar:
            return False
        raise SystemExit("Nao consegui trazer o Fortes para a frente. Clique na janela do Fortes, "
                         "minimize o terminal e rode de novo.")
    return True


class Parada(Exception):
    pass


ESC_SEGURAR = 1.0  # segundos que o ESC precisa ficar apertado para parar o robo


def checar_parada():
    """ESC SEGURADO por ESC_SEGURAR segundos = parar o robo."""
    # so 0x8000 (tecla apertada AGORA): o bit 0x0001 ("apertou desde a ultima vez") tambem
    # acende com ESC vindo de outro programa / do acesso remoto e parava o robo a toa (17/11)
    # 27/11/2026: o acesso remoto ainda mandava ESC rapido sozinho e parava o robo no meio
    # do lote -> agora so para se o ESC continuar apertado por ESC_SEGURAR segundos.
    if not win32api.GetAsyncKeyState(win32con.VK_ESCAPE) & 0x8000:
        return
    fim = time.time() + ESC_SEGURAR
    while time.time() < fim:
        time.sleep(0.05)
        if not win32api.GetAsyncKeyState(win32con.VK_ESCAPE) & 0x8000:
            return  # soltou antes: ESC rapido/fantasma, ignora
    raise Parada("ESC segurado")


def esperar(seg):
    fim = time.time() + seg
    while time.time() < fim:
        checar_parada()
        time.sleep(0.05)


def pid_da_janela(h):
    return win32process.GetWindowThreadProcessId(h)[1]


def fortes_na_frente():
    h = win32gui.GetForegroundWindow()
    return h == FORTES_HWND or "Fortes AG" in win32gui.GetWindowText(h)


def janela_passageira(h):
    """Janelinha do Fortes sem titulo e pequena ou invisivel (dica/hint): pode ignorar.
    O menu principal tambem nao tem titulo, mas e grande -> NAO e passageira."""
    if not FORTES_PID or pid_da_janela(h) != FORTES_PID:
        return False
    if win32gui.GetWindowText(h).replace("(Remoto)", "").strip():
        return False  # tem titulo (ex.: 'Informação') -> e uma mensagem de verdade
    if not win32gui.IsWindowVisible(h):
        return True
    l, t, r, b = win32gui.GetWindowRect(h)
    return (r - l) * (b - t) < 600 * 300


# cmd/PowerShell, Windows Terminal e Git Bash (mintty - onde o Claude Code roda)
CLASSES_TERMINAL = ("ConsoleWindowClass", "CASCADIA_HOSTING_WINDOW_CLASS", "mintty")


def eh_terminal(h):
    """Janela do terminal (cmd, PowerShell ou Windows Terminal) onde o robo esta rodando."""
    try:
        if h == win32console.GetConsoleWindow():
            return True
        return win32gui.GetClassName(h) in CLASSES_TERMINAL
    except Exception:
        return False


INTERRUPCOES = []  # uma entrada (hora, janela) cada vez que outra janela pulou na frente do Fortes


# Mensagens do proprio Fortes que o robo sabe responder: essas NAO sao minimizadas.
TITULOS_DO_FORTES = ("Informação", "Confirmação", "Atenção")
# Partes do proprio Windows: so traz o Fortes de volta, NUNCA minimiza. Em 29/12/2026 o robo minimizou
# a TaskListThumbnailWnd (miniaturas da barra de tarefas) e ela ficou assim: clicar num programa com
# varias janelas na barra nao mostrava mais nada. CoreWindow = Pesquisar, menu Iniciar, notificacoes.
CLASSES_SEM_MINIMIZAR = ("Shell_TrayWnd", "Shell_SecondaryTrayWnd", "Progman", "WorkerW",
                         "TaskListThumbnailWnd", "TaskListOverlayWnd", "NotifyIconOverflowWindow",
                         "MultitaskingViewFrame", "ForegroundStaging", "XamlExplorerHostIslandWindow",
                         "Windows.UI.Core.CoreWindow")


def pode_minimizar(h):
    """False para as partes do Windows (barra de tarefas, miniaturas, Pesquisar...)."""
    try:
        return win32gui.GetClassName(h) not in CLASSES_SEM_MINIMIZAR
    except Exception:
        return False


_REATIVANDO = False


def tirar_autosky_da_frente():
    """Regra do usuario (21/12/2026): QUALQUER janela que fique na frente do Fortes e
    minimizada, e o Fortes e procurado de novo e trazido para a frente. Antes so valia para
    Auto.Sky (18/11) e terminal (28/11); em 21/12 a janela 'RemoteApp' do acesso remoto parou
    o lote. Nao mexe nas mensagens do Fortes (Informação/Confirmação/Atenção), nas dicas
    passageiras dele, nem nas outras janelas do Fortes com titulo (ex.: 'Opção de Filtro').
    True se tirou alguma janela da frente."""
    global _REATIVANDO
    if _REATIVANDO or not FORTES_HWND:
        return False
    h = win32gui.GetForegroundWindow()
    if not h or h == FORTES_HWND:
        return False  # h == 0: troca de foco em andamento, nao e janela na frente
    titulo = win32gui.GetWindowText(h)
    if h and "Fortes AG" in titulo:
        return False
    if h and janela_passageira(h):
        return False
    try:
        classe = win32gui.GetClassName(h) if h else ""
    except Exception:
        classe = ""
    mesmo_processo = bool(h) and FORTES_PID and pid_da_janela(h) == FORTES_PID
    if mesmo_processo:
        # janela do Fortes / do acesso remoto: so a 'RemoteApp' (aviso do acesso remoto) sai
        if "RemoteApp" not in titulo:
            return False
        quem = titulo.strip() or "RemoteApp"
    elif "Auto.Sky" in titulo:
        quem = "Auto.Sky"
    elif h and eh_terminal(h):
        quem = "terminal"
    else:
        quem = f"janela '{titulo.strip() or classe or 'sem nome'}'"
    INTERRUPCOES.append((f"{dt.datetime.now():%H:%M:%S}", quem))
    minimizar = pode_minimizar(h)
    print(f"[{quem} na frente -> {'minimizei' if minimizar else 'voltei ao Fortes'}] ", end="", flush=True)
    if minimizar:
        try:
            win32gui.ShowWindow(h, win32con.SW_MINIMIZE)
        except Exception:
            pass
    time.sleep(1.0)
    try:
        win32gui.SetForegroundWindow(FORTES_HWND)
    except Exception:
        pass
    time.sleep(1.0)
    if not fortes_na_frente():
        # o Fortes sumiu ou mudou de janela (ex.: reconectou o acesso remoto): procura de novo
        print("[procurando o Fortes de novo] ", end="", flush=True)
        _REATIVANDO = True
        try:
            for _ in range(3):
                try:
                    if ativar_fortes(parar_se_falhar=False):
                        break
                except Exception:
                    pass
                time.sleep(2.0)
        finally:
            _REATIVANDO = False
    return True


def _antes_de_mandar(func):
    """Antes de QUALQUER tecla/clique, tira terminal/Auto.Sky da frente. Ex.: o cmd do
    monitoramento combinado que abre sozinho as 12h - sem isso a tecla ia para ele
    (um Ctrl+C do ler_campo mataria o monitor)."""
    def envolvida(*a, **k):
        tirar_autosky_da_frente()
        return func(*a, **k)
    return envolvida


for _nome in ("press", "hotkey", "typewrite", "write", "click"):
    setattr(pyautogui, _nome, _antes_de_mandar(getattr(pyautogui, _nome)))


def fortes_ok():
    """Fortes na frente, ou so uma dica passageira do Fortes por cima."""
    tirar_autosky_da_frente()
    h = win32gui.GetForegroundWindow()
    return h == FORTES_HWND or "Fortes AG" in win32gui.GetWindowText(h) or janela_passageira(h)


def mensagem_do_fortes():
    """Retorna o titulo se a janela da frente for uma mensagem do Fortes com titulo
    (ex.: 'Informação (Remoto)'); senao None."""
    tirar_autosky_da_frente()
    h = win32gui.GetForegroundWindow()
    titulo = win32gui.GetWindowText(h)
    if h == FORTES_HWND or "Fortes AG" in titulo or not FORTES_PID or pid_da_janela(h) != FORTES_PID:
        return None
    if not titulo.replace("(Remoto)", "").strip():
        return None
    return titulo


def confirmar_mensagem(tentativas=6, espera_max=0.0):
    """Se aparecer a mensagem do Fortes (ex.: limite de credito depois do cliente), aperta Ok
    (Enter). espera_max > 0: com o acesso remoto lento a mensagem pode demorar, entao espera
    ate esse tempo por ela antes de seguir (sai logo depois de responder)."""
    fim = time.time() + espera_max
    respondeu = False
    n = 0
    while True:
        esperar(0.5)
        n += 1
        tit = mensagem_do_fortes()
        if tit is None:
            if fortes_ok() and (respondeu or time.time() >= fim):
                return
            if n >= tentativas and time.time() >= fim:
                return
            continue
        if "Confirmação" in tit:
            # pergunta 'recalcular tributos retidos?' que chegou atrasada (18/11): responde Nao
            print(f"[confirmacao atrasada -> Nao] ", end="", flush=True)
            responder_nao('confirmacao atrasada', espera_max=2.0)
            respondeu = True
            continue
        if "Informação" not in tit:
            raise TelaErrada(f"Apareceu a janela '{tit}' e nao sei o que responder - parei.")
        print(f"[mensagem '{tit}' -> Ok] ", end="", flush=True)
        pyautogui.press("enter")
        respondeu = True
        esperar(PAUSA)


DIAGNOSTICO = False   # ligado no modo teste: registra cada acao e confere a janela depois dela
ULTIMAS_ACOES = []


def acao(descricao):
    ULTIMAS_ACOES.append(descricao)
    if DIAGNOSTICO:
        print(f"\n    > {descricao}", end="", flush=True)


def conferir_janela(depois_de, permitir_mensagem=False):
    if DIAGNOSTICO:
        time.sleep(0.25)
    if permitir_mensagem and mensagem_do_fortes() is not None:
        return
    # janelinhas passageiras do Fortes (dicas, listas de busca) somem sozinhas: espera ate 3 s
    for _ in range(30):
        if fortes_ok():
            return
        esperar(0.1)
    if not fortes_na_frente() and mensagem_do_fortes() is None:
        raise TelaErrada(f"A janela da frente deixou de ser o Fortes logo depois de: {depois_de}")
    if not fortes_na_frente():
        h = win32gui.GetForegroundWindow()
        raise TelaErrada(f"Apareceu a janela '{win32gui.GetWindowText(h)}' "
                         f"(visivel={win32gui.IsWindowVisible(h)}, ret={win32gui.GetWindowRect(h)})"
                         f" logo depois de: {depois_de}")


def tecla(k, vezes=1, permitir_mensagem=False):
    checar_parada()
    acao(f"tecla {k}" + (f" x{vezes}" if vezes > 1 else ""))
    pyautogui.press(k, presses=vezes, interval=0.02)
    conferir_janela(f"tecla {k}", permitir_mensagem)


def clicar(nome, espera=PAUSA):
    checar_parada()
    conferir_janela(f"(antes de clicar em {nome})")
    acao(f"clique em {nome} {P[nome]}")
    pyautogui.click(*P[nome])
    esperar(espera)
    conferir_janela(f"clique em {nome}")


def digitar(texto):
    acao(f"digita '{texto}'")
    for ch in str(texto):
        checar_parada()
        pyautogui.typewrite(ch)
        time.sleep(0.03)
    conferir_janela(f"digitar '{texto}'")


SEM_LEITURA = "<<rpa-sem-leitura>>"


def ler_campo():
    """Copia o conteudo do campo atual (Home, Shift+End, Ctrl+C) e devolve o texto,
    ou None se nao conseguiu copiar."""
    pyperclip.copy(SEM_LEITURA)
    acao("le o campo (home, shift+end, ctrl+c)")
    pyautogui.press("home")
    pyautogui.hotkey("shift", "end")
    pyautogui.hotkey("ctrl", "c")
    conferir_janela("ler o campo")
    global LEITURA_OK
    tentativas = 25 if LEITURA_OK is None else 10  # 1a vez espera ate 2,5 s
    for _ in range(tentativas):  # a area de transferencia do acesso remoto demora um pouco
        time.sleep(0.1)
        lido = pyperclip.paste()
        if lido != SEM_LEITURA:
            LEITURA_OK = True
            return lido
    if LEITURA_OK is None:
        LEITURA_OK = False
        acao("NAO consegui ler o campo pelo Ctrl+C - desligo a verificacao e sigo apagando/digitando")
    return None


LEITURA_OK = None  # None = ainda nao testou; False = Ctrl+C nao funciona no acesso remoto


def mesmo_valor(atual, desejado):
    """Compara ignorando espacos, zeros a esquerda (codigos) e barras (datas)."""
    if atual is None:
        return False
    a, d = atual.strip().upper(), str(desejado).strip().upper()
    if a == d:
        return True
    a2, d2 = a.replace("/", "").replace(".", ""), d.replace("/", "").replace(".", "")
    if a2.isdigit() and d2.isdigit():
        return a2.lstrip("0") == d2.lstrip("0") and (len(a2) == len(d2) or "/" not in a)
    try:  # numeros com virgula: 1,80000 == 1,80
        return abs(num(a) - num(d)) < 1e-9
    except ValueError:
        return False


def preencher(nome, texto, tab=True, espera=PAUSA, apagar=12, mensagem=False, verificar=True):
    """Clica no campo; se ja tiver o valor certo so da Tab, senao apaga e digita."""
    clicar(nome, 0.3)
    if verificar and LEITURA_OK is not False:
        atual = ler_campo()
        if mesmo_valor(atual, texto):
            acao(f"campo {nome} ja esta com '{atual}' -> so Tab")
            if tab:
                tecla("tab", permitir_mensagem=mensagem)
                esperar(espera)
            return
        acao(f"campo {nome} tinha {atual!r} -> vou digitar '{texto}'")
    tecla("end")
    tecla("backspace", apagar)
    tecla("delete", apagar)
    digitar(texto)
    if tab:
        tecla("tab", permitir_mensagem=mensagem)
    esperar(espera)


def data_digitos(d):
    return d.strftime("%d%m%Y")  # campo com mascara  /  /


def colar(nome, texto):
    """Cola o texto no campo. Se outra janela pulou na frente durante a colagem, o cursor sai do
    campo e o Ctrl+V se perde (15/12/2026, pedido 52306 gravado sem OBS): clica e cola de novo."""
    for _ in range(3):
        antes = len(INTERRUPCOES)
        pyperclip.copy(texto)
        clicar(nome, 0.3)
        acao("ctrl+a, ctrl+v (cola a coluna J)")
        pyautogui.hotkey("ctrl", "a")
        pyautogui.hotkey("ctrl", "v")
        conferir_janela("colar a OBS")
        time.sleep(PAUSA)
        conferir_janela("colar a OBS")  # pega tambem a janela que abriu logo depois do Ctrl+V
        if len(INTERRUPCOES) == antes:
            return
        acao("outra janela interrompeu a colagem: colo de novo")
    raise TelaErrada("Outra janela interrompeu a colagem da OBS 3 vezes seguidas.")


OBS_REGIAO = (45, 425, 440, 485)  # miolo da caixa OBS no print (sem o titulo "OBS:" e sem as abas)
OBS_MINIMO = 200  # pixels escuros: nos 1900 prints ate 15/12/2026, OBS vazia = 0 e preenchida >= 847


def obs_preenchida(arq):
    """Olha no print do documento pronto se ha texto escrito na caixa OBS."""
    import numpy as np
    from PIL import Image
    with Image.open(arq) as im:
        escuro = np.asarray(im.convert("L").crop(OBS_REGIAO)) < 110
    escuro = escuro[escuro.mean(axis=1) < 0.6]  # tira as linhas da borda da caixa
    return int(escuro.sum()) >= OBS_MINIMO


def print_tela(ped):
    os.makedirs(PASTA_PRINTS, exist_ok=True)
    arq = os.path.join(PASTA_PRINTS, f"{ped['pedido']}_{dt.datetime.now():%Y%m%d_%H%M%S}.png")
    pyautogui.screenshot(arq)
    return arq


def em_inclusao():
    """True se o documento esta aberto em inclusao: o botao do canto superior direito
    vira 'Ok (F9)' com o icone de check verde (na lista ele e 'Novo (F2)', azul/branco)."""
    return tem_verde((1830 + DX, 126, 16, 14))


def subform_aberto():
    """True se o formulario de item/vencimento esta aberto (botao Ok verde no painel de baixo)."""
    return tem_verde(REGIAO_OK_BAIXO)


def abrir_subform():
    clicar("novo_baixo", PAUSA_TELA)
    for _ in range(40):  # espera ate +8 s o formulario abrir
        if subform_aberto():
            break
        esperar(0.2)
    if not subform_aberto():
        raise TelaErrada("Cliquei em Novo no painel de baixo mas o formulario nao abriu.")
    esperar(0.3)  # o botao fica verde um pouco antes de os campos aceitarem clique


def achar_janela(trecho_titulo):
    achadas = []
    win32gui.EnumWindows(lambda h, _: achadas.append(h) if trecho_titulo in win32gui.GetWindowText(h)
                         and win32gui.IsWindowVisible(h) else None, None)
    return achadas[0] if achadas else None


JANELAS_QUE_TRAVAM = ("Opção de Filtro",)  # janelas do Fortes que, abertas (mesmo escondidas), travam a lista


def janela_travando():
    """Nome da janela do Fortes que esta aberta e trava a lista (ex.: 'Opção de Filtro', que em
    11/12/2026 ficou escondida atras do Fortes e o Novo nao respondia), ou None."""
    for trecho in JANELAS_QUE_TRAVAM:
        h = achar_janela(trecho)
        if h:
            return win32gui.GetWindowText(h).replace("(Remoto)", "").strip()
    return None


def responder_nao(motivo, espera_max=4.0, desistir=None):
    """Confirmacao do Fortes (recalcular tributos retidos? / gerar nota fiscal?) -> clica em Nao.
    O botao Nao fica a (+230, +92) do canto da janela 'Confirmação' (383 x 125).
    desistir: funcao opcional; se devolver True, para de esperar pela pergunta."""
    fim = time.time() + espera_max
    while time.time() < fim:
        h = achar_janela("Confirmação")
        if h:
            l, t, r, b = win32gui.GetWindowRect(h)
            acao(f"confirmacao '{motivo}' -> clique em Nao ({l + 230}, {t + 92})")
            pyautogui.click(l + 230, t + 92)
            esperar(PAUSA)
            for _ in range(50):  # o acesso remoto as vezes demora: espera ate +10 s a janela fechar
                if not achar_janela("Confirmação"):
                    break
                esperar(0.2)
            if achar_janela("Confirmação"):
                raise TelaErrada("Cliquei em Nao mas a Confirmacao continuou aberta.")
            return True
        if desistir is not None and desistir():
            return False
        esperar(0.2)
    return False


def fechar_subform(recalcular=False):
    acao("clique em ok_baixo (pode abrir confirmacao)")
    checar_parada()
    pyautogui.click(*P["ok_baixo"])
    if recalcular:
        # o Fortes as vezes demora varios segundos para perguntar; se o formulario ja fechou, nao vem pergunta
        responder_nao('recalcular tributos retidos?', espera_max=15.0,
                      desistir=lambda: not subform_aberto())
    esperar(PAUSA_TELA)
    confirmar_mensagem(tentativas=2)
    for _ in range(40):  # Fortes as vezes demora: espera ate +8 s o formulario fechar
        if not subform_aberto():
            break
        esperar(0.2)
    if subform_aberto():
        raise TelaErrada("Cliquei em Ok no item/vencimento mas o formulario continuou aberto "
                         "(algum campo pode estar invalido).")


def tem_verde(regiao):
    im = pyautogui.screenshot(region=regiao)
    for x in range(im.width):
        for y in range(im.height):
            r, g, b = im.getpixel((x, y))[:3]
            if g > r + 40 and g > b + 40:
                return True
    return False


class TelaErrada(Exception):
    pass


def texto_na_mensagem(ref, regiao, tolerancia=70):  # 40 falhou em 17/11 (diferenca 44); outra msg fica em ~240
    """Procura a imagem ref na regiao aceitando pequena diferenca de cor (o acesso
    remoto muda alguns tons, e a busca exata do pyscreeze falha)."""
    import numpy as np
    from PIL import Image
    tela = np.asarray(pyautogui.screenshot(region=regiao).convert("RGB"), dtype=np.int16)
    alvo = np.asarray(Image.open(ref).convert("RGB"), dtype=np.int16)
    h, w = alvo.shape[:2]
    H, W = tela.shape[:2]
    if h > H or w > W:
        return False
    # filtra posicoes pelo pixel do canto e depois confere a imagem inteira
    canto = np.abs(tela[:H - h + 1, :W - w + 1] - alvo[0, 0]).max(axis=2) <= tolerancia
    for y, x in zip(*np.nonzero(canto)):
        if np.abs(tela[y:y + h, x:x + w] - alvo).max() <= tolerancia:
            return True
    return False


def achar_imagem(ref, regiao, tolerancia=40):
    """Como texto_na_mensagem, mas devolve o canto (x, y) na tela onde achou a imagem, ou None.
    Filtra pelo pixel mais escuro da imagem (o canto e cinza igual ao fundo e daria lento)."""
    import numpy as np
    from PIL import Image
    tela = np.asarray(pyautogui.screenshot(region=regiao).convert("RGB"), dtype=np.int16)
    alvo = np.asarray(Image.open(ref).convert("RGB"), dtype=np.int16)
    h, w = alvo.shape[:2]
    H, W = tela.shape[:2]
    if h > H or w > W:
        return None
    py, px = np.unravel_index(alvo.sum(axis=2).argmin(), (h, w))
    cand = np.abs(tela[py:py + H - h + 1, px:px + W - w + 1] - alvo[py, px]).max(axis=2) <= tolerancia
    for y, x in zip(*np.nonzero(cand)):
        if np.abs(tela[y:y + h, x:x + w] - alvo).max() <= tolerancia:
            return regiao[0] + int(x), regiao[1] + int(y)
    return None


def campo_st_da_mensagem():
    """Olha o texto da mensagem 'Atencao!' na frente: devolve item_sta / item_stb, ou None
    se for qualquer outra mensagem. O texto do STB nunca foi visto: vale o inicio 'Campo "ST'."""
    h = win32gui.GetForegroundWindow()
    l, t, r, b = win32gui.GetWindowRect(h)
    regiao = (l, t, r - l, b - t)
    if texto_na_mensagem(REF_MSG_STA, regiao):
        return "item_sta"
    if texto_na_mensagem(REF_MSG_CAMPO_ST, regiao):
        return "item_stb"
    if texto_na_mensagem(REF_MSG_NAO_CADASTRADO, regiao):
        return "item_cfop"
    return None


def aguardar_mensagem(segundos):
    fim = time.time() + segundos
    while time.time() < fim:
        tit = mensagem_do_fortes()
        if tit is not None:
            return tit
        esperar(0.1)
    return mensagem_do_fortes()


def tratar_st_em_branco():
    """Sai do bloco de situacao tributaria clicando em Unidade. Se o Fortes avisar
    'Campo "STA" em branco' -> Ok e digita 0; se avisar do campo seguinte -> Ok e digita 40.
    Se avisar 'Não cadastrado.' (CFOP) -> Ok e digita o CFOP 6949."""
    # A leitura do texto da mensagem as vezes confunde STA com STB (acesso remoto muda
    # os tons). Por isso, a qualquer aviso de campo ST em branco, preenche os DOIS campos.
    cfop_trocado = False
    for _ in range(4):
        if mensagem_do_fortes() is None:
            conferir_janela("(antes de sair do bloco de situacao tributaria)")
            checar_parada()
            acao("clique em item_unidade (confere STA/STB)")
            pyautogui.click(*P["item_unidade"])
        tit = aguardar_mensagem(3.2)  # acesso remoto lento: o aviso pode demorar 2-3 s
        if tit is None:
            return
        campo = campo_st_da_mensagem() if "Atenção" in tit else None
        if campo is None:
            raise TelaErrada(f"Apareceu a janela '{tit}' e nao sei o que responder - parei.")
        if campo == "item_cfop":
            if cfop_trocado:
                raise TelaErrada(f"O Fortes continuou dizendo 'Nao cadastrado' depois do CFOP {CFOP_NAO_CADASTRADO}.")
            print(f"[CFOP nao cadastrado -> {CFOP_NAO_CADASTRADO}] ", end="", flush=True)
            pyautogui.press("enter")
            esperar(PAUSA)
            if mensagem_do_fortes() is not None:
                raise TelaErrada("Apertei Ok mas a mensagem 'Nao cadastrado' continuou aberta.")
            preencher("item_cfop", CFOP_NAO_CADASTRADO, espera=PAUSA_LOOKUP, mensagem=True, verificar=False)
            cfop_trocado = True
            continue  # volta a clicar em Unidade e confere de novo
        print(f"[ST em branco -> STA {VALORES_ST['item_sta']} / STB {VALORES_ST['item_stb']}] ",
              end="", flush=True)
        pyautogui.press("enter")
        esperar(PAUSA)
        if mensagem_do_fortes() is not None:
            raise TelaErrada("Apertei Ok mas a mensagem do campo em branco continuou aberta.")
        for c in ("item_sta", "item_stb"):
            preencher(c, VALORES_ST[c], espera=PAUSA_LOOKUP, mensagem=True, verificar=False)
            if mensagem_do_fortes() is not None:
                break  # o Fortes reclamou de novo: o laco responde
    raise TelaErrada("O Fortes continuou reclamando de STA/STB depois de preencher.")


# Ordem do Tab no formulario do item, depois do codigo (visto em 18/11/2026):
# Complemento -> CFOP -> STA -> STB -> ST IPI -> ST COFINS -> ST PIS -> Unidade
# -> [ICMS, so quando habilitado] -> Frete -> Quantidade -> Valor
# O Ctrl+C NAO funciona no acesso remoto, entao nao da para ler os campos: o Tab so
# atravessa o bloco CFOP/STA/STB (respondendo os avisos) ate a Unidade; ai o formulario
# rolou e a linha Unidade/Quantidade/Valor aparece - o robo acha os titulos dessa linha
# (ref_linha_unidade.png) e clica nos campos.
ORDEM_TAB_ITEM = ["complemento", "cfop", "sta", "stb", "st_ipi", "st_cofins", "st_pis", "unidade"]
REF_LINHA_UNIDADE = os.path.join(PASTA, "ref_linha_unidade.png")  # canto em (20, 764) na tela 1920x1080
LINHA_UNIDADE_CAMPOS = {"item_unidade": (18, 29), "item_qtd": (282, 29), "item_valor": (373, 29)}


def sobrescrever(texto):
    """Apaga o campo onde o cursor esta e digita o texto (sem clicar)."""
    tecla("end")
    tecla("backspace", 12)
    tecla("delete", 12)
    digitar(texto)


def tab_teclado(onde):
    """Aperta Tab e, se o Fortes reclamar, responde e corrige o campo (o cursor volta
    para o campo da reclamacao). Devolve None (seguiu para o proximo campo) ou o nome
    do campo onde o cursor ficou."""
    tecla("tab", permitir_mensagem=True)
    tit = aguardar_mensagem(2.0)
    if tit is None:
        esperar(PAUSA)
        return None
    campo = campo_st_da_mensagem() if "Atenção" in tit else None
    if campo is None:
        raise TelaErrada(f"Apareceu a janela '{tit}' depois do Tab em {onde} e nao sei o que responder - parei.")
    pyautogui.press("enter")
    esperar(PAUSA)
    if mensagem_do_fortes() is not None:
        raise TelaErrada(f"Apertei Ok mas a mensagem continuou aberta (Tab em {onde}).")
    if campo == "item_cfop":
        print(f"[CFOP nao cadastrado -> {CFOP_NAO_CADASTRADO}] ", end="", flush=True)
        sobrescrever(CFOP_NAO_CADASTRADO)
        return "cfop"
    nome = "sta" if campo == "item_sta" else "stb"
    print(f"[{nome.upper()} em branco -> {VALORES_ST[campo]}] ", end="", flush=True)
    sobrescrever(VALORES_ST[campo])
    return nome


def achar_linha_unidade():
    """Acha os titulos 'Unidade: ICMS: IPI: Frete: Quantidade: Valor:' e acerta as
    posicoes de Unidade, Quantidade e Valor."""
    topo = P["item_codigo"][1] - 20
    regiao = (0, topo, 700, ALTURA - topo - 40)
    for _ in range(15):  # o acesso remoto demora a redesenhar depois de rolar
        achou = achar_imagem(REF_LINHA_UNIDADE, regiao)
        if achou:
            for nome, (dx, dy) in LINHA_UNIDADE_CAMPOS.items():
                P[nome] = (achou[0] + dx, achou[1] + dy)
            acao(f"linha Unidade/Quantidade/Valor achada em {achou}")
            if P["item_valor"][1] > ALTURA - 45:
                raise TelaErrada("A linha Unidade/Quantidade/Valor ficou cortada no pe da tela.")
            return
        esperar(0.2)
    raise TelaErrada("Andei com Tab ate a Unidade mas nao achei a linha Unidade/Quantidade/Valor na tela.")


def preencher_item_teclado(it):
    """Formulario do item numa tela baixa (ver ORDEM_TAB_ITEM)."""
    preencher("item_codigo", it["codigo"], espera=PAUSA_LOOKUP, verificar=False)  # termina com Tab -> Complemento
    i, cfop_trocado, avisos = 0, False, 0
    while ORDEM_TAB_ITEM[i] != "unidade":
        acao(f"[teclado] sai do campo {ORDEM_TAB_ITEM[i]}")
        volta = tab_teclado(ORDEM_TAB_ITEM[i])
        if volta:
            avisos += 1
            if avisos > 4:
                raise TelaErrada("O Fortes continuou reclamando de STA/STB/CFOP depois de preencher.")
            if volta == "cfop":
                if cfop_trocado:
                    raise TelaErrada(f"O Fortes continuou dizendo 'Nao cadastrado' depois do CFOP {CFOP_NAO_CADASTRADO}.")
                cfop_trocado = True
            i = ORDEM_TAB_ITEM.index(volta)
        else:
            i += 1
    achar_linha_unidade()
    preencher("item_unidade", it["unidade"], verificar=False)
    preencher("item_qtd", br(it["qtd"], 0) if it["qtd"].is_integer() else br(it["qtd"]), verificar=False)
    preencher("item_valor", br(it["preco"]), verificar=False)


def abrir_e_preencher_cabecalho(ped):
    # Novo documento: precisa estar na LISTA de Contas a Receber - Documentos
    if em_inclusao():
        raise TelaErrada("Ja existe um documento aberto no Fortes. Grave ou cancele e rode de novo.")
    trava = janela_travando()
    if trava:
        raise TelaErrada(f"A janela '{trava}' do Fortes esta aberta (pode estar escondida atras da "
                         "tela principal) e trava a lista. Feche/cancele essa janela e rode de novo.")
    clicar("novo_documento", PAUSA_TELA)
    for _ in range(40):  # espera ate +8 s o documento abrir
        if em_inclusao():
            break
        esperar(0.2)
    if not em_inclusao():
        raise TelaErrada("Cliquei em Novo mas o documento nao abriu. Deixe o Fortes maximizado "
                         "na tela 'Contas a Receber - Documentos' (lista).")

    esperar(0.3)  # o botao fica verde um pouco antes de os campos aceitarem clique

    # Cabecalho
    preencher("estabelecimento", ESTABELECIMENTO, espera=PAUSA_LOOKUP)
    preencher("cliente", ped["cliente"], espera=PAUSA_LOOKUP, mensagem=True)
    confirmar_mensagem(espera_max=6.0)  # mensagem (limite de credito) depois do cliente -> Ok
    preencher("centro", CENTRO_RESULTADOS, espera=PAUSA_LOOKUP)
    preencher("receita", RECEITA, espera=PAUSA_LOOKUP)
    preencher("emissao", data_digitos(ped["emissao"]))
    colar("obs", ped["obs"])
    esperar(0.5)


def clicar_aba(nome):
    """Clica numa aba do painel de baixo. Com OBS comprida o cabecalho fica rolado e o 1o clique
    so faz o Fortes desrolar: o painel de baixo desce (23/11: +16 px) e a aba nao troca.
    Por isso procura o painel de novo depois do clique e, se ele andou, clica na posicao nova."""
    for _ in range(3):
        antes = P[nome]
        clicar(nome, PAUSA_TELA / 2)
        ajustar_painel()
        if P[nome] == antes:
            return
        acao(f"painel de baixo andou depois do clique em {nome}: clico de novo")
    raise TelaErrada(f"O painel de baixo nao parou de mudar de lugar ao clicar em {nome}.")


def lancar(ped, salvar=True, itens_feitos=0):
    """itens_feitos > 0: retoma um documento que ja esta aberto, pulando o cabecalho e esses itens."""
    if itens_feitos:
        if not em_inclusao():
            raise TelaErrada("Mandei retomar, mas nao ha documento aberto no Fortes.")
        acao(f"retomando documento aberto, pulando {itens_feitos} item(ns)")
    else:
        abrir_e_preencher_cabecalho(ped)
    ajustar_painel()

    # Itens
    clicar_aba("aba_itens")
    for it in ped["itens"][itens_feitos:]:
        abrir_subform()
        if MODO_TECLADO:
            preencher_item_teclado(it)
            fechar_subform(recalcular=True)
            continue
        preencher("item_codigo", it["codigo"], espera=PAUSA_LOOKUP)
        tratar_st_em_branco()
        preencher("item_unidade", it["unidade"])
        preencher("item_qtd", br(it["qtd"], 0) if it["qtd"].is_integer() else br(it["qtd"]))
        preencher("item_valor", br(it["preco"]))
        fechar_subform(recalcular=True)

    # Vencimento
    clicar_aba("aba_venc")
    abrir_subform()
    preencher("venc_data", data_digitos(vencimento(ped["emissao"])))
    preencher("venc_valor", br(ped["total"]))
    if AGENTE_COBRADOR:
        preencher("venc_agente", AGENTE_COBRADOR, espera=PAUSA_LOOKUP)
    if TIPO_DOCUMENTO:
        preencher("venc_tipo", TIPO_DOCUMENTO, espera=PAUSA_LOOKUP)
    fechar_subform()

    arq = print_tela(ped)
    if not obs_preenchida(arq):
        raise TelaErrada(f"A OBS (descricao) do pedido {ped['pedido']} ficou VAZIA. NAO gravei: o documento "
                         "ficou aberto no Fortes. Cole a coluna J na OBS e rode 'gravar "
                         f"{ped['linha']}', ou cancele o documento e rode de novo.")
    if salvar:
        gravar_documento()
    return arq


def gravar_documento():
    """Ok (F9) do documento -> 'Deseja gerar nota fiscal?' -> Nao -> confere que fechou."""
    if not em_inclusao():
        raise TelaErrada("Nao ha documento aberto no Fortes para gravar.")
    if achar_janela("Confirmação"):
        acao("pergunta 'gerar nota fiscal?' ja estava aberta: nao clico em Ok de novo")
    else:
        conferir_janela("(antes do Ok final)")
        acao("clique em Ok (F9) do documento")
        checar_parada()
        pyautogui.click(*P["ok_documento"])
    if not responder_nao("gerar nota fiscal?", espera_max=30.0):
        raise TelaErrada("Depois do Ok nao apareceu a pergunta 'gerar nota fiscal?' - confira o Fortes.")
    for _ in range(150):  # espera ate 30 s o documento fechar e voltar para a lista
        esperar(0.2)
        if not em_inclusao() and fortes_ok():  # fortes_ok: aceita a janelinha sem titulo do acesso remoto (18/11)
            acao("documento gravado (voltou para a lista)")
            return
    frente = win32gui.GetWindowText(win32gui.GetForegroundWindow())
    raise TelaErrada(f"Depois de responder Nao o documento nao fechou (janela da frente: '{frente}').")


# ----------------------------------------------------------------- PRINCIPAL
def mostrar(pedidos, problemas):
    for p in pedidos:
        marca = f"  (linha {p['linha']})"
        print(f"\nPedido {p['pedido']} | cliente {p['cliente']} {p['nome']} | emissao "
              f"{p['emissao']:%d/%m/%Y} | venc {vencimento(p['emissao']):%d/%m/%Y} | "
              f"total R$ {br(p['total'])} | {p['forma']}{marca}")
        for it in p["itens"]:
            print(f"    item {it['codigo']:>6} {it['unidade']} {br(it['qtd'], 0 if it['qtd'].is_integer() else 2):>7}"
                  f" x R$ {br(it['preco']):>8}  ({it['produto']})")
    if problemas:
        print("\n=== NAO SERAO LANCADOS (corrija na planilha) ===")
        for linha, ped, msg in problemas:
            print(f"  linha {linha} | pedido {ped} | {msg}")


def lancar_todos(ws, pendentes, modo, linha_retomar, itens_feitos, interrompidos):
    """Lanca os pedidos em ordem; anota em interrompidos os que tiveram outra janela na frente."""
    for n, ped in enumerate(pendentes, 1):
        antes = len(INTERRUPCOES)
        print(f"[{n}/{len(pendentes)}] Linha {ped['linha']} pedido {ped['pedido']} - {ped['nome']} - "
              f"R$ {br(ped['total'])} ... ", end="", flush=True)
        try:
            arq = lancar(ped, salvar=(modo != "teste"),
                         itens_feitos=itens_feitos if ped["linha"] == linha_retomar else 0)
        except (pyautogui.FailSafeException, Parada) as e:
            motivo = "ESC segurado" if isinstance(e, Parada) else f"mouse num canto da tela ({pyautogui.position().x}, {pyautogui.position().y}) - os 4 cantos param o robo"
            print(f"\nPARADO pelo usuario ({motivo}). Confira o Fortes: o documento "
                  "ficou aberto sem gravar - cancele ou termine a mao.")
            return
        except TelaErrada as e:
            print(f"\nPAREI: {e}")
            print("Ultimas acoes: " + " | ".join(ULTIMAS_ACOES[-6:]))
            os.makedirs(PASTA_PRINTS, exist_ok=True)
            arq = os.path.join(PASTA_PRINTS, f"erro_{dt.datetime.now():%Y%m%d_%H%M%S}.png")
            pyautogui.screenshot(arq)
            print("Print do erro:", arq)
            return
        finally:
            if len(INTERRUPCOES) > antes:
                interrompidos.append((ped, INTERRUPCOES[antes:]))
        if modo == "teste":
            print(f"preenchido. NAO gravei.\nPrint: {arq}")
            return
        apagar_j(ws, ped["linha"])
        print("ok")
    print("\nConcluido.")


def mostrar_interrompidos(interrompidos):
    if not interrompidos:
        return
    print(f"\n=== ATENCAO: {len(interrompidos)} PEDIDO(S) COM INTERRUPCAO - confira no Fortes ===")
    for ped, vezes in interrompidos:
        print(f"  linha {ped['linha']} | pedido {ped['pedido']} | {ped['nome']} | R$ {br(ped['total'])} | "
              + ", ".join(f"{quem} as {hora}" for hora, quem in vezes))


def main():
    modo = sys.argv[1] if len(sys.argv) > 1 else "listar"
    global DIAGNOSTICO
    nome_wb, ws, pedidos, problemas = ler_pedidos()
    print(f"Planilha: {nome_wb} | {len(pedidos)} pedidos validos | {len(problemas)} com problema")

    if modo == "listar":
        mostrar(pedidos, problemas)
        print(f"\nTotal geral: R$ {br(sum(p['total'] for p in pedidos))}")
        return

    pendentes = pedidos
    linha_retomar, itens_feitos = None, 0
    if modo == "retomar":  # retomar <linha> <itens ja lancados>: termina o documento aberto e segue com os demais
        linha_retomar, itens_feitos = int(sys.argv[2]), int(sys.argv[3])
        if not any(p["linha"] == linha_retomar for p in pedidos):
            raise SystemExit(f"Nao achei pedido valido na linha {linha_retomar}.")
        pendentes = sorted(pedidos, key=lambda p: p["linha"] != linha_retomar)

    alvos = [] if modo == "retomar" else sys.argv[2:]  # uma ou mais linhas (ou nº de pedido), na ordem dada
    if alvos:
        pendentes = []
        for a in alvos:
            achou = [p for p in pedidos if str(p["linha"]) == a or p["pedido"] == a]
            if not achou:
                raise SystemExit(f"Nao achei pedido valido na linha/pedido {a} (J vazia ou com problema?).")
            pendentes.append(achou[0])
        DIAGNOSTICO = True  # lancamento escolhido a dedo: mostra cada acao

    if modo == "gravar":  # grava um documento ja preenchido pelo 'teste'
        ped = pendentes[0]
        ativar_fortes()
        try:
            gravar_documento()
        except (TelaErrada, Parada, pyautogui.FailSafeException) as e:
            os.makedirs(PASTA_PRINTS, exist_ok=True)
            arq = os.path.join(PASTA_PRINTS, f"erro_gravar_{dt.datetime.now():%H%M%S}.png")
            pyautogui.screenshot(arq)
            print(f"PAREI: {e or 'parado pelo usuario'}\nNAO apaguei a coluna J. Print: {arq}")
            return
        apagar_j(ws, ped["linha"])
        print(f"Gravado pedido {ped['pedido']} e apagada a coluna J da linha {ped['linha']}.")
        return

    if modo == "teste":
        pendentes = pendentes[:1]
        DIAGNOSTICO = True
    if not pendentes:
        print("Nada a lancar.")
        return
    trava = janela_travando()
    if trava:
        print(f"PAREI ANTES DE COMECAR: a janela '{trava}' do Fortes esta aberta (pode estar escondida "
              "atras da tela principal) e trava a lista. Feche/cancele essa janela e rode de novo.")
        return

    print(f"\nVou lancar {len(pendentes)} pedido(s). Em 5 segundos comeco - NAO mexa no mouse/teclado.")
    print(">>> PARA PARAR: SEGURE ESC por 1 segundo (ou leve o mouse a um canto da tela) <<<")
    win32api.GetAsyncKeyState(win32con.VK_ESCAPE)  # zera um ESC antigo
    try:
        esperar(5)
    except Parada:
        print("PARADO pelo ESC.")
        return
    ativar_fortes()

    interrompidos = []
    try:
        lancar_todos(ws, pendentes, modo, linha_retomar, itens_feitos, interrompidos)
    finally:
        mostrar_interrompidos(interrompidos)


if __name__ == "__main__":
    main()
