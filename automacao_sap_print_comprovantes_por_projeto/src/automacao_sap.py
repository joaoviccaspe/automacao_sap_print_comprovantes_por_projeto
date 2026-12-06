"""Exemplo educacional de automacao SAP GUI FBL1N.

Os IDs de controles variam por layout, versao e autorizacoes.
Nao execute em ambiente corporativo sem autorizacao e revisao.
"""

import os
import re
import time
import pythoncom
import win32com.client
from pathlib import Path
from openpyxl import load_workbook

# ============================================================
# CONFIGURACOES
# ============================================================
# Os valores reais NAO devem ser versionados.
# Configure as variaveis de ambiente conforme README.md.
CAMINHO_EXCEL = os.getenv(
    "SAP_CAMINHO_EXCEL",
    str(Path(__file__).resolve().parents[1] / "exemplo" / "documentos_exemplo.xlsx")
)

# Pasta base onde ficam as pastas dos projetos
# Ex.: ...\comprovantes\Projeto Exemplo\12345.png
PASTA_BASE = os.getenv(
    "SAP_PASTA_BASE",
    str(Path(__file__).resolve().parents[1] / "saida")
)

FORNECEDOR = os.getenv("SAP_FORNECEDOR", "")  # codigo do fornecedor
EMPRESA = os.getenv("SAP_EMPRESA", "")              # codigo da empresa (BUKRS)

# No da arvore de menu (Area de Trabalho SAP) que abre a FBL1N

NOME_ABA = os.getenv("SAP_NOME_ABA", "Planilha1")

# Formato do print: "png" ou "jpg"
FORMATO_PRINT = "png"

# Para testar com poucos documentos, coloque um numero (ex.: 1).
# None = processa todos.
LIMITE_TESTE = int(os.getenv("SAP_LIMITE_TESTE", "0")) or None 

BASE_FILTRO = "wnd[1]/usr/ssub%_SUBSCREEN_FREESEL:SAPLSSEL:1105/"


# ============================================================
# FUNCOES AUXILIARES
# ============================================================
def esperar_sap(session, segundos=0.5):
    """Espera o SAP terminar de processar."""
    time.sleep(segundos)
    limite = time.monotonic() + 30
    while session.Busy:
        if time.monotonic() > limite:
            raise TimeoutError("SAP nao respondeu em 30 segundos")
        time.sleep(0.2)


def achar(session, id_controle):
    """findById que mostra qual ID falhou."""
    try:
        return session.findById(id_controle)
    except Exception:
        raise Exception(f"Controle nao encontrado: {id_controle}")


def conectar_sap():
    pythoncom.CoInitialize()

    SapGuiAuto = win32com.client.GetObject("SAPGUI")
    application = SapGuiAuto.GetScriptingEngine

    if application.Children.Count == 0:
        raise Exception("SAP GUI aberto, mas sem conexao ativa.")

    connection = application.Children(0)

    if connection.Children.Count == 0:
        raise Exception("Conexao SAP sem sessao aberta.")

    session = connection.Children(0)
    print("SAP conectado com sucesso!")
    return session


def limpar_nome_pasta(nome):
    """Remove caracteres invalidos para nome de pasta no Windows."""
    nome = re.sub(r'[<>:"/\\|?*]', "-", nome)
    nome = nome.strip().rstrip(". ")
    if nome in {"", ".", ".."}:
        raise ValueError("Nome de projeto invalido")
    return nome


def ler_documentos_excel():
    """
    Le a coluna E (Documento) e a coluna F (Projeto).
    Remove duplicados (mesmo documento + projeto).
    """
    workbook = load_workbook(CAMINHO_EXCEL, data_only=True)
    planilha = workbook[NOME_ABA]

    documentos = []
    vistos = set()

    for linha in range(2, planilha.max_row + 1):
        documento = planilha[f"E{linha}"].value
        projeto = planilha[f"F{linha}"].value

        if documento is None or projeto is None:
            continue

        # Evita 242 virar "242.0"
        if isinstance(documento, float) and documento.is_integer():
            documento = int(documento)

        documento = str(documento).strip()
        projeto = str(projeto).strip()

        if not documento or not projeto:
            continue
        if not re.fullmatch(r"[0-9A-Za-z_-]+", documento):
            raise ValueError(f"Documento invalido na linha {linha}")
        chave = (documento, projeto)
        if chave in vistos:
            continue
        vistos.add(chave)

        documentos.append(
            {"linha": linha, "documento": documento, "projeto": projeto}
        )

    workbook.close()
    return documentos


# ============================================================
# RETORNAR AO INICIO DO SAP
# ============================================================
def voltar_inicio_sap(session):
    # Fecha janelas secundarias, se existirem
    while session.Children.Count > 1:
        try:
            session.findById("wnd[1]").close()
            time.sleep(0.5)
        except Exception:
            break

    esperar_sap(session)
    session.findById("wnd[0]/tbar[0]/okcd").text = "/n"
    session.findById("wnd[0]").sendVKey(0)
    esperar_sap(session, 1.5)

    print(f"Tela atual: {session.findById('wnd[0]').Text} "
          f"| Transacao: {session.Info.Transaction}")


# ============================================================
# PRINT DA TELA (COMPLETO, COM ROLAGEM)
# ============================================================
def print_unico(session, caminho):
    """Tira 1 print da janela do SAP (HardCopy) ou da tela (Pillow)."""

    caminho = Path(caminho)
    if caminho.exists():
        caminho.unlink()
    try:
        # Tipos do HardCopy: 0 = BMP, 1 = JPG, 2 = PNG
        session.findById("wnd[0]").HardCopy(str(caminho), 2)
        time.sleep(0.5)
        if caminho.exists():
            return
    except Exception as erro:
        print(f"HardCopy falhou ({erro}). Usando captura de tela...")
    raise RuntimeError("HardCopy indisponivel; captura geral da tela desativada por privacidade")


def tirar_print(session, caminho_arquivo):
    """
    Tira print de todas as partes da lista, rolando para baixo,
    e junta tudo em uma unica imagem vertical.
    """
    from PIL import Image

    caminho_arquivo = Path(caminho_arquivo)
    caminho_arquivo.parent.mkdir(parents=True, exist_ok=True)

    barra = session.findById("wnd[0]/usr").verticalScrollbar
    maximo = int(barra.Maximum)
    passo = max(int(barra.PageSize) - 1, 1)   # 1 linha de sobreposicao

    # Posicoes da rolagem: 0, passo, 2*passo ... ate o maximo
    posicoes = list(range(0, maximo + 1, passo))
    if posicoes[-1] != maximo:
        posicoes.append(maximo)

    temporarios = []
    for i, pos in enumerate(posicoes, start=1):
        barra.Position = pos
        esperar_sap(session, 0.5)
        temp = caminho_arquivo.with_name(f"_tmp_{caminho_arquivo.stem}_{i}.png")
        print_unico(session, temp)
        temporarios.append(temp)

    # Volta a lista para o topo
    barra.Position = 0

    # Junta as imagens uma embaixo da outra
    imagens = [Image.open(t).convert("RGB") for t in temporarios]
    largura = max(img.width for img in imagens)
    altura = sum(img.height for img in imagens)
    final = Image.new("RGB", (largura, altura), "white")

    y = 0
    for img in imagens:
        final.paste(img, (0, y))
        y += img.height
        img.close()

    if caminho_arquivo.exists():
        caminho_arquivo.unlink()
    final.save(str(caminho_arquivo))

    for t in temporarios:
        t.unlink(missing_ok=True)

    return f"{len(temporarios)} parte(s)"


# ============================================================
# AUTOMACAO SAP
# ============================================================
def abrir_fbl1n(session):
    """Abre a transacao diretamente, sem favoritos ou IDs de menu locais."""
    achar(session, "wnd[0]/tbar[0]/okcd").text = "/nFBL1N"
    achar(session, "wnd[0]").sendVKey(0)
    esperar_sap(session, 1.5)


def ler_doc_compensacao(session):
    """Procura o DocCompens (coluna 122) nas linhas da lista."""
    for linha in range(9, 20):
        try:
            texto = session.findById(f"wnd[0]/usr/lbl[122,{linha}]").text.strip()
        except Exception:
            continue
        if texto.isdigit():
            return texto
    return ""


def executar_sap(session, documento, projeto):
    print(f"Documento: {documento} | Projeto: {projeto}")

    achar(session, "wnd[0]").maximize()

    # ---------------- MENU ----------------
    print("Passo 1: abrir FBL1N")
    abrir_fbl1n(session)

    # ---------------- SELECAO ----------------
    print("Passo 2: selecao e executar")
    achar(session, "wnd[0]/usr/radX_AISEL").select()

    # Exige parametros explicitos para evitar consulta em contexto incorreto.
    achar(session, "wnd[0]/usr/ctxtKD_LIFNR-LOW").text = FORNECEDOR
    achar(session, "wnd[0]/usr/ctxtKD_BUKRS-LOW").text = EMPRESA

    achar(session, "wnd[0]/usr/radX_AISEL").setFocus()
    achar(session, "wnd[0]/tbar[1]/btn[8]").press()
    esperar_sap(session, 1.5)

    # ---------------- FILTRO 1: ATRIBUICAO ----------------
    print("Passo 3: filtro Atribuicao")
    achar(session, "wnd[0]/usr/lbl[133,8]").setFocus()
    achar(session, "wnd[0]/usr/lbl[133,8]").caretPosition = 5
    achar(session, "wnd[0]").sendVKey(2)
    achar(session, "wnd[0]/tbar[1]/btn[38]").press()
    esperar_sap(session)

    campo = achar(session, BASE_FILTRO + "ctxt%%DYN001-LOW")
    campo.text = documento
    campo.caretPosition = len(documento)
    achar(session, "wnd[1]").sendVKey(0)
    esperar_sap(session, 1)

    # ---------------- LER DOCCOMPENS ----------------
    print("Passo 4: ler DocCompens")
    doc_compensacao = ler_doc_compensacao(session)
    if not doc_compensacao:
        raise Exception("DocCompens nao encontrado (documento sem pagamento?).")
    print(f"DocCompens: {doc_compensacao}")

    # ---------------- FILTRO 2: DOCCOMPENS ----------------
    print("Passo 5: filtro DocCompens")
    achar(session, "wnd[0]/usr/lbl[122,8]").setFocus()
    achar(session, "wnd[0]/usr/lbl[122,8]").caretPosition = 4
    achar(session, "wnd[0]").sendVKey(2)
    achar(session, "wnd[0]/tbar[1]/btn[38]").press()
    esperar_sap(session)

    achar(session, BASE_FILTRO + "ctxt%%DYN001-LOW").text = doc_compensacao
    achar(session, BASE_FILTRO + "ctxt%%DYN002-LOW").text = ""
    achar(session, BASE_FILTRO + "ctxt%%DYN002-LOW").setFocus()
    achar(session, BASE_FILTRO + "ctxt%%DYN002-LOW").caretPosition = 0
    achar(session, "wnd[1]").sendVKey(0)
    esperar_sap(session, 1)

    # ---------------- PRINT ----------------
    print("Passo 6: print")
    pasta_projeto = Path(PASTA_BASE) / limpar_nome_pasta(projeto)
    arquivo = pasta_projeto / f"{documento}.{FORMATO_PRINT}"
    metodo = tirar_print(session, arquivo)
    print(f"Print salvo ({metodo}): {arquivo}")


# ============================================================
# MAIN
# ============================================================
def main():
    sucesso, erros = [], []

    try:
        documentos = ler_documentos_excel()
        if LIMITE_TESTE:
            documentos = documentos[:LIMITE_TESTE]

        if not documentos:
            print("Nenhum documento encontrado na coluna E.")
            return

        print(f"Total de documentos (sem duplicados): {len(documentos)}")

        session = conectar_sap()

        for numero, item in enumerate(documentos, start=1):
            documento = item["documento"]
            projeto = item["projeto"]

            print("\n" + "=" * 60)
            print(f"[{numero}/{len(documentos)}] E{item['linha']} -> {documento}")
            print("=" * 60)

            try:
                voltar_inicio_sap(session)
                executar_sap(session, documento, projeto)
                sucesso.append(documento)
            except Exception as erro:
                print(f"ERRO NO DOCUMENTO {documento}: {erro}")
                erros.append((documento, str(erro)))
                continue

    except Exception as erro:
        print(f"\nERRO NA AUTOMACAO: {erro}")

    finally:
        print("\n" + "=" * 60)
        print("RESUMO")
        print("=" * 60)
        print(f"Sucesso: {len(sucesso)}")
        print(f"Erros  : {len(erros)}")
        for documento, msg in erros:
            print(f"  - {documento}: {msg}")

        # Execucao nao interativa: resumo no terminal.


if __name__ == "__main__":
    main()