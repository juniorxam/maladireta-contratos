from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from io import BytesIO
from pathlib import Path
import re
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
import unicodedata
from xml.sax.saxutils import escape
from uuid import uuid4
from zipfile import ZipFile

from openpyxl import load_workbook
from lxml import etree
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

PASTA = Path(__file__).resolve().parent
RECURSOS = PASTA / "recursos"
TIPOS = {
    "NOVO CONTRATO": "Termo de Compromisso",
    "PRORROGAÇÃO": "Termo de Prorrogação",
}
ORGAO = "Secretaria da Saúde"
CAMPOS = {
    "Nº PROCESSO": "NUMERO_PROCESSO",
    "NOME": "NOME",
    "CPF": "CPF",
    "ESTADO CIVIL": "ESTADO_CIVIL",
    "NACIONALIDADE": "NACIONALIDADE",
    "ENDEREÇO RESIDENCIAL": "ENDERECO_RESIDENCIAL",
    "BAIRRO": "BAIRRO",
    "MUNICIPIO": "MUNICIPIO",
    "UF": "UF",
    "CEP": "CEP",
    "CARGO": "CARGO",
    "CARGA HORÁRIA": "CARGA_HORARIA",
    "ORGAO": "ORGAO",
    "VIGÊNCIA": "VIGENCIA",
    "DOTAÇÃO ORÇAMENTÁRIA": "DOTACAO_ORCAMENTARIA",
    "ELEMENTO DE DESPESA": "ELEMENTO_DE_DESPESA",
}
DATAS = ("DATA_INICIO", "INÍCIO", "TÉRMINO")
COLUNAS = ({*CAMPOS} - {"ORGAO"}) | {*DATAS, "REMUNERAÇÃO", "SITUAÇÃO"}
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


@dataclass
class Registro:
    linha: int
    tipo: str
    dados: dict
    avisos: list


def texto(valor):
    return "" if valor is None else str(valor).strip()


def chave_cargo(valor):
    normalizado = unicodedata.normalize("NFD", texto(valor).casefold())
    sem_acentos = "".join(c for c in normalizado if not unicodedata.combining(c))
    com_hifen = re.sub(r"\s*[-‐‑–—]\s*", "-", sem_acentos)
    return " ".join(com_hifen.split())


def carregar_cargos(conteudo=None):
    arquivo = RECURSOS / "LISTA DE CARGOS.xlsx"
    if conteudo is None and not arquivo.is_file():
        raise ValueError("Carregue a lista de cargos nos arquivos de apoio.")
    with (BytesIO(conteudo) if conteudo is not None else arquivo.open("rb")) as entrada:
        livro = load_workbook(entrada, read_only=True, data_only=True)
        try:
            if "CARGOS" not in livro:
                raise ValueError("A lista de cargos precisa ter a aba CARGOS.")
            linhas = list(livro["CARGOS"].values)
        finally:
            livro.close()
    if not linhas or texto(linhas[0][0]).upper() != "CARGO":
        raise ValueError("A lista de cargos precisa ter o cabeçalho CARGO na célula A1.")
    cargos = {}
    for linha in linhas[1:]:
        cargo = texto(linha[0])
        if cargo:
            cargos.setdefault(chave_cargo(cargo), cargo)
    if not cargos:
        raise ValueError("A lista de cargos está vazia.")
    return cargos


def data(valor):
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    for formato in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(texto(valor), formato).date()
        except ValueError:
            pass
    raise ValueError("data inválida")


def identificador(valor, tamanho):
    codigo = re.sub(r"[.\-\s]", "", texto(valor))
    if not codigo.isascii() or not codigo.isdigit() or len(codigo) > tamanho:
        raise ValueError("formato inválido")
    return codigo.zfill(tamanho)


def dinheiro(valor):
    raw = texto(valor).removeprefix("R$").strip()
    if "," in raw:
        raw = raw.replace(".", "").replace(",", ".")
    try:
        quantia = Decimal(raw)
        if quantia.is_finite() and quantia >= 0:
            return f"{quantia:,.2f}".translate(str.maketrans(",.", ".,"))
    except InvalidOperation:
        pass
    raise ValueError("formato inválido")


def preparar(linha, valores, cargos):
    tipo = texto(valores["SITUAÇÃO"]).upper()
    if tipo not in TIPOS:
        raise ValueError("SITUAÇÃO deve ser NOVO CONTRATO ou PRORROGAÇÃO")
    colunas = CAMPOS if tipo == "NOVO CONTRATO" else ("Nº PROCESSO", "NOME", "CPF", "CARGO")
    dados = {}
    erros = []
    for coluna in colunas:
        valor = ORGAO if coluna == "ORGAO" else texto(valores[coluna])
        if not valor:
            erros.append(f"{coluna} vazio")
        elif coluna == "CARGO":
            cargo_oficial = cargos.get(chave_cargo(valor))
            if cargo_oficial is None:
                erros.append(f'Cargo fora da lista oficial: "{valor}"')
            else:
                valor = cargo_oficial
        elif coluna in ("CPF", "CEP"):
            try:
                valor = identificador(valor, 11 if coluna == "CPF" else 8)
            except ValueError:
                erros.append(f"{coluna} com formato inválido")
        dados[CAMPOS[coluna]] = valor
    datas = {}
    for coluna in DATAS:
        try:
            datas[coluna] = data(valores[coluna])
        except ValueError:
            erros.append(f"{coluna} com data inválida")
    if tipo == "NOVO CONTRATO":
        try:
            dados["REMUNERACAO"] = dinheiro(valores["REMUNERAÇÃO"])
        except ValueError:
            erros.append("REMUNERAÇÃO com formato inválido")
    if erros:
        raise ValueError(" / ".join(erros))
    data_termo, inicio, fim = (datas[c] for c in DATAS)
    if fim < inicio:
        raise ValueError("TÉRMINO anterior ao INÍCIO")
    avisos = []
    if data_termo != inicio:
        avisos.append("DATA_INICIO difere de INÍCIO")
    vigencia = texto(valores["VIGÊNCIA"])
    if vigencia or tipo == "NOVO CONTRATO":
        if not vigencia.isascii() or not vigencia.isdigit() or int(vigencia) <= 0:
            raise ValueError("VIGÊNCIA deve ser um número inteiro positivo")
        if int(vigencia) != (fim - inicio).days + 1:
            avisos.append("VIGÊNCIA difere do total de dias entre INÍCIO e TÉRMINO")
    chaves = (
        ("DATA_TERMO", "INICIO", "TERMINO") if tipo == "NOVO CONTRATO"
        else ("DATA_PRORROGACAO", "INICIO_PRORROGACAO", "TERMINO_PRORROGACAO")
    )
    dados.update(zip(chaves, (d.strftime("%d/%m/%Y") for d in (data_termo, inicio, fim))))
    return Registro(linha, tipo, dados, avisos)


def ler_planilha(arquivo, aba=None, lista_cargos=None):
    livro = load_workbook(arquivo, read_only=True, data_only=True)
    opcoes = {}
    try:
        for folha in livro:
            cabecalho = list(folha.iter_rows(min_row=1, max_row=1, values_only=True))
            primeira = cabecalho[0] if cabecalho else ()
            nomes = [texto(c).upper() for c in primeira]
            if COLUNAS.issubset(nomes) and all(nomes.count(c) == 1 for c in COLUNAS):
                opcoes[folha.title] = nomes
        if not opcoes:
            raise ValueError("Não achei uma aba com os cabeçalhos da planilha original na primeira linha.")
        if aba is None:
            return list(opcoes)
        if aba not in opcoes:
            raise ValueError("Selecione uma aba compatível.")
        cargos = carregar_cargos(lista_cargos)
        registros, erros = [], []
        for linha, itens in enumerate(livro[aba].values, 1):
            if linha == 1 or not any(texto(v) for v in itens):
                continue
            valores = dict(zip(opcoes[aba], itens))
            try:
                registros.append(preparar(linha, valores, cargos))
            except ValueError as erro:
                erros.append((linha, texto(valores["SITUAÇÃO"]), str(erro)))
        repeticoes = Counter((r.tipo, r.dados["NUMERO_PROCESSO"]) for r in registros)
        for r in registros:
            if repeticoes[r.tipo, r.dados["NUMERO_PROCESSO"]] > 1:
                r.avisos.append("Nº PROCESSO repetido neste tipo de termo")
        return registros, erros
    finally:
        livro.close()


def nome_seguro(valor):
    nome = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "-", valor).strip(" .")
    reservados = {"CON", "PRN", "AUX", "NUL", *(f"{p}{i}" for p in ("COM", "LPT") for i in range(1, 10))}
    return f"_{nome}" if nome.split(".")[0].upper() in reservados else nome


def gerar_documento(tipo, dados, destino, modelo_enviado=None):
    origem = RECURSOS / "modelos" / f"Modelo - {TIPOS[tipo]}.docx"
    fonte = origem if modelo_enviado is None else BytesIO(modelo_enviado)
    with ZipFile(fonte) as modelo, ZipFile(destino, "w") as saida:
        for item in modelo.infolist():
            conteudo = modelo.read(item)
            if item.filename == "word/document.xml":
                raiz = etree.fromstring(conteudo)
                campos = list(raiz.iter(W + "fldSimple"))
                if not campos:
                    raise ValueError("O modelo Word está sem campos de mala direta.")
                for campo in campos:
                    instrucao = campo.get(W + "instr", "").split()
                    if len(instrucao) != 2 or instrucao[0] != "MERGEFIELD":
                        continue
                    chave = instrucao[1]
                    trecho = campo.find(W + "r")
                    trecho.find(W + "t").text = dados[chave]
                    campo.getparent().replace(campo, trecho)
                conteudo = etree.tostring(raiz)
            saida.writestr(item, conteudo)


def converter_pdf(pasta, quantidade):
    if sys.platform != "win32":
        converter_pdf_libreoffice(pasta)
        return
    try:
        resultado = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
             "-File", str(PASTA / "Exportar PDF.ps1"), str(pasta.resolve())],
            capture_output=True, text=True, errors="replace",
            creationflags=subprocess.CREATE_NO_WINDOW, timeout=45 + 12 * quantidade,
        )
    except subprocess.TimeoutExpired as erro:
        raise RuntimeError("O Word não respondeu. Abra o Microsoft Word, conclua avisos de configuração e tente novamente.") from erro
    if resultado.returncode:
        detalhe = resultado.stderr.strip()
        raise RuntimeError(f"Falha ao exportar os termos. Verifique se o Microsoft Word está instalado e configurado.\n{detalhe}")


def converter_pdf_libreoffice(pasta):
    executavel = shutil.which("soffice") or shutil.which("libreoffice")
    if executavel is None:
        raise RuntimeError("O LibreOffice Writer ainda não está disponível no servidor. Confira a instalação de packages.txt ou escolha o formato Word.")
    with TemporaryDirectory(prefix="mala-direta-office-") as perfil:
        for titulo in TIPOS.values():
            diretorio = pasta.resolve() / titulo
            arquivos = sorted(diretorio.glob("*.docx"))
            for inicio in range(0, len(arquivos), 50):
                lote = arquivos[inicio:inicio + 50]
                for arquivo in lote:
                    arquivo.with_suffix(".pdf").unlink(missing_ok=True)
                comando = [executavel, f"-env:UserInstallation={Path(perfil).as_uri()}",
                           "--headless", "--convert-to", "pdf:writer_pdf_Export",
                           "--outdir", str(diretorio), *map(str, lote)]
                try:
                    resultado = subprocess.run(comando, capture_output=True, timeout=45 + 12 * len(lote))
                except subprocess.TimeoutExpired as erro:
                    raise RuntimeError("O LibreOffice excedeu o tempo de exportação do lote.") from erro
                if resultado.returncode or any(not f.with_suffix(".pdf").is_file() for f in lote):
                    raise RuntimeError(f"O LibreOffice não conseguiu exportar todos os arquivos de {titulo}.")


def relatorio_pdf(arquivo, hospital, registros, erros):
    estilos = getSampleStyleSheet()
    total = Counter(r.tipo for r in registros)
    avisos = [(r.linha, r.tipo, "Incluído com aviso", " / ".join(r.avisos)) for r in registros if r.avisos]
    pendencias = avisos + [(linha, tipo, "Fora do lote", motivo) for linha, tipo, motivo in erros]
    itens = [
        Paragraph("Relatório de emissão de termos", estilos["Title"]),
        Paragraph(f"<b>Hospital</b> {escape(hospital)}", estilos["Normal"]),
        Paragraph(f"<b>Emissão</b> {datetime.now():%d/%m/%Y %H:%M}", estilos["Normal"]),
        Spacer(1, 14),
    ]
    resumo = Table([
        ["Termos de Compromisso", total["NOVO CONTRATO"]],
        ["Termos de Prorrogação", total["PRORROGAÇÃO"]],
        ["Total emitido", len(registros)],
        ["Emitidos com aviso", len(avisos)],
        ["Linhas fora do lote", len(erros)],
    ], colWidths=[390, 85], hAlign="LEFT")
    resumo.setStyle(TableStyle([
        ("ROWBACKGROUNDS", (0, 0), (-1, -1), [colors.HexColor("#EAF1F6"), colors.white]),
        ("ALIGN", (1, 0), (1, -1), "RIGHT"),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    itens.extend([resumo, Spacer(1, 12), Paragraph("Conferência das linhas", estilos["Heading2"])])
    if not pendencias:
        itens.append(Paragraph("Nenhum aviso ou impedimento registrado.", estilos["Normal"]))
    else:
        linhas = [["Linha", "Situação", "Resultado e motivo"]]
        for linha, tipo, estado, motivo in sorted(pendencias):
            linhas.append([
                linha, Paragraph(escape(tipo), estilos["BodyText"]),
                Paragraph(f"<b>{estado}</b><br/>{escape(motivo)}", estilos["BodyText"]),
            ])
        tabela = Table(linhas, colWidths=[43, 128, 304], hAlign="LEFT", repeatRows=1)
        tabela.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#234C68")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.HexColor("#EAF1F6"), colors.white]),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
        ]))
        itens.append(tabela)
    SimpleDocTemplate(str(arquivo), pagesize=A4, leftMargin=55, rightMargin=55,
                      topMargin=52, bottomMargin=52, title="Relatório de emissão de termos").build(itens)


def caminho_disponivel(base, extensao, preparo, final):
    nome = f"{base}{extensao}"
    indice = 2
    while (preparo / nome).exists() or (final / nome).exists():
        nome = f"{base} ({indice}){extensao}"
        indice += 1
    return nome


def gerar_lote(registros, hospital, destino, formato="PDF", erros=(), modelos=None):
    hospital = nome_seguro(hospital)
    if not hospital:
        raise ValueError("Informe o nome do hospital.")
    if not registros:
        raise ValueError("Nenhum registro para gerar.")
    destino = Path(destino)
    temporaria = destino / f'.mala-direta-{uuid4().hex}'
    temporaria.mkdir()
    final = destino / hospital
    preparados = []
    publicados = []
    try:
        extensao = ".pdf" if formato == "PDF" else ".docx"
        for r in registros:
            pasta_tipo = temporaria / TIPOS[r.tipo]
            pasta_tipo.mkdir(exist_ok=True)
            base = nome_seguro(f'{r.dados["NOME"]} - {r.dados["CARGO"]}')
            pasta_final = final / TIPOS[r.tipo]
            nome_saida = caminho_disponivel(base, extensao, pasta_tipo, pasta_final)
            arquivo = pasta_tipo / nome_saida
            word = arquivo.with_suffix(".docx")
            gerar_documento(r.tipo, r.dados, word, modelos.get(r.tipo) if modelos else None)
            if formato == "PDF":
                # Reserva o nome de saída antes de exportar os documentos em lote.
                arquivo.touch()
            preparados.append((arquivo, pasta_final / nome_saida))
        if formato == "PDF":
            converter_pdf(temporaria, len(registros))
            for arquivo, _ in preparados:
                with arquivo.open("rb") as saida_pdf:
                    if saida_pdf.read(5) != b"%PDF-":
                        raise ValueError("O conversor não gerou todos os PDFs do lote.")
                arquivo.with_suffix(".docx").unlink()
        nome_relatorio = caminho_disponivel("Relatório do lote", ".pdf", temporaria, final)
        relatorio = temporaria / nome_relatorio
        relatorio_pdf(relatorio, hospital, registros, erros)
        preparados.append((relatorio, final / nome_relatorio))
        if not final.exists():
            temporaria.rename(final)
        else:
            for origem, alvo in preparados:
                alvo.parent.mkdir(exist_ok=True)
                with alvo.open("xb") as saida:
                    publicados.append(alvo)
                    with origem.open("rb") as entrada:
                        shutil.copyfileobj(entrada, saida)
    except Exception:
        for arquivo in publicados:
            arquivo.unlink()
        raise
    finally:
        if temporaria.exists():
            shutil.rmtree(temporaria)
    return final
