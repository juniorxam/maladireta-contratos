from hashlib import sha256
from io import BytesIO
from pathlib import Path
import shutil
import tempfile
from uuid import uuid4
from zipfile import ZIP_DEFLATED, ZipFile

import streamlit as st

from mala_direta import RECURSOS, TIPOS, gerar_lote, ler_planilha, nome_seguro


st.set_page_config(page_title="Mala Direta Hospitalar", page_icon="📄", layout="wide")
st.markdown("""
<style>
.block-container {max-width:1150px;padding-top:2.4rem;padding-bottom:3rem}
.hero {background:linear-gradient(115deg,#143b34,#19584b);color:#fff;
       border-radius:1.35rem;padding:2rem 2.3rem;margin-bottom:1.3rem}
.hero h1 {color:#fff;font-size:clamp(1.85rem,4vw,2.75rem);padding:0;margin:0}
.hero p {color:#d7ebe5;font-size:1rem;margin:.55rem 0 0}
[data-testid="stMetric"] {background:#fff;border:1px solid #dce8e4;
       border-radius:1rem;padding:.85rem 1rem}
[data-testid="stFileUploaderDropzone"] {border:1px dashed #96b4aa;border-radius:.7rem}
[data-testid="stTabs"] button {font-weight:650}
</style>
<div class="hero"><h1>Mala Direta Hospitalar</h1>
<p>Emissão de termos de compromisso e prorrogação · Secretaria da Saúde</p></div>
""", unsafe_allow_html=True)


def compactar(registros, hospital, formato, erros=(), modelos=None):
    temporaria = Path(tempfile.gettempdir()) / f"mala-direta-{uuid4().hex}"
    temporaria.mkdir()
    try:
        lote = gerar_lote(registros, hospital, temporaria, formato, erros, modelos)
        dados = BytesIO()
        with ZipFile(dados, "w", ZIP_DEFLATED) as zip_lote:
            for arquivo in sorted(lote.rglob("*")):
                if arquivo.is_file():
                    zip_lote.write(arquivo, arquivo.relative_to(temporaria).as_posix())
        return dados.getvalue(), f"{lote.name}.zip"
    finally:
        shutil.rmtree(temporaria)


def baixar_lote(grupo, chave):
    armazenado = st.session_state.get(grupo)
    if armazenado and armazenado[0] == chave:
        _, conteudo, arquivo = armazenado
        st.success("Lote pronto para baixar.")
        st.download_button("Baixar lote ZIP", conteudo, arquivo, "application/zip", key=f"baixar_{grupo}")


def detalhes(registros, erros):
    linhas = [
        {"Linha": r.linha, "Situação": r.tipo, "Conferência": "Com aviso" if r.avisos else "Pronto",
         "Detalhe": " / ".join(r.avisos) if r.avisos else ""}
        for r in registros
    ]
    linhas.extend({"Linha": linha, "Situação": tipo, "Conferência": "Impedido", "Detalhe": motivo}
                  for linha, tipo, motivo in erros)
    return sorted(linhas, key=lambda item: item["Linha"])


def arquivos_de_apoio():
    falta_lista = not (RECURSOS / "LISTA DE CARGOS.xlsx").is_file()
    faltam_modelos = {tipo: titulo for tipo, titulo in TIPOS.items()
                      if not (RECURSOS / "modelos" / f"Modelo - {titulo}.docx").is_file()}
    lista, modelos = None, {}
    if falta_lista or faltam_modelos:
        with st.expander("Arquivos de apoio", expanded=True):
            if falta_lista:
                arquivo = st.file_uploader("Lista oficial de cargos (.xlsx)", type=["xlsx"], key="lista_cargos")
                if arquivo:
                    lista = arquivo.getvalue()
            if faltam_modelos:
                st.caption("Use os modelos com campos de mala direta. Envie somente os modelos para os tipos de termo do lote.")
            for tipo, titulo in faltam_modelos.items():
                arquivo = st.file_uploader(f"Modelo de {titulo.removeprefix('Termo de ')} (.docx)",
                                           type=["docx"], key=f"modelo_{tipo}")
                if arquivo:
                    modelos[tipo] = arquivo.getvalue()
    return lista, modelos, falta_lista and lista is None, faltam_modelos


def emissao():
    with st.container(border=True):
        st.subheader("Planilha do hospital")
        esquerda, direita = st.columns([2, 1])
        hospital = esquerda.text_input("Nome do hospital", placeholder="Ex. Hospital Regional")
        formato = direita.selectbox("Formato dos termos", ["PDF", "Word"])
        arquivo = st.file_uploader("Selecione a planilha do hospital", type=["xlsx"], max_upload_size=15)
    lista, modelos, falta_lista, faltam_modelos = arquivos_de_apoio()
    if arquivo is None:
        st.session_state.pop("lote", None)
        return
    if falta_lista:
        st.session_state.pop("lote", None)
        st.info("Envie a lista oficial de cargos em Arquivos de apoio para conferir a planilha.")
        return
    dados = arquivo.getvalue()
    try:
        abas = ler_planilha(BytesIO(dados))
        aba = st.selectbox("Aba da planilha", abas)
        registros, erros = ler_planilha(BytesIO(dados), aba, lista)
    except Exception as erro:
        st.session_state.pop("lote", None)
        st.error(f"Não foi possível conferir a planilha. {erro}")
        return
    st.subheader("Conferência do lote")
    avisos = sum(bool(r.avisos) for r in registros)
    contagens = [sum(r.tipo == tipo for r in registros) for tipo in TIPOS]
    for coluna, rotulo, valor in zip(
        st.columns(4), ["Compromissos", "Prorrogações", "Com aviso", "Impedidos"], [*contagens, avisos, len(erros)]
    ):
        coluna.metric(rotulo, valor)
    linhas = detalhes(registros, erros)
    if linhas:
        filtro = st.radio("Exibir linhas", ["Todas", "Com aviso", "Impedido"], horizontal=True)
        selecionadas = [item for item in linhas if filtro == "Todas" or item["Conferência"] == filtro]
        if selecionadas:
            st.dataframe(selecionadas, hide_index=True, width="stretch",
                         column_config={"Linha": st.column_config.NumberColumn(format="%d")})
        else:
            st.info("Nenhuma linha nessa situação.")
    else:
        st.info("A aba selecionada está vazia.")
    faltam = [titulo for tipo, titulo in faltam_modelos.items()
              if tipo not in modelos and any(r.tipo == tipo for r in registros)]
    if faltam:
        st.info("Envie os modelos necessários para este lote em Arquivos de apoio. " + ", ".join(faltam) + ".")
    chave = (sha256(dados).digest(), aba, hospital, formato,
             tuple((tipo, sha256(conteudo).digest()) for tipo, conteudo in modelos.items()),
             repr([(r.linha, r.tipo, r.dados, r.avisos) for r in registros]), repr(erros))
    if st.session_state.get("lote", (None,))[0] != chave:
        st.session_state.pop("lote", None)
    confirmado = True
    if avisos or erros:
        confirmado = st.checkbox(f"Incluir {avisos} linha(s) com aviso e deixar {len(erros)} linha(s) impedida(s) fora do lote.",
                                 key=f"confirmar_{sha256(repr(chave).encode()).hexdigest()}")
    if st.button("Gerar termos e relatório", type="primary",
                 disabled=not (nome_seguro(hospital) and registros and confirmado and not faltam)):
        try:
            with st.spinner("Gerando os termos e o relatório…"):
                conteudo, nome = compactar(registros, hospital, formato, erros, modelos)
            st.session_state["lote"] = (chave, conteudo, nome)
        except Exception as erro:
            st.session_state.pop("lote", None)
            st.error(str(erro))
    baixar_lote("lote", chave)


emissao()
