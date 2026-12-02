# Mala Direta Hospitalar

Aplicação Streamlit para gerar termos de compromisso e prorrogação por hospital. O aplicativo lê a planilha Excel, confere cargos e datas, separa os documentos por situação e disponibiliza um ZIP com os termos e o relatório de emissão.

## Executar no Windows

1. Instale Python 3.10 ou superior.
2. No pacote local, abra **Abrir Mala Direta.bat**. O atalho instala as dependências na primeira execução e abre o aplicativo no navegador.
3. Para executar a partir do clone, instale as dependências com `py -3 -m pip install -r requirements.txt` e inicie com `py -3 -m streamlit run app.py`.

O servidor fica disponível apenas neste computador. O formato **PDF** usa a instalação local do Microsoft Word para converter os termos. O formato **Word** gera DOCX e também inclui o relatório em PDF.

## Modelos e lista de cargos

O repositório e o pacote para Windows já incluem a lista de cargos e os dois modelos. O aplicativo os carrega automaticamente da pasta abaixo. A equipe só precisa selecionar a planilha do hospital.

```text
recursos/
  LISTA DE CARGOS.xlsx
  modelos/
    Modelo - Termo de Compromisso.docx
    Modelo - Termo de Prorrogação.docx
```

A lista de cargos usa a aba **CARGOS** e o cabeçalho **CARGO** em A1. Os modelos usam os campos de mala direta do aplicativo original. Guarde as planilhas dos hospitais e os documentos emitidos fora do repositório público.

## Gerar um lote

Informe o hospital, carregue a planilha Excel e escolha a aba. Confira as linhas com avisos e impedimentos antes de gerar. O ZIP contém uma pasta com o nome do hospital, os termos nomeados como **Nome do servidor - Cargo** e o **Relatório do lote.pdf**.

Se a pasta de recursos não estiver disponível, a seção **Arquivos de apoio** permite enviar a lista oficial e os modelos necessários na própria interface. Os envios são usados na sessão atual. Use os modelos com campos de mala direta deste repositório.

## Executar em Linux ou no Streamlit Community Cloud

O formato PDF usa o LibreOffice Writer em modo headless. No Community Cloud, o arquivo `packages.txt` declara o Writer e as fontes usadas na conversão. Em um servidor Debian fora do Community Cloud, instale os pacotes listados antes de iniciar o aplicativo.
