# Conversor de Processos para Markdown

**Criado por Adriano Higino Freire** · uso livre e gratuito ([Licença MIT](LICENSE))

Programa para Windows que converte todos os arquivos de um processo em arquivos de texto **Markdown (.md)**, prontos para serem anexados a um Projeto do Claude ou de outra inteligência artificial.

## ⬇️ Download

**[Baixar a versão mais recente](../../releases/latest)** — arquivo `ConversorProcessos_vX.X.zip`

Apresentação completa do programa: [docs/Conversor_de_Processos_Apresentacao.pdf](docs/Conversor_de_Processos_Apresentacao.pdf)

## O que ele faz

| Na pasta do processo | O que o programa faz |
|---|---|
| PDF com texto (peças digitais) | Extrai o texto exato, mantendo títulos e tabelas |
| PDF escaneado ou "impresso como imagem" | Lê as páginas por OCR em português |
| Word, PowerPoint, HTML | Extrai o texto, inclusive o de imagens coladas no documento |
| Planilhas (XLSX, XLS, ODS, CSV) | Converte cada aba em tabela de texto |
| Imagens (JPG, PNG, TIFF etc.) | Lê o texto por OCR |
| Arquivos .zip (inclusive .zip dentro de .zip) | Descompacta automaticamente e converte o conteúdo |
| Subpastas; arquivos .md, .txt e outros | Percorre as subpastas; copia os demais arquivos sem alteração |
| Arquivos .rar e .7z | Não são abertos: extraia-os antes |

A conversão é feita **inteiramente no seu computador**: os documentos não são enviados para nenhum lugar.

![Tela do programa](docs/tela.png)

## Instalação (Windows)

1. Baixe o `.zip` da [versão mais recente](../../releases/latest) e extraia (botão direito > **Extrair tudo**).
2. Dê dois cliques em **INSTALAR.bat**. Se o Windows mostrar "O Windows protegeu o computador", clique em **Mais informações** > **Executar assim mesmo**.
3. O instalador baixa o que faltar (Python, Tesseract OCR e o modelo de português de alta precisão). Na primeira vez leva de 10 a 30 minutos. Se já houver uma versão instalada, ele apenas atualiza.
4. Use o atalho **Conversor de Processos** na Área de Trabalho.

## Como usar

1. Em **Pasta com os arquivos do processo**, escolha a pasta com os documentos originais.
2. Em **Salvar os arquivos convertidos em**, escolha a pasta de destino (uma para cada processo).
3. Clique em **Converter** e acompanhe a barra de progresso.

### Como ficam os nomes

O nome original é mantido, só a extensão muda para `.md`. A numeração do SEI é preservada:

| Pasta de origem | Pasta de destino |
|---|---|
| `[1] Requerimento.pdf` | `[1] Requerimento.md` |
| `[2] Documentos pessoais.zip` › `RG.pdf`, `Comprovante.jpg`, `[7] Certidão.pdf` | `[2.1] Documentos pessoais - RG.md`, `[2.2] ... - Comprovante.md`, `[2.7] ... - Certidão.md` |
| `[3] Contrato.zip` (com um só arquivo) › `Contrato assinado.pdf` | `[3] Contrato - Contrato assinado.md` |
| `anexos.zip` (sem número) › `Laudo.pdf` | `anexos - [1] Laudo.md` |
| `Nota.docx` (sem número) | `Nota.md` |

Processo baixado em `.zip` do SEI: extraia o `.zip` do processo e escolha a pasta extraída como origem.

## Conferências necessárias

O OCR funciona como uma pessoa lendo a letra de outra: quase sempre entende, mas pode trocar caracteres parecidos (um "1" por um "7", "rn" por "m", "II" por "Il"). Dados que vão entrar literalmente numa minuta (números, valores, nomes, CPF/CNPJ, datas) devem ser conferidos no documento original. O arquivo `00 INDICE.md` informa quais arquivos passaram por OCR.

## Onde anexar os .md

Anexe os arquivos no **Projeto** da IA (base de conhecimento), e não diretamente no prompt. No Projeto, quando o volume é grande, a IA usa busca automática (RAG) para encontrar os trechos relevantes.

## Componentes utilizados

Todos gratuitos e de código aberto: [Python](https://www.python.org), [Tesseract OCR](https://github.com/tesseract-ocr/tesseract), [Docling](https://github.com/docling-project/docling) (IBM Research, Linux Foundation), pandas, openpyxl, xlrd, odfpy, tabulate e pywin32.

## Licença

Uso livre e gratuito, inclusive para copiar, modificar e distribuir, mantendo o aviso de autoria. Veja [LICENSE](LICENSE). O programa é fornecido sem garantias: confira sempre o texto convertido antes de usá-lo em peças ou minutas.
