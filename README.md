# ⬡ Unificador CD — Sistema de Alertas FIDC
> **Relatório e Detecção Estatística de Anomalias Financeiras (Z-Score)**  
> *Desenvolvido para a Controladoria e Gestão de Risco — Carmel Capital*

---

## 📋 Apresentação Geral

O **Unificador CD** é uma ferramenta corporativa em Python projetada para automatizar o processo de ETL (Extração, Transformação e Carga), análise de variação de risco e notificação diária de Fundos de Investimento em Direitos Creditórios (FIDCs) geridos pela **Carmel Capital**.

O sistema consolida diariamente dados financeiros brutos (especialmente da aba **CD** dos relatórios de controladoria), aplica o modelo estatístico do **Z-Score** para identificar anomalias ou oscilações atípicas em indicadores chave (KPIs), gera um relatório unificado em Excel e envia automaticamente um e-mail HTML altamente formatado e executivo para os gestores e analistas através do Microsoft Outlook.

O projeto dispõe tanto de uma interface de linha de comando (**CLI**) avançada quanto de uma interface gráfica do usuário (**GUI**) intuitiva em modo escuro, estando preparado para ser empacotado como um executável Windows (`.exe`) autônomo.

---

## 🎨 Principais Funcionalidades

*   **ETL Automatizado e Robusto**: Varre os arquivos gerenciais (formatos `.xlsx`, `.xlsb`, `.xlsm`) de dezenas de fundos estruturados no OneDrive da Carmel Capital, extraindo e tratando dados de datas (seriais e strings) e normalizando valores monetários.
*   **Motor de Alertas Estatísticos (Z-Score)**: Avalia o histórico diário de cada fundo (janela móvel de até 80 dias) e aplica o Z-Score para identificar comportamentos fora do padrão estatístico (limiar configurável, ex: $> 2.0$ desvios padrão).
*   **Relatório Executivo Unificado**: Consolida as bases de todos os fundos em um único arquivo mestre `global_cd.xlsx`.
*   **Notificação por E-mail Estilizada**: Constrói um painel HTML interativo contendo um sumário de oscilações e uma tabela pivô formatada com as regras de negócio:
    *   *Todos os fundos mapeados são exibidos* em ordem alfabética para conferência.
    *   Fundos com alertas mostram suas variações em destaque.
    *   Fundos saudáveis (sem anomalias detectadas) aparecem com colunas de indicadores em branco, reduzindo o ruído visual.
    *   Formatação monetária em pt_BR (ex: *"R$ 5,2 milhões"* em vez de números brutos) usando a biblioteca `humanize`.
*   **Integração Outlook Multithread**: Despacha e-mails corporativos via API COM (`win32com`) tratando concorrência e inicialização de threads de maneira robusta (`pythoncom.CoInitialize`).
*   **Interface Gráfica Premium (Tkinter)**: Janela de controle no estilo *dark mode* que exibe o status de última execução, log em tempo real com níveis coloridos de severidade, controle deslizante da janela de corte de alertas e botões para rodar testes individuais ou envios em lote.
*   **Persistência local (Metadata Store)**: Grava metadados da última execução, quantidade de alertas e data de envio de e-mails em formato JSON para exibição na GUI.

---

## 🧱 Arquitetura e Estrutura do Projeto

O sistema foi inteiramente refatorado seguindo boas práticas de desenvolvimento de software, aplicando o **Princípio da Responsabilidade Única (SRP)** e desacoplando a camada de interface da lógica de negócios e persistência.

```
UNIFICACAO_GERENCIAL/
│
├── core/                           # Núcleo da lógica de negócios (Services)
│   ├── __init__.py
│   ├── alert_engine.py             # Motor de cálculo estatístico (Z-Score e KPIs)
│   ├── config_manager.py           # Gerenciador de configurações e caminhos dinâmicos
│   ├── data_processor.py           # Pipeline de ETL e consolidação de planilhas
│   ├── email_builder.py            # Gerador do template HTML e formatação do e-mail
│   └── email_sender.py             # Interface COM com o Outlook para envio de e-mails
│
├── gui/                            # Camada de Interface Gráfica
│   ├── __init__.py
│   └── app.py                      # Aplicação Tkinter completa (Design Sleek Dark Mode)
│
├── persistence/                    # Camada de Persistência de Dados
│   ├── __init__.py
│   └── metadata_store.py           # Armazenamento e leitura de execuções (metadata.json)
│
├── testes/                         # Planilhas de simulação e validação
│   ├── global_cd_PL.xlsx
│   ├── global_cd_teste.xlsx
│   ├── global_cd_teste_2.xlsx
│   └── global_mec.xlsx
│
├── config.json                     # Mapeamento externo de pastas, arquivos e destinatários
├── config.py                       # Módulo de retrocompatibilidade (Bridge para config_manager)
├── data_loader.py                  # Biblioteca robusta de validação e leitura de CSV/Excel
├── main.py                         # Ponto de entrada do sistema (CLI / GUI Router)
├── requirements.txt                # Arquivo de dependências do Python
├── unificador_cd.py                # Módulo legado (versão original monolítica consolidada)
└── UnificadorCD.spec               # Configuração de build do PyInstaller para Windows .exe
```

---

## 📈 Os 4 Indicadores de Alerta (Z-Score)

O `AlertEngine` analisa diariamente 4 KPIs vitais de variação no comportamento dos FIDCs. O Z-Score calcula o desvio diário relativo à média histórica daquela série temporal. Os indicadores monitorados são:

1.  **Oscilação do PL (`pl_dia`)**: Identifica variações bruscas no Patrimônio Líquido consolidado em relação ao dia anterior (resgastes ou aportes massivos atípicos).
2.  **Despesas sobre PL Subordinado (`despesas_dia`)**: Monitora o peso das despesas e obrigações a pagar do fundo contra a fatia de cotas subordinadas (que absorvem o primeiro risco).
3.  **Subordinação Sênior (`subordinacao_sr_dia`)**: Flutuações anômalas na razão de proteção dada às cotas seniores pelo PL subordinado e mezanino.
4.  **Subordinação Mezanino (`subordinacao_mez_dia`)**: Flutuações na razão de subordinação do mezanino.

---

## ⚙️ Configuração (`config.json`)

Toda a dinâmica de pastas de rede e arquivos é configurada externamente em um arquivo `config.json`. Isso permite alterações sem necessidade de alterar o código-fonte ou recompilar o executável.

```json
{
  "paths": {
    "root_dir": "~/Carmel Capital/Arquivos - Documentos/00 - CARMEL ASSET",
    "relatorio_diario": "01 - OPERACIONAL/CONTROLADORIA/01 - Relatorios Diarios/Relatorios Diarios",
    "estoque": "01 - OPERACIONAL/CONTROLADORIA/Informacoes Gerenciais/Laminas",
    "feriados": "01 - OPERACIONAL/TECNOLOGIA/FERIADOS E CDI UNIFICADO.xlsx"
  },
  "arquivo_gerencial": {
    "ARIA": "ARIA FIDC.xlsb",
    "ATIVOS": "ATIVOS FIDC.xlsb",
    "AVANTI": "AVANTI FIDC.xlsb",
    ...
  },
  "laminas": {
    "AVANTI": "Avanti FIDC",
    "CARMEL FIC": "Carmel FIC FIDC",
    ...
  },
  "destinatarios": [
    "lucas@carmelcapital.com.br",
    "marcelo@carmelcapital.com.br",
    ...
  ]
}
```

*   `paths.root_dir`: Caminho raiz. Suporta `~/` que é expandido automaticamente para a pasta de usuário local do Windows (onde o OneDrive geralmente fica localizado).
*   `arquivo_gerencial`: Mapeia a sigla/chave do fundo para o respectivo nome de arquivo gerencial em formato `.xlsb`/`.xlsx`.
*   `laminas`: Diretórios contendo as fichas técnicas de estoque.
*   `destinatarios`: Lista de e-mails para envio oficial do relatório diário.

---

## 🚀 Instalação e Preparação

### Pré-requisitos
*   **Sistema Operacional**: Windows 10/11 (necessário para integração via win32com com o Outlook local).
*   **Python**: Versão 3.8 a 3.11 recomendada.
*   **Microsoft Outlook**: Instalado e com perfil configurado no Windows.

### Configurando o ambiente local
1.  Clone este repositório no diretório de trabalho local:
    ```bash
    git clone <url-do-repositorio>
    cd UNIFICACAO_GERENCIAL
    ```
2.  Crie e ative um ambiente virtual (opcional, mas recomendado):
    ```bash
    python -m venv venv
    venv\Scripts\activate
    ```
3.  Instale os pacotes necessários:
    ```bash
    pip install -r requirements.txt
    ```

---

## 💻 Instruções de Uso

O arquivo `main.py` gerencia o fluxo de trabalho e aceita diferentes parâmetros de execução.

### 🖥️ Modo GUI (Interface Gráfica)
Ideal para a operação diária manual da controladoria. Abre um painel interativo completo.
```bash
python main.py --gui
```
*   **Janela de Corte**: Filtra alertas exibidos no e-mail (ex. apenas variações ocorridas nos últimos $N$ dias).
*   **▶ Gerar Relatório**: Roda o pipeline completo de forma assíncrona (não trava a janela). Consolida os dados e recalcula o Z-Score.
*   **🧪 Testar**: Dispara um e-mail de validação apenas para o desenvolvedor cadastrado (`lucas@carmelcapital.com.br`), permitindo inspecionar o formato do e-mail antes do envio oficial.
*   **✉ Enviar para Todos**: Dispara o relatório consolidado de alertas para a lista de e-mails corporativos definida em `config.json`.
*   **Janela de Logs**: Monitora passo a passo o processo com carimbo de data/hora e cores de alerta para facilidade de diagnóstico.

### 📟 Modo CLI (Linha de Comando)
Ideal para automações, rotinas agendadas (Windows Task Scheduler) ou execuções rápidas pelo terminal.
```bash
# Executa o pipeline completo (consolida, analisa e envia e-mail com parâmetros padrão)
python main.py

# Parâmetros customizados
python main.py --dias-corte 14 --janela 90 --threshold 2.5 --sem-excel --sem-email
```

#### Argumentos disponíveis na CLI:
*   `--gui`: Abre a interface gráfica Tkinter.
*   `--dias-corte N`: Define a janela de dias retroativos de alertas que constarão no e-mail (padrão: 7).
*   `--janela N`: Define a quantidade de linhas históricas utilizadas para gerar a média e desvio padrão do Z-Score (padrão: 80).
*   `--threshold T`: Define o número de desvios padrão para considerar uma variação como anômala (padrão: 2.0).
*   `--sem-excel`: Pula a etapa de gravação do arquivo consolidado em disco.
*   `--sem-email`: Processa a lógica mas pula o envio de e-mail por Outlook (útil para testes de velocidade e integridade de dados).

---

## 📦 Empacotamento do Executável (`.exe`)

O projeto inclui o arquivo [UnificadorCD.spec](file:///c:/Users/deth_/Carmel%20Capital/TECNOLOGIA%20-%20Geral/DESENVOLVIMENTO/PYTHON/PROJETOS_EM_DESENVOLVIMENTO/UNIFICACAO_GERENCIAL/UnificadorCD.spec) pré-configurado para compilar a aplicação com todas as suas dependências em um único arquivo executável para facilitar a distribuição sem necessidade de instalar o Python nas máquinas dos usuários finais.

Para realizar o build:
1.  Instale o PyInstaller no seu ambiente virtual:
    ```bash
    pip install pyinstaller
    ```
2.  Execute o compilador através do arquivo `.spec`:
    ```bash
    pyinstaller UnificadorCD.spec
    ```
3.  O executável standalone será gerado na pasta `dist/UnificadorCD.exe`.
4.  Certifique-se de manter o arquivo `config.json` no mesmo diretório do arquivo `.exe` (ou ele utilizará valores padrões de fallback embutidos no build).

O arquivo spec já lida de forma automática com:
*   A inclusão dos arquivos de localização linguística em português da biblioteca `humanize` (`_MEIPASS`).
*   Injeção automática do argumento `--gui` quando executado em modo congelado (`sys.frozen`), garantindo que o usuário de Windows sempre abra a GUI ao dar duplo clique no executável.
*   Declaração explícita de submódulos dinâmicos do `win32com` e leitores do Pandas (`pyxlsb`, `xlrd`, `openpyxl`).
*   Exclusão de bibliotecas pesadas de ciência de dados não utilizadas (como `matplotlib` e `scipy`), otimizando o tamanho final do `.exe`.

---

## 🛡️ Melhores Práticas e Robustez Implementadas

*   **Evita Travamentos de UI (Background Threads)**: Na GUI, qualquer processamento de arquivos pesados ou disparo COM de e-mails roda em uma `threading.Thread` paralela. A interface do usuário permanece totalmente fluida e responsiva, reportando status via eventos periódicos controlados pelo loop `.after()` do Tkinter.
*   **Tratamento de Exceções de COM no Windows**: O uso do Outlook COM fora da Thread principal em Python exige o controle explícito de inicialização de portas COM do Windows. Isso é tratado de forma elegante na classe `EmailSender` com `pythoncom.CoInitialize()` e bloco `finally` garantindo o `pythoncom.CoUninitialize()`.
*   **Segurança de Dados Fiduciários**: O `config.json` desacopla credenciais e caminhos locais permitindo que diferentes analistas configurem seus próprios ambientes locais de forma isolada.
*   **Estabilidade de Leitura com Pandas**: O ETL lida automaticamente com erros comuns do Excel, como cabeçalhos promovidos incorretamente na aba CD, linhas vazias, e números de data em serial nativo do Excel.
