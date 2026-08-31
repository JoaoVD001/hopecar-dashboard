<img src="assets/logo.png" alt="HopeCar" width="90" />

# HopeCar Dashboard

Dashboard em Streamlit com os indicadores semanais da operação do
**HopeCar** (transporte por aplicativo), montado pro parceiro acompanhar
sem precisar entrar no painel admin.

Você exporta os relatórios Excel do painel admin toda semana, solta na
pasta do Google Drive, e o dashboard busca tudo sozinho, sem passo
manual no meio, sem planilha pra montar.

*Nos prints abaixo, valores e números foram removidos por serem dados sensíveis da operação.*

## O que tem no dashboard

5 abas, cada uma puxando de um ou mais relatórios do painel admin.

### Visão Geral

Total de solicitações, faturamento, km rodados, solicitações por filial, status das corridas e a evolução ao longo da semana.

![Aba Visão Geral](assets/preview_visao_geral.jpg)

### Prestadores

% de aceite e recusa dos prestadores (geral e por prestador), ranking de performance e lista de prestadores inativos.

![Aba Prestadores](assets/preview_prestadores.jpg)

### Operação

Corridas bem e mal sucedidas, faturamento das corridas finalizadas, cancelamentos por motivo e corridas com valor acima do estimado.

![Aba Operação](assets/preview_operacao.jpg)

### Clientes

Novos cadastros por dia, por cidade (com mapa) e por horário do dia, além do funil de ativação de clientes novos.

![Aba Clientes](assets/preview_clientes.jpg)

### Eficiência

Tempo médio entre a criação e o início da solicitação, com a evolução na semana e a distribuição desse tempo.

![Aba Eficiência](assets/preview_eficiencia.jpg)

Outros recursos:
- **Seletor de semana**: dá pra voltar e ver qualquer semana já exportada, não só a mais recente
- **Login por senha**: link semi-privado pro parceiro
- Tema visual na identidade do HopeCar (fundo escuro + laranja)

## Como funciona por trás

1. Toda semana, você exporta os relatórios Excel no painel admin (isso continua manual, o sistema não tem API pública).
2. O Google Drive Desktop sincroniza os arquivos automaticamente pra
   pasta `HopeCar_Relatórios`.
3. O dashboard identifica cada relatório pelo prefixo no nome do
   arquivo (ex: `sol_solicitacoes_2026-08-30.xlsx`) e busca o mais
   recente de cada tipo direto pela API do Google Drive, sem passo
   manual no meio.

**Convenção da semana**: a semana sempre fecha de segunda a domingo. A
data no nome do arquivo é sempre a do **domingo** (data de fechamento),
não a data em que você exportou. Ex: pra semana de 24/08 (segunda) a
30/08 (domingo), todos os arquivos levam `2026-08-30` no nome.

### Relatórios usados hoje

| Prefixo | Relatório no painel admin |
|---|---|
| `sol_` | Solicitações |
| `as_` | Análise de Solicitações (aceite/recusa) |
| `07_` | Performance de Motoristas |
| `24_` | Relações de Preços e Datas |
| `02_` | Cancelamentos Prestadores |
| `43_` | Cancelamentos Clientes |
| `47_` | Solicitações mal sucedidas |
| `03_` | Valor maior que estimado |
| `04_` | Prestadores não atuantes |
| `15_` | Cadastros de Clientes |
| `16_` | Cadastro de Clientes Qualitativo |

## Rodando localmente

### Passo 1: Conta de serviço do Google (uma vez só)

1. Acesse https://console.cloud.google.com/ e crie um projeto (ou use um existente).
2. Ative a **Google Drive API** em "APIs e serviços > Biblioteca".
3. Vá em "APIs e serviços > Credenciais" → "Criar credenciais" → "Conta de serviço".
4. Na conta de serviço criada, aba "Chaves" → "Adicionar chave" → "Criar nova chave" → formato **JSON**.
5. Copie o `client_email` desse JSON (algo como `nome@projeto.iam.gserviceaccount.com`).
6. No Google Drive, compartilhe a pasta `HopeCar_Relatórios` com esse email, como **Leitor**.

### Passo 2: Secrets

1. Copie `.streamlit/secrets.toml.example` para `.streamlit/secrets.toml`.
2. Preencha `dashboard_password` com a senha do parceiro.
3. Preencha `drive_folder_id` (o trecho da URL da pasta no Drive depois de `/folders/`).
4. Preencha o bloco `[gcp_service_account]` com os dados do JSON baixado no Passo 1.

### Passo 3: Rodar

```bash
python -m venv .venv
.venv\Scripts\activate        # Windows
pip install -r requirements.txt
streamlit run app.py
```

## Publicar (gratuito) no Streamlit Community Cloud

1. Suba este projeto pro GitHub. O `.gitignore` já impede o `secrets.toml` real e a `sample_data/` de irem junto.
2. Acesse https://share.streamlit.io/, conecte sua conta GitHub e selecione o repositório.
3. Em "Advanced settings → Secrets", cole o conteúdo do seu `secrets.toml` real (fica seguro lá, fora do GitHub).
4. Publique. Você recebe um link fixo pra compartilhar com o parceiro.

## Stack

Python · [Streamlit](https://streamlit.io) · [Pandas](https://pandas.pydata.org) · [Plotly](https://plotly.com/python/) · Google Drive API · [Nominatim/OpenStreetMap](https://nominatim.org) (geocodificação do mapa)
