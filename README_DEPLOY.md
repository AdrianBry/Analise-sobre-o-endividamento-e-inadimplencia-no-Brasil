# Publicação na Render — Análise do Endividamento e Inadimplência

## Arquitetura

O projeto utiliza o próprio Streamlit como servidor web. Não é necessário adicionar Flask.
O dashboard principal está em `dashboard/dashboard.py`.

## Executar localmente

Requer Python 3.11.11.

### Windows (PowerShell)

```powershell
py -3.11 -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
streamlit run dashboard/dashboard.py
```

### Linux/macOS

```bash
python3.11 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
pip install -r requirements.txt
streamlit run dashboard/dashboard.py
```

## Publicar na Render

1. Envie o conteúdo desta pasta para a raiz de um repositório GitHub.
2. Na Render, selecione **New + → Blueprint** e conecte o repositório; ou crie um **Web Service** manualmente.
3. Se criar manualmente, use:
   - Runtime: `Python 3`
   - Build Command: `pip install -r requirements.txt`
   - Start Command: `streamlit run dashboard/dashboard.py --server.address 0.0.0.0 --server.port $PORT --server.headless true`
   - Plan: `Free` para o primeiro teste.
4. Se usar Blueprint, a Render lerá as configurações de `render.yaml`.
5. Aguarde o deploy e teste as três seções do dashboard: Inadimplência, PEIC e Serasa.

O arquivo `.python-version` fixa Python 3.11.11 para reduzir diferenças entre o ambiente local e a hospedagem.

## Estrutura de dados

As pastas `Análise Inadimplência`, `Análise PEIC` e `Análise Serasa` foram mantidas. Os nomes das pastas de inadimplência e Serasa foram normalizados para UTF-8, pois o ZIP original armazenava sequências literais `#U00e1` e `#U00eancia` nos nomes. O dashboard procura os nomes com acentuação normal.

O módulo Serasa foi preservado: os dados que já estão declarados diretamente no código do dashboard continuam assim. Nenhuma integração com `serasa_dados.xlsx` foi introduzida.

## Observações importantes

- O deploy não executa novamente os scripts de análise; ele utiliza os arquivos e resultados que já estão no repositório.
- Arquivos incluídos no repositório são adequados para bases estáticas. Se futuramente usuários enviarem ou atualizarem planilhas pela aplicação, será necessário planejar armazenamento persistente ou externo.
- O plano gratuito da Render pode suspender o serviço após um período sem acessos, causando demora no primeiro carregamento seguinte.
- Não coloque senhas, tokens ou arquivos `.env` no repositório.
