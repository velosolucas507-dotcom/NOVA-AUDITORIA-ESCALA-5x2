# Auditor 5x2 — versão 0.2.0

Aplicativo web para importar a planilha padrão de escala 5x2, auditar os registros e gerar Excel e PDF de conferência.

## Executar localmente

```bash
python -m venv .venv
# Windows
.venv\\Scripts\\activate
# macOS/Linux
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

## Publicar gratuitamente

1. Crie um repositório GitHub e envie `app.py` e `requirements.txt`.
2. Acesse https://share.streamlit.io/ e conecte o GitHub.
3. Selecione o repositório, branch `main` e arquivo principal `app.py`.
4. Publique. O Streamlit Community Cloud fornece endereço `*.streamlit.app`, acessível por celular e computador.

## Modelo de entrada reconhecido

- Aba: `Escala 5x2`.
- Código e colaborador: colunas A e B.
- Cabeçalhos e datas: linha 6.
- Transição 6x1: E:L.
- Semanas 5x2: N:T, V:AB, AD:AJ e AL:AR.
- Folga fixa: célula `FOLGA` com preenchimento amarelo `#FFFF00`.
- Fechamentos: texto `FECHADO` no cabeçalho da data; datas adicionais podem ser cadastradas na interface.

## Regras incluídas nesta versão

- Limite semanal configurável (padrão 42h).
- Jornadas de 08:24 e 08:48 contabilizadas por sua duração real.
- Domingo `TRABALHANDO` contabilizado como 6h (configurável).
- Referência de 4 jornadas 08:48 em semanas sem fechamento; 3 quando há fechamento e a folga fixa não coincide com ele; 4 quando coincide.
- Folga fixa predominante identificada pelas marcações amarelas e comparação por semana.
- Folga variável antes da folga fixa.
- Sequência de até 5 dias no 5x2 e regra de transição 6x1.
- Jornada em dia de loja fechada.
- Células vazias, textos não reconhecidos, férias e alerta de aprendiz.
- Exportação Excel com aba `AUDITORIA - CORREÇÕES` e PDF de ocorrências.

## Homologação

O arquivo auditado de José de Freitas é a referência de comparação. O teste de homologação deve conferir os totais esperados: 52 desvios de folga fixa; 2 sequências acima de cinco dias; 4 semanas acima de 42h; 4 ocorrências de folga variável antes da fixa; 4 falhas de compensação dominical; 8 jornadas em dias fechados; e 9 células vazias em dias normais. Diferenças devem ser investigadas, não corrigidas por ajuste artificial de contagem.

## Limitações e segurança

- A identificação de aprendiz depende do texto da função/nome; o modelo de referência não contém aprendiz identificado.
- Férias são sinalizadas, mas o tratamento legal/contratual deve ser conferido por pessoa responsável.
- O sistema não altera horários nem folgas automaticamente.
- Esta versão não possui autenticação, histórico nem banco de dados. Evite publicar planilhas com dados pessoais em ambiente público sem definir controles de acesso e política de privacidade.
- A auditoria é apoio operacional, não parecer jurídico. Regras legais dependem da categoria, contrato e instrumentos coletivos aplicáveis.

## Teste de referência local

Coloque uma cópia da planilha original de homologação na pasta com o nome `Eescala 5x2 - Jose de Freitas.xlsx` e execute:

```bash
python test_reference.py
```

O teste confere os totais da planilha auditada de referência. A planilha de exemplo não é incluída no pacote para evitar distribuir dados de colaboradores.
