"""Homologação de referência contra a auditoria fornecida de José de Freitas."""
from pathlib import Path
from collections import Counter
from engine import audit_file

SOURCE = Path("Eescala 5x2 - Jose de Freitas.xlsx")
EXPECTED = {
    "Folga fixa alterada": 52,
    "Mais de 5 dias consecutivos": 2,
    "Limite semanal de horas": 4,
    "Folga variável antes da fixa": 4,
    "Compensação do domingo": 4,
    "Feriado / loja fechada": 8,
    "Preenchimento": 9,
}

if __name__ == "__main__":
    if not SOURCE.exists():
        raise SystemExit(f"Coloque {SOURCE.name} nesta pasta para executar o teste.")
    _, issues, meta = audit_file(SOURCE.read_bytes())
    actual = Counter(x["rule"] for x in issues)
    for rule, expected in EXPECTED.items():
        print(f"{'OK' if actual[rule] == expected else 'DIVERGÊNCIA'} | {rule}: esperado={expected}, obtido={actual[rule]}")
    print(f"Colaboradores: {meta['employees']} | Erros: {sum(x['classification']=='ERRO' for x in issues)} | Atenções: {sum(x['classification']=='ATENÇÃO' for x in issues)}")
    assert meta["employees"] == 89
    assert all(actual[k] == v for k, v in EXPECTED.items())
    assert sum(x["classification"] == "ERRO" for x in issues) == 74
    assert sum(x["classification"] == "ATENÇÃO" for x in issues) == 9
