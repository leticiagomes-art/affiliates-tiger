"""Passos de arquivo da tarefa agendada "affiliates-tiger-vendas-diarias", num comando só
(assim a tarefa precisa de uma única permissão de terminal, que pode ficar como "sempre permitir").

Uso (rodar dentro de C:\\Users\\lela-\\Documents\\affiliates-tiger):
  py -I robo/rotina_diaria.py preparar [AAAA-MM-DD=CAMINHO.xlsx ...]
      recria _tmp_teste, copia cada relatório BuyGoods para _tmp_teste/bgAAAA-MM-DD.xlsx
      e gera _tmp_teste/digistore_api.csv pela API da Digistore (desde DIGI_DESDE)
  py -I robo/rotina_diaria.py limpar
      apaga _tmp_teste
"""
import os
import re
import shutil
import subprocess
import sys

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TMP = os.path.join(RAIZ, "_tmp_teste")
DIGI_DESDE = "2026-11-13"


def preparar(pares):
    shutil.rmtree(TMP, ignore_errors=True)
    os.makedirs(TMP)
    for par in pares:
        m = re.fullmatch(r"(\d{4}-\d{2}-\d{2})=(.+)", par)
        if not m:
            sys.exit(f"argumento inválido (esperado AAAA-MM-DD=caminho): {par}")
        dia, origem = m.groups()
        if re.search(r"RCC-TIGER", origem, re.I):
            print(f"ignorado (RCC só tem reembolsos): {origem}")
            continue
        shutil.copyfile(origem, os.path.join(TMP, f"bg{dia}.xlsx"))
        print(f"BuyGoods {dia} copiado")
    subprocess.run([sys.executable, "-I", os.path.join(RAIZ, "robo", "digistore_csv.py"),
                    os.path.join(TMP, "digistore_api.csv"), DIGI_DESDE], check=True, cwd=RAIZ)
    print("arquivos em _tmp_teste:", ", ".join(sorted(os.listdir(TMP))))


def limpar():
    shutil.rmtree(TMP, ignore_errors=True)
    print("_tmp_teste apagado" if not os.path.exists(TMP) else "ERRO: _tmp_teste ainda existe")


if __name__ == "__main__":
    acao = sys.argv[1] if len(sys.argv) > 1 else ""
    if acao == "preparar":
        preparar(sys.argv[2:])
    elif acao == "limpar":
        limpar()
    else:
        sys.exit(__doc__)
