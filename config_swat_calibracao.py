# -*- coding: utf-8 -*-
"""config_swat_calibracao.py

Parâmetros e caminhos do projeto (Windows).
Sugestão: mantenha este arquivo com APENAS configurações.

"""

from __future__ import annotations

import multiprocessing as mp
from pathlib import Path

# ---- Detecção automática de capacidade da máquina ----
try:
    import psutil
    CORES_FISICOS = psutil.cpu_count(logical=False)  # Cores reais (sem hyperthreading)
    CORES_LOGICOS = psutil.cpu_count(logical=True)   # Cores lógicos (com hyperthreading)
    _PSUTIL_DISPONIVEL = True
except ImportError:
    # Fallback: estima cores físicos como metade dos lógicos
    CORES_LOGICOS = mp.cpu_count()
    CORES_FISICOS = max(1, CORES_LOGICOS // 2)
    _PSUTIL_DISPONIVEL = False

# ---- Caminhos principais (ajuste aqui) ----
# Base local do projeto (pasta onde este arquivo está)
BASE_DIR = Path(__file__).resolve().parent

# ⚠️ AJUSTE AQUI: caminho para TxtInOut (relativo à pasta do script)
# Exemplo: se TxtInOut está em ../Funil_teste/TxtInOut, deixe como está
# Senão, modifique o caminho abaixo conforme sua estrutura
TXTINOUT_DIR = Path(r"D:\MoVaSC-II\1-projetos\rev61020\FUNIL\Scenarios\Default\TxtInOut").resolve()

# Arquivos na MESMA pasta do script (portável - não mude!)
OBS_FILE     = (BASE_DIR / "dados_observados_tratados.xlsx").resolve()
PLANILHA     = (BASE_DIR / "Relacao_parametros.xlsx").resolve()
FILE_CIO     = (BASE_DIR / "file.cio").resolve()

# Onde criar as cópias do TxtInOut (sempre no projeto configurado)
COPIA_BASE_DIR = TXTINOUT_DIR.parent.resolve()

# Executável do SWAT+ (deve estar dentro da pasta TxtInOut)
SWAT_EXE = "rev61.0.1_64rel.exe"

# ---- Parâmetros de calibração (PyMoo) ----
N_GEN = 1   #25

# 🚀 CONFIGURAÇÃO AUTOMÁTICA DE PARALELIZAÇÃO
# Estratégia: usar cores físicos - 1 (deixa PC responsivo para uso normal)
#N_WORKERS = max(1, CORES_FISICOS - 1)  # Deixa 1 core livre para o sistema/usuário
N_WORKERS = 1   #20 # Definir manualmente

# População proporcional aos workers (múltiplo de 4 é ideal)
#POP_SIZE = N_WORKERS * 4  # 4× workers = bom balanceamento de carga
POP_SIZE = 1   #60
# ---- Execução do Baseline (Default) ----
# Define se deve executar a simulação default (sem calibração) antes da otimização
# True: Executa default, plota gráficos e registra NSE baseline
# False: Pula o default e vai direto para a calibração (mais rápido, mas sem baseline)
EXECUTAR_DEFAULT = False  # Altere para False se quiser pular o default

# 📊 LOG DE CONFIGURAÇÃO AUTOMÁTICA
print(f"\n{'='*70}")
print(f"CONFIGURAÇÃO AUTOMÁTICA DE PARALELIZAÇÃO")
print(f"{'='*70}")
if _PSUTIL_DISPONIVEL:
    print(f"✅ psutil detectado: análise precisa de hardware")
else:
    print(f"⚠️  psutil não instalado: usando estimativa (instale com: pip install psutil)")
print(f"🖥️  Cores físicos detectados: {CORES_FISICOS}")
print(f"🖥️  Cores lógicos detectados: {CORES_LOGICOS}")
print(f"⚙️  N_WORKERS configurado: {N_WORKERS} (fisicos - 1, para deixar PC responsivo)")
print(f"⚙️  POP_SIZE configurado: {POP_SIZE} ({N_WORKERS} workers × 4)")
print(f"📌 Utilização de CPU esperada: ~{(N_WORKERS/CORES_LOGICOS)*100:.0f}% (você pode continuar usando o PC)")
print(f"{'='*70}\n")

# 💡 DICA: Se quiser usar TODO o poder de processamento (PC dedicado):
#    N_WORKERS = CORES_FISICOS  (ou até CORES_LOGICOS para máximo absoluto)
#    POP_SIZE = N_WORKERS * 4

