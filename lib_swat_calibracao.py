# -*- coding: utf-8 -*-
"""lib_swat_calibracao.py

Biblioteca com funções utilitárias para:
- executar SWAT+ (TxtInOut)
- ler saídas (channel_sd_day.txt)
- ler dados observados e mapeamento estação↔canal
- montar plano de calibração a partir de planilha Excel
- avaliar candidatos (NSE médio)
- calibrar com PyMoo (DE)

Projeto: Movasc II
Autor original do notebook: Gabriel
Organização em módulos: ChatGPT
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import queue
import threading
import unicodedata
from typing import Dict, Iterable, List, Tuple, Any, Optional

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt

# =============================================================================
# PROFILING / INSTRUMENTAÇÃO (OTIMIZAÇÃO #2)
# =============================================================================
class ProfilingTimer:
    """Context manager e gerenciador de timing para profiling de blocos de código."""
    
    def __init__(self, enabled: bool = True):
        self.enabled = enabled
        self.timings: Dict[str, float] = {}
        self.start_times: Dict[str, float] = {}
        self._lock = threading.Lock()
    
    def start(self, label: str):
        """Inicia timer para uma etapa."""
        if not self.enabled:
            return
        with self._lock:
            self.start_times[label] = time.time()
    
    def stop(self, label: str, verbose: bool = True):
        """Para timer e registra tempo."""
        if not self.enabled:
            return
        with self._lock:
            if label in self.start_times:
                elapsed = time.time() - self.start_times[label]
                self.timings[label] = elapsed
                del self.start_times[label]
                if verbose:
                    print(f"⏱️  {label}: {elapsed:.2f}s")
    
    def report(self):
        """Imprime relatório completo de profiling."""
        if not self.enabled or not self.timings:
            return
        
        print(f"\n{'='*70}")
        print("📊 RELATÓRIO DE PROFILING - TEMPO POR ETAPA")
        print(f"{'='*70}")
        
        total = sum(self.timings.values())
        
        # Ordena por tempo (maior primeiro)
        for label, elapsed in sorted(self.timings.items(), key=lambda x: -x[1]):
            pct = (elapsed / total * 100) if total > 0 else 0
            print(f"{label:45s}: {elapsed:8.2f}s ({pct:5.1f}%)")
        
        print(f"{'='*70}")
        print(f"{'TOTAL':45s}: {total:8.2f}s (100.0%)")
        print(f"{'='*70}\n")
    
    def get_timing(self, label: str) -> float:
        """Retorna tempo registrado para uma etapa."""
        return self.timings.get(label, 0.0)

# =============================================================================
# CACHE GLOBAL PARA EXCEL (OTIMIZAÇÃO #1)
# =============================================================================
# Estrutura: {(str(arquivo), sheet_name): DataFrame}
_EXCEL_CACHE: Dict[Tuple[str, str], pd.DataFrame] = {}

# =============================================================================
# CACHE PARA MAPEAMENTO 95PPU (OTIMIZAÇÃO)
# =============================================================================
_MAPEAMENTO_95PPU_CACHE: Dict[Tuple[int, frozenset], Tuple[set, dict]] = {}


def clear_excel_cache() -> None:
    """Limpa o cache de DataFrames do Excel.
    
    IMPORTANTE: Sempre chame esta função no início de cada execução para garantir
    que mudanças no Excel (ex: ordem das linhas) sejam refletidas no código.
    """
    global _EXCEL_CACHE
    _EXCEL_CACHE.clear()


def _get_cached_dataframe(arquivo: Path, sheet_name: str) -> pd.DataFrame:
    """
    Lê DataFrame do Excel UMA VEZ e armazena em cache.
    
    Próximas chamadas com mesmo arquivo/sheet retornam do cache (muito mais rápido).
    
    Args:
        arquivo: caminho do arquivo Excel
        sheet_name: nome da aba a ler
        
    Returns:
        DataFrame da aba especificada
    """
    arquivo_str = str(Path(arquivo).resolve())
    cache_key = (arquivo_str, sheet_name)
    
    # Se já está no cache, retorna imediatamente
    if cache_key in _EXCEL_CACHE:
        return _EXCEL_CACHE[cache_key].copy()  # retorna cópia para evitar mutações
    
    # Senão, lê do arquivo e cacheia
    try:
        df = pd.read_excel(arquivo, sheet_name=sheet_name, engine='openpyxl')
    except Exception:
        # fallback sem openpyxl se houver erro
        df = pd.read_excel(arquivo, sheet_name=sheet_name)
    
    _EXCEL_CACHE[cache_key] = df.copy()
    return _EXCEL_CACHE[cache_key].copy()


# =============================================================================
# FUNÇÕES PARA CÁLCULO DO 95 PPU
# =============================================================================

def _preparar_mapeamento_95ppu(
    df_map: pd.DataFrame,
    estacoes_interesse: List[str],
) -> Tuple[set, dict]:
    """Prepara mapeamento canal↔estação uma única vez e cacheia.
    
    Esta função evita reprocessar o DataFrame de mapeamento a cada iteração,
    cacheiando os resultados.
    
    Args:
        df_map: DataFrame com mapeamento estação↔canal
        estacoes_interesse: lista de estações de interesse
        
    Returns:
        Tupla (canais_interesse_set, canal_to_estacao_dict)
    """
    # Cria chave de cache (hash do df_map + estações)
    df_map_id = id(df_map)
    estacoes_frozen = frozenset(estacoes_interesse)
    cache_key = (df_map_id, estacoes_frozen)
    
    # Retorna do cache se já existe
    if cache_key in _MAPEAMENTO_95PPU_CACHE:
        return _MAPEAMENTO_95PPU_CACHE[cache_key]
    
    # Prepara mapeamento (sem cópias desnecessárias)
    df_map_filt = df_map[df_map["estacao"].isin(estacoes_interesse)]
    
    # Converte tipos e extrai dados (astype já retorna cópia)
    estacao_str = df_map_filt["estacao"].astype(str)
    canal_int = df_map_filt["canal"].astype(int)
    
    canais_interesse = set(canal_int)
    canal_to_estacao = dict(zip(canal_int, estacao_str))
    
    # Cacheia e retorna
    _MAPEAMENTO_95PPU_CACHE[cache_key] = (canais_interesse, canal_to_estacao)
    return canais_interesse, canal_to_estacao


class Buffer95PPU:
    """Gerencia buffer de DataFrames para salvar CSV 95PPU com flush periódico.
    
    Reduz drasticamente operações de I/O acumulando dados em memória e
    fazendo flush a cada N iterações.
    """
    
    def __init__(self, output_csv: Path, flush_interval: int = 50):
        """Inicializa buffer.
        
        Args:
            output_csv: caminho do arquivo CSV de saída
            flush_interval: número de DataFrames a acumular antes de flush (padrão: 50)
        """
        self.output_csv = Path(output_csv)
        self.flush_interval = flush_interval
        self.buffer: List[pd.DataFrame] = []
        self.count = 0
        self._file_exists = self.output_csv.exists()
    
    def add(self, df: pd.DataFrame) -> None:
        """Adiciona DataFrame ao buffer e faz flush automático se necessário."""
        self.buffer.append(df)
        self.count += 1
        
        # Flush automático ao atingir intervalo
        if self.count >= self.flush_interval:
            self.flush()
    
    def flush(self) -> None:
        """Salva todos os DataFrames do buffer no CSV e limpa o buffer."""
        if not self.buffer:
            return  # Nada para salvar
        
        # Concatena todos os DataFrames do buffer
        df_combined = pd.concat(self.buffer, ignore_index=True)
        
        # Append no CSV (cria se não existir)
        if self._file_exists:
            df_combined.to_csv(self.output_csv, mode='a', header=False, index=False, encoding='utf-8')
        else:
            df_combined.to_csv(self.output_csv, mode='w', header=True, index=False, encoding='utf-8')
            self._file_exists = True  # Marca que arquivo foi criado
        
        # Limpa buffer
        self.buffer.clear()
        self.count = 0


def salvar_simulados_para_95ppu(
    df_sim: pd.DataFrame,
    run_id: int,
    df_map: pd.DataFrame,
    estacoes_interesse: List[str],
    output_csv: Path,
    canais_interesse: Optional[set] = None,
    canal_to_estacao: Optional[dict] = None,
    buffer: Optional[Buffer95PPU] = None,
) -> None:
    """Salva série temporal simulada de forma acumulativa para cálculo posterior do 95PPU.
    
    Filtra apenas os canais das estações de interesse e faz append no CSV
    (diretamente ou via buffer para otimização).
    
    Formato do CSV: run_id,data,estacao,sim
    
    Args:
        df_sim: DataFrame de simulação (colunas: gis_id, data, flo_out)
        run_id: identificador único da rodada/candidato (0=default, 1+=calibração)
        df_map: mapeamento estação↔canal
        estacoes_interesse: lista de estações a salvar
        output_csv: caminho do arquivo CSV de saída (append)
        canais_interesse: (opcional) set de canais pré-processado (evita reprocessar df_map)
        canal_to_estacao: (opcional) dict canal→estação pré-processado
        buffer: (opcional) Buffer95PPU para acumular em memória antes de salvar
    """
    output_csv = Path(output_csv)
    
    # Se não fornecido, prepara mapeamento (usa cache automático)
    if canais_interesse is None or canal_to_estacao is None:
        canais_interesse, canal_to_estacao = _preparar_mapeamento_95ppu(df_map, estacoes_interesse)
    
    # Extrai apenas os canais relevantes (sem .copy() desnecessário)
    df_sim_filt = df_sim[df_sim["gis_id"].isin(canais_interesse)][["gis_id", "data", "flo_out"]]
    
    if df_sim_filt.empty:
        return  # Nada para salvar
    
    # Cria DataFrame no formato esperado (já faz cópia implícita)
    df_output = pd.DataFrame({
        "run_id": run_id,
        "data": df_sim_filt["data"].values,
        "estacao": df_sim_filt["gis_id"].map(canal_to_estacao).astype(str).values,  # 🔧 Garante string
        "sim": df_sim_filt["flo_out"].values,
    })
    
    # 🚀 OTIMIZAÇÃO: usa buffer se fornecido, senão salva diretamente
    if buffer is not None:
        buffer.add(df_output)
    else:
        # Append direto no CSV (cria se não existir)
        if output_csv.exists():
            df_output.to_csv(output_csv, mode='a', header=False, index=False, encoding='utf-8')
        else:
            df_output.to_csv(output_csv, mode='w', header=True, index=False, encoding='utf-8')


# Variável global para caminho do CSV 95PPU
_OUTPUT_95PPU_CSV: Optional[Path] = None


def set_output_95ppu_csv(output_csv: Optional[Path]) -> None:
    """Define o caminho do CSV 95PPU a ser usado durante a calibração."""
    global _OUTPUT_95PPU_CSV
    _OUTPUT_95PPU_CSV = Path(output_csv) if output_csv is not None else None


def calcular_e_exportar_95ppu(
    csv_95ppu: Path,
    df_obs: pd.DataFrame,
    df_map: pd.DataFrame,
    estacoes_interesse: List[str],
    output_dir: Optional[Path] = None,
    gerar_graficos: bool = True,
) -> Dict[str, Any]:
    """Calcula 95 PPU (95% Prediction Uncertainty) a partir do CSV acumulado.
    
    Lê o CSV com todas as simulações (default + calibração), calcula os percentis
    2.5% e 97.5% para cada (data, estação) e exporta resultados.
    
    Args:
        csv_95ppu: caminho do CSV com simulações acumuladas (run_id, data, estacao, sim)
        df_obs: DataFrame com dados observados (colunas: Data + estações)
        df_map: mapeamento estação↔canal
        estacoes_interesse: lista de estações de interesse
        output_dir: diretório de saída (padrão: mesmo do CSV)
        gerar_graficos: se True, gera gráficos com banda 95 PPU
        
    Returns:
        dict com métricas (p_factor, r_factor, arquivo_excel, etc.)
    """
    csv_95ppu = Path(csv_95ppu)
    
    if not csv_95ppu.exists():
        print(f"[ERRO] CSV 95 PPU não encontrado: {csv_95ppu}")
        return {}
    
    print(f"\n{'='*70}")
    print("CALCULANDO 95 PPU (95% Prediction Uncertainty)")
    print(f"{'='*70}")
    
    # 1) Lê CSV acumulado
    print(f"[1/5] Lendo CSV: {csv_95ppu.name}")
    df_sim_all = pd.read_csv(csv_95ppu, parse_dates=['data'])
    print(f"      → {len(df_sim_all):,} linhas | {df_sim_all['run_id'].nunique()} simulações")
    
    # 2) Calcula percentis por (data, estacao)
    print("[2/5] Calculando percentis 2.5% e 97.5%...")
    df_95ppu = df_sim_all.groupby(['data', 'estacao'])['sim'].agg([
        ('lower_95ppu', lambda x: x.quantile(0.025)),
        ('upper_95ppu', lambda x: x.quantile(0.975)),
        ('median', 'median'),
        ('mean', 'mean'),
        ('std', 'std'),
        ('count', 'count'),
    ]).reset_index()
    
    # Calcula espessura da banda
    df_95ppu['bandwidth'] = df_95ppu['upper_95ppu'] - df_95ppu['lower_95ppu']
    
    print(f"      → Banda 95 PPU calculada para {len(df_95ppu):,} pontos")
    
    # 3) Merge com observados para calcular métricas
    print("[3/5] Calculando P-factor e R-factor...")
    
    # Prepara observados em formato longo
    df_obs_long = df_obs.melt(
        id_vars=['Data'],
        value_vars=[c for c in estacoes_interesse if c in df_obs.columns],
        var_name='estacao',
        value_name='obs'
    ).dropna(subset=['obs'])
    df_obs_long['Data'] = pd.to_datetime(df_obs_long['Data'])
    
    # 🔧 CORREÇÃO: Garante que ambas colunas 'estacao' sejam string para o merge
    df_95ppu['estacao'] = df_95ppu['estacao'].astype(str)
    df_obs_long['estacao'] = df_obs_long['estacao'].astype(str)
    
    # Merge
    df_95ppu_obs = df_95ppu.merge(
        df_obs_long,
        left_on=['data', 'estacao'],
        right_on=['Data', 'estacao'],
        how='inner'
    )
    
    if df_95ppu_obs.empty:
        print("[AVISO] Nenhuma interseção entre simulações e observados!")
        return {}
    
    # Calcula se observado está dentro da banda
    df_95ppu_obs['within_band'] = (
        (df_95ppu_obs['obs'] >= df_95ppu_obs['lower_95ppu']) & 
        (df_95ppu_obs['obs'] <= df_95ppu_obs['upper_95ppu'])
    )
    
    # P-factor: % de observados dentro da banda (ideal: próximo de 1.0)
    p_factor_global = df_95ppu_obs['within_band'].mean()
    
    # R-factor: espessura média da banda / desvio padrão dos observados (ideal: baixo)
    r_factor_global = df_95ppu_obs['bandwidth'].mean() / df_95ppu_obs['obs'].std()
    
    # Calcula por estação
    p_factor_por_estacao = df_95ppu_obs.groupby('estacao')['within_band'].mean().to_dict()
    r_factor_por_estacao = {}
    for est in estacoes_interesse:
        df_est = df_95ppu_obs[df_95ppu_obs['estacao'] == est]
        if len(df_est) > 0:
            r_factor_por_estacao[est] = df_est['bandwidth'].mean() / df_est['obs'].std()
    
    print(f"      → P-factor global: {p_factor_global:.3f} ({p_factor_global*100:.1f}% dentro da banda)")
    print(f"      → R-factor global: {r_factor_global:.3f}")
    
    # 4) Exporta para Excel
    if output_dir is None:
        output_dir = csv_95ppu.parent
    else:
        output_dir = Path(output_dir)
    
    timestamp = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S")
    excel_file = output_dir / f"95ppu_resultado_{timestamp}.xlsx"
    
    print(f"[4/5] Exportando resultados: {excel_file.name}")
    
    with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
        # Aba 1: Banda 95 PPU completa
        df_95ppu.to_excel(writer, sheet_name='Banda_95PPU', index=False)
        
        # Aba 2: Banda + observados
        df_95ppu_obs[['data', 'estacao', 'obs', 'lower_95ppu', 'upper_95ppu', 
                      'median', 'bandwidth', 'within_band']].to_excel(
            writer, sheet_name='95PPU_vs_Observados', index=False
        )
        
        # Aba 3: Resumo de métricas
        df_resumo = pd.DataFrame({
            'Estacao': list(p_factor_por_estacao.keys()),
            'P_factor': list(p_factor_por_estacao.values()),
            'R_factor': [r_factor_por_estacao.get(k, np.nan) for k in p_factor_por_estacao.keys()],
        })
        # Adiciona linha global
        df_resumo = pd.concat([
            pd.DataFrame({'Estacao': ['GLOBAL'], 'P_factor': [p_factor_global], 'R_factor': [r_factor_global]}),
            df_resumo
        ], ignore_index=True)
        df_resumo.to_excel(writer, sheet_name='Metricas', index=False)
    
    print(f"      → Excel exportado com {len(df_95ppu):,} linhas")
    
    # 5) Gera gráficos (opcional)
    arquivos_graficos = []
    if gerar_graficos:
        print(f"[5/5] Gerando gráficos com banda 95 PPU...")
        
        for est in estacoes_interesse:
            df_est_banda = df_95ppu[df_95ppu['estacao'] == est].copy()
            df_est_obs = df_obs_long[df_obs_long['estacao'] == est].copy()
            
            if df_est_banda.empty:
                continue
            
            plt.figure(figsize=(12, 6))
            
            # Banda 95 PPU (área sombreada)
            plt.fill_between(
                df_est_banda['data'],
                df_est_banda['lower_95ppu'],
                df_est_banda['upper_95ppu'],
                alpha=0.3,
                color='blue',
                label='95 PPU'
            )
            
            # Mediana das simulações
            plt.plot(df_est_banda['data'], df_est_banda['median'], 
                    color='blue', linewidth=1.5, label='Mediana das simulações')
            
            # Observados
            if not df_est_obs.empty:
                plt.plot(df_est_obs['Data'], df_est_obs['obs'], 
                        color='black', linewidth=1.5, marker='o', markersize=3,
                        label='Observado', alpha=0.8)
            
            # Métricas no título
            p_f = p_factor_por_estacao.get(est, np.nan)
            r_f = r_factor_por_estacao.get(est, np.nan)
            plt.title(f'Estação {est} - 95 PPU | P-factor: {p_f:.3f} | R-factor: {r_f:.3f}')
            plt.xlabel('Data')
            plt.ylabel('Vazão (m³/s)')
            plt.legend()
            plt.grid(True, alpha=0.3)
            plt.tight_layout()
            
            # Salva gráfico
            fig_file = output_dir / f"95ppu_grafico_{est}_{timestamp}.png"
            plt.savefig(fig_file, dpi=150, bbox_inches='tight')
            plt.close()
            arquivos_graficos.append(fig_file)
        
        print(f"      → {len(arquivos_graficos)} gráficos salvos")
    else:
        print("[5/5] Geração de gráficos desabilitada.")
    
    print(f"{'='*70}")
    print("✅ CÁLCULO 95 PPU CONCLUÍDO")
    print(f"{'='*70}\n")
    
    return {
        'p_factor': p_factor_global,
        'r_factor': r_factor_global,
        'p_factor_por_estacao': p_factor_por_estacao,
        'r_factor_por_estacao': r_factor_por_estacao,
        'arquivo_excel': excel_file,
        'arquivos_graficos': arquivos_graficos,
    }


def copiar_file_cio_do_script(txtinout_destino: Path, file_cio_origem: Path) -> bool:
    """Copia o file.cio para o diretório TxtInOut de destino."""
    txtinout_destino = Path(txtinout_destino)
    file_cio_origem = Path(file_cio_origem)
    
    file_cio_destino = txtinout_destino / "file.cio"
    
    if not file_cio_origem.exists():
        print(f"[AVISO] file.cio não encontrado em: {file_cio_origem}")
        return False
    
    shutil.copy2(file_cio_origem, file_cio_destino)
    print(f"[OK] file.cio copiado de {file_cio_origem.parent} para {txtinout_destino}")
    return True


def _map_tipo_to_chg_type(tipo: str) -> str:
    """
    Converte o 'tipo' da sua planilha para o CHG_TYPE do SWAT+.
    - replace -> absval
    - abschg  -> abschg
    - pctchg  -> pctchg
    """
    t = str(tipo or "").strip().lower()
    if t in ("replace", "absval", "value"):
        return "absval"
    if t in ("abschg", "abschange", "delta"):
        return "abschg"
    if t in ("pctchg", "percent", "percent_change", "pct"):
        return "pctchg"
    # fallback seguro
    return "absval"


def _write_calibration_cal(cal_path: str, updates: List[Dict[str, Any]], template_path: str = None) -> None:
    """Escreve o arquivo calibration.cal usando formato fixed-width do SWAT+.
    
    Recebe os updates já processados e gera o arquivo mantendo o alinhamento
    correto das colunas conforme o formato original do SWAT+.
    Baseado no script calibration validado.
    
    Args:
        cal_path: caminho do arquivo calibration.cal a ser escrito
        updates: lista de dicts com parâmetros de calibração
        template_path: caminho de um calibration.cal original para usar como template (manutenção do formato)
    """
    cal_path = Path(cal_path)
    
    # Garante que o diretório existe
    cal_path.parent.mkdir(parents=True, exist_ok=True)
    
    # Procura um calibration.cal template
    if template_path is None:
        template_path = cal_path.parent / "calibration.cal"
    else:
        template_path = Path(template_path)
    
    if not template_path.exists():
        # Se não existe template ou estamos sobrescrevendo, usa formato padrão
        lines = []
        lines.append("generated_by_python")
        lines.append(str(len(updates)))
        lines.append("cal_parm                chg_typ  chg_val  conds  lyr1  lyr2  year1  year2  day1  day2  obj_tot")
        
        for u in updates:
            obj_list = u.get("obj_list") or []
            num_tot = len(obj_list)
            
            # Formata val com 5 casas decimais
            val = u.get("val", 0.0)
            val_str = f"{float(val):.5f}"
            
            # Monta linha com alinhamento fixed-width
            line = f"{str(u.get('name', '')):24s}{str(u.get('chg_type', 'absval')):>9s}{val_str:>13s}"
            line += f"{int(u.get('conds', 0)):>7d}{int(u.get('lyr1', 0)):>6d}{int(u.get('lyr2', 0)):>6d}"
            line += f"{int(u.get('year1', 0)):>7d}{int(u.get('year2', 0)):>7d}"
            line += f"{int(u.get('day1', 0)):>6d}{int(u.get('day2', 0)):>6d}{num_tot:>9d}"
            
            if num_tot > 0:
                hrus_str = "  ".join(str(int(x)) for x in obj_list)
                line += "    " + hrus_str
            
            lines.append(line)
        
        cal_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    else:
        # Usa o template original para manter formato exato
        lines = template_path.read_text(encoding="utf-8", errors="ignore").splitlines()
        header = lines[2]
        first_data = lines[3] if len(lines) > 3 else ""
        
        # Calcula posições dos campos baseado no header
        tokens = [(m.group(), m.start(), m.end()) for m in re.finditer(r"\S+", header)]
        pos = {}
        for i, (name, start, end) in enumerate(tokens):
            next_start = tokens[i + 1][1] if i + 1 < len(tokens) else len(header)
            pos[name] = (start, end, next_start)
        
        # Localiza onde começam as HRUs
        hrus_start = len(header) + (m.start() if (m := re.search(r"\d", first_data[len(header):])) else 0) if first_data else len(header)
        trailing = re.search(r"\s*$", first_data).group(0) if first_data else ""
        
        def put(prefix_chars, col, text, align="right"):
            if col not in pos:
                return
            s, e, next_s = pos[col]
            width = e - s
            
            # Garante largura de 24 chars para cal_parm (evita truncamento de nomes)
            if col == "cal_parm":
                width = 24
                e = s + 24
            
            # Garante largura expandida para chg_val (usa espaço à esquerda disponível)
            if col == "chg_val":
                max_width = e - 32  # Espaço máximo começando em posição 32
                text_len = len(str(text))
                
                if text_len > width:
                    # Valor grande: move início para esquerda, mantém fim fixo
                    width = min(text_len, max_width)
                    s = e - width
                # Se valor é pequeno, mantém s e width originais (termina em e)
            
            t = str(text)
            # limpa toda a região da coluna
            for i in range(s, next_s):
                if i < len(prefix_chars):
                    prefix_chars[i] = " "
            # alinha para que o último caractere termine no final do título
            if align == "right":
                if len(t) > width:
                    t = t[-width:]
                t = t.rjust(width)
            else:
                if len(t) > width:
                    t = t[:width]
                t = t.ljust(width)
            prefix_chars[s:e] = list(t)
        
        # Processa cada update
        out_data = []
        for u in updates:
            obj_list = u.get("obj_list") or []
            num_tot = len(obj_list)
            
            # Formata val com 5 casas decimais
            val = u.get("val", 0.0)
            val_str = f"{float(val):.5f}"
            
            # Calcula tamanho mínimo do prefix considerando cal_parm com 24 chars
            if "cal_parm" in pos:
                cal_parm_start = pos["cal_parm"][0]
                min_prefix_size = max(hrus_start, cal_parm_start + 24)
            else:
                min_prefix_size = hrus_start
            
            # Copia prefixo do template e garante tamanho adequado
            if first_data and len(first_data) >= min_prefix_size:
                prefix = list(first_data[:min_prefix_size])
            else:
                prefix = list(first_data[:hrus_start] if first_data else " " * min_prefix_size)
                prefix.extend([" "] * (min_prefix_size - len(prefix)))
            
            put(prefix, "cal_parm", str(u.get("name", "")).strip().lower(), "left")
            put(prefix, "chg_typ", str(u.get("chg_type", "absval")), "right")
            put(prefix, "chg_val", val_str, "right")
            put(prefix, "obj_tot", str(num_tot), "right")
            put(prefix, "conds", str(int(u.get("conds", 0))), "right")
            put(prefix, "lyr1", str(int(u.get("lyr1", 0))), "right")
            put(prefix, "lyr2", str(int(u.get("lyr2", 0))), "right")
            put(prefix, "year1", str(int(u.get("year1", 0))), "right")
            put(prefix, "year2", str(int(u.get("year2", 0))), "right")
            put(prefix, "day1", str(int(u.get("day1", 0))), "right")
            put(prefix, "day2", str(int(u.get("day2", 0))), "right")
            
            # Monta linha com HRUs
            if num_tot > 0:
                hrus_str = "  ".join(str(int(x)) for x in obj_list)
                out_data.append("".join(prefix) + hrus_str + trailing)
            else:
                out_data.append("".join(prefix) + trailing)
        
        # Escreve arquivo de saída
        cal_path.write_text(f"{lines[0]}\n{len(out_data)}\n{header}\n" + "\n".join(out_data) + "\n", encoding="utf-8")
    
    print(f"[OK] calibration.cal gerado com sucesso: {len(updates)} linhas de calibração")





# Exportação Excel (openpyxl)
try:
    from openpyxl import load_workbook  # type: ignore
    from openpyxl.styles import PatternFill, Font  # type: ignore
except Exception:  # pragma: no cover
    load_workbook = None  # type: ignore
    PatternFill = None  # type: ignore
    Font = None  # type: ignore




# -----------------------------
# pySWATPlus (TxtInOut I/O)
# -----------------------------
try:
    # pySWATPlus (swat-model) provides robust read/edit/write helpers for TxtInOut
    from pySWATPlus.TxtinoutReader import TxtinoutReader  # type: ignore
except Exception:  # pragma: no cover
    TxtinoutReader = None  # type: ignore


def _require_pyswatplus() -> None:
    if TxtinoutReader is None:
        raise ImportError(
            "pySWATPlus não está instalado ou não pôde ser importado. "
            "Instale com: pip install pySWATPlus  (ou)  pip install git+https://github.com/swat-model/pySWATPlus.git"
        )


def _get_reader(txtinout_dir: Path):
    _require_pyswatplus()
    return TxtinoutReader(str(Path(txtinout_dir)))
# -----------------------------
# Métricas
# -----------------------------
def nse(obs: pd.Series, sim: pd.Series) -> float:
    """Nash–Sutcliffe Efficiency (NSE).

    obs e sim precisam ter o mesmo índice temporal (ou compatível).
    """
    obs = obs.dropna()
    if obs.empty:
        return float("nan")
    sim = sim.loc[obs.index]
    den = ((obs - obs.mean()) ** 2).sum()
    if den == 0:
        return float("nan")
    return float(1 - ((obs - sim) ** 2).sum() / den)


# -----------------------------
# SWAT+ execução e leitura
# -----------------------------

def criar_copia_txtinout(
    txtinout_dir: Path,
    destino_base: Optional[Path] = None,
    nome_prefixo: str = "TxtInOut_work",
    limpar_se_existir: bool = True,
) -> Path:
    """Cria uma cópia do TxtInOut para trabalho seguro (não modifica original).
    
    Usa shutil.copytree com ignore_patterns para copiar apenas os arquivos necessários.
    """
    src = Path(txtinout_dir).resolve()
    if not src.exists() or not src.is_dir():
        raise FileNotFoundError(
            f"TxtInOut não encontrado (verifique TXTINOUT_DIR no config): {src}"
        )
    
    if destino_base is None:
        destino_base = src.parent
    else:
        destino_base = Path(destino_base)
    
    # Cria nome único para a cópia
    dst = destino_base / f"{nome_prefixo}_{int(time.time())}"
    
    # Se já existe e deve limpar, remove
    if dst.exists() and limpar_se_existir:
        shutil.rmtree(dst, ignore_errors=True)
    
    # Reversão da otimização #7: copia TUDO (sem filtros) para garantir baseline idêntico
    shutil.copytree(src, dst)
    
    print(f"[OK] Cópia criada: {dst}")
    return dst


def _create_parallel_workspaces(
    base_txtinout_dir: Path,
    n_workers: int,
    prefix: str = "TxtInOut_worker",
    limpar_se_existir: bool = True,
) -> List[Path]:
    """Cria copias do TxtInOut para execucao paralela.

    Cada worker recebe um workspace isolado para evitar conflitos de leitura/escrita.
    
    OTIMIZAÇÃO: Usa shutil.copytree que é otimizado em C e muito mais rápido que copiar arquivo por arquivo.
    """
    base_txtinout_dir = Path(base_txtinout_dir).resolve()
    if n_workers <= 1:
        return []

    parent = base_txtinout_dir.parent
    timestamp = int(time.time())
    workspaces: List[Path] = []

    print(f"[CÓPIA] Criando {n_workers} workspaces paralelos... (pode levar alguns segundos)")
    
    for i in range(n_workers):
        dst = parent / f"{prefix}_{timestamp}_{i + 1}"
        if dst.exists() and limpar_se_existir:
            shutil.rmtree(dst, ignore_errors=True)
        shutil.copytree(base_txtinout_dir, dst)
        workspaces.append(dst)

    return workspaces

def _export_history_to_excel(history: List[Dict[str, Any]], out_xlsx: Path) -> None:
    """Exporta histórico de avaliações para Excel e destaca o melhor NSE médio."""
    if not history:
        print("[AVISO] Nenhum histórico para exportar.")
        return

    out_xlsx = Path(out_xlsx)
    df = pd.DataFrame(history)

    # Garante ordem amigável: id, gen (se existir), nse_mean, ... params ...
    front_cols = [c for c in ["eval_id", "gen", "nse_mean"] if c in df.columns]
    other_cols = [c for c in df.columns if c not in front_cols]
    df = df[front_cols + other_cols]

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    df.to_excel(out_xlsx, index=False, sheet_name="avaliacoes")

    # Estilização do melhor NSE (se openpyxl estiver disponível)
    if load_workbook is None:
        print(f"📄 Histórico exportado para Excel (sem destaque, openpyxl ausente): {out_xlsx}")
        return

    wb = load_workbook(out_xlsx)
    ws = wb["avaliacoes"]

    # Descobrir coluna do nse_mean
    headers = [cell.value for cell in ws[1]]
    try:
        col_nse = headers.index("nse_mean") + 1
    except ValueError:
        wb.save(out_xlsx)
        print(f"📄 Histórico exportado para Excel: {out_xlsx}")
        return

    # Encontrar melhor NSE e destacar a linha inteira
    best_row = None
    best_val = None
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=col_nse).value
        if val is None:
            continue
        try:
            v = float(val)
        except Exception:
            continue
        if best_val is None or v > best_val:
            best_val = v
            best_row = r

    if best_row is not None and PatternFill is not None and Font is not None:
        fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        bold = Font(bold=True)
        for c in range(1, ws.max_column + 1):
            ws.cell(row=best_row, column=c).fill = fill
        ws.cell(row=best_row, column=col_nse).font = bold

    wb.save(out_xlsx)
    print(f"📄 Histórico exportado para Excel (melhor NSE destacado): {out_xlsx}")


def ajustar_print_prt(txtinout_dir: Path) -> None:
    """Ajusta print.prt para gerar apenas *channel_sd* (saída diária), via **pySWATPlus**.

    Regras (mantém a intenção da versão anterior):
    - Desabilita todos os objetos encontrados no `print.prt` (daily/monthly/yearly/avann = False)
    - Habilita apenas `channel_sd` como diário (daily=True; demais=False)

    Observação: a lista de objetos disponíveis depende da versão do SWAT+ e do seu projeto.
    """
    txtinout_dir = Path(txtinout_dir)
    reader = _get_reader(txtinout_dir)

    print_file = txtinout_dir / "print.prt"
    if not print_file.exists():
        raise FileNotFoundError(f"print.prt não encontrado em: {print_file}")

    # Descobrir objetos presentes no print.prt (sem editar manualmente o arquivo)
    objs: List[str] = []
    with open(print_file, "r", encoding="utf-8", errors="ignore") as f:
        for line in f:
            parts = line.strip().split()
            # linhas típicas: <obj> y/n y/n y/n y/n
            if len(parts) >= 5 and all(p.lower() in ("y", "n") for p in parts[1:5]):
                objs.append(parts[0].strip())

    # Desabilita tudo que estiver listado
    for obj in sorted(set(objs)):
        reader.enable_object_in_print_prt(
            obj=obj,
            daily=False,
            monthly=False,
            yearly=False,
            avann=False,
        )

    # Habilita apenas channel_sd diário (gera channel_sd_day.txt)
    reader.enable_object_in_print_prt(
        obj="channel_sd",
        daily=True,
        monthly=False,
        yearly=False,
        avann=False,
    )

    # Verificação rápida: garante que somente channel_sd esteja habilitado (daily) no print.prt.
    try:
        enabled = []
        with open(print_file, "r", encoding="utf-8", errors="ignore") as f:
            for line in f:
                parts = line.strip().split()
                if len(parts) >= 5 and all(p.lower() in ("y", "n") for p in parts[1:5]):
                    obj = parts[0]
                    flags = [p.lower() for p in parts[1:5]]  # daily, monthly, yearly, avann
                    if obj != "channel_sd" and any(fl == "y" for fl in flags):
                        enabled.append((obj, flags))
        if enabled:
            print("[AVISO] Atenção: o print.prt ainda tem saídas habilitadas além de channel_sd (daily).")
            for obj, flags in enabled:
                print(f"   - {obj}: daily={flags[0]} monthly={flags[1]} yearly={flags[2]} avann={flags[3]}")
        else:
            print("[OK] print.prt ajustado via pySWATPlus: apenas channel_sd (daily).")
    except Exception as e:
        print(f"[AVISO] Não foi possível verificar o print.prt automaticamente: {e}")


def ajustar_print_periodo_e_warmup(
    print_prt_path: Path,
    sim_start_year: int,
    sim_end_year: int,
    warmup_years: int,
) -> None:
    """Ajusta período de impressão e warmup no **print.prt**.

    No SWAT+, o 'warmup' (anos a pular nas saídas) é controlado pelo campo **nyskip**
    do print.prt (linha de controle do período de impressão), não pelo time.sim.

    A função ajusta, na linha 3 do print.prt (índice 2):
      - nyskip     = warmup_years
      - yrc_start  = sim_start_year + warmup_years (avaliação após warmup)
      - yrc_end    = sim_end_year

    Mantém os demais campos da linha como estão.
    """
    p = Path(print_prt_path)
    if not p.exists():
        raise FileNotFoundError(f"print.prt não encontrado em: {p}")

    lines = p.read_text(encoding="utf-8", errors="ignore").splitlines(True)

    idx = 2  # linha 3 (0-based)
    if len(lines) <= idx:
        raise ValueError(f"print.prt com formato inesperado (poucas linhas): {p}")

    parts = lines[idx].strip().split()

    # Formato esperado (SWAT+): nyskip day_start yrc_start day_end yrc_end interval
    if len(parts) < 6:
        raise ValueError(f"Formato inesperado na linha 3 do print.prt: {lines[idx]!r}")

    eval_start = int(sim_start_year) + int(warmup_years)  # Avaliação começa APÓS warmup
    
    parts[0] = str(int(warmup_years))      # nyskip
    parts[2] = str(eval_start)             # yrc_start (início de impressão/avaliação APÓS warmup)
    parts[4] = str(int(sim_end_year))      # yrc_end   (fim de impressão/avaliação)

    lines[idx] = " ".join(parts) + "\n"
    p.write_text("".join(lines), encoding="utf-8")


def ajustar_time_sim(
    txtinout_dir: Path,
    sim_start_year: int,
    sim_end_year: int,
    warmup_years: int = 0,
) -> None:
    """Ajusta o período de simulação no SWAT+ e configura warmup/período útil de avaliação.

    - **time.sim** controla o período total de simulação (anos).
      Aqui adotamos: início = sim_start_year; fim = sim_end_year.

    - O 'warmup' (anos a desconsiderar nas saídas/avaliação) é configurado no **print.prt**
      via campo **nyskip**, junto com o período de impressão (yrc_start..yrc_end).
      O warmup é contado A PARTIR do início (não antes).

    Tudo é aplicado no diretório TxtInOut informado (normalmente a *cópia de trabalho*).
    """
    _require_pyswatplus()
    txtinout_dir = Path(txtinout_dir)
    reader = _get_reader(txtinout_dir)

    beginning = int(sim_start_year)  # Warmup agora é A PARTIR do início
    end = int(sim_end_year)
    eval_start = int(sim_start_year) + int(warmup_years)  # Avaliação após warmup

    # time.sim (período total de simulação)
    reader.set_begin_and_end_year(beginning, end)

    # print.prt (warmup e período útil de impressão/avaliação)
    ajustar_print_periodo_e_warmup(
        print_prt_path=txtinout_dir / "print.prt",
        sim_start_year=int(sim_start_year),
        sim_end_year=int(sim_end_year),
        warmup_years=int(warmup_years),
    )

    print(
        f"[OK] time.sim ajustado via pySWATPlus: início={beginning}, fim={end}. "
        f"print.prt: nyskip={warmup_years}, yrc_start={eval_start}, yrc_end={sim_end_year}."
    )



def executar_swatplus(txtinout_dir: Path, exe_name: str, log_name: str = "swat_run.log", verbose: bool = True) -> None:
    """Executa o SWAT+ via subprocess.

    Otimização: redireciona stdout/stderr para arquivo (equivalente a: exe > log.txt),
    o que costuma acelerar bastante calibrações longas no Windows.
    """
    txtinout_dir = Path(txtinout_dir)
    exe_path = txtinout_dir / exe_name
    if not exe_path.exists():
        raise FileNotFoundError(f"Executável não encontrado: {exe_path}")

    log_path = txtinout_dir / log_name
    
    # 🔥 CRÍTICO: Deleta arquivos de output para evitar leitura de dados antigos/misturados
    output_files = [
        "channel_sd_day.txt",
        "channel_sd_mon.txt",
        "channel_sd_yr.txt",
        "basin_sd_day.txt",
    ]
    for output_file in output_files:
        output_path = txtinout_dir / output_file
        if output_path.exists():
            try:
                output_path.unlink()
                if verbose:
                    print(f"[CLEANUP] Removido output antigo: {output_file}")
            except Exception as e:
                if verbose:
                    print(f"[CLEANUP] Aviso: Não foi possível remover {output_file}: {e}")

    if verbose:
        print(f"[EXEC] Executando o SWAT+: {exe_path}")
        print(f"       Log: {log_path.name}")

    # 🔥 OTIMIZAÇÃO: shell=False é MUITO mais rápido no Windows
    # Redirecionar para arquivo evita o gargalo de escrita no console.
    with open(log_path, "w", encoding="utf-8", errors="replace") as log:
        result = subprocess.run(
            [str(exe_path)],
            cwd=str(txtinout_dir),
            shell=False,  # 🚀 MAIS RÁPIDO
            stdout=log,
            stderr=log,
        )
        
        # Trata exit code 157 graciosamente (Access Violation pode ser OneDrive sync)
        if result.returncode != 0 and result.returncode != 157:
            raise subprocess.CalledProcessError(result.returncode, result.args)
        elif result.returncode == 157 and verbose:
            print("[AVISO] SWAT+ retornou exit code 157 (Access Violation)")
            print("   Continuando mesmo assim...")

def ler_channel_output(txtinout_dir: Path, verbose: bool = True) -> pd.DataFrame:
    """Lê channel_sd_day.txt de forma robusta (ignora título e unidades)."""
    txtinout_dir = Path(txtinout_dir)
    channel_file = txtinout_dir / "channel_sd_day.txt"
    if not channel_file.exists():
        raise FileNotFoundError(f"Arquivo channel_sd_day.txt não encontrado em {txtinout_dir}")

    # 🚀 OTIMIZAÇÃO: engine='c' é 10x+ mais rápido que 'python'
    df_sim = pd.read_csv(channel_file, sep=r"\s+", engine="c", skiprows=[0, 2])
    df_sim.columns = [c.strip().lower() for c in df_sim.columns]

    # coluna de data
    df_sim["data"] = pd.to_datetime(
        dict(
            year=pd.to_numeric(df_sim.get("yr"), errors="coerce"),
            month=pd.to_numeric(df_sim.get("mon"), errors="coerce"),
            day=pd.to_numeric(df_sim.get("day"), errors="coerce"),
        ),
        errors="coerce",
    )
    df_sim = df_sim.dropna(subset=["data"]).copy()
    if verbose:
        print("[OK] channel_sd_day.txt lido com sucesso.")
    return df_sim

def _norm_col(s):
    s = str(s).strip().lower()
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")
    return s

# -----------------------------
# Observados + mapeamento estação↔canal
# -----------------------------
def ler_dados_observados(
    obs_file: Path,
    planilha_param: Path,
    inicio: datetime = datetime(2010, 1, 1),
    fim: datetime = datetime(2020, 12, 31),
) -> Tuple[pd.DataFrame, pd.DataFrame, List[str]]:
    """Lê dados observados e seleciona automaticamente as estações definidas na aba 'calibracao'.

    Espera no Excel de observados:
      - aba "Dados": primeira coluna = Data; demais colunas = estações (códigos como texto/número)
      - aba "Estacao_Canal": colunas Estação / Canal

    Espera na planilha de parâmetros:
      - aba "calibracao" com coluna "estacao"
    
    OTIMIZAÇÃO #1: Usa cache para evitar ler Excel múltiplas vezes
    """
    obs_file = Path(obs_file)
    planilha_param = Path(planilha_param)

    # Dados observados - usando cache (OTIMIZAÇÃO #1)
    df_obs = _get_cached_dataframe(obs_file, "Dados")
    
    df_obs.rename(columns={df_obs.columns[0]: "Data"}, inplace=True)
    df_obs["Data"] = pd.to_datetime(df_obs["Data"], errors="coerce")
    df_obs = df_obs[(df_obs["Data"] >= inicio) & (df_obs["Data"] <= fim)].copy()

    # Mapeamento estação↔canal - usando cache (OTIMIZAÇÃO #1)
    df_map = _get_cached_dataframe(obs_file, "Estacao_Canal")
    df_map.columns = [_norm_col(c) for c in df_map.columns]

    df_map["estacao"] = df_map["estacao"].astype(str)
    df_map["canal"] = df_map["canal"].astype(int)

    # Estações de calibração - usando cache (OTIMIZAÇÃO #1)
    df_calib = _get_cached_dataframe(planilha_param, "calibracao")
    df_calib.columns = [c.strip().lower() for c in df_calib.columns]
    estacoes_interesse = df_calib["estacao"].dropna().astype(str).unique().tolist()

    print(f"[INFO] Estações que serão calibradas: {estacoes_interesse}")
    return df_obs, df_map, estacoes_interesse


# -----------------------------
# Plano de calibração (planilha)
# -----------------------------
@dataclass(frozen=True)
class ParamSpec:
    name: str
    tipo: str          # 'replace' | 'percentual'
    minimo: float
    maximo: float
    obj_typ: str       # ex.: 'hru'


def build_calibration_plan(planilha_path: Path) -> Dict[str, Any]:
    """Monta um dicionário 'plan' baseado na aba 'calibracao' e 'hru'.

    A aba 'calibracao' deve ter (mínimo):
      - estacao, parametro, tipo, minimo, maximo, obj_typ

    A aba 'hru' deve ter:
      - estacao, hru   (hru pode ser lista separada por vírgulas)

    Retorna:
      plan = {
        'stations': [..],
        'by_station': {
          est: {'hrus': [...], 'params': [ParamSpec-dict, ...]}
        }
      }
    
    OTIMIZAÇÃO #1: Usa cache para evitar ler Excel múltiplas vezes
    """
    planilha_path = Path(planilha_path)

    # Lê usando cache (OTIMIZAÇÃO #1)
    calib = _get_cached_dataframe(planilha_path, "calibracao")
    calib.columns = [c.strip().lower() for c in calib.columns]

    # HRUs e SUBBASINs por estação
    hru_dict: Dict[str, List[int]] = {}
    subbasin_dict: Dict[str, List[int]] = {}
    try:
        # Lê usando cache (OTIMIZAÇÃO #1)
        df_hru = _get_cached_dataframe(planilha_path, "hru")
        df_hru.columns = [c.strip().lower() for c in df_hru.columns]
        if {"estacao", "hru"}.issubset(set(df_hru.columns)):
            for row in df_hru.itertuples(index=False):
                est = str(getattr(row, "estacao"))
                raw = getattr(row, "hru")
                raw_str = str(raw).strip().lower()
                # Trata NaN/vazio como lista vazia (aplicação global)
                if raw_str == 'nan' or not raw_str:
                    hrus = []
                else:
                    hrus = [int(x.strip()) for x in raw_str.split(",") if x.strip()]
                hru_dict[est] = hrus
        # Lê subbasins (mesma aba, segunda coluna)
        if "subbasin" in df_hru.columns:
            for row in df_hru.itertuples(index=False):
                est = str(getattr(row, "estacao"))
                raw = getattr(row, "subbasin")
                raw_str = str(raw).strip().lower()
                # Trata NaN/vazio como lista vazia (aplicação global)
                if raw_str == 'nan' or not raw_str:
                    subbasins = []
                else:
                    subbasins = [int(x.strip()) for x in raw_str.split(",") if x.strip()]
                subbasin_dict[est] = subbasins
    except Exception:
        # sem aba 'hru' ou formato diferente
        hru_dict = {}
        subbasin_dict = {}

    plan: Dict[str, Any] = {"stations": [], "by_station": {}}

    for row in calib.itertuples(index=False):
        est = str(getattr(row, "estacao"))
        par = str(getattr(row, "parametro")).strip().lower()
        tipo = str(getattr(row, "tipo")).strip().lower()
        pmin = float(getattr(row, "minimo"))
        pmax = float(getattr(row, "maximo"))
        obj = str(getattr(row, "obj_typ")).strip().lower()

        if est not in plan["by_station"]:
            plan["by_station"][est] = {
                "hrus": hru_dict.get(est, []),
                "subbasins": subbasin_dict.get(est, []),
                "params": []
            }
            plan["stations"].append(est)

        plan["by_station"][est]["params"].append(
            {"name": par, "tipo": tipo, "min": pmin, "max": pmax, "obj_typ": obj}
        )

    return plan

def calcular_nse_plotar(df_sim, df_obs, df_map, estacoes_interesse):
    """
    Calcula o NSE para as estações de interesse e gera gráficos comparativos.
    Espera:
      - df_sim: saída do channel_sd_day (colunas: gis_id, data, flo_out)
      - df_obs: observado (coluna 'Data' + colunas com códigos das estações)
      - df_map: mapeamento (colunas: 'Estação', 'Canal')
      - estacoes_interesse: lista de estações (strings) para plotar
    """

    df_map_filt = (
        df_map[df_map["estacao"].isin(estacoes_interesse)][["estacao", "canal"]]
        .dropna()
        .copy()
    )
    df_map_filt["estacao"] = df_map_filt["estacao"].astype(str)
    df_map_filt["canal"] = df_map_filt["canal"].astype(int)

    print(">>> df_map_filt shape:", df_map_filt.shape)
    print(">>> df_map_filt head:\n", df_map_filt.head())


    if df_map_filt.empty:
        print("[AVISO] Nenhuma estação válida para plotar.")
        return

    plt.figure(figsize=(10, 8))

    for i, (_, row) in enumerate(df_map_filt.iterrows(), start=1):
        est = row["estacao"]
        canal = int(row["canal"])

        if est not in df_obs.columns:
            print(f"[AVISO] Estação {est} não encontrada na aba 'Dados' — pulando no gráfico.")
            continue

        df_obs_est = df_obs[["Data", est]].dropna().copy()
        df_sim_canal = df_sim[df_sim["gis_id"] == canal][["data", "flo_out"]].copy()

        # 🔑 AJUSTE CRÍTICO
        df_obs_est["Data"] = pd.to_datetime(df_obs_est["Data"])
        df_sim_canal["data"] = pd.to_datetime(df_sim_canal["data"])

        df_merge = pd.merge(
            df_obs_est,
            df_sim_canal,
            left_on="Data",
            right_on="data",
            how="inner"
        )   
        if df_merge.empty:
            print(f"[AVISO] Sem interseção temporal para {est} (canal {canal}).")
            continue

        df_merge.rename(columns={est: "Obs", "flo_out": "Sim"}, inplace=True)
        nse_val = nse(df_merge["Obs"], df_merge["Sim"])

        plt.subplot(len(df_map_filt), 1, i)
        plt.plot(df_merge["Data"], df_merge["Obs"], label="Observado", color="black")
        plt.plot(df_merge["Data"], df_merge["Sim"], label="Simulado", color="tab:blue")
        plt.title(f"Estação {est} (Canal {canal}) – NSE = {nse_val:.3f}")
        plt.ylabel("Vazão (m³/s)")
        plt.legend()
        plt.grid(True)

    plt.xlabel("Data")
    plt.tight_layout()

    # No VS Code/script, isso ajuda a janela não “sumir”
    plt.show(block=True)

# -----------------------------
# Aplicação de candidato (placeholder)
# -----------------------------
def apply_candidate_to_hru(
    txtinout_dir: Path,
    plan: Dict[str, Any],
    candidate: Dict[Tuple[str, str], float],
    planilha_path: Path,
) -> str:
    """Aplica o candidato escrevendo um arquivo ``calibration.cal`` (SWAT+).

    Este método é *seguro e rápido* porque evita editar dezenas de arquivos do TxtInOut
    e não relê o Excel a cada avaliação.

    Entradas:
      - plan: gerado por ``build_calibration_plan(planilha_path)`` e contém ``by_station``.
      - candidate: dict {(estacao, parametro): valor} com valores otimizados
      - planilha_path: mantido apenas por compatibilidade

    Retorna o caminho do arquivo ``calibration.cal`` gerado.
    """
    txtinout_dir = Path(txtinout_dir)
    cal_path = txtinout_dir / "calibration.cal"

    by_station = plan.get("by_station", {})
    if not by_station:
        raise ValueError("Plano de calibração vazio: 'by_station' não encontrado. Verifique build_calibration_plan().")

    updates: List[Dict[str, Any]] = []

    for (est, param), val in candidate.items():
        est = str(est).strip()
        param = str(param).strip().lower()

        if est not in by_station:
            continue

        # metadata do parâmetro (tipo / obj_typ)
        meta = None
        for spec in by_station[est].get("params", []):
            if str(spec.get("name", "")).strip().lower() == param:
                meta = spec
                break
        if meta is None:
            continue

        obj_typ = str(meta.get("obj_typ", "hru")).strip().lower()
        
        # Escolhe lista baseado no obj_typ
        if obj_typ in ("aqu", "bsn"):
            obj_list = by_station[est].get("subbasins") or []
        else:
            obj_list = by_station[est].get("hrus") or []
        
        # ⚠️ AVISO: Lista vazia = aplicação GLOBAL (pode causar sobreposição!)
        if not obj_list:
            print(f"\n⚠️ WARNING: Estação '{est}' com obj_list VAZIA → APLICAÇÃO GLOBAL do parâmetro '{param}'")
            print(f"   Isso significa que '{param}' será aplicado a TODOS os HRUs/objetos do modelo!")
            print(f"   Se houver múltiplas estações com lista vazia, a ÚLTIMA linha no calibration.cal prevalece.\n")

        chg_type = _map_tipo_to_chg_type(meta.get("tipo", "replace"))

        updates.append(
            {
                "name": param,
                "chg_type": chg_type,
                "val": float(val),
                "conds": 0,
                "lyr1": 0,
                "lyr2": 0,
                "year1": 0,
                "year2": 0,
                "day1": 0,
                "day2": 0,
                "obj_list": [int(h) for h in obj_list],
            }
        )

    _write_calibration_cal(str(cal_path), updates)

    return str(cal_path)


def gerar_calibration_inicial(txtinout_dir: Path, planilha_path: Path, txtinout_original: Path = None) -> str:
    """Gera o arquivo calibration.cal inicial baseado na planilha Excel.
    
    Lê as abas 'calibracao' e 'hru' da planilha e gera o calibration.cal
    com os valores mínimos dos parâmetros (para inicialização).
    
    Args:
        txtinout_dir: diretório TxtInOut onde será criado o calibration.cal
        planilha_path: caminho da planilha Excel com abas 'calibracao' e 'hru'
        txtinout_original: caminho do diretório TxtInOut original para usar como template (manutenção do formato)
    
    Returns:
        str: caminho do arquivo calibration.cal gerado
    
    OTIMIZAÇÃO #1: Usa cache para evitar ler Excel múltiplas vezes
    """
    txtinout_dir = Path(txtinout_dir)
    planilha_path = Path(planilha_path)
    cal_path = txtinout_dir / "calibration.cal"
    
    # Lê dados do Excel usando cache (OTIMIZAÇÃO #1)
    df_cal = _get_cached_dataframe(planilha_path, "calibracao")
    df_hru = _get_cached_dataframe(planilha_path, "hru")
    
    df_cal.columns = df_cal.columns.str.lower().str.strip()
    df_hru.columns = df_hru.columns.str.lower().str.strip()
    
    # Mapeia estação -> lista de HRUs e SUBBASINs
    # Se célula vazia/NaN -> lista vazia = aplicação GLOBAL
    hru_map = {}
    subbasin_map = {}
    for r in df_hru.itertuples(index=False):
        est = str(r.estacao).strip()
        
        # Trata NaN/vazio como lista vazia (aplicação global)
        hru_raw = str(r.hru).strip().lower()
        if hru_raw == 'nan' or not hru_raw:
            hru_list = []  # Vazio = aplicação global
        else:
            hru_list = [int(x.strip()) for x in hru_raw.split(",") if x.strip()]
        hru_map[est] = hru_list
        
        # Lê subbasins se a coluna existir
        if hasattr(r, 'subbasin'):
            subbasin_raw = str(r.subbasin).strip().lower()
            if subbasin_raw == 'nan' or not subbasin_raw:
                subbasin_list = []  # Vazio = aplicação global
            else:
                subbasin_list = [int(x.strip()) for x in subbasin_raw.split(",") if x.strip()]
            subbasin_map[est] = subbasin_list
    
    # Processa cada parâmetro de calibração
    updates = []
    for r in df_cal.itertuples(index=False):
        est = str(r.estacao).strip()
        
        # Verifica obj_typ para escolher lista correta
        obj_typ = str(r.obj_typ).strip().lower() if hasattr(r, 'obj_typ') else 'hru'
        
        # Se estação não está no mapa, usa lista vazia (aplicação global)
        if obj_typ in ('aqu', 'bsn'):
            obj_list = subbasin_map.get(est, [])
        else:
            obj_list = hru_map.get(est, [])
        
        # ⚠️ AVISO: Lista vazia = aplicação GLOBAL
        param_nome = str(r.parametro).strip().lower()
        if not obj_list:
            print(f"\n⚠️ WARNING: Estação '{est}' com obj_list VAZIA → APLICAÇÃO GLOBAL do parâmetro '{param_nome}'")
            print(f"   Isso significa que '{param_nome}' será aplicado a TODOS os HRUs/objetos do modelo!")
            print(f"   Se houver múltiplas estações com lista vazia, a ÚLTIMA linha no calibration.cal prevalece.\n")
        
        # Mapeia tipo de mudança
        tipo = str(r.tipo).strip().lower()
        chg_type = _map_tipo_to_chg_type(tipo)
        
        # Usa o valor mínimo para inicialização
        val = float(r.minimo)
        
        updates.append({
            "name": param_nome,
            "chg_type": chg_type,
            "val": val,
            "conds": 0,
            "lyr1": 0,
            "lyr2": 0,
            "year1": 0,
            "year2": 0,
            "day1": 0,
            "day2": 0,
            "obj_list": [int(h) for h in obj_list],
        })
    
    # Se informado, usa template do diretório original
    template_cal = None
    if txtinout_original:
        template_cal = str(Path(txtinout_original) / "calibration.cal")
    
    _write_calibration_cal(str(cal_path), updates, template_path=template_cal)
    
    return str(cal_path)


def _prepare_obs_long_map(
    df_obs: pd.DataFrame,
    df_map: pd.DataFrame,
    estacoes_interesse: List[str],
) -> pd.DataFrame:
    """Pré-processa observados em formato longo com canal mapeado (cacheável por execução)."""
    df_map_filt = df_map[df_map["estacao"].isin(estacoes_interesse)].copy()
    df_map_filt["estacao"] = df_map_filt["estacao"].astype(str)
    df_map_filt["canal"] = df_map_filt["canal"].astype(int)

    df_obs_long = df_obs.melt(
        id_vars=["Data"],
        value_vars=[c for c in estacoes_interesse if c in df_obs.columns],
        var_name="estacao",
        value_name="Obs",
    ).dropna(subset=["Obs"])

    return df_obs_long.merge(df_map_filt[["estacao", "canal"]], on="estacao", how="inner")


def _compute_nse_from_sim(
    df_sim: pd.DataFrame,
    df_obs: pd.DataFrame,
    df_map: pd.DataFrame,
    estacoes_interesse: List[str],
    df_obs_long_map: Optional[pd.DataFrame] = None,
) -> Tuple[float, Dict[str, float]]:
    """Calcula NSE médio e NSE por estação a partir do DataFrame de simulação (channel_sd_day).
    
    OTIMIZAÇÃO #4: Versão vectorizada (10x mais rápida que loop Python).
    """
    if "gis_id" not in df_sim.columns or "flo_out" not in df_sim.columns:
        raise KeyError("Colunas esperadas não encontradas em channel_sd_day.txt (gis_id, flo_out).")

    if df_obs_long_map is None:
        df_obs_long_map = _prepare_obs_long_map(df_obs, df_map, estacoes_interesse)

    df_merged = pd.merge(
        df_obs_long_map,
        df_sim[["gis_id", "data", "flo_out"]],
        left_on=["Data", "canal"],
        right_on=["data", "gis_id"],
        how="inner",
    ).rename(columns={"flo_out": "Sim"})

    def calc_nse_group(group):
        obs = group["Obs"]
        sim = group["Sim"]
        obs_mean = obs.mean()
        num = ((obs - sim) ** 2).sum()
        den = ((obs - obs_mean) ** 2).sum()
        if den == 0 or pd.isna(den):
            return np.nan
        return 1.0 - (num / den)

    nse_series = df_merged.groupby("estacao").apply(calc_nse_group)
    nse_by_station = {str(k): float(v) for k, v in nse_series.items() if not np.isnan(v)}

    if nse_by_station:
        nse_mean = float(np.mean(list(nse_by_station.values())))
    else:
        nse_mean = float("nan")

    return nse_mean, nse_by_station


def evaluate_default(
    txtinout_dir: Path,
    swat_exe_name: str,
    df_obs: pd.DataFrame,
    df_map: pd.DataFrame,
    estacoes_interesse: List[str],
    df_obs_long_map: Optional[pd.DataFrame] = None,
    verbose: bool = True,
) -> Tuple[float, Dict[str, float]]:
    """Roda o SWAT+ SEM aplicar modificações de parâmetros e retorna NSE médio + NSE por estação."""
    executar_swatplus(txtinout_dir, swat_exe_name, verbose=verbose)
    df_sim = ler_channel_output(txtinout_dir, verbose=verbose)
    return _compute_nse_from_sim(df_sim, df_obs, df_map, estacoes_interesse, df_obs_long_map=df_obs_long_map)

def evaluate_candidate(
    candidate: Dict[Tuple[str, str], float],
    plan: Dict[str, Any],
    txtinout_dir: Path,
    swat_exe_name: str,
    df_obs: pd.DataFrame,
    df_map: pd.DataFrame,
    estacoes_interesse: List[str],
    planilha_path: Path,
    df_obs_long_map: Optional[pd.DataFrame] = None,
    verbose: bool = False,
    return_timings: bool = False,  # 🔑 NOVO: retorna timings detalhados
    # 🚀 95 PPU: parâmetros opcionais para salvar simulações
    run_id: Optional[int] = None,
    canais_interesse: Optional[set] = None,
    canal_to_estacao: Optional[dict] = None,
    buffer_95ppu: Optional[Buffer95PPU] = None,
) -> Tuple[float, Dict[str, float], Optional[Dict[str, float]]]:
    """Aplica candidato -> roda SWAT+ -> lê channel -> calcula NSE por estação -> retorna NSE médio.
    
    Se return_timings=True, retorna tupla de 3 elementos: (mean_nse, nse_by_station, timings)
    Senão, retorna tupla de 2 elementos: (mean_nse, nse_by_station) - compatível com código antigo
    
    95 PPU: Se run_id for fornecido, salva simulação no CSV via buffer (otimizado).
    """
    timings = {} if return_timings else None
    
    # 1) aplica candidato
    if return_timings:
        t0 = time.time()
    apply_candidate_to_hru(txtinout_dir, plan, candidate, planilha_path=planilha_path)
    if return_timings:
        timings['apply_candidate'] = time.time() - t0

    # 2) roda SWAT+
    if return_timings:
        t0 = time.time()
    executar_swatplus(txtinout_dir, swat_exe_name, verbose=verbose)
    if return_timings:
        timings['executar_swat'] = time.time() - t0

    # 3) lê simulado
    if return_timings:
        t0 = time.time()
    df_sim = ler_channel_output(txtinout_dir, verbose=verbose)
    if return_timings:
        timings['ler_channel'] = time.time() - t0
    
    # 🚀 95 PPU: Salva simulação se run_id fornecido
    if run_id is not None and buffer_95ppu is not None:
        salvar_simulados_para_95ppu(
            df_sim=df_sim,
            run_id=run_id,
            df_map=df_map,
            estacoes_interesse=estacoes_interesse,
            output_csv=buffer_95ppu.output_csv,
            canais_interesse=canais_interesse,
            canal_to_estacao=canal_to_estacao,
            buffer=buffer_95ppu,
        )

    # 4) calcula NSE
    if return_timings:
        t0 = time.time()
    # OTIMIZAÇÃO #4: Usa função vectorizada (mais rápida)
    mean_nse, nse_by_station = _compute_nse_from_sim(
        df_sim, df_obs, df_map, estacoes_interesse, df_obs_long_map=df_obs_long_map
    )
    if return_timings:
        timings['calcular_nse'] = time.time() - t0
    
    # PyMoo espera -inf se NSE inválido (minimiza -NSE)
    if np.isnan(mean_nse) or not nse_by_station:
        mean_nse = float("-inf")
    
    if return_timings:
        return mean_nse, nse_by_station, timings
    else:
        return mean_nse, nse_by_station, None


# -----------------------------
# PyMoo
# -----------------------------
def _require_pymoo() -> None:
    """Importa PyMoo apenas quando necessário (evita quebrar quem só quer rodar simulação)."""
    try:
        import pymoo  # noqa: F401
    except Exception as e:
        raise ImportError(
            "PyMoo não está instalado/operante no seu ambiente. Instale com: pip install pymoo"
        ) from e


def make_problem(
    plan: Dict[str, Any],
    txtinout_dir: Path,
    work_txtinout_dir: Path,
    swat_exe_name: str,
    df_obs: pd.DataFrame,
    df_map: pd.DataFrame,
    estacoes_interesse: List[str],
    planilha_path: Path,
    df_obs_long_map: Optional[pd.DataFrame] = None,
    baseline_rec: Optional[Dict[str, Any]] = None,
    parallel_workspaces: Optional[List[Path]] = None,
):
    """Cria o Problem do PyMoo. Se baseline_rec for fornecido, ele entra como a primeira linha do histórico (eval_id=0).
    
    OTIMIZAÇÃO #1: Usa cache para evitar releitura de Excel
    """
    _require_pymoo()
    from pymoo.core.problem import Problem  # type: ignore

    # 🔑 CACHEAR DADOS DO EXCEL UMA VEZ usando cache (OTIMIZAÇÃO #1)
    try:
        df_cal = _get_cached_dataframe(planilha_path, "calibracao")
        df_hru = _get_cached_dataframe(planilha_path, "hru")
        df_cal.columns = df_cal.columns.str.lower().str.strip()
        df_hru.columns = df_hru.columns.str.lower().str.strip()
        
        # Mapeia estação -> lista de HRUs (vazio = aplicação global)
        hru_map = {}
        for r in df_hru.itertuples(index=False):
            est = str(r.estacao).strip()
            hru_raw = str(r.hru).strip().lower()
            if hru_raw == 'nan' or not hru_raw:
                hru_map[est] = []  # Vazio = aplicação global
            else:
                hru_map[est] = [int(x.strip()) for x in hru_raw.split(",") if x.strip()]
    except Exception as e:
        raise RuntimeError(f"Erro ao cachear dados do Excel para Problem: {e}") from e

    class SwatCalibrationProblem(Problem):
        def __init__(self):
            self.keys: List[Tuple[str, str]] = []
            xl, xu = [], []
            self.param_key_names: List[str] = []

            for est in plan["stations"]:
                for p in plan["by_station"][est]["params"]:
                    self.keys.append((est, p["name"]))
                    self.param_key_names.append(f"{est}__{p['name']}")
                    xl.append(float(p["min"]))
                    xu.append(float(p["max"]))

            # 🎯 LÓGICA HÍBRIDA: single vs multi-objective
            # 1 estação = single-objective (DE) | 2+ estações = multi-objective (NSGA-II)
            self.estacoes_ordem = list(estacoes_interesse)
            self.is_single_objective = len(self.estacoes_ordem) == 1
            n_objectives = 1 if self.is_single_objective else len(estacoes_interesse)
            super().__init__(n_var=len(self.keys), n_obj=n_objectives, xl=np.array(xl), xu=np.array(xu))
            
            self.history: List[Dict[str, Any]] = []
            self._eval_counter = 0
            # 🔑 ARMAZENA como atributo para evitar NameError no _evaluate
            self.work_txtinout_dir = work_txtinout_dir
            self.df_obs_long_map = df_obs_long_map
            self.parallel_workspaces = [Path(p) for p in (parallel_workspaces or [])]
            self._history_lock = threading.Lock()
            
            # 🏆 RASTREAMENTO DOS MELHORES NSEs POR ESTAÇÃO
            self._best_nse_by_station: Dict[str, float] = {}  # {estacao: melhor_nse}
            self._best_nse_rodada: Dict[str, int] = {}        # {estacao: rodada_do_melhor}
            
            # 🚀 95 PPU: PRÉ-PROCESSA mapeamento uma única vez (otimização)
            self._canais_interesse, self._canal_to_estacao = _preparar_mapeamento_95ppu(
                df_map, estacoes_interesse
            )
            
            # 🚀 95 PPU: BUFFER com flush periódico (otimização de I/O)
            output_95ppu_csv = _OUTPUT_95PPU_CSV or Path(
                self.work_txtinout_dir.parent / "simulacoes_95ppu.csv"
            )
            self._buffer_95ppu = Buffer95PPU(output_95ppu_csv, flush_interval=50)

            # Linha baseline (default) no histórico
            if baseline_rec is not None:
                self.history.append(baseline_rec)
        
        def _atualizar_e_formatar_melhores(self, eval_id: int, nse_by_station: Dict[str, float]) -> str:
            """Atualiza melhores NSEs e retorna string formatada para print."""
            melhores_str_parts = []
            
            for estacao, nse_atual in nse_by_station.items():
                # Atualiza se for o primeiro ou se for melhor
                if estacao not in self._best_nse_by_station or nse_atual > self._best_nse_by_station[estacao]:
                    self._best_nse_by_station[estacao] = nse_atual
                    self._best_nse_rodada[estacao] = eval_id
            
            # Formata string com todos os melhores
            for estacao in self.estacoes_ordem:
                if estacao in self._best_nse_by_station:
                    melhor_nse = self._best_nse_by_station[estacao]
                    melhor_rodada = self._best_nse_rodada[estacao]
                    melhores_str_parts.append(f"{estacao}={melhor_nse:.4f} (rodada {melhor_rodada})")
            
            if melhores_str_parts:
                return "   🏆 Melhores até agora: " + ", ".join(melhores_str_parts)
            return ""

        def _evaluate(self, X, out, *args, **kwargs):
            rows = np.atleast_2d(X)
            n_candidates = len(rows)
            
            # 🔍 DEBUG: mostra quantos candidatos estão sendo avaliados
            print(f"\n[_evaluate] Avaliando {n_candidates} candidato(s), workspaces disponíveis: {len(self.parallel_workspaces)}")

            # Usa paralelismo se houver workspaces E múltiplos candidatos
            if self.parallel_workspaces and n_candidates > 1:
                print(f"[PARALELO] Modo ativado: {n_candidates} candidatos em {len(self.parallel_workspaces)} workers")
                # 🎯 Inicializa objs conforme tipo (single vs multi-objective)
                if self.is_single_objective:
                    objs: List[float] = [9999.0] * len(rows)
                else:
                    objs: List[List[float]] = [[9999.0] * len(self.estacoes_ordem) for _ in range(len(rows))]
                workspace_queue: "queue.SimpleQueue[Path]" = queue.SimpleQueue()
                for ws in self.parallel_workspaces:
                    workspace_queue.put(ws)

                def run_row(idx: int, row: np.ndarray):
                    candidate = dict(zip(self.keys, map(float, row)))
                    ws = workspace_queue.get()
                    try:
                        # Incrementa contador ANTES da avaliação (para run_id correto)
                        with self._history_lock:
                            self._eval_counter += 1
                            run_id_atual = self._eval_counter
                        
                        # 🔇 OTIMIZAÇÃO: modo silencioso durante paralelismo (evita poluir terminal)
                        obj, nse_by_station, _ = evaluate_candidate(
                            candidate=candidate,
                            plan=plan,
                            txtinout_dir=ws,
                            swat_exe_name=swat_exe_name,
                            df_obs=df_obs,
                            df_map=df_map,
                            estacoes_interesse=estacoes_interesse,
                            planilha_path=planilha_path,
                            df_obs_long_map=self.df_obs_long_map,
                            verbose=False,  # 🚀 SILENCIOSO = MAIS RÁPIDO
                            return_timings=False,  # Desabilitado para paralelismo (evita overhead)
                            # 🚀 95 PPU: salva simulação via buffer
                            run_id=run_id_atual,
                            canais_interesse=self._canais_interesse,
                            canal_to_estacao=self._canal_to_estacao,
                            buffer_95ppu=self._buffer_95ppu,
                        )
                        return idx, candidate, obj, nse_by_station, None, run_id_atual
                    except Exception as exc:
                        return idx, candidate, float("nan"), {}, exc, None
                    finally:
                        workspace_queue.put(ws)

                with ThreadPoolExecutor(max_workers=len(self.parallel_workspaces)) as executor:
                    futures = [executor.submit(run_row, i, row) for i, row in enumerate(rows)]
                    for fut in as_completed(futures):
                        idx, candidate, obj, nse_by_station, err, run_id_atual = fut.result()

                        if err is not None:
                            with self._history_lock:
                                rec = {
                                    "eval_id": run_id_atual if run_id_atual else self._eval_counter + 1,
                                    "kind": "CALIB",
                                    "nse_mean": float("nan"),
                                    "error": str(err),
                                }
                                self.history.append(rec)
                            print(f"[PyMoo] Erro ao avaliar candidato: {err}")
                            # 🎯 Penalidade conforme tipo (single vs multi)
                            if self.is_single_objective:
                                objs[idx] = 9999.0
                            else:
                                objs[idx] = [9999.0] * len(self.estacoes_ordem)
                            continue

                        with self._history_lock:
                            eval_id = run_id_atual  # Usa o run_id já incrementado
                            rec = {
                                "eval_id": eval_id,
                                "kind": "CALIB",
                                "nse_mean": float(obj),
                            }
                            for key_name, val in zip(self.param_key_names, rows[idx]):
                                rec[key_name] = float(val)
                            for est, v in nse_by_station.items():
                                rec[f"nse_{est}"] = float(v)
                            self.history.append(rec)

                        # 🎯 Monta resultado conforme tipo (single vs multi)
                        params_str = ", ".join(
                            [f"{k[0]}:{k[1]}={candidate[(k[0], k[1])]:.6g}" for k in self.keys]
                        )
                        
                        # Atualiza e formata melhores NSEs
                        melhores_str = self._atualizar_e_formatar_melhores(eval_id, nse_by_station)
                        
                        if self.is_single_objective:
                            objs[idx] = -obj  # Single: minimiza -NSE_médio
                            print(f"\n📌 Rodada {eval_id} | NSE={obj:.6f}\n   {params_str}")
                            if melhores_str:
                                print(melhores_str)
                        else:
                            nse_vector = [-nse_by_station.get(est, float('nan')) for est in self.estacoes_ordem]
                            objs[idx] = nse_vector
                            nse_details = ", ".join([f"{est}={nse_by_station.get(est, float('nan')):.4f}" for est in self.estacoes_ordem])
                            print(f"\n📌 Rodada {eval_id} | NSE_médio={obj:.6f} | NSE_individual=[{nse_details}]\n   {params_str}")
                            if melhores_str:
                                print(melhores_str)

                print(f"[PARALELO] Concluído: {n_candidates} candidatos avaliados em paralelo")
                # 🎯 Reshape conforme tipo
                if self.is_single_objective:
                    out["F"] = np.array(objs).reshape(-1, 1)
                else:
                    out["F"] = np.array(objs)
                return

            # Modo serial (sem workspaces ou apenas 1 candidato)
            print(f"[SERIAL] Modo ativado: avaliando {n_candidates} candidato(s) sequencialmente")
            objs = []
            for row in rows:
                try:
                    candidate = dict(zip(self.keys, map(float, row)))
                    
                    # Incrementa contador ANTES da avaliação
                    self._eval_counter += 1
                    run_id_atual = self._eval_counter
                    
                    obj, nse_by_station, _ = evaluate_candidate(
                        candidate=candidate,
                        plan=plan,
                        txtinout_dir=self.work_txtinout_dir,
                        swat_exe_name=swat_exe_name,
                        df_obs=df_obs,
                        df_map=df_map,
                        estacoes_interesse=estacoes_interesse,
                        planilha_path=planilha_path,
                        df_obs_long_map=self.df_obs_long_map,
                        return_timings=False,  # Pode habilitar se quiser timing detalhado
                        # 🚀 95 PPU: salva simulação via buffer
                        run_id=run_id_atual,
                        canais_interesse=self._canais_interesse,
                        canal_to_estacao=self._canal_to_estacao,
                        buffer_95ppu=self._buffer_95ppu,
                    )
                    
                    # 🎯 Monta resultado conforme tipo (single vs multi)
                    if self.is_single_objective:
                        objs.append(-obj)  # Single: minimiza -NSE
                    else:
                        nse_vector = [-nse_by_station.get(est, float('nan')) for est in self.estacoes_ordem]
                        objs.append(nse_vector)  # Multi: minimiza -NSE de cada estação

                    rec = {
                        "eval_id": run_id_atual,
                        "kind": "CALIB",
                        "nse_mean": float(obj),
                    }
                    for key_name, val in zip(self.param_key_names, row):
                        rec[key_name] = float(val)
                    for est, v in nse_by_station.items():
                        rec[f"nse_{est}"] = float(v)

                    self.history.append(rec)

                    params_str = ", ".join(
                        [f"{k[0]}:{k[1]}={candidate[(k[0], k[1])]:.6g}" for k in self.keys]
                    )
                    
                    # Atualiza e formata melhores NSEs
                    melhores_str = self._atualizar_e_formatar_melhores(self._eval_counter, nse_by_station)
                    
                    # Print diferenciado para single vs multi
                    if self.is_single_objective:
                        print(f"\n📌 Rodada {self._eval_counter} | NSE={obj:.6f}\n   {params_str}")
                        if melhores_str:
                            print(melhores_str)
                    else:
                        nse_details = ", ".join([f"{est}={nse_by_station.get(est, float('nan')):.4f}" for est in self.estacoes_ordem])
                        print(f"\n📌 Rodada {self._eval_counter} | NSE_médio={obj:.6f} | NSE_individual=[{nse_details}]\n   {params_str}")
                        if melhores_str:
                            print(melhores_str)

                except Exception as e:
                    self._eval_counter += 1
                    print(f"[PyMoo] Erro ao avaliar candidato: {e}")
                    rec = {
                        "eval_id": self._eval_counter,
                        "kind": "CALIB",
                        "nse_mean": float("nan"),
                        "error": str(e),
                    }
                    self.history.append(rec)
                    # 🎯 Penalidade conforme tipo
                    if self.is_single_objective:
                        objs.append(9999.0)
                    else:
                        objs.append([9999.0] * len(self.estacoes_ordem))

            # 🎯 Reshape conforme tipo
            if self.is_single_objective:
                out["F"] = np.array(objs).reshape(-1, 1)
            else:
                out["F"] = np.array(objs)

    return SwatCalibrationProblem()


# =============================================================================
# REFINAMENTO DE INTERVALOS (POPULAÇÃO FINAL DO PYMOO)
# =============================================================================

def extrair_intervalos_refinados(
    res,
    problem,
    planilha_path: Path,
    metodo: str = "pop_completa",
    margem_seguranca: float = 0.10,
) -> pd.DataFrame:
    """Extrai intervalos refinados da população final do PyMoo.
    
    Usa a população final (já convergida pelo DE) para sugerir novos intervalos
    de calibração, economizando tempo em calibrações futuras.
    
    Args:
        res: Resultado do PyMoo (minimize)
        problem: Problema de otimização (tem problem.keys)
        planilha_path: Caminho da planilha original (para pegar estrutura)
        metodo: "pop_completa" (todos indivíduos) ou "top_50" (melhores 50%)
        margem_seguranca: Margem adicional (0.10 = ±10% do range encontrado)
    
    Returns:
        DataFrame com estrutura da aba 'calibracao' + intervalos sugeridos
    """
    if res is None or res.pop is None:
        print("[AVISO] PyMoo não retornou população final. Intervalos não serão extraídos.")
        return pd.DataFrame()
    
    # População final do PyMoo
    pop_final = res.pop
    X_final = pop_final.get("X")  # Shape: (pop_size, n_params)
    F_final = pop_final.get("F")
    
    # Para multi-objetivo, agrega objetivos em escalar
    if F_final.ndim > 1:
        F_final = F_final.max(axis=1)
    
    # Lê planilha original para pegar limites originais
    df_original = _get_cached_dataframe(planilha_path, "calibracao")
    df_original.columns = [c.strip().lower() for c in df_original.columns]
    
    # Cria mapeamento (estacao, parametro) -> limites originais
    limites_originais = {}
    for row in df_original.itertuples(index=False):
        est = str(getattr(row, "estacao"))
        par = str(getattr(row, "parametro")).strip().lower()
        minimo = float(getattr(row, "minimo"))
        maximo = float(getattr(row, "maximo"))
        limites_originais[(est, par)] = (minimo, maximo)
    
    # Extrai intervalos da população
    intervalos_sugeridos = []
    
    for i, (estacao, parametro) in enumerate(problem.keys):
        # Seleciona valores do parâmetro de acordo com método
        if metodo == "top_50":
            # Melhores 50% da população (PyMoo minimiza -NSE)
            top_k = max(5, int(len(F_final) * 0.5))
            indices_top = np.argsort(F_final)[:top_k]
            valores = X_final[indices_top, i]
        else:  # "pop_completa"
            valores = X_final[:, i]
        
        # Calcula min/max da população
        min_pop = float(valores.min())
        max_pop = float(valores.max())
        
        # Adiciona margem de segurança
        range_pop = max_pop - min_pop
        min_sugerido = min_pop - range_pop * margem_seguranca
        max_sugerido = max_pop + range_pop * margem_seguranca
        
        # Clamp nos limites originais (não ultrapassar físico)
        if (estacao, parametro) in limites_originais:
            lim_min, lim_max = limites_originais[(estacao, parametro)]
            min_sugerido = max(min_sugerido, lim_min)
            max_sugerido = min(max_sugerido, lim_max)
        
        # Estatísticas adicionais
        desvio = float(valores.std())
        mediana = float(np.median(valores))
        # Para multi-objetivo, res.X é matriz (pega primeira solução do Pareto)
        melhor = float(res.X[i]) if (res.X is not None and res.X.ndim == 1) else (float(res.X[0, i]) if res.X is not None else np.nan)
        
        # Redução do intervalo (%)
        if (estacao, parametro) in limites_originais:
            lim_min, lim_max = limites_originais[(estacao, parametro)]
            range_original = lim_max - lim_min
            range_novo = max_sugerido - min_sugerido
            reducao_pct = ((range_original - range_novo) / range_original * 100) if range_original > 0 else 0
        else:
            reducao_pct = 0
        
        intervalos_sugeridos.append({
            'estacao': estacao,
            'parametro': parametro,
            'minimo_original': limites_originais.get((estacao, parametro), (np.nan, np.nan))[0],
            'maximo_original': limites_originais.get((estacao, parametro), (np.nan, np.nan))[1],
            'minimo_sugerido': min_sugerido,
            'maximo_sugerido': max_sugerido,
            'melhor_valor': melhor,
            'mediana_populacao': mediana,
            'desvio_populacao': desvio,
            'reducao_intervalo_%': reducao_pct,
        })
    
    df_sugerido = pd.DataFrame(intervalos_sugeridos)
    
    # Merge com informações adicionais da planilha original (tipo, obj_typ, etc)
    df_info = df_original[['estacao', 'parametro', 'tipo', 'obj_typ']].copy()
    df_info['estacao'] = df_info['estacao'].astype(str)
    df_info['parametro'] = df_info['parametro'].astype(str).str.strip().str.lower()
    
    df_final = pd.merge(
        df_sugerido,
        df_info,
        on=['estacao', 'parametro'],
        how='left'
    )
    
    return df_final


def exportar_intervalos_sugeridos(
    res,
    problem,
    planilha_path: Path,
    arquivo_saida: Path,
    metodo: str = "pop_completa",
    margem_seguranca: float = 0.10,
    metadados: Optional[Dict[str, Any]] = None,
) -> None:
    """Exporta intervalos refinados para Excel.
    
    Cria arquivo com intervalos sugeridos baseados na população final do PyMoo.
    
    Args:
        res: Resultado do PyMoo
        problem: Problema de otimização
        planilha_path: Planilha original
        arquivo_saida: Arquivo Excel de saída
        metodo: Método de extração ("pop_completa" ou "top_50")
        margem_seguranca: Margem adicional (padrão 10%)
        metadados: Informações adicionais (NSE, gerações, etc)
    """
    df_intervalos = extrair_intervalos_refinados(
        res=res,
        problem=problem,
        planilha_path=planilha_path,
        metodo=metodo,
        margem_seguranca=margem_seguranca,
    )
    
    if df_intervalos.empty:
        print("[AVISO] Não foi possível extrair intervalos sugeridos.")
        return
    
    arquivo_saida = Path(arquivo_saida)
    
    # Adiciona abas ao arquivo Excel existente (mode='a' = append)
    with pd.ExcelWriter(arquivo_saida, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        # Aba 0: Metadados (informações da calibração) - PRIMEIRA ABA para servir como cabeçalho
        if metadados:
            # Reorganiza metadados para apresentação mais clara
            info_calibracao = {
                '=== INFORMAÇÕES DA CALIBRAÇÃO ===': '',
                'Data da Calibração': metadados.get('data_calibracao', ''),
                'Número de Gerações': metadados.get('n_geracoes', ''),
                'Tamanho da População': metadados.get('tamanho_populacao', ''),
                'Tempo Total de Calibração': metadados.get('tempo_total_calibracao', ''),
                '': '',
                '=== PERÍODO DE SIMULAÇÃO ===': '',
                'Período': metadados.get('periodo_simulacao', ''),
                'Warmup (anos)': metadados.get('warmup_anos', ''),
                ' ': '',
                '=== DESEMPENHO (NSE) ===': '',
                'NSE Baseline (antes)': metadados.get('nse_baseline', ''),
                'NSE Melhor (depois)': metadados.get('nse_melhor', ''),
                'Ganho de NSE': metadados.get('ganho_nse', ''),
                '  ': '',
                '=== CONFIGURAÇÕES DE EXTRAÇÃO ===': '',
                'Método de Extração': metadados.get('metodo_extracao', ''),
                'Margem de Segurança (%)': metadados.get('margem_seguranca_%', ''),
                '   ': '',
                '=== ARQUIVO ORIGEM ===': '',
                'Arquivo de Resultados': metadados.get('arquivo_origem', ''),
                'Tempo (segundos)': metadados.get('tempo_total_segundos', ''),
            }
            
            df_meta = pd.DataFrame(list(info_calibracao.items()), columns=['Informação', 'Valor'])
            df_meta.to_excel(writer, sheet_name='RESUMO', index=False)
        
        # Aba 1: Intervalos sugeridos (formato para substituir na planilha original)
        df_export = df_intervalos[[
            'estacao', 'parametro', 'tipo', 
            'minimo_sugerido', 'maximo_sugerido', 'obj_typ'
        ]].copy()
        df_export.rename(columns={
            'minimo_sugerido': 'minimo',
            'maximo_sugerido': 'maximo',
        }, inplace=True)
        df_export.to_excel(writer, sheet_name='calibracao_refinada', index=False)
        
        # Aba 2: Comparação (original vs sugerido com estatísticas)
        df_comparacao = df_intervalos[[
            'estacao', 'parametro',
            'minimo_original', 'maximo_original',
            'minimo_sugerido', 'maximo_sugerido',
            'melhor_valor', 'mediana_populacao', 'desvio_populacao',
            'reducao_intervalo_%'
        ]].copy()
        df_comparacao.to_excel(writer, sheet_name='comparacao', index=False)
    
    print(f"\n{'='*70}")
    print(f"✅ INTERVALOS SUGERIDOS ADICIONADOS AO EXCEL")
    print(f"{'='*70}")
    print(f"Arquivo: {arquivo_saida.name}")
    print(f"Novas abas criadas:")
    if metadados:
        print(f"  • RESUMO              - Informações da calibração")
    print(f"  • calibracao_refinada - Formato pronto para usar")
    print(f"  • comparacao          - Original vs Sugerido + estatísticas")
    print(f"\n💡 Todas as informações estão agora em UM ÚNICO arquivo Excel!")
    print(f"{'='*70}\n")


def calibrate_pymoo(
    txtinout_dir: Path,
    swat_exe_name: str,
    obs_file: Path,
    planilha: Path,
    n_gen: int = 2,
    pop_size: int = 2,
    resultados_csv: Optional[Path] = None,
    resultados_xlsx: Optional[Path] = None,
    sim_start_year: int = 2010,
    sim_end_year: int = 2020,
    warmup_years: int = 0,
    work_txtinout_dir: Optional[Path] = None,
    baseline_nse_mean: Optional[float] = None,
    baseline_nse_by_station: Optional[Dict[str, float]] = None,
    # 🔑 NOVOS PARÂMETROS: evitar releitura de dados
    df_obs: Optional[pd.DataFrame] = None,
    df_map: Optional[pd.DataFrame] = None,
    estacoes_interesse: Optional[List[str]] = None,
    parallel_workers: int = 1,
    keep_parallel_workspaces: bool = False,
    enable_profiling: bool = True,  # 🔑 NOVO: habilita profiling
) -> Dict[str, Any]:
    """Executa calibração via PyMoo com seleção automática de algoritmo e exporta histórico.
    
    🎯 LÓGICA HÍBRIDA (AUTOMÁTICA):
    - **1 estação**  → DE (Single-Objective): otimiza NSE médio (mais eficiente)
    - **2+ estações** → NSGA-II (Multi-Objective): otimiza NSE de cada estação individualmente
    
    Vantagens da abordagem multi-objetivo (2+ estações):
    - Evita mascarar estações com NSE ruim
    - Permite análise de trade-offs entre estações
    - Garante calibração balanceada (critério: maior NSE mínimo)
    
    Vantagens do single-objective (1 estação):
    - Convergência mais rápida
    - Menor overhead computacional
    - Algoritmo DE otimizado para problemas escalares

    Segurança: por padrão, cria uma cópia do TxtInOut e trabalha nela. Se work_txtinout_dir for fornecido,
    assume que já é uma cópia de trabalho e NÃO copia novamente.
    """
    # 🔥 PROFILER: inicializa
    profiler = ProfilingTimer(enabled=enable_profiling)
    
    txtinout_dir = Path(txtinout_dir)
    planilha = Path(planilha)
    obs_file = Path(obs_file)

    # 1) define workspace
    profiler.start("1_workspace_setup")
    if work_txtinout_dir is None:
        work_txtinout_dir = criar_copia_txtinout(txtinout_dir)
    else:
        work_txtinout_dir = Path(work_txtinout_dir)
    profiler.stop("1_workspace_setup")

    # 2) ajusta time.sim + print.prt no workspace
    profiler.start("2_ajustar_configs")
    ajustar_time_sim(work_txtinout_dir, sim_start_year=sim_start_year, sim_end_year=sim_end_year, warmup_years=warmup_years)
    ajustar_print_prt(work_txtinout_dir)
    profiler.stop("2_ajustar_configs", verbose=False)

    # 3) lê observados (período útil de avaliação: após warmup) - reutiliza dados se foram passados
    profiler.start("3_ler_dados_observados")
    if df_obs is None or df_map is None or estacoes_interesse is None:
        eval_start_year = sim_start_year + warmup_years
        df_obs, df_map, estacoes_interesse = ler_dados_observados(
            obs_file=obs_file,
            planilha_param=planilha,
            inicio=pd.Timestamp(f"{eval_start_year}-01-01"),
            fim=pd.Timestamp(f"{sim_end_year}-12-31"),
        )
    profiler.stop("3_ler_dados_observados", verbose=False)

    # 4) plano de calibração
    profiler.start("4_build_calibration_plan")
    plan = build_calibration_plan(planilha)
    profiler.stop("4_build_calibration_plan", verbose=False)

    # 4.1) Pré-processa observados (cacheável por execução)
    profiler.start("4.1_preprocess_observados")
    df_obs_long_map = _prepare_obs_long_map(df_obs, df_map, estacoes_interesse)
    profiler.stop("4.1_preprocess_observados", verbose=False)

    # 5) baseline (default) — APENAS se foi passado explicitamente
    profiler.start("5_baseline_evaluation")
    # Não calcula baseline automaticamente - usa apenas se fornecido pelo main
    # Se baseline_nse_mean for None, permanece None (calibração sem baseline)
    if baseline_nse_mean is not None:
        print("\n[INFO] Usando NSE baseline fornecido externamente")
    else:
        print("\n[INFO] Calibração sem baseline de referência (economiza 1 simulação SWAT+)")
    profiler.stop("5_baseline_evaluation")

    # imprime baseline no terminal (se fornecido)
    if baseline_nse_mean is not None:
        print("\n[OK] NSE BASELINE (referência) = {:.6f}".format(float(baseline_nse_mean)))
        if baseline_nse_by_station:
            det = ", ".join([f"{k}={v:.4f}" for k, v in baseline_nse_by_station.items()])
            print(f"   NSE por estação: {det}")
    else:
        print("[INFO] Calibração prosseguirá sem baseline (nse_baseline=NaN, ganho_nse=NaN no Excel)")

    # baseline record para o Excel
    baseline_rec: Dict[str, Any] = {
        "eval_id": 0,
        "kind": "DEFAULT",
        "nse_mean": float(baseline_nse_mean) if baseline_nse_mean is not None else float('nan'),
    }
    if baseline_nse_by_station:
        for est, v in baseline_nse_by_station.items():
            baseline_rec[f"nse_{est}"] = float(v)

    # 6) cria workspaces paralelos (se solicitado)
    profiler.start("6_create_parallel_workspaces")
    parallel_workspaces: List[Path] = []
    if parallel_workers and parallel_workers > 1:
        print(f"\n[PARALELO] Criando {parallel_workers} workspaces paralelos...")
        parallel_workspaces = _create_parallel_workspaces(work_txtinout_dir, parallel_workers)
        print(f"[PARALELO] Workspaces criados: {len(parallel_workspaces)}")
    else:
        print(f"\n[SERIAL] Modo serial (parallel_workers={parallel_workers})")
    profiler.stop("6_create_parallel_workspaces")

    # 7) monta problema e roda otimização
    profiler.start("7_make_problem")
    problem = make_problem(
        plan=plan,
        txtinout_dir=work_txtinout_dir,
        work_txtinout_dir=work_txtinout_dir,
        swat_exe_name=swat_exe_name,
        df_obs=df_obs,
        df_map=df_map,
        estacoes_interesse=estacoes_interesse,
        planilha_path=planilha,
        df_obs_long_map=df_obs_long_map,
        baseline_rec=baseline_rec,
        parallel_workspaces=parallel_workspaces,
    )
    profiler.stop("7_make_problem", verbose=False)

    _require_pymoo()
    from pymoo.optimize import minimize  # type: ignore
    
    # 🎯 LÓGICA HÍBRIDA: escolhe algoritmo baseado no número de estações
    n_estacoes = len(estacoes_interesse)
    
    if n_estacoes == 1:
        # SINGLE-OBJECTIVE: DE (mais eficiente para 1 objetivo)
        from pymoo.algorithms.soo.nonconvex.de import DE  # type: ignore
        algorithm = DE(
            pop_size=pop_size,
            elementwise=False,  # Avaliação em lote (compatível com paralelismo)
        )
        print(f"\n[PYMOO] Algoritmo DE (Single-Objective) configurado: pop_size={pop_size}")
        print(f"[INFO] Otimizando NSE médio de 1 estação: {estacoes_interesse[0]}")
    else:
        # MULTI-OBJECTIVE: NSGA-II (otimiza NSE de cada estação individualmente)
        from pymoo.algorithms.moo.nsga2 import NSGA2  # type: ignore
        algorithm = NSGA2(
            pop_size=pop_size,
            eliminate_duplicates=True,  # Remove soluções duplicadas
        )
        print(f"\n[PYMOO] Algoritmo NSGA-II (Multi-Objective) configurado: pop_size={pop_size}, n_objectives={n_estacoes}")
        print(f"[INFO] Estações sendo otimizadas individualmente: {', '.join(estacoes_interesse)}")
    
    res = None
    try:
        print(f"\n{'='*70}")
        print(f"INICIANDO OTIMIZAÇÃO: {n_gen} gerações com população de {pop_size}")
        if parallel_workspaces:
            print(f"Modo PARALELO: {len(parallel_workspaces)} workers")
        else:
            print(f"Modo SERIAL")
        print(f"{'='*70}\n")
        
        # 🔥 PROFILER: timing da otimização
        profiler.start("8_pymoo_optimization")
        res = minimize(problem, algorithm, ('n_gen', n_gen), verbose=True)
        profiler.stop("8_pymoo_optimization")
        
        print(f"\n{'='*70}")
        print(f"OTIMIZAÇÃO CONCLUÍDA")
        print(f"{'='*70}\n")
    finally:
        # 🚀 95 PPU: FLUSH FINAL do buffer (garante que todos os dados foram salvos)
        if hasattr(problem, '_buffer_95ppu'):
            problem._buffer_95ppu.flush()
            print(f"\n[95PPU] ✅ Buffer final salvo em: {problem._buffer_95ppu.output_csv}\n")
        
        profiler.start("9_cleanup_workspaces")
        if parallel_workspaces and not keep_parallel_workspaces:
            for ws in parallel_workspaces:
                shutil.rmtree(ws, ignore_errors=True)
            print("[OK] Workspaces paralelos removidos.")
        profiler.stop("9_cleanup_workspaces", verbose=False)

    # 7) Exibe melhores NSE individuais (já rastreados durante as rodadas)
    print(f"\n{'='*70}")
    print(f"CALIBRAÇÃO FINALIZADA - MELHORES NSE INDIVIDUAIS")
    print(f"{'='*70}")
    
    # Simplesmente pega os valores que JÁ foram rastreados durante a calibração
    for estacao in problem.estacoes_ordem:
        if estacao in problem._best_nse_by_station:
            melhor_nse = problem._best_nse_by_station[estacao]
            rodada = problem._best_nse_rodada[estacao]
            print(f"  {estacao}: NSE = {melhor_nse:.6f} (encontrado na rodada {rodada})")
        else:
            print(f"  {estacao}: NSE = N/A")
    
    print(f"{'='*70}\n")

    # 7.1) Reconstrói os melhores parâmetros de cada estação a partir do histórico
    # Cada estação pode ter seu melhor NSE em rodadas diferentes
    best_candidate: Dict[Tuple[str, str], float] = {}
    
    for estacao in problem.estacoes_ordem:
        if estacao not in problem._best_nse_rodada:
            continue
        
        # Rodada onde esta estação teve o melhor NSE
        melhor_rodada_id = problem._best_nse_rodada[estacao]
        
        # Busca o registro correspondente no histórico
        registro_melhor = None
        for rec in problem.history:
            if rec.get("eval_id") == melhor_rodada_id:
                registro_melhor = rec
                break
        
        if registro_melhor is None:
            print(f"[AVISO] Rodada {melhor_rodada_id} da estação {estacao} não encontrada no histórico")
            continue
        
        # Extrai os parâmetros desta estação daquele registro
        # Os parâmetros estão salvos como "ESTACAO__PARAMETRO"
        for key_name in problem.param_key_names:
            if key_name.startswith(f"{estacao}__"):
                param_name = key_name.split("__", 1)[1]  # Remove prefixo da estação
                if key_name in registro_melhor:
                    best_candidate[(estacao, param_name)] = float(registro_melhor[key_name])
    
    # 7.2) Aplica os melhores parâmetros combinados no calibration.cal
    if best_candidate:
        print(f"\n{'='*70}")
        print(f"📝 APLICANDO MELHORES PARÂMETROS NO WORKSPACE")
        print(f"{'='*70}")
        print(f"Combinando parâmetros das rodadas onde cada estação teve seu melhor NSE:")
        for estacao in problem.estacoes_ordem:
            if estacao in problem._best_nse_rodada:
                rodada = problem._best_nse_rodada[estacao]
                params_estacao = [key for key in best_candidate.keys() if key[0] == estacao]
                print(f"  {estacao}: {len(params_estacao)} parâmetro(s) da rodada {rodada}")
        print(f"Total: {len(best_candidate)} parâmetro(s) combinado(s)")
        
        try:
            apply_candidate_to_hru(
                txtinout_dir=work_txtinout_dir,
                plan=plan,
                candidate=best_candidate,
                planilha_path=planilha,
            )
            print(f"\n✅ calibration.cal atualizado com os melhores parâmetros em:")
            print(f"   {work_txtinout_dir / 'calibration.cal'}")
            print(f"{'='*70}\n")
        except Exception as e:
            print(f"⚠️  Erro ao aplicar melhor solução: {e}\n")
    else:
        print(f"\n⚠️  AVISO: Nenhum parâmetro foi extraído para aplicar no calibration.cal\n")

    # 8) exporta histórico
    profiler.start("10_export_results")
    if resultados_xlsx is not None:
        _export_history_to_excel(problem.history, Path(resultados_xlsx))

    # Mantém compatibilidade: csv simples (opcional)
    if resultados_csv is not None:
        resultados_csv = Path(resultados_csv)
        dfh = pd.DataFrame(problem.history)
        dfh.to_csv(resultados_csv, index=False, encoding="utf-8")
    
    # 9) NOVO: Exporta intervalos sugeridos como abas adicionais no mesmo arquivo
    if resultados_xlsx is not None and res is not None:
        # Usa o MESMO arquivo xlsx (adiciona abas ao invés de criar arquivo separado)
        xlsx_path = Path(resultados_xlsx)
        intervalos_file = xlsx_path  # MESMO ARQUIVO!
        
        # Pega tempo de calibração do profiler
        tempo_calibracao_segundos = profiler.get_timing("8_pymoo_optimization")
        tempo_calibracao_minutos = tempo_calibracao_segundos / 60.0
        tempo_calibracao_horas = tempo_calibracao_segundos / 3600.0
        
        # Formata tempo de forma legível
        if tempo_calibracao_horas >= 1:
            tempo_formatado = f"{tempo_calibracao_horas:.2f} horas"
        elif tempo_calibracao_minutos >= 1:
            tempo_formatado = f"{tempo_calibracao_minutos:.2f} minutos"
        else:
            tempo_formatado = f"{tempo_calibracao_segundos:.2f} segundos"
        
        # Metadados da calibração: usa melhores NSE individuais rastreados
        algoritmo_usado = 'DE (Single-Objective)' if n_estacoes == 1 else 'NSGA-II (Multi-Objective)'
        
        # Calcula NSE médio dos melhores individuais
        if problem._best_nse_by_station:
            nse_melhor_medio = float(np.mean(list(problem._best_nse_by_station.values())))
        else:
            nse_melhor_medio = np.nan
        
        ganho_nse = (nse_melhor_medio - float(baseline_nse_mean)) if (baseline_nse_mean is not None and not np.isnan(nse_melhor_medio)) else np.nan
        
        metadados = {
            'data_calibracao': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            'n_geracoes': n_gen,
            'tamanho_populacao': pop_size,
            'tempo_total_calibracao': tempo_formatado,
            'tempo_total_segundos': round(tempo_calibracao_segundos, 2),
            'nse_melhor': nse_melhor_medio,
            'nse_baseline': float(baseline_nse_mean) if baseline_nse_mean is not None else np.nan,
            'ganho_nse': ganho_nse,
            'periodo_simulacao': f"{sim_start_year}-{sim_end_year}",
            'warmup_anos': warmup_years,
            'metodo_extracao': 'pop_completa',
            'margem_seguranca_%': 10.0,
            'arquivo_origem': xlsx_path.name,
            'algoritmo': algoritmo_usado,
            'n_objetivos': n_estacoes,
        }
        
        try:
            exportar_intervalos_sugeridos(
                res=res,
                problem=problem,
                planilha_path=planilha,
                arquivo_saida=intervalos_file,
                metodo="pop_completa",
                margem_seguranca=0.10,
                metadados=metadados,
            )
        except Exception as e:
            print(f"\n[AVISO] Não foi possível exportar intervalos sugeridos: {e}")
    
    profiler.stop("10_export_results", verbose=False)
    
    # 🔥 RELATÓRIO FINAL DE PROFILING
    profiler.report()

    # Retorna resultado: melhores NSE individuais rastreados
    best_f_return = problem._best_nse_by_station.copy() if problem._best_nse_by_station else None
    best_f_mean = float(np.mean(list(problem._best_nse_by_station.values()))) if problem._best_nse_by_station else None
    
    return {
        "workspace_txtinout": str(work_txtinout_dir),
        "result": res,
        "best_candidate": best_candidate,
        "best_nse_by_station": best_f_return,  # 🔑 Dict com melhores NSE individuais
        "best_nse_mean": best_f_mean,  # 🔑 Média dos melhores individuais
        "best_nse_rodadas": problem._best_nse_rodada.copy() if problem._best_nse_rodada else None,  # 🔑 Rodadas dos melhores
        "history": problem.history,
        "baseline_nse_mean": float(baseline_nse_mean) if baseline_nse_mean is not None else None,
        "baseline_nse_by_station": baseline_nse_by_station,
        "profiling_timings": profiler.timings,
        "algorithm_used": 'DE' if n_estacoes == 1 else 'NSGA-II',
        "n_objectives": n_estacoes,
    }
