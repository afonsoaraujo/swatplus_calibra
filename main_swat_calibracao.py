# -*- coding: utf-8 -*-
"""main_swat_calibracao.py

Este script SEMPRE executa:
1) RUN DEFAULT (sem alterações de parâmetros) -> imprime NSE e (opcionalmente) plota
2) CALIBRAÇÃO (PyMoo/DE) -> imprime cada rodada e exporta Excel com histórico

Uso (Windows):
  python main_swat_calibracao.py

Exemplo:
  python main_swat_calibracao.py --sim_start 2010 --sim_end 2020 --warmup 2 --n_gen 20 --pop_size 40
"""

from __future__ import annotations

import argparse
import sys
import traceback
from datetime import datetime
from pathlib import Path

import pandas as pd

from config_swat_calibracao import (
    TXTINOUT_DIR,
    COPIA_BASE_DIR,
    OBS_FILE,
    PLANILHA,
    FILE_CIO,
    SWAT_EXE,
    N_GEN,
    POP_SIZE,
    N_WORKERS,
    EXECUTAR_DEFAULT,
)

# -----------------------------
# Período de simulação (EDITE AQUI se preferir não usar CLI)
# -----------------------------
# Período de simulação completo:
SIM_START_YEAR_DEFAULT = 1998
SIM_END_YEAR_DEFAULT = 2018
# Warmup em anos A PARTIR do ano inicial (ex.: 3 => warmup de 1998-2000, avaliação de 2001-2018)
WARMUP_YEARS_DEFAULT = 3

from lib_swat_calibracao import (
    criar_copia_txtinout,
    ajustar_time_sim,
    ajustar_print_prt,
    ler_dados_observados,
    ler_channel_output,
    calcular_nse_plotar,
    evaluate_default,
    calibrate_pymoo,
    copiar_file_cio_do_script,
    gerar_calibration_inicial,
    clear_excel_cache,
    # 🚀 95 PPU: novas funções
    salvar_simulados_para_95ppu,
    set_output_95ppu_csv,
    calcular_e_exportar_95ppu,
)


# =============================================================================
# DUAL LOGGER: redireciona print() para console E arquivo
# =============================================================================
class DualLogger:
    """Redireciona print() para console E arquivo simultaneamente."""
    def __init__(self, arquivo_log):
        self.terminal = sys.stdout
        self.log = open(arquivo_log, 'w', encoding='utf-8', buffering=1)  # Line buffering = flush automático a cada linha
    
    def write(self, message):
        self.terminal.write(message)  # Escreve no console
        self.log.write(message)        # Escreve no arquivo
    
    def flush(self):
        self.terminal.flush()
        self.log.flush()
    
    def close(self):
        self.log.close()


def executar_default_e_plotar(work_txtinout: Path, sim_start: int, sim_end: int, warmup: int, do_plot: bool = True):
    """Executa o SWAT+ default (arquivo ORIGINAL, sem alterações) e retorna NSE + dados lidos."""
    
    # Dados observados começam APÓS o warmup (período útil de avaliação)
    eval_start = sim_start + warmup
    
    df_obs, df_map, estacoes = ler_dados_observados(
        obs_file=OBS_FILE,
        planilha_param=PLANILHA,
        inicio=pd.Timestamp(f"{eval_start}-01-01"),
        fim=pd.Timestamp(f"{sim_end}-12-31"),
    )

    nse_mean, nse_by_station = evaluate_default(
        txtinout_dir=work_txtinout,
        swat_exe_name=SWAT_EXE,
        df_obs=df_obs,
        df_map=df_map,
        estacoes_interesse=estacoes,
    )

    print("\n================ DEFAULT (SEM ALTERAÇÕES) ================")
    print(f"Workspace: {work_txtinout}")
    print(f"NSE médio DEFAULT = {nse_mean:.6f}")
    if nse_by_station:
        det = ", ".join([f"{k}={v:.4f}" for k, v in nse_by_station.items()])
        print(f"NSE por estação: {det}")
    print("=========================================================\n")

    if do_plot:
        # Lê a simulação gerada no default e plota (apenas uma vez)
        df_sim = ler_channel_output(work_txtinout)
        calcular_nse_plotar(df_sim, df_obs, df_map, estacoes)

    return nse_mean, nse_by_station, df_obs, df_map, estacoes


def main():
    # 🔥 CRÍTICO: Limpa cache do Excel para garantir que mudanças sejam lidas
    clear_excel_cache()
    print("✅ Cache de Excel limpo - arquivos serão relidos do disco\n")
    
    # Gera timestamp PRIMEIRO (será usado para log e xlsx)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    
    # 📁 Cria pasta de execução para organizar os resultados
    exec_dir = Path(f"execucoes/exec_{timestamp}")
    exec_dir.mkdir(parents=True, exist_ok=True)
    
    # Ativa logging dual (console + arquivo) na pasta de execução
    arquivo_log = exec_dir / f"log_calibracao_{timestamp}.txt"
    logger = DualLogger(arquivo_log)
    sys.stdout = logger
    
    print(f"📁 Pasta de execução: {exec_dir}")
    print(f"📝 Log sendo salvo em: {arquivo_log}")
    print(f"{'='*70}\n")
    
    try:
        # ==================================================================
        # INÍCIO DO BLOCO PRINCIPAL (COM TRATAMENTO DE ERRO)
        # ==================================================================
        
        parser = argparse.ArgumentParser(description="SWAT+ calibração (sempre roda default + calibração)")
        parser.add_argument("--sim_start", type=int, default=SIM_START_YEAR_DEFAULT, help="Ano inicial da simulação completa (ex.: 2010)")
        parser.add_argument("--sim_end", type=int, default=SIM_END_YEAR_DEFAULT, help="Ano final da simulação (ex.: 2020)")
        parser.add_argument("--warmup", type=int, default=WARMUP_YEARS_DEFAULT, help="Anos de aquecimento A PARTIR do ano inicial (ex.: 3 => avaliação começa 3 anos depois)")

        parser.add_argument("--n_gen", type=int, default=N_GEN, help="Número de gerações do DE (PyMoo)")
        parser.add_argument("--pop_size", type=int, default=POP_SIZE, help="Tamanho da população do DE (PyMoo)")
        parser.add_argument("--n_workers", type=int, default=N_WORKERS, help="Número de workers paralelos (1 = serial)")
        parser.add_argument("--xlsx", type=str, default=None, help="Excel de histórico (com destaque do melhor NSE). Se não especificado, usa timestamp (ex: resultados_calibracao_20260205_143045.xlsx)")
        parser.add_argument("--no_plot", action="store_true", help="Não gerar gráfico no default")
        parser.add_argument("--executar_default", type=lambda x: x.lower() in ('true', 'sim', 's', '1', 'yes'), 
                            default=None, help="Executar baseline default (True/False). Se omitido, usa valor do config.")
        
        args = parser.parse_args()
        
        # Define se executa default: CLI tem prioridade, senão usa config
        executar_default = args.executar_default if args.executar_default is not None else EXECUTAR_DEFAULT

        # 🔍 DIAGNÓSTICO: mostra valores lidos
        print(f"\n{'='*70}")
        print(f"CONFIGURAÇÃO LIDA:")
        print(f"  N_GEN (config) = {N_GEN}")
        print(f"  POP_SIZE (config) = {POP_SIZE}")
        print(f"  N_WORKERS (config) = {N_WORKERS}")
        print(f"  EXECUTAR_DEFAULT (config) = {EXECUTAR_DEFAULT}")
        print(f"  --n_gen (args) = {args.n_gen}")
        print(f"  --pop_size (args) = {args.pop_size}")
        print(f"  --n_workers (args) = {args.n_workers}")
        print(f"  --executar_default (args) = {args.executar_default}")
        print(f"  → EXECUTAR_DEFAULT (final) = {executar_default}")
        print(f"{'='*70}\n")

        # Usa o mesmo timestamp para xlsx se não foi especificado (e coloca na pasta de execução)
        if args.xlsx is None:
            args.xlsx = str(exec_dir / f"resultados_calibracao_{timestamp}.xlsx")

        # 1) Cria cópia ANTES de qualquer execução (não altera o original)
        print("\n" + "="*70)
        print("ETAPA 1: CRIANDO CÓPIA DO TXTINOUT")
        print("="*70)
        work_txtinout = criar_copia_txtinout(TXTINOUT_DIR, COPIA_BASE_DIR)
        
        # 🚀 95 PPU: Configura CSV de acumulação de simulações
        csv_95ppu_path = exec_dir / f"simulacoes_95ppu_{timestamp}.csv"
        set_output_95ppu_csv(csv_95ppu_path)
        print(f"[95PPU] CSV de simulações configurado: {csv_95ppu_path.name}\n")
        
        # 2) EXECUÇÃO DEFAULT (CONDICIONAL - depende de executar_default)
        if executar_default:
            print("\n" + "="*70)
            print("ETAPA 2: EXECUÇÃO DEFAULT (na cópia)")
            print("="*70)

            nse_default_mean, nse_default_by_station, df_obs, df_map, estacoes = executar_default_e_plotar(
                work_txtinout=work_txtinout,
                sim_start=args.sim_start,
                sim_end=args.sim_end,
                warmup=args.warmup,
                do_plot=not args.no_plot,
            )
            
            # 🚀 95 PPU: Salva simulação DEFAULT (run_id=0)
            print("[95PPU] Salvando simulação DEFAULT para cálculo do 95 PPU...")
            df_sim_default = ler_channel_output(work_txtinout, verbose=False)
            salvar_simulados_para_95ppu(
                df_sim=df_sim_default,
                run_id=0,  # DEFAULT sempre é run_id=0
                df_map=df_map,
                estacoes_interesse=estacoes,
                output_csv=csv_95ppu_path,
            )
            print(f"[95PPU] ✅ DEFAULT salvo no CSV\n")
        else:
            print("\n" + "="*70)
            print("ETAPA 2: PULANDO EXECUÇÃO DEFAULT (EXECUTAR_DEFAULT=False)")
            print("="*70)
            print("[INFO] Baseline não será calculado. Calibração iniciará sem referência.")
            
            # Ainda precisa ler os dados observados, mas sem rodar simulação
            # Dados observados começam APÓS o warmup (período útil de avaliação)
            eval_start = args.sim_start + args.warmup
            df_obs, df_map, estacoes = ler_dados_observados(
                obs_file=OBS_FILE,
                planilha_param=PLANILHA,
                inicio=pd.Timestamp(f"{eval_start}-01-01"),
                fim=pd.Timestamp(f"{args.sim_end}-12-31"),
            )
            
            # Sem baseline
            nse_default_mean = None
            nse_default_by_station = None
        
        # Copia file.cio da pasta do script para a cópia
        print("\n" + "="*70)
        print("COPIANDO file.cio DA PASTA DO SCRIPT")
        print("="*70)
        copiar_file_cio_do_script(work_txtinout, FILE_CIO)
        
        # Gera calibration.cal inicial baseado na planilha (usa valores mínimos)
        print("\n" + "="*70)
        print("GERANDO calibration.cal INICIAL (valores mínimos da planilha)")
        print("="*70)
        gerar_calibration_inicial(work_txtinout, PLANILHA, txtinout_original=TXTINOUT_DIR)
        
        # 2) Dados observados já lidos no default (reutilizados aqui)

        # 3) Ajusta a CÓPIA para calibração
        print("\n" + "="*70)
        print("ETAPA 3: AJUSTES PARA CALIBRAÇÃO (na cópia)")
        print("="*70)
        ajustar_time_sim(work_txtinout, sim_start_year=args.sim_start, sim_end_year=args.sim_end, warmup_years=args.warmup)
        ajustar_print_prt(work_txtinout)
        
        # 4) Calibração (na cópia)
        print("\n" + "="*70)
        print("ETAPA 4: CALIBRAÇÃO COM PYMOO (na cópia)")
        print("="*70)
        
        calibrate_pymoo(
            txtinout_dir=TXTINOUT_DIR,  # referência (não será modificado)
            swat_exe_name=SWAT_EXE,
            obs_file=OBS_FILE,
            planilha=PLANILHA,
            n_gen=args.n_gen,
            pop_size=args.pop_size,
            resultados_xlsx=Path(args.xlsx),
            sim_start_year=args.sim_start,
            sim_end_year=args.sim_end,
            warmup_years=args.warmup,
            work_txtinout_dir=work_txtinout,
            baseline_nse_mean=nse_default_mean,
            baseline_nse_by_station=nse_default_by_station,
            df_obs=df_obs,                 # 🔑 PASSA DADOS JÁ LIDOS
            df_map=df_map,                 # 🔑 EVITA RELEITURA DO EXCEL
            estacoes_interesse=estacoes,   # 🔑 JÁ PROCESSADAS
            parallel_workers=args.n_workers,
        )

        print(f"\n[OK] Exportado: {args.xlsx}")
        print(f"[OK] Workspace usado (cópia): {work_txtinout}")
        
        # 🚀 95 PPU: CALCULA E EXPORTA RESULTADOS
        print("\n" + "="*70)
        print("ETAPA 5: CÁLCULO DO 95 PPU")
        print("="*70)
        
        if csv_95ppu_path.exists():
            resultados_95ppu = calcular_e_exportar_95ppu(
                csv_95ppu=csv_95ppu_path,
                df_obs=df_obs,
                df_map=df_map,
                estacoes_interesse=estacoes,
                output_dir=exec_dir,
                gerar_graficos=True,
            )
            
            if resultados_95ppu:
                print(f"\n[95PPU] ✅ Resultados exportados:")
                print(f"   - Excel: {resultados_95ppu['arquivo_excel'].name}")
                print(f"   - P-factor global: {resultados_95ppu['p_factor']:.3f}")
                print(f"   - R-factor global: {resultados_95ppu['r_factor']:.3f}")
                if resultados_95ppu.get('arquivos_graficos'):
                    print(f"   - Gráficos: {len(resultados_95ppu['arquivos_graficos'])} arquivo(s)")
        else:
            print("[AVISO] CSV 95 PPU não encontrado - cálculo de incerteza não realizado")
        
        # Fecha o logger e restaura stdout (SUCESSO)
        print(f"\n{'='*70}")
        print(f"✅ EXECUÇÃO FINALIZADA COM SUCESSO")
        print(f"📁 Todos os resultados salvos em: {exec_dir}")
        print(f"   - Log: {arquivo_log.name}")
        print(f"   - Excel de calibração: {Path(args.xlsx).name}")
        if csv_95ppu_path.exists() and resultados_95ppu:
            print(f"   - CSV 95 PPU: {csv_95ppu_path.name}")
            print(f"   - Excel 95 PPU: {resultados_95ppu['arquivo_excel'].name}")
        print(f"     (contém: avaliações + intervalos sugeridos + resumo + 95 PPU)")
        print(f"{'='*70}")
        
    except Exception as e:
        # ==================================================================
        # CAPTURA QUALQUER ERRO E SALVA NO LOG
        # ==================================================================
        print(f"\n{'='*70}")
        print(f"❌ ERRO DURANTE A EXECUÇÃO")
        print(f"{'='*70}")
        print(f"Tipo do erro: {type(e).__name__}")
        print(f"Mensagem: {str(e)}")
        print(f"\nTraceback completo:")
        print(f"{'='*70}")
        traceback.print_exc()  # Imprime stack trace completo no log
        print(f"{'='*70}")
        print(f"\n📝 O erro foi salvo no log: {arquivo_log}")
        print(f"{'='*70}")
        
        # Fecha o logger antes de sair
        logger.close()
        sys.stdout = logger.terminal
        
        # Re-lança o erro para o terminal
        raise
    
    # Fecha o logger (execução normal)
    
    logger.close()
    sys.stdout = logger.terminal


if __name__ == "__main__":
    main()
