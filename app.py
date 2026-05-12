import streamlit as st

st.write("INICIO OK")

"""
═══════════════════════════════════════════════════════════════════════════════
    MINING ANALYSIS SERVICE - Interfaz Interactiva Completa
    Versión: 3.0 | Entrada de Datos Manual por Secciones
═══════════════════════════════════════════════════════════════════════════════
"""

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from scipy.stats import norm, pearsonr
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from pathlib import Path
from dataclasses import dataclass
from typing import List, Dict, Tuple, Optional
from datetime import datetime
import logging
import warnings
import sys

warnings.filterwarnings('ignore')

# Detectar si estamos en Colab
try:
    from google.colab import files
    COLAB_MODE = True
except:
    COLAB_MODE = False

# ═══════════════════════════════════════════════════════════════════════════════
# LOGGING
# ═══════════════════════════════════════════════════════════════════════════════

class LoggerSetup:
    _instance = None
    
    def __new__(cls):
        if cls._instance is None:
            cls._instance = super().__new__(cls)
            cls._instance._initialized = False
        return cls._instance
    
    def __init__(self):
        if self._initialized:
            return
        
        self.logger = logging.getLogger("MiningAnalysis")
        self.logger.setLevel(logging.INFO)
        self.logger.handlers.clear()
        
        handler = logging.StreamHandler(sys.stdout)
        formatter = logging.Formatter(
            '%(asctime)s | %(levelname)s | %(message)s',
            datefmt='%Y-%m-%d %H:%M:%S'
        )
        handler.setFormatter(formatter)
        self.logger.addHandler(handler)
        self._initialized = True
    
    def get_logger(self):
        return self.logger

logger = LoggerSetup().get_logger()

# ═══════════════════════════════════════════════════════════════════════════════
# MODELOS DE DATOS
# ═══════════════════════════════════════════════════════════════════════════════

@dataclass
class GeologicalSample:
    length: float
    grade: float

@dataclass
class MiningParameters:
    W: float
    Wm: float

@dataclass
class PlantParameters:
    F: float
    C: float
    c: float
    t: float

@dataclass
class DeterministicResults:
    G: float
    D: float
    ld: float
    T: float
    f: float
    R: float
    eps: float
    delta: float
    concentrate_yield: float
    metal_concentrate: float
    metal_tailings: float
    metal_feed: float

@dataclass
class MonteCarloStats:
    mean: float
    std: float
    p5: float
    p50: float
    p90: float
    p95: float

# ═══════════════════════════════════════════════════════════════════════════════
# MEMORIA DE CÁLCULO
# ═══════════════════════════════════════════════════════════════════════════════

class MemoriaCalculo:
    """Registra todos los datos y cálculos"""
    
    def __init__(self):
        self.datos = []
        self.timestamp = datetime.now()
    
    def agregar_seccion(self, titulo: str):
        self.datos.append({'tipo': 'SECCION', 'titulo': titulo})
    
    def agregar_parametro(self, nombre: str, valor: any, unidad: str, descripcion: str = ""):
        self.datos.append({
            'tipo': 'PARAMETRO',
            'nombre': nombre,
            'valor': valor,
            'unidad': unidad,
            'descripcion': descripcion
        })
    
    def agregar_resultado(self, nombre: str, valor: float, unidad: str, formula: str = ""):
        self.datos.append({
            'tipo': 'RESULTADO',
            'nombre': nombre,
            'valor': valor,
            'unidad': unidad,
            'formula': formula
        })
    
    def generar_dataframe(self) -> pd.DataFrame:
        registros = []
        
        for item in self.datos:
            if item['tipo'] == 'SECCION':
                registros.append({
                    'Tipo': '═════ SECCIÓN ═════',
                    'Parámetro': item['titulo'],
                    'Valor': '─────────────',
                    'Unidad': '',
                    'Descripción': '',
                    'Fórmula': ''
                })
            
            elif item['tipo'] == 'PARAMETRO':
                registros.append({
                    'Tipo': 'ENTRADA',
                    'Parámetro': item['nombre'],
                    'Valor': item['valor'],
                    'Unidad': item['unidad'],
                    'Descripción': item['descripcion'],
                    'Fórmula': ''
                })
            
            elif item['tipo'] == 'RESULTADO':
                registros.append({
                    'Tipo': 'CÁLCULO',
                    'Parámetro': item['nombre'],
                    'Valor': f"{item['valor']:.6f}" if isinstance(item['valor'], float) else item['valor'],
                    'Unidad': item['unidad'],
                    'Descripción': '',
                    'Fórmula': item['formula']
                })
        
        return pd.DataFrame(registros)

# ═══════════════════════════════════════════════════════════════════════════════
# CÁLCULOS
# ═══════════════════════════════════════════════════════════════════════════════

class MiningCalculations:
    
    @staticmethod
    def weighted_average_grade(samples: List[GeologicalSample]) -> Tuple[float, str]:
        total_length = sum(s.length for s in samples)
        weighted_sum = sum(s.length * s.grade for s in samples)
        result = weighted_sum / total_length
        
        muestras_str = " + ".join([f"({s.length}m × {s.grade}%)" for s in samples])
        formula = f"G = ({muestras_str}) / {total_length:.2f}m"
        
        return result, formula
    
    @staticmethod
    def dilution_percentage(W: float, Wm: float) -> Tuple[float, str]:
        dilution = ((Wm - W) / Wm) * 100
        dilution = np.clip(dilution, 0, 60)
        formula = f"D = ((Wm - W) / Wm) × 100 = (({Wm} - {W}) / {Wm}) × 100"
        return dilution, formula
    
    @staticmethod
    def diluted_grade(geological_grade: float, dilution_percent: float) -> Tuple[float, str]:
        result = max(geological_grade * (1 - dilution_percent / 100), 0)
        formula = f"ld = G × (1 - D/100) = {geological_grade:.4f} × (1 - {dilution_percent:.2f}/100)"
        return result, formula
    
    @staticmethod
    def head_grade_by_balance(C: float, c: float, T: float, t: float, F: float) -> Tuple[float, str]:
        metal_in_concentrate = C * c
        metal_in_tailings = T * t
        total_metal = metal_in_concentrate + metal_in_tailings
        result = total_metal / F
        
        formula = f"f = ((C×c) + (T×t)) / F = (({C}×{c}) + ({T:.0f}×{t})) / {F}"
        return result, formula
    
    @staticmethod
    def recovery(C: float, c: float, F: float, f: float) -> Tuple[float, str]:
        denominator = F * f
        if denominator <= 0:
            return 0.0, "R = 0 (Error: denominador inválido)"
        
        recovery_pct = (C * c / denominator) * 100
        recovery_pct = np.clip(recovery_pct, 0, 100)
        
        formula = f"R = (C×c / (F×f)) × 100 = ({C}×{c} / ({F}×{f:.4f})) × 100"
        return recovery_pct, formula
    
    @staticmethod
    def closure_error(F: float, f: float, C: float, c: float, T: float, t: float) -> Tuple[float, str]:
        metal_in = F * f
        if metal_in <= 0:
            return 0.0, "ε = 0 (Error: metal entrada inválido)"
        
        metal_out = (C * c) + (T * t)
        absolute_error = abs(metal_in - metal_out)
        result = (absolute_error / metal_in) * 100
        
        formula = f"ε = |Salida - Entrada| / Entrada × 100"
        return result, formula
    
    @staticmethod
    def discrepancy(diluted_grade: float, plant_head_grade: float) -> Tuple[float, str]:
        if diluted_grade <= 0:
            return 0.0, "Δ = 0 (Error: ley diluida inválida)"
        
        diff = abs(diluted_grade - plant_head_grade)
        result = (diff / diluted_grade) * 100
        
        formula = f"Δ = |ld - f| / ld × 100 = |{diluted_grade:.4f} - {plant_head_grade:.4f}| / {diluted_grade:.4f}"
        return result, formula

# ═══════════════════════════════════════════════════════════════════════════════
# MONTE CARLO
# ═══════════════════════════════════════════════════════════════════════════════

class MonteCarloSimulation:
    
    CV_FACTORS = {
        'W': 0.10, 'Wm': 0.08, 'F': 0.05, 'C': 0.05,
        'c': 0.12, 't': 0.15, 'grade': 0.12
    }
    
    def __init__(self, seed: int = 42):
        self.seed = seed
        np.random.seed(seed)
        self.calc = MiningCalculations()
    
    def run(self, samples: List[GeologicalSample], W: float, Wm: float,
            F: float, C: float, c: float, t: float, n_simulations: int) -> Dict:
        
        logger.info(f"⟳ Iniciando MC: {n_simulations} simulaciones")
        
        W_mc = self._generate_samples(W, self.CV_FACTORS['W'], n_simulations, 0.3)
        Wm_mc = self._generate_samples(Wm, self.CV_FACTORS['Wm'], n_simulations, W_mc + 0.1)
        F_mc = self._generate_samples(F, self.CV_FACTORS['F'], n_simulations, 100)
        C_mc = self._generate_samples(C, self.CV_FACTORS['C'], n_simulations, 10, F_mc * 0.3)
        c_mc = self._generate_samples(c, self.CV_FACTORS['c'], n_simulations, 5)
        t_mc = self._generate_samples(t, self.CV_FACTORS['t'], n_simulations, 0.05)
        
        grade_mcs = []
        for sample in samples:
            grade_mc = self._generate_samples(sample.grade, self.CV_FACTORS['grade'], n_simulations, 0.05)
            grade_mcs.append(grade_mc)
        
        G_mc = self._calculate_weighted_grades(samples, grade_mcs, n_simulations)
        D_mc = ((Wm_mc - W_mc) / Wm_mc) * 100
        D_mc = np.clip(D_mc, 0, 60)
        
        ld_mc = G_mc * (1 - D_mc / 100)
        ld_mc = np.maximum(ld_mc, 0.05)
        
        T_mc = F_mc - C_mc
        T_mc = np.maximum(T_mc, 0)
        
        f_mc = ((C_mc * c_mc) + (T_mc * t_mc)) / F_mc
        f_mc = np.maximum(f_mc, 0.05)
        
        R_mc = (C_mc * c_mc) / (F_mc * f_mc) * 100
        R_mc = np.clip(R_mc, 0, 100)
        
        metal_in_mc = F_mc * f_mc
        metal_out_mc = (C_mc * c_mc) + (T_mc * t_mc)
        eps_mc = np.abs(metal_in_mc - metal_out_mc) / metal_in_mc * 100
        eps_mc = np.clip(eps_mc, 0, 20)
        
        delta_mc = np.abs(ld_mc - f_mc) / ld_mc * 100
        delta_mc = np.clip(delta_mc, 0, 100)
        
        stats = self._compute_statistics(G=G_mc, D=D_mc, ld=ld_mc, f=f_mc, R=R_mc, eps=eps_mc, delta=delta_mc)
        correlations = self._compute_correlations(f_mc, G_mc, D_mc, C_mc, c_mc, t_mc, F_mc, W_mc, Wm_mc)
        
        logger.info("✓ Simulación MC completada")
        
        return {
            'samples': {'G': G_mc, 'D': D_mc, 'ld': ld_mc, 'f': f_mc, 'R': R_mc, 'eps': eps_mc, 'delta': delta_mc,
                       'C': C_mc, 'c': c_mc, 't': t_mc, 'F': F_mc, 'W': W_mc, 'Wm': Wm_mc},
            'stats': stats,
            'correlations': correlations
        }
    
    @staticmethod
    def _generate_samples(mean, cv, n, min_val=0, max_val=None):
        std = mean * cv
        samples = np.random.normal(mean, std, n)
        samples = np.maximum(samples, min_val)
        if max_val is not None:
            samples = np.minimum(samples, max_val)
        return samples
    
    @staticmethod
    def _calculate_weighted_grades(samples, grade_mcs, n_simulations):
        total_length = sum(s.length for s in samples)
        G_mc = np.zeros(n_simulations)
        for i in range(n_simulations):
            weighted_sum = sum(samples[j].length * grade_mcs[j][i] for j in range(len(samples)))
            G_mc[i] = weighted_sum / total_length
        return G_mc
    
    @staticmethod
    def _compute_statistics(G, D, ld, f, R, eps, delta):
        stats = {}
        for var_name, var_data in [('G', G), ('D', D), ('ld', ld), ('f', f), ('R', R), ('eps', eps), ('delta', delta)]:
            stats[var_name] = MonteCarloStats(
                mean=float(np.mean(var_data)),
                std=float(np.std(var_data)),
                p5=float(np.percentile(var_data, 5)),
                p50=float(np.percentile(var_data, 50)),
                p90=float(np.percentile(var_data, 90)),
                p95=float(np.percentile(var_data, 95))
            )
        return stats
    
    @staticmethod
    def _compute_correlations(f_mc, G_mc, D_mc, C_mc, c_mc, t_mc, F_mc, W_mc, Wm_mc):
        correlations = {}
        for var_name, var_data in [('G', G_mc), ('D', D_mc), ('C', C_mc), ('c', c_mc),
                                    ('t', t_mc), ('F', F_mc), ('W', W_mc), ('Wm', Wm_mc)]:
            try:
                corr, _ = pearsonr(var_data, f_mc)
                correlations[var_name] = float(corr)
            except:
                correlations[var_name] = 0.0
        return correlations

# ═══════════════════════════════════════════════════════════════════════════════
# SERVICIO PRINCIPAL
# ═══════════════════════════════════════════════════════════════════════════════

class MiningAnalysisService:
    """Servicio principal de análisis"""
    
    COLORS = {
        'BLUE': '001F4E79', 'LIGHT_BLUE': '00BDD7EE', 'GREEN': '00C6EFCE',
        'YELLOW': '00FFEB9C', 'ORANGE': '00F8CBAD', 'RED': '00FFC7CE',
        'WHITE': '00FFFFFF', 'BLACK': '00000000'
    }
    
    def __init__(self, output_dir: str = "./output"):
        self.calc = MiningCalculations()
        self.mc = MonteCarloSimulation()
        self.output_dir = Path(output_dir)
        self.output_dir.mkdir(exist_ok=True)
        self.memoria = MemoriaCalculo()
        
        plt.rcParams['font.size'] = 10
        plt.rcParams['figure.figsize'] = (12, 8)
    
    def analyze(self, samples_data: List[Tuple[float, float]], W: float, Wm: float,
                F: float, C: float, c: float, t: float, n_mc: int = 10000) -> Dict:
        """Ejecuta análisis completo"""
        
        try:
            logger.info("="*80)
            logger.info("INICIANDO ANÁLISIS DE MINERÍA")
            logger.info("="*80)
            
            self.memoria = MemoriaCalculo()
            
            # SECCIÓN 1: MUESTREO GEOLÓGICO
            self.memoria.agregar_seccion("1. MUESTREO GEOLÓGICO")
            samples = [GeologicalSample(length=length, grade=grade) for length, grade in samples_data]
            for i, (length, grade) in enumerate(samples_data, 1):
                self.memoria.agregar_parametro(f'Muestra {i}', f'L={length}m, G={grade}%', 'm / %Cu', 'Muestreo de canal')
            
            # SECCIÓN 2: PARÁMETROS MINERÍA
            self.memoria.agregar_seccion("2. PARÁMETROS DE MINERÍA")
            mining = MiningParameters(W=W, Wm=Wm)
            self.memoria.agregar_parametro('W (Potencia veta)', W, 'm', 'Ancho real de la veta')
            self.memoria.agregar_parametro('Wm (Ancho minado)', Wm, 'm', 'Ancho efectivo extraído')
            
            # SECCIÓN 3: PARÁMETROS PLANTA
            self.memoria.agregar_seccion("3. PARÁMETROS DE PLANTA")
            plant = PlantParameters(F=F, C=C, c=c, t=t)
            self.memoria.agregar_parametro('F (Alimentación)', F, 'ton', 'Mineral procesado')
            self.memoria.agregar_parametro('C (Concentrado)', C, 'ton', 'Concentrado producido')
            self.memoria.agregar_parametro('c (Ley concentrado)', c, '% Cu', 'Ley del concentrado')
            self.memoria.agregar_parametro('t (Ley relave)', t, '% Cu', 'Ley del relave')
            
            # CÁLCULOS DETERMINÍSTICOS
            logger.info("\n📊 CÁLCULOS DETERMINÍSTICOS:")
            self.memoria.agregar_seccion("4. CÁLCULOS DETERMINÍSTICOS")
            
            det_results = self._deterministic_calculation(samples, mining, plant)
            warnings = self._validate_data_quality(det_results)
            
            # MONTE CARLO
            logger.info("\n🎲 SIMULACIÓN MONTE CARLO:")
            self.memoria.agregar_seccion("5. SIMULACIÓN MONTE CARLO")
            self.memoria.agregar_parametro('Número de simulaciones', n_mc, 'iteraciones', 'Cantidad de escenarios')
            
            mc_results = self.mc.run(samples=samples, W=W, Wm=Wm, F=F, C=C, c=c, t=t, n_simulations=n_mc)
            interpretations = self._interpret_results(det_results, plant)
            
            logger.info("\n✅ ANÁLISIS COMPLETADO EXITOSAMENTE")
            
            return {
                'deterministic': det_results,
                'monte_carlo': mc_results,
                'interpretations': interpretations,
                'warnings': warnings,
                'timestamp': datetime.now().isoformat(),
                'memoria': self.memoria
            }
            
        except Exception as e:
            logger.error(f"\n❌ ERROR CRÍTICO: {str(e)}")
            raise
    
    def _deterministic_calculation(self, samples: List[GeologicalSample],
                                   mining: MiningParameters, plant: PlantParameters) -> DeterministicResults:
        """Cálculos determinísticos con registro en memoria"""
        
        G, formula_G = self.calc.weighted_average_grade(samples)
        self.memoria.agregar_resultado('G - Ley Geológica Promedio', G, '% Cu', formula_G)
        
        D, formula_D = self.calc.dilution_percentage(mining.W, mining.Wm)
        self.memoria.agregar_resultado('D - Dilución Minera', D, '%', formula_D)
        
        ld, formula_ld = self.calc.diluted_grade(G, D)
        self.memoria.agregar_resultado('ld - Ley Diluida', ld, '% Cu', formula_ld)
        
        T = plant.F - plant.C
        self.memoria.agregar_resultado('T - Relave (Tallings)', T, 'ton', f'T = F - C = {plant.F} - {plant.C}')
        
        f, formula_f = self.calc.head_grade_by_balance(plant.C, plant.c, T, plant.t, plant.F)
        self.memoria.agregar_resultado('f - Ley de Cabeza Real', f, '% Cu', formula_f)
        
        R, formula_R = self.calc.recovery(plant.C, plant.c, plant.F, f)
        self.memoria.agregar_resultado('R - Recuperación Metalúrgica', R, '%', formula_R)
        
        eps, formula_eps = self.calc.closure_error(plant.F, f, plant.C, plant.c, T, plant.t)
        self.memoria.agregar_resultado('ε - Error de Cierre de Balance', eps, '%', formula_eps)
        
        delta, formula_delta = self.calc.discrepancy(ld, f)
        self.memoria.agregar_resultado('Δ - Discrepancia Mina-Planta', delta, '%', formula_delta)
        
        return DeterministicResults(
            G=G, D=D, ld=ld, T=T, f=f, R=R, eps=eps, delta=delta,
            concentrate_yield=(plant.C / plant.F) * 100,
            metal_concentrate=plant.C * plant.c,
            metal_tailings=T * plant.t,
            metal_feed=plant.F * f
        )
    
    def _validate_data_quality(self, results: DeterministicResults) -> List[str]:
        warnings = []
        if results.eps > 5.0:
            warnings.append(f"⚠️  Error cierre elevado ({results.eps:.2f}%)")
        if results.delta > 20.0:
            warnings.append(f"⚠️  Discrepancia crítica ({results.delta:.1f}%)")
        elif results.delta > 10.0:
            warnings.append(f"⚠️  Discrepancia preocupante ({results.delta:.1f}%)")
        if results.D > 35:
            warnings.append(f"⚠️  Dilución crítica ({results.D:.1f}%)")
        if results.R < 75:
            warnings.append(f"⚠️  Recuperación baja ({results.R:.1f}%)")
        return warnings
    
    def _interpret_results(self, results: DeterministicResults, plant: PlantParameters) -> Dict[str, str]:
        interpretations = {}
        
        if results.G < 0.5:
            interpretations['G'] = "🔴 MUY BAJA - Revisar modelo geológico"
        elif results.G < 1.0:
            interpretations['G'] = "🟠 BAJA - Economía marginal"
        elif results.G < 2.0:
            interpretations['G'] = "🟡 MEDIA - Operación rentable"
        else:
            interpretations['G'] = "🟢 ALTA - Excelente calidad"
        
        if results.D < 15:
            interpretations['D'] = "🟢 BAJA - Buena selectividad"
        elif results.D < 25:
            interpretations['D'] = "🟡 MODERADA - Aceptable"
        elif results.D < 35:
            interpretations['D'] = "🟠 ALTA - Pérdida significativa"
        else:
            interpretations['D'] = "🔴 CRÍTICA - Rediseñar método"
        
        if results.R < 75:
            interpretations['R'] = "🔴 BAJA - Optimización urgente"
        elif results.R < 85:
            interpretations['R'] = "🟠 ACEPTABLE - Mejoras posibles"
        elif results.R < 92:
            interpretations['R'] = "🟡 BUENA - Operación eficiente"
        else:
            interpretations['R'] = "🟢 EXCELENTE - Optimizada"
        
        return interpretations
    
    def plot_results(self, results: Dict, show_plots: bool = True):
        """Genera gráficos profesionales"""
        
        det = results['deterministic']
        mc = results['monte_carlo']
        
        logger.info("\n📈 GENERANDO GRÁFICOS...")
        
        # Figura 1: Leyes
        fig, axes = plt.subplots(2, 2, figsize=(14, 10))
        fig.suptitle('Análisis de Leyes y Concentración', fontsize=16, fontweight='bold')
        
        categories = ['Geológica', 'Diluida', 'Planta Real']
        values = [det.G, det.ld, det.f]
        colors = ['#2ecc71', '#f39c12', '#3498db']
        
        axes[0, 0].bar(categories, values, color=colors, alpha=0.8, edgecolor='black', linewidth=2)
        axes[0, 0].set_ylabel('Ley Cu (%)', fontsize=11, fontweight='bold')
        axes[0, 0].set_title('Comparación de Leyes', fontsize=12, fontweight='bold')
        axes[0, 0].grid(True, axis='y', alpha=0.3)
        for i, v in enumerate(values):
            axes[0, 0].text(i, v + 0.05, f'{v:.3f}%', ha='center', fontweight='bold')
        
        mass_data = [det.metal_concentrate, det.metal_tailings]
        axes[0, 1].pie(mass_data, 
                       labels=[f'Concentrado\n{det.metal_concentrate:.0f}t Cu', 
                              f'Relave\n{det.metal_tailings:.0f}t Cu'],
                       autopct='%1.1f%%', colors=['#2ecc71', '#e74c3c'], startangle=90)
        axes[0, 1].set_title(f'Distribución Metal (R: {det.R:.1f}%)', fontsize=12, fontweight='bold')
        
        axes[1, 0].barh(['Recuperación'], [det.R], color='#27ae60', alpha=0.8, edgecolor='black', linewidth=2)
        axes[1, 0].set_xlim(0, 100)
        axes[1, 0].set_xlabel('Recuperación (%)', fontsize=11, fontweight='bold')
        axes[1, 0].set_title('Eficiencia Metalúrgica', fontsize=12, fontweight='bold')
        axes[1, 0].text(det.R + 2, 0, f'{det.R:.1f}%', va='center', fontweight='bold')
        axes[1, 0].grid(True, axis='x', alpha=0.3)
        
        axes[1, 1].barh(['Dilución'], [det.D], color='#e67e22', alpha=0.8, edgecolor='black', linewidth=2)
        axes[1, 1].set_xlim(0, 60)
        axes[1, 1].set_xlabel('Dilución (%)', fontsize=11, fontweight='bold')
        axes[1, 1].set_title('Selectividad Minera', fontsize=12, fontweight='bold')
        axes[1, 1].text(det.D + 2, 0, f'{det.D:.1f}%', va='center', fontweight='bold')
        axes[1, 1].grid(True, axis='x', alpha=0.3)
        
        plt.tight_layout()
        plt.savefig(self.output_dir / 'analisis_01_leyes.png', dpi=150, bbox_inches='tight')
        if show_plots:
            plt.show()
        plt.close()
        
        logger.info("✓ Gráficos generados exitosamente")
    
    def export_excel(self, results: Dict):
        """Exporta TODOS los resultados a Excel"""
        
        try:
            logger.info("\n📊 EXPORTANDO A EXCEL...")
            
            det = results['deterministic']
            mc = results['monte_carlo']
            memoria = results.get('memoria')
            
            wb = Workbook()
            wb.remove(wb.active)
            
            # Hoja 0: Memoria de Cálculo
            if memoria:
                ws0 = wb.create_sheet("0_Memoria_Calculo", 0)
                df_memoria = memoria.generar_dataframe()
                
                for c_idx, col_name in enumerate(df_memoria.columns, 1):
                    cell = ws0.cell(row=1, column=c_idx, value=col_name)
                    cell.font = Font(bold=True, color=self.COLORS['WHITE'])
                    cell.fill = PatternFill(start_color=self.COLORS['BLUE'], end_color=self.COLORS['BLUE'], fill_type="solid")
                
                for r_idx, row in enumerate(df_memoria.values, 2):
                    for c_idx, value in enumerate(row, 1):
                        cell = ws0.cell(row=r_idx, column=c_idx, value=value)
                        if '════' in str(value):
                            cell.font = Font(bold=True, color=self.COLORS['WHITE'])
                            cell.fill = PatternFill(start_color=self.COLORS['BLUE'], end_color=self.COLORS['BLUE'], fill_type="solid")
                
                for col in range(1, len(df_memoria.columns) + 1):
                    ws0.column_dimensions[get_column_letter(col)].width = 20
            
            # Hoja 1: Resultados Determinísticos
            ws1 = wb.create_sheet("1_Resultados_Det", 1)
            ws1['A1'] = "RESULTADOS DETERMINÍSTICOS"
            ws1['A1'].font = Font(bold=True, size=12, color=self.COLORS['WHITE'])
            ws1['A1'].fill = PatternFill(start_color=self.COLORS['GREEN'], end_color=self.COLORS['GREEN'], fill_type="solid")
            ws1.merge_cells('A1:D1')
            
            row = 3
            results_data = [
                ("Ley Geológica (G)", f"{det.G:.4f}", "% Cu"),
                ("Dilución (D)", f"{det.D:.2f}", "%"),
                ("Ley Diluida (ld)", f"{det.ld:.4f}", "% Cu"),
                ("Ley Planta Real (f)", f"{det.f:.4f}", "% Cu"),
                ("Recuperación (R)", f"{det.R:.2f}", "%"),
                ("Error Cierre (ε)", f"{det.eps:.3f}", "%"),
                ("Discrepancia (Δ)", f"{det.delta:.2f}", "%"),
                ("Relave (T)", f"{det.T:.0f}", "ton"),
                ("Metal Concentrado", f"{det.metal_concentrate:.0f}", "ton Cu"),
                ("Metal Relave", f"{det.metal_tailings:.0f}", "ton Cu"),
            ]
            
            for item, value, unit in results_data:
                ws1.cell(row=row, column=1, value=item).font = Font(bold=True)
                ws1.cell(row=row, column=2, value=value)
                ws1.cell(row=row, column=3, value=unit)
                row += 1
            
            # Hoja 2: Resultados MC
            ws2 = wb.create_sheet("2_Monte_Carlo", 2)
            ws2['A1'] = "RESULTADOS MONTE CARLO"
            ws2['A1'].font = Font(bold=True, size=12, color=self.COLORS['BLACK'])
            ws2['A1'].fill = PatternFill(start_color=self.COLORS['YELLOW'], end_color=self.COLORS['YELLOW'], fill_type="solid")
            ws2.merge_cells('A1:F1')
            
            headers = ['Variable', 'Media', 'Desv.Est', 'P5', 'P50', 'P95']
            for col, header in enumerate(headers, 1):
                cell = ws2.cell(row=2, column=col, value=header)
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color=self.COLORS['YELLOW'], end_color=self.COLORS['YELLOW'], fill_type="solid")
            
            row = 3
            for var, stats in mc['stats'].items():
                ws2.cell(row=row, column=1, value=var)
                ws2.cell(row=row, column=2, value=f"{stats.mean:.4f}")
                ws2.cell(row=row, column=3, value=f"{stats.std:.4f}")
                ws2.cell(row=row, column=4, value=f"{stats.p5:.4f}")
                ws2.cell(row=row, column=5, value=f"{stats.p50:.4f}")
                ws2.cell(row=row, column=6, value=f"{stats.p95:.4f}")
                row += 1
            
            filepath = self.output_dir / "Analisis_Mineria_Completo.xlsx"
            wb.save(filepath)
            
            logger.info(f"✓ Excel guardado: {filepath}")
            
            if COLAB_MODE:
                logger.info(f"📥 Descargando Excel...")
                files.download(str(filepath))
            
            return filepath
            
        except Exception as e:
            logger.error(f"✗ Error exportando Excel: {str(e)}")
            raise
    
    def mostrar_memoria_calculo(self):
        """Muestra la memoria de cálculo en formato tabla"""
        df = self.memoria.generar_dataframe()
        print("\n" + "="*140)
        print("MEMORIA DE CÁLCULO - TABLA DETALLADA DE ENTRADA Y CÁLCULOS")
        print("="*140)
        print(df.to_string(index=False, max_colwidth=40))
        print("="*140)
    
    def print_summary(self, results: Dict):
        """Imprime resumen de resultados"""
        
        det = results['deterministic']
        mc = results['monte_carlo']
        interp = results['interpretations']
        
        print("\n" + "="*90)
        print(" "*25 + "RESUMEN DE RESULTADOS")
        print("="*90)
        
        print(f"\n{'RESULTADOS DETERMINÍSTICOS':-^90}")
        print(f"  Ley Geológica (G)              : {det.G:>8.4f} % Cu")
        print(f"  Dilución (D)                   : {det.D:>8.2f} %")
        print(f"  Ley Diluida (ld)               : {det.ld:>8.4f} % Cu")
        print(f"  Ley Planta Real (f)            : {det.f:>8.4f} % Cu")
        print(f"  Recuperación (R)               : {det.R:>8.2f} %")
        print(f"  Error Cierre (ε)               : {det.eps:>8.3f} %")
        print(f"  Discrepancia Mina-Planta (Δ) : {det.delta:>8.2f} %")
        print(f"  Relave (T)                     : {det.T:>8.0f} ton")
        
        print(f"\n{'RESULTADOS PROBABILÍSTICOS (MC)':-^90}")
        print(f"  Ley Planta (f)    - Media: {mc['stats']['f'].mean:>8.4f} % | P90: {mc['stats']['f'].p90:>8.4f} %")
        print(f"  Recuperación (R)  - Media: {mc['stats']['R'].mean:>8.2f} % | P90: {mc['stats']['R'].p90:>8.2f} %")
        print(f"  Discrepancia (Δ)  - Media: {mc['stats']['delta'].mean:>8.2f} % | P90: {mc['stats']['delta'].p90:>8.2f} %")
        
        print(f"\n{'INTERPRETACIONES':-^90}")
        for var, texto in interp.items():
            print(f"  {var:4} : {texto}")
        
        print("\n" + "="*90)

# ═══════════════════════════════════════════════════════════════════════════════
# INTERFAZ INTERACTIVA - CAPTURA DE DATOS
# ═══════════════════════════════════════════════════════════════════════════════

class InputInterface:
    """Interfaz de entrada de datos ordenada por secciones"""
    
    @staticmethod
    def clear_screen():
        """Limpia pantalla (funciona en terminal y Colab)"""
        print("\n" * 2)
    
    @staticmethod
    def mostrar_banner():
        """Muestra banner inicial"""
        print("\n" + "╔" + "═"*118 + "╗")
        print("║" + " "*118 + "║")
        print("║" + " MINING ANALYSIS SERVICE - ANÁLISIS METALÚRGICO PARA MINAS SUBTERRÁNEAS DE COBRE ".center(118) + "║")
        print("║" + " Versión 3.0 - Ingreso Interactivo de Datos ".center(118) + "║")
        print("║" + " "*118 + "║")
        print("╚" + "═"*118 + "╝\n")
    
    @staticmethod
    def seccion_titulo(numero: int, titulo: str):
        """Muestra el título de una sección"""
        print("\n" + "┌" + "─"*118 + "┐")
        print(f"│ SECCIÓN {numero}: {titulo}".ljust(119) + "│")
        print("└" + "─"*118 + "┘\n")
    
    @staticmethod
    def obtener_muestras_geologicas() -> List[Tuple[float, float]]:
        """Captura datos de MUESTREO GEOLÓGICO"""
        
        InputInterface.seccion_titulo(1, "MUESTREO GEOLÓGICO")
        
        print("📌 Ingrese los datos de las muestras geológicas extraídas de la mina.")
        print("   Para cada muestra se requiere:")
        print("     • LONGITUD (m) - Longitud del canal o intervalo muestreado")
        print("     • LEY (% Cu) - Contenido de cobre en la muestra\n")
        
        samples = []
        num_muestras = None
        
        while num_muestras is None:
            try:
                num_muestras = int(input("¿Cuántas muestras desea ingresar? (mínimo 2): "))
                if num_muestras < 2:
                    print("❌ Debe ingresar mínimo 2 muestras. Intente nuevamente.\n")
                    num_muestras = None
            except ValueError:
                print("❌ Valor inválido. Ingrese un número entero.\n")
        
        for i in range(num_muestras):
            print(f"\n  ▶ MUESTRA {i+1}:")
            
            length = None
            while length is None:
                try:
                    length = float(input(f"    Longitud (m): "))
                    if length <= 0:
                        print("    ❌ La longitud debe ser positiva")
                        length = None
                except ValueError:
                    print("    ❌ Valor inválido")
            
            grade = None
            while grade is None:
                try:
                    grade = float(input(f"    Ley Cu (%): "))
                    if not (0 <= grade <= 100):
                        print("    ❌ La ley debe estar entre 0 y 100%")
                        grade = None
                except ValueError:
                    print("    ❌ Valor inválido")
            
            samples.append((length, grade))
            print(f"    ✓ Muestra {i+1} registrada: L={length}m, G={grade}%Cu")
        
        return samples
    
    @staticmethod
    def obtener_parametros_mineria() -> Tuple[float, float]:
        """Captura datos de PARÁMETROS DE MINERÍA"""
        
        InputInterface.seccion_titulo(2, "PARÁMETROS DE MINERÍA")
        
        print("📌 Ingrese los parámetros del método de minado utilizado.\n")
        
        print("  ▶ W (POTENCIA DE LA VETA):")
        print("    Definición: Ancho real/verdadero de la veta mineralizada")
        print("    Rango típico: 0.5 - 8.0 metros")
        print("    Ejemplos:")
        print("      • Vetas delgadas: 0.5 - 1.5 m")
        print("      • Vetas medianas: 1.5 - 3.0 m")
        print("      • Vetas gruesas: 3.0 - 8.0 m\n")
        
        W = None
        while W is None:
            try:
                W = float(input("    Ingrese W (potencia veta en metros): "))
                if W <= 0:
                    print("    ❌ W debe ser positivo")
                    W = None
            except ValueError:
                print("    ❌ Valor inválido")
        
        print(f"    ✓ W = {W} m\n")
        
        print("  ▶ Wm (ANCHO DE MINADO EFECTIVO):")
        print("    Definición: Ancho real extraído incluyendo dilución")
        print("    Nota: Wm debe ser >= W (siempre mayor o igual)")
        print("    Rango típico: 2.0 - 8.0 metros")
        print("    Métodos de minado:")
        print("      • Sublevel Stoping: 2.5 - 4.0 m")
        print("      • Room and Pillar: 3.0 - 5.0 m")
        print("      • Cut and Fill: 2.0 - 3.5 m\n")
        
        Wm = None
        while Wm is None:
            try:
                Wm = float(input("    Ingrese Wm (ancho minado en metros): "))
                if Wm < W:
                    print(f"    ❌ Wm ({Wm}) debe ser >= W ({W})")
                    Wm = None
                elif Wm <= 0:
                    print("    ❌ Wm debe ser positivo")
                    Wm = None
            except ValueError:
                print("    ❌ Valor inválido")
        
        print(f"    ✓ Wm = {Wm} m")
        print(f"    ✓ Dilución teórica: {((Wm-W)/Wm)*100:.2f}%\n")
        
        return W, Wm
    
    @staticmethod
    def obtener_parametros_planta() -> Tuple[float, float, float, float]:
        """Captura datos de PARÁMETROS DE PLANTA"""
        
        InputInterface.seccion_titulo(3, "PARÁMETROS DE PLANTA CONCENTRADORA")
        
        print("📌 Ingrese los datos operacionales de la planta concentradora.\n")
        
        print("  ▶ F (ALIMENTACIÓN A PLANTA):")
        print("    Definición: Toneladas de mineral fresco procesado")
        print("    Rango típico:")
        print("      • Pequeña escala: 500 - 2,000 ton/día")
        print("      • Mediana escala: 2,000 - 8,000 ton/día")
        print("      • Gran escala: 8,000 - 50,000 ton/día\n")
        
        F = None
        while F is None:
            try:
                F = float(input("    Ingrese F (toneladas de alimentación): "))
                if F <= 0:
                    print("    ❌ F debe ser positivo")
                    F = None
            except ValueError:
                print("    ❌ Valor inválido")
        
        print(f"    ✓ F = {F} ton\n")
        
        print("  ▶ C (PESO DE CONCENTRADO PRODUCIDO):")
        print("    Definición: Toneladas de concentrado generado")
        print("    Típicamente: 5-15% de la alimentación")
        print("    Relación: C < F (siempre menor que alimentación)\n")
        
        C = None
        while C is None:
            try:
                C = float(input("    Ingrese C (toneladas de concentrado): "))
                if C >= F:
                    print(f"    ❌ C ({C}) debe ser < F ({F})")
                    C = None
                elif C <= 0:
                    print("    ❌ C debe ser positivo")
                    C = None
            except ValueError:
                print("    ❌ Valor inválido")
        
        print(f"    ✓ C = {C} ton")
        print(f"    ✓ Relave (T) = {F - C} ton")
        print(f"    ✓ Rendimiento: {(C/F)*100:.2f}%\n")
        
        print("  ▶ c (LEY DEL CONCENTRADO):")
        print("    Definición: Porcentaje de cobre en el concentrado")
        print("    Rango típico:")
        print("      • Concentrado baja ley: 15 - 20% Cu")
        print("      • Concentrado estándar: 20 - 30% Cu")
        print("      • Concentrado alta ley: 30 - 40% Cu\n")
        
        c = None
        while c is None:
            try:
                c = float(input("    Ingrese c (% Cu en concentrado): "))
                if not (0 < c <= 100):
                    print("    ❌ c debe estar entre 0 y 100%")
                    c = None
            except ValueError:
                print("    ❌ Valor inválido")
        
        print(f"    ✓ c = {c}% Cu\n")
        
        print("  ▶ t (LEY DEL RELAVE):")
        print("    Definición: Porcentaje de cobre en el relave (cola)")
        print("    Rango típico:")
        print("      • Buena operación: 0.10 - 0.20% Cu")
        print("      • Operación normal: 0.20 - 0.35% Cu")
        print("      • Operación deficiente: > 0.35% Cu\n")
        
        t = None
        while t is None:
            try:
                t = float(input("    Ingrese t (% Cu en relave): "))
                if not (0 < t <= 100):
                    print("    ❌ t debe estar entre 0 y 100%")
                    t = None
            except ValueError:
                print("    ❌ Valor inválido")
        
        print(f"    ✓ t = {t}% Cu\n")
        
        return F, C, c, t
    
    @staticmethod
    def obtener_parametros_mc() -> int:
        """Captura parámetro de Monte Carlo"""
        
        InputInterface.seccion_titulo(4, "CONFIGURACIÓN DE SIMULACIÓN MONTE CARLO")
        
        print("📌 Monte Carlo: Análisis probabilístico de incertidumbre\n")
        print("   Se ejecutarán múltiples simulaciones variando los parámetros")
        print("   dentro de rangos de incertidumbre realistas.\n")
        print("   Cantidad recomendada: 10,000 simulaciones")
        print("   Rango válido: 1,000 - 100,000 simulaciones\n")
        
        n_mc = None
        while n_mc is None:
            try:
                n_mc = int(input("   Ingrese número de simulaciones [10000]: "))
                if n_mc < 1000:
                    print("   ❌ Mínimo 1,000 simulaciones")
                    n_mc = None
                elif n_mc > 100000:
                    print("   ❌ Máximo 100,000 simulaciones")
                    n_mc = None
            except ValueError:
                n_mc = 10000
                print(f"   ⚠️  Valor inválido. Usando default: {n_mc}")
        
        print(f"   ✓ Simulaciones: {n_mc}\n")
        
        return n_mc

# ═══════════════════════════════════════════════════════════════════════════════
# FUNCIÓN PRINCIPAL
# ═══════════════════════════════════════════════════════════════════════════════

def main():
    """Función principal con interfaz completa de entrada"""
    
    try:
        InputInterface.mostrar_banner()
        
        logger.info("Iniciando captura de datos...\n")
        
        samples_data = InputInterface.obtener_muestras_geologicas()
        W, Wm = InputInterface.obtener_parametros_mineria()
        F, C, c, t = InputInterface.obtener_parametros_planta()
        n_mc = InputInterface.obtener_parametros_mc()
        
        print("\n" + "═"*120)
        print(" "*40 + "EJECUTANDO ANÁLISIS")
        print("═"*120)
        
        service = MiningAnalysisService(output_dir="./output")
        
        results = service.analyze(
            samples_data=samples_data,
            W=W, Wm=Wm, F=F, C=C, c=c, t=t,
            n_mc=n_mc
        )
        
        print("\n" + "═"*120)
        print(" "*35 + "MEMORIA DE CÁLCULO Y RESULTADOS")
        print("═"*120)
        
        service.mostrar_memoria_calculo()
        service.print_summary(results)
        
        print("\n" + "═"*120)
        print(" "*45 + "GENERANDO SALIDAS")
        print("═"*120)
        
        service.plot_results(results, show_plots=True)
        service.export_excel(results)
        
        print("\n" + "═"*120)
        print(" "*35 + "✅ ANÁLISIS COMPLETADO EXITOSAMENTE")
        print("═"*120)
        print(f"\n📁 Archivos guardados en: {service.output_dir}")
        print("\nArchivos generados:")
        print("  1. Analisis_Mineria_Completo.xlsx - Excel con todos los datos")
        print("  2. analisis_01_leyes.png - Gráfico de análisis de leyes")
        print("\n" + "═"*120 + "\n")
        
        return results, service
        
    except Exception as e:
        logger.error(f"\n❌ ERROR: {str(e)}")
        raise

if __name__ == "__main__":
    results, service = main()
