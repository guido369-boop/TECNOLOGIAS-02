# Mining Analysis Service ⛏️

Herramienta de análisis metalúrgico para minas subterráneas de cobre. Calcula balance metalúrgico determinístico y ejecuta simulación Monte Carlo para cuantificar incertidumbre operacional.

---

## Características

- **Balance metalúrgico completo**: ley geológica, dilución, ley diluida, ley de cabeza, recuperación, error de cierre y discrepancia mina-planta.
- **Simulación Monte Carlo** (1,000 – 100,000 iteraciones) con estadísticos P5/P50/P90/P95.
- **Memoria de cálculo** detallada con fórmulas paso a paso.
- **Exportación a Excel** con hojas separadas para memoria, resultados determinísticos y Monte Carlo.
- **Gráficos automáticos**: comparación de leyes, distribución de metal y eficiencia metalúrgica.
- Compatible con **terminal local** y **Google Colab**.

---

## Requisitos

- Python 3.9 o superior

Instalar dependencias:

```bash
pip install -r requirements.txt
```

---

## Uso

```bash
python app.py
```

El programa guía al usuario por cuatro secciones de ingreso de datos:

| Sección | Datos requeridos |
|---------|-----------------|
| 1. Muestreo Geológico | Longitud (m) y ley Cu (%) por muestra |
| 2. Parámetros de Minería | Potencia de veta `W` y ancho minado `Wm` |
| 3. Parámetros de Planta | Alimentación `F`, concentrado `C`, ley concentrado `c`, ley relave `t` |
| 4. Monte Carlo | Número de simulaciones (default: 10,000) |

---

## Salidas generadas

Todos los archivos se guardan en la carpeta `./output/`:

```
output/
├── Analisis_Mineria_Completo.xlsx   # Resultados completos en Excel
└── analisis_01_leyes.png            # Gráfico comparativo de leyes
```

### Hojas del Excel

- `0_Memoria_Calculo` — Entradas y fórmulas de cada cálculo
- `1_Resultados_Det` — Resultados determinísticos
- `2_Monte_Carlo` — Estadísticos probabilísticos (media, desv. est., P5, P50, P95)

---

## Variables calculadas

| Variable | Descripción | Unidad |
|----------|-------------|--------|
| `G` | Ley geológica ponderada | % Cu |
| `D` | Dilución minera | % |
| `ld` | Ley diluida | % Cu |
| `f` | Ley de cabeza real (balance) | % Cu |
| `R` | Recuperación metalúrgica | % |
| `ε` | Error de cierre de balance | % |
| `Δ` | Discrepancia mina-planta | % |
| `T` | Peso de relave | ton |

---

## Criterios de calidad

| Indicador | Óptimo | Aceptable | Crítico |
|-----------|--------|-----------|---------|
| Error de cierre `ε` | < 2% | 2–5% | > 5% |
| Dilución `D` | < 15% | 15–35% | > 35% |
| Recuperación `R` | > 92% | 75–92% | < 75% |
| Discrepancia `Δ` | < 10% | 10–20% | > 20% |

---

## Estructura del proyecto

```
├── app.py              # Código principal
├── requirements.txt    # Dependencias
├── README.md           # Este archivo
└── output/             # Carpeta de salidas (se crea automáticamente)
```

---

## Licencia

Uso académico y profesional libre. Sin garantía implícita de resultados operacionales.
