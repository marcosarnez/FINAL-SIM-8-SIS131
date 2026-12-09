# Módulo de computación cuántica · Quantum computing module

🇪🇸 Tres experimentos con **Qiskit** simulados en **AerSimulator**: superposición, compuertas de Pauli y entrelazamiento (estado de Bell). Para cada uno, el script dibuja el circuito, muestra el estado ideal, ejecuta 1024 disparos e imprime y guarda el histograma.
🇬🇧 Three **Qiskit** experiments simulated on **AerSimulator**: superposition, Pauli gates and entanglement (Bell state). For each one, the script draws the circuit, shows the ideal state, runs 1024 shots, and prints and saves the histogram.

## Ejecución · How to run

```powershell
cd cuantica
```
```powershell
python -m venv .venv
```
```powershell
.venv\Scripts\activate
```
```powershell
pip install -r requirements.txt
```
```powershell
python circuitos_cuanticos.py
```

Opciones · Options: `--shots 4096` (más disparos · more shots), `--mostrar` (abre las figuras · opens the figures). Las figuras se guardan en · Figures are saved to `resultados/`.

## Experimentos · Experiments

| # | Circuito · Circuit | Estado ideal · Ideal state | Resultado (1024 disparos, semilla 131) · Result (1024 shots, seed 131) |
|---|---|---|---|
| 1 | `H` | $\frac{1}{\sqrt2}(\lvert0\rangle + \lvert1\rangle)$ | `0`: 524 (51.2 %) · `1`: 500 (48.8 %) |
| 2 | `X` · `Y` · `Z` · `H Z H` | $i\,\lvert1011\rangle$ | `1011`: 1024 (100 %) |
| 3 | `H` + `CNOT` | $\frac{1}{\sqrt2}(\lvert00\rangle + \lvert11\rangle)$ | `00`: 492 (48.0 %) · `11`: 532 (52.0 %) · `01`/`10`: 0 |

- **Superposición · Superposition:** H deja el qubit en una mezcla equilibrada, y cada medición da 0 o 1 con probabilidad ½. · H puts the qubit into an equal superposition, so each measurement gives 0 or 1 with probability ½.
- **Pauli:** cada qubit muestra una compuerta. · Each qubit shows one gate.
  - X invierte el bit. · X flips the bit.
  - Y invierte el bit y añade una fase *i*, que no se ve al medir. · Y flips the bit and adds an *i* phase, which measurement cannot see.
  - Z sola no cambia el resultado. · Z alone does not change the outcome.
  - Entre dos H, Z se convierte en X: es interferencia. · Between two H gates, Z becomes X: this is interference.
- **Entrelazamiento · Entanglement:** después de H + CNOT, los dos qubits siempre coinciden. Medir uno determina el otro, y nunca aparecen `01` ni `10`. · After H + CNOT, both qubits always agree. Measuring one fixes the other, and `01` or `10` never appear.

En Qiskit, los bits se leen de derecha a izquierda: el último carácter es `q0`. · In Qiskit, bitstrings are read right to left: the last character is `q0`.

## Figuras · Figures

| Circuito de Bell · Bell circuit | Histograma · Histogram |
|---|---|
| ![Circuito de Bell](resultados/circuito_bell.png) | ![Histograma de Bell](resultados/histograma_bell.png) |
