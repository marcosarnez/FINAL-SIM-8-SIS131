"""
Módulo de computación cuántica · SIM-8 · SIS-131 (UCB Santa Cruz) · Equipo Cochi al Horno
==========================================================================================

Tres experimentos con Qiskit, simulados en AerSimulator:

  1. SUPERPOSICIÓN   H|0> = (|0> + |1>)/√2      -> al medir, ~50 % '0' y ~50 % '1'
  2. PAULI           X, Y, Z y la identidad H·Z·H = X (interferencia)
  3. ENTRELAZAMIENTO estado de Bell (H + CNOT)  -> solo '00' y '11', nunca '01' ni '10'

Para cada experimento el script:
  - dibuja el circuito (PNG),
  - muestra el vector de estado ideal antes de medir,
  - ejecuta N disparos (shots) en AerSimulator,
  - imprime los recuentos y guarda el histograma (PNG).

Uso:
    pip install -r requirements.txt
    python circuitos_cuanticos.py            # 1024 disparos, figuras en ./resultados
    python circuitos_cuanticos.py --shots 4096 --mostrar
"""

from __future__ import annotations

import argparse
from pathlib import Path

import matplotlib

from qiskit import QuantumCircuit, transpile
from qiskit.quantum_info import Statevector
from qiskit.visualization import plot_histogram
from qiskit_aer import AerSimulator

SEMILLA = 131  # SIS-131: resultados reproducibles entre ejecuciones


# ---------------------------------------------------------------------------
# Circuitos
# ---------------------------------------------------------------------------
def circuito_superposicion() -> QuantumCircuit:
    """Un qubit en |0>, compuerta de Hadamard y medición."""
    qc = QuantumCircuit(1, 1, name="Superposición")
    qc.h(0)                 # |0>  ->  (|0> + |1>) / √2
    qc.measure(0, 0)
    return qc


def circuito_pauli() -> QuantumCircuit:
    """Cuatro qubits para ver el efecto de cada compuerta de Pauli al medir.

    q0: X|0>      = |1>                 (NOT cuántico: siempre '1')
    q1: Y|0>      = i|1>                (bit-flip + fase: siempre '1'; la fase no se ve al medir)
    q2: Z|0>      = |0>                 (solo cambia la fase: medido, sigue en '0')
    q3: H·Z·H|0>  = X|0> = |1>          (la misma Z entre dos H se convierte en un bit-flip:
                                         interferencia)
    Resultado esperado, leído q3 q2 q1 q0: '1011' en el 100 % de los disparos.
    """
    qc = QuantumCircuit(4, 4, name="Pauli")
    qc.x(0)
    qc.y(1)
    qc.z(2)
    qc.h(3)
    qc.z(3)
    qc.h(3)
    qc.barrier()
    qc.measure([0, 1, 2, 3], [0, 1, 2, 3])
    return qc


def circuito_bell() -> QuantumCircuit:
    """Par de Bell |Φ+> = (|00> + |11>) / √2."""
    qc = QuantumCircuit(2, 2, name="Bell")
    qc.h(0)                 # superposición en el qubit de control
    qc.cx(0, 1)             # CNOT: copia la «decisión» al qubit objetivo -> entrelazamiento
    qc.barrier()
    qc.measure([0, 1], [0, 1])
    return qc


# ---------------------------------------------------------------------------
# Ejecución
# ---------------------------------------------------------------------------
def estado_ideal(qc: QuantumCircuit) -> str:
    """Vector de estado justo antes de medir, en notación de Dirac."""
    sin_medir = qc.remove_final_measurements(inplace=False)
    sv = Statevector.from_instruction(sin_medir)
    terminos = []
    for estado, amp in sv.to_dict(decimals=3).items():
        re, im = round(amp.real, 3), round(amp.imag, 3)
        if im == 0:
            coef = f"{re:g}"
        elif re == 0:
            coef = f"{im:g}i"
        else:
            coef = f"({re:g}{im:+g}i)"
        terminos.append(f"{coef}|{estado}>")
    return " + ".join(terminos)


def ejecutar(qc: QuantumCircuit, shots: int, carpeta: Path, mostrar: bool) -> dict[str, int]:
    nombre = qc.name.lower().replace("ó", "o")
    print(f"\n=== {qc.name} ===")
    print(qc.draw(output="text"))
    print(f"Estado ideal antes de medir: {estado_ideal(qc)}")

    simulador = AerSimulator(seed_simulator=SEMILLA)
    compilado = transpile(qc, simulador, seed_transpiler=SEMILLA)
    recuentos = simulador.run(compilado, shots=shots).result().get_counts()
    recuentos = dict(sorted(recuentos.items()))

    print(f"Recuentos en {shots} disparos (bits leídos de derecha a izquierda: q0 es el último):")
    for estado, n in recuentos.items():
        print(f"  |{estado}>  {n:5d}  ({100 * n / shots:5.1f} %)")

    fig_c = qc.draw(output="mpl", style="iqp")
    fig_c.savefig(carpeta / f"circuito_{nombre}.png", dpi=160, bbox_inches="tight")

    fig_h = plot_histogram(recuentos, title=f"{qc.name} · {shots} disparos · AerSimulator",
                           color="#1f61a0", figsize=(7, 4.5))
    fig_h.savefig(carpeta / f"histograma_{nombre}.png", dpi=160, bbox_inches="tight")

    if not mostrar:
        matplotlib.pyplot.close("all")
    return recuentos


def main() -> None:
    parser = argparse.ArgumentParser(description="Experimentos cuánticos del SIM-8 con Qiskit")
    parser.add_argument("--shots", type=int, default=1024, help="disparos por circuito (por defecto 1024)")
    parser.add_argument("--salida", type=Path, default=Path(__file__).parent / "resultados",
                        help="carpeta donde guardar las figuras")
    parser.add_argument("--mostrar", action="store_true", help="abrir las figuras en ventanas")
    args = parser.parse_args()

    if not args.mostrar:
        matplotlib.use("Agg")
    args.salida.mkdir(parents=True, exist_ok=True)

    resultados = {qc.name: ejecutar(qc, args.shots, args.salida, args.mostrar)
                  for qc in (circuito_superposicion(), circuito_pauli(), circuito_bell())}

    bell = resultados["Bell"]
    prohibidos = bell.get("01", 0) + bell.get("10", 0)
    print("\n=== Conclusión del entrelazamiento ===")
    print(f"'00' + '11' = {bell.get('00', 0) + bell.get('11', 0)} de {args.shots};  '01' + '10' = {prohibidos}")
    print("Los dos qubits siempre coinciden: medir uno fija el resultado del otro.")
    print(f"\nFiguras guardadas en: {args.salida.resolve()}")

    if args.mostrar:
        matplotlib.pyplot.show()


if __name__ == "__main__":
    main()
