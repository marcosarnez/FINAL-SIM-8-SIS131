# Plan del examen final · Cochi al Horno

Este archivo resume qué falta del proyecto final y cómo se reparte. Está pensado para que cualquier integrante, o su asistente de IA, pueda retomar el trabajo sin conocer conversaciones anteriores.

## Fuentes de verdad
- **Simulador final:** `simulador/SIM-8_Simulador_CPU.xlsm` (SIM-8 v3.0-final). **No se modifica sin acordarlo en el equipo.**
- **Código VBA exportado:** `simulador/vba/*.bas`. `modConfig.bas` tiene todas las constantes: mapa de memoria, 24 señales y caché.
- **Datos técnicos:** `README.md` y `README_EN.md`. ISA, micro-palabra, mapas de memoria y políticas salen del VBA.
- **Enunciado:** *Examen Final · Proyecto Simulador y Cuántica*, semestre II-2026.

## Requisitos del enunciado (resumen)
1. **Portal en GitHub Pages:**
   - Membrete UCB y datos de la cátedra.
   - Equipo con fotos formales, bio y rol de cada integrante.
   - Botón ES/EN.
   - Galería con las 16 cápsulas.
   - Enlaces al repositorio, al Kanban, a la descarga del `.xlsm` y a las diapositivas.
2. **Documentación bilingüe profunda** en `README.md` y `README_EN.md`: diagramas Mermaid, micro-palabra bit a bit, ISA, mapas de memoria y un manual con capturas.
3. **16 vídeos de 5 minutos como máximo** (8 pares teoría + práctica), con pistas CC en español e inglés. El expositor debe aparecer en pantalla.
4. **Módulo cuántico:** script en Python con Qiskit (circuito, AerSimulator e histograma).
5. **Gitflow:** ramas `feature/<integrante>/...`, commits semánticos y pull requests revisados.
6. **Defensa de 45 min:** demo del portal, los vídeos y el editor CRUD, y luego preguntas individuales sobre el código de cada uno.

## Estado

| Entregable | Estado | Responsable |
|---|---|---|
| Portal (`docs/`) | ✅ Publicado con los 16 vídeos y las fotos del equipo | Fernando |
| README / README_EN (SIM-8) | ✅ Escritos; faltan capturas del manual | Fernando |
| 8 vídeos teóricos | ✅ Publicados en YouTube e incrustados en el portal | Fernando |
| 8 vídeos prácticos | ✅ 8 de 8 publicados e incrustados en el portal | Marcos (1–6) · Fernando (7–8) |
| Script Qiskit (par 8) | ✅ `cuantica/circuitos_cuanticos.py` | Fernando |
| Tablero Kanban (GitHub Projects) | ✅ https://github.com/users/marcosarnez/projects/7 | Fernando |
| Capturas del manual (`docs/assets/capturas/`) | ⏳ Pendiente | *por decidir* |
| Fotos formales (`docs/assets/fernando.jpg`, `docs/assets/marcos.jpg`) | ✅ En el portal | Fernando |

## Cómo completar cosas en el portal
- **Vídeo publicado:** en `docs/videos.js`, pega el ID de YouTube en el campo `yt` del par correspondiente. El ID es lo que va después de `youtu.be/` o de `watch?v=`.
- **Foto:** guárdala en `docs/assets/` y en `docs/index.html` cambia `<div class="foto" data-iniciales="FQ">` por `<div class="foto" data-iniciales="FQ" style="background-image:url(assets/fernando.jpg)">`. Igual con la de Marcos.
- **Enlace del Kanban:** cambia el `href` del enlace con `id="kanban"` en `docs/index.html`.

## Forma de trabajo
```powershell
git switch main
```
```powershell
git pull
```
```powershell
git switch -c feature/<tu-nombre>/<tarea>
```
Haz commits semánticos (`feat:`, `fix:`, `docs:`, `chore:`), sube la rama con `git push -u origin HEAD` y abre un pull request hacia `main`. La otra persona lo revisa antes del merge.
