// Biblioteca de 16 cápsulas (8 pares teoría + práctica).
// Para publicar un vídeo, pega su ID de YouTube en "yt" (lo que va después de watch?v= o youtu.be/).
// Ejemplo: https://youtu.be/dQw4w9WgXcQ  ->  yt: "dQw4w9WgXcQ"
window.PARES = [
  {
    es: "Von Neumann, registros y ciclo canónico",
    en: "Von Neumann, registers and the canonical cycle",
    teoria:   { yt: "pR-JS8rdjdg", es: "Modelo Von Neumann, registros y las 4 fases", en: "Von Neumann model, registers and the 4 phases" },
    practica: { yt: "Ejvjwnyqh0A", es: "Una instrucción aritmética paso a paso: PC, IR, ALU y registros", en: "An arithmetic instruction step by step: PC, IR, ALU and registers" }
  },
  {
    es: "Buses del sistema, buffers tri-estado y micro-palabra",
    en: "System buses, tri-state buffers and the control word",
    teoria:   { yt: "vodcoZNX58A", es: "Buses de datos, dirección y control; High-Z y micro-palabra", en: "Data, address and control buses; High-Z and the control word" },
    practica: { yt: "D_Kyc-IP1qw", es: "Transferencias por bus: buffers activos vs High-Z", en: "Bus transfers: active buffers vs High-Z" }
  },
  {
    es: "Jerarquía de caché multinivel (L1I, L1D, L2)",
    en: "Multi-level cache hierarchy (L1I, L1D, L2)",
    teoria:   { yt: "M3K-W1fw1PQ", es: "Localidad, L1I/L1D de 8 B y L2 unificada de 32 B", en: "Locality, 8 B L1I/L1D and a unified 32 B L2" },
    practica: { yt: "SGR47-Mj0D0", es: "Un bucle en el simulador: primer Miss, Hits y Hit Rate", en: "A loop in the simulator: first Miss, Hits and Hit Rate" }
  },
  {
    es: "Memoria física vs virtual y Page Fault",
    en: "Physical vs virtual memory and Page Fault",
    teoria:   { yt: "oPQikVI0sEM", es: "16 páginas de 32 B sobre 8 marcos, bits P/Dirty y swap", en: "16 pages of 32 B over 8 frames, P/Dirty bits and swap" },
    practica: { yt: "in9ksxPaeco", es: "Provocando un Page Fault: desalojo y recarga", en: "Triggering a Page Fault: eviction and reload" }
  },
  {
    es: "Periféricos de E/S mapeados (teclado y LCD)",
    en: "Memory-mapped I/O peripherals (keyboard and LCD)",
    teoria:   { yt: "lmLhDQXaqjo", es: "E/S mapeada, cola del teclado, buffer del LCD e IN/OUT", en: "Memory-mapped I/O, keyboard queue, LCD buffer and IN/OUT" },
    practica: { yt: "i6qozBWmX5U", es: "Teclado virtual → cola en RAM → LCD 8×1", en: "Virtual keyboard → RAM queue → 8×1 LCD" }
  },
  {
    es: "Directorio de programas y editor CRUD",
    en: "Program directory and CRUD editor",
    teoria:   { yt: "Dg4dNGI3g1o", es: "Diseño de la ISA y traducción a código máquina", en: "ISA design and translation to machine code" },
    practica: { yt: "64ykIc2VNM4", es: "Crear, editar, guardar, borrar y ejecutar un programa", en: "Create, edit, save, delete and run a program" }
  },
  {
    es: "Metodologías ágiles: Kanban y Gitflow",
    en: "Agile methods: Kanban and Gitflow",
    teoria:   { yt: "E1IMSGPprb4", es: "Kanban (WIP, lead time) y Gitflow (ramas, commits, review)", en: "Kanban (WIP, lead time) and Gitflow (branches, commits, review)" },
    practica: { yt: "Uhmw96sI3HA", es: "GitHub Projects y terminal Git: ramas, PRs y merge", en: "GitHub Projects and Git terminal: branches, PRs and merge" }
  },
  {
    es: "Computación cuántica: teoría, hardware y Qiskit",
    en: "Quantum computing: theory, hardware and Qiskit",
    teoria:   { yt: "yFb_LTLQrto", es: "Qubits, superposición, entrelazamiento y compuertas", en: "Qubits, superposition, entanglement and gates" },
    practica: { yt: "svkltpOnGFM", es: "Circuito en Qiskit, AerSimulator e histograma", en: "Qiskit circuit, AerSimulator and histogram" }
  }
];
