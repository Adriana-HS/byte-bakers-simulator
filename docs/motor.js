const $ = (id) => document.getElementById(id),
  all = (q) => [...document.querySelectorAll(q)];
const hex = (x, n = 2) => x.toString(16).toUpperCase().padStart(n, "0") + "h";
function trace(mode, seed, carry) {
  const fail = mode === "err",
    inc = mode === "inc",
    word = fail ? 0xb800 : inc ? 0x4800 : 0x3001,
    start = fail ? 36 : 0;
  let s = { AX: seed, CF: carry, ZF: 0, SF: 0, PC: start, MAR: 0, MDR: 0, IR: 0, TA: 0, TB: 0 };
  let steps = [];
  const push = (changes, label, why) => steps.push((s = { ...s, ...changes, label, why }));
  push(
    {},
    fail ? "B800h · ¿QUÉ PASARÁ?" : inc ? "AX + 1 · CONSERVA CF" : "AX + 1 · CALCULA CF",
    "El contador PC indica dónde empieza la instrucción de dos bytes. Los registros auxiliares arrancan en cero.",
  );
  push(
    { MAR: s.PC },
    "PC → MAR",
    "La dirección del primer byte pasa del contador de programa al registro de dirección.",
  );
  push(
    { MDR: word >> 8 },
    "M[MAR] → MDR",
    "La memoria entrega el byte alto. Contiene el código de operación y el identificador del registro.",
  );
  push(
    { IR: s.MDR << 8, PC: start + 1 },
    "MDR → IR ↑ · PC + 1",
    "La mitad alta de IR ya está cargada. PC avanza al segundo byte.",
  );
  push({ MAR: s.PC }, "PC → MAR", "Se coloca la segunda dirección en el bus. AX sigue intacto.");
  push(
    { MDR: word & 255 },
    "M[MAR] → MDR",
    "El segundo byte llega al registro de datos. Todavía no se ejecutó la operación.",
  );
  if (fail) {
    push(
      { IR: word, PC: start },
      "ERROR · OPCODE 17h",
      "Los cinco bits altos de B800h son 10111. Esa operación está reservada. El Log registra 026h antes del fallo. Al decodificar, la CPU restaura PC a 024h y se detiene antes de escribir en AX.",
    );
    return steps;
  }
  push(
    { IR: word, PC: start + 2 },
    "MDR → IR ↓ · PC + 1",
    "Con los dos bytes en IR, la CPU reconoce " +
      (inc ? "INC AX. El uno va implícito." : "ADD AX, 1. El uno está en el byte bajo."),
  );
  push({ TA: seed }, "AX → TA", "La ALU recibe una copia de AX en su primer registro temporal.");
  if (!inc)
    push(
      { TB: 1 },
      "IR → TB",
      "El segundo temporal recibe el operando inmediato. Observá que AX todavía contiene " + seed + ".",
    );
  let AX = (seed + 1) & 255,
    CF = inc ? carry : +(seed === 255);
  push(
    { AX, CF, ZF: +!AX, SF: AX >> 7 },
    "ALU → AX",
    seed +
      " + 1 = " +
      (seed + 1) +
      ". En AX quedan " +
      AX +
      " (" +
      hex(AX) +
      "). " +
      (inc
        ? "INC conserva el acarreo anterior."
        : "ADD actualiza el acarreo con el bit que queda fuera del registro.") +
      " ZF indica si el resultado es cero y SF copia el bit superior.",
  );
  return steps;
}
let mode = "add",
  seed = 255,
  carry = 0,
  pos = 0,
  timer = null,
  steps;
const bits = Array.from({ length: 8 }, (_, i) => {
  const b = document.createElement("button");
  $("bits").append(b);
  b.onclick = () => {
    seed ^= 1 << (7 - i);
    setup();
  };
  return b;
});
function stop() {
  clearInterval(timer);
  timer = null;
}
function go(n) {
  stop();
  pos = Math.min(steps.length - 1, Math.max(0, n));
  draw();
}
function setup() {
  stop();
  steps = trace(mode, seed, carry);
  pos = 0;
  $("seed").value = seed;
  $("carry").textContent = "CF inicial · " + carry;
  $("carry").setAttribute("aria-pressed", !!carry);
  all("[data-op]").forEach((b) => b.setAttribute("aria-pressed", b.dataset.op === mode));
  $("path").replaceChildren(
    ...steps.map((s, i) => {
      let b = document.createElement("button");
      b.textContent = i === 0 ? "00" : i <= 6 ? "F" + i : "E" + (i - 6);
      b.setAttribute("aria-label", "Pulso " + i + " · " + s.label);
      b.onclick = () => go(i);
      return b;
    }),
  );
  draw();
}
function draw() {
  const s = steps[pos],
    end = pos === steps.length - 1,
    fail = mode === "err";
  $("decimal").textContent = s.AX + " · " + hex(s.AX);
  bits.forEach((b, i) => {
    let v = (s.AX >> (7 - i)) & 1;
    b.textContent = v;
    b.setAttribute("aria-pressed", !!v);
    b.setAttribute("aria-label", "Bit " + (7 - i) + " de AX inicial. Cambiar y reiniciar");
    b.disabled = pos !== 0;
  });
  $("phase").textContent = end
    ? fail
      ? "FALLO"
      : "COMPLETA"
    : !pos
      ? "LISTO"
      : pos < 6
        ? "LECTURA"
        : pos === 6
          ? "DECODIFICACIÓN"
          : "EJECUCIÓN";
  $("count").textContent = "PULSO 0" + pos + " / 0" + (steps.length - 1);
  $("transfer").textContent = s.label;
  all(".flags strong").forEach((b, i) => {
    b.textContent = s[["CF", "ZF", "SF"][i]];
    b.classList.toggle("on", b.textContent === "1");
  });
  $("note").textContent = end
    ? fail
      ? "La CPU se detuvo en 024h. AX sigue en " + seed + ". Mirá la traza para saber por qué."
      : "CF = " +
        s.CF +
        ". Si siguiera JC, " +
        (s.CF ? "saltaría." : "seguiría de largo.") +
        " Probá " +
        (mode === "inc" ? "ADD" : "INC") +
        " con el mismo valor inicial."
    : pos
      ? s.why
      : fail
        ? "Una instrucción reservada en 024h. ¿Hasta qué pulso llega?"
        : "Tocá los bits para cambiar AX o probá INC y compará qué pasa con el acarreo.";
  $("run").innerHTML =
    (timer
      ? "Pausar"
      : end
        ? "Repetir"
        : pos
          ? "Continuar"
          : fail
            ? "Probar fallo"
            : mode === "inc"
              ? "Ejecutar INC"
              : "Ejecutar suma") +
    " <span>" +
    (timer ? "Ⅱ" : "▶") +
    "</span>";
  $("prev").disabled = pos === 0;
  $("next").disabled = end;
  $("step").textContent = end ? "Volver al inicio" : "Un pulso →";
  all("#path button").forEach((b, i) => {
    b.classList.toggle("past", i < pos);
    b.setAttribute("aria-current", i === pos);
  });
  $("regs").innerHTML = ["PC", "MAR", "MDR", "IR", "TA", "TB"]
    .map(
      (k) =>
        "<span>" +
        k +
        " <strong>" +
        hex(s[k], k === "IR" ? 4 : ["MAR", "PC"].includes(k) ? 3 : 2) +
        "</strong></span>",
    )
    .join("");
  $("why").textContent = s.why;
}
$("run").onclick = () => {
  if (timer) {
    stop();
    draw();
    return;
  }
  if (pos === steps.length - 1) pos = 0;
  const tick = () => {
    pos++;
    if (pos === steps.length - 1) stop();
    draw();
  };
  timer = setInterval(tick, 530);
  tick();
};
$("prev").onclick = () => go(pos - 1);
$("next").onclick = () => go(pos + 1);
$("step").onclick = () => go((pos + 1) % steps.length);
$("reset").onclick = () => {
  seed = mode === "err" ? 0 : 255;
  carry = 0;
  setup();
};
$("seed").onchange = (e) => {
  seed = Math.min(255, Math.max(0, Math.round(+e.target.value)));
  setup();
};
$("carry").onclick = () => {
  carry = 1 - carry;
  setup();
};
all("[data-op]").forEach(
  (b) =>
    (b.onclick = () => {
      let old = mode;
      mode = b.dataset.op;
      if (mode === "err") seed = 0;
      else if (old === "err") seed = 255;
      setup();
    }),
);
setup();

const jump = (id) => {
  $(id).scrollIntoView({ block: "start" });
};
$("burger").onclick = () => {
  $("burger").setAttribute("aria-expanded", $("menu").classList.toggle("open"));
};
$("menu").onclick = () => {
  $("burger").setAttribute("aria-expanded", "false");
  $("menu").classList.remove("open");
};
const sheets = [
  [
    "simulator.png",
    "CPU y buses",
    "El panel completo durante una lectura LOAD. Seguí las líneas de color para ver qué bus está activo.",
  ],
  [
    "programs.jpg",
    "Programas",
    "El editor muestra el código C++ junto al ensamblador generado por Compile & Load.",
  ],
  [
    "log.jpg",
    "Micropasos",
    "En el historial podés ubicar la escritura y reconstruir el orden de las señales.",
  ],
  [
    "memory.png",
    "Memoria",
    "Ocho marcos de memoria física. Buscá el byte 2Bh en el marco F2, posición 05h.",
  ],
  [
    "cache.png",
    "Caché",
    "La recarga aparece en L1D y L2. Los contadores permiten distinguir los aciertos de los fallos.",
  ],
  [
    "virtual-memory.png",
    "Paginación",
    "La tabla de páginas después de un desalojo FIFO y la recarga de P7.",
  ],
];
let current = 0;
const sheetBtns = sheets.map(([file, label], i) => {
  let b = document.createElement("button");
  b.innerHTML = "<small>0" + (i + 1) + "</small>" + label;
  b.onclick = () => slide(i);
  $("sheetTabs").append(b);
  return b;
});
function slide(i) {
  current = (i + sheets.length) % sheets.length;
  let [file, label, cap] = sheets[current];
  $("frame").src = "img/manual-" + file;
  $("frame").alt = label + " en Excel. " + cap;
  $("caption").textContent = cap;
  $("picno").textContent = "0" + (current + 1) + " / 06";
  sheetBtns.forEach((b, j) => b.setAttribute("aria-pressed", j === current));
}
$("back").onclick = () => slide(current - 1);
$("forward").onclick = () => slide(current + 1);
slide(0);
$("zoom").onclick = () => {
  $("bigPic").src = $("frame").src;
  $("bigPic").alt = $("frame").alt;
  $("bigText").textContent = $("caption").textContent;
  $("light").showModal();
};
$("magnify").onclick = () => {
  $("magnify").textContent = $("bigPic").classList.toggle("wide")
    ? "Ajustar a pantalla"
    : "Ver al 100 %";
};
$("closePic").onclick = () => $("light").close();
$("light").onclose = () => {
  $("bigPic").classList.remove("wide");
  $("magnify").textContent = "Ver al 100 %";
};
const tasks = [
  [
    "Ocho bits",
    "Si AX vale 255 y sumás 1, ¿qué valor queda en AX?",
    ["256", "0", "255"],
    1,
    "256 necesita nueve bits. AX conserva los ocho de la derecha, todos en cero.",
    255,
    "add",
  ],
  [
    "El acarreo",
    "AX vale 255 y CF empieza en 0. ¿Qué instrucción deja CF en 1?",
    ["INC AX", "ADD AX, 1", "Ambas"],
    1,
    "ADD calcula el acarreo. INC conserva el valor anterior de CF.",
    255,
    "add",
  ],
  [
    "El signo",
    "Con AX en 127, ¿qué bandera se enciende tras sumar 1?",
    ["SF · signo", "CF · acarreo", "ZF · cero"],
    0,
    "El resultado es 10000000. El bit superior enciende SF y los ocho bits alcanzan para guardar 128 sin signo.",
    127,
    "add",
  ],
  [
    "El salto",
    "AX vale 255 y CF empieza en 1. Se ejecuta INC AX y luego JC. ¿Qué pasa?",
    ["Se detiene", "Sigue de largo", "Salta"],
    2,
    "INC conserva el 1 de CF. JC consulta ese bit, aunque AX haya quedado en cero.",
    255,
    "inc",
  ],
];
let wins = new Set(),
  selected = 0;
try {
  wins = new Set(
    JSON.parse(localStorage.getItem("bbRetos2") || "[]").filter((n) => [0, 1, 2, 3].includes(n)),
  );
} catch {}
function save() {
  try {
    localStorage.setItem("bbRetos2", JSON.stringify([...wins]));
  } catch {}
}
const allowed = (i) => !i || (wins.has(0) && (i !== 3 || (wins.has(1) && wins.has(2))));
const nodes = tasks.map((_, i) => {
  let b = document.createElement("button");
  b.onclick = () => ask(i);
  $("tree").append(b);
  return b;
});
function map() {
  nodes.forEach((b, i) => {
    b.disabled = !allowed(i);
    b.setAttribute("aria-pressed", selected === i);
    b.innerHTML =
      "<span>" + (wins.has(i) ? "✓" : allowed(i) ? "0" + (i + 1) : "·") + "</span>" + tasks[i][0];
  });
  $("progress").textContent = wins.size + " / 4 resueltos";
}
function ask(i) {
  selected = i;
  map();
  const [title, q, options, right, why] = tasks[i];
  $("qtitle").textContent = "0" + (i + 1) + " / " + title.toUpperCase();
  $("ask").textContent = q;
  $("opts").replaceChildren();
  $("feedback").textContent = wins.has(i) ? why : "";
  $("advance").hidden = !wins.has(i);
  $("advance").textContent = wins.size === 4 ? "Ir a clases →" : "Siguiente →";
  options.forEach((o, n) => {
    const b = document.createElement("button");
    b.textContent = o;
    if (wins.has(i) && n === right) b.className = "correct";
    b.onclick = () => {
      if (n === right) {
        wins.add(i);
        save();
        map();
        b.className = "correct";
        $("feedback").textContent = "¡Exacto! " + why;
        $("advance").hidden = false;
        $("advance").textContent = wins.size === 4 ? "Ir a clases →" : "Siguiente →";
      } else {
        b.className = "wrong";
        $("feedback").textContent =
          "Probá otra vez. " +
          [
            "¿Cuántos bits hay a la derecha del noveno?",
            "Una instrucción vuelve a calcular CF.",
            "Fijate en el bit de la izquierda.",
            "INC conserva CF.",
          ][i];
      }
    };
    $("opts").append(b);
  });
}
function toBox(a, c, op, from = "retos") {
  let b = $("returnBox");
  b.hidden = false;
  b.textContent = from === "retos" ? "← Volver al desafío" : "← Volver al corto";
  b.onclick = () => {
    stop();
    draw();
    jump(from);
    b.hidden = true;
  };
  seed = a;
  carry = c;
  mode = op;
  setup();
  jump("circuito");
  $("run").focus({ preventScroll: true });
}
$("try").onclick = () => toBox(tasks[selected][5], +(selected === 3), tasks[selected][6]);
const remaining = () => tasks.findIndex((_, i) => allowed(i) && !wins.has(i));
$("advance").onclick = () => (remaining() === -1 ? jump("capsulas") : ask(remaining()));
$("startOver").onclick = () => {
  wins.clear();
  save();
  ask(0);
};
ask(Math.max(0, remaining()));
