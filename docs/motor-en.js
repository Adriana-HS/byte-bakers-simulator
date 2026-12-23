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
    fail ? "B800h · WHAT HAPPENS?" : inc ? "AX + 1 · KEEPS CF" : "AX + 1 · UPDATES CF",
    "PC points to the start of a two-byte instruction. Temporary registers start at zero.",
  );
  push({ MAR: s.PC }, "PC → MAR", "The program counter sends the address of the first byte to MAR.");
  push(
    { MDR: word >> 8 },
    "M[MAR] → MDR",
    "Memory sends the high byte, including the opcode and register number.",
  );
  push(
    { IR: s.MDR << 8, PC: start + 1 },
    "MDR → IR ↑ · PC + 1",
    "The high byte of IR is now set. PC moves to the second byte.",
  );
  push({ MAR: s.PC }, "PC → MAR", "The second address goes onto the bus. AX is unchanged.");
  push({ MDR: word & 255 }, "M[MAR] → MDR", "The second byte reaches MDR. Execution has yet to start.");
  if (fail) {
    push(
      { IR: word, PC: start },
      "ERROR · OPCODE 17h",
      "The five high bits of B800h are 10111, a reserved opcode. The Log records 026h before the fault. The CPU restores PC to 024h and stops before writing to AX.",
    );
    return steps;
  }
  push(
    { IR: word, PC: start + 2 },
    "MDR → IR ↓ · PC + 1",
    "With both bytes in IR, the CPU decodes " +
      (inc ? "INC AX. The one is implicit." : "ADD AX, 1. The low byte holds the one."),
  );
  push({ TA: seed }, "AX → TA", "The ALU takes a copy of AX in its first temporary register.");
  if (!inc)
    push(
      { TB: 1 },
      "IR → TB",
      "The second temporary register gets the immediate operand. AX still holds " + seed + ".",
    );
  let AX = (seed + 1) & 255,
    CF = inc ? carry : +(seed === 255);
  push(
    { AX, CF, ZF: +!AX, SF: AX >> 7 },
    "ALU → AX",
    seed +
      " + 1 = " +
      (seed + 1) +
      ". AX holds " +
      AX +
      " (" +
      hex(AX) +
      "). " +
      (inc ? "INC keeps the previous carry flag." : "ADD puts the extra bit in the carry flag.") +
      " ZF indicates zero. SF copies the high bit.",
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
  $("carry").textContent = "Initial CF · " + carry;
  $("carry").setAttribute("aria-pressed", !!carry);
  all("[data-op]").forEach((b) => b.setAttribute("aria-pressed", b.dataset.op === mode));
  $("path").replaceChildren(
    ...steps.map((s, i) => {
      let b = document.createElement("button");
      b.textContent = i === 0 ? "00" : i <= 6 ? "F" + i : "E" + (i - 6);
      b.setAttribute("aria-label", "Pulse " + i + " · " + s.label);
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
    b.setAttribute("aria-label", "Bit " + (7 - i) + " of initial AX. Toggle and restart");
    b.disabled = pos !== 0;
  });
  $("phase").textContent = end
    ? fail
      ? "FAULT"
      : "COMPLETE"
    : !pos
      ? "READY"
      : pos < 6
        ? "FETCH"
        : pos === 6
          ? "DECODE"
          : "EXECUTE";
  $("count").textContent = "PULSE 0" + pos + " / 0" + (steps.length - 1);
  $("transfer").textContent = s.label;
  all(".flags strong").forEach((b, i) => {
    b.textContent = s[["CF", "ZF", "SF"][i]];
    b.classList.toggle("on", b.textContent === "1");
  });
  $("note").textContent = end
    ? fail
      ? "CPU halted at 024h. AX is still " + seed + ". See the trace to find out why."
      : "CF = " +
        s.CF +
        ". A following JC " +
        (s.CF ? "would jump." : "would fall through.") +
        " Try " +
        (mode === "inc" ? "ADD" : "INC") +
        " with the same initial value."
    : pos
      ? s.why
      : fail
        ? "A reserved instruction at 024h. How far will it get?"
        : "Tap the bits to change AX or try INC to compare the carry flag.";
  $("run").innerHTML =
    (timer
      ? "Pause"
      : end
        ? "Replay"
        : pos
          ? "Resume"
          : fail
            ? "Test fault"
            : mode === "inc"
              ? "Run INC"
              : "Run addition") +
    " <span>" +
    (timer ? "Ⅱ" : "▶") +
    "</span>";
  $("prev").disabled = pos === 0;
  $("next").disabled = end;
  $("step").textContent = end ? "Restart" : "One pulse →";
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
    "CPU and buses",
    "The CPU panel during LOAD. Follow the highlighted lines to see the active bus.",
  ],
  [
    "programs.jpg",
    "Programs",
    "The editor shows C++ side by side with the assembly code generated by Compile & Load.",
  ],
  ["log.jpg", "Microsteps", "Find the write in the log and follow the sequence of signals."],
  ["memory.png", "Memory", "Eight physical frames. Find byte 2Bh in frame F2 at offset 05h."],
  ["cache.png", "Cache", "A refill in L1D and L2. Use the counters to distinguish hits from misses."],
  ["virtual-memory.png", "Paging", "The page table after a FIFO eviction and a reload of P7."],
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
  $("frame").alt = label + " in Excel. " + cap;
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
  $("magnify").textContent = $("bigPic").classList.toggle("wide") ? "Fit image" : "Actual size";
};
$("closePic").onclick = () => $("light").close();
$("light").onclose = () => {
  $("bigPic").classList.remove("wide");
  $("magnify").textContent = "Actual size";
};
const tasks = [
  [
    "Eight bits",
    "AX holds 255. What does it hold after you add 1?",
    ["256", "0", "255"],
    1,
    "256 takes nine bits. AX keeps the low eight bits, all zeros.",
    255,
    "add",
  ],
  [
    "Carry",
    "AX holds 255 and CF starts at 0. Which instruction sets CF to 1?",
    ["INC AX", "ADD AX, 1", "Both"],
    1,
    "ADD computes carry. INC keeps the previous value of CF.",
    255,
    "add",
  ],
  [
    "Sign",
    "AX holds 127. Which flag is set after adding 1?",
    ["SF · sign", "CF · carry", "ZF · zero"],
    0,
    "The result is 10000000. The high bit sets SF and 128 fits in eight unsigned bits.",
    127,
    "add",
  ],
  [
    "Jump",
    "AX holds 255 and CF starts at 1. What does JC do after INC AX?",
    ["Halt", "Fall through", "Jump"],
    2,
    "INC preserves CF at 1. JC checks that bit even though AX became zero.",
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
  $("progress").textContent = wins.size + " / 4 solved";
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
  $("advance").textContent = wins.size === 4 ? "View lessons →" : "Next →";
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
        $("feedback").textContent = "Correct! " + why;
        $("advance").hidden = false;
        $("advance").textContent = wins.size === 4 ? "View lessons →" : "Next →";
      } else {
        b.className = "wrong";
        $("feedback").textContent =
          "Try again. " +
          [
            "How many bits are to the right of the ninth?",
            "One instruction recalculates CF.",
            "Look at the leftmost bit.",
            "INC preserves CF.",
          ][i];
      }
    };
    $("opts").append(b);
  });
}
function toBox(a, c, op, from = "retos") {
  let b = $("returnBox");
  b.hidden = false;
  b.textContent = from === "retos" ? "← Back to challenge" : "← Back to short";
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
