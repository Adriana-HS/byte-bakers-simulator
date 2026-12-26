(() => {
  "use strict";
  // Pixel art drawn for Byte Bakers. Each overlay uses the same 52 × 48 grid.
  const art = `<svg class="bb-art" viewBox="0 0 52 48" fill="currentColor" aria-hidden="true" shape-rendering="crispEdges">
 <ellipse class="bb-shadow" cx="26" cy="44" rx="16" ry="2" fill="#7a553d" opacity=".23"/>
 <g class="bb-legs">
  <path class="bb-left" d="M13 35h5v8h-7v-3h2zM22 35h3v7h-4v-3h1z"/>
  <path class="bb-right" d="M34 35h5v5h2v3h-7zM27 35h3v4h1v3h-4z"/>
 </g>
 <g class="bb-body">
  <g class="bb-arm"><path d="M9 30H4v-6H1v-5h6v5h2z"/><path d="M3 21h2v3H3z" fill="#ffb344"/></g>
  <g class="bb-hand"><path d="M43 27h4v-4h4v7h-3v3h-5z"/><path d="M48 25h2v3h-2z" fill="#ffb344"/></g>
  <path d="M8 38V27H5v-5H3v-9h3v-3h5V8h30v2h5v3h3v9h-2v5h-3v11z"/>
  <path fill="var(--rim)" d="M10 36V25H7v-5H5v-6h3v-2h5v-2h26v2h5v2h3v6h-2v5h-3v11z"/>
  <path fill="var(--crust)" d="M10 31v-7H8v-4H5v-6h3v-2h5v-2h26v2h5v2h2v5h-3v4h-2v8z"/>
  <path fill="var(--crumb)" d="M13 33V23h-3v-7h5v-3h22v3h5v7h-3v10z"/>
  <path fill="var(--bread)" d="M13 30v-8h-3v-6h5v-3h22v3h4v6h-3v8z"/>
  <path fill="var(--shine)" d="M7 16h2v-3h5v-2h10v2h-9v2h-5v4H7zM36 11h3v2h-3z"/>
  <path fill="var(--crumb)" d="M15 16h2v2h-2zM35 18h2v2h-2zM24 14h2v2h-2z"/>
  <path fill="var(--crust)" d="M12 34h12v1H12zM38 34h3v1h-3z"/>
  <g class="bb-face">
   <path fill="#fa8863" d="M14 26h5v2h-5zM33 26h5v2h-5z"/>
   <g class="bb-eyes"><path d="M17 20h4v6h-4zM31 20h4v6h-4z"/><path fill="#fff" d="M18 20h2v2h-2zM32 20h2v2h-2z"/></g>
   <path class="bb-smile" d="M23 25h2v2h2v-2h2v3h-1v1h-4v-1h-1z"/>
   <path class="bb-happy" d="M16 24v-3h2v-2h3v2h2v3h-2v-2h-3v2zM29 24v-3h2v-2h3v2h2v3h-2v-2h-3v2zM23 25h6v4h-2v2h-2v-2h-2z"/>
   <path class="bb-oh" d="M24 26h4v4h-4z"/>
   <path class="bb-closed" d="M16 23h2v1h3v-1h2v2h-2v1h-3v-1h-2zM29 23h2v1h3v-1h2v2h-2v1h-3v-1h-2zM25 28h2v2h-2z"/>
   <g class="bb-specs" fill="none" stroke="currentColor" stroke-width="1.6"><path d="M13 20h10v7H13zM29 20h10v7H29zM23 22h6"/></g>
  </g>
  <g class="bb-hat">
   <path d="M16 12V8h-3V3h3V1h5v-2h10v2h5v2h3v5h-3v5H16z"/>
   <path fill="#fffcf0" d="M18 11V6h-3V4h2V3h5V1h8v2h5v1h2v2h-3v5z"/>
   <path fill="#b7d9df" d="M20 6h2v3h-2zM25 4h2v5h-2zM30 6h2v3h-2zM18 10h16v1H18z"/>
  </g>
  <g class="bb-cans">
   <path d="M4 26V12h3V8h5V5h28v3h5v4h3v14h-3V13h-3v-3h-4V8H14v2h-4v3H7v13zM2 19h9v12H2zM41 19h9v12h-9z"/>
   <path fill="#8af3cf" d="M4 21h4v7H4zM44 21h4v7h-4zM14 5h24v1H14z"/>
   <path fill="#4e728a" d="M8 20h2v9H8zM42 20h2v9h-2z"/>
  </g>
  <g class="bb-book"><path d="M12 31h10v1h8v-1h10v9H30v2h-8v-2H12z"/><path fill="#65caaa" d="M14 33h8v1h3v6h-3v-2h-8zM38 33h-8v1h-3v6h3v-2h8z"/><path fill="#fff6d5" d="M14 32h8v2h-8zM30 32h8v2h-8z"/></g>
  <g class="bb-crown"><path d="M16 11V1h4v3h3V1h2v-2h2v2h2v3h3V1h4v10z"/><path fill="#ffcd27" d="M18 4h1v2h5V4h1V2h2v2h1v2h5V4h1v5H18z"/><path fill="#ff7154" d="M25 6h2v2h-2z"/></g>
 </g>
 <g class="bb-bit"><path d="M39 0h12v13H39z"/><path fill="#a0f8cb" d="M40 1h10v11H40z"/><path d="M44 3h2v5h2v2h-6V8h2V6h-2V4h2z"/></g>
 <g class="bb-notes" fill="var(--effect)"><path d="M43 2h7v3h-5v5h-4V7h2zM4 6h5v2H6v5H2v-3h2z"/></g>
 <g class="bb-spark" fill="var(--effect)"><path d="M4 6h2v3h3v2H6v3H4v-3H1V9h3zM45 2h2v3h3v2h-3v3h-2V7h-3V5h3zM46 34h2v2h2v2h-2v2h-2v-2h-2v-2h2z"/></g>
 <path class="bb-heart" fill="#f35b44" d="M40 2h4v2h2V2h4v2h2v4h-2v2h-2v2h-2v2h-2v-2h-2v-2h-2V8h-2V4h2z"/>
 <path class="bb-puzzle" fill="var(--effect)" d="M42 2h7v2h2v4h-2v2h-3v2h-2V8h4V5h-5v2h-3V4h2zM44 14h2v2h-2z"/>
 <path class="bb-zzz" fill="var(--effect)" d="M38 5h6v2h-2v2h-2v1h4v2h-7V9h2V7h-1zM45 -3h7v2h-2v2h-2v1h4v2h-7V1h2v-2h-2z"/>
 <g class="bb-smoke" fill="#97857b"><path d="M15 6V3h-2V0h2v-2h2v3h-2v1h2v4zM30 5V2h2v-3h2v4h-2v2z"/></g>
</svg>`;
  const one = (selector) => document.querySelector(selector);
  const english = document.documentElement.lang === "en";
  const t = (es, en) => (english ? en : es);
  const root = document.documentElement;
  const home = !!one("#circuito");
  const puppets = new Map();
  const reduced = matchMedia("(prefers-reduced-motion: reduce)");
  const read = (key) => {
    try {
      return localStorage.getItem("bb." + key) === "1";
    } catch {
      return false;
    }
  };
  function keep(key, value) {
    try {
      localStorage.setItem("bb." + key, value ? "1" : "0");
    } catch {}
  }
  let gold = read("gold") || (home && wins.size === 4);
  let hidden = read("hidden"),
    still = read("still"),
    classic = read("classic");
  let active,
    napTimer,
    misses = 0,
    lastReaction = -1;
  const reshow = document.createElement("button");
  reshow.className = "bb-restore";
  reshow.textContent = t("Mostrar Byte", "Show Byte");
  reshow.onclick = () => {
    hidden = false;
    keep("hidden", false);
    applyPreferences();
    const nearest = [...puppets.values()].sort(
      (a, b) =>
        Math.abs(a.getBoundingClientRect().top - innerHeight / 2) -
        Math.abs(b.getBoundingClientRect().top - innerHeight / 2),
    )[0];
    nearest?.focus({ preventScroll: true });
  };
  one("header .wrap").after(reshow);
  const panel = document.createElement("div");
  panel.id = "byte-pop";
  panel.setAttribute("popover", "auto");
  panel.setAttribute("role", "dialog");
  panel.setAttribute("aria-label", t("Byte, tu guía", "Byte, your guide"));
  panel.innerHTML = `<div class="bb-line"><strong></strong><button type="button" class="bb-close" aria-label="${t("Cerrar", "Close")}">×</button></div>
<p class="bb-tip" role="status"></p>
<div class="bb-prefs">
<label><input type="checkbox" id="bb-still">${t("Reducir movimiento", "Reduce motion")}</label>
<label id="bb-color"><input type="checkbox" id="bb-gold">Golden Byte</label>
<button class="bb-hide">${t("Ocultar a Byte", "Hide Byte")}</button></div>`;
  document.body.append(panel);
  const stillBox = one("#bb-still"),
    goldBox = one("#bb-gold");
  function applyPreferences() {
    root.classList.toggle("bb-off", hidden);
    root.classList.toggle("bb-calm", still || reduced.matches);
    root.classList.toggle("bb-gold", gold && !classic);
    reshow.hidden = !hidden;
    stillBox.checked = still || reduced.matches;
    stillBox.disabled = reduced.matches;
    one("#bb-color").hidden = !gold;
    goldBox.checked = gold && !classic;
    one("#byte-pop strong").textContent = gold && !classic ? "Golden Byte" : "Byte";
  }
  stillBox.onchange = () => {
    still = stillBox.checked;
    keep("still", still);
    applyPreferences();
  };
  goldBox.onchange = () => {
    classic = !goldBox.checked;
    keep("classic", classic);
    applyPreferences();
  };
  reduced.addEventListener("change", applyPreferences);
  one(".bb-hide").onclick = () => {
    panel.hidePopover();
    hidden = true;
    keep("hidden", true);
    applyPreferences();
    reshow.focus({ preventScroll: true });
  };
  one(".bb-close").onclick = () => {
    panel.hidePopover();
    active?.focus({ preventScroll: true });
  };
  panel.addEventListener("toggle", () => {
    for (const b of puppets.values())
      b.setAttribute("aria-expanded", b === active && panel.matches(":popover-open"));
  });
  function placePanel() {
    if (!active || !panel.matches(":popover-open")) return;
    const r = active.getBoundingClientRect();
    if (r.bottom < 0 || r.top > innerHeight) {
      panel.hidePopover();
      return;
    }
    const x = Math.min(
      innerWidth - panel.offsetWidth - 12,
      Math.max(12, r.left + r.width / 2 - panel.offsetWidth / 2),
    );
    const after = r.bottom + panel.offsetHeight + 16 <= innerHeight;
    const y = after ? r.bottom + 8 : r.top - panel.offsetHeight - 8;
    panel.style.left = x + "px";
    panel.style.top = Math.max(8, y) + "px";
  }
  window.addEventListener("resize", placePanel);
  window.addEventListener("scroll", placePanel, { passive: true });
  function greet(b, message) {
    if (panel.matches(":popover-open")) panel.hidePopover();
    active = b;
    let n = (lastReaction + 1 + Math.floor(Math.random() * 3)) % 4;
    lastReaction = n;
    b.dataset.reaction = ["love", "hop", "wave", "spark"][n];
    clearTimeout(b.reactionTimer);
    b.reactionTimer = setTimeout(() => delete b.dataset.reaction, 1400);
    one(".bb-tip").textContent = message;
    panel.showPopover();
    placePanel();
  }
  function mount(name, parent, style, tip, first = false) {
    if (!parent) return;
    const b = document.createElement("button");
    b.type = "button";
    b.className = "bb-friend";
    b.dataset.place = name;
    b.dataset.style = style;
    b.dataset.pose = "rest";
    b.setAttribute("aria-label", t("Byte · Pista y ajustes", "Byte · Tip and settings"));
    b.title = t("Tocá a Byte para ver una pista y sus ajustes", "Tap Byte for a tip and settings");
    b.setAttribute("aria-expanded", "false");
    b.setAttribute("aria-controls", panel.id);
    b.innerHTML = style === "quantum" ? '<span class="bb-double">' + art + art + "</span>" : art;
    b.onclick = () => greet(b, tip());
    first ? parent.prepend(b) : parent.append(b);
    puppets.set(name, b);
    return b;
  }
  const phrase = (es, en) => () => t(es, en);
  const bookTips = [
    [
      "Cada bit de la palabra de control enciende una señal. Mirá los bits 0 y 3 de F1.",
      "Each control bit enables a signal. Look at bits 0 and 3 in F1.",
    ],
    [
      "La caché guarda bloques. Releé el mismo byte y buscá el cambio de MISS a HIT.",
      "Cache stores blocks. Read the same byte twice and watch MISS turn into HIT.",
    ],
    [
      "Cambiá entre BIN, HEX y DEC. El byte sigue siendo el mismo.",
      "Switch between BIN, HEX and DEC. It is still the same byte.",
    ],
  ];
  const bellTip = phrase(
    "Las dos figuras representan 00 y 11. Tocá el enlace al circuito para ver cómo se preparan.",
    "The two figures stand for 00 and 11. Open the circuit to see how they are prepared.",
  );
  const intersection = new IntersectionObserver((entries) => {
    for (const entry of entries) entry.target.classList.toggle("bb-visible", entry.isIntersecting);
  });
  function bookStop(id, name, tip, style = "reader") {
    const h = one("#" + id);
    if (!h) return;
    const holder = document.createElement("div");
    holder.className = "bb-chapter";
    h.before(holder);
    holder.append(h);
    mount(name, holder, style, tip);
  }
  function sectionStop(id, style, tip) {
    const h = one("#" + id + " h2");
    const holder = document.createElement("div");
    holder.className = "bb-heading";
    h.before(holder);
    holder.append(h);
    return mount(id, holder, style, tip);
  }
  function reward() {
    if (gold) return;
    gold = true;
    classic = false;
    keep("gold", true);
    keep("classic", false);
    applyPreferences();
  }
  function pose(b, next) {
    if (b.dataset.pose === next) return;
    delete b.dataset.reaction;
    b.dataset.pose = next;
  }
  if (home) {
    const holder = one(".under");
    const cpu = mount(
      "cpu",
      holder,
      "plain",
      () => {
        if (mode === "err")
          return t(
            "B800h se detiene al decodificar. Mirá el PC en el pulso 6.",
            "B800h stops at decode. Check PC at pulse 6.",
          );
        if (mode === "inc")
          return t(
            "INC deja CF como estaba. Cambiá el acarreo inicial y repetí.",
            "INC keeps CF unchanged. Toggle the initial carry and try again.",
          );
        return t(
          "Probá con 255 y sumá uno. Si me aparece un 1 arriba, encontraste el noveno bit.",
          "Try adding one to 255. When a 1 pops up above me, you found the ninth bit.",
        );
      },
      true,
    );
    function cpuPose() {
      const end = pos === steps.length - 1;
      const out = end && mode === "add" && steps[pos].CF === 1;
      pose(cpu, end ? (mode === "err" ? "toast" : out ? "carry" : "win") : pos ? "pulse" : "hello");
      cpu.style.setProperty("--pin", pos % 2 ? "#ff762d" : "#009c7b");
      cpu.dataset.tick = String(pos % 2);
    }
    new MutationObserver(cpuPose).observe(one("#count"), { childList: true });
    cpuPose();
    const sheetTips = [
      [
        "Seguí las líneas encendidas desde el registro que entrega el dato.",
        "Follow the active lines from the register that sends the data.",
      ],
      [
        "Buscá la misma operación en el editor y en el ensamblador.",
        "Find the same operation in the editor and the assembly listing.",
      ],
      [
        "Buscá WRITEBACK para ver en qué paso cambia el registro.",
        "Look for WRITEBACK to find when the register changes.",
      ],
      ["En el marco F2, buscá 2Bh en la posición 05h.", "Look for 2Bh at offset 05h of frame F2."],
      [
        "Compará los contadores de L1D y L2 después de una segunda lectura.",
        "Compare the L1D and L2 counters after a second read.",
      ],
      [
        "Buscá la página 7 y fijate qué marco tiene asignado.",
        "Find page 7 and check its assigned frame.",
      ],
    ];
    const hint = document.createElement("div");
    hint.className = "bb-caption";
    const desc = one("#caption");
    desc.before(hint);
    hint.append(desc);
    const sheet = mount("excel", hint, "point", () => t(...sheetTips[current]), true);
    sheet.classList.add("bb-guide");
    new MutationObserver(() => {
      sheet.dataset.tick = String(current % 2);
      pose(sheet, "point");
      clearTimeout(sheet.pointTimer);
      sheet.pointTimer = setTimeout(() => pose(sheet, "rest"), 1500);
    }).observe(desc, { childList: true });
    sectionStop(
      "manual",
      "reader",
      phrase(
        "Para seguir el recorrido de una instrucción, abrí el capítulo 7 del README.",
        "To trace a single instruction, open chapter 7 in the README.",
      ),
    );
    const player = mount(
      "capsulas",
      one("#pairView > .bar"),
      "music",
      phrase(
        "Probá la teoría y después la práctica del mismo par. El enlace de abajo te lleva al capítulo relacionado.",
        "Try the theory video, then the matching demo. The link below leads to the relevant chapter.",
      ),
      true,
    );
    const listen = () => pose(player, one("#players iframe") ? "listening" : "rest");
    new MutationObserver(listen).observe(one("#players"), { childList: true, subtree: true });
    listen();
    const hints = [
      [
        "De 1 0000 0000, quedate con los ocho bits de la derecha.",
        "Keep the rightmost eight bits of 1 0000 0000.",
      ],
      [
        "INC conserva el acarreo. ¿Cuál de las dos instrucciones puede cambiarlo?",
        "INC keeps the carry. Which instruction can change it?",
      ],
      [
        "En 10000000, el primer bit de la izquierda indica el signo.",
        "In 10000000, the leftmost bit is the sign bit.",
      ],
      ["JC mira CF. Después de INC, CF todavía vale 1.", "JC checks CF. After INC, CF is still 1."],
    ];
    const top = document.createElement("div");
    top.className = "bb-challenge";
    const title = one("#qtitle");
    title.before(top);
    top.append(title);
    const quiz = mount("retos", top, "quiz", () => t(...hints[selected]));
    const medal = document.createElement("div");
    medal.className = "bb-medal";
    medal.setAttribute("role", "status");
    one("#tree").after(medal);
    function mark() {
      misses = 0;
      pose(quiz, wins.has(selected) ? "win" : "think");
      applyBadge();
    }
    function applyBadge() {
      medal.hidden = !gold;
      if (gold) medal.textContent = t("★ Golden Byte desbloqueado", "★ Golden Byte unlocked");
    }
    mark();
    one("#retos").addEventListener("click", (event) => {
      const b = event.target.closest("button");
      if (!b) return;
      if (b.closest("#tree") || b.id === "startOver" || b.id === "advance") mark();
      if (!b.closest("#opts")) return;
      if (b.classList.contains("correct")) {
        if (wins.size === 4) reward();
        mark();
      } else {
        misses++;
        pose(quiz, misses >= 2 ? "toast" : "oops");
        if (misses >= 2)
          one("#feedback").textContent =
            t("Una pista de Byte. ", "A hint from Byte. ") + t(...hints[selected]);
      }
    });
    sectionStop("cuantica", "quantum", bellTip);
    const reel = one("#reel");
    const shorts = mount(
      "cortos",
      one(".playList"),
      "music",
      phrase(
        "Los cortos funcionan sin sonido. Podés repetir cada ejemplo en la caja de arriba.",
        "The shorts are silent. You can replay each example on the panel above.",
      ),
      true,
    );
    for (const event of ["play", "pause", "ended", "emptied"])
      reel.addEventListener(event, () => pose(shorts, reel.paused ? "rest" : "listening"));
    sectionStop(
      "equipo",
      "chef",
      phrase(
        "¡Gracias por recorrer Byte Bakers conmigo! En cada perfil podés abrir el código de esa persona.",
        "Thanks for joining me! Each profile links to a module that person worked on.",
      ),
    );
  } else if (one("#lab-byte")) {
    mount("lab", one("#lab-byte"), "quantum", () => one("#tip").textContent);
  } else if (one("#bb-missing")) {
    mount(
      "404",
      one("#bb-missing"),
      "burnt",
      phrase(
        "Se nos pasó de cocción este byte. Volvé al inicio y probemos otra ruta.",
        "This byte stayed in the oven too long. Let’s try another route from home.",
      ),
    );
  } else if (one("#s1")) {
    ["s6", "s10", "s13"].forEach((id, i) => bookStop(id, id, phrase(...bookTips[i])));
    bookStop(
      "intro0",
      "docs",
      phrase(
        "En el índice elegí un capítulo. Tocá un diagrama para verlo a tamaño completo.",
        "Pick a chapter from the contents. Tap a diagram to see it full size.",
      ),
    );
  } else {
    bookStop(
      "intro0",
      "setup",
      phrase(
        "El experimento se reproduce con Python y Qiskit, por separado de Excel.",
        "The experiment runs in Python and Qiskit, separately from Excel.",
      ),
    );
    bookStop(
      "intro2",
      "bell",
      phrase(
        "524 veces 00 y 500 veces 11. Son 1.024 mediciones en total.",
        "524 shots of 00 and 500 of 11 make 1,024 shots.",
      ),
      "quantum",
    );
  }
  if (gold) keep("gold", true);
  applyPreferences();
  for (const b of puppets.values()) intersection.observe(b);
  const napDelay = 45000;
  let lastInput = Date.now();
  function scheduleCheck() {
    const left = napDelay - (Date.now() - lastInput);
    if (left > 0) {
      napTimer = setTimeout(scheduleCheck, left);
      return;
    }
    napTimer = 0;
    if (!panel.matches(":popover-open")) root.classList.add("bb-asleep");
    else napTimer = setTimeout(scheduleCheck, napDelay);
  }
  for (const type of ["pointerdown", "pointermove", "scroll", "keydown", "focusin"])
    document.addEventListener(
      type,
      () => {
        lastInput = Date.now();
        if (!napTimer) {
          root.classList.remove("bb-asleep");
          napTimer = setTimeout(scheduleCheck, napDelay);
        }
      },
      { passive: true },
    );
  napTimer = setTimeout(scheduleCheck, napDelay);
})();
