const en = document.documentElement.lang === "en",
  textFor = (es, eng) => (en ? eng : es),
  tail = en ? "-en" : "";
const pairs = [
  {
    author: "adriana",
    title: ["CPU y registros", "CPU and registers"],
    videos: [
      ["9U0e3LGO2CY", "Cómo suma una CPU de 8 bits", "How an 8-bit CPU adds"],
      ["eByy4IqSfqk", "De FFh a 00h en Excel paso a paso", "From FFh to 00h in Excel step by step"],
    ],
  },
  {
    author: "adriana",
    title: ["Buses y palabra de control", "Buses and the control word"],
    videos: [
      [
        "gADGcPC4N_4",
        "Buses, alta impedancia y micro-palabra en una CPU de 8 bits",
        "Buses, high impedance, and the control word in an 8-bit CPU",
      ],
      [
        "yJSEoxbO2g8",
        "Siguiendo STORE y LOAD por los buses de Byte Bakers",
        "Tracing STORE and LOAD on the Byte Bakers buses",
      ],
    ],
  },
  {
    author: "karen",
    title: ["Jerarquía de caché", "Cache hierarchy"],
    videos: [
      ["6MhTTbnMLec", "Caché y localidad: L1I, L1D y L2", "Cache and locality: L1I, L1D, and L2"],
      ["hcGBYjrV87I", "Del MISS al HIT en el simulador", "From cache miss to hit in the simulator"],
    ],
  },
  {
    author: "karen",
    title: ["Memoria virtual", "Virtual memory"],
    videos: [
      ["_wMAr4p2D48", "Memoria virtual: páginas y marcos", "Virtual memory: pages and frames"],
      ["DbfSKSoaEDA", "De RAM a swap y de vuelta", "From RAM to swap and back"],
    ],
  },
  {
    author: "misael",
    title: ["Entrada y salida mapeadas en memoria", "Memory-mapped input and output"],
    videos: [
      ["xNR2q5ybpHA", "E/S mapeada en memoria: teclado y LCD", "Memory-mapped I/O: keyboard and LCD"],
      ["V0Xck5OxUTo", "Del teclado al LCD con IN y OUT", "From keyboard to LCD with IN and OUT"],
    ],
  },
  {
    author: "misael",
    title: ["ISA y catálogo de programas", "ISA and program catalog"],
    videos: [
      ["HuVEl2dU0hw", "ISA de 8 bits y ensamblador", "8-bit ISA and assembler"],
      ["lYX2NnD1Xqw", "Editor CRUD de programas en acción", "CRUD program editor in action"],
    ],
  },
  {
    author: "adriana",
    title: ["Kanban y Gitflow", "Kanban and Gitflow"],
    videos: [
      [
        "mRla7PVOxwc",
        "Cómo organizamos el trabajo con Kanban y Gitflow",
        "How we organize our work with Kanban and Gitflow",
      ],
      [
        "QS1MX8IT6_g",
        "De una tarjeta al merge en Byte Bakers",
        "From a Kanban card to a merge in Byte Bakers",
      ],
    ],
  },
  {
    author: "karen",
    title: ["Computación cuántica", "Quantum computing"],
    videos: [
      ["Me0f71icES4", "Qubits, compuertas y hardware", "Qubits, gates, and hardware"],
      ["QkZY3qhhrro", "Experimento de Bell con Qiskit", "Bell experiment with Qiskit"],
    ],
  },
];
const teacher = {
  adriana: "Adriana Hernández Severich",
  karen: "Karen Liz Landívar Zambrana",
  misael: "Misael Álvaro Guzmán Villarroel",
};
// Caption tracks observed per video in the December 2026 signed-out review.
const automaticSpanish = new Set([5, 6, 7, 8, 15, 16]);
const durations = [
  "2:51",
  "3:41",
  "3:13",
  "4:15",
  "3:59",
  "4:39",
  "3:14",
  "3:41",
  "2:19",
  "3:11",
  "2:30",
  "3:09",
  "1:56",
  "2:52",
  "3:15",
  "3:24",
];
const chapters = [7, 5, 10, 9, 11, 12, 14, 0],
  pictures = [0, 2, 4, 5, 0, 1];
const shortNames = [
  ["CPU y registros", "CPU and registers"],
  ["Buses y control", "Buses and control"],
  ["Caché multinivel", "Multilevel cache"],
  ["Memoria virtual", "Virtual memory"],
  ["Teclado y LCD", "Keyboard and LCD"],
  ["ISA y editor CRUD", "ISA and CRUD editor"],
  ["Kanban y Gitflow", "Kanban and Gitflow"],
  ["Cuántica y Qiskit", "Quantum and Qiskit"],
];
const two = (n) => String(n).padStart(2, "0"),
  plain = (s) =>
    s
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "");
let pair = 0,
  cc = en ? "en" : "es",
  matches = [],
  clip = 0,
  playing = null;
const targetPair = () => {
  const m = location.hash.match(/^#(pair-|v)(\d+)$/i);
  if (!m) return -1;
  return m[1] === "pair-" ? +m[2] - 1 : Math.floor((+m[2] - 1) / 2);
};
function jumpToPair(n) {
  if (n < 0 || n > 7) return;
  $("search").value = "";
  pair = n;
  filterPairs();
  jump("capsulas");
}
function selectPair(n, scroll = false) {
  pair = n;
  history.replaceState(null, "", "#pair-" + (pair + 1));
  displayPair();
  if (scroll && innerWidth < 820) jump("pairView");
}
function filterPairs() {
  const key = plain($("search").value.trim());
  matches = [];
  $("topicList").replaceChildren();
  pairs.forEach((lesson, i) => {
    const line = [
      teacher[lesson.author],
      ...lesson.title,
      ...lesson.videos.flat(),
      ...shortNames[i],
      "V" + two(2 * i + 1),
      "V" + two(2 * i + 2),
    ].join(" ");
    if (!plain(line).includes(key)) return;
    matches.push(i);
    const btn = document.createElement("button");
    btn.dataset.pair = i;
    btn.id = "pair-" + (i + 1);
    btn.innerHTML =
      "<b>" +
      two(i + 1) +
      "</b><span>" +
      shortNames[i][+en] +
      '</span><img src="media/' +
      lesson.author +
      '.jpg" alt="' +
      teacher[lesson.author] +
      '">';
    btn.onclick = () => selectPair(i, true);
    $("topicList").append(btn);
  });
  $("matchCount").textContent = matches.length
    ? matches.length + " " + textFor("de 8 pares", "of 8 pairs")
    : textFor("Sin resultados. Probá otro nombre o tema.", "No results. Try another name or topic.");
  $("pairView").hidden = !matches.length;
  if (!matches.length) {
    playing = null;
    $("players").replaceChildren();
    return;
  }
  if (!matches.includes(pair)) pair = matches[0];
  displayPair();
}
function displayPair() {
  const lesson = pairs[pair],
    name = teacher[lesson.author],
    auto = lesson.videos.every((_, j) => automaticSpanish.has(2 * pair + j + 1));
  playing = null;
  all("[data-pair]").forEach((b) => b.setAttribute("aria-pressed", +b.dataset.pair === pair));
  all("[data-cc]").forEach((b) => b.setAttribute("aria-pressed", b.dataset.cc === cc));
  $("pairTitle").textContent = two(pair + 1) + " / " + lesson.title[+en];
  $("former").disabled = $("later").disabled = matches.length === 1;
  $("players").replaceChildren();
  lesson.videos.forEach(([id, es, eng], j) => {
    const idx = 2 * pair + j,
      auto = automaticSpanish.has(idx + 1),
      title = textFor(es, eng),
      label = "V" + two(idx + 1),
      kind = j ? textFor("Práctica", "Practice") : textFor("Teoría", "Theory");
    const el = document.createElement("article");
    el.dataset.video = label;
    el.innerHTML =
      '<div class="by"><img src="media/' +
      lesson.author +
      '.jpg" alt=""><div><small>' +
      label +
      " · " +
      kind.toUpperCase() +
      '</small><a href="#' +
      lesson.author +
      '">' +
      name +
      '</a></div></div><div class="picture"></div><h3>' +
      title +
      '</h3><div class="bar"><small>' +
      (auto ? textFor("CC · ES automático", "CC · Auto ES") : "CC · ES / EN") +
      '</small><a href="https://www.youtube.com/watch?v=' +
      id +
      '" target="_blank" rel="noopener">YouTube ↗</a></div>';
    $("players").append(el);
    const holder = el.querySelector(".picture");
    function poster() {
      const b = document.createElement("button");
      b.className = "watch";
      b.setAttribute("aria-label", textFor("Reproducir ", "Play ") + label + " · " + title);
      b.innerHTML =
        '<img alt="" loading="lazy" src="https://i.ytimg.com/vi/' +
        id +
        '/hqdefault.jpg"><span>▶</span><b>' +
        durations[idx] +
        "</b>";
      b.querySelector("img").onerror = (e) => {
        e.currentTarget.hidden = true;
      };
      b.onclick = () => {
        if (playing) playing.restore();
        $("reel").pause();
        const iframe = document.createElement("iframe");
        iframe.allow = "autoplay; encrypted-media; picture-in-picture; fullscreen";
        iframe.allowFullscreen = true;
        iframe.title = title;
        iframe.referrerPolicy = "strict-origin-when-cross-origin";
        iframe.src =
          "https://www.youtube-nocookie.com/embed/" +
          id +
          "?" +
          new URLSearchParams({
            autoplay: "1",
            cc_load_policy: "1",
            cc_lang_pref: auto ? "es" : cc,
            hl: en ? "en" : "es",
            playsinline: "1",
          });
        holder.replaceChildren(iframe);
        playing = { restore: poster, idx: j };
        iframe.focus({ preventScroll: true });
      };
      holder.replaceChildren(b);
    }
    poster();
  });
  const target = pair === 7 ? "bell" + tail + ".html" : "manual" + tail + ".html#s" + chapters[pair];
  $("extra").innerHTML =
    '<a href="' +
    target +
    '">' +
    (pair === 7
      ? textFor("Ver experimento de Bell", "Open Bell experiment")
      : "README · " + textFor("Capítulo ", "Chapter ") + chapters[pair]) +
    " ↗</a>" +
    (pair < 6
      ? '<a id="seeSheet" href="#excel">' + textFor("Ver en Excel", "See in Excel") + " ↑</a>"
      : pair === 6
        ? '<a href="https://github.com/users/Adriana-HS/projects/4">Kanban ↗</a>'
        : '<a href="#cuantica">Qiskit ↓</a>');
  if ($("seeSheet")) $("seeSheet").onclick = () => slide(pictures[pair]);
  $("ccInfo").textContent =
    (auto
      ? textFor(
          "En este par YouTube solo ofreció subtítulos automáticos en español.",
          "For this pair, YouTube only offered automatic Spanish captions.",
        )
      : textFor(
          "Elegí el idioma de CC antes de reproducir o cambialo en el reproductor.",
          "Choose a CC language before playing or change it in the player.",
        )) + textFor(" Si falla la inserción, abrí YouTube.", " If playback fails, open YouTube.");
}
$("search").oninput = filterPairs;
all("[data-cc]").forEach(
  (b) =>
    (b.onclick = () => {
      cc = b.dataset.cc;
      let active = playing?.idx;
      displayPair();
      if (active !== undefined) all(".watch")[active]?.click();
    }),
);
$("former").onclick = () =>
  selectPair(matches[(matches.indexOf(pair) + matches.length - 1) % matches.length]);
$("later").onclick = () => selectPair(matches[(matches.indexOf(pair) + 1) % matches.length]);
$("openTrace").onclick = () => ($("traza").open = true);
function showReel(n) {
  clip = n;
  const vid = $("reel"),
    stem = ["Dos-ceros", "Un-byte-dos-lecturas"][n] + tail;
  vid.pause();
  vid.poster = stem + ".jpg";
  vid.src = stem + ".mp4";
  vid.load();
  $("clipLink").href = vid.src;
  all("[data-clip]").forEach((b) => b.setAttribute("aria-pressed", +b.dataset.clip === n));
  $("reelText").textContent = n
    ? textFor(
        "El byte 10000000 cambia de valor según cómo lo leas. Probá sumar uno a 127.",
        "One byte, two readings. Try adding one to 127.",
      )
    : textFor(
        "Dos instrucciones dejan AX en cero. ¿Cómo cambia el acarreo?",
        "Two instructions leave AX at zero. What happens to carry?",
      );
  vid.setAttribute("aria-label", $("reelText").textContent);
}
all("[data-clip]").forEach(
  (b) =>
    (b.onclick = () => {
      showReel(+b.dataset.clip);
      $("reel")
        .play()
        .catch(() => {});
    }),
);
$("reel").onplay = () => {
  if (playing) {
    playing.restore();
    playing = null;
  }
};
$("reelTest").onclick = () => {
  $("reel").pause();
  toBox(clip ? 127 : 255, 0, "add", "cortos");
};
function anchor() {
  const n = targetPair();
  if (n >= 0 && n < 8) jumpToPair(n);
  if (location.hash === "#traza") $("traza").open = true;
  if (["#videos", "#video-pairs", "#byte-guide", "#start-byte-guide"].includes(location.hash))
    jump("capsulas");
}
window.addEventListener("hashchange", anchor);
document.addEventListener("click", (event) => {
  const link = event.target.closest('a[href^="#pair-"]');
  if (!link) return;
  event.preventDefault();
  history.replaceState(null, "", link.getAttribute("href"));
  anchor();
});
all(".langs a").forEach(
  (link) =>
    (link.onclick = () => {
      const y = scrollY,
        sec =
          [
            "inicio",
            "circuito",
            "excel",
            "manual",
            "capsulas",
            "retos",
            "cuantica",
            "cortos",
            "equipo",
            "recursos",
          ]
            .filter((id) => $(id).getBoundingClientRect().top < innerHeight * 0.42)
            .pop() || "inicio";
      link.hash = sec === "capsulas" ? "pair-" + (pair + 1) : sec;
      try {
        sessionStorage.setItem(
          "bb-language",
          JSON.stringify({
            pair,
            selected,
            current,
            mode,
            seed,
            carry,
            pos,
            clip,
            show: $("traza").open,
          }),
        );
      } catch {}
    }),
);
try {
  const state = JSON.parse(sessionStorage.getItem("bb-language"));
  sessionStorage.removeItem("bb-language");
  if (state) {
    pair = state.pair;
    clip = state.clip;
    slide(state.current);
    if (allowed(state.selected)) ask(state.selected);
    mode = state.mode;
    seed = state.seed;
    carry = state.carry;
    setup();
    go(state.pos);
    $("traza").open = state.show;
  }
} catch {}
filterPairs();
showReel(clip);
anchor();
const params = new URLSearchParams(location.search);
if (params.get("recorrido") === "1" && targetPair() < 0) jumpToPair(0);
if (params.get("lang") === "en" && !en)
  location.replace("index-en.html" + (params.has("recorrido") ? "?recorrido=1" : "") + location.hash);
