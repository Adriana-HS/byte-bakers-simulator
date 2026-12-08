const strings = {
  skip: ["Saltar al contenido", "Skip to content"],
  nav: ["Secciones", "Sections"],
  language: ["Idioma", "Language"],
  navVideos: ["Cápsulas", "Videos"],
  navResources: ["Recursos", "Resources"],
  navTeam: ["Equipo", "Team"],
  course: ["Santa Cruz · SIS-131 · Arquitectura de Computadoras", "Santa Cruz · SIS-131 · Computer Architecture"],
  faculty: ["Docente · Ing. Paulo César Loayza Carrasco", "Instructor · Eng. Paulo César Loayza Carrasco"],
  hero: ["Seguí el recorrido de un byte.", "Follow the path of a byte."],
  heroCopy: ["Explorá la CPU, la jerarquía de memoria y el teclado de una computadora de 8 bits. Usá el simulador de Excel para avanzar micropaso a micropaso.", "Explore the CPU, memory hierarchy, and keyboard of an 8-bit computer. Step through the Excel simulator one microstep at a time."],
  heroAlt: ["Captura de Excel con la CPU, los buses activos y el mapa de memoria de Byte Bakers", "Excel screenshot of the Byte Bakers CPU, active buses, and memory map"],
  heroCaption: ["Simulator · Una lectura de memoria en la hoja de Excel", "Simulator · A memory read in the Excel workbook"],
  download: ["Descargar simulador XLSM", "Download the XLSM simulator"],
  browse: ["Recorrer con Byte ↓", "Explore with Byte ↓"],
  library: ["Biblioteca de cápsulas", "Video library"],
  captionHelp: ["Para cambiar los subtítulos, abrí la configuración del reproductor y elegí Español o Inglés entre las pistas disponibles.", "To switch captions, open the player's settings and choose Spanish or English from the available tracks."],
  repo: ["Repositorio", "Repository"],
  board: ["Tablero Kanban", "Kanban board"],
  manual: ["Manual del simulador", "Simulator manual"],
  slides: ["Diapositivas de la defensa", "Defense slides"],
  slidesPending: ["Diapositivas de la defensa · pendientes", "Defense slides · pending"],
  bellCode: ["Experimento de Bell · código Qiskit", "Bell experiment · Qiskit source"],
  adriana: ["Diseño de la CPU, ISA y buses. Integra el libro y documenta el recorrido de las instrucciones.", "Designs the CPU, ISA, and buses. Integrates the workbook and documents the instruction flow."],
  karen: ["Diseño de memoria, caché y MMU. Implementa las pruebas de paginación y el experimento de Bell.", "Designs memory, cache, and the MMU. Implements paging tests and the Bell experiment."],
  misael: ["Interfaz, animación y periféricos. Implementa el editor de programas y la integración visual del simulador.", "Designs the interface, animation, and peripherals. Implements the program editor and integrates the simulator views."],
  team: ["El equipo", "The team"],
  footer: ["Proyecto final · SIS-131 · Santa Cruz", "Final project · SIS-131 · Santa Cruz"],
  theory: ["Teoría", "Theory"],
  practice: ["Práctica", "Practice"],
  youtube: ["Abrir en YouTube", "Watch on YouTube"],
  play: ["Reproducir", "Play"],
  pair: ["Par", "Pair"]
};

const authors = {
  adriana: "Adriana Hernández",
  karen: "Karen Liz Landívar Zambrana",
  misael: "Misael Álvaro Guzmán Villarroel"
};

const lessons = [
  {author: "adriana", title: ["CPU y registros", "CPU and registers"], videos: [
    ["9U0e3LGO2CY", "Cómo suma una CPU de 8 bits", "How an 8-bit CPU adds"],
    ["eByy4IqSfqk", "De FFh a 00h en Excel paso a paso", "From FFh to 00h in Excel step by step"]
  ]},
  {author: "adriana", title: ["Buses y palabra de control", "Buses and the control word"], videos: [
    ["gADGcPC4N_4", "Buses, alta impedancia y micro-palabra en una CPU de 8 bits", "Buses, high impedance, and the control word in an 8-bit CPU"],
    ["yJSEoxbO2g8", "Siguiendo STORE y LOAD por los buses de Byte Bakers", "Tracing STORE and LOAD on the Byte Bakers buses"]
  ]},
  {author: "karen", title: ["Jerarquía de caché", "Cache hierarchy"], videos: [
    ["6MhTTbnMLec", "Caché y localidad: L1I, L1D y L2", "Cache and locality: L1I, L1D, and L2"],
    ["hcGBYjrV87I", "Del MISS al HIT en el simulador", "From cache miss to hit in the simulator"]
  ]},
  {author: "karen", title: ["Memoria virtual", "Virtual memory"], videos: [
    ["_wMAr4p2D48", "Memoria virtual: páginas y marcos", "Virtual memory: pages and frames"],
    ["DbfSKSoaEDA", "De RAM a swap y de vuelta", "From RAM to swap and back"]
  ]},
  {author: "misael", title: ["Entrada y salida mapeadas en memoria", "Memory-mapped input and output"], videos: [
    ["xNR2q5ybpHA", "E/S mapeada en memoria: teclado y LCD", "Memory-mapped I/O: keyboard and LCD"],
    ["V0Xck5OxUTo", "Del teclado al LCD con IN y OUT", "From keyboard to LCD with IN and OUT"]
  ]},
  {author: "misael", title: ["ISA y catálogo de programas", "ISA and program catalog"], videos: [
    ["HuVEl2dU0hw", "ISA de 8 bits y ensamblador", "8-bit ISA and assembler"],
    ["lYX2NnD1Xqw", "Editor CRUD de programas en acción", "CRUD program editor in action"]
  ]},
  {author: "adriana", title: ["Kanban y Gitflow", "Kanban and Gitflow"], videos: [
    ["mRla7PVOxwc", "Cómo organizamos el trabajo con Kanban y Gitflow", "How we organize our work with Kanban and Gitflow"],
    ["QS1MX8IT6_g", "De una tarjeta al merge en Byte Bakers", "From a Kanban card to a merge in Byte Bakers"]
  ]},
  {author: "karen", title: ["Computación cuántica", "Quantum computing"], videos: [
    ["Me0f71icES4", "Qubits, compuertas y hardware", "Qubits, gates, and hardware"],
    ["QkZY3qhhrro", "Experimento de Bell con Qiskit", "Bell experiment with Qiskit"]
  ]}
];

const translations = [];
const introLanguage = new URL(location.href).searchParams.get("lang");
let language = introLanguage === "en" ? "en" : "es";

function bind(element, values, attribute) {
  translations.push({element, values, attribute});
  return element;
}

function node(tag, className, text) {
  const element = document.createElement(tag);
  if (className) element.className = className;
  if (text) element.textContent = text;
  return element;
}

function buildVideo([id, es, en], lesson, part) {
  const ordinal = lesson * 2 + part + 1;
  const label = "V" + String(ordinal).padStart(2, "0");
  const title = [es, en];
  const article = node("article", "video");
  article.dataset.video = label;
  const copy = node("div", "video-copy");
  const meta = node("p", "video-meta");
  meta.append(node("span", "", label), bind(node("span"), strings[part === 0 ? "theory" : "practice"]));
  copy.append(meta, bind(node("h4"), title));

  const poster = bind(node("button", "poster"), strings.play.map((t, i) => t + " · " + title[i]), "aria-label");
  poster.type = "button";
  const image = node("img");
  image.src = "https://i.ytimg.com/vi/" + id + "/hqdefault.jpg";
  image.alt = "";
  image.loading = "lazy";
  const play = node("span", "play", "▶");
  play.setAttribute("aria-hidden", "true");
  poster.append(image, play);
  article.append(poster);

  const external = bind(node("a"), strings.youtube);
  external.href = "https://www.youtube.com/watch?v=" + id;
  external.target = "_blank";
  external.rel = "noopener";
  copy.append(external);
  poster.addEventListener("click", () => {
    const frame = bind(node("iframe", "player"), title, "title");
    frame.title = title[language === "es" ? 0 : 1];
    frame.setAttribute("aria-describedby", "caption-help");
    frame.allow = "autoplay; encrypted-media; picture-in-picture; fullscreen";
    frame.allowFullscreen = true;
    const params = new URLSearchParams({autoplay: "1", cc_load_policy: "1", cc_lang_pref: language, hl: language});
    frame.src = "https://www.youtube-nocookie.com/embed/" + id + "?" + params;
    poster.replaceWith(frame);
    frame.focus();
  }, {once: true});
  article.append(copy);
  return article;
}

const gallery = document.getElementById("video-pairs");
lessons.forEach((lesson, index) => {
  const group = node("section", "pair");
  const header = node("div", "pair-head");
  const topic = bind(node("h3"), lesson.title);
  topic.id = "pair-" + (index + 1);
  group.setAttribute("aria-labelledby", topic.id);
  header.append(
    bind(node("span", "pair-index"), strings.pair.map(word => word + " " + (index + 1))),
    topic,
    node("p", "pair-author", authors[lesson.author])
  );
  const videos = node("div", "videos");
  videos.append(...lesson.videos.map((video, part) => buildVideo(video, index, part)));
  group.append(header, videos);
  gallery.append(group);
});

const videoCount = lessons.reduce((total, lesson) => total + lesson.videos.length, 0);
bind(document.getElementById("library-count"), [
  lessons.length + " pares · " + videoCount + " cápsulas",
  lessons.length + " pairs · " + videoCount + " videos"
]);

const buttons = [...document.querySelectorAll("[data-language]")];
document.querySelectorAll("[data-text]").forEach(el => bind(el, strings[el.dataset.text]));
document.querySelectorAll("[data-label]").forEach(el => bind(el, strings[el.dataset.label], "aria-label"));
document.querySelectorAll("[data-alt]").forEach(el => bind(el, strings[el.dataset.alt], "alt"));

function setLanguage(value) {
  language = value;
  const index = value === "en" ? 1 : 0;
  document.documentElement.lang = value;
  translations.forEach(({element, values, attribute}) => {
    if (attribute) element.setAttribute(attribute, values[index]);
    else element.textContent = values[index];
  });
  buttons.forEach(button => button.setAttribute("aria-pressed", String(button.dataset.language === value)));
  document.getElementById("manual").href = "https://github.com/Adriana-HS/byte-bakers-simulator/blob/develop/" + (index ? "README_EN.md" : "README.md");
}
buttons.forEach(button => button.addEventListener("click", () => {
  setLanguage(button.dataset.language);
  if (location.protocol === "http:" || location.protocol === "https:") {
    const url = new URL(location.href);
    url.searchParams.set("lang", language);
    history.replaceState(null, "", url);
  }
}));
setLanguage(language);

if (location.protocol === "http:" || location.protocol === "https:") {
  const entry = document.getElementById("slides-resource");
  const link = entry.querySelector("a");
  fetch(link.href, {method: "HEAD", credentials: "same-origin"}).then(response => {
    if (response.ok) {
      link.hidden = false;
      entry.querySelector("span").hidden = true;
    }
  }).catch(() => {});
}
