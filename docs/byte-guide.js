const byteGuide = document.getElementById("byte-guide");
const byteStart = document.getElementById("start-byte-guide");
const byteClose = document.getElementById("close-byte-guide");
const bytePrevious = document.getElementById("byte-guide-previous");
const byteNext = document.getElementById("byte-guide-next");
const byteDownload = document.getElementById("byte-guide-download");
const byteTitle = document.getElementById("byte-guide-title");
const byteCount = document.getElementById("byte-guide-count");
const byteStation = document.getElementById("byte-guide-station");
const byteStops = byteGuide.querySelector(".byte-route-stops");
const bytePairs = [...document.querySelectorAll("#video-pairs .pair h3")];
const byteDestinations = [...bytePairs.map(heading => heading.closest(".pair")), document.getElementById("recursos")];
const byteCopy = {
  es: ["Recorrido Byte", "Cerrar el recorrido", "Anterior", "Siguiente par →", "Ir a recursos →", "Descargar XLSM ↓", "Par", "Recursos y entrega"],
  en: ["Byte's route", "Close the guide", "Previous", "Next pair →", "Go to resources →", "Download XLSM ↓", "Pair", "Resources and download"]
};
let byteCurrent = 0;
let byteFrame;

byteStart.setAttribute("aria-controls", byteGuide.id);
byteStart.setAttribute("aria-expanded", "false");
byteDownload.href = document.getElementById("workbook-download").href;
for (const destination of byteDestinations) {
  const dot = document.createElement("span");
  dot.className = "byte-route-stop";
  byteStops.append(dot);
}

function renderByteGuide() {
  const [title, close, previous, next, resources, download, pair, final] = byteCopy[document.documentElement.lang];
  const atResources = byteCurrent === bytePairs.length;
  byteTitle.textContent = title;
  byteClose.setAttribute("aria-label", close);
  bytePrevious.textContent = previous;
  bytePrevious.disabled = byteCurrent === 0;
  byteNext.textContent = byteCurrent === bytePairs.length - 1 ? resources : next;
  byteNext.hidden = atResources;
  byteDownload.textContent = download;
  byteDownload.hidden = !atResources;
  byteCount.textContent = atResources ? `${byteDestinations.length}/${byteDestinations.length}` : `${pair} ${byteCurrent + 1}/${bytePairs.length}`;
  byteStation.textContent = atResources ? final : bytePairs[byteCurrent].textContent;
  byteGuide.style.setProperty("--byte-position", `${byteCurrent * 100 / (byteDestinations.length - 1)}%`);
  [...byteStops.children].forEach((dot, index) => { dot.dataset.reached = String(index <= byteCurrent); });
}

function goToByteStation(index) {
  byteCurrent = index;
  renderByteGuide();
  byteDestinations[index].scrollIntoView({ block: "start", behavior: "instant" });
}

function showByteGuide() {
  byteGuide.hidden = false;
  byteStart.setAttribute("aria-expanded", "true");
  goToByteStation(0);
}

byteStart.addEventListener("click", event => {
  if (event.ctrlKey || event.metaKey || event.shiftKey || event.altKey) return;
  event.preventDefault();
  showByteGuide();
  byteNext.focus({ preventScroll: true });
});
byteClose.addEventListener("click", () => {
  byteGuide.hidden = true;
  byteStart.setAttribute("aria-expanded", "false");
  const destination = byteDestinations[byteCurrent];
  destination.tabIndex = -1;
  destination.focus({ preventScroll: true });
});
bytePrevious.addEventListener("click", () => {
  goToByteStation(byteCurrent - 1);
  if (bytePrevious.disabled) byteNext.focus({ preventScroll: true });
});
byteNext.addEventListener("click", () => {
  goToByteStation(byteCurrent + 1);
  if (byteNext.hidden) byteDownload.focus({ preventScroll: true });
});

addEventListener("scroll", () => {
  if (byteGuide.hidden || byteFrame) return;
  byteFrame = requestAnimationFrame(() => {
    byteFrame = null;
    const readingLine = innerHeight * 0.38;
    let index = 0;
    byteDestinations.forEach((section, candidate) => {
      if (section.getBoundingClientRect().top <= readingLine) index = candidate;
    });
    const atBottom = scrollY + innerHeight >= document.documentElement.scrollHeight - 2;
    if (atBottom) index = byteDestinations.length - 1;
    if (index !== byteCurrent) {
      byteCurrent = index;
      renderByteGuide();
    }
  });
}, { passive: true });

new MutationObserver(renderByteGuide).observe(document.documentElement, { attributes: true, attributeFilter: ["lang"] });
renderByteGuide();
if (new URL(location.href).searchParams.get("recorrido") === "1") showByteGuide();
