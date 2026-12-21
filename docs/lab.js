(() => {
  const el = (id) => document.getElementById(id);
  const query = new URLSearchParams(location.search);
  const en = query.get("lang") === "en";
  const tr = (es, english) => (en ? english : es);
  if (en) {
    document.documentElement.lang = "en";
    document.title = "Byte Bakers · Quantum lab";
    document.querySelectorAll("[data-en]").forEach((b) => (b.textContent = b.dataset.en));
    el("home").href = "index-en.html#cuantica";
    el("guide").href = "bell-en.html";
    el("archive").href = "bell-en.html#intro2";
    el("language").textContent = "Español";
    el("language").href = "lab.html";
  }
  const fmt = new Intl.NumberFormat(en ? "en" : "es-BO", { maximumFractionDigits: 2 });
  const pct = (p) => fmt.format(p * 100) + " %";
  let single = location.hash === "#bloch",
    theta = 0,
    phi = 0,
    trail = [],
    counts = null;
  // Keep the experiment settings when switching languages. Samples are always local.
  el("cx").checked = query.get("cx") !== "0";
  if (query.get("basis") === "X") el("basis").value = "X";
  if (query.has("loss")) el("loss").value = query.get("loss");
  if (["10", "100", "1024", "10000"].includes(query.get("shots")))
    el("shots").value = query.get("shots");
  const angle = (key, limit) => Math.min(limit, Math.max(0, Number(query.get(key)) || 0));
  theta = angle("theta", 180);
  phi = angle("phi", 360);
  const values = () =>
    single
      ? [(1 + quantum.vector(theta, phi)[2]) / 2, (1 - quantum.vector(theta, phi)[2]) / 2]
      : quantum.pair(el("cx").checked, el("basis").value, +el("loss").value / 100);
  function spin() {
    const [x, y, z] = quantum.vector(theta, phi);
    const dx = 87 * (x * Math.cos(Math.PI / 6) + y * 0.5);
    const dy = 87 * ((x * 0.5 - y * Math.cos(Math.PI / 6)) * Math.sin(0.36) - z * Math.cos(0.36));
    for (const [attr, v] of [
      ["x", dx],
      ["y", dy],
    ]) {
      el("needle").setAttribute(attr + "2", v);
      el("point").setAttribute("c" + attr, v);
    }
    el("drop").setAttribute(
      "d",
      "M0 0L" + dx + " " + (dy + 87 * z * Math.cos(0.36)) + "L" + dx + " " + dy,
    );
    el("theta").value = theta;
    el("phi").value = phi;
    el("theta-value").textContent = fmt.format(theta) + "°";
    el("phi-value").textContent = fmt.format(phi) + "°";
    el("xyz").textContent =
      "(x, y, z) = (" + [x, y, z].map((v) => fmt.format(Math.abs(v) < 0.005 ? 0 : v)).join(", ") + ")";
    el("history").textContent = trail.length
      ? trail.join(" → ")
      : tr("Aplicá una puerta al estado actual.", "Apply a gate to the current state.");
  }
  function draw() {
    const basis = single ? "Z" : el("basis").value;
    const cx = el("cx").checked;
    el("bell").setAttribute("aria-pressed", !single);
    el("bloch").setAttribute("aria-pressed", single);
    el("pair-controls").hidden = single;
    el("single-controls").hidden = !single;
    const params = new URLSearchParams({
      lang: en ? "es" : "en",
      basis: el("basis").value,
      cx: Number(cx),
      loss: el("loss").value,
      shots: el("shots").value,
      theta,
      phi,
    });
    el("language").href = "lab.html?" + params + (single ? "#bloch" : "#bell");
    el("download").hidden = !counts;
    el("loss-value").textContent = el("loss").value + " %";
    document.querySelector(".wires").classList.toggle("split", !cx);
    document.querySelectorAll(".read").forEach((b) => (b.textContent = "M" + basis));
    if (single) spin();
    el("basis-now").textContent = single
      ? "q₀ · Z"
      : "q₁ q₀ · " + basis + (basis === "X" ? "  (0 = +, 1 = −)" : "");
    const p = values(),
      n = +el("shots").value;
    el("bars").innerHTML = p
      .map((v, i) => {
        const label = i.toString(2).padStart(single ? 1 : 2, "0");
        const seen = counts ? counts[i] / n : 0;
        return (
          '<div class="bin"><code>' +
          label +
          '</code><div><div class="labels"><span>' +
          pct(v) +
          "</span><b>" +
          (counts ? counts[i] + " / " + n + " · " + pct(seen) : "—") +
          '</b></div><div class="rail"><i style="width:' +
          100 * v +
          '%"></i></div><div class="rail"><b style="width:' +
          100 * seen +
          '%"></b></div></div></div>'
        );
      })
      .join("");
    el("summary").textContent = counts
      ? (single
          ? tr("Lecturas de 0", "Zero outcomes") + " · " + counts[0]
          : tr("Bits iguales", "Matching bits") + " · " + pct((counts[0] + counts[3]) / n)) +
        "  /  " +
        n +
        " " +
        tr("mediciones", "shots")
      : tr(
          "Elegí cuántas veces querés preparar y medir el estado.",
          "Choose how many times to prepare and measure the state.",
        );
    el("tip").textContent = single
      ? tr(
          "Desde |0⟩, probá H → H. Reiniciá y probá H → S → S → H. Observá cómo la fase cambia la última lectura.",
          "From |0⟩, try H → H. Reset and try H → S → S → H. Watch how phase changes the final readout.",
        )
      : !cx
        ? tr(
            "Sin CNOT, q₁ queda en |0⟩. En Z, mirá el bit izquierdo de cada resultado.",
            "Without CNOT, q₁ stays in |0⟩. In Z, watch the left bit of each result.",
          )
        : basis === "Z"
          ? tr(
              "Subí la pérdida de fase al 100 %. En Z siguen coincidiendo. Ahora elegí X y repetí la medición.",
              "Set phase loss to 100%. Z results still match. Now select X and measure again.",
            )
          : tr(
              "En X, bajá la pérdida al 0 % y compará. Con fase intacta los bits coinciden. Al perderla por completo, cada par tiene un 25 %.",
              "In X, reduce loss to 0% and compare. With phase intact the bits agree. With complete loss each pair has a 25% chance.",
            );
  }
  function refresh() {
    counts = null;
    draw();
  }
  for (const id of ["cx", "basis", "loss", "shots"]) el(id).oninput = refresh;
  for (const id of ["theta", "phi"])
    el(id).oninput = () => {
      theta = +el("theta").value;
      phi = +el("phi").value;
      trail = [];
      refresh();
    };
  for (const b of document.querySelectorAll("[data-gate]"))
    b.onclick = () => {
      const gate = b.dataset.gate;
      [theta, phi] = quantum.apply(gate, theta, phi);
      trail = [...trail, gate].slice(-9);
      refresh();
    };
  for (const id of ["bell", "bloch"])
    el(id).onclick = () => {
      single = id === "bloch";
      history.replaceState(null, "", "#" + id);
      refresh();
    };
  el("reset").onclick = () => {
    if (single) {
      theta = phi = 0;
      trail = [];
    } else {
      el("cx").checked = true;
      el("basis").value = "Z";
      el("loss").value = 0;
    }
    el("shots").value = "1024";
    refresh();
  };
  el("download").onclick = () => {
    if (!counts) return;
    const data = {
      model: "Byte Bakers browser sample",
      experiment: single
        ? { type: "Bloch", theta, phi }
        : { type: "pair", cnot: el("cx").checked, phaseLoss: +el("loss").value / 100 },
      basis: single ? "Z" : el("basis").value,
      outcomes: single ? ["0", "1"] : ["00", "01", "10", "11"],
      shots: +el("shots").value,
      probabilities: values(),
      counts,
    };
    const link = document.createElement("a");
    link.href = URL.createObjectURL(
      new Blob([JSON.stringify(data, null, 2)], { type: "application/json" }),
    );
    link.download = "byte-bakers-browser-sample.json";
    link.click();
    setTimeout(() => URL.revokeObjectURL(link.href), 1000);
  };
  el("measure").onclick = () => {
    counts = quantum.sample(values(), +el("shots").value);
    draw();
  };
  draw();
})();
