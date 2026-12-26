// Pure state on the Bloch sphere. Theta and phi are in degrees.
const quantum = (() => {
  const rad = Math.PI / 180;
  const clamp = (x) => Math.max(-1, Math.min(1, x));
  function vector(theta, phi) {
    return [
      Math.sin(theta * rad) * Math.cos(phi * rad),
      Math.sin(theta * rad) * Math.sin(phi * rad),
      Math.cos(theta * rad),
    ];
  }
  function apply(gate, theta, phi) {
    const [x, y, z] = vector(theta, phi);
    if (gate === "S" || gate === "T") return [theta, (phi + (gate === "S" ? 90 : 45)) % 360];
    const [a, b, c] = gate === "X" ? [x, -y, -z] : [z, -y, x];
    return [
      Math.acos(clamp(c)) / rad,
      Math.abs(c) > 1 - 1e-12 ? 0 : (Math.atan2(b, a) / rad + 360) % 360,
    ];
  }
  // H(q0), optional CX, then Z(q0) with probability d/2. Index is q1 q0.
  function pair(cx, basis, d) {
    if (basis === "Z") return cx ? [0.5, 0, 0, 0.5] : [0.5, 0.5, 0, 0];
    const agree = (2 - d) / 4,
      disagree = d / 4;
    return cx ? [agree, disagree, disagree, agree] : [agree, disagree, agree, disagree];
  }
  function sample(probabilities, shots, random = Math.random) {
    const counts = probabilities.map(() => 0);
    for (let i = 0; i < shots; i++) {
      let u = random();
      for (let j = 0; j < counts.length; j++) {
        u -= probabilities[j];
        if (u < 0 || j === counts.length - 1) {
          counts[j]++;
          break;
        }
      }
    }
    return counts;
  }
  return { vector, apply, pair, sample };
})();
