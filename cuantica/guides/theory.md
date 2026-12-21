# De las amplitudes a la correlación

[English](theory_EN.md) · [Volver al laboratorio](../README.md)

## ¿Por qué la esfera tiene un ecuador?

Un estado puro normalizado admite la forma `cos(θ/2)|0⟩ + exp(iφ) sin(θ/2)|1⟩`. Sacamos una fase global porque multiplicar todas las amplitudes por el mismo número de módulo uno deja intacta toda probabilidad. Los ángulos fijan el vector de Bloch `(sin θ cos φ, sin θ sin φ, cos θ)`. El polo norte es |0⟩ y el sur es |1⟩. La proyección vertical determina P(0) = (1 + z)/2.

| Estado | (x, y, z) | P(0) en Z | P(+) en X |
|---|---|---|---|
| 0 | (0, 0, 1) | 1 | ½ |
| + | (1, 0, 0) | ½ | 1 |
| − | (−1, 0, 0) | ½ | 0 |
| +i | (0, 1, 0) | ½ | ½ |

En el ecuador todas las lecturas Z son equiprobables. H antes de medir permite leer X. La identidad `H·S²·H = H·Z·H = X` explica cómo dos giros de fase, invisibles al leer Z, cambian el bit de salida. Con una sola T entre las dos H, P(0) = cos²(π/8) ≈ 0,8536.

## Dos qubits, cuatro amplitudes

En la base 00, 01, 10, 11 de Qiskit, q₀ ocupa el dígito derecho. H sobre q₀ equivale a I ⊗ H. El producto tensorial distribuye cada amplitud del primer factor sobre todas las del segundo. Así, `|0⟩ ⊗ |+⟩` da (1,1,0,0)/√2. CX intercambia las posiciones 01 y 11, dejando (1,0,0,1)/√2.

Si el par fuese un producto, su matriz de coeficientes tendría filas proporcionales y determinante cero. Para Φ⁺ esa matriz es I/√2 y su determinante es ½. Esto prueba el entrelazamiento del **estado ideal calculado**.

## La trampa del histograma

Una mezcla que prepara 00 o 11 al azar da los mismos conteos en Z. En la matriz de densidad de Φ⁺ hay dos elementos adicionales, ρ₀₀,₁₁ y ρ₁₁,₀₀, ambos iguales a ½. La pérdida total de fase los anula. Tras H ⊗ H, las ramas de Φ⁺ interfieren y cancelan 01 y 10. En la mezcla se suman probabilidades y quedan cuatro resultados de ¼.

Con pérdida d, el modelo aplica Z a q₀ con probabilidad d/2. La coherencia se multiplica por 1−d. En X, P(00) = P(11) = (2−d)/4 y P(01) = P(10) = d/4. Es una comparación entre preparaciones conocidas. Ver coincidencias en una sola base no certifica entrelazamiento.

Fuentes y ejercicios adicionales en [IBM Quantum, sistemas simples](https://quantum.cloud.ibm.com/learning/en/courses/basics-of-quantum-information/single-systems/quantum-information) y [sistemas múltiples](https://quantum.cloud.ibm.com/learning/en/courses/basics-of-quantum-information/multiple-systems/quantum-information).
