# Protocolo de laboratorio

[English](protocol_EN.md) · [Volver al laboratorio](../README.md)

## Pregunta e hipótesis

¿Podemos distinguir Φ⁺ de una pareja que perdió la fase? Medir en Z debería producir solo 00 y 11 en ambos casos. Medir en X debería separar las dos preparaciones. La primera parte muestrea un simulador ideal. La segunda calcula probabilidades con matrices de densidad.

## Procedimiento reproducible

Usá el entorno de Python 3.12 de la guía principal. Ejecutá desde la raíz, con el entorno activado.

~~~shell
python -B -m unittest discover -s cuantica -v
python -B cuantica/bell_qiskit.py --output-dir evidence
python -B cuantica/basis_lab.py --loss 0
python -B cuantica/basis_lab.py --loss 1
~~~

En el [script de Bell](../bell_qiskit.py), `h(0)` reparte amplitudes, `cx(0, 1)` las correlaciona y `barrier()` delimita la preparación. Cada medida escribe qᵢ en cᵢ. Se transpila para Aer y se repite el circuito 1.024 veces con semilla 131. Verificá escenario, orden de bits, versiones y semilla en el JSON antes de comparar figuras.

## Resultado de referencia

| c₁c₀ | Ideal | Esperado | Observado | Diferencia |
|---|---|---|---|---|
| 00 | ½ | 512 | 524 | +12 |
| 01 | 0 | 0 | 0 | 0 |
| 10 | 0 | 0 | 0 | 0 |
| 11 | ½ | 512 | 500 | −12 |

Bajo el modelo ideal, K, el número de 00, sigue Binomial(1024, ½). La media es 512 y la desviación típica es 16. Para 524 el contraste bilateral suma P(K ≤ 500) + P(K ≥ 524) = 0,47231. Una desviación así o mayor es habitual. El valor p no expresa la probabilidad de que el circuito sea correcto. El umbral 0,001 del validador detecta desequilibrios extremos y admite un riesgo pequeño de falsa alarma. Cualquier 01 o 10 falla directamente en este modelo ideal.

## Controles y conclusión

Al retirar CX, q₁ permanece en 0 y salen 00 y 01. La prueba negativa exige que el mismo validador rechace esa corrida. Para el par con CX, cambiar la pérdida de 0 a 1 conserva (½,0,0,½) en Z y cambia X a (¼,¼,¼,¼). En X las etiquetas 0 y 1 representan + y −. Comprobar ambas bases permite distinguir los dos modelos propuestos. Los resultados no estiman el ruido de una QPU real.

Compará el [registro original](../resultados/bell_counts.json) con el paquete descargable de [Bell lab](../../.github/workflows/quantum.yml). Cada ejecución correcta del workflow conserva las figuras, el JSON, las trazas y ambos extremos de fase durante 14 días.
