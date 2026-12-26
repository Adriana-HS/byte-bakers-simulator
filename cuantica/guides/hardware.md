# Del pulso a la lectura

[English](hardware_EN.md) · [Volver al laboratorio](../README.md)

## Cinco preguntas de diseño

Los [criterios de DiVincenzo](https://arxiv.org/abs/quant-ph/0002077) permiten comparar plataformas por su función. Para este circuito necesitamos dos qubits identificables, una preparación conocida, coherencia durante las puertas, operaciones suficientemente generales y lectura individual. La capacidad de ampliar el registro depende también de cómo seleccionamos cada qubit sin perturbar al vecino.

| Decisión | Transmon | Ion atrapado |
|---|---|---|
| Qué codifica el bit cuántico | Dos niveles de un circuito superconductor no lineal | Dos niveles internos de un ion |
| Preparación | Dilución y, si hace falta, reinicio activo | Enfriamiento del movimiento y bombeo óptico |
| Control | Microondas y acoplamiento entre circuitos | Pulsos ópticos o microondas, modos de movimiento compartidos |
| Lectura | Distinguir la respuesta de un resonador | Distinguir estados por fluorescencia |
| Dificultad de escala | Cableado, disipación, acoplos parásitos | Direccionamiento, estabilidad óptica, modos colectivos |

En el [transmon de Koch y colaboradores](https://arxiv.org/abs/cond-mat/0703002), elevar la relación entre energía Josephson y energía de carga reduce la sensibilidad a fluctuaciones de carga. Queda una separación desigual entre transiciones que permite dirigir el pulso a los dos niveles de interés. Un pulso demasiado corto puede excitar niveles ajenos al qubit. En [iones atrapados](https://www.nist.gov/programs-projects/quantum-computing-trapped-ions), enfriar el movimiento ayuda a controlar la interacción que entrelaza los iones.

## Qué enfría el refrigerador

La etapa de mezcla a 10–15 mK reduce la ocupación térmica excitada. Para un ejemplo ideal de dos niveles separados por 5 GHz, hf/k ≈ 0,24 K. A 15 mK la razón de poblaciones exp(−hf/kT) ronda 10⁻⁷. Es una estimación de equilibrio. Radiación residual y señales externas pueden aumentar la excitación real. Los cables de entrada necesitan atenuación y anclajes térmicos. La salida exige amplificación de bajo ruido. Acercar el [control a 4 K](https://research.ibm.com/publications/superconducting-qubits-principles-controlreadout-architectures-and-cryoelectronic-solutions) reduce conexiones largas y añade una carga térmica que hay que presupuestar.

## ¿Se perdió energía o fase?

Con relajación exponencial, preparar 1, esperar t y medir Z permite ajustar T₁. Para T₂ se prepara una superposición y se convierte la fase en población mediante otra rotación. Un eco atenúa parte de las fluctuaciones lentas. Hay que indicar si se informó T₂ de eco o T₂* de Ramsey.

En el [modelo de tasas independientes](https://qiskit-community.github.io/qiskit-experiments/manuals/characterization/tphi.html), 1/T₂ = 1/(2T₁) + 1/Tφ. Si T₁ = 60 μs y Tφ = 120 μs, T₂ = 60 μs. Después de 6 μs queda aproximadamente el 90,5 % de la coherencia inicial. El control de fase del laboratorio aísla un solo mecanismo y omite la relajación.

## Qué implica escalar

El [experimento de corrección de errores con código de superficie](https://www.nature.com/articles/s41586-024-08449-y) estudia cómo disminuye el error lógico al aumentar la distancia del código bajo condiciones de ruido suficientemente bajas. Eso requiere ciclos repetidos de detección y procesamiento clásico de resultados. Las 1.024 preparaciones independientes de Bell aquí no implementan corrección de errores.
