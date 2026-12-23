# Del PC de Byte Bakers a la QPU

[English](architecture_EN.md) · [Volver al laboratorio](../README.md)

## Dos recorridos paso a paso

| Etapa | ADD AX, 1 en la CPU de Excel | Preparar y medir Φ⁺ |
|---|---|---|
| Descripción | Dos bytes 30h y 01h en memoria | Un programa de Python construye un circuito |
| Preparación | PC apunta al primer byte | El host adapta las puertas y su orden al backend |
| Ejecución | Seis pulsos de búsqueda, luego AX → TA, inmediato → TB y ALU → AX | En hardware, el controlador programa pulsos físicos sobre qubits inicializados |
| Salida | AX = 00h y CF = 1 si AX empezaba en FFh | La lectura produce dos bits por intento. El host cuenta las cadenas |
| Repetición | Para el mismo estado inicial, ADD es determinista | Cada intento prepara el estado de nuevo y muestrea un resultado |

La [unidad de control](../../src/modControlUnit.bas) actualiza PC e IR. El contador de programa del host sigue activo mientras ejecuta Python. Ese PC no recorre las amplitudes cuánticas. Un controlador de hardware puede tener sus propias instrucciones clásicas, bucles y decisiones condicionadas a mediciones.

## Dónde termina la simulación

**Ruta local.** Python → circuito lógico → transpilación para Aer → evolución numérica en CPU → muestreo → conteos. Los pulsos de la interfaz de Excel son microoperaciones didácticas. No representan el tiempo físico de una puerta cuántica.

**Ruta física.** Python → transpilación al conjunto de puertas y conectividad del dispositivo → secuenciador → pulsos calibrados → QPU → señal analógica → clasificación digital → conteos. Una CNOT lógica puede requerir varias operaciones físicas. Al cambiar de dispositivo hay que comprobar cómo se asignan qubits lógicos, qubits físicos y bits clásicos.

## Una prueba de defensa

Si una ruta física produce 01, ¿está roto el programa? Primero comprobá el circuito ideal, la asignación de bits y la base de lectura. Después contrastá errores de preparación, puerta y lectura con los datos de calibración. La regla que rechaza cualquier 01 en la ejecución ideal no debe aplicarse sin cambios a una QPU.

La [guía de transpilación de Qiskit](https://quantum.cloud.ibm.com/docs/en/guides/transpile) explica las restricciones del backend. Compará la ruta local con la [guía de Aer](https://quantum.cloud.ibm.com/docs/en/qiskit/simulate-with-qiskit-aer).
