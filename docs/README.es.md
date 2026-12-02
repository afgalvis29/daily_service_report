# Reporte diario de apertura de facturas para la comercializadora

![Antes y después del proceso](portada.png)

> **In short (EN):** Python tool that builds the daily report a regulated services company sends to its
> joint-billing partner: which customer accounts must have their invoice "opened" (issued without the service charge)
> because of an open complaint or a recent payment agreement. It reads the two daily extracts, applies the same rules as
> the old Power Query + Excel template, adds the partner's account number from the customer registry, computes business
> days with Colombian holidays, and leaves the Excel file and the e-mail draft ready. Data and credentials are not included.

---

## Impacto

| Indicador | Resultado |
|---|---|
| Coincidencia con el proceso anterior | **100 %** en 4 reportes ya enviados, fila por fila |
| Errores encontrados en la plantilla vieja | **Festivos mal cargados** → ahora se calculan |
| Copiar y pegar | **0** |
| Trazabilidad | **Archivo diario** de lo enviado |
| Pruebas automáticas | **3** |

## Sirve para cualquier empresa

- Cualquier reporte diario a un socio comercial armado con Power Query + plantilla
- Empresas que calculan vencimientos en días hábiles con festivos
- Operaciones de facturación conjunta o tercerizada

---

## El problema

La empresa de servicio factura junto con la de energía. Cuando un usuario tiene una queja abierta o firmó un acuerdo de
pago, su factura debe salir **sin el cobro de servicio** mientras se resuelve. Cada día se le envía a la comercializadora la
lista de cuentas a "abrir".

El reporte se armaba con:

- una consulta de **Power Query** y una **plantilla** aparte,
- el **cruce con el catastro** a mano para encontrar la cuenta de la comercializadora,
- fórmulas de días hábiles con **festivos mal cargados**,
- y el **copiar, pegar** y armar el correo.

## La solución

Una sola opción del menú hace todo con las mismas reglas de la plantilla, y deja aparte un archivo de control para
quien revisa.

```mermaid
flowchart LR
    A[Plano de PQR<br/>+ plano de convenios] --> B[Reglas de apertura]
    C[Catastro] -->|cuenta conjunta| B
    B --> D[Excel del día<br/>mismas 5 hojas]
    B --> E[Control interno<br/>qué no se abrió y por qué]
    D --> F[Borrador del correo]
```

| Regla | Qué hace |
|---|---|
| Radicados | Solo los comerciales, sin los ciclos de facturación directa, del más reciente al más antiguo |
| Apertura de quejas | Actividad "Seguimiento ENTE" o estado "Trámite" → se abre, salvo las cuentas de la lista de reiterativas |
| Acuerdos de pago | Se abren mientras no pasen 30 días hábiles desde la financiación |
| Fecha límite | WORKDAY(fecha, 30, festivos de Colombia) |

## Resultados

- **Mismo resultado que el proceso anterior.** Las reglas se confirmaron con cuatro reportes ya enviados (todas las filas iguales).
- **Un error del proceso anterior quedó a la vista**: la plantilla tenía festivos mal cargados; la herramienta los calcula.
- **Cero copiar y pegar.** La persona revisa el control y da *Enviar*.
- **Archivo de lo enviado.** Cada día queda guardado el Excel tal como salió.

## Decisiones técnicas que vale la pena mirar

- **Festivos calculados, no escritos** (`modulos/fechas.py`): Pascua por algoritmo y la Ley Emiliani que mueve festivos al lunes.
- **WORKDAY y NETWORKDAYS vectorizados** con `numpy.busday_*`: misma respuesta que Excel sobre columnas completas.
- **Réplica fiel, incluso de lo raro.** Si la plantilla no restaba festivos en una regla, la herramienta tampoco, con un
  interruptor en `config.py` para corregirlo cuando el negocio lo decida.
- **Control separado del entregable.** Lo que no se abrió y por qué va a un archivo que no se envía.

## Estructura

```
├── menu.py / menu.bat       menú
├── modulos/
│   ├── planos.py            lee los dos planos del día (sueltos o en .zip)
│   ├── catastro.py          cuenta de la comercializadora desde el catastro
│   ├── fechas.py            festivos de Colombia, WORKDAY y NETWORKDAYS
│   ├── reporte.py           reglas de apertura y Excel de 5 hojas
│   └── correos.py           borrador en Outlook
├── tests/                   pruebas unitarias (pytest)
├── config_ejemplo.py        carpetas, ciclos excluidos, textos y destinatarios
└── instalar.bat
```

## Cómo usarlo

Requiere Windows con Outlook de escritorio.

1. Copia `config_ejemplo.py` como `config.py`, ajusta carpetas y correos y crea `lista_no_apertura.xlsx` (una columna de cuentas).
2. Ejecuta `instalar.bat`.
3. Cada día: deja los dos planos en `entrada`, abre `menu.bat` → 1, revisa el control y envía el borrador.

Pruebas: `python -m pytest tests`

## Lo que sigue

Programar la corrida diaria para que el borrador esté listo al iniciar la jornada.

## Sobre los datos

El repositorio no incluye datos de clientes, bases, planos, plantillas Word, rutas, correos ni credenciales de la empresa.
Los nombres de personas, empresas aliadas, sistemas internos y lugares se reemplazaron por roles o nombres genéricos
(`Regional A`, `Comercializadora`, `SISCOM`, `jefe@empresa.com`). Las cuentas y números que aparecen en el código y en las
pruebas son inventados.

---

**Andrés Felipe Galvis** · Ingeniero industrial · Analista de datos y automatización de procesos
[GitHub](https://github.com/afgalvis29)