# Desempe�o Whaticket: Brenda, Rocio y Yesika

Este exportador consulta la API oficial de Whaticket desde **2026-07-01** hasta el �ltimo d�a cerrado en Lima. Produce una s�bana Excel con una fila por agente y d�a, otra por agente y mes, y, opcionalmente, el detalle de acciones atribuibles a cada usuario. No cambia la encuesta existente (`main.py`).

## Preparaci�n en Windows PowerShell

```powershell
git fetch origin
git switch feature/whaticket-agent-performance
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
Copy-Item .env.example .env
```

Edita `.env` localmente y agrega `WHATICKET_TOKEN=...`. No compartas el token ni subas `.env`. El perfil del token necesita `reports:view` y `users:view`. Para el detalle de mensajes tambi�n necesita `tickets:view`, `tickets:viewAll` y `tickets:viewPending`. Consulta los permisos con `GET /me` en la documentaci�n de Whaticket.

## Ejecutar

```powershell
.\.venv\Scripts\python.exe .\performance_export.py
```

El resultado queda en `resultados\desempeno_whaticket.xlsx`. Para sumar respuestas y notas internas a partir de mensajes:

```powershell
.\.venv\Scripts\python.exe .\performance_export.py --include-messages
```

El barrido de mensajes puede tardar bastante: Whaticket no ofrece un filtro hist�rico de tickets por participante, por lo que se recorre el listado de chats actualizados desde julio y se examina el historial de cada uno. El script no env�a mensajes ni exporta textos, nombres o tel�fonos de clientes. Un fallo en alguna consulta detiene la ejecuci�n y conserva el Excel anterior.

Tambi�n puedes indicar fechas y destino:

```powershell
.\.venv\Scripts\python.exe .\performance_export.py --start 2026-07-01 --end 2026-11-30 --include-messages --output .\resultados\corte_noviembre.xlsx
```

Si un nombre aparece duplicado o de otra forma en la cuenta, el script se detiene. Usa el ID copiado de **Equipo** en Whaticket:

```powershell
.\.venv\Scripts\python.exe .\performance_export.py --user Brenda=UUID --user Rocio=UUID --user Yesika=UUID
```

Para generar una estructura vac�a sin token:

```powershell
.\.venv\Scripts\python.exe .\performance_export.py --template --output .\resultados\plantilla_desempeno_whaticket.xlsx
```

## Hojas para gr�ficos y tablas din�micas

| Hoja | Grano | Uso |
| --- | --- | --- |
| `Agentes_dia` | Fecha � agente | Tendencias de chats y tiempos, segmentadas por agente. |
| `Agentes_mes` | Mes � agente | Resumen oficial de cada mes; se consulta de forma independiente. |
| `Mensajes` | Mensaje de agente | Auditor�a de respuestas y notas, solo con `--include-messages`. |
| `Acciones_dia` | Fecha � agente | Conteo diario de respuestas, notas y chats con actividad. |
| `Chats_acciones` | Chat � agente | Chats donde ese usuario dej� una acci�n atribuible. |
| `Cobertura` | Fuente | Fechas, vol�menes e IDs utilizados. |
| `Diccionario` | Indicador | Definiciones y l�mites de interpretaci�n. |

**Interpretaci�n:** `Conversaciones_participadas` proviene del reporte oficial y cuenta episodios en los que un usuario tom� parte. No sumes los tres agentes para estimar el total de la empresa, ni sumes d�as para reconstruir la cifra mensual: un episodio puede atravesar varios d�as y usuarios. La primera respuesta del agente es diferente de la primera respuesta de la cohorte. Los estados sin respuesta y en curso son una foto del momento de consulta.

Las acciones se atribuyen por `message.userId`, no por el propietario actual del chat. Un mensaje autom�tico o de campa�a sin usuario no se adjudica a Brenda, Rocio ni Yesika. La espera por bloque de mensajes de cliente es una medida observada en el historial; no equivale al tiempo oficial de primera respuesta ni descuenta horario no laborable. La API consultada no expone un historial completo de transferencias o resoluciones por actor, as� que esos actos no se inventan.

**Validaci�n inicial:** compara `Agentes_mes` con **Informes  Conversaciones** en Whaticket, mismo intervalo y usuario, sin otros filtros. Si la zona horaria de la cuenta no es `America/Lima`, el script se detiene para evitar cortes incorrectos.

Referencia: [documentaci�n oficial de Whaticket](https://help.whaticket.com/es/articles/api-de-whaticket-guia-completa) y [esquema OpenAPI](https://api.whaticket.com/api/v1/openapi.json).

