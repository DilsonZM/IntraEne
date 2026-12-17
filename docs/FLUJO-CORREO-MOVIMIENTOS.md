# FLUJO DE CORREO DE MOVIMIENTOS (montaje / desmontaje)

Flujo INDEPENDIENTE del de cambios de estado. No se modifica el flujo
`9ca7d3c0-516c-4981-9933-033329ef22b4` ("Bombeo - Alerta cambio de estado"),
que sigue usando claves NUMERICAS en `BomAlertasEnviadas`.

## Disparador

Lista: `BomMovimientosBombas` (creada para este modulo).
Condicion: se dispara SOLO cuando la fila tiene `Resultado = Completado`.

- El campo `CorreoEstado` se escribe por la app con el valor `Reservado`
  cuando la operacion quedo verificada por relectura.
- `Resultado` lo escribe el motor al terminar (`Completado`, `Pendiente`
  o `Fallido`).

## Clave de reserva (anti-duplicados)

La app inserta la fila en `BomAlertasEnviadas` ANTES de que el flujo env?e:

- `Title`  = `MOV-{Title del movimiento}`  (p.ej. `MOV-MOV-2026...-4711`)
- `Resultado` = `Pendiente`
- `Destinatario` = `dilson.zuleta.ext@cerrejon.com`
- `Asunto` = `Movimiento de bomba | {ID} | {tipo} | sale {A} entra {B} | {enlace}`

El flujo debe comprobar que NO exista ya una fila con ese `Title` antes de
enviar. Las claves numericas del flujo de estados no colisionan con el
prefijo `MOV-`.

## Contenido del correo

Estilo corporativo de los avisos de estados:
- Asunto: `Movimiento de bomba | {ID} | {tipo} | ...`
- Cuerpo: bomba que sale, bomba que entra, posicion, tajo/linea/nivel,
  condicion tecnica, destino, motivo, observaciones, OT, fecha efectiva,
  usuario responsable y el ENLACE AL DETALLE REAL en la app.

## Enlace al detalle

`Registro-Diario.aspx?modo=estado&movimiento={ID}&bomba={codigo}`

La app abre la ficha del movimiento con los datos leidos de
`BomMovimientosBombas` (no inventados).

## Reglas que NO se deben cambiar

1. No modificar el flujo de cambios de estado.
2. No enviar si `Resultado != Completado`.
3. No enviar si ya existe una fila con el mismo `Title` en `BomAlertasEnviadas`.
4. No enviar correos de prueba a produccion: la app ya deja la reserva
   `Pendiente` y el flujo la marca `Enviado` cuando sale.

## Estado de la implantacion

- App: IMPLEMENTADO (reserva persistente, clave `MOV-`, enlace al detalle,
  ficha de movimiento en `Registro-Diario.aspx`).
- Flujo de Power Automate: PENDIENTE DE CREAR en el entorno
  `Default-c9a8e948-bf0d-4f8d-9e9d-551ac1b45a48`. La creacion requiere
  sesion de Power Platform, que no esta disponible en el entorno de trabajo.
- Hasta que el flujo exista, `CorreoEstado` queda en `Reservado`: la
  operacion esta guardada y verificada, pero el aviso no sale.
