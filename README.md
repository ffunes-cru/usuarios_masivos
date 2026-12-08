# Alta masiva de usuarios (Odoo 19)

Crea usuarios desde un Excel y les manda la invitación para elegir su contraseña, de a tandas.

Odoo ya importa usuarios desde un Excel, pero esa importación no invita a nadie, y la acción masiva que trae
manda el correo de *restablecer contraseña*. Este módulo crea los usuarios y manda la **invitación de alta**
estándar, la misma que recibe un usuario creado a mano desde Ajustes.

## Uso

**Ajustes › Usuarios y compañías › Alta masiva de usuarios** (solo administradores).

1. Crear un lote, elegir el tipo de usuario (interno o portal) y los grupos que va a tener la plantilla.
2. **Descargar plantilla**: un Excel con `Nombre`, `Correo`, `Equipo de ventas` (si está instalado Ventas) y
   una columna por cada grupo elegido.
3. Completarlo: una fila por usuario, con una `x` en los grupos que le tocan.
4. Cargarlo y **Analizar archivo**: muestra, fila por fila, qué se haría. No crea nada.
5. **Crear usuarios**: crea los de las filas válidas, sin mandar ningún correo en ese momento.
6. Las invitaciones salen solas, de a 30, por una tarea programada. El lote muestra cuáles están pendientes,
   enviadas o fallidas. Sin la casilla «Enviar invitación», se mandan después con el botón **Enviar invitaciones**.

En la lista de usuarios, **Acción › Enviar invitación (en tandas)** reenvía la invitación a los usuarios
elegidos que nunca entraron.

## Reglas

- El correo es también el usuario (login). Un correo que ya es de un usuario, activo o archivado, se saltea:
  no se modifica ni se le escribe.
- Un correo inválido, repetido en el archivo, sin nombre o con un equipo de ventas inexistente queda como
  error en su fila; las demás filas se cargan igual.
- Si ya hay un único contacto con ese correo y sin usuario, el usuario nuevo se enlaza a ese contacto.
- Los usuarios internos reciben el grupo de usuario interno más los marcados; los de portal, solo el de portal.
- El encabezado de una columna de grupo es el nombre completo del grupo, como lo trae la plantilla, o su ID
  externo (`modulo.group_x`). Una columna que no es un grupo conocido frena el análisis.
- `Equipo de ventas` (opcional) agrega al usuario como miembro del equipo con ese nombre. Con el módulo
  `concesionarios`, el equipo de un concesionario se llama como su empresa.
- Con el cotizador instalado, la fila que tiene marcado el grupo *Líder de Concesionario* queda como **líder** del
  equipo en vez de miembro. Un equipo tiene un solo líder: si ya tiene otro, o hay dos filas de líder para el
  mismo equipo, la fila queda como error.
- Si el equipo es de un concesionario, el contacto del usuario pasa a depender de esa empresa (salvo que ya
  dependa de otra).
- Máximo 2000 filas por lote.

## Tests

```
odoo -d <base> -i usuarios_masivos --test-enable --test-tags /usuarios_masivos --stop-after-init
```
