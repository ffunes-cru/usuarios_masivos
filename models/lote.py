"""Alta masiva de usuarios desde un Excel.

Un lote es una carga: el archivo, las filas leídas y lo que pasó con cada una. Los pasos son

1. Descargar la plantilla (una columna por cada grupo elegido en el lote).
2. Analizar: lee el archivo y muestra fila por fila qué se haría. No crea nada.
3. Crear usuarios: crea los de las filas válidas, sin mandar ningún correo.
4. Las invitaciones salen después, de a tandas, por la tarea programada (``_cron_enviar_invitaciones``).

La invitación es la estándar de Odoo (``res.users._action_reset_password`` en modo alta): el mismo correo que
recibe un usuario creado a mano desde Ajustes.
"""
import base64
import io
import logging

from odoo import Command, api, fields, models
from odoo.exceptions import UserError
from odoo.tools import email_normalize

_logger = logging.getLogger(__name__)

COL_NOMBRE = 'Nombre'
COL_CORREO = 'Correo'
COL_EQUIPO = 'Equipo de ventas'
#: Encabezados que se aceptan para cada columna fija (en minúsculas).
ALIAS_NOMBRE = {'nombre', 'name', 'nombre y apellido'}
ALIAS_CORREO = {'correo', 'email', 'e-mail', 'mail', 'correo electrónico', 'correo electronico', 'login'}
ALIAS_EQUIPO = {'equipo de ventas', 'equipo', 'concesionario', 'sales team'}
#: Lo que cuenta como "tiene este grupo" en una celda.
MARCAS = {'x', 'si', 'sí', 's', '1', 'true', 'verdadero', 'yes', 'y'}
#: Grupo que hace líder de su equipo de ventas a quien lo tiene marcado (existe si está instalado el cotizador).
GRUPO_LIDER = 'cotizador.group_lider_concesionario'
MAX_FILAS = 2000
TANDA = 30


def _texto(valor):
    if valor is None:
        return ''
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    return str(valor).strip()


class UsuariosMasivosLote(models.Model):
    _name = 'usuarios.masivos.lote'
    _description = 'Alta masiva de usuarios'
    _order = 'id desc'

    name = fields.Char(string='Descripción', required=True,
                       default=lambda self: self.env._('Alta masiva %s', fields.Date.context_today(self).strftime('%d/%m/%Y')))
    state = fields.Selection([('borrador', 'Borrador'), ('analizado', 'Analizado'), ('hecho', 'Usuarios creados')],
                             string='Estado', default='borrador', required=True, readonly=True, copy=False)
    tipo = fields.Selection([('interno', 'Usuarios internos'), ('portal', 'Usuarios de portal')],
                            string='Tipo de usuario', default='interno', required=True)
    grupo_ids = fields.Many2many('res.groups', string='Grupos de la plantilla',
                                 help='La plantilla trae una columna por cada uno. En cada fila se marca con una x '
                                      'los grupos de ese usuario.')
    archivo = fields.Binary(string='Excel', attachment=True, copy=False)
    nombre_archivo = fields.Char(copy=False)
    plantilla = fields.Binary(attachment=True, copy=False)
    enviar_invitacion = fields.Boolean(string='Enviar invitación', default=True,
                                       help='Después de crear los usuarios, les manda la invitación para elegir su '
                                            'contraseña, de a tandas. Sin marcar, se pueden mandar más tarde.')
    linea_ids = fields.One2many('usuarios.masivos.linea', 'lote_id', string='Filas', copy=False)

    total_nuevos = fields.Integer(string='A crear', compute='_compute_totales')
    total_creados = fields.Integer(string='Creados', compute='_compute_totales')
    total_existentes = fields.Integer(string='Ya existían', compute='_compute_totales')
    total_errores = fields.Integer(string='Con error', compute='_compute_totales')
    inv_pendientes = fields.Integer(string='Invitaciones pendientes', compute='_compute_totales')
    inv_enviadas = fields.Integer(string='Invitaciones enviadas', compute='_compute_totales')
    inv_fallidas = fields.Integer(string='Invitaciones fallidas', compute='_compute_totales')

    @api.depends('linea_ids.estado', 'linea_ids.invitacion')
    def _compute_totales(self):
        for lote in self:
            estados = lote.linea_ids.mapped('estado')
            invitaciones = lote.linea_ids.mapped('invitacion')
            lote.total_nuevos = estados.count('nuevo')
            lote.total_creados = estados.count('creado')
            lote.total_existentes = estados.count('existe')
            lote.total_errores = estados.count('error')
            lote.inv_pendientes = invitaciones.count('pendiente')
            lote.inv_enviadas = invitaciones.count('enviada')
            lote.inv_fallidas = invitaciones.count('fallo')

    # ------------------------------------------------------------------
    # Plantilla
    # ------------------------------------------------------------------
    def _usa_equipos(self):
        """La columna de equipo de ventas existe solo si está instalado Ventas (sales_team)."""
        return self.tipo == 'interno' and 'crm.team.member' in self.env

    def action_descargar_plantilla(self):
        self.ensure_one()
        import xlsxwriter  # noqa: PLC0415

        columnas = [COL_NOMBRE, COL_CORREO]
        if self._usa_equipos():
            columnas.append(COL_EQUIPO)
        if self.tipo == 'interno':
            columnas += self.grupo_ids.mapped('full_name')

        salida = io.BytesIO()
        libro = xlsxwriter.Workbook(salida, {'in_memory': True})
        titulo = libro.add_format({'bold': True, 'bg_color': '#DDEBF7', 'border': 1})
        hoja = libro.add_worksheet('Usuarios')
        for indice, columna in enumerate(columnas):
            hoja.write(0, indice, columna, titulo)
            hoja.set_column(indice, indice, max(18, len(columna) + 2))
        hoja.freeze_panes(1, 0)
        ayuda = libro.add_worksheet('Instrucciones')
        ayuda.set_column(0, 0, 110)
        for fila, linea in enumerate(self._instrucciones()):
            ayuda.write(fila, 0, linea)
        libro.close()

        self.plantilla = base64.b64encode(salida.getvalue())
        return {
            'type': 'ir.actions.act_url',
            'url': f'/web/content/{self._name}/{self.id}/plantilla/plantilla_usuarios.xlsx?download=true',
            'target': 'self',
        }

    def _instrucciones(self):
        lineas = [
            self.env._('Una fila por usuario, en la hoja "Usuarios". No cambiar los encabezados.'),
            self.env._('Nombre y Correo son obligatorios. El correo es también el usuario para entrar.'),
        ]
        if self.tipo == 'interno':
            lineas.append(self.env._('Columnas de grupos: una x en los grupos que tiene ese usuario; vacío si no.'))
            if self._usa_equipos():
                lineas.append(self.env._('Equipo de ventas (opcional): el nombre exacto del equipo (el del '
                                         'concesionario). El usuario se agrega como miembro.'))
                if self.env.ref(GRUPO_LIDER, raise_if_not_found=False):
                    lineas.append(self.env._('Con el nivel Líder de Concesionario marcado, el usuario queda como '
                                             'líder de ese equipo, que no tiene que tener otro líder.'))
        lineas.append(self.env._('Los usuarios que ya existen se saltean: no se modifican ni se les escribe.'))
        return lineas

    # ------------------------------------------------------------------
    # Análisis del archivo
    # ------------------------------------------------------------------
    def _grupo_de_encabezado(self, encabezado, todos):
        """El grupo de una columna, por nombre (en el idioma actual o en inglés) o por ID externo."""
        buscado = encabezado.lower()

        def coincide(grupo):
            en_ingles = grupo.with_context(lang='en_US')
            return buscado in {(n or '').lower() for n in (grupo.full_name, grupo.name, en_ingles.full_name, en_ingles.name)}

        de_la_plantilla = self.grupo_ids.filtered(coincide)
        if len(de_la_plantilla) == 1:
            return de_la_plantilla
        if '.' in encabezado and ' ' not in encabezado:
            por_id = self.env.ref(encabezado, raise_if_not_found=False)
            if por_id and por_id._name == 'res.groups':
                return por_id
        candidatos = todos.filtered(coincide)
        if len(candidatos) > 1:
            raise UserError(self.env._(
                'La columna «%(columna)s» coincide con más de un grupo (%(grupos)s). Usar el nombre completo, '
                'como lo trae la plantilla.', columna=encabezado, grupos=', '.join(candidatos.mapped('full_name'))))
        return candidatos

    def _leer_archivo(self):
        """Encabezados y filas del Excel: (columnas, filas). Cada fila es (número de fila, lista de valores)."""
        if not self.archivo:
            raise UserError(self.env._('Falta cargar el Excel.'))
        import openpyxl  # noqa: PLC0415
        try:
            libro = openpyxl.load_workbook(io.BytesIO(base64.b64decode(self.archivo)), read_only=True, data_only=True)
            hoja = libro['Usuarios'] if 'Usuarios' in libro.sheetnames else libro.worksheets[0]
            filas = [[_texto(celda) for celda in fila] for fila in hoja.iter_rows(values_only=True)]
        except Exception as error:
            raise UserError(self.env._('No se pudo leer el archivo: tiene que ser un Excel (.xlsx).')) from error
        if not filas:
            raise UserError(self.env._('El archivo está vacío.'))
        datos = [(numero, fila) for numero, fila in enumerate(filas[1:], start=2) if any(fila)]
        if len(datos) > MAX_FILAS:
            raise UserError(self.env._('El archivo tiene %(filas)s filas; el máximo por lote es %(maximo)s.',
                                       filas=len(datos), maximo=MAX_FILAS))
        return filas[0], datos

    def _columnas(self, encabezados):
        """Posición de cada columna: {'nombre': i, 'correo': i, 'equipo': i o None, 'grupos': {i: grupo}}."""
        columnas = {'nombre': None, 'correo': None, 'equipo': None, 'grupos': {}}
        desconocidas = []
        todos = self.env['res.groups'].search([])
        for indice, encabezado in enumerate(encabezados):
            clave = encabezado.lower()
            if not clave:
                continue
            if clave in ALIAS_NOMBRE:
                columnas['nombre'] = indice
            elif clave in ALIAS_CORREO:
                columnas['correo'] = indice
            elif clave in ALIAS_EQUIPO:
                columnas['equipo'] = indice
            else:
                grupo = self._grupo_de_encabezado(encabezado, todos)
                if grupo:
                    columnas['grupos'][indice] = grupo
                else:
                    desconocidas.append(encabezado)
        if desconocidas:
            raise UserError(self.env._('Columnas que no son un grupo conocido: %s. Corregir el encabezado o borrar '
                                       'la columna.', ', '.join(desconocidas)))
        if columnas['nombre'] is None or columnas['correo'] is None:
            raise UserError(self.env._('Faltan las columnas «%(nombre)s» y «%(correo)s».',
                                       nombre=COL_NOMBRE, correo=COL_CORREO))
        grupos = self.env['res.groups'].union(*columnas['grupos'].values())
        if self.tipo == 'portal' and grupos:
            raise UserError(self.env._('Los usuarios de portal no llevan grupos: borrar esas columnas.'))
        no_internos = self.env.ref('base.group_portal') | self.env.ref('base.group_public')
        if ajenos := grupos.filtered(lambda grupo: (grupo | grupo.all_implied_ids) & no_internos):
            raise UserError(self.env._('Estos grupos no son de usuarios internos: %s.',
                                       ', '.join(ajenos.mapped('full_name'))))
        if columnas['equipo'] is not None and not self._usa_equipos():
            raise UserError(self.env._('La columna «%s» necesita usuarios internos y el módulo de Ventas instalado.',
                                       COL_EQUIPO))
        return columnas

    def action_analizar(self):
        self.ensure_one()
        if self.state == 'hecho':
            raise UserError(self.env._('Este lote ya creó sus usuarios. Para otra carga, crear un lote nuevo.'))
        encabezados, datos = self._leer_archivo()
        columnas = self._columnas(encabezados)

        def celda(fila, indice):
            return fila[indice] if indice is not None and indice < len(fila) else ''

        correos = [email_normalize(celda(fila, columnas['correo']), strict=False) for _numero, fila in datos]
        existentes = self._correos_con_usuario([c for c in correos if c])
        equipos = {}
        if columnas['equipo'] is not None:
            for equipo in self.env['crm.team'].search([]):
                equipos.setdefault(equipo.name.strip().lower(), []).append(equipo.id)
        grupo_lider = self.env.ref(GRUPO_LIDER, raise_if_not_found=False)

        valores, vistos, lideres = [], {}, {}
        for (numero, fila), correo in zip(datos, correos):
            nombre = celda(fila, columnas['nombre'])
            equipo = celda(fila, columnas['equipo'])
            grupos = [grupo.id for indice, grupo in columnas['grupos'].items() if celda(fila, indice).lower() in MARCAS]
            # Con el nivel de líder marcado, el usuario es el líder de su equipo y no un miembro más
            lider = bool(equipo and grupo_lider and grupo_lider.id in grupos)
            estado, mensaje = 'nuevo', False
            if not correo:
                estado, mensaje = 'error', self.env._('El correo falta o no es válido.')
            elif not nombre:
                estado, mensaje = 'error', self.env._('Falta el nombre.')
            elif correo in vistos:
                estado, mensaje = 'error', self.env._('Correo repetido: ya está en la fila %s.', vistos[correo])
            elif correo in existentes:
                estado, mensaje = 'existe', self.env._('Ya hay un usuario con ese correo: se saltea.')
            elif equipo and len(equipos.get(equipo.lower(), [])) != 1:
                estado = 'error'
                mensaje = (self.env._('Hay más de un equipo de ventas con ese nombre.') if equipos.get(equipo.lower())
                           else self.env._('No existe un equipo de ventas con ese nombre.'))
            elif lider and (problema := self._problema_de_lider(equipos[equipo.lower()][0], lideres, numero)):
                estado, mensaje = 'error', problema
            if correo:
                vistos.setdefault(correo, numero)
            valores.append({
                'lote_id': self.id, 'fila': numero, 'nombre': nombre,
                'correo': correo or celda(fila, columnas['correo']), 'equipo': equipo, 'lider': lider,
                'grupo_ids': [Command.set(grupos)], 'estado': estado, 'mensaje': mensaje,
            })
        self.linea_ids.unlink()
        self.env['usuarios.masivos.linea'].create(valores)
        self.state = 'analizado'
        return True

    def _problema_de_lider(self, equipo_id, lideres, fila):
        """Por qué la fila no puede ser líder de su equipo: un equipo tiene un solo líder.

        @param equipo_id Id del equipo de ventas de la fila.
        @param lideres dict {id de equipo: fila que ya lo lidera en este archivo}; se anota esta fila si es válida.
        @param fila Número de la fila.
        @return Texto del problema, o False si puede ser el líder.
        """
        actual = self.env['crm.team'].browse(equipo_id).user_id
        if actual:
            return self.env._('El equipo ya tiene líder (%s): quitarle el nivel de líder a esta fila o cambiar el '
                              'líder del equipo antes.', actual.name)
        if equipo_id in lideres:
            return self.env._('El equipo ya tiene un líder en la fila %s.', lideres[equipo_id])
        lideres[equipo_id] = fila
        return False

    def _correos_con_usuario(self, correos):
        """De una lista de correos normalizados, los que ya son de un usuario (activo o archivado)."""
        if not correos:
            return set()
        usuarios = self.env['res.users'].with_context(active_test=False).search(
            ['|', ('login', 'in', correos), ('partner_id.email_normalized', 'in', correos)])
        return {c for c in [*usuarios.mapped('login'), *usuarios.mapped('partner_id.email_normalized')] if c}

    # ------------------------------------------------------------------
    # Creación
    # ------------------------------------------------------------------
    def action_crear_usuarios(self):
        self.ensure_one()
        if self.state != 'analizado':
            raise UserError(self.env._('Primero hay que analizar el archivo.'))
        lineas = self.linea_ids.filtered(lambda linea: linea.estado == 'nuevo')
        if not lineas:
            raise UserError(self.env._('No hay ninguna fila para crear.'))
        for linea in lineas:
            linea._crear_usuario()
        self.state = 'hecho'
        if self.inv_pendientes:
            self._disparar_envio()
        return True

    def action_volver_a_borrador(self):
        self.ensure_one()
        if self.state == 'hecho':
            raise UserError(self.env._('Este lote ya creó sus usuarios.'))
        self.linea_ids.unlink()
        self.state = 'borrador'
        return True

    # ------------------------------------------------------------------
    # Invitaciones
    # ------------------------------------------------------------------
    def action_enviar_invitaciones(self):
        """Encola la invitación de los usuarios del lote que todavía no la tienen enviada y nunca entraron."""
        self.ensure_one()
        lineas = self.linea_ids.filtered(
            lambda linea: linea.user_id.active and linea.invitacion in ('no', 'fallo') and not linea.user_id.login_date)
        if not lineas:
            raise UserError(self.env._('No queda ningún usuario de este lote por invitar.'))
        lineas.write({'invitacion': 'pendiente', 'invitacion_error': False})
        self._disparar_envio()
        return True

    @api.model
    def action_desde_usuarios(self, usuarios):
        """Acción de la lista de usuarios: reenvía la invitación, en tandas, a los que nunca entraron."""
        if not self.env.user.has_group('base.group_system'):
            raise UserError(self.env._('Solo un administrador puede reenviar invitaciones en masa.'))
        pendientes = usuarios.filtered(lambda usuario: usuario.active and usuario.email and not usuario.login_date)
        if not pendientes:
            raise UserError(self.env._('Ninguno de los usuarios elegidos está pendiente de entrar por primera vez.'))
        lote = self.create({
            'name': self.env._('Reenvío de invitaciones %s', fields.Date.context_today(self).strftime('%d/%m/%Y')),
            'state': 'hecho',
            'linea_ids': [Command.create({
                'nombre': usuario.name, 'correo': usuario.email, 'user_id': usuario.id,
                'estado': 'reenvio', 'invitacion': 'pendiente',
            }) for usuario in pendientes],
        })
        lote._disparar_envio()
        return {'type': 'ir.actions.act_window', 'res_model': self._name, 'res_id': lote.id, 'view_mode': 'form'}

    def _disparar_envio(self):
        self.env.ref('usuarios_masivos.ir_cron_enviar_invitaciones')._trigger()

    @api.model
    def _cron_enviar_invitaciones(self, tanda=TANDA):
        """Manda hasta ``tanda`` invitaciones pendientes; si quedan más, la tarea vuelve a correr sola."""
        Linea = self.env['usuarios.masivos.linea']
        dominio = [('invitacion', '=', 'pendiente')]
        en_cron = bool(self.env.context.get('ir_cron_progress_id'))
        if en_cron:
            self.env['ir.cron']._commit_progress(remaining=Linea.search_count(dominio))
        for linea in Linea.search(dominio, order='id', limit=tanda):
            linea._enviar_invitacion()
            if en_cron and not self.env['ir.cron']._commit_progress(1):
                break


class UsuariosMasivosLinea(models.Model):
    _name = 'usuarios.masivos.linea'
    _description = 'Fila de un alta masiva de usuarios'
    _order = 'lote_id, fila, id'
    _rec_name = 'correo'

    lote_id = fields.Many2one('usuarios.masivos.lote', required=True, ondelete='cascade', index=True)
    fila = fields.Integer(string='Fila')
    nombre = fields.Char(string='Nombre')
    correo = fields.Char(string='Correo')
    equipo = fields.Char(string='Equipo de ventas')
    lider = fields.Boolean(string='Líder del equipo',
                           help='La fila tiene marcado el nivel de líder: el usuario queda como líder de su equipo.')
    grupo_ids = fields.Many2many('res.groups', string='Grupos')
    estado = fields.Selection([
        ('nuevo', 'Se crea'), ('existe', 'Ya existe'), ('error', 'Error'), ('creado', 'Creado'),
        ('reenvio', 'Reenvío'),
    ], string='Resultado', required=True, default='nuevo')
    mensaje = fields.Char(string='Detalle')
    user_id = fields.Many2one('res.users', string='Usuario', ondelete='set null')
    invitacion = fields.Selection([
        ('no', 'Sin enviar'), ('pendiente', 'Pendiente'), ('enviada', 'Enviada'), ('fallo', 'Falló'),
    ], string='Invitación', required=True, default='no', index=True)
    invitacion_fecha = fields.Datetime(string='Enviada el')
    invitacion_error = fields.Char(string='Error de envío')

    def _contacto(self):
        """El contacto que ya es esta persona: mismo correo y sin usuario. Si no hay uno solo, ninguno."""
        contactos = self.env['res.partner'].with_context(active_test=False).search(
            [('email_normalized', '=', self.correo), ('user_ids', '=', False)])
        return contactos if len(contactos) == 1 and contactos.active else self.env['res.partner']

    def _valores_usuario(self):
        lote = self.lote_id
        base = self.env.ref('base.group_user' if lote.tipo == 'interno' else 'base.group_portal')
        valores = {
            'login': self.correo,
            'group_ids': [Command.set((base | self.grupo_ids).ids)],
            'company_id': self.env.company.id,
            'company_ids': [Command.set(self.env.company.ids)],
        }
        contacto = self._contacto()
        if contacto:
            valores['partner_id'] = contacto.id
        else:
            valores.update(name=self.nombre, email=self.correo)
        return valores

    def _crear_usuario(self):
        """Crea el usuario de la fila sin mandar ningún correo. Un fallo queda anotado en la fila."""
        self.ensure_one()
        lote = self.lote_id
        if lote._correos_con_usuario([self.correo]):
            self.write({'estado': 'existe', 'mensaje': self.env._('Ya hay un usuario con ese correo: se saltea.')})
            return
        try:
            with self.env.cr.savepoint():
                usuario = self.env['res.users'].with_context(no_reset_password=True).create(self._valores_usuario())
                if self.equipo:
                    equipo = self.env['crm.team'].search([('name', '=ilike', self.equipo)])
                    if len(equipo) != 1:
                        raise UserError(self.env._('No se encontró un único equipo de ventas «%s».', self.equipo))
                    self._sumar_al_equipo(usuario, equipo)
        except Exception as error:  # noqa: BLE001 - cualquier fallo de una fila no frena las demás
            _logger.warning("Alta masiva: no se pudo crear el usuario de la fila %s del lote %s: %s",
                            self.fila, lote.id, error)
            self.write({'estado': 'error', 'mensaje': str(error)[:500]})
            return
        self.write({
            'estado': 'creado', 'mensaje': False, 'user_id': usuario.id,
            'invitacion': 'pendiente' if lote.enviar_invitacion else 'no',
        })

    def _sumar_al_equipo(self, usuario, equipo):
        """Pone al usuario en su equipo de ventas: de líder si la fila tiene ese nivel, de miembro si no.

        Si el equipo es de un concesionario (módulo `concesionarios`), el contacto del usuario pasa a depender de
        esa empresa, salvo que ya dependa de otra: así la cotización sale con el nombre y el logo del concesionario.

        @param usuario res.users recién creado.
        @param equipo crm.team de la fila.
        @throws UserError Si la fila es de líder y el equipo ya tiene otro.
        """
        if self.lider:
            if equipo.user_id:
                raise UserError(self.env._('El equipo «%(equipo)s» ya tiene líder: %(lider)s.',
                                           equipo=equipo.name, lider=equipo.user_id.name))
            equipo.user_id = usuario
        else:
            self.env['crm.team.member'].create({'crm_team_id': equipo.id, 'user_id': usuario.id})
        empresa = equipo.concesionario_id if 'concesionario_id' in equipo._fields else False
        contacto = usuario.partner_id
        if empresa and not contacto.parent_id and contacto != empresa:
            contacto.parent_id = empresa

    def _enviar_invitacion(self):
        """Manda la invitación estándar de Odoo al usuario de la fila y anota el resultado."""
        self.ensure_one()
        usuario = self.user_id
        if not usuario or not usuario.active:
            self.write({'invitacion': 'fallo', 'invitacion_error': self.env._('El usuario no existe o está archivado.')})
            return
        if usuario.login_date:
            self.write({'invitacion': 'no', 'invitacion_error': self.env._('El usuario ya entró: no hace falta invitarlo.')})
            return
        try:
            with self.env.cr.savepoint():
                usuario.with_context(create_user=True)._action_reset_password(signup_type='signup')
        except Exception as error:  # noqa: BLE001 - un envío fallido no frena la tanda
            _logger.warning("Alta masiva: falló la invitación del usuario %s: %s", usuario.id, error)
            self.write({'invitacion': 'fallo', 'invitacion_error': str(error)[:500]})
            return
        self.write({'invitacion': 'enviada', 'invitacion_fecha': fields.Datetime.now(), 'invitacion_error': False})
