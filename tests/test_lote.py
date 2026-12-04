import base64
import io

import openpyxl

from odoo.exceptions import UserError
from odoo.tests import tagged

from odoo.addons.mail.tests.common import MailCommon


@tagged('post_install', '-at_install')
class TestLote(MailCommon):

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.grupo_a = cls.env['res.groups'].create({'name': 'Grupo de prueba A'})
        cls.grupo_b = cls.env['res.groups'].create({'name': 'Grupo de prueba B'})
        cls.existente = cls.env['res.users'].with_context(no_reset_password=True).create({
            'name': 'Existente', 'login': 'existente@ejemplo.test', 'email': 'existente@ejemplo.test',
        })

    def _excel(self, encabezados, filas):
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'Usuarios'
        hoja.append(encabezados)
        for fila in filas:
            hoja.append(fila)
        salida = io.BytesIO()
        libro.save(salida)
        return base64.b64encode(salida.getvalue())

    def _lote(self, filas, encabezados=None, **valores):
        encabezados = encabezados or ['Nombre', 'Correo', 'Grupo de prueba A', 'Grupo de prueba B']
        return self.env['usuarios.masivos.lote'].create({
            'name': 'Prueba', 'grupo_ids': [(6, 0, (self.grupo_a | self.grupo_b).ids)],
            'archivo': self._excel(encabezados, filas), **valores,
        })

    def test_01_analizar_no_crea_nada(self):
        lote = self._lote([
            ['Uno', 'uno@ejemplo.test', 'x', ''],
            ['Dos', 'DOS@ejemplo.test', '', 'X'],
            ['Repetido', 'uno@ejemplo.test', '', ''],
            ['Sin correo', 'no-es-un-correo', '', ''],
            ['', 'sin-nombre@ejemplo.test', '', ''],
            ['Existente', 'existente@ejemplo.test', 'x', ''],
            [None, None, None, None],
        ])
        cantidad = self.env['res.users'].with_context(active_test=False).search_count([])
        lote.action_analizar()
        self.assertEqual(lote.state, 'analizado')
        self.assertEqual(lote.linea_ids.mapped('estado'), ['nuevo', 'nuevo', 'error', 'error', 'error', 'existe'])
        self.assertEqual(lote.linea_ids[0].grupo_ids, self.grupo_a)
        self.assertEqual(lote.linea_ids[1].grupo_ids, self.grupo_b)
        self.assertEqual(lote.linea_ids[1].correo, 'dos@ejemplo.test')
        self.assertEqual((lote.total_nuevos, lote.total_existentes, lote.total_errores), (2, 1, 3))
        self.assertEqual(self.env['res.users'].with_context(active_test=False).search_count([]), cantidad)

    def test_02_crear_sin_correo_y_despues_invitar_en_tandas(self):
        lote = self._lote([
            ['Uno', 'uno@ejemplo.test', 'x', 'x'],
            ['Dos', 'dos@ejemplo.test', '', ''],
            ['Tres', 'tres@ejemplo.test', '', 'x'],
        ])
        lote.action_analizar()
        with self.mock_mail_gateway():
            lote.action_crear_usuarios()
        self.assertFalse(self._new_mails, 'Crear los usuarios no manda nada')
        self.assertEqual(lote.state, 'hecho')
        usuarios = lote.linea_ids.user_id
        self.assertEqual(len(usuarios), 3)
        uno = usuarios.filtered(lambda u: u.login == 'uno@ejemplo.test')
        self.assertTrue(uno._is_internal())
        self.assertLessEqual(self.grupo_a | self.grupo_b, uno.group_ids)
        self.assertNotIn(self.grupo_a, usuarios.filtered(lambda u: u.login == 'dos@ejemplo.test').group_ids)
        self.assertEqual(lote.inv_pendientes, 3)

        with self.mock_mail_gateway():
            self.env['usuarios.masivos.lote']._cron_enviar_invitaciones(tanda=2)
        self.assertEqual(len(self._mails), 2)
        self.assertEqual((lote.inv_enviadas, lote.inv_pendientes), (2, 1))
        with self.mock_mail_gateway():
            self.env['usuarios.masivos.lote']._cron_enviar_invitaciones(tanda=2)
        self.assertEqual([correo['email_to'] for correo in self._mails], [['tres@ejemplo.test']])
        self.assertEqual((lote.inv_enviadas, lote.inv_pendientes, lote.inv_fallidas), (3, 0, 0))
        self.assertEqual(sorted(lote.linea_ids.filtered('invitacion_fecha').mapped('correo')),
                         ['dos@ejemplo.test', 'tres@ejemplo.test', 'uno@ejemplo.test'])

    def test_03_sin_invitacion_y_envio_posterior(self):
        lote = self._lote([['Uno', 'uno@ejemplo.test', '', '']], enviar_invitacion=False)
        lote.action_analizar()
        lote.action_crear_usuarios()
        self.assertEqual(lote.linea_ids.invitacion, 'no')
        with self.mock_mail_gateway():
            self.env['usuarios.masivos.lote']._cron_enviar_invitaciones()
        self.assertFalse(self._new_mails)
        lote.action_enviar_invitaciones()
        self.assertEqual(lote.linea_ids.invitacion, 'pendiente')
        with self.mock_mail_gateway():
            self.env['usuarios.masivos.lote']._cron_enviar_invitaciones()
        self.assertEqual(lote.linea_ids.invitacion, 'enviada')
        with self.assertRaises(UserError):
            lote.action_enviar_invitaciones()

    def test_04_usa_el_contacto_que_ya_existe(self):
        contacto = self.env['res.partner'].create({'name': 'Contacto previo', 'email': 'previo@ejemplo.test'})
        lote = self._lote([['Otro nombre', 'previo@ejemplo.test', '', '']], enviar_invitacion=False)
        lote.action_analizar()
        lote.action_crear_usuarios()
        self.assertEqual(lote.linea_ids.user_id.partner_id, contacto)

    def test_05_columnas_invalidas(self):
        lote = self._lote([['Uno', 'uno@ejemplo.test', 'x']], encabezados=['Nombre', 'Correo', 'Grupo que no existe'])
        with self.assertRaises(UserError):
            lote.action_analizar()
        lote = self._lote([['Uno']], encabezados=['Nombre'])
        with self.assertRaises(UserError):
            lote.action_analizar()
        lote = self._lote([['Uno', 'uno@ejemplo.test', 'x']], encabezados=['Nombre', 'Correo', 'base.group_portal'])
        with self.assertRaises(UserError):
            lote.action_analizar()

    def test_06_grupo_por_id_externo_y_portal(self):
        lote = self._lote([['Uno', 'uno@ejemplo.test', 'si']], encabezados=['Nombre', 'Correo', 'base.group_system'])
        lote.action_analizar()
        self.assertEqual(lote.linea_ids.grupo_ids, self.env.ref('base.group_system'))
        portal = self._lote([['Cliente', 'cliente@ejemplo.test']], encabezados=['Nombre', 'Correo'], tipo='portal',
                            enviar_invitacion=False)
        portal.action_analizar()
        portal.action_crear_usuarios()
        self.assertTrue(portal.linea_ids.user_id._is_portal())

    def test_07_reenvio_desde_la_lista_de_usuarios(self):
        accion = self.env['usuarios.masivos.lote'].action_desde_usuarios(self.existente)
        lote = self.env['usuarios.masivos.lote'].browse(accion['res_id'])
        self.assertEqual(lote.linea_ids.mapped('invitacion'), ['pendiente'])
        with self.mock_mail_gateway():
            self.env['usuarios.masivos.lote']._cron_enviar_invitaciones()
        self.assertEqual([correo['email_to'] for correo in self._mails], [['existente@ejemplo.test']])
        self.assertEqual(lote.linea_ids.invitacion, 'enviada')

    def test_08_plantilla(self):
        lote = self._lote([])
        accion = lote.action_descargar_plantilla()
        self.assertIn('/plantilla/', accion['url'])
        hoja = openpyxl.load_workbook(io.BytesIO(base64.b64decode(lote.plantilla)))['Usuarios']
        encabezados = [celda.value for celda in hoja[1]]
        self.assertEqual(encabezados[:2], ['Nombre', 'Correo'])
        self.assertIn('Grupo de prueba A', encabezados)
        # la plantilla recién descargada, con una fila, se puede analizar tal cual
        lote.archivo = self._excel(encabezados, [['Uno', 'uno@ejemplo.test'] + [''] * (len(encabezados) - 2)])
        lote.action_analizar()
        self.assertEqual(lote.linea_ids.estado, 'nuevo')

    def test_09_equipo_de_ventas(self):
        if 'crm.team' not in self.env:
            self.skipTest('sales_team no está instalado')
        equipo = self.env['crm.team'].create({'name': 'Concesionario de prueba'})
        lote = self._lote(
            [['Uno', 'uno@ejemplo.test', 'concesionario de prueba'], ['Dos', 'dos@ejemplo.test', 'No existe']],
            encabezados=['Nombre', 'Correo', 'Equipo de ventas'], enviar_invitacion=False)
        lote.action_analizar()
        self.assertEqual(lote.linea_ids.mapped('estado'), ['nuevo', 'error'])
        lote.action_crear_usuarios()
        self.assertIn(lote.linea_ids[0].user_id, equipo.member_ids)
