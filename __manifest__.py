{
    'name': 'Alta masiva de usuarios',
    'summary': 'Crea usuarios desde un Excel, con una columna por grupo, y les manda la invitación en tandas',
    'version': '19.0.1.0.0',
    'category': 'Administration',
    'license': 'LGPL-3',
    'author': 'Franco Funes',
    'depends': ['base_setup', 'auth_signup'],
    'data': [
        'security/ir.model.access.csv',
        'data/ir_cron.xml',
        'views/lote_views.xml',
    ],
    'installable': True,
    'application': False,
}
