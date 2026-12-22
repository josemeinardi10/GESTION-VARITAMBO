# PASO 52 - pruebas de administración y persistencia de códigos de barras.
import gv_core_services as services

class App:
    def __init__(self):
        self.productos = {'_meta': {'next_id': 1}, 'items': [], 'rubros': [], 'unidades': ['UNIDAD']}

app = App()
# Conserva ceros iniciales, elimina duplicados y admite varios separadores.
assert services._producto_codigos_barras_normalizar('001234, 7790001; 001234') == ['001234', '7790001']
# Simula la persistencia: la prueba se centra en la estructura del catálogo.
old_persist = services._persist_service_rule
services._persist_service_rule = lambda *a, **k: None
try:
    services.svc_producto_guardar(app, {
        'codigo_interno': 'REP-01', 'descripcion': 'Repuesto prueba',
        'codigos_barras': '0012345678901, 7791234567890'
    })
    item = app.productos['items'][0]
    assert item['codigo_barras'] == '0012345678901'
    assert item['codigos_barras'] == ['0012345678901', '7791234567890']

    # Los ceros iniciales son significativos: 001234 y 1234 no se confunden.
    services.svc_producto_guardar(app, {
        'codigo_interno': 'REP-03', 'descripcion': 'Código distinto',
        'codigos_barras': '1234'
    })
    assert len(app.productos['items']) == 2

    # Los códigos duplicados entre productos se rechazan.
    try:
        services.svc_producto_guardar(app, {
            'codigo_interno': 'REP-02', 'descripcion': 'Otro repuesto',
            'codigos_barras': '7791234567890'
        })
    except ValueError as exc:
        assert 'ya está asignado' in str(exc)
    else:
        raise AssertionError('No rechazó un código duplicado')

    # La edición desde un formulario antiguo no borra los códigos existentes.
    services.svc_producto_guardar(app, {
        'codigo_interno': 'REP-01', 'descripcion': 'Repuesto prueba actualizado'
    }, producto_id=item['id'])
    assert next(x for x in app.productos['items'] if x['id'] == item['id'])['codigos_barras'] == ['0012345678901', '7791234567890']
finally:
    services._persist_service_rule = old_persist
print('PASO 52: 4 comprobaciones OK')
