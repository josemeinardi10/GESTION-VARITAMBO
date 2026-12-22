# Pruebas unitarias PASO 51 (no requiere lector fisico ni abrir Tkinter).
import gv_core_ventas_barcode as barcode

class App:
    listas = [{'nombre': 'Lista principal', 'rows': [
        {'codigo': '7791234567890', 'descripcion': 'Filtro prueba'}]}]
    productos = {'items': []}
    ventas_items = []
    def _gv_ventas_refresh(self):
        self.refreshes = getattr(self, 'refreshes', 0) + 1

def calcular(app, info):
    return {'codigo': info['codigo'], 'desc': info['descripcion'],
            'unit': 100.0, 'iva_pct': 21.0, 'lista_idx': info['list_idx']}, ''

app = App()
assert barcode._agregar_por_codigo(app, calcular, '7791234567890')[0]
assert len(app.ventas_items) == 1 and app.ventas_items[0]['qty'] == 1
assert barcode._agregar_por_codigo(app, calcular, '7791234567890')[0]
assert len(app.ventas_items) == 1 and app.ventas_items[0]['qty'] == 2
assert app.refreshes == 2
assert not barcode._agregar_por_codigo(app, calcular, '0000000000000')[0]
app.listas.append({'nombre': 'Otra lista', 'rows': [
    {'codigo': '7791234567890', 'descripcion': 'Filtro prueba'}]})
assert not barcode._agregar_por_codigo(app, calcular, '7791234567890')[0]
print('PASO 51: 5 comprobaciones OK')
