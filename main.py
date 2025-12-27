from nicegui import ui
from backend import process

ui.label('Calculadora de Liquidaciones').classes(
    'text-h3 font-bold mb-6 text-center'
)

rows = []
rows_container = ui.column().classes('w-full gap-4')


def add_row():
    row = {}

    with rows_container:
        with ui.row().classes('items-center w-full gap-4') as row_ui:
            row['ui'] = row_ui

            with ui.column().classes('items-center'):
                ui.label('Radicado')
                row['radicado'] = ui.input().props('outlined')

            with ui.column().classes('items-center'):
                ui.label('Capital')
                row['capital'] = ui.number(format='%.0f').props('outlined')

            with ui.column().classes('items-center'):
                ui.label('Desde')
                row['desde'] = ui.date().props('outlined')

            with ui.column().classes('items-center'):
                ui.label('Hasta')
                row['hasta'] = ui.date().props('outlined')

            ui.button(
                icon='delete',
                color='negative',
                on_click=lambda: remove_row(row)
            ).props('flat round')

    rows.append(row)


def remove_row(row):
    row['ui'].delete()
    rows.remove(row)


def fila_valida(row) -> bool:
    return all([
        row['radicado'].value,
        row['capital'].value is not None,
        row['desde'].value,
        row['hasta'].value,
    ])


def marcar_error(row, error=True):
    if error:
        row['ui'].classes(add='bg-red-1')
    else:
        row['ui'].classes(remove='bg-red-1')


def ejecutar():
    hay_error = False

    for r in rows:
        if not fila_valida(r):
            marcar_error(r, True)
            hay_error = True
        else:
            marcar_error(r, False)

    if hay_error:
        ui.notify(
            'Hay filas con campos incompletos. Por favor revisa.',
            type='negative'
        )
        return  # ⛔ No continuar

    # Si todo está bien, procesamos
    data = {'radicado': [], 'capital': [], 'desde': [], 'hasta': []}
    for r in rows:
            data['radicado'] += r['radicado'].value,
            data['capital'] += int(r['capital'].value),
            data['desde'] += r['desde'].value,
            data['hasta'] += r['hasta'].value,

    try:
        zip_buffer = process(data)

        ui.notify('Archivo generado correctamente', type='positive')

        ui.download(
            zip_buffer.getvalue(),
            filename='todas_las_liquidaciones.zip'
        )

    except Exception as e:
        ui.notify(f'Error generando el archivo: {e}', type='negative')


# ---------- UI ----------


add_row()

with ui.footer().classes('bg-grey-2'):
    with ui.row().classes('w-full justify-between items-center'):
        ui.button('Adicionar fila', icon='add', on_click=add_row)
        ui.button('Ejecutar', icon='play_arrow', color='primary', on_click=ejecutar)

ui.run()
