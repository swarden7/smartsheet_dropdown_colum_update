#!/usr/bin/env python
# coding: utf-8

# In[1]:


from dotenv import load_dotenv
import os
import time
from datetime import datetime
import schedule
import logging
import smartsheet


# In[2]:


# Cargar variables de entorno
load_dotenv('creds.env')

# Inicializar log
logging.basicConfig(filename='log.log', level=logging.INFO)
logger = logging.getLogger()

# Inicializar Cliente Smartsheet
smartsheet_token = os.getenv('SMARTSHEET_TOKEN')
smart = smartsheet.Smartsheet(smartsheet_token)
smart.errors_as_exceptions(True)

# Obtener la fecha y hora actual
current_time = datetime.now()
current_time_string = current_time.strftime("%Y-%m-%d %H:%M:%S")


# # StockBox data import

# ## Elementos necesarios

# In[3]:


#Source sheets
sbw1_sheet = smart.Sheets.get_sheet(os.getenv('SBW1_SHEET_ID')) #artículos
hr_sheet = smart.Sheets.get_sheet(os.getenv('HR_SHEET_ID')) #trabajadores

#Source columns
item_name_col = sbw1_sheet.get_column_by_title(title="ITEM NAME") #nombre de artículos
item_desc_col = sbw1_sheet.get_column_by_title(title="ITEM DESCRIPTION") #descripcion de articulo
hr_name_col = hr_sheet.get_column_by_title(title="Nombre") #nombre usuarios
hr_data_col = hr_sheet.get_column_by_title(title="HR data") #informacion usuario (area - nombre - rut)

#Target sheets
sbw2_sheet = smart.Sheets.get_sheet(os.getenv('SBW2_SHEET_ID')) #solicitudes de entrega
sbw3_sheet = smart.Sheets.get_sheet(os.getenv('SBW3_SHEET_ID')) #entregas
sbw4_sheet = smart.Sheets.get_sheet(os.getenv('SBW4_SHEET_ID')) #devoluciones
sbw5_sheet = smart.Sheets.get_sheet(os.getenv('SBW5_SHEET_ID')) #transferencias
sbw6_sheet = smart.Sheets.get_sheet(os.getenv('SBW6_SHEET_ID')) #descartes

#Target columns
sbw2_items_col = sbw2_sheet.get_column_by_title(title="Artículo(s)") #seleccion de articulos (item_description)
sbw2_users_col = sbw2_sheet.get_column_by_title(title="Usuarios") #seleccion de usuario (HR data)
sbw3_items_col = sbw3_sheet.get_column_by_title(title="Artículo(s)") #nombre de articulo (item name)
sbw3_users_col = sbw3_sheet.get_column_by_title(title="Usuarios") #seleccion de usuario (HR data)
sbw4_items_col = sbw4_sheet.get_column_by_title(title="Artículo(s)") #nombre de articulo (item name)
sbw4_users_col = sbw4_sheet.get_column_by_title(title="Nombre") #seleccion de usuario (HR data)
sbw5_items_col = sbw5_sheet.get_column_by_title(title="Artículo(s)") #nombre de articulo (item name)
sbw6_items_col = sbw6_sheet.get_column_by_title(title="Artículo(s)")  #nombre de articulo (item name)

#Criteria columns
item_status_column = sbw1_sheet.get_column_by_title(title="STATUS")
criteria_status = "ACTIVE"



# In[4]:


#Empaquetar todos los elementos para las actualizaciones
updates = [
    [sbw1_sheet, item_desc_col, sbw2_sheet, sbw2_items_col, 'MULTI_PICKLIST', item_status_column, criteria_status],
    [hr_sheet, hr_data_col, sbw2_sheet, sbw2_users_col, 'MULTI_PICKLIST'],
    [sbw1_sheet, item_name_col, sbw3_sheet, sbw3_items_col, 'MULTI_PICKLIST', item_status_column, criteria_status],
    [hr_sheet, hr_data_col, sbw3_sheet, sbw3_users_col, 'PICKLIST'],
    [sbw1_sheet, item_name_col, sbw4_sheet, sbw4_items_col, 'MULTI_PICKLIST', item_status_column, criteria_status],
    [hr_sheet, hr_data_col, sbw4_sheet, sbw4_users_col,'PICKLIST'],
    [sbw1_sheet, item_name_col, sbw5_sheet, sbw5_items_col,'MULTI_PICKLIST', item_status_column, criteria_status],
    [sbw1_sheet, item_name_col, sbw6_sheet, sbw6_items_col,'MULTI_PICKLIST', item_status_column, criteria_status]
]


# In[5]:


def get_cell_value(row, column_id):
    return next((cell.value for cell in row.cells if cell.column_id == column_id), None)
    
def update_dropdown(source_sheet, source_column, target_sheet, target_column, dropdown_type, criteria_column=None, criteria=None):
    updated_data = []
    
    try:

        if criteria_column is not None:
            # Iterar sobre todas las filas de source sheet
            for row in source_sheet.rows:
                criteria_value = get_cell_value(row, criteria_column.id)                
                if criteria_value == criteria:
                    selected_data = get_cell_value(row, source_column.id)
                    if selected_data:
                        updated_data.append(selected_data)
                    # Imprimir la lista resultante
            current_time = datetime.now()
            current_time_string = current_time.strftime("%Y-%m-%d %H:%M:%S")
            print(f"\n{current_time_string} - Actualizando Lista de '{target_column.title}' de la hoja '{target_sheet.name}' desde la columna '{source_column.title}' de '{source_sheet.name}' donde {criteria_column.title} es '{criteria}':")
            logger.info(f"{current_time_string} - Lista de '{source_column.title}' donde {criteria_column.title} es '{criteria}':")
            print(f"{current_time_string} - Total de elementos activos: {len(updated_data)}")
            logger.info(f"\n{current_time_string} - Total de elementos activos: {len(updated_data)}")
        else:
            for row in source_sheet.rows:
                data_cell = get_cell_value(row, source_column.id)
        
                # Si el valor no está vacío, agregarlo a updated_data
                if data_cell is not None and data_cell != "":
                    updated_data.append(data_cell)
            # Imprimir la lista resultante
            current_time = datetime.now()
            current_time_string = current_time.strftime("%Y-%m-%d %H:%M:%S")
            print(f"\n{current_time_string} - Actualizando Lista de '{target_column.title}' de la hoja '{target_sheet.name}' desde la columna '{source_column.title}' de '{source_sheet.name}':")
            logger.info(f"{current_time_string} - Lista de '{source_column.title}':")
            print(f"{current_time_string} - Total de elementos: {len(updated_data)}")
            logger.info(f"\n{current_time_string} - Total de elementos: {len(updated_data)}")
    
    except smartsheet.exceptions.SmartsheetException as e:
        current_time = datetime.now()
        current_time_string = current_time.strftime("%Y-%m-%d %H:%M:%S")
        print(f"{current_time_string} - Ocurrió un error en la fase de recopilación de datos: {e}")
        logger.info(f"{current_time_string} - Ocurrió un error en la fase de recopilación de datos: {e}")
    
    # Crear un diccionario con todas las propiedades de la columna actual
    column_properties = {
        'title': target_column.title,
        'type': dropdown_type,
        'index': target_column.index,
        'validation': target_column.validation,
        'width': target_column.width,
        'hidden': target_column.hidden,
        'systemColumnType': target_column.system_column_type,
        'format': target_column.format,
        'formula': target_column.formula,
        'locked': target_column.locked,
        'lockedForUser': target_column.locked_for_user,
        'tags': target_column.tags,
    }

    column_properties['options'] = updated_data
    
    # Crear el objeto de columna actualizada
    updated_column = smart.models.Column(column_properties)
    try:
        current_time = datetime.now()
        current_time_string = current_time.strftime("%Y-%m-%d %H:%M:%S")
        smart.Sheets.update_column(target_sheet.id, target_column.id, updated_column)
        print(f"{current_time_string} - Columna '{target_column.title}' actualizada exitosamente.")
        logger.info(f"{current_time_string} - Columna '{target_column.title}' actualizada exitosamente.")
    except smartsheet.exceptions.SmartsheetException as e:
        current_time = datetime.now()
        current_time_string = current_time.strftime("%Y-%m-%d %H:%M:%S")
        print(f"{current_time_string} - Error al actualizar la columna '{target_column.title}': {e}")
        logger.info(f"{current_time_string} - Error al actualizar la columna '{target_column.title}': {e}")


# In[ ]:


# Programar ejecución de las tareas de extracción de datos
def update_task():
    current_time = datetime.now()
    current_time_string = current_time.strftime("%Y-%m-%d %H:%M:%S")
    print(f"{current_time_string} - INICIANDO UPDATES...")
    for update in updates:
        if len(update) == 7:
            update_dropdown(update[0], update[1], update[2], update[3], update[4], update[5], update[6])
        else:
            update_dropdown(update[0], update[1], update[2], update[3], update[4])
    current_time = datetime.now()
    current_time_string = current_time.strftime("%Y-%m-%d %H:%M:%S")
    print(f"{current_time_string} - UPDATES FINALIZADOS...Proxima actualización en 15min ")

update_task()
# Programar ejecución de las tareas de extracción de datos
schedule.every(15).minutes.do(update_task)

# Bucle principal para ejecutar las tareas programadas
while True:
    schedule.run_pending()
    time.sleep(1)


# In[ ]:




