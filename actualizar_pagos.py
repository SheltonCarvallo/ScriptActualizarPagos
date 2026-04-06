#!C:\Users\Shelton\anaconda3\envs\DataScienceEnv\python.exe

import pandas as pd
import openpyxl

path_contabilidad = "../../../ActualizarPagos/BASE SUMMER 1.04.2026.xls"
col_cedula_contabilidad = "CI"
col_recibido_contabilidad = "Recibido"
col_saldo_contabilidad = "Saldo"
col_sponsor_contabilidad = "Sponsor"
col_status_participante = "Estatus Participante"


path_base_match = "../../../ActualizarPagos/BASE DE MATCH SUMMER 2026.xlsx"
sponsors = ['AAG', 'CHI', 'LIFETRAVELED', 'SPIRIT', 'GREENHEART', 'GEC']


def cargar_contabilidad(path: str) -> dict:
    """
    Lee el Excel de contabilidad y devuelve un dict:
      { cedula: {"sponsor": ..., "pago": ...} }
    """
    print("Cargando datos de contabilidad...")
    pagos = {}
    try:
        df = pd.read_excel(
            io=path_contabilidad, 
            sheet_name='RPTReporte', 
            usecols=[
                col_cedula_contabilidad, 
                col_recibido_contabilidad, 
                col_saldo_contabilidad,
                col_status_participante,
                col_sponsor_contabilidad
                ])
        df['CI'] = df['CI'].astype('str').str.lstrip('0').str.strip()
        
        # itertuples() returns a tuple of 3 values (index, CI, Recibido, Saldo)
        for fila in df.itertuples():
            #print(fila)
            pagos[fila[1]] = {
                "Recibido": fila[2], 
                "Saldo": fila[3],
                "Status": fila[4],
                "Sponsor": fila[5]
                }

        print("Archivo de contabilidad leído\n")
        return pagos
    except FileNotFoundError:
        print("No se encunetra la ruta del archivo de contabilidad")
    except Exception as ex:
        print(f"Existio el siguiente problema => {ex}")  


def obtener_indice_columna(ws, nombre_columna:str) -> int | None:
    """Busca el índice (1-based) de una columna por su encabezado"""
    for cell in ws[1]:
        if cell.value and str(cell.value).strip().lower() == nombre_columna.strip().lower():
            return cell.column
    return None


def actualizar_base_match(path:str, pagos_contabilidad:dict, output_path:str):
    wb = openpyxl.load_workbook(filename=path_base_match)
    resumen = {
        "actualizados": [],
        "sin_cambio":   [],
        "no_encontrado_en_hoja": [],
        "hoja_no_existe": []
    }
    print("\nActualización de pagos en base match")
    for sponsor in sponsors:
        if sponsor not in wb.sheetnames:
            resumen['hoja_no_existe'].append(f"Hoja '{sponsor}' no existe")
            continue

        ws = wb[sponsor]
        columna_CI = obtener_indice_columna(ws, 'CI')
        columna_pago = obtener_indice_columna(ws, 'Pago')

        if columna_CI is None:
            print(f"La hoja del sponsor {sponsor} no contiene la columna 'CI'")
            continue
        if columna_pago is None:
            print(f"La hoja del sponsor {sponsor} no contiene la columna 'Pago'")
            continue     
            
        contador = 0    
        for fila in ws.iter_rows(min_row=2):
           celda_cedula = fila[columna_CI - 1] # la variable fila es una tupla
           celda_pago = fila[columna_pago - 1] # la variable fila es una tupla
           cedula = str(celda_cedula.value).lstrip('0').strip()
           if celda_cedula.value and cedula in pagos_contabilidad:
                recibido = pagos_contabilidad[cedula]['Recibido'] # recibido es el último aporte recibido y guardado en el excel de contabilidad
                saldo = pagos_contabilidad[cedula]['Saldo']
                if saldo == 0:
                    celda_pago.value = "COMPLETO"
                else:
                    celda_pago.value = recibido
                    celda_pago.number_format = '_("$"* #,##0.00_)'
                contador += 1
                #print(cedula, '=>' ,recibido, saldo)
                pagos_contabilidad.pop(cedula)
        print(f"{sponsor} registros actualizados => {contador}")         

    wb.save(path_base_match)
    return pagos_contabilidad

def save_excel(registos_no_actualizados:dict):
    registers_no_updated = []
    
    for key, value in info.items():
        value['CI'] = key
        registers_no_updated.append(value)

    df = pd.DataFrame(registers_no_updated)
    df = df[['CI', 'Sponsor', 'Status', 'Recibido', 'Saldo']]

    with pd.ExcelWriter('../../../ActualizarPagos/PagosNoActualizados.xlsx') as writer:
        df.to_excel(writer)
    print(f"Se creo un excel con {len(df)} participantes a los que no se les actualizo pagos en base match")

if __name__ == "__main__":
    pagos = cargar_contabilidad(path=path_contabilidad)
    print(f"Número de registros en la hoja RPTReporte del excel de contabilidad => {len(pagos)}\n")
    # wb = openpyxl.load_workbook(filename=path_base_match)
    # ws = wb[sponsors[1]]
    # for fila in ws.iter_rows(min_row=1, max_row=2):
    #     print(fila[0].value)
    info = actualizar_base_match(path=path_base_match, pagos_contabilidad=pagos, output_path='')
    # with open('info.json', 'w') as f:
    #     json.dump(info, f)
    save_excel(info)