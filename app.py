import streamlit as st
import pandas as pd
import io
import os

st.set_page_config(page_title="Bancos", page_icon="💰", layout="centered")
st.title("💰 Sistema de procesamiento de facturas")

# Zona interactiva para subir el archivo Excel
facturas_originales = st.file_uploader("Arrastra aquí el archivo de facturas", type=["xlsx"])
facturas_bancos = st.file_uploader("Arrastra aquí el archivo de bancos", type=["xlsx"])

if facturas_originales is not None and facturas_bancos is not None:
    nombre_original = facturas_originales.name 
    nombre_base, extension = os.path.splitext(nombre_original) 
    nombre_salida = f"{nombre_base}_PROCESADO{extension}" 
    
    with st.spinner("Procesando los datos de las facturas con orden de prioridad... Por favor espere."):
        try:
            # 1. Leer archivos
            columnas_factura = ["NRO_RECIBO", "NUMFAC", "MONTO", "TIPOPAGO_E", "NOMFORMA_E", "NROFORMA_E"]
            excel_factura = pd.read_excel(facturas_originales, usecols=columnas_factura, header=0)
            excel_bancos = pd.read_excel(facturas_bancos, sheet_name=None)
            
            lista_objetos_factura = []
            lista_objetos_banco = []
            
            # Definición de clases
            class datosFacturaOriginal:
                def __init__(self, nro_recibo, numfac, monto, tipopago_e, nomforma_e, nroforma_e):
                    self.NRO_RECIBO = nro_recibo
                    self.NUMFAC = numfac
                    self.MONTO = monto
                    self.TIPOPAGO_E = tipopago_e
                    self.NOMFORMA_E = nomforma_e
                    self.NROFORMA_E = nroforma_e
                    self.COINCIDE = "NO"
                    self.BANCO_DONDE_ENCONTRO = "N/A"
                    self.REFERENCIA_BANCO = "N/A"
                    self.MONTO_BANCO = "N/A"

            class datosBancoOriginal:
                def __init__(self, monto, referencia, nombre_hoja):
                    self.monto = monto
                    self.referencia = referencia
                    self.nombre_hoja = nombre_hoja
                    self.USADO = False

            # Llenar lista de facturas
            for fila in excel_factura.itertuples(index=False):
                lista_objetos_factura.append(datosFacturaOriginal(
                    fila.NRO_RECIBO, fila.NUMFAC, fila.MONTO, 
                    fila.TIPOPAGO_E, fila.NOMFORMA_E, fila.NROFORMA_E
                ))

            # Llenar lista de bancos
            for nombre_hoja, df_hoja in excel_bancos.items():            
                if len(df_hoja.columns) >= 2:
                    df_hoja = df_hoja.iloc[:, :2]
                    df_hoja.columns = ['Referencia', 'Monto']
                    
                for fila in df_hoja.itertuples(index=False):            
                    lista_objetos_banco.append(datosBancoOriginal(
                        fila.Monto, fila.Referencia, nombre_hoja
                    ))

            # Funciones auxiliares para limpieza de datos
            def limpiar_ref(ref):
                return str(ref).split('.')[0].strip()[-4:] if pd.notna(ref) and str(ref).strip() != "" else ""
            
            def limpiar_monto(monto):
                return float(monto) if pd.notna(monto) else 0.0

            
            # PASADA 1: Coincidencia Exacta (Referencia Y Monto) + Efectivo
            for obj in lista_objetos_factura:
                if obj.NOMFORMA_E == "Moneda Bs.":
                    obj.COINCIDE = "EFECTIVO"
                    obj.BANCO_DONDE_ENCONTRO = "Efectivo"
                    continue
                
                monto_f = limpiar_monto(obj.MONTO)
                ref_f = limpiar_ref(obj.NROFORMA_E)
                
                for obj_b in lista_objetos_banco:
                    if not obj_b.USADO:
                        monto_b = limpiar_monto(obj_b.monto)
                        ref_b = limpiar_ref(obj_b.referencia)
                        
                        # Deben coincidir ambos y la referencia no puede estar en blanco
                        if ref_f != "" and ref_f == ref_b and abs(monto_f - monto_b) < 0.01:
                            obj.COINCIDE = "SI (REF Y MONTO)"
                            obj.BANCO_DONDE_ENCONTRO = obj_b.nombre_hoja
                            obj.REFERENCIA_BANCO = obj_b.referencia
                            obj.MONTO_BANCO = obj_b.monto
                            obj_b.USADO = True
                            break

            # PASADA 2: Coincidencia SOLO por Monto (Para las que siguen en "NO")
            for obj in lista_objetos_factura:
                if obj.COINCIDE == "NO" and obj.NOMFORMA_E != "Moneda Bs.":
                    monto_f = limpiar_monto(obj.MONTO)
                    
                    for obj_b in lista_objetos_banco:
                        if not obj_b.USADO:
                            monto_b = limpiar_monto(obj_b.monto)
                            
                            if abs(monto_f - monto_b) < 0.01:
                                obj.COINCIDE = "SI (SOLO MONTO)"
                                obj.BANCO_DONDE_ENCONTRO = obj_b.nombre_hoja
                                obj.REFERENCIA_BANCO = obj_b.referencia
                                obj.MONTO_BANCO = obj_b.monto
                                obj_b.USADO = True
                                break

            # PASADA 3: Coincidencia SOLO por Referencia con MONTO DIFERENTE (Para las que siguen en "NO")
            for obj in lista_objetos_factura:
                if obj.COINCIDE == "NO" and obj.NOMFORMA_E != "Moneda Bs.":
                    ref_f = limpiar_ref(obj.NROFORMA_E)
                    
                    for obj_b in lista_objetos_banco:
                        if not obj_b.USADO:
                            ref_b = limpiar_ref(obj_b.referencia)
                            
                            if ref_f != "" and ref_f == ref_b:
                                obj.COINCIDE = "DIFERENCIA EN MONTO" # Se etiqueta distinto para enviarla abajo
                                obj.BANCO_DONDE_ENCONTRO = obj_b.nombre_hoja
                                obj.REFERENCIA_BANCO = obj_b.referencia
                                obj.MONTO_BANCO = obj_b.monto
                                obj_b.USADO = True
                                break

            
            facturas_ok = []
            facturas_diferencia = []
            facturas_no = []
            bancos_sobrantes = []

            # Clasificar facturas según su resultado
            for obj in lista_objetos_factura:
                fila_dict = {
                    "NRO_RECIBO": obj.NRO_RECIBO,
                    "NUMFAC": obj.NUMFAC,
                    "MONTO_FACTURA": obj.MONTO,
                    "TIPOPAGO_E": obj.TIPOPAGO_E,
                    "NOMFORMA_E": obj.NOMFORMA_E,
                    "NROFORMA_E_FACTURA": obj.NROFORMA_E,
                    "COINCIDE": obj.COINCIDE,
                    "BANCO_CONCILIADO": obj.BANCO_DONDE_ENCONTRO,
                    "REFERENCIA_BANCO": obj.REFERENCIA_BANCO,
                    "MONTO_BANCO": obj.MONTO_BANCO
                }
                
                if obj.COINCIDE in ["SI (REF Y MONTO)", "SI (SOLO MONTO)", "EFECTIVO"]:
                    facturas_ok.append(fila_dict)
                elif obj.COINCIDE == "DIFERENCIA EN MONTO":
                    facturas_diferencia.append(fila_dict)
                else: # Aquí caen las "NO"
                    facturas_no.append(fila_dict)

            # Recopilar registros de banco sin usar
            for obj_banco in lista_objetos_banco:
                if not obj_banco.USADO:
                    bancos_sobrantes.append({
                        "NRO_RECIBO": "N/A",
                        "NUMFAC": "N/A",
                        "MONTO_FACTURA": "N/A",
                        "TIPOPAGO_E": "N/A",
                        "NOMFORMA_E": "N/A",
                        "NROFORMA_E_FACTURA": "N/A",
                        "COINCIDE": "SOBRANTE BANCO",
                        "BANCO_CONCILIADO": obj_banco.nombre_hoja,
                        "REFERENCIA_BANCO": obj_banco.referencia,
                        "MONTO_BANCO": obj_banco.monto
                    })

            # Unir todo en el orden que solicitaste
            resultado_final = facturas_ok + facturas_diferencia + facturas_no + bancos_sobrantes
            df_resultado = pd.DataFrame(resultado_final)

            # 5. MOSTRAR RESULTADOS Y DESCARGA
            if not df_resultado.empty:
                st.success("¡Procesamiento completado exitosamente!")
                
                st.subheader("Vista previa de Facturas Procesadas")
                st.dataframe(df_resultado, use_container_width=True)
                
                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
                    df_resultado.to_excel(writer, index=False, sheet_name='Conciliacion')
                    
                buffer.seek(0)
                
                st.download_button(
                    label="📥 Descargar Reporte en Excel",
                    data=buffer,
                    file_name=nombre_salida,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            else:
                st.warning("El archivo se leyó pero no se generaron registros válidos.")
                
        except Exception as e:
            st.error(f"Ocurrió un error al procesar el archivo: {e}")