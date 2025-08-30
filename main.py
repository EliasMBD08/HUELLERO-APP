from dotenv import load_dotenv
load_dotenv()
from zk import ZK
from datetime import datetime, timedelta
import traceback, locale, logging, calendar, shutil, traceback, pandas as pd
from collections import defaultdict
from openpyxl.utils import get_column_letter
from constantes import *
locale.setlocale(locale.LC_TIME, 'es_ES.utf8')  


# Configurar logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class ZKTecoExtractor:
    def __init__(self, ip_address, port=4370, timeout=30):
        """
        Inicializar el extractor de marcaciones ZKTeco
        
        Args:
            ip_address (str): Dirección IP del dispositivo
            port (int): Puerto de conexión (por defecto 4370)
            timeout (int): Timeout de conexión en segundos
        """
        self.ip_address = ip_address
        self.port = port
        self.timeout = timeout
        self.zk = ZK(ip_address, port=port, timeout=timeout)
        
    def conectar(self):
        """Conectar al dispositivo ZKTeco"""
        try:
            conn = self.zk.connect()
            try:
                res = self.zk.unlock(time=10)
                print(res)
            except Exception as e:
                print(f'Error: {e}')
            logger.info(f"Conectado exitosamente al dispositivo en {self.ip_address}:{self.port}")
            return conn
        except Exception as e:
            logger.error(f"Error al conectar al dispositivo: {e}")
            return None
    
    def obtener_usuarios(self, conn):
        """Obtener lista de usuarios del dispositivo"""
        try:
            usuarios = conn.get_users()
            logger.info(f"Se encontraron {len(usuarios)} usuarios")
            return usuarios
        except Exception as e:
            logger.error(f"Error al obtener usuarios: {e}")
            return []
    
    def obtener_marcaciones(self, conn):
        """Obtener todas las marcaciones del dispositivo"""
        try:
            marcaciones = conn.get_attendance()
            logger.info(f"Se encontraron {len(marcaciones)} marcaciones")
            marcaciones.reverse()
            return marcaciones
        except Exception as e:
            logger.error(f"Error al obtener marcaciones: {e}")
            return []
    
    def procesar_datos_por_mes(self, usuarios, marcaciones):
        """Procesar y organizar los datos agrupados por mes y usuario"""
        # Crear diccionario de usuarios para mapeo rápido
        dict_usuarios = {}
        try:
            for usuario in usuarios:
                dict_usuarios[usuario.user_id] = {
                    'user_id': usuario.user_id,
                    'nombre': usuario.name,
                    'privilegio': usuario.privilege,
                    'password': usuario.password,
                    'group_id': usuario.group_id,
                    'user_id_num': usuario.uid
                }
            pass
        except Exception as e:
            print(f'Error: {e}. {traceback.format_exc()}')
            
            raise e
        
        # Agrupar marcaciones por mes y año, luego por usuario y fecha
        datos_agrupados = defaultdict(lambda: defaultdict(lambda: defaultdict(list)))
        
        for marcacion in marcaciones:
            usuario_info = dict_usuarios.get(marcacion.user_id, {})
            user_id = marcacion.user_id
            nombre_usuario = usuario_info.get('nombre', f'Usuario_{user_id}')
            
            # Extraer año-mes y fecha
            fecha = marcacion.timestamp.date()
            mes_año = fecha.strftime('%Y-%m')
            fecha_str = fecha.strftime('%d/%m/%Y')
            
            datos_agrupados[mes_año][user_id][fecha_str].append({
                'timestamp': marcacion.timestamp,
                'hora': marcacion.timestamp.strftime('%H:%M:%S'),
                'nombre_usuario': nombre_usuario
            })
        
        return datos_agrupados, dict_usuarios
    
    def calcular_horas_diarias(self, datos_agrupados, dict_usuarios):
        """Calcular entrada, salida, diferencia de horas por día y marcaciones de almuerzo."""
        resultado_final = {}

        for mes_año, usuarios in datos_agrupados.items():
            resultado_mes = []

            for user_id, fechas in usuarios.items():
                usuario_info = dict_usuarios.get(user_id, {})
                nombre_usuario = usuario_info.get('nombre', f'Usuario_{user_id}')

                for fecha_str, marcaciones in fechas.items():
                    # Ordenar marcaciones por timestamp
                    marcaciones_ordenadas = sorted(marcaciones, key=lambda x: x['timestamp'])

                    if len(marcaciones_ordenadas) == 0:
                        continue

                    # Crear lista simple de horas (string) en orden
                    marcaciones_lista = [m['hora'] for m in marcaciones_ordenadas]

                    # Primera = entrada, última = salida
                    hora_entrada = marcaciones_lista[0]
                    hora_salida = marcaciones_lista[-1]

                    # Lista "limpia" entre entrada y salida (se eliminan primera y última)
                    marcaciones_intermedias = marcaciones_lista[1:-1]

                    # Helper para parsear horas flexiblemente
                    def _parse_time(hora_str):
                        from datetime import datetime
                        for fmt in ('%H:%M:%S', '%H:%M'):
                            try:
                                return datetime.strptime(hora_str, fmt).time()
                            except ValueError:
                                continue
                        # si no concuerda, lanzar error para visibilizar problema
                        raise ValueError(f"Formato de hora no reconocido: {hora_str}")

                    # Determinar ini_almuerzo y fin_almuerzo según reglas
                    ini_almuerzo = None
                    fin_almuerzo = None

                    if len(marcaciones_intermedias) == 1:
                        ini_almuerzo = marcaciones_intermedias[0]
                        fin_almuerzo = marcaciones_intermedias[0]
                    elif len(marcaciones_intermedias) == 2:
                        ini_almuerzo = marcaciones_intermedias[0]
                        fin_almuerzo = marcaciones_intermedias[1]
                    elif len(marcaciones_intermedias) > 2:
                        # Si hay >2, escoger las 2 marcaciones cuya diferencia sea la más cercana a 1 hora (3600s)
                        from datetime import datetime, timedelta
                        today = datetime.today().date()
                        tiempos = []
                        for h in marcaciones_intermedias:
                            t = _parse_time(h)
                            tiempos.append(datetime.combine(today, t))

                        objetivo_seg = 3600
                        mejor_par = (0, 1)
                        mejor_diff = None

                        n = len(tiempos)
                        for i in range(n):
                            for j in range(i+1, n):
                                t1 = tiempos[i]
                                t2 = tiempos[j]
                                # asegurar t2 >= t1, si no, considerar que cruzó medianoche (sumar 1 día a t2)
                                if t2 < t1:
                                    t2 += timedelta(days=1)
                                diff_seg = abs((t2 - t1).total_seconds())
                                error = abs(diff_seg - objetivo_seg)
                                if (mejor_diff is None) or (error < mejor_diff):
                                    mejor_diff = error
                                    mejor_par = (i, j)

                        i, j = mejor_par
                        h1 = marcaciones_intermedias[i]
                        h2 = marcaciones_intermedias[j]
                        # asignar ini < fin
                        if _parse_time(h1) <= _parse_time(h2):
                            ini_almuerzo, fin_almuerzo = h1, h2
                        else:
                            ini_almuerzo, fin_almuerzo = h2, h1
                    # else: marcaciones_intermedias == 0 -> ini_almuerzo y fin_almuerzo quedan None

                    # Calcular diferencia entre entrada y salida (como en tu código original)
                    from datetime import datetime, timedelta
                    entrada_time = _parse_time(hora_entrada)
                    salida_time = _parse_time(hora_salida)

                    entrada_dt = datetime.combine(datetime.today(), entrada_time)
                    salida_dt = datetime.combine(datetime.today(), salida_time)

                    # Si la salida es menor que la entrada, asumimos cruce de medianoche
                    if salida_dt < entrada_dt:
                        salida_dt += timedelta(days=1)

                    diferencia = salida_dt - entrada_dt

                    # Formatear diferencia como HH:MM:SS
                    total_segundos = int(diferencia.total_seconds())
                    horas = total_segundos // 3600
                    minutos = (total_segundos % 3600) // 60
                    segundos = total_segundos % 60
                    diferencia_str = f"{horas:02d}:{minutos:02d}:{segundos:02d}"

                    resultado_mes.append({
                        'id_usuario': user_id,
                        'nombre_usuario': nombre_usuario,
                        'fecha': fecha_str,
                        'hora_entrada': hora_entrada,
                        'hora_salida': hora_salida,
                        'ini_almuerzo': ini_almuerzo,
                        'fin_almuerzo': fin_almuerzo,
                        'diferencia_horas': diferencia_str,
                        'total_marcaciones': len(marcaciones_ordenadas),
                        'marcaciones_lista': marcaciones_lista,  # todas las marcaciones del día, ordenadas
                    })

            # Ordenar por usuario y fecha
            resultado_mes.sort(key=lambda x: (x['nombre_usuario'],
                                            datetime.strptime(x['fecha'], '%d/%m/%Y')))
            resultado_final[mes_año] = resultado_mes
        return resultado_final

    def crear_excel(self, datos_procesados, nombre_archivo=None):
        nombre_archivo += '.xlsx' if nombre_archivo else 'default.xlsx'
        ruta_archivo_interno = PATH_CARPETA_FILES_INTERNO / nombre_archivo
        """Crear archivo Excel con las marcaciones agrupadas por mes y autoajustar columnas"""
        if not datos_procesados:
            logger.warning("No hay datos procesados para exportar")
            return False

        try:
            with pd.ExcelWriter(ruta_archivo_interno, engine='openpyxl') as writer:
                # Crear hoja por cada mes
                for mes_año, datos_mes in datos_procesados.items():
                    if datos_mes:
                        df = pd.DataFrame(datos_mes)
                        
                        # Formatear nombre de la hoja
                        año, mes = mes_año.split('-')
                        nombre_mes = calendar.month_name[int(mes)]
                        nombre_hoja = f"{nombre_mes}_{año}"
                        
                        # Asegurar que el nombre de la hoja no exceda 31 caracteres
                        if len(nombre_hoja) > 31:
                            nombre_hoja = f"{mes}_{año}"
                        
                        df.to_excel(writer, sheet_name=nombre_hoja, index=False)

                # Crear hoja de resumen general
                todos_los_datos = []
                for datos_mes in datos_procesados.values():
                    todos_los_datos.extend(datos_mes)
                
                if todos_los_datos:
                    df_resumen = pd.DataFrame(todos_los_datos)
                    df_resumen.to_excel(writer, sheet_name='Resumen_General', index=False)
                    
                    # Crear estadísticas por usuario
                    stats_usuario = df_resumen.groupby('nombre_usuario').agg({
                        'diferencia_horas': 'count',
                        'total_marcaciones': 'sum'
                    }).round(2)
                    stats_usuario.columns = ['Dias_Trabajados', 'Total_Marcaciones']
                    stats_usuario.to_excel(writer, sheet_name='Estadisticas_Usuario')

                # --- NUEVA SECCIÓN PARA AJUSTAR EL ANCHO DE LAS COLUMNAS ---
                workbook = writer.book
                for sheet_name in workbook.sheetnames:
                    worksheet = workbook[sheet_name]
                    for column in worksheet.columns:
                        max_length = 0
                        column_letter = get_column_letter(column[0].column)
                        for cell in column:
                            try:
                                if len(str(cell.value)) > max_length:
                                    max_length = len(str(cell.value))
                            except:
                                pass
                        adjusted_width = (max_length + 2)
                        worksheet.column_dimensions[column_letter].width = adjusted_width
                # --- FIN DE LA NUEVA SECCIÓN ---

            logger.info(f"Archivo Excel creado exitosamente: {ruta_archivo_interno}")
            print(PATH_CARPETA_DESTINO / nombre_archivo)
            archivo_copiado = shutil.copy2(ruta_archivo_interno, PATH_CARPETA_DESTINO / nombre_archivo)
            logger.info(f"Archivo Excel copiado exitosamente: {archivo_copiado}")
            return ruta_archivo_interno
            
        except Exception as e:
            logger.error(f"Error al crear archivo Excel: {e}. {traceback.format_exc()}")
            return False
    
    def crear_html(self, datos_procesados, nombre_archivo=None):
        """
        Crear archivo HTML con tabla de marcaciones por usuario con filas expandibles.
        Esta función agrupa internamente los datos por usuario antes de generar el HTML.
        """
        nombre_archivo_html = f"{nombre_archivo}.html" if nombre_archivo else 'reporte_mejorado.html'
        ruta_archivo_interno = PATH_CARPETA_FILES_INTERNO / nombre_archivo_html

        if not datos_procesados:
            logger.warning("No hay datos procesados para exportar a HTML")
            return False

        try:
            html_content = """
            <!DOCTYPE html>
            <html lang="es">
            <head>
                <meta charset="UTF-8">
                <meta name="viewport" content="width=device-width, initial-scale=1.0">
                <title>Reporte de Marcaciones Mensuales</title>
                <style>
                    body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; margin: 20px; background-color: #f4f7f6; color: #333; }
                    .container { max-width: 1300px; margin: 0 auto; background-color: white; padding: 25px; border-radius: 10px; box-shadow: 0 4px 15px rgba(0,0,0,0.1); }
                    h1 { color: #2c3e50; text-align: center; margin-bottom: 25px; }
                    h2 { color: #34495e; border-bottom: 3px solid #3498db; padding-bottom: 10px; margin-top: 40px; }
                    table { width: 100%; border-collapse: collapse; margin-bottom: 30px; }
                    th, td { padding: 12px 15px; text-align: left; border-bottom: 1px solid #e0e0e0; }
                    .tabla-principal > thead > tr > th { background-color: #3498db; color: white; font-size: 14px; text-transform: uppercase; letter-spacing: 0.5px; }
                    .fila-usuario { cursor: pointer; transition: background-color 0.3s; }
                    .fila-usuario:hover { background-color: #ecf9ff; }
                    .fila-usuario td { font-weight: bold; }
                    .icono-desplegar { font-size: 18px; width: 20px; display: inline-block; text-align: center; color: #3498db; transition: transform 0.2s; }
                    .fila-usuario.abierto .icono-desplegar { transform: rotate(45deg); }
                    .detalles-fila { display: none; }
                    .detalles-fila.mostrar { display: table-row; }
                    .detalles-fila td { padding: 0; background-color: #fdfdfd; }
                    .tabla-detalles { width: 100%; }
                    .tabla-detalles th { background-color: #7f8c8d; color: white; font-weight: normal; font-size: 13px; }
                    .tabla-detalles td { font-weight: normal; }
                    .stats { background-color: #ecf0f1; padding: 15px; border-radius: 5px; margin-bottom: 20px; border-left: 5px solid #3498db; }
                    .fecha-generacion { text-align: right; color: #7f8c8d; font-size: 12px; margin-top: 20px; }
                </style>
            </head>
            <body>
                <div class="container">
                    <h1>📊 Reporte de Marcaciones Mensuales</h1>
                    <div class="stats">
                        <strong>Dispositivo:</strong> ZKTeco (IP: """ + str(self.ip_address) + """)<br>
                        <strong>Total de meses procesados:</strong> """ + str(len(datos_procesados)) + """
                    </div>
            """

            # Iterar sobre cada mes en los datos procesados
            for mes_año, registros_del_mes in datos_procesados.items():
                if not registros_del_mes:
                    continue

                # --- Paso 1: Agrupar datos por usuario para este mes ---
                usuarios_agrupados = {}
                for registro in registros_del_mes:
                    user_id = registro['id_usuario']
                    if user_id not in usuarios_agrupados:
                        usuarios_agrupados[user_id] = {
                            'nombre_usuario': registro['nombre_usuario'],
                            'registros_diarios': [],
                            'total_horas_mes': timedelta()
                        }
                    
                    # Añadir el registro diario
                    usuarios_agrupados[user_id]['registros_diarios'].append(registro)
                    
                    # Sumar las horas. Convertimos el string 'HH:MM:SS' a timedelta
                    h, m, s = map(int, registro['diferencia_horas'].split(':'))
                    usuarios_agrupados[user_id]['total_horas_mes'] += timedelta(hours=h, minutes=m, seconds=s)

                # --- Paso 2: Generar el HTML para este mes ---
                año, mes = mes_año.split('-')
                nombre_mes = calendar.month_name[int(mes)].capitalize()
                
                html_content += f"""
                <h2>📅 {nombre_mes} {año}</h2>
                <table class="tabla-principal">
                    <thead>
                        <tr>
                            <th style="width: 40px;"></th>
                            <th>ID Usuario</th>
                            <th>Nombre Usuario</th>
                            <th>Total Horas Trabajadas</th>
                        </tr>
                    </thead>
                    <tbody>
                """
                
                # Ordenar usuarios por nombre para una vista consistente
                usuarios_ordenados = sorted(usuarios_agrupados.items(), key=lambda item: item[1]['nombre_usuario'])

                for user_id, data_usuario in usuarios_ordenados:
                    # Formatear el timedelta total a un string HH:MM:SS
                    total_seconds = int(data_usuario['total_horas_mes'].total_seconds())
                    hours = total_seconds // 3600
                    minutes = (total_seconds % 3600) // 60
                    total_horas_str = f"{hours:02d}:{minutes:02d}"

                    # Fila principal del usuario (clickeable)
                    html_content += f"""
                        <tr class="fila-usuario" onclick="toggleDetalles(this)">
                            <td><span class="icono-desplegar">+</span></td>
                            <td>{user_id}</td>
                            <td>{data_usuario['nombre_usuario']}</td>
                            <td>{total_horas_str}</td>
                        </tr>
                    """
                    
                    # Fila oculta con la tabla de detalles
                    html_content += """
                        <tr class="detalles-fila">
                            <td colspan="4">
                                <div style="padding: 10px 20px;">
                                    <table class="tabla-detalles">
                                        <thead>
                                            <tr>
                                                <th>Fecha</th>
                                                <th>Hora Entrada</th>
                                                <th>Hora Salida</th>
                                                <th>Inicio Almuerzo</th>
                                                <th>Fin Almuerzo</th>
                                                <th>Horas del Día</th>
                                                <th>N° Marcaciones</th>
                                            </tr>
                                        </thead>
                                        <tbody>
                    """
                    
                    for registro_diario in data_usuario['registros_diarios']:
                        html_content += f"""
                                        <tr>
                                            <td>{registro_diario['fecha']}</td>
                                            <td>{registro_diario['hora_entrada']}</td>
                                            <td>{registro_diario['hora_salida']}</td>
                                            <td>{registro_diario['ini_almuerzo']}</td>
                                            <td>{registro_diario['fin_almuerzo']}</td>
                                            <td>{registro_diario['diferencia_horas']}</td>
                                            <td>{registro_diario['total_marcaciones']}</td>
                                        </tr>
                        """
                    
                    html_content += """
                                        </tbody>
                                    </table>
                                </div>
                            </td>
                        </tr>
                    """

                html_content += """
                    </tbody>
                </table>
                """
            
            # Cerrar el HTML y añadir el script de JavaScript
            html_content += f"""
                    <div class="fecha-generacion">
                        Generado el: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}
                    </div>
                </div>

                <script>
                    function toggleDetalles(filaUsuario) {{
                        filaUsuario.classList.toggle('abierto');
                        const filaDetalles = filaUsuario.nextElementSibling;
                        filaDetalles.classList.toggle('mostrar');
                        const icono = filaUsuario.querySelector('.icono-desplegar');
                        icono.textContent = filaDetalles.classList.contains('mostrar') ? '' : '+';
                    }}
                </script>
            </body>
            </html>
            """
            
            # Guardar y copiar el archivo
            with open(ruta_archivo_interno, 'w', encoding='utf-8') as f:
                f.write(html_content)
            
            logger.info(f"Archivo HTML mejorado creado exitosamente: {ruta_archivo_interno}")
            archivo_copiado = shutil.copy2(ruta_archivo_interno, PATH_CARPETA_DESTINO / nombre_archivo_html)
            logger.info(f"Archivo HTML mejorado copiado exitosamente: {archivo_copiado}")
            return ruta_archivo_interno

        except Exception as e:
            logger.error(f"Error al crear el archivo HTML mejorado: {e}. {traceback.format_exc()}")
            return False

    def extraer_y_exportar(self):
        """Método principal para extraer marcaciones y exportar a Excel y HTML"""
        conn = self.conectar()
        if not conn:
            return False
        
        try:
            # Obtener datos del dispositivo
            usuarios = self.obtener_usuarios(conn)
            marcaciones = self.obtener_marcaciones(conn)
            
            if not marcaciones:
                logger.warning("No se encontraron marcaciones en el dispositivo")
                return False
            
            # Procesar datos por mes
            logger.info("Procesando datos por mes y usuario...")
            datos_agrupados, dict_usuarios = self.procesar_datos_por_mes(usuarios, marcaciones)
            
            # Calcular horas diarias
            logger.info("Calculando horas de entrada, salida y diferencias...")
            datos_procesados = self.calcular_horas_diarias(datos_agrupados, dict_usuarios)
            
            # Crear archivos de salida
            # timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            nombre_archivo = f'marcaciones_mensuales'

            PATH_CARPETA_DESTINO.mkdir(parents=True, exist_ok=True)
            PATH_CARPETA_FILES_INTERNO.mkdir(parents=True, exist_ok=True)
            
            # Crear archivo Excel
            excel_creado = self.crear_excel(datos_procesados, nombre_archivo)
            
            # Crear archivo HTML
            html_creado = self.crear_html(datos_procesados, nombre_archivo)
            
            return excel_creado and html_creado
            
        except Exception as e:
            logger.error(f"Error durante la extracción: {e}")
            return False
            
        finally:
            # Cerrar conexión
            try:
                conn.disconnect()
                logger.info("Conexión cerrada")
            except:
                pass

    def abrir_carpeta_destino(self, path: Path = PATH_CARPETA_DESTINO, crear_si_no_existe: bool = True) -> bool:
        """
        Abre la carpeta de destino en el Explorador de Windows.
        - Asume que la app se ejecuta en Windows (usa os.startfile).
        - Si crear_si_no_existe es True, crea la carpeta antes de abrirla.
        Devuelve True si se pudo abrir (o crear+abrir), False en caso de error.
        """
        try:
            if crear_si_no_existe:
                path.mkdir(parents=True, exist_ok=True)
            os.startfile(str(path.resolve()))
            logger.info(f"Carpeta destino abierta: {path.resolve()}")
            return True
        except Exception as e:
            logger.error(f"Error al abrir la carpeta destino '{path}': {e}", exc_info=True)
            return False            
                
def main():
    """Función principal"""
    # Configuración del dispositivo
    IP_HUELLERO = os.getenv("IP_HUELLERO")
    PUERTO = 4370
    
    # Crear instancia del extractor
    extractor = ZKTecoExtractor(IP_HUELLERO, PUERTO)
    
    # Extraer y exportar datos
    logger.info("Iniciando extracción de marcaciones mensuales...")
    
    if extractor.extraer_y_exportar():
        logger.info("Proceso completado exitosamente")
        print("\n✅ Las marcaciones han sido extraídas y procesadas exitosamente")
        print("📊 Se han generado los siguientes archivos:")
        print("   📋 Archivo Excel con hojas por mes")
        print("   🌐 Archivo HTML con tabla interactiva")
        print("📁 Cada registro incluye: entrada, salida y diferencia de horas por día")
        if not extractor.abrir_carpeta_destino():
            print(f"⚠️ No se pudo abrir la carpeta destino automáticamente: {PATH_CARPETA_DESTINO}")
    else:
        logger.error("El proceso falló")
        print("\n❌ Error al extraer las marcaciones. Revisa los logs para más detalles")

if __name__ == "__main__":
    main()