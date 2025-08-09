import streamlit as st
import pandas as pd
from datetime import datetime, date
from typing import List, Dict, Optional
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO
import os
from fpdf import FPDF

# Configuración de la página
st.set_page_config(
    page_title="Sistema de Tickets de Soporte Técnico",
    page_icon="🎫",
    layout="wide",
    initial_sidebar_state="expanded"
)

class SistemaTicketsWeb:
    """
    Versión web del sistema de tickets usando Streamlit con Excel local.
    """
    
    def __init__(self):
        """Inicializar el sistema con valores por defecto."""
        self.MAX_TICKETS = 100
        self.EXCEL_FILE = "dataset.xlsx"
        
        # CREDENCIALES DEL SISTEMA
        self.USUARIOS_VALIDOS = {
            "admin": "123456"
        }
        
        # Diccionarios para mapear códigos a descripciones (PRIORIDADES CORREGIDAS)
        self.tipos_producto = {1: "Laptop", 2: "Impresora", 3: "PC de Escritorio"}
        self.tipos_servicio = {1: "Reparación", 2: "Refacciones", 3: "Mantenimiento"}
        self.estados = {1: "PENDIENTE", 2: "EN PROCESO", 3: "COMPLETADO"}
        self.prioridades = {1: "Alta", 2: "Media", 3: "Baja"}  # 1-Reparación=Alta, 2-Refacciones=Media, 3-Mantenimiento=Baja
        self.estado_emojis = {"PENDIENTE": "⏳", "EN PROCESO": "⚙️", "COMPLETADO": "✅"}
        
        # Precios configurables (nuevo diccionario para precios editables)
        if 'precios_configurables' not in st.session_state:
            st.session_state.precios_configurables = {
                1: {1: 150.00, 2: 120.00, 3: 80.00},   # Laptop: Reparación, Refacciones, Mantenimiento
                2: {1: 80.00, 2: 70.00, 3: 50.00},     # Impresora: Reparación, Refacciones, Mantenimiento  
                3: {1: 200.00, 2: 150.00, 3: 100.00}   # PC Escritorio: Reparación, Refacciones, Mantenimiento
            }
        
        # Inicializar estado de autenticación
        if 'autenticado' not in st.session_state:
            st.session_state.autenticado = False
            st.session_state.usuario_actual = None
        
        # Inicializar estados de mensajes persistentes
        if 'mensaje_ticket_ingresado' not in st.session_state:
            st.session_state.mensaje_ticket_ingresado = None
        if 'mensaje_guardado' not in st.session_state:
            st.session_state.mensaje_guardado = None
        if 'mensaje_modificado' not in st.session_state:
            st.session_state.mensaje_modificado = None
        if 'mensaje_eliminado' not in st.session_state:
            st.session_state.mensaje_eliminado = None
        if 'mensaje_estado_actualizado' not in st.session_state:
            st.session_state.mensaje_estado_actualizado = None
        if 'mensaje_datos_cargados' not in st.session_state:
            st.session_state.mensaje_datos_cargados = None
        
        # Cargar datos del Excel solo si está autenticado
        if st.session_state.autenticado:
            self.cargar_datos_excel()

    def mostrar_login(self):
        """Muestra la pantalla de inicio de sesión con información del proyecto."""
        # Título principal centrado
        st.markdown(
            """
            <div style='text-align: center; margin-bottom: 3rem;'>
                <img src='https://i.ibb.co/VWwVw7dG/logop.png' width='150'>
                <h1 style='color: #1f77b4; margin-top: 1rem;'>🛠️ TechSupport</h1>
            </div>
            """,
            unsafe_allow_html=True
        )
        
        # Dividir en dos columnas principales
        col1, col2 = st.columns(2)
        
        # COLUMNA DERECHA: Información del proyecto
        with col2:
            st.markdown("""
            <div style="
                border: 2px solid #5DADE2;
                background-color: #D6EAF8;
                padding: 15px;
                border-radius: 10px;
                color: #154360;
                font-size: 16px;
                font-family: 'Segoe UI', sans-serif;
            ">
                <h3 style="text-align: center; margin-top: 0;">📋 Introducción</h3>
                <p style="text-align: justify;">
                Este producto fue elaborado a partir de los conocimientos adquiridos en el curso de <strong>Algoritmos</strong>. 
                Consiste en un sistema para gestionar de manera eficiente el control de solicitudes de soporte técnico, como 
                servicios de reparación y mantenimiento de computadoras. El sistema permite el ingreso repetido de tickets, 
                su organización por prioridad o fecha, y la búsqueda rápida por código de solicitud o nombre del cliente.
                Además, se contemplan las fechas de recepción y entrega del producto, facilitando el seguimiento del proceso.
                Para optimizar el rendimiento, se implementarán algoritmos de ordenación y búsqueda que aseguren una experiencia 
                ágil y precisa para el usuario.
                <br><br>
                El proyecto fue elaborado por: Garcia Mantilla, Valverde Maldonado, Miranda Vega, Liñan Briones y Carranza Albujar.
                </p>
            </div>
            """, unsafe_allow_html=True)

        # COLUMNA IZQUIERDA: Formulario de login
        with col1:
            st.markdown("### 🔐 Iniciar Sesión")
            st.markdown("Ingrese sus credenciales para acceder al sistema")
            
            with st.form("formulario_login"):
                usuario = st.text_input(
                    "Usuario:",
                    placeholder="Ingrese su nombre de usuario"
                )
                
                contraseña = st.text_input(
                    "Contraseña:",
                    type="password",
                    placeholder="Ingrese su contraseña"
                )
                
                submit_button = st.form_submit_button(
                    "Ingresar al Sistema",
                    type="primary",
                    use_container_width=True
                )
                
                if submit_button:
                    if self.validar_credenciales(usuario, contraseña):
                        st.session_state.autenticado = True
                        st.session_state.usuario_actual = usuario
                        st.success(f"¡Bienvenido {usuario}!")
                        st.rerun()
                    else:
                        st.error("Usuario o contraseña incorrectos")
        
        # Footer centrado
        st.markdown("---")
        st.markdown(
            """
            <div style='text-align: center; margin-top: 2rem; color: #6c757d;'>
                <p><small>Desarrollado con Python & Streamlit | Curso de Algoritmos</small></p>
            </div>
            """,
            unsafe_allow_html=True
        )

    def validar_credenciales(self, usuario: str, contraseña: str) -> bool:
        """Valida las credenciales del usuario."""
        if not usuario or not contraseña:
            return False
        
        return (usuario.lower() in [u.lower() for u in self.USUARIOS_VALIDOS.keys()] and 
                self.USUARIOS_VALIDOS.get(usuario.lower()) == contraseña)

    def mostrar_header_autenticado(self):
        """Muestra el header cuando el usuario está autenticado."""
        col1, col2, col3 = st.columns([2, 2, 1])
        
        with col1:
            st.markdown("### 🛠️ Sistema de Tickets - TechSupport")
        
        with col2:
            st.markdown(f"**👤 Usuario:** {st.session_state.usuario_actual}")
        
        with col3:
            if st.button("🚪 Cerrar Sesión", type="secondary"):
                st.session_state.autenticado = False
                st.session_state.usuario_actual = None
                st.success("Sesión cerrada correctamente")
                st.rerun()
        
        st.markdown("---")

    def cargar_datos_excel(self):
        """Carga los datos desde el archivo Excel local."""
        try:
            if os.path.exists(self.EXCEL_FILE):
                df = pd.read_excel(self.EXCEL_FILE, sheet_name='Tickets')
                tickets_cargados = []
                
                for _, row in df.iterrows():
                    # Mapear valores de vuelta a códigos
                    tipo_producto = next(k for k, v in self.tipos_producto.items() if v == row['Producto'])
                    tipo_servicio = next(k for k, v in self.tipos_servicio.items() if v == row['Servicio'])
                    estado = next(k for k, v in self.estados.items() if v == row['Estado'])
                    
                    ticket = {
                        'codigo': row['Código'],
                        'cliente': row['Cliente'],
                        'tipo_producto': tipo_producto,
                        'tipo_servicio': tipo_servicio,
                        'precio': row['Precio'],
                        'fecha_recepcion': str(row['Fecha Recepción']).split()[0],
                        'fecha_entrega': str(row['Fecha Entrega']).split()[0],
                        'estado': estado
                    }
                    tickets_cargados.append(ticket)
                
                # Actualizar session state
                st.session_state.tickets = tickets_cargados
                st.session_state.total_tickets = len(tickets_cargados)
                
                # Obtener el último número de ticket para continuar la secuencia
                if tickets_cargados:
                    max_num = max([int(t['codigo'][2:]) for t in tickets_cargados])
                    st.session_state.total_tickets = max_num
                    
            else:
                # Si no existe el archivo, crear estructura vacía
                st.session_state.tickets = []
                st.session_state.total_tickets = 0
                self.crear_excel_vacio()
                
        except Exception as e:
            st.error(f"Error al cargar datos del Excel: {str(e)}")
            st.session_state.tickets = []
            st.session_state.total_tickets = 0

    def cargar_archivo_externo(self, archivo_excel):
        """Carga y fusiona datos desde un archivo Excel externo."""
        try:
            # Leer el archivo subido
            df_externo = pd.read_excel(archivo_excel, sheet_name='Tickets')
            tickets_nuevos = []
            codigos_existentes = {t['codigo'] for t in st.session_state.tickets}
            
            for _, row in df_externo.iterrows():
                # Verificar si el código ya existe
                if row['Código'] not in codigos_existentes:
                    # Mapear valores de vuelta a códigos
                    tipo_producto = next((k for k, v in self.tipos_producto.items() if v == row['Producto']), 1)
                    tipo_servicio = next((k for k, v in self.tipos_servicio.items() if v == row['Servicio']), 1)
                    estado = next((k for k, v in self.estados.items() if v == row['Estado']), 1)
                    
                    ticket = {
                        'codigo': row['Código'],
                        'cliente': row['Cliente'],
                        'tipo_producto': tipo_producto,
                        'tipo_servicio': tipo_servicio,
                        'precio': row['Precio'],
                        'fecha_recepcion': str(row['Fecha Recepción']).split()[0],
                        'fecha_entrega': str(row['Fecha Entrega']).split()[0],
                        'estado': estado
                    }
                    tickets_nuevos.append(ticket)
            
            if tickets_nuevos:
                # Agregar tickets nuevos
                st.session_state.tickets.extend(tickets_nuevos)
                
                # Actualizar el contador de tickets
                if st.session_state.tickets:
                    max_num = max([int(t['codigo'][2:]) for t in st.session_state.tickets])
                    st.session_state.total_tickets = max_num
                
                # Guardar automáticamente
                self.guardar_datos_excel()
                st.session_state.mensaje_datos_cargados = f"✅ Se cargaron {len(tickets_nuevos)} tickets nuevos exitosamente"
                return len(tickets_nuevos)
            else:
                st.session_state.mensaje_datos_cargados = "⚠️ No se encontraron tickets nuevos para cargar"
                return 0
                
        except Exception as e:
            st.session_state.mensaje_datos_cargados = f"❌ Error al cargar archivo: {str(e)}"
            return -1

    def crear_excel_vacio(self):
        """Crea un archivo Excel vacío con la estructura correcta."""
        try:
            # Crear DataFrame vacío con las columnas necesarias
            df_tickets = pd.DataFrame(columns=[
                'Código', 'Cliente', 'Producto', 'Servicio', 'Prioridad', 
                'Precio', 'Fecha Recepción', 'Fecha Entrega', 'Estado'
            ])
            
            # Crear hoja de estadísticas vacía
            df_stats = pd.DataFrame({
                'Métrica': ['Total Tickets', 'Pendientes', 'En Proceso', 'Completados', 'Ingresos Totales'],
                'Valor': [0, 0, 0, 0, "S/ 0.00"]
            })
            
            with pd.ExcelWriter(self.EXCEL_FILE, engine='openpyxl') as writer:
                df_tickets.to_excel(writer, sheet_name='Tickets', index=False)
                df_stats.to_excel(writer, sheet_name='Estadísticas', index=False)
                
        except Exception as e:
            st.error(f"Error al crear archivo Excel: {str(e)}")

    def guardar_datos_excel(self):
        """Guarda los datos actuales en el archivo Excel local."""
        try:
            if not st.session_state.tickets:
                return
            
            # Convertir tickets a DataFrame
            data = []
            for ticket in st.session_state.tickets:
                data.append({
                    'Código': ticket['codigo'],
                    'Cliente': ticket['cliente'],
                    'Producto': self.tipos_producto[ticket['tipo_producto']],
                    'Servicio': self.tipos_servicio[ticket['tipo_servicio']],
                    'Prioridad': self.prioridades[ticket['tipo_servicio']],
                    'Precio': ticket['precio'],
                    'Fecha Recepción': ticket['fecha_recepcion'],
                    'Fecha Entrega': ticket['fecha_entrega'],
                    'Estado': self.estados[ticket['estado']]
                })
            
            df = pd.DataFrame(data)
            
            # Crear archivo Excel
            with pd.ExcelWriter(self.EXCEL_FILE, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name='Tickets', index=False)
                
                # Hoja de estadísticas
                stats_data = {
                    'Métrica': ['Total Tickets', 'Pendientes', 'En Proceso', 'Completados', 'Ingresos Totales'],
                    'Valor': [
                        len(st.session_state.tickets),
                        sum(1 for t in st.session_state.tickets if t['estado'] == 1),
                        sum(1 for t in st.session_state.tickets if t['estado'] == 2),
                        sum(1 for t in st.session_state.tickets if t['estado'] == 3),
                        f"S/ {sum(t['precio'] for t in st.session_state.tickets if t['estado'] == 3):.2f}"
                    ]
                }
                pd.DataFrame(stats_data).to_excel(writer, sheet_name='Estadísticas', index=False)
                
        except Exception as e:
            st.error(f"Error al guardar datos en Excel: {str(e)}")

    def generar_codigo_unico(self) -> str:
        """Genera un código único incrementando el contador."""
        st.session_state.total_tickets += 1
        return f"TK{st.session_state.total_tickets:03d}"

    def calcular_precio(self, tipo_producto: int, tipo_servicio: int) -> float:
        """Calcula el precio del servicio según el tipo de producto y servicio."""
        return st.session_state.precios_configurables.get(tipo_producto, {}).get(tipo_servicio, 0.0)

    def generar_boleta_pdf(self, ticket: Dict) -> BytesIO:
        """Genera una boleta en PDF usando FPDF."""
        try:
            pdf = FPDF()
            pdf.add_page()
            pdf.set_font("Arial", size=16)
            
            # Encabezado
            pdf.cell(200, 10, txt="TECHSUPPORT - BOLETA DE SERVICIO", ln=True, align='C')
            pdf.ln(10)
            
            # Información del ticket
            pdf.set_font("Arial", size=12)
            pdf.cell(0, 10, f"Código: {ticket['codigo']}", ln=True)
            pdf.cell(0, 10, f"Cliente: {ticket['cliente']}", ln=True)
            pdf.cell(0, 10, f"Producto: {self.tipos_producto[ticket['tipo_producto']]}", ln=True)
            pdf.cell(0, 10, f"Servicio: {self.tipos_servicio[ticket['tipo_servicio']]}", ln=True)
            pdf.cell(0, 10, f"Prioridad: {self.prioridades[ticket['tipo_servicio']]}", ln=True)
            pdf.cell(0, 10, f"Fecha Recepción: {ticket['fecha_recepcion']}", ln=True)
            pdf.cell(0, 10, f"Fecha Entrega: {ticket['fecha_entrega']}", ln=True)
            pdf.cell(0, 10, f"Estado: {self.estados[ticket['estado']]}", ln=True)
            pdf.ln(10)
            
            # Precio
            pdf.set_font("Arial", "B", 14)
            pdf.cell(0, 10, f"PRECIO: S/ {ticket['precio']:.2f}", ln=True)
            
            # Pie de página
            pdf.ln(20)
            pdf.set_font("Arial", size=10)
            pdf.cell(0, 10, f"Generado el: {datetime.now().strftime('%d/%m/%Y %H:%M')}", ln=True, align='C')
            
            # Guardar en BytesIO
            output = BytesIO()
            output.write(pdf.output(dest='S').encode('latin-1'))
            output.seek(0)
            return output
            
        except Exception as e:
            st.error(f"Error al generar PDF: {str(e)}")
            return None

    def crear_excel_descargable(self) -> BytesIO:
        """Crea un archivo Excel descargable con todos los tickets."""
        if not st.session_state.tickets:
            return None
        
        # Convertir tickets a DataFrame
        data = []
        for ticket in st.session_state.tickets:
            data.append({
                'Código': ticket['codigo'],
                'Cliente': ticket['cliente'],
                'Producto': self.tipos_producto[ticket['tipo_producto']],
                'Servicio': self.tipos_servicio[ticket['tipo_servicio']],
                'Prioridad': self.prioridades[ticket['tipo_servicio']],
                'Precio': ticket['precio'],
                'Fecha Recepción': ticket['fecha_recepcion'],
                'Fecha Entrega': ticket['fecha_entrega'],
                'Estado': self.estados[ticket['estado']]
            })
        
        df = pd.DataFrame(data)
        
        # Crear archivo Excel en memoria
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Tickets', index=False)
            
            # Hoja de estadísticas
            stats_data = {
                'Métrica': ['Total Tickets', 'Pendientes', 'En Proceso', 'Completados', 'Ingresos Totales'],
                'Valor': [
                    len(st.session_state.tickets),
                    sum(1 for t in st.session_state.tickets if t['estado'] == 1),
                    sum(1 for t in st.session_state.tickets if t['estado'] == 2),
                    sum(1 for t in st.session_state.tickets if t['estado'] == 3),
                    f"S/ {sum(t['precio'] for t in st.session_state.tickets if t['estado'] == 3):.2f}"
                ]
            }
            pd.DataFrame(stats_data).to_excel(writer, sheet_name='Estadísticas', index=False)
        
        output.seek(0)
        return output
    

    # ALGORITMOS DE ORDENAMIENTO Y BÚSQUEDA
    def ordenar_por_prioridad_burbuja(self, tickets_list: List[Dict]) -> List[Dict]:
        """Algoritmo de ordenamiento burbuja por prioridad."""
        tickets_copy = tickets_list.copy()
        n = len(tickets_copy)
        
        for i in range(n):
            for j in range(0, n - i - 1):
                if tickets_copy[j]['tipo_servicio'] > tickets_copy[j + 1]['tipo_servicio']:
                    tickets_copy[j], tickets_copy[j + 1] = tickets_copy[j + 1], tickets_copy[j]
        return tickets_copy

    def ordenar_por_fecha_seleccion(self, tickets_list: List[Dict]) -> List[Dict]:
        """Algoritmo de ordenamiento por selección por fecha."""
        tickets_copy = tickets_list.copy()
        n = len(tickets_copy)
        
        for i in range(n):
            indice_minimo = i
            for j in range(i + 1, n):
                if tickets_copy[j]['fecha_recepcion'] < tickets_copy[indice_minimo]['fecha_recepcion']:
                    indice_minimo = j
            if indice_minimo != i:
                tickets_copy[i], tickets_copy[indice_minimo] = tickets_copy[indice_minimo], tickets_copy[i]
        return tickets_copy

    def buscar_por_codigo_lineal(self, codigo_buscar: str) -> Optional[Dict]:
        """Búsqueda lineal por código."""
        for ticket in st.session_state.tickets:
            if ticket['codigo'].upper() == codigo_buscar.upper():
                return ticket
        return None

    def buscar_por_cliente_secuencial(self, cliente_buscar: str) -> List[Dict]:
        """Búsqueda secuencial por cliente."""
        tickets_encontrados = []
        for ticket in st.session_state.tickets:
            if cliente_buscar.upper() in ticket['cliente'].upper():
                tickets_encontrados.append(ticket)
        return tickets_encontrados

    def eliminar_ticket_por_codigo(self, codigo_eliminar: str) -> bool:
        """Elimina un ticket usando algoritmo de búsqueda lineal y eliminación por índice."""
        # Búsqueda lineal para encontrar el índice del ticket
        indice_encontrado = -1
        for i, ticket in enumerate(st.session_state.tickets):
            if ticket['codigo'].upper() == codigo_eliminar.upper():
                indice_encontrado = i
                break
        
        # Si se encontró el ticket, eliminarlo usando algoritmo de eliminación por índice
        if indice_encontrado != -1:
            # Algoritmo de eliminación por desplazamiento (shift left)
            for i in range(indice_encontrado, len(st.session_state.tickets) - 1):
                st.session_state.tickets[i] = st.session_state.tickets[i + 1]
            
            # Reducir el tamaño de la lista
            st.session_state.tickets.pop()
            return True
        
        return False

    # PÁGINAS DEL SISTEMA
    def mostrar_dashboard(self):
        """Muestra el dashboard principal con estadísticas."""
        if not st.session_state.tickets:
            st.info("No hay tickets registrados. ¡Comienza creando tu primer ticket!")
            return
        
        # Métricas principales
        col1, col2, col3, col4 = st.columns(4)
        
        pendientes = sum(1 for t in st.session_state.tickets if t['estado'] == 1)
        en_proceso = sum(1 for t in st.session_state.tickets if t['estado'] == 2)
        completados = sum(1 for t in st.session_state.tickets if t['estado'] == 3)
        
        with col1:
            st.metric("Total Tickets", len(st.session_state.tickets))
        with col2:
            st.metric("Pendientes", pendientes)
        with col3:
            st.metric("En Proceso", en_proceso)
        with col4:
            st.metric("Completados", completados)
        
        # Gráficos
        col1, col2 = st.columns(2)
        
        with col1:
            # Gráfico de estados
            estados_data = {
                'Estado': ['Pendientes', 'En Proceso', 'Completados'],
                'Cantidad': [pendientes, en_proceso, completados]
            }
            fig = px.pie(values=estados_data['Cantidad'], names=estados_data['Estado'], 
                        title="Distribución por Estado")
            st.plotly_chart(fig, use_container_width=True)
        
        with col2:
            # Gráfico de servicios
            servicios_count = {1: 0, 2: 0, 3: 0}
            for ticket in st.session_state.tickets:
                servicios_count[ticket['tipo_servicio']] += 1
            
            servicios_data = {
                'Servicio': [self.tipos_servicio[k] for k in servicios_count.keys()],
                'Cantidad': list(servicios_count.values())
            }
            fig = px.bar(x=servicios_data['Servicio'], y=servicios_data['Cantidad'],
                        title="Tickets por Tipo de Servicio")
            st.plotly_chart(fig, use_container_width=True)

    def pagina_ingresar_ticket(self):
        """Página para ingresar nuevo ticket con fecha automática y mensajes persistentes."""
        if st.session_state.total_tickets >= self.MAX_TICKETS:
            st.error("No se pueden ingresar más tickets. Límite alcanzado.")
            return
        
        # Mostrar mensaje persistente si existe
        if st.session_state.mensaje_ticket_ingresado:
            st.success(st.session_state.mensaje_ticket_ingresado)
        
        # Detectar cambios en los campos para limpiar mensaje
        current_form_state = f"{st.session_state.get('producto_selector', 1)}_{st.session_state.get('servicio_selector', 1)}"
        if 'last_form_state' not in st.session_state:
            st.session_state.last_form_state = current_form_state
        
        # Si cambian los selectores, limpiar mensaje
        if current_form_state != st.session_state.last_form_state:
            st.session_state.mensaje_ticket_ingresado = None
            st.session_state.last_form_state = current_form_state
        
        # Campos fuera del formulario para precio dinámico
        col1, col2 = st.columns(2)
        with col1:
            tipo_producto = st.selectbox("💻 Tipo de Producto", 
                options=list(self.tipos_producto.keys()),
                format_func=lambda x: f"{x} - {self.tipos_producto[x]}",
                key="producto_selector")
        
        with col2:
            tipo_servicio = st.selectbox("🔧 Tipo de Servicio",
                options=list(self.tipos_servicio.keys()),
                format_func=lambda x: f"{x} - {self.tipos_servicio[x]} (Prioridad {self.prioridades[x]})",
                key="servicio_selector")
        
        # Mostrar precio calculado dinámicamente (fuera del form)
        precio = self.calcular_precio(tipo_producto, tipo_servicio)
        st.success(f"💰 Precio del servicio: **S/ {precio:.2f}**")
        
        # Formulario para el resto de datos
        with st.form("nuevo_ticket"):
            cliente = st.text_input("👤 Nombre del Cliente", placeholder="Ingrese el nombre completo")
            
            col1, col2 = st.columns(2)
            with col1:
                # FECHA AUTOMÁTICA DEL DÍA ACTUAL (NO EDITABLE)
                fecha_recepcion = date.today()
                st.text_input("📅 Fecha de Recepción", 
                             value=fecha_recepcion.strftime('%d/%m/%Y'), 
                             disabled=True)
            with col2:
                # FECHA DE ENTREGA MANUAL
                fecha_entrega = st.date_input("📅 Fecha Estimada de Entrega", 
                                            min_value=fecha_recepcion)
            
            submitted = st.form_submit_button("✅ Registrar Ticket", type="primary")
            
            if submitted:
                if not cliente.strip():
                    st.error("El nombre del cliente no puede estar vacío.")
                    st.session_state.mensaje_ticket_ingresado = None
                elif fecha_entrega < fecha_recepcion:
                    st.error("La fecha de entrega no puede ser anterior a la fecha de recepción.")
                    st.session_state.mensaje_ticket_ingresado = None
                else:
                    # Generar código SOLO cuando se registra
                    codigo = self.generar_codigo_unico()
                    
                    ticket = {
                        'codigo': codigo,
                        'cliente': cliente.strip(),
                        'tipo_producto': tipo_producto,
                        'tipo_servicio': tipo_servicio,
                        'precio': precio,
                        'fecha_recepcion': fecha_recepcion.strftime('%Y-%m-%d'),
                        'fecha_entrega': fecha_entrega.strftime('%Y-%m-%d'),
                        'estado': 1
                    }
                    
                    st.session_state.tickets.append(ticket)
                    # Guardar automáticamente en Excel
                    self.guardar_datos_excel()
                    st.session_state.mensaje_ticket_ingresado = f"🎫 ¡Ticket ingresado exitosamente! Código: **{codigo}**"
                    st.rerun()

    def mostrar_tickets_cards(self, tickets: List[Dict], mostrar_acciones: bool = False, key_prefix: str = ""):
        """Muestra tickets en formato de tarjetas con opciones de acciones."""
        import random
        
        for i, ticket in enumerate(tickets):
            with st.container():
                col1, col2, col3 = st.columns([2, 2, 1])
                
                with col1:
                    st.markdown(f"### 🎫 {ticket['codigo']}")
                    st.write(f"**👤 Cliente:** {ticket['cliente']}")
                    servicio_completo = f"{self.tipos_servicio[ticket['tipo_servicio']]} de {self.tipos_producto[ticket['tipo_producto']]}"
                    st.write(f"**🔧 Servicio:** {servicio_completo}")
                
                with col2:
                    st.write(f"**📅 Recepción:** {ticket['fecha_recepcion']}")
                    st.write(f"**📅 Entrega:** {ticket['fecha_entrega']}")
                    st.write(f"**⚡ Prioridad:** {self.prioridades[ticket['tipo_servicio']]}")
                    st.write(f"**💰 Precio:** S/ {ticket['precio']:.2f}")
                
                with col3:
                    estado_texto = self.estados[ticket['estado']]
                    
                    if ticket['estado'] == 1:
                        st.error(f"⏳ {estado_texto}")
                    elif ticket['estado'] == 2:
                        st.warning(f"⚙️ {estado_texto}")
                    else:
                        st.success(f"✅ {estado_texto}")
                    
                    # Botones de acción si se solicitan
                    if mostrar_acciones:
                        # Generar key único usando timestamp y índice
                        unique_key = f"download_{key_prefix}_{ticket['codigo']}_{i}_{random.randint(1000, 9999)}"
                        
                        # Generar y descargar boleta
                        pdf_data = self.generar_boleta_pdf(ticket)
                        if pdf_data:
                            st.download_button(
                                label="📄 Descargar Boleta",
                                data=pdf_data,
                                file_name=f"boleta_{ticket['codigo']}.pdf",
                                mime="application/pdf",
                                key=unique_key
                            )
                
                st.markdown("---")

    def pagina_configuracion_sistema(self):
        """Página para configurar precios, productos y prioridades."""
        
        tab1, tab2 = st.tabs(["💰 Precios de Servicios", "📋 Productos y Servicios"])
        
        with tab1:
            st.markdown("### ⚙️ Configuración de Precios")
            
            # Mostrar mensaje persistente si existe
            if st.session_state.mensaje_guardado:
                st.success(st.session_state.mensaje_guardado)
            
            # Tabla de precios editable
            for producto_id, producto_nombre in self.tipos_producto.items():
                st.markdown(f"**💻 {producto_nombre}:**")
                col1, col2, col3 = st.columns(3)
                
                with col1:
                    precio_reparacion = st.number_input(
                        f"🔧 Reparación",
                        value=st.session_state.precios_configurables[producto_id][1],
                        min_value=0.0,
                        step=10.0,
                        key=f"precio_{producto_id}_1"
                    )
                    st.session_state.precios_configurables[producto_id][1] = precio_reparacion
                
                with col2:
                    precio_refacciones = st.number_input(
                        f"🔩 Refacciones",
                        value=st.session_state.precios_configurables[producto_id][2],
                        min_value=0.0,
                        step=10.0,
                        key=f"precio_{producto_id}_2"
                    )
                    st.session_state.precios_configurables[producto_id][2] = precio_refacciones
                
                with col3:
                    precio_mantenimiento = st.number_input(
                        f"🛠️ Mantenimiento",
                        value=st.session_state.precios_configurables[producto_id][3],
                        min_value=0.0,
                        step=10.0,
                        key=f"precio_{producto_id}_3"
                    )
                    st.session_state.precios_configurables[producto_id][3] = precio_mantenimiento
                
                st.markdown("---")
            
            if st.button("💾 Guardar Cambios de Precios", type="primary"):
                st.session_state.mensaje_guardado = "✅ Precios actualizados correctamente"
                st.rerun()
        
        with tab2:
            st.markdown("### 📊 Información de Productos y Servicios")
            
            # Mostrar tabla de productos
            st.markdown("**💻 Productos disponibles:**")
            productos_df = pd.DataFrame([
                {"ID": k, "Producto": v} for k, v in self.tipos_producto.items()
            ])
            st.dataframe(productos_df, hide_index=True)
            
            # Mostrar tabla de servicios con prioridades
            st.markdown("**🔧 Servicios y Prioridades:**")
            servicios_df = pd.DataFrame([
                {"ID": k, "Servicio": v, "Prioridad": self.prioridades[k]} 
                for k, v in self.tipos_servicio.items()
            ])
            st.dataframe(servicios_df, hide_index=True)
            
            st.info("⚡ Las prioridades están configuradas como: Reparación=Alta, Refacciones=Media, Mantenimiento=Baja")

    def pagina_base_datos(self):
        """Página para gestionar la base de datos Excel con carga de archivos externos."""
        st.info(f"📁 **Archivo vinculado:** {self.EXCEL_FILE}")
        
        # Mostrar mensajes persistentes si existen
        if st.session_state.mensaje_datos_cargados:
            if "exitosamente" in st.session_state.mensaje_datos_cargados:
                st.success(st.session_state.mensaje_datos_cargados)
            elif "Error" in st.session_state.mensaje_datos_cargados:
                st.error(st.session_state.mensaje_datos_cargados)
            else:
                st.warning(st.session_state.mensaje_datos_cargados)
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("📤 Exportar Copia")
            if st.session_state.tickets:
                excel_file = self.crear_excel_descargable()
                if excel_file:
                    st.download_button(
                        label="📥 Descargar Copia de Seguridad",
                        data=excel_file,
                        file_name=f"backup_tickets_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
                    st.success(f"✅ Copia lista para descargar con {len(st.session_state.tickets)} tickets")
            else:
                st.info("ℹ️ No hay tickets para exportar")
        
        with col2:
            st.subheader("🔄 Sincronización y Carga")
            
            # Cargar archivo externo
            st.markdown("**📂 Cargar archivo Excel externo:**")
            archivo_subido = st.file_uploader(
                "Seleccionar archivo Excel con tickets",
                type=['xlsx', 'xls'],
                help="El archivo debe tener la misma estructura que el sistema"
            )
            
            if archivo_subido is not None:
                if st.button("📥 Fusionar datos del archivo", type="primary"):
                    # Limpiar mensaje anterior
                    st.session_state.mensaje_datos_cargados = None
                    resultado = self.cargar_archivo_externo(archivo_subido)
                    st.rerun()
            
            st.markdown("---")
            
            # Botones de sincronización
            col_a, col_b = st.columns(2)
            
            with col_a:
                if st.button("💾 Guardar Datos", help="Guardar cambios en dataset.xlsx"):
                    self.guardar_datos_excel()
                    st.session_state.mensaje_datos_cargados = "✅ Datos guardados en Excel"
                    st.rerun()
            
            with col_b:
                if st.button("🔄 Recargar Datos", help="Recargar desde dataset.xlsx"):
                    self.cargar_datos_excel()
                    st.session_state.mensaje_datos_cargados = "🔄 Datos recargados desde Excel"
                    st.rerun()
        
        # Mostrar información actual
        if st.session_state.tickets:
            st.markdown("---")
            st.subheader("📊 Resumen de la Base de Datos Actual")
            
            col1, col2, col3 = st.columns(3)
            with col1:
                st.metric("📋 Total Tickets", len(st.session_state.tickets))
            with col2:
                completados = sum(1 for t in st.session_state.tickets if t['estado'] == 3)
                st.metric("✅ Completados", completados)
            with col3:
                ingresos = sum(t['precio'] for t in st.session_state.tickets if t['estado'] == 3)
                st.metric("💰 Ingresos", f"S/ {ingresos:.2f}")

    def pagina_reporte_ingresos(self):
        """Página para generar reporte de ingresos."""
        if not st.session_state.tickets:
            st.info("ℹ️ No hay tickets registrados.")
            return
        
        # Calcular estadísticas
        total_ingresos = 0.0
        ingresos_por_servicio = {1: 0.0, 2: 0.0, 3: 0.0}
        tickets_completados = [t for t in st.session_state.tickets if t['estado'] == 3]
        
        for ticket in tickets_completados:
            total_ingresos += ticket['precio']
            ingresos_por_servicio[ticket['tipo_servicio']] += ticket['precio']
        
        # Mostrar métricas
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.metric("✅ Tickets Completados", len(tickets_completados))
        with col2:
            st.metric("💰 Ingresos Totales", f"S/ {total_ingresos:.2f}")
        with col3:
            if len(tickets_completados) > 0:
                st.metric("📊 Ingreso Promedio", f"S/ {total_ingresos/len(tickets_completados):.2f}")
            else:
                st.metric("📊 Ingreso Promedio", "S/ 0.00")
        with col4:
            if len(st.session_state.tickets) > 0:
                porcentaje = (len(tickets_completados) / len(st.session_state.tickets)) * 100
                st.metric("📈 % Completados", f"{porcentaje:.1f}%")
        
        # Solo mostrar gráficos si hay tickets completados
        if len(tickets_completados) > 0:
            # Filtrar servicios con ingresos > 0
            servicios_con_ingresos = {k: v for k, v in ingresos_por_servicio.items() if v > 0}
            
            if servicios_con_ingresos:
                col1, col2 = st.columns(2)
                
                with col1:
                    servicios_nombres = [self.tipos_servicio[k] for k in servicios_con_ingresos.keys()]
                    ingresos_valores = list(servicios_con_ingresos.values())
                    
                    fig = px.bar(x=servicios_nombres, y=ingresos_valores,
                               title="Ingresos por Tipo de Servicio",
                               color=ingresos_valores,
                               color_continuous_scale="viridis")
                    st.plotly_chart(fig, use_container_width=True)
                
                with col2:
                    fig = px.pie(values=ingresos_valores, names=servicios_nombres,
                               title="Distribución Porcentual de Ingresos")
                    st.plotly_chart(fig, use_container_width=True)
        else:
            st.warning("⚠️ No hay tickets completados para generar el reporte de ingresos.")


    def pagina_gestion_tickets(self):
            """Página fusionada para ver, buscar, modificar y actualizar estado de tickets con mensajes persistentes."""
            if not st.session_state.tickets:
                st.info("ℹ️ No hay tickets registrados.")
                return
            
            # Tabs para organizar las funcionalidades
            tab1, tab2, tab3, tab4 = st.tabs(["👀 Ver Todos", "🔍 Buscar Tickets", "✏️ Modificar Ticket", "🔄 Actualizar Estado"])
            
            with tab1:
                st.subheader("📋 Todos los Tickets")
                # Opciones de ordenamiento
                orden = st.selectbox("🔢 Ordenar por:",
                    ["Prioridad (Algoritmo Burbuja)", "Fecha de Recepción (Algoritmo Selección)"])
                
                # Aplicar ordenamiento
                if "Prioridad" in orden:
                    tickets_ordenados = self.ordenar_por_prioridad_burbuja(st.session_state.tickets)
                    st.info("🔄 Tickets ordenados usando **Algoritmo Burbuja** por prioridad")
                else:
                    tickets_ordenados = self.ordenar_por_fecha_seleccion(st.session_state.tickets)
                    st.info("🔄 Tickets ordenados usando **Algoritmo de Selección** por fecha")
                
                self.mostrar_tickets_cards(tickets_ordenados, mostrar_acciones=True, key_prefix="tab1")
            
            with tab2:
                st.subheader("🔍 Búsqueda de Tickets")
                
                col1, col2 = st.columns(2)
                
                with col1:
                    st.markdown("**🎫 Búsqueda por Código (Algoritmo Lineal)**")
                    codigo_buscar = st.text_input("Código del ticket:", placeholder="Ej: TK001", key="buscar_codigo")
                    
                    if st.button("🔍 Buscar por Código"):
                        if codigo_buscar.strip():
                            ticket_encontrado = self.buscar_por_codigo_lineal(codigo_buscar.strip())
                            if ticket_encontrado:
                                st.success("✅ **TICKET ENCONTRADO**")
                                self.mostrar_tickets_cards([ticket_encontrado], mostrar_acciones=True, key_prefix="tab2_codigo")
                            else:
                                st.error(f"❌ No se encontró ningún ticket con el código: {codigo_buscar}")
                        else:
                            st.warning("⚠️ Por favor ingrese un código válido.")
                
                with col2:
                    st.markdown("**👤 Búsqueda por Cliente (Algoritmo Secuencial)**")
                    cliente_buscar = st.text_input("Nombre del cliente:", placeholder="Ej: Juan Pérez", key="buscar_cliente")
                    
                    if st.button("🔍 Buscar por Cliente"):
                        if cliente_buscar.strip():
                            tickets_encontrados = self.buscar_por_cliente_secuencial(cliente_buscar.strip())
                            if tickets_encontrados:
                                st.success(f"✅ **{len(tickets_encontrados)} TICKET(S) ENCONTRADO(S) PARA: {cliente_buscar.upper()}**")
                                self.mostrar_tickets_cards(tickets_encontrados, mostrar_acciones=True, key_prefix="tab2_cliente")
                            else:
                                st.error(f"❌ No se encontraron tickets para el cliente: {cliente_buscar}")
                        else:
                            st.warning("⚠️ Por favor ingrese un nombre válido.")
            
            with tab3:
                st.subheader("✏️ Modificar o Eliminar Ticket")
                
                # Mostrar mensaje persistente si existe
                if st.session_state.mensaje_modificado:
                    if "exitosamente" in st.session_state.mensaje_modificado:
                        st.success(st.session_state.mensaje_modificado)
                    elif "eliminado" in st.session_state.mensaje_modificado:
                        st.success(st.session_state.mensaje_modificado)
                    else:
                        st.error(st.session_state.mensaje_modificado)
                
                codigo_modificar = st.text_input("🎫 Código del ticket a modificar/eliminar:", placeholder="Ej: TK001", key="modificar_codigo")
                
                if codigo_modificar:
                    ticket_encontrado = self.buscar_por_codigo_lineal(codigo_modificar.strip())
                    
                    if ticket_encontrado:
                        st.success("✅ **Ticket encontrado:**")
                        self.mostrar_tickets_cards([ticket_encontrado], key_prefix="tab3")
                        
                        # Crear dos columnas para modificar y eliminar
                        col1, col2 = st.columns(2)
                        
                        with col1:
                            st.markdown("**✏️ Modificar Datos del Ticket**")
                            
                            with st.form("modificar_ticket"):
                                # Campo para modificar cliente
                                nuevo_cliente = st.text_input("👤 Nombre del Cliente", 
                                    value=ticket_encontrado['cliente'])
                                
                                # Campos para fechas
                                col_fecha1, col_fecha2 = st.columns(2)
                                with col_fecha1:
                                    nueva_fecha_recepcion = st.date_input("📅 Fecha de Recepción",
                                        value=datetime.strptime(ticket_encontrado['fecha_recepcion'], '%Y-%m-%d').date())
                                with col_fecha2:
                                    nueva_fecha_entrega = st.date_input("📅 Fecha Estimada de Entrega",
                                        value=datetime.strptime(ticket_encontrado['fecha_entrega'], '%Y-%m-%d').date())
                                
                                # Campos para producto y servicio
                                nuevo_tipo_producto = st.selectbox("💻 Tipo de Producto",
                                    options=list(self.tipos_producto.keys()),
                                    format_func=lambda x: f"{x} - {self.tipos_producto[x]}",
                                    index=ticket_encontrado['tipo_producto'] - 1)
                                
                                nuevo_tipo_servicio = st.selectbox("🔧 Tipo de Servicio",
                                    options=list(self.tipos_servicio.keys()),
                                    format_func=lambda x: f"{x} - {self.tipos_servicio[x]} (Prioridad {self.prioridades[x]})",
                                    index=ticket_encontrado['tipo_servicio'] - 1)
                                
                                # Mostrar nuevo precio calculado
                                nuevo_precio = self.calcular_precio(nuevo_tipo_producto, nuevo_tipo_servicio)
                                st.info(f"💰 Nuevo precio del servicio: **S/ {nuevo_precio:.2f}**")
                                
                                submitted = st.form_submit_button("💾 Guardar Cambios", type="primary")
                                
                                if submitted:
                                    if not nuevo_cliente.strip():
                                        st.session_state.mensaje_modificado = "❌ El nombre del cliente no puede estar vacío."
                                    elif nueva_fecha_entrega < nueva_fecha_recepcion:
                                        st.session_state.mensaje_modificado = "❌ La fecha de entrega no puede ser anterior a la fecha de recepción."
                                    else:
                                        # Buscar y actualizar el ticket
                                        for i, ticket in enumerate(st.session_state.tickets):
                                            if ticket['codigo'] == ticket_encontrado['codigo']:
                                                st.session_state.tickets[i]['cliente'] = nuevo_cliente.strip()
                                                st.session_state.tickets[i]['tipo_producto'] = nuevo_tipo_producto
                                                st.session_state.tickets[i]['tipo_servicio'] = nuevo_tipo_servicio
                                                st.session_state.tickets[i]['precio'] = nuevo_precio
                                                st.session_state.tickets[i]['fecha_recepcion'] = nueva_fecha_recepcion.strftime('%Y-%m-%d')
                                                st.session_state.tickets[i]['fecha_entrega'] = nueva_fecha_entrega.strftime('%Y-%m-%d')
                                                break
                                        
                                        self.guardar_datos_excel()
                                        st.session_state.mensaje_modificado = f"✅ ¡Ticket {ticket_encontrado['codigo']} modificado exitosamente!"
                                        st.rerun()
                        
                        with col2:
                            st.markdown("**🗑️ Eliminar Ticket**")
                            
                            # Advertencia sobre la eliminación
                            st.warning("⚠️ **ATENCIÓN:** Esta acción no se puede deshacer.")
                            
                            # Mostrar información del ticket a eliminar
                            st.info(f"""
                            **🎫 Ticket a eliminar:**
                            - Código: {ticket_encontrado['codigo']}
                            - Cliente: {ticket_encontrado['cliente']}
                            - Servicio: {self.tipos_servicio[ticket_encontrado['tipo_servicio']]}
                            - Precio: S/ {ticket_encontrado['precio']:.2f}
                            """)
                            
                            # Confirmación de eliminación
                            confirmacion = st.text_input(
                                "Para confirmar la eliminación, escriba: **ELIMINAR**",
                                placeholder="Escriba ELIMINAR para confirmar",
                                key="confirmar_eliminar"
                            )
                            
                            if st.button("🗑️ ELIMINAR TICKET", type="secondary"):
                                if confirmacion.strip().upper() == "ELIMINAR":
                                    if self.eliminar_ticket_por_codigo(ticket_encontrado['codigo']):
                                        self.guardar_datos_excel()
                                        st.session_state.mensaje_modificado = f"🗑️ ¡Ticket {ticket_encontrado['codigo']} eliminado exitosamente!"
                                        st.rerun()
                                    else:
                                        st.session_state.mensaje_modificado = "❌ Error al eliminar el ticket. Inténtelo nuevamente."
                                else:
                                    st.error("❌ Debe escribir exactamente 'ELIMINAR' para confirmar la eliminación.")
                    elif codigo_modificar.strip():
                        st.error(f"❌ No se encontró ningún ticket con el código: {codigo_modificar}")
                
                # Si el campo está vacío, limpiar mensaje
                if not codigo_modificar.strip():
                    st.session_state.mensaje_modificado = None
            
            with tab4:
                st.subheader("🔄 Actualizar Estado de Ticket")
                
                # Mostrar mensaje persistente si existe
                if st.session_state.mensaje_estado_actualizado:
                    st.success(st.session_state.mensaje_estado_actualizado)
                
                codigo_actualizar = st.text_input("🎫 Código del ticket a actualizar:", placeholder="Ej: TK001", key="actualizar_codigo")
                
                if codigo_actualizar:
                    ticket_encontrado = self.buscar_por_codigo_lineal(codigo_actualizar.strip())
                    
                    if ticket_encontrado:
                        st.success("✅ **Ticket encontrado:**")
                        self.mostrar_tickets_cards([ticket_encontrado], key_prefix="tab4")
                        
                        with st.form("actualizar_estado"):
                            nuevo_estado = st.selectbox("🔄 Seleccione nuevo estado:",
                                options=[1, 2, 3], format_func=lambda x: f"{self.estado_emojis[self.estados[x]]} {self.estados[x]}",
                                index=ticket_encontrado['estado'] - 1)
                            
                            fecha_entrega_real = None
                            if nuevo_estado == 3:
                                fecha_entrega_real = st.date_input("📅 Fecha real de entrega:", value=date.today())
                            
                            submitted = st.form_submit_button("🔄 Actualizar Estado", type="primary")
                            
                            if submitted:
                                for i, ticket in enumerate(st.session_state.tickets):
                                    if ticket['codigo'] == ticket_encontrado['codigo']:
                                        st.session_state.tickets[i]['estado'] = nuevo_estado
                                        if fecha_entrega_real and nuevo_estado == 3:
                                            st.session_state.tickets[i]['fecha_entrega'] = fecha_entrega_real.strftime('%Y-%m-%d')
                                        break
                                
                                self.guardar_datos_excel()
                                estado_nombre = self.estados[nuevo_estado]
                                st.session_state.mensaje_estado_actualizado = f"🔄 ¡Estado actualizado a {estado_nombre} exitosamente!"
                                st.rerun()
                                
                    elif codigo_actualizar.strip():
                        st.error(f"❌ No se encontró ningún ticket con el código: {codigo_actualizar}")
                
                # Si el campo está vacío, limpiar mensaje
                if not codigo_actualizar.strip():
                    st.session_state.mensaje_estado_actualizado = None


def main():
    """Función principal de la aplicación Streamlit."""
    sistema = SistemaTicketsWeb()
    
    # Verificar si el usuario está autenticado
    if not st.session_state.get('autenticado', False):
        sistema.mostrar_login()
        return
    
    # Si está autenticado, mostrar el sistema completo
    sistema.mostrar_header_autenticado()
    
    # Cargar datos si no están cargados
    if 'tickets' not in st.session_state:
        sistema.cargar_datos_excel()
    
    # Sidebar para navegación
    st.sidebar.markdown(
        """
        <div style='text-align: center;'>
            <img src='https://i.ibb.co/VWwVw7dG/logop.png' width='150'>
        </div>
        """,
        unsafe_allow_html=True
    )

    st.sidebar.markdown(
        "<h2 style='text-align: center;'>🛠️ TechSupport</h2>",
        unsafe_allow_html=True
    )
    
    st.sidebar.markdown(f"**👤 {st.session_state.usuario_actual}**")
    st.sidebar.markdown("---")
    
    # Radio buttons para navegación
    pagina_seleccionada = st.sidebar.radio("🎯 Seleccionar página:", [
        "📊 Dashboard", 
        "➕ Ingresar Ticket", 
        "🔧 Gestión de Tickets", 
        "⚙️ Configuración Sistema",
        "💾 Base de Datos", 
        "💰 Reporte de Ingresos"
    ], label_visibility="collapsed")
    
    # Renderizar página seleccionada
    if pagina_seleccionada == "📊 Dashboard":
        sistema.mostrar_dashboard()
    elif pagina_seleccionada == "➕ Ingresar Ticket":
        st.header("➕ Ingresar Nuevo Ticket")
        sistema.pagina_ingresar_ticket()
    elif pagina_seleccionada == "🔧 Gestión de Tickets":
        st.header("🔧 Gestión de Tickets")
        sistema.pagina_gestion_tickets()
    elif pagina_seleccionada == "⚙️ Configuración Sistema":
        st.header("⚙️ Configuración del Sistema")
        sistema.pagina_configuracion_sistema()
    elif pagina_seleccionada == "💾 Base de Datos":
        st.header("💾 Gestión de Base de Datos")
        sistema.pagina_base_datos()
    elif pagina_seleccionada == "💰 Reporte de Ingresos":
        st.header("💰 Reporte de Ingresos por Servicios")
        sistema.pagina_reporte_ingresos()
    
    # Información del sistema en sidebar
    st.sidebar.markdown("---")
    st.sidebar.info("""
    **🔬 Algoritmos Implementados:**
    
    **📈 Ordenamiento:**
    - Burbuja (por prioridad)
    - Selección (por fecha)
    
    **🔍 Búsqueda:**
    - Lineal (por código)
    - Secuencial (por cliente)
    
    **🔐 Seguridad:**
    - Autenticación de usuarios
    - Sesiones protegidas
    
    **💾 Base de Datos:**
    - Exportar/Importar Excel
    - Fusión de datos externos
    """)
    
    # Mostrar estadísticas en sidebar
    if st.session_state.get('tickets', []):
        st.sidebar.markdown("### 📊 Estadísticas Rápidas")
        st.sidebar.write(f"📋 Total: {len(st.session_state.tickets)} tickets")
        
        pendientes = sum(1 for t in st.session_state.tickets if t['estado'] == 1)
        completados = sum(1 for t in st.session_state.tickets if t['estado'] == 3)
        
        st.sidebar.write(f"⏳ Pendientes: {pendientes}")
        st.sidebar.write(f"✅ Completados: {completados}")

if __name__ == "__main__":
    main()