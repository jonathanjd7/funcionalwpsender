# 📝 Plantillas de Mensajes para WhatsApp Sender
# Archivo con plantillas predefinidas que puedes usar o modificar

# Plantilla PRINCIPAL de GO BARAJAS

CITA= """Hola *{nombre}* 👋🏼,

Le recordamos que tiene una reserva en *GO BARAJAS* para el día de *mañana* a las *{hora}h*⌚.
🚗 Matrícula registrada: *{matricula}*
🧑‍🧑‍🧒 Número de ocupantes: *{ocupantes}*

🗓 Por favor, confirme su asistencia respondiendo a este mensaje.
*(Si viene acompañado de alguna mascota 🐶😼, ¡avísenos!)*

📍 Dirección: Ver ubicación en Google Maps:
https://goo.gl/maps/bH9XgxPZE4ze8Yaf9

🅿 *Elija una plaza que vea libre, recuerde el número de su plaza y pase por la oficina.*

📞 Teléfono de contacto: *+34 919 23 73 78*
*Gracias por su confianza!*"""



RECOGIDAS= """Hola 👋,
Hoy les *RECOGEMOS* en: *PLATAFORMA DE SALIDAS-FACTURACION* 🚏

*📍 Instrucciones importantes:*
Al salir de la *zona de recogida de equipajes* (debe pasar por ahí aunque no tenga equipaje facturado),
*DEBE subir a la planta superior* y esperar en la *puerta indicada*, que se encuentra únicamente en *SALIDAS–FACTURACIÓN*.
👉*Si no encuentra en Nº de puerta indicado más abajo, no se encuentra en el lugar correcto de recogida* ❗

*🛄🧳 Cuando esté en la puerta correspondiente a su Terminal,* LLAME AL ->  📞+34 919 23 73 78 
(Solo llamada normal, *NO WhatsApp*)

*T1:  Planta 1 - Puerta 3* 🚪

*T2: Planta 2 - Puerta 7* 🚪

*T4: Planta 2 - Puerta 5* 🚪

👶 Avísenos si necesita silla para niño/bebé.
⚠️*EL PARKING CIERRA A LA 01:00, ULTIMA RECOGIDA 00:30, AVISEN SI TIENE RETRASO SU VUELO*⚠️
*!GRACIAS POR SU COLABORACION!* """

#PLANTILLA PREMIUM
PREMIUM= """Hola, le recordamos que en el día de *mañana* tiene una reserva en Go Barajas a las *{hora}*⌚ , se le recogerá el vehículo en la *Terminal* *{servicios}.* 
El día de su reserva llámenos 20 - 15 minutos antes de llegar a la Terminal desde la que viaja y en la plataforma de "SALIDAS", uno de nuestros chóferes adecuadamente identificado (chaleco amarillo y logotipo de nuestra empresa) recogerá su coche.
Adjuntamos nuestro teléfono *+34 919 237 378* . 
Muchas gracias 🙂  """

#PLANTILLA PARA MÚLTIPLES VEHÍCULOS (CONSOLIDADA)
CITA_MULTIPLE= """Hola *{nombre}* 👋🏼,

Le recordamos que tiene *{reservas_count} reservas* en *GO BARAJAS* para el día de *mañana* a las *{hora}h*⌚.

🚗 *Vehículos registrados:*
{matricula}

👥 *Total de ocupantes:* *{ocupantes}*

📆 Por favor, confirme su asistencia respondiendo a este mensaje.
*(Avísenos si viene con alguna mascota 🐶😼)*

📍 Dirección: Ver ubicación en Google Maps:
https://goo.gl/maps/bH9XgxPZE4ze8Yaf9

🅿 Una vez aparcado, recuerde el número de su plaza y pase por la oficina.

📞 Teléfono de contacto: *+34 919 23 73 78*
Le recomendamos guardarlo en su agenda.

Gracias por su confianza. ¡Le esperamos! 🚐🛫"""

# Función que devuelve el diccionario de plantillas actualizado dinámicamente
def obtener_plantillas_disponibles():
    """Obtener el diccionario de plantillas con los valores actuales"""
    return {
        "RecordatorioCita": CITA,
        "Recogidas": RECOGIDAS,
        "PREMIUM": PREMIUM,
        "CitaMultiple": CITA_MULTIPLE
    }

# Para mantener compatibilidad, creamos una clase que simula un diccionario
class PlantillasDict:
    """Clase que simula un diccionario pero siempre devuelve valores actualizados"""
    def items(self):
        return obtener_plantillas_disponibles().items()
    
    def keys(self):
        return obtener_plantillas_disponibles().keys()
    
    def values(self):
        return obtener_plantillas_disponibles().values()
    
    def get(self, key, default=None):
        return obtener_plantillas_disponibles().get(key, default)
    
    def __getitem__(self, key):
        return obtener_plantillas_disponibles()[key]
    
    def __contains__(self, key):
        return key in obtener_plantillas_disponibles()
    
    def __iter__(self):
        return iter(obtener_plantillas_disponibles())

# Instancia del diccionario dinámico
PLANTILLAS_DISPONIBLES = PlantillasDict()

# Variables disponibles en todas las plantillas
VARIABLES_DISPONIBLES = {
    "{nombre}": "Nombre del cliente",
    "{matricula}": "Matrícula del vehículo (o múltiples matrículas si está consolidado)",
    "{hora}": "Hora de la reserva",
    "{fecha_actual}": "Fecha actual (dd-mm-yyyy)",
    "{ocupantes}": "Número de ocupantes del vehículo (o total si está consolidado)",
    "{reservas_count}": "Número de reservas (solo para contactos consolidados)",
    "{servicios}": "Servicios específicos (solo para plantilla PREMIUM)"
}

def obtener_plantilla(nombre):
    """Obtener una plantilla por nombre"""
    return obtener_plantillas_disponibles().get(nombre, CITA)

def listar_plantillas():
    """Listar todas las plantillas disponibles"""
    return list(obtener_plantillas_disponibles().keys())

def obtener_variables():
    """Obtener información sobre las variables disponibles"""
    return VARIABLES_DISPONIBLES.copy()

def crear_mensaje_ejemplo(plantilla, nombre="Juan Pérez", matricula="1234ABC", hora="14:30", ocupantes="3"):
    """Crear un mensaje de ejemplo con datos de prueba"""
    from datetime import datetime
    fecha_actual = datetime.now().strftime("%d-%m-%Y")
    
    try:
        return plantilla.format(
            nombre=nombre,
            matricula=matricula,
            hora=hora,
            fecha_actual=fecha_actual,
            ocupantes=ocupantes
        )
    except KeyError as e:
        return f"Error en la plantilla: variable {e} no encontrada"

if __name__ == "__main__":
    # Ejemplo de uso
    print("📝 Plantillas disponibles:")
    for nombre in listar_plantillas():
        print(f"  - {nombre}")
    
    print("\n🔧 Variables disponibles:")
    for variable, descripcion in obtener_variables().items():
        print(f"  {variable}: {descripcion}")
    
    print("\n📋 Ejemplo de mensaje:")
    ejemplo = crear_mensaje_ejemplo(CITA)
    print(ejemplo) 