import mysql.connector
import hashlib

class Persona:
    def __init__(self,identificacion, nombre, clave):
        self.identificacion = identificacion
        self.nombre = nombre
        self.clave = clave
        pass

    def _conectar(self):
        return mysql.connector.connect(
            host="localhost",
            user="root",
            password="administrar",
            database="driveCartera"

        )
    def guardar(self):
        """Inserta esta persona en la tabla persona."""
        conexion = self._conectar()
        cursor = conexion.cursor()

        clave_md5 = hashlib.md5(self.clave.encode()).hexdigest()

        sql = "INSERT INTO persona (identificacion, nombre, clave) VALUES (%s, %s, %s)"
        valores = (self.identificacion, self.nombre, clave_md5)
        cursor.execute(sql, valores)
        conexion.commit()

        cursor.close()
        conexion.close()
        print("✅ Persona registrada correctamente.")
    @staticmethod
    def login(identificacion, clave):
     try:
        conexion = mysql.connector.connect(
            host="localhost",
            user="root",
            password="administrar",
            database="driveCartera"
        )
        cursor = conexion.cursor()

        query = "SELECT * FROM persona WHERE identificacion = %s AND clave = %s"
        cursor.execute(query, (identificacion, clave))

        usuario = cursor.fetchone()
        
        cursor.fetchall()
        cursor.close()
        conexion.close()

        return usuario  # devuelve los datos si existe

     except Exception as e:
        print("❌ Error en el login:", e)
        return None

    