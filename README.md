# Buscador de alumnos

## Ejecutar en Windows o Linux

1. Instala Java 17 o superior.
2. Ejecuta `mvn clean package` una sola vez para generar `target/BuscadorAlumnos.jar`.
3. Ejecuta `run.bat` en Windows o `./run.sh` en Linux/macOS.

El JAR también se puede ejecutar directamente:

```sh
java -jar target/BuscadorAlumnos.jar
```

El programa busca primero `lab_3GM2.xlsx` y luego `Reporte_Alumnos.xlsx` en el directorio
de trabajo y junto al JAR. También puede cargar un archivo específico:

```sh
java -jar target/BuscadorAlumnos.jar "/ruta/al/Reporte_Alumnos.xlsx"
```

Si no se encuentra un archivo externo, usa la copia incluida en el JAR.
