package com.ejemplo;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.IOException;
import java.text.Normalizer;
import java.util.ArrayList;
import java.util.List;
import java.util.Scanner;

public class BuscadorAlumnos {

    // Quita acentos y pasa a minúsculas para comparar sin importar cómo se escriba
    static String normalizar(String texto) {
        return Normalizer.normalize(texto, Normalizer.Form.NFD)
                .replaceAll("\\p{M}", "")
                .toLowerCase();
    }

    public static void main(String[] args) {
        Scanner sc = new Scanner(System.in);
        String nombreArchivo = "lab_3GM2.xlsx";

        // 1. Abrir el archivo de Excel existente
        try (FileInputStream archivo = new FileInputStream(nombreArchivo);
             Workbook workbook = new XSSFWorkbook(archivo)) {

            // 2. Tomar la primera hoja y leer los encabezados de la Fila 0
            Sheet hoja = workbook.getSheetAt(0);
            Row encabezados = hoja.getRow(0);
            DataFormatter formateador = new DataFormatter();

            System.out.println("Archivo cargado: " + nombreArchivo + " (hoja " + hoja.getSheetName() + ")");
            System.out.println("Alumnos registrados: " + hoja.getLastRowNum());

            // 3. Repetir las búsquedas hasta que el usuario escriba "salir"
            while (true) {
                System.out.print("\nBuscar por boleta, nombre, carrera, correo o status "
                        + "('todos' para ver la lista, 'salir' para terminar): ");
                String busqueda = sc.nextLine().trim();

                if (busqueda.equalsIgnoreCase("salir")) {
                    break;
                }
                if (busqueda.isEmpty()) {
                    System.out.println("Escribe algo para buscar.");
                    continue;
                }

                boolean verTodos = busqueda.equalsIgnoreCase("todos");
                String clave = normalizar(busqueda);
                List<Row> resultados = new ArrayList<>();

                // 4. Recorrer las filas de datos (desde la Fila 1)
                for (int i = 1; i <= hoja.getLastRowNum(); i++) {
                    Row fila = hoja.getRow(i);
                    if (fila == null) {
                        continue;
                    }

                    String boleta = formateador.formatCellValue(fila.getCell(0));
                    if (boleta.isEmpty()) {
                        continue;
                    }
                    String nombre = formateador.formatCellValue(fila.getCell(1));
                    String carrera = formateador.formatCellValue(fila.getCell(3));
                    String correo = formateador.formatCellValue(fila.getCell(6));
                    String status = formateador.formatCellValue(fila.getCell(7));

                    // El status se compara completo para que "activo" no incluya a los "inactivo"
                    boolean coincide = verTodos
                            || normalizar(boleta).contains(clave)
                            || normalizar(nombre).contains(clave)
                            || normalizar(carrera).contains(clave)
                            || normalizar(correo).contains(clave)
                            || normalizar(status).equals(clave);

                    if (coincide) {
                        resultados.add(fila);
                    }
                }

                // 5. Mostrar los resultados
                if (resultados.isEmpty()) {
                    System.out.println("No se encontró ningún alumno con: " + busqueda);
                    continue;
                }

                if (resultados.size() <= 5) {
                    // Pocos resultados: se muestran todas las columnas
                    int numero = 0;
                    for (Row fila : resultados) {
                        numero++;
                        System.out.println("\n--- Resultado " + numero + " ---");
                        for (int j = 0; j < encabezados.getLastCellNum(); j++) {
                            String titulo = formateador.formatCellValue(encabezados.getCell(j));
                            String valor = formateador.formatCellValue(fila.getCell(j));
                            System.out.println(titulo + ": " + valor);
                        }
                    }
                } else {
                    // Muchos resultados: una línea por alumno
                    System.out.println();
                    for (Row fila : resultados) {
                        System.out.println(formateador.formatCellValue(fila.getCell(0))
                                + " | " + formateador.formatCellValue(fila.getCell(1))
                                + " | " + formateador.formatCellValue(fila.getCell(3))
                                + " | Promedio: " + formateador.formatCellValue(fila.getCell(5))
                                + " | " + formateador.formatCellValue(fila.getCell(7)));
                    }
                }
                System.out.println("\nTotal de resultados: " + resultados.size());
            }

        } catch (IOException e) {
            System.err.println("No se pudo leer el archivo " + nombreArchivo + ": " + e.getMessage());
            System.err.println("Revisa que esté en la misma carpeta que el pom.xml.");
        }

        sc.close();
    }
}
