package com.ejemplo;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.InputStream;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.net.URI;
import java.net.URISyntaxException;
import java.text.Normalizer;
import java.util.Locale;
import java.util.Scanner;
import java.util.function.Predicate;

public class BuscadorAlumnos {

    static String normalizar(String texto) {
        return Normalizer.normalize(texto, Normalizer.Form.NFD)
                .replaceAll("\\p{M}", "")
                .toLowerCase(Locale.ROOT);
    }

    static int encontrarColumna(Row encabezados, DataFormatter formateador, String... nombres) {
        for (int i = 0; i < encabezados.getLastCellNum(); i++) {
            String titulo = normalizar(formateador.formatCellValue(encabezados.getCell(i)).trim());
            for (String nombre : nombres) {
                String nombreNormalizado = normalizar(nombre);
                if (titulo.equals(nombreNormalizado) || titulo.startsWith(nombreNormalizado + " ")) {
                    return i;
                }
            }
        }
        return -1;
    }

    static String valor(Row fila, int columna, DataFormatter formateador, FormulaEvaluator evaluador) {
        if (columna < 0 || fila.getCell(columna) == null) {
            return "";
        }
        return formateador.formatCellValue(fila.getCell(columna), evaluador).trim();
    }

    static Double numero(String texto) {
        try {
            return Double.parseDouble(texto.trim().replace(",", "."));
        } catch (NumberFormatException e) {
            return null;
        }
    }

    static String estadoNormalizado(String estado) {
        String valor = normalizar(estado.trim());
        if (valor.equals("activo") || valor.equals("active") || valor.equals("si")
                || valor.equals("true") || valor.equals("1")) {
            return "activo";
        }
        if (valor.equals("inactivo") || valor.equals("inactive") || valor.equals("no")
                || valor.equals("false") || valor.equals("0")) {
            return "inactivo";
        }
        return valor;
    }

    static int mostrarResultados(Sheet hoja, Row encabezados, Predicate<Row> filtro,
                                 DataFormatter formateador, FormulaEvaluator evaluador) {
        int encontrados = 0;
        for (int i = 1; i <= hoja.getLastRowNum(); i++) {
            Row fila = hoja.getRow(i);
            if (fila == null || (valor(fila, 0, formateador, evaluador).isEmpty()
                    && valor(fila, 1, formateador, evaluador).isEmpty())) {
                continue;
            }

            if (filtro.test(fila)) {
                encontrados++;
                System.out.println("\n--- Resultado " + encontrados + " ---");
                for (int j = 0; j < encabezados.getLastCellNum(); j++) {
                    String titulo = formateador.formatCellValue(encabezados.getCell(j));
                    System.out.println(titulo + ": " + valor(fila, j, formateador, evaluador));
                }
            }
        }
        return encontrados;
    }

    private static final class RecursoExcel {
        private final InputStream entrada;
        private final String descripcion;

        private RecursoExcel(InputStream entrada, String descripcion) {
            this.entrada = entrada;
            this.descripcion = descripcion;
        }
    }

    static RecursoExcel cargarArchivoExcel(String[] args) throws IOException {
        if (args.length > 0) {
            Path solicitado = Path.of(args[0]).toAbsolutePath().normalize();
            if (Files.isRegularFile(solicitado)) {
                return new RecursoExcel(new FileInputStream(solicitado.toFile()),
                        solicitado.toString());
            }
            throw new IOException("No se encontró el archivo indicado: " + solicitado);
        }

        Path directorioTrabajo = Path.of("").toAbsolutePath().normalize();
        for (String nombre : new String[]{"lab_3GM2.xlsx", "Reporte_Alumnos.xlsx"}) {
            Path candidato = directorioTrabajo.resolve(nombre);
            if (Files.isRegularFile(candidato)) {
                return new RecursoExcel(new FileInputStream(candidato.toFile()),
                        candidato.toString());
            }
        }

        try {
            URI codigo = BuscadorAlumnos.class.getProtectionDomain()
                    .getCodeSource().getLocation().toURI();
            Path origen = Path.of(codigo).toAbsolutePath().normalize();
            Path directorioJar = Files.isRegularFile(origen) ? origen.getParent() : origen;
            if (directorioJar != null) {
                for (String nombre : new String[]{"lab_3GM2.xlsx", "Reporte_Alumnos.xlsx"}) {
                    Path candidato = directorioJar.resolve(nombre);
                    if (Files.isRegularFile(candidato)) {
                        return new RecursoExcel(new FileInputStream(candidato.toFile()),
                                candidato.toString());
                    }
                }
            }
        } catch (URISyntaxException e) {
            throw new IOException("No se pudo localizar la ubicación del programa.", e);
        }

        InputStream incluido = BuscadorAlumnos.class.getResourceAsStream("/Reporte_Alumnos.xlsx");
        if (incluido != null) {
            return new RecursoExcel(incluido, "Reporte_Alumnos.xlsx (incluido en el programa)");
        }

        throw new IOException("No se encontró lab_3GM2.xlsx ni Reporte_Alumnos.xlsx. "
                + "Coloca uno junto al ejecutable o indica su ruta como primer argumento.");
    }

    public static void main(String[] args) {
        Scanner sc = new Scanner(System.in);
        RecursoExcel recurso;
        try {
            recurso = cargarArchivoExcel(args);
        } catch (IOException e) {
            System.err.println(e.getMessage());
            sc.close();
            return;
        }

        try (InputStream archivo = recurso.entrada;
             Workbook workbook = new XSSFWorkbook(archivo)) {
            String rutaArchivo = recurso.descripcion;
            Sheet hoja = workbook.getSheetAt(0);
            Row encabezados = hoja.getRow(0);
            if (encabezados == null) {
                System.err.println("El archivo no contiene encabezados para los alumnos.");
                sc.close();
                return;
            }

            DataFormatter formateador = new DataFormatter();
            FormulaEvaluator evaluador = workbook.getCreationHelper().createFormulaEvaluator();
            int columnaEdad = encontrarColumna(encabezados, formateador, "Edad");
            int columnaCarrera = encontrarColumna(encabezados, formateador, "Carrera");
            int columnaSemestre = encontrarColumna(encabezados, formateador, "Semestre");
            int columnaPromedio = encontrarColumna(encabezados, formateador, "Promedio");
            int columnaEstado = encontrarColumna(encabezados, formateador,
                    "Estado", "Estatus", "Status", "Situacion", "Activo", "Inactivo");

            System.out.println("Archivo cargado: " + rutaArchivo);
            System.out.println("Alumnos registrados: " + hoja.getLastRowNum());

            while (true) {
                System.out.println("\n===== BUSCADOR DE ALUMNOS =====");
                System.out.println("1. Buscar por boleta o nombre");
                System.out.println("2. Buscar promedio de excelencia (9 o más)");
                System.out.println("3. Buscar promedio regular (menor de 9)");
                System.out.println("4. Buscar por edad");
                System.out.println("5. Buscar por carrera");
                System.out.println("6. Buscar por estado (activo/inactivo)");
                System.out.println("7. Buscar por semestre");
                System.out.println("0. Salir");
                System.out.print("Elige una opción: ");
                String entrada = sc.nextLine().trim();

                if (entrada.equals("0")) {
                    break;
                }

                int opcion;
                try {
                    opcion = Integer.parseInt(entrada);
                } catch (NumberFormatException e) {
                    System.out.println("Opción no válida. Elige un número del 0 al 7.");
                    continue;
                }
                if (opcion < 1 || opcion > 7) {
                    System.out.println("Opción no válida. Elige un número del 0 al 7.");
                    continue;
                }

                int columna;
                String busqueda = "";
                String clave = "";
                switch (opcion) {
                    case 1 -> {
                        columna = -1;
                        System.out.print("Escribe una boleta o parte del nombre: ");
                        busqueda = sc.nextLine().trim();
                        clave = normalizar(busqueda);
                    }
                    case 2, 3 -> columna = columnaPromedio;
                    case 4 -> {
                        columna = columnaEdad;
                        System.out.print("Escribe la edad: ");
                        busqueda = sc.nextLine().trim();
                        clave = normalizar(busqueda);
                    }
                    case 5 -> {
                        columna = columnaCarrera;
                        System.out.print("Escribe la carrera o parte de ella: ");
                        busqueda = sc.nextLine().trim();
                        clave = normalizar(busqueda);
                    }
                    case 6 -> {
                        columna = columnaEstado;
                        System.out.print("Escribe activo o inactivo: ");
                        busqueda = sc.nextLine().trim();
                        clave = estadoNormalizado(busqueda);
                        if (!clave.equals("activo") && !clave.equals("inactivo")) {
                            System.out.println("Estado no válido. Escribe activo o inactivo.");
                            continue;
                        }
                    }
                    case 7 -> {
                        columna = columnaSemestre;
                        System.out.print("Escribe el semestre: ");
                        busqueda = sc.nextLine().trim();
                        clave = normalizar(busqueda);
                    }
                    default -> throw new IllegalStateException("Opción validada fuera de rango.");
                }

                if (opcion != 1 && columna < 0) {
                    String campo = switch (opcion) {
                        case 2, 3 -> "Promedio";
                        case 4 -> "Edad";
                        case 5 -> "Carrera";
                        case 6 -> "Estado";
                        case 7 -> "Semestre";
                        default -> "";
                    };
                    System.out.println("No se encontró la columna \"" + campo + "\" en el archivo.");
                    continue;
                }
                if ((opcion == 1 || opcion >= 4) && busqueda.isEmpty()) {
                    System.out.println("Escribe un valor para buscar.");
                    continue;
                }

                final String claveBusqueda = clave;
                final int opcionBusqueda = opcion;
                final int columnaBusqueda = columna;
                int encontrados = mostrarResultados(hoja, encabezados, fila -> {
                    if (opcionBusqueda == 1) {
                        return normalizar(valor(fila, 0, formateador, evaluador)).equals(claveBusqueda)
                                || normalizar(valor(fila, 1, formateador, evaluador)).contains(claveBusqueda);
                    }
                    if (opcionBusqueda == 2 || opcionBusqueda == 3) {
                        Double promedio = numero(valor(fila, columnaPromedio, formateador, evaluador));
                        return promedio != null && (opcionBusqueda == 2 ? promedio >= 9 : promedio < 9);
                    }
                    if (opcionBusqueda == 4 || opcionBusqueda == 7) {
                        return normalizar(valor(fila, columnaBusqueda, formateador, evaluador))
                                .equals(claveBusqueda);
                    }
                    if (opcionBusqueda == 5) {
                        return normalizar(valor(fila, columnaCarrera, formateador, evaluador))
                                .contains(claveBusqueda);
                    }
                    return estadoNormalizado(valor(fila, columnaEstado, formateador, evaluador))
                            .equals(claveBusqueda);
                }, formateador, evaluador);

                if (encontrados == 0) {
                    System.out.println("No se encontraron alumnos con ese criterio.");
                } else {
                    System.out.println("\nTotal de resultados: " + encontrados);
                }
            }

        } catch (IOException e) {
            System.err.println("No se pudo leer el archivo " + recurso.descripcion + ": " + e.getMessage());
        }

        sc.close();
    }
}