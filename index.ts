import * as XLSX from "xlsx";
import { Glob } from "bun";
import { join } from "node:path";

const CARPETA_ENTRADA = "./archivos";
const ARCHIVO_SALIDA = "CONSOLIDADO_FINAL.xlsx";

const ENCABEZADOS = [
    "Archivo",       // Viene de A8
    "Fecha",         // Viene de A12...
    "Periodo",       // Viene de B12...
    "Departamento",  // Viene de C12...
    "Movimiento",    // Viene de D12...
    "Comprobante",   // Viene de E12...
    "Ingreso",       // Viene de F12...
    "Egreso",        // Viene de G12...
    "Saldo"          // Viene de H12...
  ];

async function main() {
    console.time("Proceso completo");
    const datosFinales = [ENCABEZADOS];

    const glob = new Glob("*.{xls,xlsx}");
    console.log("🚀 Iniciando consolidación...");

    for await (const nombreArchivo of glob.scan(CARPETA_ENTRADA)) {
        if (nombreArchivo === ARCHIVO_SALIDA) continue;
        const ruta = join(CARPETA_ENTRADA, nombreArchivo);
        try {
            console.log(`📂 Procesando archivo: ${ruta}`);
            const buffer = await Bun.file(ruta).arrayBuffer();
            const wb = XLSX.read(buffer);
            if (!wb.SheetNames[0]) {
                console.error(`❌ No se encontró ninguna hoja en el archivo ${nombreArchivo}`);
                continue;
            }
            const hoja = wb.Sheets[wb.SheetNames[0]];
            if (!hoja) {
                console.error(`❌ No se encontró ninguna hoja en el archivo ${nombreArchivo}`);
                continue;
            }
            if (!hoja['!ref']) continue;

            const celdaTitulo = hoja["A8"];
            const tituloArchivo = celdaTitulo ? celdaTitulo.v : nombreArchivo;
            const rango = XLSX.utils.decode_range(hoja['!ref']);

            let filasDeEsteArchivo = [];

            for (let R = 11; R < rango.e.r; ++R) {
                const celdaA = hoja[XLSX.utils.encode_cell({c: 0, r: R})];
                if (!celdaA) continue;
                const filaNueva = [];
                filaNueva.push(tituloArchivo);
                for (let C = 0; C <= 7; ++C) {
                    const direccionCelda = XLSX.utils.encode_cell({c: C, r: R});
                    const celda = hoja[direccionCelda];
                    filaNueva.push(celda ? celda.v : null);
                }
                filasDeEsteArchivo.push(filaNueva);
            }

            if (filasDeEsteArchivo.length > 0) {
                // .pop() elimina el último elemento del array y lo devuelve (lo ignoramos)
                filasDeEsteArchivo.pop(); 
            }
    
            // 5. Agregamos lo que quedó al consolidado principal
            if (filasDeEsteArchivo.length > 0) {
                datosFinales.push(...filasDeEsteArchivo);
                console.log(`✅ ${nombreArchivo}: Agregadas ${filasDeEsteArchivo.length} filas.`);
            } else {
                console.log(`⚠️ ${nombreArchivo}: Se quedó sin filas tras eliminar la última.`);
            }

        } catch (error) {
            console.error(`❌ Error leyendo ${nombreArchivo}:`, error);
        }
    }

    const nuevaHoja = XLSX.utils.aoa_to_sheet(datosFinales);
    const nuevoLibro = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(nuevoLibro, nuevaHoja, "Consolidado");

    const salidaBuffer = XLSX.write(nuevoLibro, { type: "buffer", bookType: "xlsx" });
    await Bun.write(ARCHIVO_SALIDA, salidaBuffer);

    console.log(`\n🏁 ¡Terminado! Archivo guardado como: ${ARCHIVO_SALIDA}`);
    console.timeEnd("Proceso completo");
}

main()