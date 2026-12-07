/**
 * Datos de ejemplo inventados: ventas de una tienda durante 2026.
 * Siempre salen iguales (generador con semilla fija) e incluyen a propósito
 * un par de celdas vacías y un valor atípico para que el informe técnico los detecte.
 */
const Ejemplo = (() => {
    const CATEGORIAS = [
        { nombre: 'Electrónica', precio: 54990, peso: 3 },
        { nombre: 'Hogar', precio: 24990, peso: 4 },
        { nombre: 'Ropa', precio: 15990, peso: 5 },
        { nombre: 'Deportes', precio: 32990, peso: 2 },
        { nombre: 'Juguetes', precio: 12990, peso: 2 },
        { nombre: 'Librería', precio: 6990, peso: 2 },
    ];
    const REGIONES = ['Metropolitana', 'Valparaíso', 'Biobío', 'Antofagasta', 'Los Lagos'];
    const TEMPORADA = [0.9, 0.85, 0.95, 0.95, 1.05, 1.0, 1.0, 1.05, 1.1, 1.1, 1.2, 1.4];

    function generador(semilla) {
        let estado = semilla;
        return () => {
            estado = (estado * 1664525 + 1013904223) % 4294967296;
            return estado / 4294967296;
        };
    }

    function elegirPonderado(azar, opciones) {
        const total = opciones.reduce((suma, opcion) => suma + opcion.peso, 0);
        let punto = azar() * total;
        for (const opcion of opciones) {
            punto -= opcion.peso;
            if (punto <= 0) {
                return opcion;
            }
        }
        return opciones[opciones.length - 1];
    }

    /** @returns {Array<Array<Date|string|number|null>>} filas con encabezados */
    function filas() {
        const azar = generador(2026);
        const resultado = [['Fecha', 'Categoría', 'Región', 'Unidades', 'Venta']];

        for (let mes = 0; mes < 12; mes++) {
            const ventasDelMes = Math.round(22 * TEMPORADA[mes] * (1 + mes * 0.02));
            for (let i = 0; i < ventasDelMes; i++) {
                const dia = 1 + Math.floor(azar() * 28);
                const categoria = elegirPonderado(azar, CATEGORIAS);
                const region = REGIONES[Math.min(REGIONES.length - 1, Math.floor(azar() ** 1.6 * REGIONES.length))];
                const unidades = 1 + Math.floor(azar() * 4 * TEMPORADA[mes]);
                const descuento = azar() < 0.2 ? 0.9 : 1;
                const venta = Math.round((categoria.precio * unidades * descuento) / 10) * 10;
                resultado.push([new Date(2026, mes, dia, 12), categoria.nombre, region, unidades, venta]);
            }
        }

        const datos = resultado.slice(1).sort((a, b) => a[0] - b[0]);
        datos[17][2] = null;
        datos[140][3] = null;
        datos[200][4] = 1349900;

        return [resultado[0], ...datos];
    }

    /** Descarga el ejemplo como Excel real, con formatos de fecha y moneda. */
    function descargar() {
        const hoja = XLSX.utils.aoa_to_sheet(filas(), { cellDates: true, dateNF: 'dd-mm-yyyy' });
        hoja['!cols'] = [{ wch: 12 }, { wch: 14 }, { wch: 15 }, { wch: 10 }, { wch: 12 }];
        const rango = XLSX.utils.decode_range(hoja['!ref']);
        for (let fila = 1; fila <= rango.e.r; fila++) {
            const celda = hoja[XLSX.utils.encode_cell({ r: fila, c: 4 })];
            if (celda) {
                celda.z = '"$"#,##0';
            }
        }
        const libro = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(libro, hoja, 'Ventas');
        XLSX.writeFile(libro, 'ventas_2026.xlsx');
    }

    return { filas, descargar };
})();

if (typeof module !== 'undefined') {
    module.exports = Ejemplo;
}
