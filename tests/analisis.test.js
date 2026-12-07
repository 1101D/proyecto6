// Ejecutar con: node --test tests/
const { test } = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const A = require('../js/analisis.js');
const Ejemplo = require('../js/ejemplo.js');
const XLSX = require(path.join(__dirname, '..', 'vendor', 'xlsx.full.min.js'));

test('convierte números chilenos, montos y porcentajes', () => {
    assert.equal(A.convertirValor('1.234.567'), 1234567);
    assert.equal(A.convertirValor('$ 12.990'), 12990);
    assert.equal(A.convertirValor('2500,5'), 2500.5);
    assert.equal(A.convertirValor('1,234.5'), 1234.5);
    assert.equal(A.convertirValor('45%'), 45);
    assert.equal(A.convertirValor('3.5'), 3.5);
    assert.equal(A.convertirValor('Ropa'), 'Ropa');
    assert.equal(A.convertirValor('  '), null);
    assert.equal(A.convertirValor('N/A'), null);
});

test('convierte fechas dd-mm-aaaa, dd/mm/aaaa y aaaa-mm-dd', () => {
    for (const texto of ['05-03-2026', '05/03/2026', '2026-03-05']) {
        const fecha = A.convertirValor(texto);
        assert.ok(fecha instanceof Date, texto);
        assert.deepEqual([fecha.getFullYear(), fecha.getMonth(), fecha.getDate()], [2026, 2, 5]);
    }
    assert.equal(A.convertirValor('31-02-2026'), '31-02-2026');
});

test('una fecha de Excel a medianoche no cambia de día', () => {
    const fecha = A.convertirValor(new Date(2026, 0, 15, 0, 0));
    assert.deepEqual([fecha.getFullYear(), fecha.getMonth(), fecha.getDate()], [2026, 0, 15]);
});

test('prepara la tabla: quita columnas vacías y repite nombres sin chocar', () => {
    const tabla = A.prepararTabla([
        ['Venta', null, 'Venta', ''],
        ['10', null, 5, null],
        [null, null, null, null],
        ['20', null, 7, null],
    ]);
    assert.deepEqual(tabla.columnas, ['Venta', 'Venta (2)']);
    assert.deepEqual(tabla.filas, [[10, 5], [20, 7]]);
});

test('rechaza un archivo sin filas de datos', () => {
    assert.throws(() => A.prepararTabla([['Solo encabezado']]), /al menos una fila de datos/);
});

test('detecta los tipos de columna y elige qué graficar', () => {
    const tabla = A.prepararTabla(Ejemplo.filas());
    const perfiles = A.perfilarColumnas(tabla);
    assert.deepEqual(perfiles.map(perfil => perfil.tipo), ['fecha', 'categoria', 'categoria', 'numero', 'numero']);
    assert.equal(perfiles[4].moneda, true);
    assert.equal(perfiles[3].moneda, false);
    assert.deepEqual(A.elegirColumnas(perfiles), { metrica: 4, fecha: 0, categoria: 1 });
});

test('una columna llamada ID no se trata como valor a sumar', () => {
    const perfiles = A.perfilarColumnas(A.prepararTabla([['ID', 'Monto'], [1, 100], [2, 200], [3, 300]]));
    assert.equal(perfiles[0].tipo, 'identificador');
    assert.equal(A.elegirColumnas(perfiles).metrica, 1);
});

test('calcula estadísticas y atípicos', () => {
    const resumen = A.estadisticas([1, 2, 3, 4, 100]);
    assert.equal(resumen.suma, 110);
    assert.equal(resumen.promedio, 22);
    assert.equal(resumen.mediana, 3);
    assert.equal(resumen.q1, 2);
    assert.equal(resumen.q3, 4);
    assert.deepEqual(resumen.atipicos, [100]);
    assert.ok(Math.abs(resumen.desviacion - 43.6) < 0.1);
    assert.equal(A.estadisticas([]), null);
});

test('agrupa por mes, o por día si el rango es corto', () => {
    const tabla = A.prepararTabla([
        ['Fecha', 'Venta'],
        ['15-01-2026', 100], ['20-01-2026', 50], ['03-04-2026', 30], ['10-02-2026', 20],
    ]);
    const serie = A.agruparPorPeriodo(tabla, 0, 1);
    assert.equal(serie.periodo, 'mes');
    assert.deepEqual(serie.puntos.map(punto => [punto.etiqueta, punto.valor]), [['ene 26', 150], ['feb 26', 20], ['mar 26', 0], ['abr 26', 30]]);
    assert.equal(serie.puntos[0].etiquetaLarga, 'enero 2026');

    const corta = A.agruparPorPeriodo(A.prepararTabla([['Fecha'], ['01-01-2026'], ['01-01-2026'], ['02-01-2026']]), 0, null);
    assert.equal(corta.periodo, 'día');
    assert.deepEqual(corta.puntos.map(punto => punto.valor), [2, 1]);
});

test('agrupa por categoría de mayor a menor y junta el resto en "Otros"', () => {
    const filas = [['Cat', 'Monto'], ...'ABCDEFGHIJ'.split('').map((letra, i) => [letra, (i + 1) * 10])];
    const grupos = A.agruparPorCategoria(A.prepararTabla(filas), 0, 1, 4);
    assert.deepEqual(grupos.map(grupo => grupo.etiqueta), ['J', 'I', 'H', 'Otros']);
    assert.equal(grupos[3].valor, 10 + 20 + 30 + 40 + 50 + 60 + 70);
});

test('el histograma reparte todos los valores', () => {
    const valores = Array.from({ length: 50 }, (_, i) => i);
    const tramos = A.histograma(valores);
    assert.equal(tramos.reduce((suma, tramo) => suma + tramo.cantidad, 0), 50);
    assert.deepEqual(A.histograma([5, 5]), [{ desde: 5, hasta: 5, cantidad: 2 }]);
});

test('la revisión de calidad encuentra vacíos, inválidos, duplicados y atípicos', () => {
    const tabla = A.prepararTabla([
        ['Producto', 'Monto'],
        ['A', 10], ['A', 10], ['B', 'sin dato'], ['C', 12], ['D', 11], ['E', 13], ['F', 9999], [null, 12],
    ]);
    const calidad = A.revisarCalidad(tabla, A.perfilarColumnas(tabla));
    const textos = calidad.observaciones.map(obs => obs.texto).join('\n');
    assert.equal(calidad.duplicadas, 1);
    assert.match(textos, /«Producto» tiene 1 celda/);
    assert.match(textos, /«Monto» tiene 1 valor\(es\) que no son números/);
    assert.match(textos, /«Monto» tiene 1 valor\(es\) atípico/);
});

test('las conclusiones del ejemplo hablan de tendencia, mejor mes y categoría líder', () => {
    const tabla = A.prepararTabla(Ejemplo.filas());
    const valores = A.numerosDe(tabla, 4);
    const frases = A.conclusiones({
        nombreMetrica: 'Venta',
        moneda: true,
        resumen: A.estadisticas(valores),
        serie: A.agruparPorPeriodo(tabla, 0, 4),
        categorias: A.agruparPorCategoria(tabla, 1, 4),
        nombreCategoria: 'Categoría',
        registros: tabla.filas.length,
    });
    const texto = frases.join('\n');
    assert.match(texto, /^El total de venta es \$[\d.]+ en \d+ registros/);
    assert.match(texto, /Entre enero 2026 y diciembre 2026, venta subió un/);
    assert.match(texto, /El mejor mes fue diciembre 2026/);
    assert.match(texto, /«Electrónica» lidera con el/);
    assert.match(texto, /valor\(es\) fuera de lo normal/);
});

test('formatea montos y números al estilo chileno', () => {
    assert.equal(A.formatear(1234567, true), '$1.234.567');
    assert.equal(A.formatear(-500, true), '-$500');
    assert.equal(A.formatear(3.456), '3,46');
    assert.equal(A.formatearPorcentaje(18.44), '18,4%');
});

test('el Excel de ejemplo se lee de vuelta con las mismas fechas y montos', () => {
    const filas = Ejemplo.filas();
    const hoja = XLSX.utils.aoa_to_sheet(filas, { cellDates: true, dateNF: 'dd-mm-yyyy' });
    const libro = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(libro, hoja, 'Ventas');
    const leido = XLSX.read(XLSX.write(libro, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer', cellDates: true });
    const tabla = A.prepararTabla(XLSX.utils.sheet_to_json(leido.Sheets.Ventas, { header: 1, raw: true, defval: null }));
    const original = A.prepararTabla(filas);
    assert.equal(tabla.filas.length, original.filas.length);
    assert.equal(A.formatearFecha(tabla.filas[0][0]), A.formatearFecha(original.filas[0][0]));
    assert.deepEqual(A.numerosDe(tabla, 4), A.numerosDe(original, 4));
});

test('un CSV con punto y coma y números chilenos se lee bien', () => {
    const csv = 'Fecha;Categoría;Monto\n05-03-2026;Ropa;1.234\n06-03-2026;Hogar;2.500\n';
    const libro = XLSX.read(csv, { type: 'string', raw: true });
    const tabla = A.prepararTabla(XLSX.utils.sheet_to_json(libro.Sheets[libro.SheetNames[0]], { header: 1, raw: true, defval: null }));
    assert.deepEqual(tabla.columnas, ['Fecha', 'Categoría', 'Monto']);
    assert.deepEqual(A.numerosDe(tabla, 2), [1234, 2500]);
    assert.ok(tabla.filas[0][0] instanceof Date);
});
