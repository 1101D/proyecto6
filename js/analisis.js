/**
 * Lógica de análisis de datos: no toca la página, así se puede probar con Node.
 * Recibe filas (arreglo de arreglos, la primera fila son los encabezados) y
 * entrega perfiles de columnas, estadísticas, agrupaciones y conclusiones.
 */
const Analisis = (() => {
    const MAXIMO_FILAS = 5000;
    const MAXIMO_COLUMNAS = 20;
    const DIA_MS = 86400000;

    const MESES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
    const MESES_LARGOS = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
    const PALABRAS_MONEDA = /(monto|venta|ingreso|precio|costo|gasto|total|valor|sueldo|pago|\$|clp|pesos)/i;
    const PALABRAS_IDENTIFICADOR = /^(id|c[oó]digo|cod|rut|folio|n[°ºo]?\.?|n[uú]mero|sku)$/i;

    /** Convierte un valor de celda en número, fecha (Date), texto o null. */
    function convertirValor(valor) {
        if (valor === null || valor === undefined) {
            return null;
        }
        if (valor instanceof Date) {
            return isNaN(valor) ? null : normalizarFecha(valor);
        }
        if (typeof valor === 'number') {
            return Number.isFinite(valor) ? valor : null;
        }
        if (typeof valor === 'boolean') {
            return valor ? 'Sí' : 'No';
        }

        const texto = String(valor).trim();
        if (texto === '' || /^(n\/?a|-|—|null|s\/i)$/i.test(texto)) {
            return null;
        }

        const fecha = leerFecha(texto);
        if (fecha) {
            return fecha;
        }

        const numero = leerNumero(texto);
        return numero === null ? texto : numero;
    }

    /** Deja la fecha a mediodía local para que la zona horaria no la mueva de día. */
    function normalizarFecha(fecha) {
        const ajustada = new Date(fecha.getTime() + DIA_MS / 2);
        return new Date(ajustada.getFullYear(), ajustada.getMonth(), ajustada.getDate(), 12);
    }

    /** Acepta dd-mm-aaaa, dd/mm/aaaa y aaaa-mm-dd (formatos comunes en Chile). */
    function leerFecha(texto) {
        let partes = texto.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/);
        let anio, mes, dia;
        if (partes) {
            [, dia, mes, anio] = partes.map(Number);
        } else {
            partes = texto.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T].*)?$/);
            if (!partes) {
                return null;
            }
            [, anio, mes, dia] = partes.map(Number);
        }

        const fecha = new Date(anio, mes - 1, dia, 12);
        const esValida = fecha.getFullYear() === anio && fecha.getMonth() === mes - 1 && fecha.getDate() === dia;
        return esValida ? fecha : null;
    }

    /** Entiende "1.234.567", "1234,5", "$ 12.990", "45%" y números normales. */
    function leerNumero(texto) {
        let limpio = texto.replace(/[$\s]/g, '').replace(/^CLP/i, '');
        const esPorcentaje = limpio.endsWith('%');
        if (esPorcentaje) {
            limpio = limpio.slice(0, -1);
        }

        if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(limpio)) {
            limpio = limpio.replace(/\./g, '').replace(',', '.');
        } else if (/^-?\d+,\d+$/.test(limpio)) {
            limpio = limpio.replace(',', '.');
        } else if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(limpio)) {
            limpio = limpio.replace(/,/g, '');
        } else if (!/^-?\d+(\.\d+)?$/.test(limpio)) {
            return null;
        }

        const numero = Number(limpio);
        return Number.isFinite(numero) ? numero : null;
    }

    /**
     * Arma la tabla: encabezados únicos, valores convertidos y sin filas ni columnas vacías.
     * @returns {{columnas: string[], filas: Array<Array<number|Date|string|null>>, filasOmitidas: number, columnasOmitidas: number}}
     */
    function prepararTabla(filasCrudas) {
        const filas = (filasCrudas || []).filter(fila => Array.isArray(fila) && fila.some(celdaConContenido));
        if (filas.length < 2) {
            throw new Error('El archivo necesita una fila de encabezados y al menos una fila de datos.');
        }

        const anchoTotal = Math.max(...filas.map(fila => fila.length));
        const columnasConDatos = [];
        for (let i = 0; i < anchoTotal; i++) {
            if (filas.some(fila => celdaConContenido(fila[i]))) {
                columnasConDatos.push(i);
            }
        }

        const indices = columnasConDatos.slice(0, MAXIMO_COLUMNAS);
        const vistos = new Map();
        const columnas = indices.map((indice, posicion) => {
            let nombre = String(filas[0][indice] ?? '').trim() || `Columna ${posicion + 1}`;
            const repeticiones = vistos.get(nombre) || 0;
            vistos.set(nombre, repeticiones + 1);
            return repeticiones ? `${nombre} (${repeticiones + 1})` : nombre;
        });

        const datos = filas.slice(1);
        return {
            columnas,
            filas: datos.slice(0, MAXIMO_FILAS).map(fila => indices.map(indice => convertirValor(fila[indice]))),
            filasOmitidas: Math.max(0, datos.length - MAXIMO_FILAS),
            columnasOmitidas: columnasConDatos.length - indices.length,
        };
    }

    function celdaConContenido(valor) {
        return valor !== null && valor !== undefined && String(valor).trim() !== '';
    }

    /**
     * Decide el tipo de cada columna: numero, fecha, categoria, texto o identificador.
     * @returns {Array<{indice: number, nombre: string, tipo: string, vacios: number, unicos: number, invalidos: number, moneda: boolean}>}
     */
    function perfilarColumnas(tabla) {
        return tabla.columnas.map((nombre, indice) => {
            const valores = tabla.filas.map(fila => fila[indice]);
            const presentes = valores.filter(valor => valor !== null);
            const numeros = presentes.filter(valor => typeof valor === 'number').length;
            const fechas = presentes.filter(valor => valor instanceof Date).length;
            const unicos = new Set(presentes.map(clave)).size;
            const total = presentes.length || 1;

            let tipo = 'texto';
            let invalidos = 0;
            if (fechas / total >= 0.8) {
                tipo = 'fecha';
                invalidos = presentes.length - fechas;
            } else if (numeros / total >= 0.8) {
                tipo = PALABRAS_IDENTIFICADOR.test(nombre.trim()) ? 'identificador' : 'numero';
                invalidos = presentes.length - numeros;
            } else if (unicos <= 30 && unicos < Math.max(2, presentes.length * 0.6)) {
                tipo = 'categoria';
            }

            return {
                indice,
                nombre,
                tipo,
                vacios: valores.length - presentes.length,
                unicos,
                invalidos,
                moneda: tipo === 'numero' && PALABRAS_MONEDA.test(nombre),
            };
        });
    }

    function clave(valor) {
        return valor instanceof Date ? valor.toDateString() : String(valor).toLowerCase();
    }

    /** Propone qué columnas usar para el informe. */
    function elegirColumnas(perfiles) {
        const numericas = perfiles.filter(perfil => perfil.tipo === 'numero');
        const categorias = perfiles.filter(perfil => perfil.tipo === 'categoria' && perfil.unicos > 1);
        return {
            metrica: (numericas.find(perfil => perfil.moneda) || numericas[numericas.length - 1])?.indice ?? null,
            fecha: perfiles.find(perfil => perfil.tipo === 'fecha')?.indice ?? null,
            categoria: categorias[0]?.indice ?? null,
        };
    }

    function numerosDe(tabla, indice) {
        return tabla.filas.map(fila => fila[indice]).filter(valor => typeof valor === 'number');
    }

    /** Estadísticas descriptivas. Los atípicos usan el método IQR (1,5 veces el rango intercuartil). */
    function estadisticas(valores) {
        if (!valores.length) {
            return null;
        }
        const ordenados = [...valores].sort((a, b) => a - b);
        const suma = ordenados.reduce((total, valor) => total + valor, 0);
        const promedio = suma / ordenados.length;
        const varianza = ordenados.length > 1
            ? ordenados.reduce((total, valor) => total + (valor - promedio) ** 2, 0) / (ordenados.length - 1)
            : 0;
        const q1 = percentil(ordenados, 0.25);
        const q3 = percentil(ordenados, 0.75);
        const rango = q3 - q1;
        const limiteInferior = q1 - 1.5 * rango;
        const limiteSuperior = q3 + 1.5 * rango;

        return {
            conteo: ordenados.length,
            suma,
            minimo: ordenados[0],
            maximo: ordenados[ordenados.length - 1],
            promedio,
            mediana: percentil(ordenados, 0.5),
            desviacion: Math.sqrt(varianza),
            q1,
            q3,
            atipicos: ordenados.filter(valor => valor < limiteInferior || valor > limiteSuperior),
        };
    }

    function percentil(ordenados, p) {
        const posicion = (ordenados.length - 1) * p;
        const base = Math.floor(posicion);
        const resto = posicion - base;
        return ordenados[base + 1] !== undefined
            ? ordenados[base] + resto * (ordenados[base + 1] - ordenados[base])
            : ordenados[base];
    }

    /**
     * Suma la métrica por día, mes o año según cuánto tiempo cubren los datos.
     * Sin métrica cuenta registros.
     * @returns {{periodo: string, puntos: Array<{etiqueta: string, etiquetaLarga: string, valor: number}>}}
     */
    function agruparPorPeriodo(tabla, indiceFecha, indiceMetrica) {
        const pares = tabla.filas
            .filter(fila => fila[indiceFecha] instanceof Date && (indiceMetrica === null || typeof fila[indiceMetrica] === 'number'))
            .map(fila => [fila[indiceFecha], indiceMetrica === null ? 1 : fila[indiceMetrica]]);
        if (!pares.length) {
            return { periodo: 'mes', puntos: [] };
        }

        const tiempos = pares.map(([fecha]) => fecha.getTime());
        const dias = (Math.max(...tiempos) - Math.min(...tiempos)) / DIA_MS;
        const periodo = dias <= 62 ? 'día' : dias <= 3 * 366 ? 'mes' : 'año';

        const inicioDe = fecha => periodo === 'día'
            ? new Date(fecha.getFullYear(), fecha.getMonth(), fecha.getDate())
            : periodo === 'mes'
                ? new Date(fecha.getFullYear(), fecha.getMonth(), 1)
                : new Date(fecha.getFullYear(), 0, 1);
        const siguiente = fecha => periodo === 'día'
            ? new Date(fecha.getFullYear(), fecha.getMonth(), fecha.getDate() + 1)
            : periodo === 'mes'
                ? new Date(fecha.getFullYear(), fecha.getMonth() + 1, 1)
                : new Date(fecha.getFullYear() + 1, 0, 1);

        const grupos = new Map();
        for (const [fecha, valor] of pares) {
            const llave = inicioDe(fecha).getTime();
            grupos.set(llave, (grupos.get(llave) || 0) + valor);
        }

        // Los periodos sin datos se muestran en 0 para que el gráfico no los salte.
        const puntos = [];
        const ultimo = inicioDe(new Date(Math.max(...tiempos)));
        for (let fecha = inicioDe(new Date(Math.min(...tiempos))); fecha <= ultimo; fecha = siguiente(fecha)) {
            puntos.push({ ...etiquetasDePeriodo(fecha, periodo), valor: grupos.get(fecha.getTime()) || 0 });
        }

        return { periodo, puntos };
    }

    function etiquetasDePeriodo(fecha, periodo) {
        const anio = fecha.getFullYear();
        if (periodo === 'año') {
            return { etiqueta: String(anio), etiquetaLarga: String(anio) };
        }
        if (periodo === 'mes') {
            return { etiqueta: `${MESES[fecha.getMonth()]} ${String(anio).slice(2)}`, etiquetaLarga: `${MESES_LARGOS[fecha.getMonth()]} ${anio}` };
        }
        const dia = String(fecha.getDate()).padStart(2, '0');
        const mes = String(fecha.getMonth() + 1).padStart(2, '0');
        return { etiqueta: `${dia}-${mes}`, etiquetaLarga: `${fecha.getDate()} de ${MESES_LARGOS[fecha.getMonth()]}` };
    }

    /**
     * Suma la métrica por categoría, de mayor a menor. Pasado el límite junta el resto en "Otros".
     * @returns {Array<{etiqueta: string, valor: number}>}
     */
    function agruparPorCategoria(tabla, indiceCategoria, indiceMetrica, limite = 8) {
        const grupos = new Map();
        for (const fila of tabla.filas) {
            const categoria = fila[indiceCategoria];
            if (categoria === null || (indiceMetrica !== null && typeof fila[indiceMetrica] !== 'number')) {
                continue;
            }
            const etiqueta = categoria instanceof Date ? categoria.toLocaleDateString('es-CL') : String(categoria);
            grupos.set(etiqueta, (grupos.get(etiqueta) || 0) + (indiceMetrica === null ? 1 : fila[indiceMetrica]));
        }

        const ordenados = [...grupos.entries()]
            .map(([etiqueta, valor]) => ({ etiqueta, valor }))
            .sort((a, b) => b.valor - a.valor);
        if (ordenados.length <= limite) {
            return ordenados;
        }

        const otros = ordenados.slice(limite - 1).reduce((total, grupo) => total + grupo.valor, 0);
        return [...ordenados.slice(0, limite - 1), { etiqueta: 'Otros', valor: otros }];
    }

    /** Cuenta cuántos valores caen en cada tramo, para el gráfico de distribución. */
    function histograma(valores, tramos = 10) {
        if (!valores.length) {
            return [];
        }
        const minimo = Math.min(...valores);
        const maximo = Math.max(...valores);
        if (minimo === maximo) {
            return [{ desde: minimo, hasta: maximo, cantidad: valores.length }];
        }

        const cantidadDeTramos = Math.min(tramos, Math.max(3, Math.ceil(Math.sqrt(valores.length))));
        const ancho = (maximo - minimo) / cantidadDeTramos;
        const resultado = Array.from({ length: cantidadDeTramos }, (_, i) => ({
            desde: minimo + i * ancho,
            hasta: minimo + (i + 1) * ancho,
            cantidad: 0,
        }));
        for (const valor of valores) {
            resultado[Math.min(cantidadDeTramos - 1, Math.floor((valor - minimo) / ancho))].cantidad++;
        }
        return resultado;
    }

    /** Revisa la calidad de los datos: vacíos, duplicados, valores inválidos y atípicos. */
    function revisarCalidad(tabla, perfiles) {
        const totalCeldas = tabla.filas.length * tabla.columnas.length;
        const celdasVacias = perfiles.reduce((total, perfil) => total + perfil.vacios, 0);
        const firmas = new Set();
        let duplicadas = 0;
        for (const fila of tabla.filas) {
            const firma = JSON.stringify(fila.map(valor => valor instanceof Date ? valor.getTime() : valor));
            if (firmas.has(firma)) {
                duplicadas++;
            } else {
                firmas.add(firma);
            }
        }

        const observaciones = [];
        for (const perfil of perfiles) {
            if (perfil.vacios) {
                observaciones.push({ nivel: 'aviso', texto: `«${perfil.nombre}» tiene ${perfil.vacios} celda(s) vacía(s).` });
            }
            if (perfil.invalidos) {
                const esperado = perfil.tipo === 'fecha' ? 'fechas' : 'números';
                observaciones.push({ nivel: 'error', texto: `«${perfil.nombre}» tiene ${perfil.invalidos} valor(es) que no son ${esperado}; no se usaron en los cálculos.` });
            }
            if (perfil.tipo === 'numero') {
                const resumen = estadisticas(numerosDe(tabla, perfil.indice));
                if (resumen && resumen.atipicos.length) {
                    const rango = resumen.q3 - resumen.q1;
                    const inferior = resumen.q1 - 1.5 * rango;
                    const superior = resumen.q3 + 1.5 * rango;
                    const limites = inferior < resumen.minimo
                        ? `mayores a ${formatear(superior, perfil.moneda)}`
                        : superior > resumen.maximo
                            ? `menores a ${formatear(inferior, perfil.moneda)}`
                            : `fuera de ${formatear(inferior, perfil.moneda)} – ${formatear(superior, perfil.moneda)}`;
                    observaciones.push({ nivel: 'aviso', texto: `«${perfil.nombre}» tiene ${resumen.atipicos.length} valor(es) atípico(s) (${limites}).` });
                }
            }
        }
        if (duplicadas) {
            observaciones.push({ nivel: 'aviso', texto: `Hay ${duplicadas} fila(s) repetida(s) exactamente igual.` });
        }
        if (tabla.filasOmitidas) {
            observaciones.push({ nivel: 'aviso', texto: `Se analizaron las primeras ${MAXIMO_FILAS} filas; ${tabla.filasOmitidas} quedaron fuera.` });
        }
        if (tabla.columnasOmitidas) {
            observaciones.push({ nivel: 'aviso', texto: `Se analizaron las primeras ${MAXIMO_COLUMNAS} columnas; ${tabla.columnasOmitidas} quedaron fuera.` });
        }
        if (!observaciones.length) {
            observaciones.push({ nivel: 'ok', texto: 'No se encontraron problemas: sin celdas vacías, duplicados ni valores atípicos.' });
        }

        return {
            totalCeldas,
            celdasVacias,
            porcentajeVacias: totalCeldas ? (celdasVacias / totalCeldas) * 100 : 0,
            duplicadas,
            observaciones,
        };
    }

    /**
     * Escribe las conclusiones del informe ejecutivo en frases simples.
     * @param {{nombreMetrica: string|null, moneda: boolean, resumen: object|null, serie: object|null, categorias: Array|null, nombreCategoria: string|null, registros: number}} datos
     */
    function conclusiones({ nombreMetrica, moneda, resumen, serie, categorias, nombreCategoria, registros }) {
        const frases = [];
        const medida = nombreMetrica ? nombreMetrica.toLowerCase() : 'registros';
        const valor = numero => nombreMetrica ? formatear(numero, moneda) : `${formatear(numero)} registros`;

        if (resumen) {
            frases.push(`El total de ${medida} es ${formatear(resumen.suma, moneda)} en ${formatear(registros)} registros, con un promedio de ${formatear(resumen.promedio, moneda)} por registro.`);
        } else {
            frases.push(`El archivo tiene ${formatear(registros)} registros.`);
        }

        if (serie && serie.puntos.length >= 2) {
            const puntos = serie.puntos;
            const primero = puntos[0];
            const ultimo = puntos[puntos.length - 1];
            if (primero.valor !== 0) {
                const cambio = ((ultimo.valor - primero.valor) / Math.abs(primero.valor)) * 100;
                const direccion = Math.abs(cambio) < 1 ? 'se mantuvo estable' : cambio > 0 ? `subió un ${formatearPorcentaje(cambio)}` : `bajó un ${formatearPorcentaje(-cambio)}`;
                frases.push(`Entre ${primero.etiquetaLarga} y ${ultimo.etiquetaLarga}, ${medida} ${direccion} (de ${valor(primero.valor)} a ${valor(ultimo.valor)}).`);
            }
            const mejor = puntos.reduce((a, b) => (b.valor > a.valor ? b : a));
            const peor = puntos.reduce((a, b) => (b.valor < a.valor ? b : a));
            frases.push(`El mejor ${serie.periodo} fue ${mejor.etiquetaLarga} con ${valor(mejor.valor)}; el más bajo, ${peor.etiquetaLarga} con ${valor(peor.valor)}.`);
        }

        if (categorias && categorias.length >= 2) {
            const total = categorias.reduce((suma, grupo) => suma + grupo.valor, 0);
            if (total > 0) {
                const lider = categorias[0];
                frases.push(`En ${nombreCategoria.toLowerCase()}, «${lider.etiqueta}» lidera con el ${formatearPorcentaje((lider.valor / total) * 100)} del total.`);
                const reales = categorias.filter(grupo => grupo.etiqueta !== 'Otros');
                if (reales.length > 3) {
                    const tresPrimeros = reales.slice(0, 3).reduce((suma, grupo) => suma + grupo.valor, 0);
                    frases.push(`Las 3 principales concentran el ${formatearPorcentaje((tresPrimeros / total) * 100)} del total.`);
                }
            }
        }

        if (resumen && resumen.atipicos.length) {
            frases.push(`Hay ${resumen.atipicos.length} valor(es) fuera de lo normal en ${medida}; conviene revisarlos (ver informe técnico).`);
        }

        return frases;
    }

    function formatear(numero, moneda = false) {
        if (numero === null || numero === undefined || !Number.isFinite(numero)) {
            return '—';
        }
        const decimales = Math.abs(numero) >= 100 || Number.isInteger(numero) ? 0 : 2;
        const texto = new Intl.NumberFormat('es-CL', { maximumFractionDigits: decimales }).format(numero);
        return moneda ? (numero < 0 ? `-$${texto.slice(1)}` : `$${texto}`) : texto;
    }

    function formatearPorcentaje(numero) {
        return `${new Intl.NumberFormat('es-CL', { maximumFractionDigits: 1 }).format(numero)}%`;
    }

    function formatearFecha(fecha) {
        return `${String(fecha.getDate()).padStart(2, '0')}-${String(fecha.getMonth() + 1).padStart(2, '0')}-${fecha.getFullYear()}`;
    }

    return {
        MAXIMO_FILAS,
        MAXIMO_COLUMNAS,
        convertirValor,
        prepararTabla,
        perfilarColumnas,
        elegirColumnas,
        numerosDe,
        estadisticas,
        agruparPorPeriodo,
        agruparPorCategoria,
        histograma,
        revisarCalidad,
        conclusiones,
        formatear,
        formatearPorcentaje,
        formatearFecha,
    };
})();

if (typeof module !== 'undefined') {
    module.exports = Analisis;
}
