/**
 * Interfaz: lee el archivo con SheetJS, arma los informes y dibuja los gráficos con ECharts.
 * Todo ocurre en el navegador; el archivo nunca se envía a un servidor.
 */
(() => {
    const TAMANO_MAXIMO = 10 * 1024 * 1024;
    const COLORES = ['#2563eb', '#0ea5e9', '#14b8a6', '#f59e0b', '#ef4444', '#8b5cf6', '#ec4899', '#64748b'];
    const A = Analisis;

    const $ = selector => document.querySelector(selector);
    const elementos = {
        inicio: $('#inicio'),
        panel: $('#panel'),
        zonaCarga: $('#zona-carga'),
        archivo: $('#archivo'),
        error: $('#error'),
        informe: $('#informe'),
        nombreArchivo: $('#nombre-archivo'),
        campoHoja: $('#campo-hoja'),
        hoja: $('#hoja'),
        metrica: $('#sel-metrica'),
        fecha: $('#sel-fecha'),
        categoria: $('#sel-categoria'),
        pestanas: document.querySelectorAll('.pestana'),
    };

    /** Estado actual de la página. */
    const estado = {
        nombreArchivo: '',
        libro: null,
        hoja: '',
        tabla: null,
        perfiles: [],
        seleccion: { metrica: null, fecha: null, categoria: null },
        tipo: 'ejecutivo',
        graficos: [],
    };

    /* ---------- Carga del archivo ---------- */

    elementos.archivo.addEventListener('change', () => {
        if (elementos.archivo.files[0]) {
            cargarArchivo(elementos.archivo.files[0]);
        }
        elementos.archivo.value = '';
    });

    ['dragenter', 'dragover'].forEach(evento => elementos.zonaCarga.addEventListener(evento, e => {
        e.preventDefault();
        elementos.zonaCarga.classList.add('zona-carga--activa');
    }));
    ['dragleave', 'drop'].forEach(evento => elementos.zonaCarga.addEventListener(evento, e => {
        e.preventDefault();
        elementos.zonaCarga.classList.remove('zona-carga--activa');
    }));
    elementos.zonaCarga.addEventListener('drop', e => {
        if (e.dataTransfer.files[0]) {
            cargarArchivo(e.dataTransfer.files[0]);
        }
    });

    $('#usar-ejemplo').addEventListener('click', () => {
        estado.nombreArchivo = 'ventas_2026.xlsx';
        estado.libro = null;
        mostrarTabla(Ejemplo.filas(), ['Ventas']);
    });
    $('#descargar-ejemplo').addEventListener('click', () => Ejemplo.descargar());
    $('#otro-archivo').addEventListener('click', volverAlInicio);

    async function cargarArchivo(archivo) {
        ocultarError();
        if (!/\.(xlsx|xlsm|xls|ods|csv)$/i.test(archivo.name)) {
            return mostrarError('Ese tipo de archivo no se puede leer. Usa Excel (.xlsx, .xls), .ods o .csv.');
        }
        if (archivo.size > TAMANO_MAXIMO) {
            return mostrarError('El archivo pesa más de 10 MB. Prueba con una versión más pequeña.');
        }

        try {
            const libro = /\.csv$/i.test(archivo.name)
                ? XLSX.read(await leerTextoCsv(archivo), { type: 'string', raw: true })
                : XLSX.read(await archivo.arrayBuffer(), { type: 'array', cellDates: true });

            const hojas = libro.SheetNames.filter(nombre => filasDeHoja(libro, nombre).length >= 2);
            if (!hojas.length) {
                return mostrarError('El archivo está vacío o no tiene filas de datos bajo los encabezados.');
            }
            estado.nombreArchivo = archivo.name;
            estado.libro = libro;
            mostrarTabla(filasDeHoja(libro, hojas[0]), hojas);
        } catch (error) {
            console.error(error);
            mostrarError('No se pudo leer el archivo. Revisa que no esté dañado ni protegido con contraseña.');
        }
    }

    /** Los CSV de Excel en Windows suelen venir en Windows-1252: si UTF-8 falla, se usa esa. */
    async function leerTextoCsv(archivo) {
        const bytes = await archivo.arrayBuffer();
        const texto = new TextDecoder('utf-8').decode(bytes);
        return texto.includes('�') ? new TextDecoder('windows-1252').decode(bytes) : texto;
    }

    function filasDeHoja(libro, nombre) {
        return XLSX.utils.sheet_to_json(libro.Sheets[nombre], { header: 1, raw: true, defval: null, blankrows: false });
    }

    elementos.hoja.addEventListener('change', () => {
        mostrarTabla(filasDeHoja(estado.libro, elementos.hoja.value), [...elementos.hoja.options].map(opcion => opcion.value), elementos.hoja.value);
    });

    function mostrarTabla(filas, hojas, hojaElegida = hojas[0]) {
        let tabla;
        try {
            tabla = A.prepararTabla(filas);
        } catch (error) {
            return mostrarError(error.message);
        }

        estado.hoja = hojaElegida;
        estado.tabla = tabla;
        estado.perfiles = A.perfilarColumnas(tabla);
        estado.seleccion = A.elegirColumnas(estado.perfiles);

        elementos.nombreArchivo.textContent = estado.nombreArchivo;
        elementos.campoHoja.hidden = hojas.length < 2;
        llenarSelect(elementos.hoja, hojas.map(nombre => [nombre, nombre]), hojaElegida, false);
        llenarSelectores();

        elementos.inicio.hidden = true;
        elementos.panel.hidden = false;
        window.scrollTo(0, 0);
        dibujarInforme();
    }

    /* ---------- Controles ---------- */

    function llenarSelectores() {
        const deTipo = (...tipos) => estado.perfiles.filter(perfil => tipos.includes(perfil.tipo)).map(perfil => [perfil.indice, perfil.nombre]);
        llenarSelect(elementos.metrica, deTipo('numero'), estado.seleccion.metrica, '— contar registros —');
        llenarSelect(elementos.fecha, deTipo('fecha'), estado.seleccion.fecha, '— ninguna —');
        llenarSelect(elementos.categoria, deTipo('categoria'), estado.seleccion.categoria, '— ninguna —');
    }

    function llenarSelect(select, opciones, elegido, textoVacio) {
        select.replaceChildren();
        if (textoVacio !== false) {
            select.add(new Option(textoVacio, ''));
        }
        for (const [valor, texto] of opciones) {
            select.add(new Option(texto, valor, false, String(valor) === String(elegido)));
        }
        select.disabled = opciones.length === 0;
    }

    [['metrica', elementos.metrica], ['fecha', elementos.fecha], ['categoria', elementos.categoria]].forEach(([clave, select]) => {
        select.addEventListener('change', () => {
            estado.seleccion[clave] = select.value === '' ? null : Number(select.value);
            dibujarInforme();
        });
    });

    elementos.pestanas.forEach(pestana => pestana.addEventListener('click', () => {
        estado.tipo = pestana.dataset.tipo;
        elementos.pestanas.forEach(otra => otra.setAttribute('aria-selected', String(otra === pestana)));
        dibujarInforme();
    }));

    function volverAlInicio() {
        destruirGraficos();
        estado.tabla = null;
        elementos.panel.hidden = true;
        elementos.inicio.hidden = false;
        ocultarError();
    }

    function mostrarError(mensaje) {
        elementos.error.textContent = mensaje;
        elementos.error.hidden = false;
    }

    function ocultarError() {
        elementos.error.hidden = true;
    }

    /* ---------- PDF ---------- */

    $('#descargar-pdf').addEventListener('click', () => {
        const tituloOriginal = document.title;
        document.title = `Informe ${estado.tipo === 'ejecutivo' ? 'ejecutivo' : 'técnico'} - ${tituloDelArchivo()}`;
        window.print();
        setTimeout(() => (document.title = tituloOriginal), 500);
    });

    /** Antes de imprimir se fija el ancho de la hoja A4 para que los gráficos calcen exacto. */
    window.addEventListener('beforeprint', () => {
        document.body.classList.add('imprimiendo');
        estado.graficos.forEach(grafico => grafico.resize());
    });
    window.addEventListener('afterprint', () => {
        document.body.classList.remove('imprimiendo');
        estado.graficos.forEach(grafico => grafico.resize());
    });
    window.addEventListener('resize', () => estado.graficos.forEach(grafico => grafico.resize()));

    /* ---------- Informes ---------- */

    function calcular() {
        const { tabla, perfiles, seleccion } = estado;
        const metrica = seleccion.metrica === null ? null : perfiles[seleccion.metrica];
        const categoria = seleccion.categoria === null ? null : perfiles[seleccion.categoria];
        const valores = metrica ? A.numerosDe(tabla, metrica.indice) : [];

        return {
            metrica,
            categoria,
            fecha: seleccion.fecha === null ? null : perfiles[seleccion.fecha],
            valores,
            resumen: metrica ? A.estadisticas(valores) : null,
            serie: seleccion.fecha === null ? null : A.agruparPorPeriodo(tabla, seleccion.fecha, seleccion.metrica),
            categorias: categoria ? A.agruparPorCategoria(tabla, categoria.indice, seleccion.metrica) : null,
        };
    }

    function dibujarInforme() {
        destruirGraficos();
        const datos = calcular();
        const graficos = [];
        elementos.informe.innerHTML = estado.tipo === 'ejecutivo'
            ? informeEjecutivo(datos, graficos)
            : informeTecnico(datos, graficos);

        for (const { id, opciones } of graficos) {
            const contenedor = document.getElementById(id);
            const grafico = echarts.init(contenedor, null, { renderer: 'svg' });
            grafico.setOption({ color: COLORES, textStyle: { fontFamily: 'inherit' }, animation: false, ...opciones });
            estado.graficos.push(grafico);
        }
    }

    function destruirGraficos() {
        estado.graficos.forEach(grafico => grafico.dispose());
        estado.graficos = [];
    }

    function encabezado(tipo, subtitulo) {
        const hoy = new Date().toLocaleDateString('es-CL', { day: 'numeric', month: 'long', year: 'numeric' });
        const fuente = estado.libro && estado.libro.SheetNames.length > 1 ? `${estado.nombreArchivo} (hoja «${estado.hoja}»)` : estado.nombreArchivo;
        return `
            <header class="informe__encabezado">
                <p class="informe__tipo">${tipo}</p>
                <h2>${escapar(tituloDelArchivo())}</h2>
                <p class="informe__meta">${escapar(subtitulo)} · Fuente: ${escapar(fuente)} · Generado el ${hoy}</p>
            </header>`;
    }

    function tituloDelArchivo() {
        const base = estado.nombreArchivo.replace(/\.[^.]+$/, '').replace(/[_-]+/g, ' ').trim() || 'Datos';
        return base.charAt(0).toUpperCase() + base.slice(1);
    }

    function informeEjecutivo(datos, graficos) {
        const { metrica, categoria, resumen, serie, categorias } = datos;
        const registros = estado.tabla.filas.length;
        const moneda = Boolean(metrica?.moneda);
        const nombreMedida = metrica ? metrica.nombre : 'Registros';
        const formatoValor = numero => A.formatear(numero, moneda);
        const tarjetas = [];

        tarjetas.push(metrica
            ? tarjeta(`${nombreMedida} total`, formatoValor(resumen?.suma), `${A.formatear(registros)} registros`)
            : tarjeta('Registros', A.formatear(registros), `${estado.tabla.columnas.length} columnas`));

        if (serie && serie.puntos.length) {
            const puntos = serie.puntos;
            const promedio = puntos.reduce((suma, punto) => suma + punto.valor, 0) / puntos.length;
            const mejor = puntos.reduce((a, b) => (b.valor > a.valor ? b : a));
            tarjetas.push(tarjeta(`Promedio por ${serie.periodo}`, formatoValor(promedio), `${puntos.length} ${serie.periodo === 'mes' ? 'meses' : serie.periodo === 'día' ? 'días' : 'años'}`));
            tarjetas.push(tarjeta(`Mejor ${serie.periodo}`, primeraMayuscula(mejor.etiquetaLarga), formatoValor(mejor.valor)));
            if (puntos.length >= 2 && puntos[0].valor !== 0) {
                const cambio = ((puntos[puntos.length - 1].valor - puntos[0].valor) / Math.abs(puntos[0].valor)) * 100;
                tarjetas.push(tarjeta('Variación', `${cambio >= 0 ? '+' : '−'}${A.formatearPorcentaje(Math.abs(cambio))}`, `${puntos[0].etiqueta} → ${puntos[puntos.length - 1].etiqueta}`, cambio >= 0 ? 'positivo' : 'negativo'));
            }
        } else if (resumen) {
            tarjetas.push(tarjeta('Promedio', formatoValor(resumen.promedio), 'por registro'));
            tarjetas.push(tarjeta('Máximo', formatoValor(resumen.maximo), `Mínimo: ${formatoValor(resumen.minimo)}`));
        }
        if (categorias && categorias.length && tarjetas.length < 4) {
            const total = categorias.reduce((suma, grupo) => suma + grupo.valor, 0);
            tarjetas.push(tarjeta(`${categoria.nombre} líder`, categorias[0].etiqueta, total ? `${A.formatearPorcentaje((categorias[0].valor / total) * 100)} del total` : ''));
        }

        const frases = A.conclusiones({
            nombreMetrica: metrica?.nombre ?? null,
            moneda,
            resumen,
            serie,
            categorias,
            nombreCategoria: categoria?.nombre ?? null,
            registros,
        });

        let bloquesGraficos = '';
        if (serie && serie.puntos.length) {
            bloquesGraficos += bloqueGrafico(graficos, `Evolución de ${nombreMedida.toLowerCase()} por ${serie.periodo}`, opcionesSerie(serie, nombreMedida, moneda));
        }
        if (categorias && categorias.length) {
            bloquesGraficos += bloqueGrafico(graficos, `${nombreMedida} por ${categoria.nombre.toLowerCase()}`, opcionesBarras(categorias, nombreMedida, moneda));
        }
        if (!bloquesGraficos && datos.valores.length) {
            bloquesGraficos += bloqueGrafico(graficos, `Distribución de ${nombreMedida.toLowerCase()}`, opcionesHistograma(A.histograma(datos.valores), moneda));
        }
        if (!bloquesGraficos) {
            bloquesGraficos = '<p class="nota">Para ver gráficos, el archivo necesita una columna de fechas, una de categorías o una numérica.</p>';
        }

        return `
            ${encabezado('Informe ejecutivo', `${A.formatear(registros)} registros analizados`)}
            <section class="tarjetas">${tarjetas.slice(0, 4).join('')}</section>
            <section class="informe__seccion conclusiones">
                <h3>Conclusiones principales</h3>
                <ul>${frases.map(frase => `<li>${escapar(frase)}</li>`).join('')}</ul>
            </section>
            ${bloquesGraficos}
            <p class="informe__pie">Conclusiones calculadas automáticamente a partir de los datos. El detalle de cada columna y la revisión de calidad están en el informe técnico.</p>`;
    }

    function informeTecnico(datos, graficos) {
        const { metrica, categoria, fecha, resumen, serie, categorias, valores } = datos;
        const { tabla, perfiles } = estado;
        const calidad = A.revisarCalidad(tabla, perfiles);
        const moneda = Boolean(metrica?.moneda);
        const nombreMedida = metrica ? metrica.nombre : 'Registros';

        let rangoFechas = '—';
        if (fecha) {
            const fechas = tabla.filas.map(fila => fila[fecha.indice]).filter(valor => valor instanceof Date).map(valor => valor.getTime());
            if (fechas.length) {
                rangoFechas = `${A.formatearFecha(new Date(Math.min(...fechas)))} al ${A.formatearFecha(new Date(Math.max(...fechas)))}`;
            }
        }

        const resumenDatos = [
            ['Filas analizadas', A.formatear(tabla.filas.length)],
            ['Columnas', A.formatear(tabla.columnas.length)],
            ['Celdas vacías', `${A.formatear(calidad.celdasVacias)} (${A.formatearPorcentaje(calidad.porcentajeVacias)})`],
            ['Filas duplicadas', A.formatear(calidad.duplicadas)],
            ['Rango de fechas', rangoFechas],
            ['Valor analizado', metrica ? metrica.nombre : 'Conteo de registros'],
        ];

        const filasPerfil = perfiles.map(perfil => {
            const columna = tabla.filas.map(fila => fila[perfil.indice]);
            let minimo = '—', maximo = '—', promedio = '—', mediana = '—', desviacion = '—';
            if (perfil.tipo === 'numero' || perfil.tipo === 'identificador') {
                const est = A.estadisticas(columna.filter(valor => typeof valor === 'number'));
                if (est) {
                    [minimo, maximo] = [A.formatear(est.minimo, perfil.moneda), A.formatear(est.maximo, perfil.moneda)];
                    if (perfil.tipo === 'numero') {
                        [promedio, mediana, desviacion] = [A.formatear(est.promedio, perfil.moneda), A.formatear(est.mediana, perfil.moneda), A.formatear(est.desviacion, perfil.moneda)];
                    }
                }
            } else if (perfil.tipo === 'fecha') {
                const tiempos = columna.filter(valor => valor instanceof Date).map(valor => valor.getTime());
                if (tiempos.length) {
                    [minimo, maximo] = [A.formatearFecha(new Date(Math.min(...tiempos))), A.formatearFecha(new Date(Math.max(...tiempos)))];
                }
            }
            return `<tr>
                <th scope="row">${escapar(perfil.nombre)}</th>
                <td><span class="tipo tipo--${perfil.tipo}">${NOMBRES_TIPO[perfil.tipo]}</span></td>
                <td class="num">${perfil.vacios}</td><td class="num">${perfil.unicos}</td>
                <td class="num">${minimo}</td><td class="num">${maximo}</td>
                <td class="num">${promedio}</td><td class="num">${mediana}</td><td class="num">${desviacion}</td>
            </tr>`;
        }).join('');

        let bloques = '';
        if (serie && serie.puntos.length) {
            bloques += bloqueGrafico(graficos, `Serie de tiempo por ${serie.periodo}`, opcionesSerie(serie, nombreMedida, moneda, true), 'mitad');
        }
        if (valores.length) {
            const atipicos = new Set(resumen.atipicos);
            const normales = valores.filter(valor => !atipicos.has(valor));
            const nota = atipicos.size && normales.length ? ` (sin ${resumen.atipicos.length} atípicos)` : '';
            bloques += bloqueGrafico(graficos, `Distribución de ${nombreMedida.toLowerCase()}${nota}`, opcionesHistograma(A.histograma(nota ? normales : valores), moneda), 'mitad');
        }
        if (categorias && categorias.length) {
            bloques += bloqueGrafico(graficos, `${nombreMedida} por ${categoria.nombre.toLowerCase()}`, opcionesBarras(categorias, nombreMedida, moneda), 'mitad');
            bloques += bloqueGrafico(graficos, `Participación por ${categoria.nombre.toLowerCase()}`, opcionesTorta(categorias, moneda), 'mitad');
        }
        if (metrica && valores.length > 1) {
            bloques += bloqueGrafico(graficos, `Diagrama de caja de ${nombreMedida.toLowerCase()}`, opcionesCaja(resumen, nombreMedida, moneda), 'mitad');
        }

        const muestra = tabla.filas.slice(0, 15).map(fila => `<tr>${fila.map((valor, i) => `<td class="${typeof valor === 'number' ? 'num' : ''}">${escapar(mostrarValor(valor, perfiles[i]))}</td>`).join('')}</tr>`).join('');

        return `
            ${encabezado('Informe técnico', `${A.formatear(tabla.filas.length)} filas × ${tabla.columnas.length} columnas`)}
            <section class="informe__seccion">
                <h3>1. Resumen del conjunto de datos</h3>
                <dl class="resumen-datos">${resumenDatos.map(([nombre, valor]) => `<div><dt>${nombre}</dt><dd>${escapar(valor)}</dd></div>`).join('')}</dl>
            </section>
            <section class="informe__seccion">
                <h3>2. Perfil de columnas</h3>
                <div class="tabla-desplazable"><table class="tabla">
                    <thead><tr><th>Columna</th><th>Tipo</th><th class="num">Vacíos</th><th class="num">Únicos</th><th class="num">Mínimo</th><th class="num">Máximo</th><th class="num">Promedio</th><th class="num">Mediana</th><th class="num">Desv. est.</th></tr></thead>
                    <tbody>${filasPerfil}</tbody>
                </table></div>
            </section>
            ${resumen ? `<section class="informe__seccion">
                <h3>3. Estadísticas de «${escapar(nombreMedida)}»</h3>
                <dl class="resumen-datos resumen-datos--compacto">${[
                    ['Conteo', A.formatear(resumen.conteo)], ['Suma', A.formatear(resumen.suma, moneda)], ['Promedio', A.formatear(resumen.promedio, moneda)],
                    ['Mediana', A.formatear(resumen.mediana, moneda)], ['Desv. estándar', A.formatear(resumen.desviacion, moneda)], ['Coef. de variación', resumen.promedio ? A.formatearPorcentaje((resumen.desviacion / Math.abs(resumen.promedio)) * 100) : '—'],
                    ['Mínimo', A.formatear(resumen.minimo, moneda)], ['Cuartil 1', A.formatear(resumen.q1, moneda)], ['Cuartil 3', A.formatear(resumen.q3, moneda)],
                    ['Máximo', A.formatear(resumen.maximo, moneda)], ['Valores atípicos', A.formatear(resumen.atipicos.length)], ['Rango', A.formatear(resumen.maximo - resumen.minimo, moneda)],
                ].map(([nombre, valor]) => `<div><dt>${nombre}</dt><dd>${valor}</dd></div>`).join('')}</dl>
            </section>` : ''}
            <section class="informe__seccion">
                <h3>${resumen ? 4 : 3}. Gráficos</h3>
                <div class="rejilla-graficos">${bloques || '<p class="nota">No hay columnas adecuadas para graficar.</p>'}</div>
            </section>
            <section class="informe__seccion">
                <h3>${resumen ? 5 : 4}. Calidad de los datos</h3>
                <ul class="observaciones">${calidad.observaciones.map(obs => `<li class="observacion observacion--${obs.nivel}">${escapar(obs.texto)}</li>`).join('')}</ul>
            </section>
            <section class="informe__seccion informe__seccion--muestra">
                <h3>${resumen ? 6 : 5}. Muestra de datos <span class="detalle">(primeras ${Math.min(15, tabla.filas.length)} filas)</span></h3>
                <div class="tabla-desplazable"><table class="tabla tabla--compacta">
                    <thead><tr>${tabla.columnas.map((nombre, i) => `<th class="${perfiles[i].tipo === 'numero' ? 'num' : ''}">${escapar(nombre)}</th>`).join('')}</tr></thead>
                    <tbody>${muestra}</tbody>
                </table></div>
            </section>
            <section class="informe__seccion metodologia">
                <h3>Metodología</h3>
                <ul>
                    <li>El tipo de cada columna se detecta solo: es número o fecha si al menos el 80% de sus valores lo son; es categoría si tiene pocos valores distintos (30 o menos).</li>
                    <li>Los valores atípicos se calculan con el método del rango intercuartil: quedan fuera de Q1 − 1,5×IQR y Q3 + 1,5×IQR.</li>
                    <li>La desviación estándar es muestral (n − 1). Las celdas vacías o inválidas no entran en los cálculos.</li>
                    <li>Las agrupaciones por tiempo usan días, meses o años según el rango de fechas del archivo.</li>
                </ul>
            </section>`;
    }

    const NOMBRES_TIPO = { numero: 'Número', fecha: 'Fecha', categoria: 'Categoría', texto: 'Texto', identificador: 'Identificador' };

    function mostrarValor(valor, perfil) {
        if (valor === null) {
            return '';
        }
        if (valor instanceof Date) {
            return A.formatearFecha(valor);
        }
        if (typeof valor === 'number') {
            return perfil.tipo === 'identificador' ? String(valor) : A.formatear(valor, perfil.moneda);
        }
        return valor;
    }

    function tarjeta(titulo, valor, detalle, variante = '') {
        return `<div class="tarjeta ${variante ? `tarjeta--${variante}` : ''}">
            <span class="tarjeta__titulo">${escapar(titulo)}</span>
            <strong class="tarjeta__valor">${escapar(valor)}</strong>
            <span class="tarjeta__detalle">${escapar(detalle)}</span>
        </div>`;
    }

    function bloqueGrafico(graficos, titulo, opciones, tamano = 'completo') {
        const id = `grafico-${graficos.length + 1}`;
        graficos.push({ id, opciones });
        return `<figure class="grafico grafico--${tamano}">
            <figcaption>${escapar(titulo)}</figcaption>
            <div id="${id}" class="grafico__lienzo"></div>
        </figure>`;
    }

    /* ---------- Opciones de los gráficos ---------- */

    function compacto(numero, moneda) {
        const texto = new Intl.NumberFormat('es-CL', { notation: 'compact', maximumFractionDigits: 1 }).format(numero);
        return moneda ? `$${texto}` : texto;
    }

    const rejilla = { left: 8, right: 16, top: 24, bottom: 8, containLabel: true };
    const ejeValor = moneda => ({
        type: 'value',
        axisLabel: { formatter: valor => compacto(valor, moneda), color: '#64748b' },
        splitLine: { lineStyle: { color: '#e2e8f0' } },
    });

    function opcionesSerie(serie, nombre, moneda, conPromedio = false) {
        const comoBarras = serie.puntos.length <= 4;
        return {
            grid: rejilla,
            tooltip: { trigger: 'axis', valueFormatter: valor => A.formatear(valor, moneda) },
            xAxis: { type: 'category', data: serie.puntos.map(punto => punto.etiqueta), axisLabel: { color: '#64748b' }, axisLine: { lineStyle: { color: '#cbd5e1' } }, boundaryGap: comoBarras },
            yAxis: ejeValor(moneda),
            series: [{
                name: nombre,
                type: comoBarras ? 'bar' : 'line',
                data: serie.puntos.map(punto => punto.valor),
                smooth: 0.3,
                symbolSize: 6,
                lineStyle: { width: 3 },
                barMaxWidth: 48,
                areaStyle: comoBarras ? undefined : { color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [{ offset: 0, color: 'rgba(37,99,235,.25)' }, { offset: 1, color: 'rgba(37,99,235,0)' }]) },
                label: { show: !conPromedio && serie.puntos.length <= 12, position: 'top', fontSize: 10, color: '#475569', formatter: ({ value }) => compacto(value, moneda) },
                markLine: conPromedio ? { symbol: 'none', data: [{ type: 'average', name: 'Promedio' }], label: { position: 'insideEndTop', formatter: ({ value }) => `Promedio ${compacto(value, moneda)}`, color: '#64748b', fontSize: 10 }, lineStyle: { color: '#94a3b8', type: 'dashed' } } : undefined,
            }],
        };
    }

    function opcionesBarras(categorias, nombre, moneda) {
        const invertidas = [...categorias].reverse();
        return {
            grid: { ...rejilla, right: 56, top: 8 },
            tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' }, valueFormatter: valor => A.formatear(valor, moneda) },
            xAxis: { ...ejeValor(moneda), axisLabel: { show: false } },
            yAxis: { type: 'category', data: invertidas.map(grupo => grupo.etiqueta), axisLabel: { color: '#334155', width: 110, overflow: 'truncate' }, axisLine: { show: false }, axisTick: { show: false } },
            series: [{
                name: nombre,
                type: 'bar',
                data: invertidas.map((grupo, i) => ({ value: grupo.valor, itemStyle: { color: i === invertidas.length - 1 ? '#2563eb' : '#93c5fd', borderRadius: [0, 4, 4, 0] } })),
                barMaxWidth: 26,
                label: { show: true, position: 'right', color: '#334155', fontSize: 11, formatter: ({ value }) => compacto(value, moneda) },
            }],
        };
    }

    function opcionesTorta(categorias, moneda) {
        return {
            tooltip: { trigger: 'item', valueFormatter: valor => A.formatear(valor, moneda) },
            series: [{
                type: 'pie',
                radius: ['42%', '70%'],
                center: ['50%', '52%'],
                itemStyle: { borderColor: '#fff', borderWidth: 2 },
                label: { formatter: ({ name, percent }) => `${name}\n${A.formatearPorcentaje(percent)}`, fontSize: 10, color: '#334155' },
                data: categorias.map(grupo => ({ name: grupo.etiqueta, value: grupo.valor })),
            }],
        };
    }

    function opcionesHistograma(tramos, moneda) {
        return {
            grid: rejilla,
            tooltip: {
                trigger: 'axis',
                axisPointer: { type: 'shadow' },
                formatter: ([punto]) => `${A.formatear(tramos[punto.dataIndex].desde, moneda)} a ${A.formatear(tramos[punto.dataIndex].hasta, moneda)}<br><strong>${punto.value}</strong> registros`,
            },
            xAxis: { type: 'category', data: tramos.map(tramo => compacto(tramo.desde, moneda)), axisLabel: { color: '#64748b', fontSize: 9, interval: 0, rotate: tramos.length > 6 ? 40 : 0 } },
            yAxis: { type: 'value', minInterval: 1, axisLabel: { color: '#64748b' }, splitLine: { lineStyle: { color: '#e2e8f0' } } },
            series: [{ name: 'Registros', type: 'bar', barCategoryGap: '8%', data: tramos.map(tramo => tramo.cantidad), itemStyle: { color: '#14b8a6', borderRadius: [3, 3, 0, 0] } }],
        };
    }

    function opcionesCaja(resumen, nombre, moneda) {
        const limiteInferior = resumen.q1 - 1.5 * (resumen.q3 - resumen.q1);
        const limiteSuperior = resumen.q3 + 1.5 * (resumen.q3 - resumen.q1);
        const dentro = resumen.atipicos.length ? null : [resumen.minimo, resumen.maximo];
        const bigoteInferior = dentro ? dentro[0] : Math.max(resumen.minimo, limiteInferior);
        const bigoteSuperior = dentro ? dentro[1] : Math.min(resumen.maximo, limiteSuperior);
        return {
            grid: { ...rejilla, left: 16 },
            tooltip: { trigger: 'item', formatter: params => params.seriesType === 'scatter' ? `Atípico: ${A.formatear(params.value[0], moneda)}` : `Mediana: ${A.formatear(resumen.mediana, moneda)}<br>Q1: ${A.formatear(resumen.q1, moneda)} · Q3: ${A.formatear(resumen.q3, moneda)}` },
            xAxis: ejeValor(moneda),
            yAxis: { type: 'category', data: [nombre], axisLabel: { show: false }, axisTick: { show: false }, axisLine: { show: false } },
            series: [
                { type: 'boxplot', data: [[bigoteInferior, resumen.q1, resumen.mediana, resumen.q3, bigoteSuperior]], itemStyle: { color: '#dbeafe', borderColor: '#2563eb' }, boxWidth: [24, 48] },
                { type: 'scatter', data: resumen.atipicos.map(valor => [valor, nombre]), itemStyle: { color: '#ef4444' }, symbolSize: 8 },
            ],
        };
    }

    /* ---------- Enlace directo: ?ejemplo abre el informe de ejemplo (&tipo=tecnico para el técnico) ---------- */

    const parametros = new URLSearchParams(location.search);
    if (parametros.has('ejemplo')) {
        if (parametros.get('tipo') === 'tecnico') {
            estado.tipo = 'tecnico';
            elementos.pestanas.forEach(pestana => pestana.setAttribute('aria-selected', String(pestana.dataset.tipo === 'tecnico')));
        }
        $('#usar-ejemplo').click();
    }

    /* ---------- Utilidades ---------- */

    function escapar(texto) {
        return String(texto ?? '').replace(/[&<>"']/g, caracter => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[caracter]);
    }

    function primeraMayuscula(texto) {
        return texto.charAt(0).toUpperCase() + texto.slice(1);
    }
})();
