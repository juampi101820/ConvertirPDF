/**
 * Convertidor Extracto Bancario PDF a Excel
 * BY Ing. Juan Pablo Marin - @2026
 * 
 * Este script procesa extractos bancarios de Bancoomeva en formato PDF
 * y los convierte a Excel con múltiples hojas organizadas.
 */

// Configurar PDF.js worker
pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

// Variables globales
let pdfFile = null;
let pdfDocument = null;

// Elementos del DOM
const uploadZone = document.getElementById('uploadZone');
const fileInput = document.getElementById('fileInput');
const fileInfo = document.getElementById('fileInfo');
const fileName = document.getElementById('fileName');
const fileSize = document.getElementById('fileSize');
const progressContainer = document.getElementById('progressContainer');
const progressBar = document.getElementById('progressBar');
const status = document.getElementById('status');
const convertBtn = document.getElementById('convertBtn');
const logContainer = document.getElementById('logContainer');
const stats = document.getElementById('stats');

// ============================================
// EVENT LISTENERS
// ============================================

uploadZone.addEventListener('click', () => fileInput.click());

uploadZone.addEventListener('dragover', (e) => {
    e.preventDefault();
    uploadZone.classList.add('dragover');
});

uploadZone.addEventListener('dragleave', () => {
    uploadZone.classList.remove('dragover');
});

uploadZone.addEventListener('drop', (e) => {
    e.preventDefault();
    uploadZone.classList.remove('dragover');
    if (e.dataTransfer.files.length) {
        handleFile(e.dataTransfer.files[0]);
    }
});

fileInput.addEventListener('change', (e) => {
    if (e.target.files.length) {
        handleFile(e.target.files[0]);
    }
});

convertBtn.addEventListener('click', convertPdfToExcel);

// ============================================
// FUNCIONES DE UTILIDAD
// ============================================

function handleFile(file) {
    if (file.type !== 'application/pdf') {
        showStatus('Por favor selecciona un archivo PDF', 'error');
        return;
    }
    pdfFile = file;
    fileName.textContent = file.name;
    fileSize.textContent = ` (${(file.size / 1024 / 1024).toFixed(2)} MB)`;
    fileInfo.classList.add('show');
    convertBtn.disabled = false;
    showStatus('Archivo cargado correctamente. Haz clic en "Convertir a Excel"', 'success');
}

function showStatus(message, type) {
    status.textContent = message;
    status.className = 'status show ' + type;
}

function log(message, type = 'info') {
    logContainer.classList.add('show');
    const entry = document.createElement('div');
    entry.className = 'log-entry ' + type;
    entry.textContent = `[${new Date().toLocaleTimeString()}] ${message}`;
    logContainer.appendChild(entry);
    logContainer.scrollTop = logContainer.scrollHeight;
}

function updateProgress(percent) {
    progressBar.style.width = percent + '%';
    progressBar.textContent = Math.round(percent) + '%';
}

function cleanMoneyValue(value) {
    if (!value) return '0.00';
    return value.toString().replace(/\s/g, '').replace(/^\$/, '');
}

// ============================================
// FUNCIÓN PRINCIPAL DE CONVERSIÓN
// ============================================

async function convertPdfToExcel() {
    if (!pdfFile) return;
    
    convertBtn.disabled = true;
    progressContainer.classList.add('show');
    logContainer.innerHTML = '';
    stats.style.display = 'none';
    
    try {
        showStatus('Cargando PDF...', 'processing');
        log('Iniciando carga del PDF...');
        
        const arrayBuffer = await pdfFile.arrayBuffer();
        pdfDocument = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
        
        const totalPages = pdfDocument.numPages;
        log(`PDF cargado: ${totalPages} páginas detectadas`, 'success');
        
        showStatus(`Procesando ${totalPages} páginas...`, 'processing');
        
        const allPagesData = [];
        let totalTransactions = 0;
        
        // Procesar cada página
        for (let pageNum = 1; pageNum <= totalPages; pageNum++) {
            updateProgress((pageNum / totalPages) * 100);
            
            const page = await pdfDocument.getPage(pageNum);
            const textContent = await page.getTextContent();
            
            const pageData = parsePageContent(textContent, pageNum);
            allPagesData.push(pageData);
            totalTransactions += pageData.transactions.length;
            
            if (pageNum % 50 === 0 || pageNum === totalPages) {
                log(`Procesadas ${pageNum}/${totalPages} páginas...`);
            }
        }
        
        log(`Extracción completa: ${totalTransactions} transacciones encontradas`, 'success');
        
        // Generar Excel
        showStatus('Generando archivo Excel...', 'processing');
        log('Creando libro de Excel...');
        
        const sheetPerPage = document.getElementById('sheetPerPage').checked;
        const includeSummary = document.getElementById('includeSummary').checked;
        
        const workbook = generateExcel(allPagesData, sheetPerPage, includeSummary);
        
        // Descargar
        log('Preparando descarga...', 'info');
        XLSX.writeFile(workbook, `Extracto_Bancoomeva_${new Date().toISOString().slice(0,10)}.xlsx`);
        
        // Mostrar estadísticas
        document.getElementById('totalPages').textContent = totalPages;
        document.getElementById('totalTransactions').textContent = totalTransactions.toLocaleString();
        document.getElementById('totalSheets').textContent = sheetPerPage ? totalPages + (includeSummary ? 1 : 0) : (includeSummary ? 2 : 1);
        stats.style.display = 'grid';
        
        showStatus('¡Conversión exitosa! El archivo se ha descargado.', 'success');
        log('Proceso completado exitosamente', 'success');
        
    } catch (error) {
        console.error(error);
        showStatus('Error: ' + error.message, 'error');
        log('Error: ' + error.message, 'error');
    } finally {
        convertBtn.disabled = false;
    }
}

// ============================================
// PARSING DEL CONTENIDO DEL PDF
// ============================================

function parsePageContent(textContent, pageNum) {
    // Extraer items de texto con sus posiciones
    const items = textContent.items.map(item => ({
        text: item.str.trim(),
        x: Math.round(item.transform[4]),
        y: Math.round(item.transform[5]),
        width: item.width,
        height: item.height
    })).filter(item => item.text.length > 0);

    // Ordenar por posición Y (de arriba a abajo) y luego X
    items.sort((a, b) => {
        const yDiff = b.y - a.y;
        if (Math.abs(yDiff) < 5) return a.x - b.x;
        return yDiff;
    });

    // Datos de cabecera
    const headerData = {
        nombre: '',
        cuenta: '',
        cc: '',
        ciudad: '',
        periodo: '',
        pagina: pageNum,
        moneda: '',
        tasaEfectiva: '',
        periodicidadTasa: '',
        saldoDiarioPromedio: ''
    };

    // Datos de resumen
    const summaryData = {
        saldoInicial: '',
        rendimientos: '',
        totalDebito: '',
        totalCredito: '',
        saldoFinal: ''
    };

    // Transacciones
    const transactions = [];

    // Convertir a líneas agrupadas por posición Y similar
    const lines = [];
    let currentLine = [];
    let lastY = null;

    items.forEach(item => {
        if (lastY === null || Math.abs(item.y - lastY) < 6) {
            currentLine.push(item);
        } else {
            if (currentLine.length > 0) {
                lines.push(currentLine.sort((a, b) => a.x - b.x));
            }
            currentLine = [item];
        }
        lastY = item.y;
    });
    if (currentLine.length > 0) {
        lines.push(currentLine.sort((a, b) => a.x - b.x));
    }

    // Texto completo de cada línea
    const lineTexts = lines.map(line => line.map(i => i.text).join(' '));
    const fullText = lineTexts.join('\n');

    // Extraer datos de cabecera usando patrones
    const nombreMatch = fullText.match(/NOMBRE:\s*([A-Z\s]+(?:SAS|S\.A\.S|LTDA|SA)?)/i);
    if (nombreMatch) headerData.nombre = nombreMatch[1].trim();

    const cuentaMatch = fullText.match(/CUENTA\s*No:\s*(\d+)/i);
    if (cuentaMatch) headerData.cuenta = cuentaMatch[1];

    const ccMatch = fullText.match(/CC\s*No:\s*(\d+)/i);
    if (ccMatch) headerData.cc = ccMatch[1];

    const ciudadMatch = fullText.match(/CIUDAD:\s*([A-Z\s]+?)(?=\s*SALDO|$)/i);
    if (ciudadMatch) headerData.ciudad = ciudadMatch[1].trim();

    const periodoMatch = fullText.match(/DEL:\s*(\d{2}\/\d{2}\/\d{4})\s*AL:\s*(\d{2}\/\d{2}\/\d{4})/i);
    if (periodoMatch) headerData.periodo = `${periodoMatch[1]} - ${periodoMatch[2]}`;

    // Buscar número de página
    const paginaMatch = fullText.match(/(?:PÁGINA|P.GINA|PAGINA)\s*No\.?\s*(\d+)/i);
    if (paginaMatch) headerData.pagina = parseInt(paginaMatch[1]);

    const monedaMatch = fullText.match(/MONEDA:\s*([A-Z]+)/i);
    if (monedaMatch) headerData.moneda = monedaMatch[1];

    const tasaMatch = fullText.match(/TASA\s*EFECTIVA:\s*([\d.,]+\s*%?)/i);
    if (tasaMatch) headerData.tasaEfectiva = tasaMatch[1];

    const periodicidadMatch = fullText.match(/PERIODICIDAD\s*TASA\s*EFECTIVA:\s*([A-Z]+)/i);
    if (periodicidadMatch) headerData.periodicidadTasa = periodicidadMatch[1];

    const saldoPromMatch = fullText.match(/SALDO\s*DIARIO\s*PROMEDIO:\s*\$?\s*([\d.,]+)/i);
    if (saldoPromMatch) headerData.saldoDiarioPromedio = saldoPromMatch[1];

    // Buscar en el texto completo los totales de resumen
    const summaryLineIdx = lineTexts.findIndex(l => 
        l.includes('SALDO INICIAL') && (l.includes('RENDIMIENTOS') || l.includes('TOTAL DEBITO'))
    );
    
    if (summaryLineIdx !== -1) {
        for (let searchIdx = summaryLineIdx; searchIdx < Math.min(summaryLineIdx + 3, lineTexts.length); searchIdx++) {
            const valuesLine = lineTexts[searchIdx];
            const moneyValues = valuesLine.match(/\$\s*[\d.,]+/g);
            if (moneyValues && moneyValues.length >= 5) {
                summaryData.saldoInicial = moneyValues[0].replace('$', '').trim();
                summaryData.rendimientos = moneyValues[1].replace('$', '').trim();
                summaryData.totalDebito = moneyValues[2].replace('$', '').trim();
                summaryData.totalCredito = moneyValues[3].replace('$', '').trim();
                summaryData.saldoFinal = moneyValues[4].replace('$', '').trim();
                break;
            }
        }
    }

    // Extraer transacciones
    const datePattern = /^(\d{2}\/\d{2}\/\d{4})$/;
    
    let currentTransaction = null;
    let inTransactionZone = false;

    for (let i = 0; i < lines.length; i++) {
        const lineItems = lines[i];
        const lineText = lineItems.map(item => item.text).join(' ');
        
        // Detectar inicio de zona de transacciones
        if (lineText.includes('FECHA') && lineText.includes('OFICINA') && 
            (lineText.includes('DESCRIPCION') || lineText.includes('VALOR DEBITO'))) {
            inTransactionZone = true;
            continue;
        }

        // Detectar fin de zona de transacciones
        if (lineText.includes('SALDO INICIAL') && 
            (lineText.includes('RENDIMIENTOS') || lineText.includes('TOTAL'))) {
            inTransactionZone = false;
            if (currentTransaction && currentTransaction.fecha) {
                transactions.push(currentTransaction);
                currentTransaction = null;
            }
            continue;
        }

        if (!inTransactionZone) continue;

        // Verificar si la línea comienza con una fecha
        const firstItem = lineItems[0];
        const dateMatch = firstItem?.text.match(datePattern);

        if (dateMatch) {
            // Guardar transacción anterior
            if (currentTransaction && currentTransaction.fecha) {
                transactions.push(currentTransaction);
            }

            currentTransaction = {
                fecha: dateMatch[1],
                oficina: '',
                descripcion: '',
                valorDebito: '',
                valorCredito: '',
                saldo: ''
            };

            // Recopilar elementos excepto la fecha
            const nonDateItems = lineItems.slice(1);
            
            // Buscar valores monetarios
            const moneyItems = [];
            const textItems = [];
            
            nonDateItems.forEach(item => {
                if (item.text === '$') {
                    moneyItems.push({ x: item.x, text: '$' });
                } else if (item.text.match(/^[\d.,]+$/) && moneyItems.length > 0) {
                    const lastMoney = moneyItems[moneyItems.length - 1];
                    if (lastMoney.text === '$') {
                        lastMoney.text = item.text;
                        lastMoney.value = item.text;
                    }
                } else if (item.text.match(/^\$\s*[\d.,]+$/)) {
                    moneyItems.push({ x: item.x, text: item.text.replace('$', '').trim(), value: item.text.replace('$', '').trim() });
                } else if (!item.text.match(/^[\d.,]+$/) && item.text !== '$') {
                    textItems.push(item);
                }
            });

            // Extraer valores monetarios ordenados
            const sortedMoney = moneyItems
                .filter(m => m.value)
                .sort((a, b) => a.x - b.x);

            if (sortedMoney.length >= 3) {
                currentTransaction.valorDebito = sortedMoney[sortedMoney.length - 3].value;
                currentTransaction.valorCredito = sortedMoney[sortedMoney.length - 2].value;
                currentTransaction.saldo = sortedMoney[sortedMoney.length - 1].value;
            } else if (sortedMoney.length === 2) {
                currentTransaction.valorCredito = sortedMoney[0].value;
                currentTransaction.saldo = sortedMoney[1].value;
            } else if (sortedMoney.length === 1) {
                currentTransaction.saldo = sortedMoney[0].value;
            }

            // Extraer oficina y descripción
            const sortedText = textItems.sort((a, b) => a.x - b.x);
            
            let oficinaTexts = [];
            let descripcionTexts = [];
            let foundDescStart = false;
            
            for (const item of sortedText) {
                if (!foundDescStart && 
                    (item.text.match(/^N\/[CD]/) || 
                     item.text.match(/^NC\s/) || 
                     item.text.match(/^ND\s/) ||
                     item.x > 200)) {
                    foundDescStart = true;
                }
                
                if (foundDescStart) {
                    descripcionTexts.push(item.text);
                } else {
                    oficinaTexts.push(item.text);
                }
            }

            currentTransaction.oficina = oficinaTexts.join(' ').trim();
            currentTransaction.descripcion = descripcionTexts.join(' ').trim();

            // Si no se detectó oficina, buscar ciudad
            if (!currentTransaction.oficina && sortedText.length > 0) {
                const cityPattern = /(SANTIAGO DE CALI|BOGOTA|MEDELLIN|BARRANQUILLA|CALI)/i;
                for (let j = 0; j < sortedText.length; j++) {
                    if (sortedText[j].text.match(cityPattern)) {
                        currentTransaction.oficina = sortedText.slice(0, j + 1).map(t => t.text).join(' ');
                        currentTransaction.descripcion = sortedText.slice(j + 1).map(t => t.text).join(' ');
                        break;
                    }
                }
            }

        } else if (currentTransaction) {
            // Continuación de la descripción
            const continuationItems = lineItems.filter(item => 
                !item.text.match(/^\$/) && 
                !item.text.match(/^[\d.,]+$/) &&
                !item.text.includes('Nuestra') &&
                !item.text.includes('SF-FT-547') &&
                !item.text.includes('línea') &&
                !item.text.includes('Atención') &&
                !item.text.includes('www.')
            );
            
            if (continuationItems.length > 0) {
                const continuationText = continuationItems.map(item => item.text).join(' ').trim();
                if (continuationText) {
                    currentTransaction.descripcion += ' ' + continuationText;
                }
            }
        }
    }

    // Agregar última transacción
    if (currentTransaction && currentTransaction.fecha) {
        transactions.push(currentTransaction);
    }

    // Limpiar y normalizar transacciones
    transactions.forEach(t => {
        t.descripcion = t.descripcion.trim().replace(/\s+/g, ' ');
        t.oficina = t.oficina.trim().replace(/\s+/g, ' ');
        
        t.valorDebito = cleanMoneyValue(t.valorDebito);
        t.valorCredito = cleanMoneyValue(t.valorCredito);
        t.saldo = cleanMoneyValue(t.saldo);

        if (!t.oficina) {
            const cityMatch = t.descripcion.match(/^(SANTIAGO DE CALI|BOGOTA|MEDELLIN|BARRANQUILLA|CALI)\s*/i);
            if (cityMatch) {
                t.oficina = cityMatch[1];
                t.descripcion = t.descripcion.substring(cityMatch[0].length).trim();
            }
        }
    });

    return {
        pageNum,
        header: headerData,
        summary: summaryData,
        transactions: transactions.filter(t => t.fecha && t.saldo)
    };
}

// ============================================
// GENERACIÓN DE EXCEL
// ============================================

function generateExcel(allPagesData, sheetPerPage, includeSummary) {
    const workbook = XLSX.utils.book_new();
    
    if (sheetPerPage) {
        // Una hoja por cada página
        allPagesData.forEach((pageData, index) => {
            const sheetName = `Página ${pageData.pageNum}`;
            const ws = createPageSheet(pageData);
            XLSX.utils.book_append_sheet(workbook, ws, sheetName.substring(0, 31));
        });
    } else {
        // Una sola hoja con todas las transacciones
        const allTransactions = [];
        allPagesData.forEach(pageData => {
            pageData.transactions.forEach(t => {
                allTransactions.push({
                    'Página': pageData.pageNum,
                    'Fecha': t.fecha,
                    'Oficina': t.oficina,
                    'Descripción': t.descripcion,
                    'Valor Débito': t.valorDebito,
                    'Valor Crédito': t.valorCredito,
                    'Saldo': t.saldo
                });
            });
        });
        
        const ws = XLSX.utils.json_to_sheet(allTransactions);
        setColumnWidths(ws, [8, 12, 20, 60, 18, 18, 18]);
        XLSX.utils.book_append_sheet(workbook, ws, 'Todas las Transacciones');
    }

    // Hoja de resumen
    if (includeSummary && allPagesData.length > 0) {
        const summaryWs = createSummarySheet(allPagesData);
        XLSX.utils.book_append_sheet(workbook, summaryWs, 'Resumen General');
    }

    return workbook;
}

function createPageSheet(pageData) {
    const wsData = [];
    
    // Tabla 1: Datos del Extracto de Cuenta
    wsData.push(['EXTRACTO DE CUENTA']);
    wsData.push(['Campo', 'Valor']);
    wsData.push(['Nombre', pageData.header.nombre]);
    wsData.push(['Cuenta No.', pageData.header.cuenta]);
    wsData.push(['CC No.', pageData.header.cc]);
    wsData.push(['Ciudad', pageData.header.ciudad]);
    wsData.push(['Período', pageData.header.periodo]);
    wsData.push(['Página', pageData.header.pagina]);
    wsData.push(['Moneda', pageData.header.moneda]);
    wsData.push(['Tasa Efectiva', pageData.header.tasaEfectiva]);
    wsData.push(['Periodicidad Tasa', pageData.header.periodicidadTasa]);
    wsData.push(['Saldo Diario Promedio', pageData.header.saldoDiarioPromedio]);
    wsData.push([]);

    // Tabla 2: Movimientos
    wsData.push(['MOVIMIENTOS']);
    wsData.push(['Fecha', 'Oficina', 'Descripción', 'Valor Débito', 'Valor Crédito', 'Saldo']);
    
    pageData.transactions.forEach(t => {
        wsData.push([
            t.fecha,
            t.oficina,
            t.descripcion,
            t.valorDebito,
            t.valorCredito,
            t.saldo
        ]);
    });

    wsData.push([]);

    // Tabla 3: Resumen
    wsData.push(['RESUMEN']);
    wsData.push(['Concepto', 'Valor']);
    wsData.push(['Saldo Inicial', '$ ' + pageData.summary.saldoInicial]);
    wsData.push(['Rendimientos', '$ ' + pageData.summary.rendimientos]);
    wsData.push(['Total Débito', '$ ' + pageData.summary.totalDebito]);
    wsData.push(['Total Crédito', '$ ' + pageData.summary.totalCredito]);
    wsData.push(['Saldo Final', '$ ' + pageData.summary.saldoFinal]);

    const ws = XLSX.utils.aoa_to_sheet(wsData);
    
    ws['!cols'] = [
        { wch: 15 },
        { wch: 20 },
        { wch: 55 },
        { wch: 18 },
        { wch: 18 },
        { wch: 18 }
    ];

    return ws;
}

function createSummarySheet(allPagesData) {
    const wsData = [];
    
    const firstPage = allPagesData[0];
    wsData.push(['RESUMEN GENERAL DEL EXTRACTO']);
    wsData.push([]);
    wsData.push(['Nombre:', firstPage.header.nombre]);
    wsData.push(['Cuenta:', firstPage.header.cuenta]);
    wsData.push(['Período:', firstPage.header.periodo]);
    wsData.push(['Total Páginas:', allPagesData.length]);
    wsData.push(['Total Transacciones:', allPagesData.reduce((sum, p) => sum + p.transactions.length, 0)]);
    wsData.push([]);
    wsData.push(['TOTALES FINALES']);
    wsData.push(['Saldo Inicial:', '$ ' + firstPage.summary.saldoInicial]);
    wsData.push(['Rendimientos:', '$ ' + firstPage.summary.rendimientos]);
    wsData.push(['Total Débito:', '$ ' + firstPage.summary.totalDebito]);
    wsData.push(['Total Crédito:', '$ ' + firstPage.summary.totalCredito]);
    wsData.push(['Saldo Final:', '$ ' + firstPage.summary.saldoFinal]);
    wsData.push([]);
    wsData.push([]);
    wsData.push(['Generado con: Convertidor PDF a Excel']);
    wsData.push(['BY Ing. Juan Pablo Marin - @2026']);

    const ws = XLSX.utils.aoa_to_sheet(wsData);
    ws['!cols'] = [{ wch: 25 }, { wch: 30 }];
    
    return ws;
}

function setColumnWidths(ws, widths) {
    ws['!cols'] = widths.map(w => ({ wch: w }));
}
