import React, { useState, useMemo } from 'react';
import { Upload, Download, FileSpreadsheet, CheckCircle, AlertCircle, Filter, Calendar, ArrowRight, FileText } from 'lucide-react';
import * as XLSX from 'xlsx';

const ExcelProcessor = () => {
  const [file, setFile] = useState(null);
  const [processing, setProcessing] = useState(false);
  const [processed, setProcessed] = useState(false);
  const [error, setError] = useState(null);
  const [processedData, setProcessedData] = useState(null);
  const [selectedVendedor, setSelectedVendedor] = useState('TODOS');
  const [selectedFecha, setSelectedFecha] = useState('TODAS');
  const [selectedMesAnio, setSelectedMesAnio] = useState('TODOS');
  const [fechaCorte, setFechaCorte] = useState('');
  const [tipoFiltroFecha, setTipoFiltroFecha] = useState('especifica');
  const [fechaInicioRango, setFechaInicioRango] = useState('');
  const [fechaFinRango, setFechaFinRango] = useState('');

  const handleFileUpload = (e) => {
    const uploadedFile = e.target.files[0];
    if (uploadedFile) {
      setFile(uploadedFile);
      setProcessed(false);
      setError(null);
      setProcessedData(null);
      setSelectedVendedor('TODOS');
      setSelectedFecha('TODAS');
      setSelectedMesAnio('TODOS');
    }
  };

  const processExcel = async () => {
    if (!file) return;

    setProcessing(true);
    setError(null);
    try {
      const data = await file.arrayBuffer();
      const workbook = XLSX.read(data, { type: 'array' });
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];
      
      let jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: null });
      jsonData = jsonData.slice(3);
      const headers = jsonData[0];
      jsonData = jsonData.slice(1);
      
      let tableData = jsonData.map(row => {
        let obj = {};
        headers.forEach((header, i) => {
          obj[header || `Column${i + 1}`] = row[i];
        });
        return obj;
      });

      tableData = tableData.map(row => ({
        ...row,
        'Debe$': row['Column11'] !== null && row['Column11'] !== undefined ? row['Column11'] : row['Debe']
      }));

      tableData = tableData.map(row => {
        const { Column11, Debe, Pagado, Monto, ...rest } = row;
        return rest;
      });

      tableData = tableData.filter(row => 
        row['codigo'] !== null && 
        row['codigo'] !== undefined && 
        row['codigo'] !== '' &&
        row['codigo'] !== 'codigo'
      );

      tableData = tableData.filter(row => {
        const codigo = String(row['codigo'] || '');
        return !codigo.includes('/');
      });

      tableData = tableData.map(row => ({
        codigo: row['codigo'],
        cliente: row['cliente'],
        vendedor: row['vendedor'],
        'Fecha comp': row['Fecha comp'],
        tipo: row['tipo'],
        Comprobante: row['Comprobante'],
        'Debe$': row['Debe$']
      }));

      tableData = tableData.map(row => {
        let fechaProcessed = row['Fecha comp'];
        let fechaObj = null;
        
        if (fechaProcessed && typeof fechaProcessed === 'string') {
          const parts = fechaProcessed.split(' ');
          const fechaStr = parts[0];
          
          const [dia, mes, anio] = fechaStr.split('/');
          if (dia && mes && anio) {
            fechaObj = new Date(parseInt(anio), parseInt(mes) - 1, parseInt(dia));
            fechaProcessed = fechaObj.toLocaleDateString('es-AR');
          } else {
            try {
              const fecha = new Date(fechaStr);
              if (!isNaN(fecha.getTime())) {
                fechaObj = fecha;
                fechaProcessed = fecha.toLocaleDateString('es-AR');
              }
            } catch (e) {
              fechaProcessed = fechaStr;
            }
          }
        } else if (fechaProcessed && typeof fechaProcessed === 'number') {
          const excelEpoch = new Date(1899, 11, 30);
          fechaObj = new Date(excelEpoch.getTime() + fechaProcessed * 86400000);
          fechaProcessed = fechaObj.toLocaleDateString('es-AR');
        }
        
        return {
          ...row,
          FECHA: fechaProcessed,
          FECHA_OBJ: fechaObj
        };
      });

      tableData = tableData.map(row => {
        const { 'Fecha comp': _, ...rest } = row;
        return {
          codigo: rest.codigo,
          cliente: rest.cliente,
          vendedor: rest.vendedor,
          FECHA: rest.FECHA,
          FECHA_OBJ: rest.FECHA_OBJ,
          tipo: rest.tipo,
          Comprobante: rest.Comprobante,
          'Debe$': rest['Debe$']
        };
      });

      tableData = tableData.map(row => ({
        ...row,
        'Debe$': typeof row['Debe$'] === 'string' ? 
          parseFloat(row['Debe$'].replace(/[^0-9.-]/g, '')) : 
          row['Debe$']
      }));

      setProcessedData(tableData);
      setProcessed(true);
      setSelectedVendedor('TODOS');
      setSelectedFecha('TODAS');
      setSelectedMesAnio('TODOS');
      setFechaCorte('');
      setFechaInicioRango('');
      setFechaFinRango('');
      setTipoFiltroFecha('especifica');
    } catch (err) {
      setError('Error al procesar el archivo: ' + err.message);
    } finally {
      setProcessing(false);
    }
  };

  const vendedores = useMemo(() => {
    if (!processedData) return [];
    const unique = [...new Set(processedData.map(row => row.vendedor).filter(v => v))];
    return ['TODOS', ...unique.sort()];
  }, [processedData]);

  const fechas = useMemo(() => {
    if (!processedData) return [];
    const unique = [...new Set(processedData.map(row => row.FECHA).filter(f => f))];
    return ['TODAS', ...unique.sort((a, b) => {
      const dateA = new Date(a.split('/').reverse().join('-'));
      const dateB = new Date(b.split('/').reverse().join('-'));
      return dateB - dateA;
    })];
  }, [processedData]);

  const mesesAnios = useMemo(() => {
    if (!processedData) return [];
    
    const mesesNombres = [
      'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
      'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'
    ];
    
    const mesesSet = new Set();
    processedData.forEach(row => {
      if (row.FECHA_OBJ) {
        const mes = row.FECHA_OBJ.getMonth();
        const anio = row.FECHA_OBJ.getFullYear();
        mesesSet.add(`${mesesNombres[mes]} ${anio}`);
      }
    });
    
    const mesesArray = Array.from(mesesSet).sort((a, b) => {
      const [mesA, anioA] = a.split(' ');
      const [mesB, anioB] = b.split(' ');
      const indexA = mesesNombres.indexOf(mesA);
      const indexB = mesesNombres.indexOf(mesB);
      
      if (anioA !== anioB) {
        return parseInt(anioB) - parseInt(anioA);
      }
      return indexB - indexA;
    });
    
    return ['TODOS', ...mesesArray];
  }, [processedData]);

  // MEJORA 1: Ordenamiento correcto - primero por monto (mayor a menor), luego por cliente (alfabético)
  const filteredData = useMemo(() => {
    if (!processedData) return [];
    
    let filtered = [...processedData];

    if (selectedVendedor !== 'TODOS') {
      filtered = filtered.filter(row => row.vendedor === selectedVendedor);
    }

    if (selectedMesAnio !== 'TODOS') {
      const mesesNombres = [
        'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
        'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'
      ];
      
      const [mesNombre, anio] = selectedMesAnio.split(' ');
      const mesIndex = mesesNombres.indexOf(mesNombre);
      
      filtered = filtered.filter(row => {
        if (!row.FECHA_OBJ) return false;
        const rowMes = row.FECHA_OBJ.getMonth();
        const rowAnio = row.FECHA_OBJ.getFullYear();
        return rowMes === mesIndex && rowAnio === parseInt(anio);
      });
    }

    if (tipoFiltroFecha === 'especifica' && selectedFecha !== 'TODAS') {
      filtered = filtered.filter(row => row.FECHA === selectedFecha);
    } else if (tipoFiltroFecha === 'hasta' && fechaCorte) {
      const corte = new Date(fechaCorte);
      filtered = filtered.filter(row => {
        if (!row.FECHA_OBJ) return false;
        return row.FECHA_OBJ <= corte;
      });
    } else if (tipoFiltroFecha === 'rango' && fechaInicioRango && fechaFinRango) {
      const [anioInicio, mesInicio] = fechaInicioRango.split('-').map(Number);
      const [anioFin, mesFin] = fechaFinRango.split('-').map(Number);
      
      const fechaInicio = new Date(anioInicio, mesInicio - 1, 1);
      const fechaFin = new Date(anioFin, mesFin, 0);
      
      filtered = filtered.filter(row => {
        if (!row.FECHA_OBJ) return false;
        return row.FECHA_OBJ >= fechaInicio && row.FECHA_OBJ <= fechaFin;
      });
    }

    // ORDENAMIENTO:
    // 1. Por monto de mayor a menor
    // 2. Luego por cliente alfabéticamente
    filtered.sort((a, b) => {
      const montoA = a['Debe$'] || 0;
      const montoB = b['Debe$'] || 0;
      
      // Primero ordenar por monto descendente
      if (montoB !== montoA) {
        return montoB - montoA;
      }
      
      // Si los montos son iguales, ordenar por cliente alfabéticamente
      const clienteA = (a.cliente || '').toLowerCase();
      const clienteB = (b.cliente || '').toLowerCase();
      return clienteA.localeCompare(clienteB);
    });

    return filtered;
  }, [processedData, selectedVendedor, selectedMesAnio, selectedFecha, fechaCorte, tipoFiltroFecha, fechaInicioRango, fechaFinRango]);

  const totalDeuda = useMemo(() => {
    return filteredData.reduce((sum, row) => sum + (row['Debe$'] || 0), 0);
  }, [filteredData]);

  const formatCurrency = (value) => {
    if (value === null || value === undefined || isNaN(value)) return '$0.00';
    return new Intl.NumberFormat('es-AR', {
      style: 'currency',
      currency: 'ARS',
      minimumFractionDigits: 2
    }).format(value);
  };

  const downloadExcel = () => {
    if (!filteredData || filteredData.length === 0) return;
    const exportData = filteredData.map(row => ({
      'Código': row.codigo,
      'Cliente': row.cliente,
      'Vendedor': row.vendedor,
      'Fecha': row.FECHA,
      'Tipo': row.tipo,
      'Comprobante': row.Comprobante,
      'Debe $': row['Debe$']
    }));
    const ws = XLSX.utils.json_to_sheet(exportData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Deudas');
    const wscols = [
      { wch: 10 },
      { wch: 30 },
      { wch: 20 },
      { wch: 12 },
      { wch: 10 },
      { wch: 15 },
      { wch: 15 }
    ];
    ws['!cols'] = wscols;

    XLSX.writeFile(wb, `Deudas_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  // CORRECCIÓN PRINCIPAL: Se agregó alerta y se eliminó el bloqueo silencioso
  const printPDF = () => {
    if (!filteredData || filteredData.length === 0) {
      alert("No hay datos visibles para imprimir. Por favor verifica los filtros o carga un archivo.");
      return; 
    }
    window.print();
  };

  // Obtener los filtros activos para mostrar en el reporte
  const filtrosActivos = useMemo(() => {
    const filtros = [];
    if (selectedVendedor !== 'TODOS') {
      filtros.push(`Vendedor: ${selectedVendedor}`);
    }
    if (selectedMesAnio !== 'TODOS') {
      filtros.push(`Mes/Año: ${selectedMesAnio}`);
    }
    if (tipoFiltroFecha === 'especifica' && selectedFecha !== 'TODAS') {
      filtros.push(`Fecha: ${selectedFecha}`);
    } else if (tipoFiltroFecha === 'hasta' && fechaCorte) {
      filtros.push(`Hasta: ${new Date(fechaCorte).toLocaleDateString('es-AR')}`);
    } else if (tipoFiltroFecha === 'rango' && fechaInicioRango && fechaFinRango) {
      filtros.push(`Rango: ${fechaInicioRango} a ${fechaFinRango}`);
    }
    return filtros;
  }, [selectedVendedor, selectedMesAnio, selectedFecha, fechaCorte, tipoFiltroFecha, fechaInicioRango, fechaFinRango]);

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100 p-8">
      {/* Estilos CSS para impresión */}
      <style>{`
        @media print {
          /* Ocultar toda la UI de la aplicación */
          body {
            background: white !important;
          }
          .no-print {
            display: none !important;
          }
          .print-only {
            display: block !important;
          }
          /* Optimizar para impresión */
          .print-content {
            max-width: 100%;
            margin: 0;
            padding: 20px;
          }
          .print-header {
            text-align: center;
            margin-bottom: 20px;
          }
          .print-title {
            font-size: 24px;
            font-weight: bold;
            color: #4F46E5;
            margin-bottom: 5px;
          }
          .print-date {
            font-size: 14px;
            color: #666;
            margin-bottom: 20px;
          }
          .print-filtros {
            background-color: #F3F4F6;
            padding: 15px;
            border-radius: 8px;
            margin-bottom: 20px;
            page-break-inside: avoid;
          }
          .print-filtros h3 {
            margin: 0 0 10px 0;
            font-size: 16px;
            color: #374151;
          }
          .print-filtros p {
            margin: 5px 0;
            font-size: 14px;
          }
          .print-resumen {
            background: linear-gradient(135deg, #4F46E5 0%, #6366F1 100%);
            color: white;
            padding: 20px;
            border-radius: 8px;
            margin-bottom: 20px;
            display: flex;
            justify-content: space-around;
            page-break-inside: avoid;
          }
          .print-resumen-item {
            text-align: center;
          }
          .print-resumen-label {
            font-size: 12px;
            opacity: 0.9;
          }
          .print-resumen-value {
            font-size: 20px;
            font-weight: bold;
            margin-top: 5px;
          }
          .print-table {
            width: 100%;
            border-collapse: collapse;
            margin-top: 20px;
            font-size: 11px;
          }
          .print-table th {
            background-color: #F3F4F6;
            color: #374151;
            font-weight: bold;
            padding: 8px 6px;
            text-align: left;
            border: 1px solid #D1D5DB;
          }
          .print-table th.right {
            text-align: right;
          }
          .print-table td {
            padding: 6px;
            border: 1px solid #E5E7EB;
          }
          .print-table td.right {
            text-align: right;
            font-weight: 500;
          }
          .print-table tbody tr:nth-child(even) {
            background-color: #F9FAFB;
          }
          .print-total {
            margin-top: 20px;
            text-align: right;
            font-size: 16px;
            font-weight: bold;
            color: #4F46E5;
            page-break-inside: avoid;
          }
          /* Evitar cortes de página en medio de filas */
          .print-table tr {
            page-break-inside: avoid;
            page-break-after: auto;
          }
          .print-table thead {
            display: table-header-group;
          }
        }
        @media screen {
          .print-only {
            display: none;
          }
        }
      `}</style>

      {/* Contenido para impresión (oculto en pantalla) */}
      {processed && (
        <div className="print-only print-content">
          <div className="print-header">
            <div className="print-title">📊 Reporte de Deudas</div>
            <div className="print-date">
              Generado el {new Date().toLocaleDateString('es-AR', { 
                year: 'numeric', 
                month: 'long', 
                day: 'numeric',
                hour: '2-digit',
                minute: '2-digit'
              })}
            </div>
          </div>

          {filtrosActivos.length > 0 && (
            <div className="print-filtros">
              <h3>🔍 Filtros Aplicados:</h3>
              {filtrosActivos.map((filtro, idx) => (
                <p key={idx}>• {filtro}</p>
              ))}
            </div>
          )}

          <div className="print-resumen">
            <div className="print-resumen-item">
              <div className="print-resumen-label">Registros</div>
              <div className="print-resumen-value">{filteredData.length}</div>
            </div>
            <div className="print-resumen-item">
              <div className="print-resumen-label">Total Deuda</div>
              <div className="print-resumen-value">{formatCurrency(totalDeuda)}</div>
            </div>
            <div className="print-resumen-item">
              <div className="print-resumen-label">Filtros Activos</div>
              <div className="print-resumen-value">{filtrosActivos.length}</div>
            </div>
          </div>

          <table className="print-table">
            <thead>
              <tr>
                <th>Código</th>
                <th>Cliente</th>
                <th>Vendedor</th>
                <th>Fecha</th>
                <th>Tipo</th>
                <th>Comprobante</th>
                <th className="right">Debe $</th>
              </tr>
            </thead>
            <tbody>
              {filteredData.map((row, idx) => (
                <tr key={idx}>
                  <td>{row.codigo || ''}</td>
                  <td>{row.cliente || ''}</td>
                  <td>{row.vendedor || ''}</td>
                  <td>{row.FECHA || ''}</td>
                  <td>{row.tipo || ''}</td>
                  <td>{row.Comprobante || ''}</td>
                  <td className="right">{formatCurrency(row['Debe$'])}</td>
                </tr>
              ))}
            </tbody>
          </table>

          <div className="print-total">
            Total General: {formatCurrency(totalDeuda)}
          </div>
        </div>
      )}

      {/* Contenido normal de la aplicación (se oculta al imprimir) */}
      <div className="no-print max-w-7xl mx-auto">
        <div className="text-center mb-8">
          <h1 className="text-4xl font-bold text-gray-800 mb-2">📊 Procesador de Deudas</h1>
          <p className="text-gray-600">Sube tu archivo Excel y visualiza las deudas con filtros dinámicos</p>
        </div>

        {!processed ? (
          <div className="bg-white rounded-lg shadow-lg p-8">
            <div className="flex flex-col items-center">
              <div className="bg-gradient-to-br from-indigo-500 to-purple-600 p-6 rounded-full mb-6">
                <FileSpreadsheet className="w-16 h-16 text-white" />
              </div>
              
              <label className="cursor-pointer">
                <input
                  type="file"
                  accept=".xlsx,.xls"
                  onChange={handleFileUpload}
                  className="hidden"
                />
                <div className="bg-indigo-600 hover:bg-indigo-700 text-white px-6 py-3 rounded-lg flex items-center gap-2 transition-colors">
                  <Upload className="w-5 h-5" />
                  <span className="font-semibold">Seleccionar Archivo Excel</span>
                </div>
              </label>

              {file && (
                <div className="mt-6 w-full max-w-md">
                  <div className="bg-green-50 border border-green-200 rounded-lg p-4 flex items-center justify-between">
                    <div className="flex items-center gap-3">
                      <CheckCircle className="w-5 h-5 text-green-600" />
                      <span className="text-gray-700 font-medium">{file.name}</span>
                    </div>
                  </div>

                  <button
                    onClick={processExcel}
                    disabled={processing}
                    className="w-full mt-4 bg-gradient-to-r from-blue-500 to-indigo-600 hover:from-blue-600 hover:to-indigo-700 text-white px-6 py-3 rounded-lg font-semibold transition-all disabled:opacity-50 disabled:cursor-not-allowed"
                  >
                    {processing ? 'Procesando...' : 'Procesar Archivo'}
                  </button>
                </div>
              )}

              {error && (
                <div className="mt-6 bg-red-50 border border-red-200 rounded-lg p-4 flex items-center gap-3 max-w-md">
                  <AlertCircle className="w-5 h-5 text-red-600" />
                  <span className="text-red-700">{error}</span>
                </div>
              )}
            </div>
          </div>
        ) : (
          <>
            <div className="bg-white rounded-lg shadow-lg p-6 mb-6">
              <div className="flex items-center justify-between mb-4">
                <h2 className="text-2xl font-bold text-gray-800">Resultados Procesados</h2>
                <div className="flex gap-2">
                  <button
                    onClick={printPDF}
                    className="bg-red-500 hover:bg-red-600 text-white px-4 py-2 rounded-lg flex items-center gap-2 transition-colors"
                  >
                    <FileText className="w-5 h-5" />
                    <span className="font-semibold">Imprimir PDF</span>
                  </button>
                  <button
                    onClick={downloadExcel}
                    className="bg-green-600 hover:bg-green-700 text-white px-4 py-2 rounded-lg flex items-center gap-2 transition-colors"
                  >
                    <Download className="w-5 h-5" />
                    <span className="font-semibold">Descargar Excel</span>
                  </button>
                  <button
                    onClick={() => {
                      setProcessed(false);
                      setFile(null);
                      setProcessedData(null);
                    }}
                    className="bg-gray-600 hover:bg-gray-700 text-white px-4 py-2 rounded-lg transition-colors"
                  >
                    Nuevo Archivo
                  </button>
                </div>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-6">
                <div className="bg-indigo-50 p-4 rounded-lg">
                  <div className="flex items-center gap-2 mb-2">
                    <Filter className="w-5 h-5 text-indigo-600" />
                    <label className="font-semibold text-gray-700">Vendedor</label>
                  </div>
                  <select
                    value={selectedVendedor}
                    onChange={(e) => setSelectedVendedor(e.target.value)}
                    className="w-full p-2 border border-indigo-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500"
                  >
                    {vendedores.map(v => (
                      <option key={v} value={v}>{v}</option>
                    ))}
                  </select>
                </div>

                <div className="bg-green-50 p-4 rounded-lg">
                  <div className="flex items-center gap-2 mb-2">
                    <Calendar className="w-5 h-5 text-green-600" />
                    <label className="font-semibold text-gray-700">Mes/Año</label>
                  </div>
                  <select
                    value={selectedMesAnio}
                    onChange={(e) => setSelectedMesAnio(e.target.value)}
                    className="w-full p-2 border border-green-300 rounded-lg focus:ring-2 focus:ring-green-500 focus:border-green-500"
                  >
                    {mesesAnios.map(ma => (
                      <option key={ma} value={ma}>{ma}</option>
                    ))}
                  </select>
                </div>

                <div className="bg-purple-50 p-4 rounded-lg">
                  <div className="flex items-center gap-2 mb-3">
                    <Filter className="w-5 h-5 text-purple-600" />
                    <label className="font-semibold text-gray-700">Filtro de Fecha</label>
                  </div>
                  
                  <div className="space-y-3">
                    <div className="flex gap-2 flex-wrap">
                      <label className="flex items-center gap-1 cursor-pointer">
                        <input
                          type="radio"
                          name="tipoFecha"
                          value="especifica"
                          checked={tipoFiltroFecha === 'especifica'}
                          onChange={(e) => setTipoFiltroFecha(e.target.value)}
                          className="text-purple-600"
                        />
                        <span className="text-xs">Específica</span>
                      </label>
                      <label className="flex items-center gap-1 cursor-pointer">
                        <input
                          type="radio"
                          name="tipoFecha"
                          value="hasta"
                          checked={tipoFiltroFecha === 'hasta'}
                          onChange={(e) => setTipoFiltroFecha(e.target.value)}
                          className="text-purple-600"
                        />
                        <span className="text-xs">Hasta</span>
                      </label>
                      <label className="flex items-center gap-1 cursor-pointer">
                        <input
                          type="radio"
                          name="tipoFecha"
                          value="rango"
                          checked={tipoFiltroFecha === 'rango'}
                          onChange={(e) => setTipoFiltroFecha(e.target.value)}
                          className="text-purple-600"
                        />
                        <span className="text-xs">Rango Meses</span>
                      </label>
                    </div>

                    {tipoFiltroFecha === 'especifica' && (
                      <select
                        value={selectedFecha}
                        onChange={(e) => setSelectedFecha(e.target.value)}
                        className="w-full p-2 border border-purple-300 rounded-lg focus:ring-2 focus:ring-purple-500 focus:border-purple-500"
                      >
                        {fechas.map(f => (
                          <option key={f} value={f}>{f}</option>
                        ))}
                      </select>
                    )}
                    
                    {tipoFiltroFecha === 'hasta' && (
                      <input
                        type="date"
                        value={fechaCorte}
                        onChange={(e) => setFechaCorte(e.target.value)}
                        className="w-full p-2 border border-purple-300 rounded-lg focus:ring-2 focus:ring-purple-500 focus:border-purple-500"
                        placeholder="Fecha corte"
                      />
                    )}

                    {tipoFiltroFecha === 'rango' && (
                      <div className="flex items-center gap-2">
                        <input
                          type="month"
                          value={fechaInicioRango}
                          onChange={(e) => setFechaInicioRango(e.target.value)}
                          className="w-full p-2 border border-purple-300 rounded-lg focus:ring-2 focus:ring-purple-500 text-xs"
                          placeholder="Inicio"
                        />
                        <ArrowRight className="w-4 h-4 text-gray-400" />
                        <input
                          type="month"
                          value={fechaFinRango}
                          onChange={(e) => setFechaFinRango(e.target.value)}
                          className="w-full p-2 border border-purple-300 rounded-lg focus:ring-2 focus:ring-purple-500 text-xs"
                          placeholder="Fin"
                        />
                      </div>
                    )}
                  </div>
                </div>
              </div>

              <div className="bg-gradient-to-r from-blue-500 to-indigo-600 text-white p-4 rounded-lg mb-4">
                <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                  <div>
                    <p className="text-blue-100 text-sm">Registros</p>
                    <p className="text-2xl font-bold">{filteredData.length}</p>
                  </div>
                  <div>
                    <p className="text-blue-100 text-sm">Total Deuda</p>
                    <p className="text-2xl font-bold">{formatCurrency(totalDeuda)}</p>
                  </div>
                  <div>
                    <p className="text-blue-100 text-sm">Filtros Activos</p>
                    <p className="text-2xl font-bold">{filtrosActivos.length}</p>
                  </div>
                </div>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full border-collapse">
                  <thead>
                    <tr className="bg-gray-100">
                      <th className="border border-gray-300 p-2 text-left text-sm font-semibold">Código</th>
                      <th className="border border-gray-300 p-2 text-left text-sm font-semibold">Cliente</th>
                      <th className="border border-gray-300 p-2 text-left text-sm font-semibold">Vendedor</th>
                      <th className="border border-gray-300 p-2 text-left text-sm font-semibold">Fecha</th>
                      <th className="border border-gray-300 p-2 text-left text-sm font-semibold">Tipo</th>
                      <th className="border border-gray-300 p-2 text-left text-sm font-semibold">Comprobante</th>
                      <th className="border border-gray-300 p-2 text-right text-sm font-semibold">Debe $</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredData.length > 0 ? (
                      filteredData.map((row, idx) => (
                        <tr key={idx} className="hover:bg-gray-50">
                          <td className="border border-gray-300 p-2 text-sm">{row.codigo}</td>
                          <td className="border border-gray-300 p-2 text-sm">{row.cliente}</td>
                          <td className="border border-gray-300 p-2 text-sm">{row.vendedor}</td>
                          <td className="border border-gray-300 p-2 text-sm">{row.FECHA}</td>
                          <td className="border border-gray-300 p-2 text-sm">{row.tipo}</td>
                          <td className="border border-gray-300 p-2 text-sm">{row.Comprobante}</td>
                          <td className="border border-gray-300 p-2 text-sm text-right font-medium">
                            {formatCurrency(row['Debe$'])}
                          </td>
                        </tr>
                      ))
                    ) : (
                      <tr>
                        <td colSpan="7" className="border border-gray-300 p-4 text-center text-gray-500">
                          No hay registros que coincidan con los filtros seleccionados
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </>
        )}
      </div>
    </div>
  );
};

export default ExcelProcessor;