import React, { useState, useRef, useEffect } from 'react';
import { Upload, Shuffle, Download, Eye, List, Sparkles, Check, Car, Users, Trophy, Zap, ChevronRight, Clock } from 'lucide-react';

const SorteoVehiculosApp = () => {
  const [conductores, setConductores] = useState([]);
  const [vehiculos, setVehiculos] = useState([]);
  const [historialSorteos, setHistorialSorteos] = useState([]);
  const [sorteoSeleccionado, setSorteoSeleccionado] = useState(null);
  const [sorteosSeleccionados, setSorteosSeleccionados] = useState([]);
  const [animando, setAnimando] = useState(false);
  const [vista, setVista] = useState('upload');
  const [indiceSorteando, setIndiceSorteando] = useState(0);
  const [mostrarIntro, setMostrarIntro] = useState(true);
  const [vehiculoGirando, setVehiculoGirando] = useState(null);
  const [numeroSorteos, setNumeroSorteos] = useState(1);
  const [sorteoActualNumero, setSorteoActualNumero] = useState(0);
  const fileInputRef = useRef(null);

  useEffect(() => {
    const timer = setTimeout(() => {
      setMostrarIntro(false);
    }, 3000);
    return () => clearTimeout(timer);
  }, []);

  const handleFileUpload = async (event) => {
    const file = event.target.files[0];
    if (!file) return;

    try {
      const arrayBuffer = await file.arrayBuffer();
      const XLSX = await import('https://cdn.sheetjs.com/xlsx-0.20.0/package/xlsx.mjs');
      const workbook = XLSX.read(arrayBuffer);
      
      const conductoresSheet = workbook.Sheets['CONDUCTORES'];
      const conductoresData = XLSX.utils.sheet_to_json(conductoresSheet, { header: 1 });
      const conductoresList = conductoresData.slice(1).map(row => row[0]).filter(Boolean);
      
      const vehiculosSheet = workbook.Sheets['VEHICULOS'];
      const vehiculosData = XLSX.utils.sheet_to_json(vehiculosSheet, { header: 1 });
      const headers = vehiculosData[0].map(h => String(h).replace(/\r?\n/g, ' ').trim());
      const vehiculosList = vehiculosData.slice(1).map(row => {
        const obj = {};
        headers.forEach((header, idx) => {
          obj[header] = row[idx];
        });
        return obj;
      });
      
      setConductores(conductoresList);
      setVehiculos(vehiculosList);
      setVista('datos');
    } catch (error) {
      alert('Error al leer el archivo: ' + error.message);
    }
  };

  const generarSorteoAleatorio = () => {
    const indicesDisponibles = [...Array(vehiculos.length).keys()];
    const indicesAsignados = [];
    
    for (let i = 0; i < conductores.length; i++) {
      const randomIndex = Math.floor(Math.random() * indicesDisponibles.length);
      indicesAsignados.push(indicesDisponibles[randomIndex]);
      indicesDisponibles.splice(randomIndex, 1);
    }

    return conductores.map((conductor, i) => ({
      conductor,
      vehiculo: vehiculos[indicesAsignados[i]]
    }));
  };

  const realizarSorteos = async () => {
    if (conductores.length > vehiculos.length) {
      alert('No hay suficientes vehículos para todos los conductores');
      return;
    }

    if (numeroSorteos < 1) {
      alert('Debe realizar al menos 1 sorteo');
      return;
    }

    setAnimando(true);
    setVista('sortear');
    setSorteoActualNumero(1);
    setIndiceSorteando(0);

    const nuevosSorteos = [];

    for (let sorteoNum = 1; sorteoNum <= numeroSorteos; sorteoNum++) {
      setSorteoActualNumero(sorteoNum);
      
      const asignaciones = generarSorteoAleatorio();

      for (let i = 0; i < conductores.length; i++) {
        await new Promise(resolve => setTimeout(resolve, 500));
        setIndiceSorteando(i);
        setVehiculoGirando(asignaciones[i].vehiculo);
      }

      const nuevoSorteo = {
        id: `SORTEO-${Date.now()}-${sorteoNum}`,
        numero: historialSorteos.length + sorteoNum,
        fecha: new Date().toLocaleString('es-CO'),
        asignaciones
      };

      nuevosSorteos.push(nuevoSorteo);

      if (sorteoNum < numeroSorteos) {
        await new Promise(resolve => setTimeout(resolve, 1000));
        setIndiceSorteando(0);
      }
    }

    setHistorialSorteos(prev => [...prev, ...nuevosSorteos]);
    setAnimando(false);
    setVehiculoGirando(null);
    
    setTimeout(() => setVista('resultados'), 500);
  };

  const toggleSeleccionSorteo = (id) => {
    setSorteosSeleccionados(prev => {
      if (prev.includes(id)) {
        return prev.filter(sorteoId => sorteoId !== id);
      } else {
        return [...prev, id];
      }
    });
  };

  const seleccionarTodos = () => {
    if (sorteosSeleccionados.length === historialSorteos.length) {
      setSorteosSeleccionados([]);
    } else {
      setSorteosSeleccionados(historialSorteos.map(s => s.id));
    }
  };

  const descargarResultados = async () => {
    if (sorteosSeleccionados.length === 0) {
      alert('Selecciona al menos un sorteo para descargar');
      return;
    }

    const XLSX = await import('https://cdn.sheetjs.com/xlsx-0.20.0/package/xlsx.mjs');
    const wb = XLSX.utils.book_new();

    const aplicarEstilos = (ws, numFilas, numColumnas) => {
      const range = XLSX.utils.decode_range(ws['!ref']);
      
      const colWidths = [];
      for (let C = range.s.c; C <= range.e.c; ++C) {
        let maxWidth = 10;
        for (let R = range.s.r; R <= range.e.r; ++R) {
          const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
          if (!ws[cellAddress]) continue;
          const cellValue = ws[cellAddress].v ? String(ws[cellAddress].v) : '';
          maxWidth = Math.max(maxWidth, cellValue.length);
        }
        colWidths.push({ wch: Math.min(maxWidth + 2, 30) });
      }
      ws['!cols'] = colWidths;

      for (let C = range.s.c; C <= range.e.c; ++C) {
        const cellAddress = XLSX.utils.encode_cell({ r: 0, c: C });
        if (!ws[cellAddress]) continue;
        
        ws[cellAddress].s = {
          font: { bold: true, color: { rgb: "FFFFFF" }, sz: 12 },
          fill: { fgColor: { rgb: "059669" } },
          alignment: { horizontal: "center", vertical: "center", wrapText: true },
          border: {
            top: { style: "thin", color: { rgb: "000000" } },
            bottom: { style: "thin", color: { rgb: "000000" } },
            left: { style: "thin", color: { rgb: "000000" } },
            right: { style: "thin", color: { rgb: "000000" } }
          }
        };
      }

      for (let R = range.s.r + 1; R <= range.e.r; ++R) {
        const isEven = (R - 1) % 2 === 0;
        for (let C = range.s.c; C <= range.e.c; ++C) {
          const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
          if (!ws[cellAddress]) continue;
          
          ws[cellAddress].s = {
            font: { sz: 11 },
            fill: { fgColor: { rgb: isEven ? "FFFFFF" : "F0FDF4" } },
            alignment: { horizontal: "left", vertical: "center" },
            border: {
              top: { style: "thin", color: { rgb: "D1FAE5" } },
              bottom: { style: "thin", color: { rgb: "D1FAE5" } },
              left: { style: "thin", color: { rgb: "D1FAE5" } },
              right: { style: "thin", color: { rgb: "D1FAE5" } }
            }
          };
        }
      }

      ws['!rows'] = [{ hpt: 25 }];
      for (let i = 1; i <= numFilas; i++) {
        if (!ws['!rows'][i]) ws['!rows'][i] = {};
        ws['!rows'][i].hpt = 20;
      }
    };

    const conductoresData = [['CONDUCTOR'], ...conductores.map(c => [c])];
    const wsConductores = XLSX.utils.aoa_to_sheet(conductoresData);
    aplicarEstilos(wsConductores, conductoresData.length - 1, 1);
    XLSX.utils.book_append_sheet(wb, wsConductores, 'CONDUCTORES');

    const vehiculosHeaders = ['PLACA', 'CLASE', 'MARCA', 'PASAJEROS', 'MODELO', 
       'CENTRO DE COSTO', 'NOMBRE CENTRO DE COSTO', 'TIPO', 'LÍNEA', 'CIL.', 'COMBUSTIBLE', 'AIRE'];
    const vehiculosData = [
      vehiculosHeaders,
      ...vehiculos.map(v => [
        v.PLACA, v.CLASE, v.MARCA, v.PASAJEROS, v.MODELO,
        v['CENTRO DE COSTO'] || v.CENTRODECOSTO || '',
        v['NOMBRE CENTRO DE COSTO'] || v.NOMBRECENTRODECOSTO || '',
        v.TIPO || '', v.LINEA || '', v['CIL.'] || '', 
        v.COMBUSTIBLE || '', v.AIRE || ''
      ])
    ];
    const wsVehiculos = XLSX.utils.aoa_to_sheet(vehiculosData);
    aplicarEstilos(wsVehiculos, vehiculosData.length - 1, vehiculosHeaders.length);
    XLSX.utils.book_append_sheet(wb, wsVehiculos, 'VEHICULOS');

    const sorteosADescargar = historialSorteos.filter(s => sorteosSeleccionados.includes(s.id));
    
    sorteosADescargar.forEach((sorteo) => {
      const sorteoHeaders = ['CONDUCTOR', 'PLACA', 'CLASE', 'MARCA', 'PASAJEROS', 'MODELO', 
         'CENTRO DE COSTO', 'NOMBRE CENTRO DE COSTO', 'TIPO', 'LÍNEA', 'CIL.', 'COMBUSTIBLE', 'AIRE'];
      
      const sorteoData = [
        sorteoHeaders,
        ...sorteo.asignaciones.map(a => [
          a.conductor, a.vehiculo.PLACA, a.vehiculo.CLASE, a.vehiculo.MARCA,
          a.vehiculo.PASAJEROS, a.vehiculo.MODELO,
          a.vehiculo['CENTRO DE COSTO'] || a.vehiculo.CENTRODECOSTO || '',
          a.vehiculo['NOMBRE CENTRO DE COSTO'] || a.vehiculo.NOMBRECENTRODECOSTO || '',
          a.vehiculo.TIPO || '', a.vehiculo.LINEA || '', a.vehiculo['CIL.'] || '',
          a.vehiculo.COMBUSTIBLE || '', a.vehiculo.AIRE || ''
        ])
      ];

      const wsSorteo = XLSX.utils.aoa_to_sheet(sorteoData);
      
      XLSX.utils.sheet_add_aoa(wsSorteo, [
        [`SORTEO #${sorteo.numero}`],
        [`Fecha: ${sorteo.fecha}`],
        [`ID: ${sorteo.id}`],
        []
      ], { origin: -1 });

      const range = XLSX.utils.decode_range(wsSorteo['!ref']);
      
      const titleCell = XLSX.utils.encode_cell({ r: 0, c: 0 });
      wsSorteo[titleCell].s = {
        font: { bold: true, sz: 16, color: { rgb: "059669" } },
        alignment: { horizontal: "left", vertical: "center" }
      };

      for (let r = 1; r <= 2; r++) {
        const cell = XLSX.utils.encode_cell({ r, c: 0 });
        if (wsSorteo[cell]) {
          wsSorteo[cell].s = {
            font: { sz: 10, color: { rgb: "6B7280" }, italic: true },
            alignment: { horizontal: "left", vertical: "center" }
          };
        }
      }

      for (let C = range.s.c; C <= range.e.c; ++C) {
        const headerCell = XLSX.utils.encode_cell({ r: 4, c: C });
        if (!wsSorteo[headerCell]) continue;
        
        wsSorteo[headerCell].s = {
          font: { bold: true, color: { rgb: "FFFFFF" }, sz: 12 },
          fill: { fgColor: { rgb: "059669" } },
          alignment: { horizontal: "center", vertical: "center", wrapText: true },
          border: {
            top: { style: "medium", color: { rgb: "000000" } },
            bottom: { style: "medium", color: { rgb: "000000" } },
            left: { style: "thin", color: { rgb: "000000" } },
            right: { style: "thin", color: { rgb: "000000" } }
          }
        };
      }

      for (let R = 5; R <= range.e.r; ++R) {
        const isEven = (R - 5) % 2 === 0;
        for (let C = range.s.c; C <= range.e.c; ++C) {
          const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
          if (!wsSorteo[cellAddress]) continue;
          
          const isPlacaCol = C === 1;
          
          wsSorteo[cellAddress].s = {
            font: { 
              sz: 11,
              bold: isPlacaCol,
              color: { rgb: isPlacaCol ? "059669" : "000000" }
            },
            fill: { fgColor: { rgb: isEven ? "FFFFFF" : "F0FDF4" } },
            alignment: { 
              horizontal: isPlacaCol ? "center" : "left", 
              vertical: "center" 
            },
            border: {
              top: { style: "thin", color: { rgb: "D1FAE5" } },
              bottom: { style: "thin", color: { rgb: "D1FAE5" } },
              left: { style: "thin", color: { rgb: "D1FAE5" } },
              right: { style: "thin", color: { rgb: "D1FAE5" } }
            }
          };
        }
      }

      const colWidths = [];
      for (let C = range.s.c; C <= range.e.c; ++C) {
        let maxWidth = 10;
        for (let R = 4; R <= range.e.r; ++R) {
          const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
          if (!wsSorteo[cellAddress]) continue;
          const cellValue = wsSorteo[cellAddress].v ? String(wsSorteo[cellAddress].v) : '';
          maxWidth = Math.max(maxWidth, cellValue.length);
        }
        colWidths.push({ wch: Math.min(maxWidth + 3, 35) });
      }
      wsSorteo['!cols'] = colWidths;

      wsSorteo['!rows'] = [
        { hpt: 30 },
        { hpt: 18 },
        { hpt: 18 },
        { hpt: 10 },
        { hpt: 28 }
      ];
      for (let i = 5; i <= range.e.r; i++) {
        if (!wsSorteo['!rows'][i]) wsSorteo['!rows'][i] = {};
        wsSorteo['!rows'][i].hpt = 22;
      }

      wsSorteo['!merges'] = [
        { s: { r: 0, c: 0 }, e: { r: 0, c: 4 } }
      ];

      XLSX.utils.book_append_sheet(wb, wsSorteo, `SORTEO_${sorteo.numero}`);
    });

    XLSX.writeFile(wb, `Sorteos_Vehiculos_${new Date().toISOString().slice(0,10)}.xlsx`);
  };

  return (
    <div className="w-screen min-h-screen bg-gradient-to-br from-emerald-50 via-green-50 to-teal-50 relative overflow-x-hidden">
      <style>{`
        @keyframes float {
          0%, 100% { transform: translateY(0px) rotate(0deg); }
          50% { transform: translateY(-20px) rotate(5deg); }
        }
        @keyframes slideUp {
          from { opacity: 0; transform: translateY(50px); }
          to { opacity: 1; transform: translateY(0); }
        }
        @keyframes fadeIn {
          from { opacity: 0; }
          to { opacity: 1; }
        }
        @keyframes pulse-border {
          0%, 100% { box-shadow: 0 0 0 0 rgba(16, 185, 129, 0.7); }
          50% { box-shadow: 0 0 0 20px rgba(16, 185, 129, 0); }
        }
        @keyframes spin-slow {
          from { transform: rotate(0deg); }
          to { transform: rotate(360deg); }
        }
        @keyframes bounce-in {
          0% { transform: scale(0.3); opacity: 0; }
          50% { transform: scale(1.05); }
          70% { transform: scale(0.9); }
          100% { transform: scale(1); opacity: 1; }
        }
        @keyframes shake {
          0%, 100% { transform: translateX(0) rotate(0deg); }
          25% { transform: translateX(-10px) rotate(-5deg); }
          75% { transform: translateX(10px) rotate(5deg); }
        }
        @keyframes glow {
          0%, 100% { filter: drop-shadow(0 0 5px rgba(16, 185, 129, 0.5)); }
          50% { filter: drop-shadow(0 0 20px rgba(16, 185, 129, 0.8)); }
        }
        .animate-float { animation: float 6s ease-in-out infinite; }
        .animate-slideUp { animation: slideUp 0.8s ease-out; }
        .animate-fadeIn { animation: fadeIn 0.5s ease-out; }
        .animate-pulse-border { animation: pulse-border 2s infinite; }
        .animate-spin-slow { animation: spin-slow 3s linear infinite; }
        .animate-bounce-in { animation: bounce-in 0.6s cubic-bezier(0.68, -0.55, 0.265, 1.55); }
        .animate-shake { animation: shake 0.5s ease-in-out; }
        .animate-glow { animation: glow 2s ease-in-out infinite; }
      `}</style>

      {mostrarIntro && (
        <div className="fixed inset-0 z-50 bg-gradient-to-br from-emerald-600 via-green-600 to-teal-600 flex items-center justify-center animate-fadeIn">
          <div className="text-center animate-slideUp">
            <div className="relative mb-8">
              <div className="w-32 h-32 bg-white/20 rounded-full absolute top-1/2 left-1/2 transform -translate-x-1/2 -translate-y-1/2 animate-ping"></div>
              <div className="w-24 h-24 bg-white rounded-full flex items-center justify-center mx-auto relative animate-bounce">
                <Trophy className="w-12 h-12 text-emerald-600" />
              </div>
            </div>
            <h1 className="text-6xl font-bold text-white mb-4">
              Sistema de Sorteo
            </h1>
            <div className="flex items-center justify-center gap-4 text-emerald-100 text-xl">
              <Car className="w-8 h-8 animate-bounce" style={{animationDelay: '0.1s'}} />
              <p>Asignación Profesional de Vehículos</p>
              <Users className="w-8 h-8 animate-bounce" style={{animationDelay: '0.2s'}} />
            </div>
          </div>
        </div>
      )}

      <div className="fixed inset-0 pointer-events-none overflow-hidden">
        {[...Array(15)].map((_, i) => (
          <div
            key={i}
            className="absolute w-3 h-3 bg-emerald-400/30 rounded-full animate-float"
            style={{
              left: `${Math.random() * 100}%`,
              top: `${Math.random() * 100}%`,
              animationDelay: `${Math.random() * 5}s`,
              animationDuration: `${5 + Math.random() * 10}s`
            }}
          />
        ))}
      </div>

      <div className="bg-gradient-to-r from-emerald-600 via-green-600 to-teal-600 text-white shadow-2xl relative overflow-hidden">
        <div className="absolute inset-0 bg-gradient-to-r from-emerald-400/10 to-teal-400/10 animate-pulse"></div>
        <div className="w-full px-6 py-8 relative z-10">
          <div className="flex items-center justify-between">
            <div className="flex items-center gap-4">
              <div className="relative">
                <img 
                  src="/logounal.png" 
                  alt="Logo" 
                  className="w-16 h-16 object-contain animate-glow"
                  onError={(e) => {
                    e.target.style.display = 'none';
                    e.target.nextSibling.style.display = 'flex';
                  }}
                />
                <div className="w-16 h-16 bg-white/20 rounded-2xl hidden items-center justify-center backdrop-blur-sm border-2 border-white/30 hover:scale-110 transition-transform animate-pulse-border">
                  <Zap className="w-8 h-8" />
                </div>
              </div>
              <div>
                <h1 className="text-4xl font-bold tracking-tight">Sistema de Sorteo Vehicular</h1>
                <p className="text-emerald-100 text-base mt-1 flex items-center gap-2">
                  <Sparkles className="w-4 h-4" />
                  Asignación inteligente y transparente
                </p>
              </div>
            </div>
            {conductores.length > 0 && (
              <div className="text-right bg-white/10 backdrop-blur-md rounded-2xl px-8 py-4 border-2 border-white/20 shadow-lg">
                <div className="text-sm text-emerald-100 mb-1">Base de Datos Activa</div>
                <div className="font-bold text-2xl flex items-center justify-end gap-4">
                  <span className="flex items-center gap-2 bg-white/10 px-3 py-1 rounded-lg hover:scale-110 transition-transform">
                    <Users className="w-5 h-5" />
                    {conductores.length}
                  </span>
                  <span className="text-white/50">•</span>
                  <span className="flex items-center gap-2 bg-white/10 px-3 py-1 rounded-lg hover:scale-110 transition-transform">
                    <Car className="w-5 h-5" />
                    {vehiculos.length}
                  </span>
                </div>
              </div>
            )}
          </div>
        </div>
      </div>

      {conductores.length > 0 && (
        <div className="bg-white/80 backdrop-blur-md border-b-2 border-emerald-200 shadow-lg sticky top-0 z-10">
          <div className="w-full px-6">
            <div className="flex gap-2">
              {[
                { id: 'datos', icon: Eye, label: 'Ver Datos' },
                { id: 'sortear', icon: Shuffle, label: 'Realizar Sorteo' },
                { id: 'resultados', icon: List, label: `Resultados (${historialSorteos.length})` }
              ].map(tab => (
                <button
                  key={tab.id}
                  onClick={() => setVista(tab.id)}
                  className={`flex items-center gap-3 px-8 py-4 font-semibold transition-all transform hover:scale-105 ${
                    vista === tab.id
                      ? 'text-emerald-700 border-b-4 border-emerald-600 bg-emerald-50'
                      : 'text-gray-600 hover:text-emerald-600 hover:bg-emerald-50/50'
                  }`}
                >
                  <tab.icon className="w-5 h-5" />
                  {tab.label}
                </button>
              ))}
            </div>
          </div>
        </div>
      )}

      <div className="w-full px-6 py-12">
        {vista === 'upload' && (
          <div className="w-full flex items-center justify-center animate-slideUp">
            <div className="bg-white rounded-3xl shadow-2xl p-16 text-center border-4 border-emerald-100 relative overflow-hidden max-w-2xl w-full mx-6">
              <div className="absolute top-0 left-0 w-full h-2 bg-gradient-to-r from-emerald-500 via-green-500 to-teal-500"></div>
              <div className="w-32 h-32 bg-gradient-to-br from-emerald-500 via-green-500 to-teal-500 rounded-full flex items-center justify-center mx-auto mb-8 animate-bounce-in shadow-2xl">
                <Upload className="w-16 h-16 text-white" />
              </div>
              <h2 className="text-4xl font-bold text-gray-800 mb-4">
                Cargar Archivo Excel
              </h2>
              <p className="text-gray-600 text-lg mb-10">
                Sube tu archivo con las hojas <span className="font-bold text-emerald-600">CONDUCTORES</span> y <span className="font-bold text-emerald-600">VEHICULOS</span>
              </p>
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls"
                onChange={handleFileUpload}
                className="hidden"
              />
              <button
                onClick={() => fileInputRef.current?.click()}
                className="bg-gradient-to-r from-emerald-600 via-green-600 to-teal-600 text-white px-12 py-5 rounded-2xl font-bold text-lg hover:shadow-2xl transform hover:scale-110 transition-all flex items-center gap-3 mx-auto animate-pulse"
              >
                <Upload className="w-6 h-6" />
                Seleccionar Archivo
              </button>
            </div>
          </div>
        )}

        {vista === 'datos' && (
          <div className="grid lg:grid-cols-2 gap-8 animate-slideUp w-full max-w-7xl mx-auto">
            <div className="bg-white rounded-2xl shadow-2xl overflow-hidden border-2 border-emerald-200 transform hover:scale-105 transition-transform">
              <div className="bg-gradient-to-r from-emerald-500 to-green-600 text-white px-8 py-6 flex items-center gap-3">
                <Users className="w-8 h-8" />
                <div>
                  <h3 className="text-2xl font-bold">Conductores</h3>
                  <p className="text-emerald-100">Total: {conductores.length}</p>
                </div>
              </div>
              <div className="p-6 max-h-[500px] overflow-y-auto">
                {conductores.map((conductor, idx) => (
                  <div
                    key={idx}
                    className="flex items-center gap-4 p-4 rounded-xl hover:bg-emerald-50 transition-all transform hover:scale-105 border-b border-emerald-100 last:border-0"
                  >
                    <div className="w-12 h-12 bg-gradient-to-br from-emerald-400 to-green-500 rounded-full flex items-center justify-center text-white font-bold text-lg shadow-lg">
                      {idx + 1}
                    </div>
                    <span className="text-gray-700 font-medium text-lg">{conductor}</span>
                  </div>
                ))}
              </div>
            </div>

            <div className="bg-white rounded-2xl shadow-2xl overflow-hidden border-2 border-teal-200 transform hover:scale-105 transition-transform">
              <div className="bg-gradient-to-r from-green-500 to-teal-600 text-white px-8 py-6 flex items-center gap-3">
                <Car className="w-8 h-8" />
                <div>
                  <h3 className="text-2xl font-bold">Vehículos</h3>
                  <p className="text-green-100">Total: {vehiculos.length}</p>
                </div>
              </div>
              <div className="p-6 max-h-[500px] overflow-y-auto">
                {vehiculos.map((vehiculo, idx) => (
                  <div
                    key={idx}
                    className="p-4 rounded-xl hover:bg-teal-50 transition-all border-b border-teal-100 last:border-0 transform hover:scale-105"
                  >
                    <div className="flex items-center gap-3 mb-2">
                      <Car className="w-6 h-6 text-teal-600" />
                      <span className="font-bold text-xl text-teal-700">{vehiculo.PLACA}</span>
                    </div>
                    <div className="text-sm text-gray-600 ml-9">
                      <span className="font-semibold">{vehiculo.MARCA}</span> • {vehiculo.CLASE} • Modelo {vehiculo.MODELO}
                    </div>
                  </div>
                ))}
              </div>
            </div>
          </div>
        )}

        {vista === 'sortear' && (
          <div className="max-w-5xl mx-auto">
            {!animando && (
              <div className="bg-white rounded-3xl shadow-2xl p-16 text-center border-4 border-green-200 animate-bounce-in relative overflow-hidden">
                <div className="absolute inset-0 bg-gradient-to-br from-emerald-50 to-teal-50 opacity-50"></div>
                <div className="relative z-10">
                  <div className="w-40 h-40 bg-gradient-to-br from-green-400 via-emerald-500 to-teal-500 rounded-full flex items-center justify-center mx-auto mb-8 animate-pulse-border shadow-2xl">
                    <Shuffle className="w-20 h-20 text-white animate-spin-slow" />
                  </div>
                  <h2 className="text-5xl font-bold text-gray-800 mb-6">
                    ¿Listo para el Sorteo?
                  </h2>
                  <p className="text-gray-600 text-xl mb-8">
                    Se asignará un vehículo de manera <span className="font-bold text-emerald-600">aleatoria</span> y <span className="font-bold text-emerald-600">transparente</span>
                  </p>
                  
                  <div className="mb-10">
                    <label className="block text-gray-700 text-lg font-bold mb-4">
                      ¿Cuántos sorteos deseas realizar?
                    </label>
                    <div className="flex items-center justify-center gap-4">
                      <button
                        onClick={() => setNumeroSorteos(Math.max(1, numeroSorteos - 1))}
                        className="w-12 h-12 bg-emerald-100 hover:bg-emerald-200 rounded-xl font-bold text-2xl text-emerald-700 transition-all transform hover:scale-110"
                      >
                        -
                      </button>
                      <input
                        type="number"
                        min="1"
                        max="50"
                        value={numeroSorteos}
                        onChange={(e) => setNumeroSorteos(Math.max(1, Math.min(50, parseInt(e.target.value) || 1)))}
                        className="w-32 h-16 text-center text-3xl font-bold border-4 border-emerald-300 rounded-2xl focus:outline-none focus:border-emerald-500"
                      />
                      <button
                        onClick={() => setNumeroSorteos(Math.min(50, numeroSorteos + 1))}
                        className="w-12 h-12 bg-emerald-100 hover:bg-emerald-200 rounded-xl font-bold text-2xl text-emerald-700 transition-all transform hover:scale-110"
                      >
                        +
                      </button>
                    </div>
                    <p className="text-sm text-gray-500 mt-3">Se realizarán {numeroSorteos} sorteo{numeroSorteos > 1 ? 's' : ''} consecutivo{numeroSorteos > 1 ? 's' : ''}</p>
                  </div>

                  <button
                    onClick={realizarSorteos}
                    className="bg-gradient-to-r from-green-500 via-emerald-600 to-teal-600 text-white px-16 py-6 rounded-2xl font-bold text-2xl hover:shadow-2xl transform hover:scale-110 transition-all flex items-center gap-4 mx-auto animate-pulse-border"
                  >
                    <Zap className="w-8 h-8" />
                    Iniciar Sorteo{numeroSorteos > 1 ? 's' : ''}
                    <Sparkles className="w-8 h-8" />
                  </button>
                </div>
              </div>
            )}

            {animando && (
              <div className="bg-white rounded-3xl shadow-2xl p-10 border-4 border-emerald-300">
                <div className="text-center mb-10">
                  <h3 className="text-4xl font-bold text-transparent bg-clip-text bg-gradient-to-r from-emerald-600 to-teal-600 mb-4 animate-pulse">
                    🎲 Realizando Sorteo {sorteoActualNumero} de {numeroSorteos}
                  </h3>
                  {vehiculoGirando && (
                    <div className="bg-gradient-to-r from-emerald-100 to-teal-100 rounded-2xl p-6 animate-bounce-in border-2 border-emerald-300 animate-shake">
                      <div className="flex items-center justify-center gap-4 text-2xl">
                        <Car className="w-10 h-10 text-emerald-600 animate-bounce" />
                        <span className="font-bold text-emerald-700">{vehiculoGirando.PLACA}</span>
                        <span className="text-gray-600">•</span>
                        <span className="text-gray-700">{vehiculoGirando.MARCA}</span>
                      </div>
                    </div>
                  )}
                </div>
                
                <div className="space-y-4">
                  {conductores.map((conductor, idx) => (
                    <div
                      key={idx}
                      className={`p-6 rounded-2xl transition-all duration-700 ${
                        idx === indiceSorteando
                          ? 'bg-gradient-to-r from-green-200 via-emerald-200 to-teal-200 scale-110 shadow-2xl border-4 border-emerald-400 animate-pulse-border'
                          : idx < indiceSorteando
                          ? 'bg-emerald-50 border-2 border-emerald-200'
                          : 'bg-white border-2 border-gray-200'
                      }`}
                    >
                      <div className="flex items-center justify-between">
                        <div className="flex items-center gap-4">
                          {idx < indiceSorteando && (
                            <div className="w-10 h-10 bg-green-500 rounded-full flex items-center justify-center animate-bounce-in">
                              <Check className="w-6 h-6 text-white" />
                            </div>
                          )}
                          {idx === indiceSorteando && (
                            <div className="relative">
                              <div className="w-10 h-10 border-4 border-emerald-500 border-t-transparent rounded-full animate-spin"></div>
                              <Sparkles className="w-5 h-5 text-yellow-500 absolute top-1/2 left-1/2 transform -translate-x-1/2 -translate-y-1/2" />
                            </div>
                          )}
                          {idx > indiceSorteando && (
                            <div className="w-10 h-10 bg-gray-200 rounded-full flex items-center justify-center">
                              <span className="text-gray-500 font-bold">{idx + 1}</span>
                            </div>
                          )}
                          <span className={`font-bold text-xl ${
                            idx === indiceSorteando ? 'text-emerald-700 text-2xl' : 'text-gray-700'
                          }`}>
                            {conductor}
                          </span>
                        </div>
                        {idx === indiceSorteando && (
                          <div className="flex gap-2">
                            <Sparkles className="w-8 h-8 text-yellow-500 animate-bounce" style={{animationDelay: '0s'}} />
                            <Sparkles className="w-8 h-8 text-yellow-400 animate-bounce" style={{animationDelay: '0.1s'}} />
                            <Sparkles className="w-8 h-8 text-yellow-500 animate-bounce" style={{animationDelay: '0.2s'}} />
                          </div>
                        )}
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>
        )}

        {vista === 'resultados' && (
          <div className="max-w-7xl mx-auto animate-slideUp">
            {!sorteoSeleccionado ? (
              <>
                <div className="bg-white rounded-2xl shadow-2xl p-8 mb-6 border-2 border-emerald-300">
                  <div className="flex justify-between items-center mb-6">
                    <div className="flex items-center gap-4">
                      <Trophy className="w-10 h-10 text-emerald-600" />
                      <div>
                        <h3 className="text-3xl font-bold text-gray-800">Historial de Sorteos</h3>
                        <p className="text-gray-600">Total: {historialSorteos.length} sorteo{historialSorteos.length !== 1 ? 's' : ''} realizado{historialSorteos.length !== 1 ? 's' : ''}</p>
                      </div>
                    </div>
                    <div className="flex gap-3">
                      <button
                        onClick={seleccionarTodos}
                        className="bg-emerald-100 text-emerald-700 px-6 py-3 rounded-xl font-bold hover:bg-emerald-200 transition-all flex items-center gap-2 transform hover:scale-105"
                      >
                        <Check className="w-5 h-5" />
                        {sorteosSeleccionados.length === historialSorteos.length ? 'Deseleccionar Todos' : 'Seleccionar Todos'}
                      </button>
                      <button
                        onClick={descargarResultados}
                        disabled={sorteosSeleccionados.length === 0}
                        className={`px-6 py-3 rounded-xl font-bold transition-all flex items-center gap-3 shadow-lg transform hover:scale-105 ${
                          sorteosSeleccionados.length === 0
                            ? 'bg-gray-300 text-gray-500 cursor-not-allowed'
                            : 'bg-gradient-to-r from-emerald-600 to-green-600 text-white hover:shadow-2xl'
                        }`}
                      >
                        <Download className="w-5 h-5" />
                        Descargar Seleccionados ({sorteosSeleccionados.length})
                      </button>
                    </div>
                  </div>

                  {historialSorteos.length === 0 ? (
                    <div className="text-center py-16">
                      <div className="w-32 h-32 bg-gray-100 rounded-full flex items-center justify-center mx-auto mb-6">
                        <List className="w-16 h-16 text-gray-400" />
                      </div>
                      <h4 className="text-2xl font-bold text-gray-600 mb-3">No hay sorteos realizados</h4>
                      <p className="text-gray-500 mb-6">Ve a la pestaña "Realizar Sorteo" para crear tu primer sorteo</p>
                      <button
                        onClick={() => setVista('sortear')}
                        className="bg-gradient-to-r from-emerald-600 to-green-600 text-white px-8 py-3 rounded-xl font-bold hover:shadow-lg transition-all transform hover:scale-105"
                      >
                        Ir a Sortear
                      </button>
                    </div>
                  ) : (
                    <div className="grid gap-4">
                      {historialSorteos.map((sorteo) => (
                        <div
                          key={sorteo.id}
                          className={`border-2 rounded-xl p-6 transition-all hover:shadow-lg cursor-pointer transform hover:scale-102 ${
                            sorteosSeleccionados.includes(sorteo.id)
                              ? 'border-emerald-500 bg-emerald-50'
                              : 'border-gray-200 hover:border-emerald-300'
                          }`}
                        >
                          <div className="flex items-center justify-between">
                            <div className="flex items-center gap-4 flex-1">
                              <input
                                type="checkbox"
                                checked={sorteosSeleccionados.includes(sorteo.id)}
                                onChange={() => toggleSeleccionSorteo(sorteo.id)}
                                className="w-6 h-6 rounded border-2 border-emerald-500 text-emerald-600 focus:ring-2 focus:ring-emerald-500 cursor-pointer"
                              />
                              <div className="w-16 h-16 bg-gradient-to-br from-emerald-500 to-green-600 rounded-xl flex items-center justify-center text-white font-bold text-2xl shadow-lg">
                                {sorteo.numero}
                              </div>
                              <div className="flex-1">
                                <h4 className="text-xl font-bold text-gray-800 mb-1">Sorteo #{sorteo.numero}</h4>
                                <div className="flex items-center gap-4 text-sm text-gray-600">
                                  <span className="flex items-center gap-1">
                                    <Clock className="w-4 h-4" />
                                    {sorteo.fecha}
                                  </span>
                                  <span className="flex items-center gap-1">
                                    <Users className="w-4 h-4" />
                                    {sorteo.asignaciones.length} asignaciones
                                  </span>
                                </div>
                                <div className="text-xs text-gray-400 mt-1 font-mono">ID: {sorteo.id}</div>
                              </div>
                            </div>
                            <button
                              onClick={() => setSorteoSeleccionado(sorteo)}
                              className="bg-emerald-600 text-white px-6 py-3 rounded-xl font-bold hover:bg-emerald-700 transition-all flex items-center gap-2 transform hover:scale-105"
                            >
                              Ver Detalles
                              <ChevronRight className="w-5 h-5" />
                            </button>
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </div>

                {historialSorteos.length > 0 && (
                  <div className="text-center">
                    <button
                      onClick={() => setVista('sortear')}
                      className="bg-gradient-to-r from-emerald-600 via-green-600 to-teal-600 text-white px-12 py-4 rounded-2xl font-bold text-lg hover:shadow-2xl transform hover:scale-110 transition-all flex items-center gap-3 mx-auto"
                    >
                      <Shuffle className="w-6 h-6" />
                      Realizar Nuevo Sorteo
                      <Sparkles className="w-6 h-6" />
                    </button>
                  </div>
                )}
              </>
            ) : (
              <div>
                <button
                  onClick={() => setSorteoSeleccionado(null)}
                  className="mb-6 bg-gray-100 hover:bg-gray-200 text-gray-700 px-6 py-3 rounded-xl font-semibold transition-all flex items-center gap-2 transform hover:scale-105"
                >
                  ← Volver al listado
                </button>

                <div className="bg-white rounded-2xl shadow-2xl overflow-hidden border-4 border-emerald-300">
                  <div className="bg-gradient-to-r from-emerald-600 via-green-600 to-teal-600 text-white px-8 py-6">
                    <div className="flex justify-between items-center">
                      <div className="flex items-center gap-4">
                        <Trophy className="w-10 h-10" />
                        <div>
                          <h3 className="text-3xl font-bold">Sorteo #{sorteoSeleccionado.numero}</h3>
                          <p className="text-emerald-100 flex items-center gap-2 mt-1">
                            <Clock className="w-4 h-4" />
                            {sorteoSeleccionado.fecha}
                          </p>
                          <p className="text-emerald-100 text-xs font-mono mt-1">ID: {sorteoSeleccionado.id}</p>
                        </div>
                      </div>
                    </div>
                  </div>
                  
                  <div className="overflow-x-auto">
                    <table className="w-full">
                      <thead className="bg-gradient-to-r from-emerald-50 to-teal-50">
                        <tr>
                          <th className="px-6 py-4 text-left text-sm font-bold text-emerald-700 uppercase">#</th>
                          <th className="px-6 py-4 text-left text-sm font-bold text-emerald-700 uppercase">Conductor</th>
                          <th className="px-6 py-4 text-left text-sm font-bold text-emerald-700 uppercase">Placa</th>
                          <th className="px-6 py-4 text-left text-sm font-bold text-emerald-700 uppercase">Marca</th>
                          <th className="px-6 py-4 text-left text-sm font-bold text-emerald-700 uppercase">Clase</th>
                          <th className="px-6 py-4 text-left text-sm font-bold text-emerald-700 uppercase">Modelo</th>
                          <th className="px-6 py-4 text-left text-sm font-bold text-emerald-700 uppercase">Pasajeros</th>
                          <th className="px-6 py-4 text-left text-sm font-bold text-emerald-700 uppercase">Centro Costo</th>
                          <th className="px-6 py-4 text-left text-sm font-bold text-emerald-700 uppercase">Nombre Centro</th>
                          <th className="px-6 py-4 text-left text-sm font-bold text-emerald-700 uppercase">Tipo</th>
                          <th className="px-6 py-4 text-left text-sm font-bold text-emerald-700 uppercase">Línea</th>
                          <th className="px-6 py-4 text-left text-sm font-bold text-emerald-700 uppercase">Cilindros</th>
                          <th className="px-6 py-4 text-left text-sm font-bold text-emerald-700 uppercase">Combustible</th>
                          <th className="px-6 py-4 text-left text-sm font-bold text-emerald-700 uppercase">Aire</th>
                        </tr>
                      </thead>
                      <tbody>
                        {sorteoSeleccionado.asignaciones.map((asig, idx) => (
                          <tr 
                            key={idx} 
                            className={`${idx % 2 === 0 ? 'bg-white' : 'bg-emerald-50/30'} hover:bg-emerald-100 transition-colors`}
                          >
                            <td className="px-6 py-4 text-sm">
                              <div className="w-8 h-8 bg-emerald-500 text-white rounded-full flex items-center justify-center font-bold">
                                {idx + 1}
                              </div>
                            </td>
                            <td className="px-6 py-4 text-sm font-bold text-gray-800">{asig.conductor}</td>
                            <td className="px-6 py-4 text-sm">
                              <span className="bg-emerald-600 text-white px-3 py-2 rounded-lg font-mono font-bold shadow">
                                {asig.vehiculo.PLACA}
                              </span>
                            </td>
                            <td className="px-6 py-4 text-sm font-semibold text-gray-700">{asig.vehiculo.MARCA}</td>
                            <td className="px-6 py-4 text-sm text-gray-600">{asig.vehiculo.CLASE}</td>
                            <td className="px-6 py-4 text-sm text-gray-600">{asig.vehiculo.MODELO}</td>
                            <td className="px-6 py-4 text-sm text-gray-600">{asig.vehiculo.PASAJEROS}</td>
                            <td className="px-6 py-4 text-sm text-gray-600">{asig.vehiculo['CENTRO DE COSTO'] || asig.vehiculo.CENTRODECOSTO || 'N/A'}</td>
                            <td className="px-6 py-4 text-sm text-gray-600">{asig.vehiculo['NOMBRE CENTRO DE COSTO'] || asig.vehiculo.NOMBRECENTRODECOSTO || 'N/A'}</td>
                            <td className="px-6 py-4 text-sm text-gray-600">{asig.vehiculo.TIPO || 'N/A'}</td>
                            <td className="px-6 py-4 text-sm text-gray-600">{asig.vehiculo.LINEA || 'N/A'}</td>
                            <td className="px-6 py-4 text-sm text-gray-600">{asig.vehiculo['CIL.'] || 'N/A'}</td>
                            <td className="px-6 py-4 text-sm text-gray-600">{asig.vehiculo.COMBUSTIBLE || 'N/A'}</td>
                            <td className="px-6 py-4 text-sm text-gray-600">{asig.vehiculo.AIRE || 'N/A'}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
};

export default SorteoVehiculosApp;