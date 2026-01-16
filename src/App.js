import React, { useState, useEffect } from 'react';
import * as XLSX from 'xlsx';
import Swal from 'sweetalert2';
import './App.css';

function App() {
  const [carrito, setCarrito] = useState([]);
  const [productos, setProductos] = useState([]);

  // ---------------- FIREBASE -----------------
  const [firebaseDb, setFirebaseDb] = useState(null);

  useEffect(() => {
    const initFirebase = async () => {
      const [{ initializeApp }, { getDatabase, ref, set, get, child }] = await Promise.all([
        import('https://www.gstatic.com/firebasejs/12.4.0/firebase-app.js'),
        import('https://www.gstatic.com/firebasejs/12.4.0/firebase-database.js')
      ]);

      const firebaseConfig = {
        apiKey: "AIzaSyDIt8zgEby0fXJccf02lSGhbV8JbWCDMAQ",
        authDomain: "caja-rapida-714f5.firebaseapp.com",
        databaseURL: "https://caja-rapida-714f5-default-rtdb.firebaseio.com",
        projectId: "caja-rapida-714f5",
        storageBucket: "caja-rapida-714f5.firebasestorage.app",
        messagingSenderId: "489734169347",
        appId: "1:489734169347:web:20e9d3c0d45d57a4f2bf36"
      };

      const app = initializeApp(firebaseConfig);
      const db = getDatabase(app);

      setFirebaseDb({ db, ref, set, get, child });
    };

    initFirebase();
  }, []);

  // ---------------- FUNCIONES -----------------
  const formatearPrecio = (valor) =>
    valor.toLocaleString('es-AR', { style: 'currency', currency: 'ARS', minimumFractionDigits: 0 });

  const agregarAlCarrito = (producto) => {
    setCarrito(prev => {
      const existe = prev.find(p => p.id === producto.id);
      if (existe) return prev.map(p => p.id === producto.id ? { ...p, cantidad: p.cantidad + 1 } : p);
      else return [...prev, { ...producto, cantidad: 1 }];
    });
  };

  const eliminarDelCarrito = (id) => setCarrito(prev => prev.filter(item => item.id !== id));

  const calcularTotal = () => carrito.reduce((acc, prod) => acc + prod.precio * prod.cantidad, 0);

  const imprimir = () => {
    Swal.fire({ title: 'Esperando para Imprimir...', icon: 'info', showConfirmButton: false, timer: 1500 });

    setTimeout(() => {
      const contenido = document.getElementById('ticket-impresion');
      const ventana = window.open('', '_blank', 'width=600,height=800');
      if (!ventana) return;

      ventana.document.write(`
        <html>
          <head>
            <title>Ticket</title>
            <style>
              body { font-family: monospace; margin: 20px; }
              table { width: 100%; border-collapse: collapse; font-size: 13px; }
              th, td { border-bottom: 1px solid #ccc; padding: 4px; text-align: left; }
              h3 { text-align: right; margin-top: 10px; }
            </style>
          </head>
          <body>${contenido.innerHTML}</body>
        </html>
      `);
      ventana.document.close();
      ventana.focus();
      ventana.print();

      setTimeout(() => {
        ventana.print();
        ventana.close();
        Swal.fire({ title: '¡Compra exitosa!', text: 'Te esperan en caja.', icon: 'success', confirmButtonText: 'OK' });
        setCarrito([]);
      }, 1500);
    }, 1600);
  };

  // ---------------- CARGAR PRODUCTOS DESDE FIREBASE -----------------
  useEffect(() => {
    if (!firebaseDb) return;

    const cargarProductos = async () => {
      try {
        const dbRef = firebaseDb.ref(firebaseDb.db, 'productos');
        const snapshot = await firebaseDb.get(dbRef);
        if (snapshot.exists()) setProductos(snapshot.val());
        else setProductos([]);
      } catch (error) {
        console.error("Error leyendo productos desde Firebase:", error);
      }
    };

    cargarProductos();
  }, [firebaseDb]);

  // ---------------- INGRESO MÁGICO -----------------
  const abrirIngresoMagico = React.useCallback(async () => {
  if (!firebaseDb) return Swal.fire({ title: 'Firebase no cargado', icon: 'error' });

    const { value: file } = await Swal.fire({
      title: '🔮 Ingreso Mágico',
      html: `<p>Subí tu archivo Excel con las columnas:</p>
             <strong>CODIGO | DESCRIPCION | PRECIO | URL</strong><br><br>
             <input type="file" id="fileInput" accept=".xlsx, .xls" class="swal2-input" />`,
      showCancelButton: true,
      confirmButtonText: 'Cargar',
      preConfirm: () => {
        const input = Swal.getPopup().querySelector('#fileInput');
        if (!input.files[0]) { Swal.showValidationMessage('Seleccioná un archivo'); return false; }
        return input.files[0];
      }
    });

    if (!file) return;

    const reader = new FileReader();
    reader.onload = async (evt) => {
      const data = new Uint8Array(evt.target.result);
      const workbook = XLSX.read(data, { type: 'array' });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const json = XLSX.utils.sheet_to_json(sheet, { header: 1 });

      const nuevos = json.slice(1)
        .filter(fila => fila[1] != null)
        .map((fila, i) => ({
          id: i + 1,
          codigo: fila[0] != null ? String(fila[0]) : '',
          titulo: fila[1] != null ? String(fila[1]).trim() : '',
          precio: fila[2] != null && !isNaN(fila[2]) ? Number(fila[2]) : 0,
          imagen: fila[3] != null ? String(fila[3]).trim() : ''
        }));

      try {
        const dbRef = firebaseDb.ref(firebaseDb.db, 'productos');
        await firebaseDb.set(dbRef, nuevos);
        setProductos(nuevos);
        Swal.fire({ title: '✅ Excel cargado', text: `Se guardaron ${nuevos.length} productos en Firebase.`, icon: 'success' });
      } catch (error) {
        Swal.fire({ title: '❌ Error al guardar en Firebase', text: error.message, icon: 'error' });
      }
    };
    reader.readAsArrayBuffer(file);
}, [firebaseDb]);
useEffect(() => {
  const handleKey = (e) => { if (e.ctrlKey && e.key === 'm') abrirIngresoMagico(); };
  window.addEventListener('keydown', handleKey);
  return () => window.removeEventListener('keydown', handleKey);
}, [abrirIngresoMagico]);



  // ---------------- RENDER -----------------
  return (
    <div className="container">
      <header className="encabezado">
        <div className="logo-texto">
          <img src="logo-ferreteria.png" alt="Logo" className="logo" />
          <span className="slogan">¡Tus compras de corralón más rápidas!</span>
        </div>
      </header>

      <div className="contenido">
        <div className="productos">
          {productos.map((prod) => {
            const imagenLimpia = (prod.imagen || "").trim();
            return (
              <div key={prod.id} className="producto">
                <div className="col-img">
                  <img src={imagenLimpia} alt={prod.titulo} loading="lazy"
                    onError={(e) => { if (!e.target.dataset.fallback) { e.target.dataset.fallback = "true"; e.target.src = "products/placeholder.png"; } }} />
                </div>
                <div className="col-info">
                  <h4>{prod.titulo}</h4>
                  <p>{formatearPrecio(prod.precio)}</p>
                </div>
                <div className="col-btn">
                  <button onClick={() => agregarAlCarrito(prod)}>Agregar</button>
                </div>
              </div>
            );
          })}
        </div>

        <div className="carrito">
          <div id="ticket-impresion">
            <div className="encabezado-ticket solo-print">
              <h2>Caja Rápida - Ferreteria Casanoves </h2>
            </div>
            <table>
              <thead><tr><th>Producto</th><th>Cant.</th><th>Precio</th></tr></thead>
              <tbody>
                {carrito.map(item => (
                  <tr key={item.id}>
                    <td>{item.titulo}</td>
                    <td>{item.cantidad}</td>
                    <td>{formatearPrecio(item.precio * item.cantidad)}</td>
                    <td><button onClick={() => eliminarDelCarrito(item.id)} className="eliminar eliminar-print">X</button></td>
                  </tr>
                ))}
              </tbody>
            </table>
            <h3>Total: {formatearPrecio(calcularTotal())}</h3>
          </div>
          <button onClick={imprimir}>Ir a Caja</button>
        </div>
      </div>

      <footer className="footer">
        <p>Sistema creado por Pablo M. Casanoves</p>
      </footer>
    </div>
  );
}

export default App;
