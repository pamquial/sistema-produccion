<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Sistema de Gestión de Producción</title>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    <!-- Firebase App (el núcleo de Firebase SDK) -->
    <script src="https://www.gstatic.com/firebasejs/8.10.1/firebase-app.js"></script>
    <!-- Firebase Firestore -->
    <script src="https://www.gstatic.com/firebasejs/8.10.1/firebase-firestore.js"></script>
    <style>
        :root {
            --primary: #2c3e50;
            --secondary: #3498db;
            --accent: #e74c3c;
            --light: #ecf0f1;
            --success: #2ecc71;
            --warning: #f39c12;
            --cheese: #f1c40f;
            --pitmaster: #9b59b6;
        }
        
        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
        }
        
        body {
            background-color: #f5f7fa;
            color: #333;
            line-height: 1.6;
            padding: 20px;
        }
        
        .container {
            max-width: 1600px;
            margin: 0 auto;
            background: white;
            border-radius: 8px;
            box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);
            overflow: hidden;
        }
        
        header {
            background: var(--primary);
            color: white;
            padding: 20px;
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
        }
        
        .brand-selector {
            display: flex;
            gap: 10px;
            margin: 10px 0;
        }
        
        .brand-btn {
            padding: 10px 20px;
            border: none;
            border-radius: 4px;
            cursor: pointer;
            font-weight: bold;
        }
        
        .brand-cheese {
            background: var(--cheese);
            color: #333;
        }
        
        .brand-pitmaster {
            background: var(--pitmaster);
            color: white;
        }
        
        .brand-active {
            opacity: 1;
            transform: scale(1.05);
        }
        
        .brand-inactive {
            opacity: 0.7;
        }
        
        h1, h2, h3 {
            margin-bottom: 15px;
        }
        
        .tabs {
            display: flex;
            background: var(--light);
            flex-wrap: wrap;
        }
        
        .tab {
            padding: 15px 20px;
            cursor: pointer;
            transition: all 0.3s;
            text-align: center;
            flex: 1;
            min-width: 120px;
        }
        
        .tab.active {
            background: var(--secondary);
            color: white;
            font-weight: bold;
        }
        
        .tab-content {
            display: none;
            padding: 25px;
        }
        
        .tab-content.active {
            display: block;
        }
        
        table {
            width: 100%;
            border-collapse: collapse;
            margin: 15px 0;
        }
        
        th, td {
            padding: 12px 15px;
            text-align: left;
            border-bottom: 1px solid #ddd;
        }
        
        th {
            background-color: var(--light);
            font-weight: bold;
        }
        
        tr:hover {
            background-color: #f9f9f9;
        }
        
        .form-group {
            margin-bottom: 15px;
        }
        
        label {
            display: block;
            margin-bottom: 5px;
            font-weight: bold;
        }
        
        input, select, textarea {
            width: 100%;
            padding: 10px;
            border: 1px solid #ddd;
            border-radius: 4px;
            font-size: 16px;
        }
        
        button {
            background: var(--secondary);
            color: white;
            border: none;
            padding: 12px 20px;
            border-radius: 4px;
            cursor: pointer;
            font-size: 16px;
            transition: background 0.3s;
            margin: 5px;
        }
        
        button:hover {
            background: var(--primary);
        }
        
        .btn-danger {
            background: var(--accent);
        }
        
        .btn-danger:hover {
            background: #c0392b;
        }
        
        .btn-success {
            background: var(--success);
        }
        
        .btn-success:hover {
            background: #27ae60;
        }
        
        .btn-warning {
            background: var(--warning);
        }
        
        .production-result {
            background: var(--success);
            color: white;
            padding: 15px;
            border-radius: 8px;
            margin-top: 20px;
            text-align: center;
            font-size: 18px;
            font-weight: bold;
        }
        
        .export-buttons {
            display: flex;
            justify-content: flex-end;
            margin: 20px 0;
            flex-wrap: wrap;
            gap: 10px;
        }
        
        .ingrediente-receta {
            display: grid;
            grid-template-columns: 2fr 1fr 1fr auto;
            gap: 10px;
            margin-bottom: 10px;
            align-items: center;
        }
        
        .calculator-receta {
            display: grid;
            grid-template-columns: 2fr 1fr auto;
            gap: 10px;
            margin-bottom: 15px;
            align-items: center;
        }
        
        .production-summary {
            background: var(--light);
            padding: 15px;
            border-radius: 8px;
            margin-top: 20px;
        }
        
        .search-box {
            margin-bottom: 15px;
        }
        
        .search-box input {
            width: 100%;
            padding: 10px;
            border: 1px solid #ddd;
            border-radius: 4px;
            font-size: 16px;
        }
        
        .historical-data {
            margin-top: 30px;
        }
        
        .stats-grid {
            display: grid;
            grid-template-columns: repeat(auto-fill, minmax(250px, 1fr));
            gap: 15px;
            margin-top: 20px;
        }
        
        .stat-card {
            background: var(--light);
            padding: 15px;
            border-radius: 8px;
            text-align: center;
        }
        
        .stat-value {
            font-size: 24px;
            font-weight: bold;
            margin: 10px 0;
        }
        
        .ingrediente-item {
            display: grid;
            grid-template-columns: 1fr 1fr auto;
            gap: 10px;
            margin-bottom: 10px;
            align-items: center;
        }
        
        .production-item {
            display: grid;
            grid-template-columns: 2fr 1fr auto;
            gap: 10px;
            margin-bottom: 10px;
            align-items: center;
        }
        
        .calculator-container {
            background: var(--light);
            padding: 20px;
            border-radius: 8px;
            margin-bottom: 20px;
        }
        
        .calculator-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 15px;
        }
        
        .calculator-buttons {
            display: flex;
            gap: 10px;
            margin-top: 15px;
        }
        
        .status-message {
            padding: 10px;
            margin: 10px 0;
            border-radius: 4px;
            text-align: center;
            display: none;
        }
        
        .status-success {
            background-color: #d4edda;
            color: #155724;
            border: 1px solid #c3e6cb;
        }
        
        .status-error {
            background-color: #f8d7da;
            color: #721c24;
            border: 1px solid #f5c6cb;
        }
        
        .week-display {
            background-color: var(--light);
            padding: 15px;
            border-radius: 8px;
            margin: 15px 0;
            font-weight: bold;
        }
        
        .loading {
            display: inline-block;
            width: 20px;
            height: 20px;
            border: 3px solid rgba(255,255,255,.3);
            border-radius: 50%;
            border-top-color: #fff;
            animation: spin 1s ease-in-out infinite;
        }
        
        @keyframes spin {
            to { transform: rotate(360deg); }
        }
        
        @media (max-width: 768px) {
            .tabs {
                flex-direction: column;
            }
            
            .export-buttons {
                flex-direction: column;
            }
            
            .ingrediente-receta, .calculator-receta, .ingrediente-item, .production-item {
                grid-template-columns: 1fr;
            }
            
            .stats-grid {
                grid-template-columns: 1fr;
            }
            
            .calculator-header {
                flex-direction: column;
                align-items: flex-start;
            }
            
            .calculator-buttons {
                flex-direction: column;
            }
        }
    </style>
</head>
<body>
    <div class="container">
        <header>
            <h1>Sistema de Gestión de Producción</h1>
            <div class="brand-selector">
                <button class="brand-btn brand-cheese brand-active" id="brand-cheese">Cheese´N Burger</button>
                <button class="brand-btn brand-pitmaster brand-inactive" id="brand-pitmaster">Pit Masters</button>
            </div>
            <div class="export-buttons">
                <button class="btn-success" id="exportar-recetas">Exportar Recetas</button>
                <button class="btn-success" id="exportar-produccion">Exportar Producción</button>
                <button class="btn-success" id="exportar-historico">Exportar Histórico</button>
                <button class="btn-success" id="exportar-todo">Exportar Todo</button>
                <button class="btn-danger" id="limpiar-datos">Limpiar Datos</button>
            </div>
        </header>
        
        <div class="tabs">
            <div class="tab active" data-tab="ingredientes">Gestión de Ingredientes</div>
            <div class="tab" data-tab="recetas">Gestión de Recetas</div>
            <div class="tab" data-tab="produccion">Cálculo de Producción</div>
            <div class="tab" data-tab="calculadora">Calculadora de Producción</div>
            <div class="tab" data-tab="historico">Histórico y Análisis</div>
        </div>
        
        <div class="tab-content active" id="ingredientes">
            <h2>Gestión de Ingredientes</h2>
            <div id="status-ingredientes" class="status-message"></div>
            
            <div class="form-group">
                <label for="nombre-ingrediente">Nombre del Ingrediente:</label>
                <input type="text" id="nombre-ingrediente" placeholder="Nombre del ingrediente">
            </div>
            
            <div class="form-group">
                <label for="unidad-ingrediente">Unidad de Medida:</label>
                <select id="unidad-ingrediente">
                    <option value="g">Gramos (g)</option>
                    <option value="kg">Kilogramos (kg)</option>
                    <option value="ml">Mililitros (ml)</option>
                    <option value="l">Litros (l)</option>
                    <option value="unidades">Unidades</option>
                    <option value="otros">Otros</option>
                </select>
            </div>
            
            <button id="agregar-ingrediente">Agregar Ingrediente</button>
            
            <div class="search-box">
                <input type="text" id="buscar-ingrediente" placeholder="Buscar ingrediente...">
            </div>
            
            <h3>Ingredientes Existentes</h3>
            <table id="tabla-ingredientes">
                <thead>
                    <tr>
                        <th>Nombre</th>
                        <th>Unidad</th>
                        <th>Acciones</th>
                    </tr>
                </thead>
                <tbody>
                    <!-- Los ingredientes se agregarán aquí dinámicamente -->
                </tbody>
            </table>
        </div>
        
        <div class="tab-content" id="recetas">
            <h2>Gestión de Recetas - <span id="current-brand">Cheese´N Burger</span></h2>
            <div id="status-recetas" class="status-message"></div>
            
            <div class="form-group">
                <label for="nombre-receta">Nombre de la Receta:</label>
                <input type="text" id="nombre-receta" placeholder="Nombre de la receta">
            </div>
            
            <div class="form-group">
                <label for="categoria-receta">Categoría:</label>
                <select id="categoria-receta">
                    <option value="hamburguesas">Hamburguesas</option>
                    <option value="sandwichs">Sandwichs</option>
                    <option value="acompanamientos">Acompañamientos</option>
                    <option value="bebidas">Bebidas</option>
                    <option value="salsas">Salsas</option>
                    <option value="otros">Otros</option>
                </select>
            </div>
            
            <h3>Ingredientes</h3>
            <div id="ingredientes-receta">
                <!-- Los ingredientes de la receta se agregarán aquí -->
            </div>
            
            <div class="form-group">
                <button id="agregar-ingrediente-receta">+ Agregar Ingrediente</button>
            </div>
            
            <button id="guardar-receta">Guardar Receta</button>
            
            <div class="search-box">
                <input type="text" id="buscar-receta" placeholder="Buscar receta...">
            </div>
            
            <h3>Recetas Guardadas</h3>
            <table id="tabla-recetas">
                <thead>
                    <tr>
                        <th>Nombre</th>
                        <th>Categoría</th>
                        <th>Ingredientes</th>
                        <th>Acciones</th>
                    </tr>
                </thead>
                <tbody>
                    <!-- Las recetas se agregarán aquí dinámicamente -->
                </tbody>
            </table>
        </div>
        
        <div class="tab-content" id="produccion">
            <h2>Cálculo de Producción - <span id="current-brand-production">Cheese´N Burger</span></h2>
            <div id="status-produccion" class="status-message"></div>
            
            <div class="form-group">
                <label for="semana-produccion">Semana de producción:</label>
                <input type="week" id="semana-produccion">
            </div>
            
            <div id="rango-fechas" class="week-display">
                <!-- Aquí se mostrará el rango de fechas -->
            </div>
            
            <h3>Producción Semanal</h3>
            <p>Seleccione las recetas y la cantidad a producir de cada una:</p>
            
            <div id="produccion-multiple">
                <div class="production-item">
                    <select class="select-receta-prod">
                        <option value="">-- Seleccione una receta --</option>
                    </select>
                    <input type="number" class="cantidad-prod" placeholder="Cantidad" min="1" value="1">
                    <button class="btn-danger" onclick="quitarProduccion(this)">Quitar</button>
                </div>
            </div>
            
            <div class="form-group">
                <button id="agregar-produccion">+ Agregar otra receta</button>
            </div>
            
            <button id="calcular-produccion-multiple">Calcular Producción</button>
            
            <div id="resultado-produccion-multiple" class="production-result">
                <!-- El resultado del cálculo aparecerá aquí -->
            </div>
            
            <h3>Ingredientes Totales Requeridos</h3>
            <table id="tabla-ingredientes-totales">
                <thead>
                    <tr>
                        <th>Ingrediente</th>
                        <th>Cantidad Total</th>
                        <th>Unidad</th>
                    </tr>
                </thead>
                <tbody>
                    <!-- Los ingredientes totales se mostrarán aquí -->
                </tbody>
            </table>
            
            <div class="form-group" style="margin-top: 20px;">
                <button id="guardar-produccion-multiple" class="btn-success">Guardar Producción Semanal</button>
            </div>
        </div>
        
        <div class="tab-content" id="calculadora">
            <h2>Calculadora de Producción</h2>
            <div id="status-calculadora" class="status-message"></div>
            
            <p>Seleccione recetas de cualquier marca para calcular los ingredientes necesarios:</p>
            
            <div class="calculator-container">
                <div class="calculator-header">
                    <h3>Recetas Seleccionadas</h3>
                    <div>
                        <button id="agregar-receta-calculadora" class="btn-success">+ Agregar Receta</button>
                    </div>
                </div>
                
                <div id="recetas-calculadora">
                    <div class="production-item">
                        <select class="select-marca-calc">
                            <option value="cheese">Cheese´N Burger</option>
                            <option value="pitmaster">Pit Masters</option>
                        </select>
                        <select class="select-receta-calc">
                            <option value="">-- Seleccione una receta --</option>
                        </select>
                        <input type="number" class="cantidad-calc" placeholder="Cantidad" min="1" value="1">
                        <button class="btn-danger" onclick="quitarRecetaCalculadora(this)">Quitar</button>
                    </div>
                </div>
                
                <div class="calculator-buttons">
                    <button id="calcular-calculadora" class="btn-success">Calcular Ingredientes</button>
                    <button id="guardar-calculadora" class="btn-warning">Guardar Cálculo</button>
                    <button id="exportar-calculadora" class="btn-success">Exportar Cálculo</button>
                </div>
                
                <div id="resultado-calculadora" class="production-result" style="display: none;">
                    <!-- El resultado del cálculo aparecerá aquí -->
                </div>
                
                <h3>Ingredientes Totales Requeridos</h3>
                <table id="tabla-ingredientes-calculadora">
                    <thead>
                        <tr>
                            <th>Ingrediente</th>
                            <th>Cantidad Total</th>
                            <th>Unidad</th>
                        </tr>
                    </thead>
                    <tbody>
                        <!-- Los ingredientes totales se mostrarán aquí -->
                    </tbody>
                </table>
            </div>
            
            <div id="calculos-guardados-container" style="margin-top: 30px;">
                <h3>Cálculos Guardados</h3>
                <table id="tabla-calculos-guardados">
                    <thead>
                        <tr>
                            <th>Fecha</th>
                            <th>Recetas</th>
                            <th>Total Ingredientes</th>
                            <th>Acciones</th>
                        </tr>
                    </thead>
                    <tbody>
                        <!-- Los cálculos guardados se mostrarán aquí -->
                    </tbody>
                </table>
            </div>
        </div>
        
        <div class="tab-content" id="historico">
            <h2>Histórico y Análisis de Producción</h2>
            <div id="status-historico" class="status-message"></div>
            
            <div class="form-group">
                <label for="select-semana">Seleccionar Semana:</label>
                <select id="select-semana">
                    <option value="">-- Seleccione una semana --</option>
                </select>
            </div>
            
            <button id="cargar-produccion">Cargar Producción</button>
            
            <div id="detalle-produccion">
                <!-- El detalle de producción se mostrará aquí -->
            </div>
            
            <h3 style="margin-top: 30px;">Registros de Producción Semanal</h3>
            <table id="tabla-historico">
                <thead>
                    <tr>
                        <th>Semana (Fechas)</th>
                        <th>Recetas</th>
                        <th>Total Producción</th>
                        <th>Acciones</th>
                    </tr>
                </thead>
                <tbody>
                    <!-- El histórico se mostrará aquí -->
                </tbody>
            </table>
        </div>
    </div>

    <script>
        // Configuración de Firebase
        const firebaseConfig = {
            apiKey: "TU_API_KEY",
            authDomain: "tu-proyecto.firebaseapp.com",
            projectId: "tu-proyecto",
            storageBucket: "tu-proyecto.appspot.com",
            messagingSenderId: "TU_SENDER_ID",
            appId: "TU_APP_ID"
        };
        
        // Inicializar Firebase
        firebase.initializeApp(firebaseConfig);
        const db = firebase.firestore();
        
        // Datos de la aplicación
        let currentBrand = 'cheese'; // 'cheese' o 'pitmaster'
        let ingredientes = [];
        let recetas = {
            cheese: [],
            pitmaster: []
        };
        let productionHistory = {
            cheese: [],
            pitmaster: []
        };
        let calculosGuardados = [];
        
        // Función para formatear fechas en formato dd/mm/aaaa
        function formatDate(date) {
            const day = date.getDate().toString().padStart(2, '0');
            const month = (date.getMonth() + 1).toString().padStart(2, '0');
            const year = date.getFullYear();
            return `${day}/${month}/${year}`;
        }
        
        // Función para obtener el rango de fechas de una semana (de lunes a domingo)
        function getDateRangeFromWeek(weekString) {
            if (!weekString) return { start: null, end: null, formatted: '' };
            
            const [year, week] = weekString.split('-W');
            const firstDayOfYear = new Date(year, 0, 1);
            const daysToFirstMonday = firstDayOfYear.getDay() === 0 ? 1 : (8 - firstDayOfYear.getDay()) % 7;
            
            const startDate = new Date(year, 0, 1 + (week - 1) * 7 - firstDayOfYear.getDay() + daysToFirstMonday);
            const endDate = new Date(startDate);
            endDate.setDate(startDate.getDate() + 6);
            
            return {
                start: startDate,
                end: endDate,
                formatted: `${formatDate(startDate)} - ${formatDate(endDate)}`
            };
        }
        
        // Cargar datos desde Firebase al iniciar
        async function cargarDatos() {
            try {
                mostrarMensaje('status-ingredientes', 'Cargando datos desde la nube...', 'success');
                
                // Cargar ingredientes
                const ingredientesSnapshot = await db.collection('ingredientes').get();
                ingredientes = ingredientesSnapshot.docs.map(doc => doc.data());
                
                // Cargar recetas Cheese´N Burger
                const recetasCheeseSnapshot = await db.collection('recetas').where('marca', '==', 'cheese').get();
                recetas.cheese = recetasCheeseSnapshot.docs.map(doc => doc.data());
                
                // Cargar recetas Pit Masters
                const recetasPitmasterSnapshot = await db.collection('recetas').where('marca', '==', 'pitmaster').get();
                recetas.pitmaster = recetasPitmasterSnapshot.docs.map(doc => doc.data());
                
                // Cargar historial de producción
                const produccionCheeseSnapshot = await db.collection('produccion').where('marca', '==', 'cheese').get();
                productionHistory.cheese = produccionCheeseSnapshot.docs.map(doc => doc.data());
                
                const produccionPitmasterSnapshot = await db.collection('produccion').where('marca', '==', 'pitmaster').get();
                productionHistory.pitmaster = produccionPitmasterSnapshot.docs.map(doc => doc.data());
                
                // Cargar cálculos guardados
                const calculosSnapshot = await db.collection('calculos').get();
                calculosGuardados = calculosSnapshot.docs.map(doc => doc.data());
                
                // Establecer semana actual por defecto
                const hoy = new Date();
                const year = hoy.getFullYear();
                const weekNumber = getWeekNumber(hoy);
                const weekInput = document.getElementById('semana-produccion');
                weekInput.value = `${year}-W${weekNumber.toString().padStart(2, '0')}`;
                
                // Actualizar visualización de fechas
                actualizarVisualizacionFechas();
                
                actualizarInterfaz();
                actualizarSelectSemanas();
                actualizarTablaHistorico();
                actualizarCalculadora();
                actualizarTablaCalculosGuardados();
                
                mostrarMensaje('status-ingredientes', 'Datos cargados correctamente desde la nube.', 'success');
            } catch (error) {
                console.error("Error cargando datos:", error);
                mostrarMensaje('status-ingredientes', 'Error cargando datos. Usando almacenamiento local.', 'error');
                cargarDatosLocales();
            }
        }
        
        // Cargar datos desde localStorage como respaldo
        function cargarDatosLocales() {
            const ingredientesGuardados = localStorage.getItem('ingredientes');
            const recetasGuardadas = localStorage.getItem('recetas');
            const historicoGuardado = localStorage.getItem('productionHistory');
            const calculosGuardadosStorage = localStorage.getItem('calculosGuardados');
            
            if (ingredientesGuardados) {
                ingredientes = JSON.parse(ingredientesGuardados);
            }
            
            if (recetasGuardadas) {
                const datos = JSON.parse(recetasGuardadas);
                if (datos.cheese) recetas.cheese = datos.cheese;
                if (datos.pitmaster) recetas.pitmaster = datos.pitmaster;
            }
            
            if (historicoGuardado) {
                const datos = JSON.parse(historicoGuardado);
                if (datos.cheese) productionHistory.cheese = datos.cheese;
                if (datos.pitmaster) productionHistory.pitmaster = datos.pitmaster;
            }
            
            if (calculosGuardadosStorage) {
                calculosGuardados = JSON.parse(calculosGuardadosStorage);
            }
            
            // Establecer semana actual por defecto
            const hoy = new Date();
            const year = hoy.getFullYear();
            const weekNumber = getWeekNumber(hoy);
            const weekInput = document.getElementById('semana-produccion');
            weekInput.value = `${year}-W${weekNumber.toString().padStart(2, '0')}`;
            
            // Actualizar visualización de fechas
            actualizarVisualizacionFechas();
            
            actualizarInterfaz();
            actualizarSelectSemanas();
            actualizarTablaHistorico();
            actualizarCalculadora();
            actualizarTablaCalculosGuardados();
        }
        
        // Obtener número de semana
        function getWeekNumber(date) {
            const firstDayOfYear = new Date(date.getFullYear(), 0, 1);
            const pastDaysOfYear = (date - firstDayOfYear) / 86400000;
            return Math.ceil((pastDaysOfYear + firstDayOfYear.getDay() + 1) / 7);
        }
        
        // Actualizar visualización de fechas
        function actualizarVisualizacionFechas() {
            const weekInput = document.getElementById('semana-produccion');
            const fechaDisplay = document.getElementById('rango-fechas');
            const dateRange = getDateRangeFromWeek(weekInput.value);
            
            if (dateRange.formatted) {
                fechaDisplay.textContent = `Semana del ${dateRange.formatted}`;
            } else {
                fechaDisplay.textContent = 'Seleccione una semana para ver el rango de fechas';
            }
        }
        
        // Guardar datos en Firebase y localStorage
        async function guardarDatos() {
            try {
                // Guardar ingredientes
                for (const ingrediente of ingredientes) {
                    await db.collection('ingredientes').doc(ingrediente.nombre).set(ingrediente);
                }
                
                // Guardar recetas
                for (const receta of recetas.cheese) {
                    await db.collection('recetas').doc(`cheese_${receta.nombre}`).set({...receta, marca: 'cheese'});
                }
                for (const receta of recetas.pitmaster) {
                    await db.collection('recetas').doc(`pitmaster_${receta.nombre}`).set({...receta, marca: 'pitmaster'});
                }
                
                // Guardar historial de producción
                for (const produccion of productionHistory.cheese) {
                    await db.collection('produccion').doc(`cheese_${produccion.semana}`).set({...produccion, marca: 'cheese'});
                }
                for (const produccion of productionHistory.pitmaster) {
                    await db.collection('produccion').doc(`pitmaster_${produccion.semana}`).set({...produccion, marca: 'pitmaster'});
                }
                
                // Guardar cálculos
                for (const calculo of calculosGuardados) {
                    await db.collection('calculos').doc(calculo.fecha).set(calculo);
                }
                
                // También guardar en localStorage como respaldo
                localStorage.setItem('ingredientes', JSON.stringify(ingredientes));
                localStorage.setItem('recetas', JSON.stringify(recetas));
                localStorage.setItem('productionHistory', JSON.stringify(productionHistory));
                localStorage.setItem('calculosGuardados', JSON.stringify(calculosGuardados));
                
            } catch (error) {
                console.error("Error guardando datos en la nube:", error);
                // Si falla, guardar solo en localStorage
                localStorage.setItem('ingredientes', JSON.stringify(ingredientes));
                localStorage.setItem('recetas', JSON.stringify(recetas));
                localStorage.setItem('productionHistory', JSON.stringify(productionHistory));
                localStorage.setItem('calculosGuardados', JSON.stringify(calculosGuardados));
                mostrarMensaje('status-ingredientes', 'Error guardando en la nube. Datos guardados localmente.', 'error');
            }
        }
        
        // Cambiar entre marcas
        document.getElementById('brand-cheese').addEventListener('click', () => {
            currentBrand = 'cheese';
            document.getElementById('brand-cheese').classList.add('brand-active');
            document.getElementById('brand-cheese').classList.remove('brand-inactive');
            document.getElementById('brand-pitmaster').classList.add('brand-inactive');
            document.getElementById('brand-pitmaster').classList.remove('brand-active');
            actualizarInterfaz();
            actualizarSelectSemanas();
            actualizarTablaHistorico();
        });
        
        document.getElementById('brand-pitmaster').addEventListener('click', () => {
            currentBrand = 'pitmaster';
            document.getElementById('brand-pitmaster').classList.add('brand-active');
            document.getElementById('brand-pitmaster').classList.remove('brand-inactive');
            document.getElementById('brand-cheese').classList.add('brand-inactive');
            document.getElementById('brand-cheese').classList.remove('brand-active');
            actualizarInterfaz();
            actualizarSelectSemanas();
            actualizarTablaHistorico();
        });
        
        // Funcionalidad de pestañas
        document.querySelectorAll('.tab').forEach(tab => {
            tab.addEventListener('click', () => {
                const tabId = tab.getAttribute('data-tab');
                
                // Desactivar todas las pestañas y contenidos
                document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
                document.querySelectorAll('.tab-content').forEach(tc => tc.classList.remove('active'));
                
                // Activar la pestaña y contenido seleccionados
                tab.classList.add('active');
                document.getElementById(tabId).classList.add('active');
                
                // Si es la pestaña de calculadora, actualizar los selects
                if (tabId === 'calculadora') {
                    actualizarCalculadora();
                }
            });
        });
        
        // Actualizar visualización de fechas cuando cambia la semana
        document.getElementById('semana-produccion').addEventListener('change', actualizarVisualizacionFechas);
        
        // Gestión de ingredientes
        document.getElementById('agregar-ingrediente').addEventListener('click', async () => {
            const nombre = document.getElementById('nombre-ingrediente').value.trim();
            const unidad = document.getElementById('unidad-ingrediente').value;
            
            if (!nombre) {
                mostrarMensaje('status-ingredientes', 'Por favor, ingrese un nombre para el ingrediente.', 'error');
                return;
            }
            
            // Verificar si ya existe el ingrediente
            if (ingredientes.some(i => i.nombre.toLowerCase() === nombre.toLowerCase())) {
                mostrarMensaje('status-ingredientes', 'Ya existe un ingrediente con ese nombre.', 'error');
                return;
            }
            
            ingredientes.push({ nombre, unidad });
            actualizarTablaIngredientes();
            await guardarDatos();
            mostrarMensaje('status-ingredientes', 'Ingrediente agregado correctamente.', 'success');
            
            // Limpiar campo
            document.getElementById('nombre-ingrediente').value = '';
        });
        
        // Búsqueda de ingredientes
        document.getElementById('buscar-ingrediente').addEventListener('input', (e) => {
            const searchTerm = e.target.value.toLowerCase();
            const filas = document.querySelectorAll('#tabla-ingredientes tbody tr');
            
            filas.forEach(fila => {
                const nombre = fila.querySelector('td:first-child').textContent.toLowerCase();
                if (nombre.includes(searchTerm)) {
                    fila.style.display = '';
                } else {
                    fila.style.display = 'none';
                }
            });
        });
        
        function actualizarTablaIngredientes() {
            const tabla = document.getElementById('tabla-ingredientes').querySelector('tbody');
            tabla.innerHTML = '';
            
            // Ordenar alfabéticamente
            const ingredientesOrdenados = [...ingredientes].sort((a, b) => a.nombre.localeCompare(b.nombre));
            
            ingredientesOrdenados.forEach((ingrediente, index) => {
                const row = document.createElement('tr');
                row.innerHTML = `
                    <td>${ingrediente.nombre}</td>
                    <td>${ingrediente.unidad}</td>
                    <td>
                        <button class="btn-danger" onclick="eliminarIngrediente(${index})">Eliminar</button>
                    </td>
                `;
                tabla.appendChild(row);
            });
        }
        
        async function eliminarIngrediente(index) {
            // Verificar si el ingrediente está siendo usado en alguna receta
            const enUso = Object.values(recetas).some(recetasMarca => 
                recetasMarca.some(receta => 
                    receta.ingredientes.some(ing => ing.nombre === ingredientes[index].nombre)
                )
            );
            
            if (enUso) {
                mostrarMensaje('status-ingredientes', 'No se puede eliminar este ingrediente porque está siendo utilizado en una o más recetas.', 'error');
                return;
            }
            
            if (confirm('¿Está seguro de que desea eliminar este ingrediente?')) {
                ingredientes.splice(index, 1);
                actualizarTablaIngredientes();
                await guardarDatos();
                mostrarMensaje('status-ingredientes', 'Ingrediente eliminado correctamente.', 'success');
            }
        }
        
        // Actualizar toda la interfaz según la marca seleccionada
        function actualizarInterfaz() {
            const brandName = currentBrand === 'cheese' ? 'Cheese´N Burger' : 'Pit Masters';
            document.getElementById('current-brand').textContent = brandName;
            document.getElementById('current-brand-production').textContent = brandName;
            
            actualizarTablaIngredientes();
            actualizarTablaRecetas();
            actualizarSelectRecetas();
            actualizarSelectProduccion();
        }
        
        // Gestión de recetas
        document.getElementById('agregar-ingrediente-receta').addEventListener('click', () => {
            if (ingredientes.length === 0) {
                mostrarMensaje('status-recetas', 'Primero debe agregar ingredientes en la pestaña "Gestión de Ingredientes".', 'error');
                document.querySelector('[data-tab="ingredientes"]').click();
                return;
            }
            
            const contenedor = document.getElementById('ingredientes-receta');
            const div = document.createElement('div');
            div.className = 'ingrediente-receta';
            div.innerHTML = `
                <select class="ingrediente-select">
                    <option value="">-- Seleccione un ingrediente --</option>
                    ${ingredientes.map(i => `<option value="${i.nombre}" data-unidad="${i.unidad}">${i.nombre} (${i.unidad})</option>`).join('')}
                </select>
                <input type="number" class="cantidad-ingrediente" placeholder="Cantidad" min="0" step="0.1">
                <span class="unidad-ingrediente" style="padding: 10px; background: #f0f0f0; border-radius: 4px;"></span>
                <button class="btn-danger" onclick="this.parentElement.remove()">Eliminar</button>
            `;
            
            // Agregar evento para actualizar la unidad cuando se seleccione un ingrediente
            const select = div.querySelector('.ingrediente-select');
            select.addEventListener('change', function() {
                const selectedOption = this.options[this.selectedIndex];
                const unidad = selectedOption.getAttribute('data-unidad');
                div.querySelector('.unidad-ingrediente').textContent = unidad;
            });
            
            contenedor.appendChild(div);
        });
        
        // Búsqueda de recetas
        document.getElementById('buscar-receta').addEventListener('input', (e) => {
            const searchTerm = e.target.value.toLowerCase();
            const filas = document.querySelectorAll('#tabla-recetas tbody tr');
            
            filas.forEach(fila => {
                const nombre = fila.querySelector('td:first-child').textContent.toLowerCase();
                if (nombre.includes(searchTerm)) {
                    fila.style.display = '';
                } else {
                    fila.style.display = 'none';
                }
            });
        });
        
        document.getElementById('guardar-receta').addEventListener('click', async () => {
            const nombre = document.getElementById('nombre-receta').value.trim();
            const categoria = document.getElementById('categoria-receta').value;
            const ingredientesElements = document.querySelectorAll('#ingredientes-receta > div');
            
            if (!nombre) {
                mostrarMensaje('status-recetas', 'Por favor, ingrese un nombre para la receta.', 'error');
                return;
            }
            
            if (ingredientesElements.length === 0) {
                mostrarMensaje('status-recetas', 'Por favor, agregue al menos un ingrediente a la receta.', 'error');
                return;
            }
            
            const ingredientesReceta = [];
            let error = false;
            
            ingredientesElements.forEach(el => {
                const select = el.querySelector('.ingrediente-select');
                const input = el.querySelector('.cantidad-ingrediente');
                
                if (!select.value || !input.value || parseFloat(input.value) <= 0) {
                    error = true;
                    return;
                }
                
                // Encontrar la unidad del ingrediente
                const ingrediente = ingredientes.find(i => i.nombre === select.value);
                
                ingredientesReceta.push({
                    nombre: select.value,
                    cantidad: parseFloat(input.value),
                    unidad: ingrediente ? ingrediente.unidad : 'g'
                });
            });
            
            if (error) {
                mostrarMensaje('status-recetas', 'Por favor, complete todos los campos de ingredientes con valores válidos.', 'error');
                return;
            }
            
            // Verificar si ya existe una receta con ese nombre en la marca actual
            if (recetas[currentBrand].some(r => r.nombre === nombre)) {
                if (!confirm('Ya existe una receta con ese nombre. ¿Desea reemplazarla?')) {
                    return;
                }
                // Eliminar la receta existente
                recetas[currentBrand] = recetas[currentBrand].filter(r => r.nombre !== nombre);
            }
            
            recetas[currentBrand].push({ 
                nombre, 
                categoria,
                ingredientes: ingredientesReceta 
            });
            actualizarInterfaz();
            await guardarDatos();
            mostrarMensaje('status-recetas', 'Receta guardada correctamente.', 'success');
            
            // Limpiar campos
            document.getElementById('nombre-receta').value = '';
            document.getElementById('ingredientes-receta').innerHTML = '';
        });
        
        function actualizarTablaRecetas() {
            const tabla = document.getElementById('tabla-recetas').querySelector('tbody');
            tabla.innerHTML = '';
            
            recetas[currentBrand].forEach((receta, index) => {
                const row = document.createElement('tr');
                row.innerHTML = `
                    <td>${receta.nombre}</td>
                    <td>${receta.categoria}</td>
                    <td>${receta.ingredientes.map(i => `${i.nombre} (${i.cantidad} ${i.unidad})`).join(', ')}</td>
                    <td>
                        <button class="btn-danger" onclick="eliminarReceta(${index})">Eliminar</button>
                    </td>
                `;
                tabla.appendChild(row);
            });
        }
        
        function actualizarSelectRecetas() {
            const selects = document.querySelectorAll('.select-receta-prod');
            selects.forEach(select => {
                const currentValue = select.value;
                select.innerHTML = '<option value="">-- Seleccione una receta --</option>';
                
                recetas[currentBrand].forEach(receta => {
                    const option = document.createElement('option');
                    option.value = receta.nombre;
                    option.textContent = receta.nombre;
                    select.appendChild(option);
                });
                
                // Restaurar el valor seleccionado si aún existe
                if (recetas[currentBrand].some(r => r.nombre === currentValue)) {
                    select.value = currentValue;
                }
            });
        }
        
        async function eliminarReceta(index) {
            if (confirm('¿Está seguro de que desea eliminar esta receta?')) {
                recetas[currentBrand].splice(index, 1);
                actualizarInterfaz();
                await guardarDatos();
                mostrarMensaje('status-recetas', 'Receta eliminada correctamente.', 'success');
            }
        }
        
        // Gestión de producción múltiple
        document.getElementById('agregar-produccion').addEventListener('click', () => {
            if (recetas[currentBrand].length === 0) {
                mostrarMensaje('status-produccion', 'Primero debe agregar recetas en la pestaña "Gestión de Recetas".', 'error');
                document.querySelector('[data-tab="recetas"]').click();
                return;
            }
            
            const contenedor = document.getElementById('produccion-multiple');
            const div = document.createElement('div');
            div.className = 'production-item';
            div.innerHTML = `
                <select class="select-receta-prod">
                    <option value="">-- Seleccione una receta --</option>
                </select>
                <input type="number" class="cantidad-prod" placeholder="Cantidad" min="1" value="1">
                <button class="btn-danger" onclick="quitarProduccion(this)">Quitar</button>
            `;
            contenedor.appendChild(div);
            actualizarSelectRecetas();
        });
        
        function quitarProduccion(boton) {
            if (document.querySelectorAll('.production-item').length > 1) {
                boton.parentElement.remove();
            } else {
                mostrarMensaje('status-produccion', 'Debe haber al menos una receta en la producción.', 'error');
            }
        }
        
        function actualizarSelectProduccion() {
            const selects = document.querySelectorAll('.select-receta-prod');
            selects.forEach(select => {
                const currentValue = select.value;
                select.innerHTML = '<option value="">-- Seleccione una receta --</option>';
                
                recetas[currentBrand].forEach(receta => {
                    const option = document.createElement('option');
                    option.value = receta.nombre;
                    option.textContent = receta.nombre;
                    select.appendChild(option);
                });
                
                // Restaurar el valor seleccionado si aún existe
                if (recetas[currentBrand].some(r => r.nombre === currentValue)) {
                    select.value = currentValue;
                }
            });
        }
        
        // Cálculo de producción múltiple
        document.getElementById('calcular-produccion-multiple').addEventListener('click', () => {
            const produccionElements = document.querySelectorAll('.production-item');
            const ingredientesTotales = {};
            let totalRecetas = 0;
            let recetasProcesadas = [];
            
            let error = false;
            
            produccionElements.forEach(el => {
                const select = el.querySelector('.select-receta-prod');
                const input = el.querySelector('.cantidad-prod');
                
                if (!select.value || !input.value || parseInt(input.value) <= 0) {
                    error = true;
                    return;
                }
                
                const receta = recetas[currentBrand].find(r => r.nombre === select.value);
                if (!receta) return;
                
                const cantidad = parseInt(input.value);
                totalRecetas += cantidad;
                recetasProcesadas.push({
                    nombre: receta.nombre,
                    cantidad: cantidad
                });
                
                // Sumar los ingredientes de esta receta
                receta.ingredientes.forEach(ing => {
                    if (!ingredientesTotales[ing.nombre]) {
                        ingredientesTotales[ing.nombre] = {
                            cantidad: 0,
                            unidad: ing.unidad
                        };
                    }
                    ingredientesTotales[ing.nombre].cantidad += ing.cantidad * cantidad;
                });
            });
            
            if (error) {
                mostrarMensaje('status-produccion', 'Por favor, complete todos los campos de producción con valores válidos.', 'error');
                return;
            }
            
            // Guardar datos de producción actual
            const semana = document.getElementById('semana-produccion').value;
            const dateRange = getDateRangeFromWeek(semana);
            
            window.currentProduction = {
                semana: semana,
                fechaInicio: dateRange.start ? dateRange.start.toISOString() : null,
                fechaFin: dateRange.end ? dateRange.end.toISOString() : null,
                rangoFechas: dateRange.formatted,
                recetas: recetasProcesadas,
                ingredientes: ingredientesTotales,
                total: totalRecetas
            };
            
            // Mostrar resultado
            document.getElementById('resultado-produccion-multiple').textContent = 
                `Producción total: ${totalRecetas} unidades de ${recetasProcesadas.length} recetas diferentes`;
            
            // Mostrar ingredientes totales
            const tablaIngredientes = document.getElementById('tabla-ingredientes-totales').querySelector('tbody');
            tablaIngredientes.innerHTML = '';
            
            for (const [nombre, datos] of Object.entries(ingredientesTotales)) {
                const row = document.createElement('tr');
                row.innerHTML = `
                    <td>${nombre}</td>
                    <td>${datos.cantidad.toFixed(2)}</td>
                    <td>${datos.unidad}</td>
                `;
                tablaIngredientes.appendChild(row);
            }
        });
        
        // Guardar producción
        document.getElementById('guardar-produccion-multiple').addEventListener('click', async () => {
            if (!window.currentProduction || !window.currentProduction.semana) {
                mostrarMensaje('status-produccion', 'Primero debe calcular la producción.', 'error');
                return;
            }
            
            // Verificar si ya existe producción para esta semana
            const semanaExistente = productionHistory[currentBrand].findIndex(p => p.semana === window.currentProduction.semana);
            
            if (semanaExistente !== -1) {
                if (!confirm('Ya existe producción registrada para esta semana. ¿Desea reemplazarla?')) {
                    return;
                }
                // Eliminar la producción existente
                productionHistory[currentBrand].splice(semanaExistente, 1);
            }
            
            productionHistory[currentBrand].push(window.currentProduction);
            await guardarDatos();
            
            actualizarSelectSemanas();
            actualizarTablaHistorico();
            
            mostrarMensaje('status-produccion', 'Producción semanal guardada correctamente.', 'success');
        });
        
        // Calculadora de producción
        function actualizarCalculadora() {
            const selects = document.querySelectorAll('.select-receta-calc');
            selects.forEach(select => {
                const marcaSelect = select.parentElement.querySelector('.select-marca-calc');
                const marca = marcaSelect ? marcaSelect.value : 'cheese';
                const currentValue = select.value;
                
                select.innerHTML = '<option value="">-- Seleccione una receta --</option>';
                
                recetas[marca].forEach(receta => {
                    const option = document.createElement('option');
                    option.value = receta.nombre;
                    option.textContent = receta.nombre;
                    option.dataset.marca = marca;
                    select.appendChild(option);
                });
                
                // Restaurar el valor seleccionado si aún existe
                if (recetas[marca].some(r => r.nombre === currentValue)) {
                    select.value = currentValue;
                }
            });
        }
        
        document.getElementById('agregar-receta-calculadora').addEventListener('click', () => {
            const contenedor = document.getElementById('recetas-calculadora');
            const div = document.createElement('div');
            div.className = 'production-item';
            div.innerHTML = `
                <select class="select-marca-calc" onchange="actualizarSelectRecetaCalculadora(this)">
                    <option value="cheese">Cheese´N Burger</option>
                    <option value="pitmaster">Pit Masters</option>
                </select>
                <select class="select-receta-calc">
                    <option value="">-- Seleccione una receta --</option>
                </select>
                <input type="number" class="cantidad-calc" placeholder="Cantidad" min="1" value="1">
                <button class="btn-danger" onclick="quitarRecetaCalculadora(this)">Quitar</button>
            `;
            contenedor.appendChild(div);
            actualizarCalculadora();
        });
        
        function actualizarSelectRecetaCalculadora(selectMarca) {
            const selectReceta = selectMarca.parentElement.querySelector('.select-receta-calc');
            const marca = selectMarca.value;
            const currentValue = selectReceta.value;
            
            selectReceta.innerHTML = '<option value="">-- Seleccione una receta --</option>';
            
            recetas[marca].forEach(receta => {
                const option = document.createElement('option');
                option.value = receta.nombre;
                option.textContent = receta.nombre;
                option.dataset.marca = marca;
                selectReceta.appendChild(option);
            });
            
            // Restaurar el valor seleccionado si aún existe
            if (recetas[marca].some(r => r.nombre === currentValue)) {
                selectReceta.value = currentValue;
            }
        }
        
        function quitarRecetaCalculadora(boton) {
            if (document.querySelectorAll('#recetas-calculadora .production-item').length > 1) {
                boton.parentElement.remove();
            } else {
                mostrarMensaje('status-calculadora', 'Debe haber al menos una receta en la calculadora.', 'error');
            }
        }
        
        document.getElementById('calcular-calculadora').addEventListener('click', () => {
            const recetasElements = document.querySelectorAll('#recetas-calculadora .production-item');
            const ingredientesTotales = {};
            let totalRecetas = 0;
            let recetasProcesadas = [];
            
            let error = false;
            
            recetasElements.forEach(el => {
                const selectMarca = el.querySelector('.select-marca-calc');
                const selectReceta = el.querySelector('.select-receta-calc');
                const input = el.querySelector('.cantidad-calc');
                
                if (!selectReceta.value || !input.value || parseInt(input.value) <= 0) {
                    error = true;
                    return;
                }
                
                const marca = selectMarca.value;
                const receta = recetas[marca].find(r => r.nombre === selectReceta.value);
                if (!receta) return;
                
                const cantidad = parseInt(input.value);
                totalRecetas += cantidad;
                recetasProcesadas.push({
                    nombre: receta.nombre,
                    cantidad: cantidad,
                    marca: marca
                });
                
                // Sumar los ingredientes de esta receta
                receta.ingredientes.forEach(ing => {
                    if (!ingredientesTotales[ing.nombre]) {
                        ingredientesTotales[ing.nombre] = {
                            cantidad: 0,
                            unidad: ing.unidad
                        };
                    }
                    ingredientesTotales[ing.nombre].cantidad += ing.cantidad * cantidad;
                });
            });
            
            if (error) {
                mostrarMensaje('status-calculadora', 'Por favor, complete todos los campos de la calculadora con valores válidos.', 'error');
                return;
            }
            
            // Guardar datos de cálculo actual
            window.currentCalculo = {
                fecha: new Date().toLocaleString(),
                recetas: recetasProcesadas,
                ingredientes: ingredientesTotales,
                total: totalRecetas
            };
            
            // Mostrar resultado
            const resultadoDiv = document.getElementById('resultado-calculadora');
            resultadoDiv.textContent = `Total: ${totalRecetas} unidades de ${recetasProcesadas.length} recetas diferentes`;
            resultadoDiv.style.display = 'block';
            
            // Mostrar ingredientes totales
            const tablaIngredientes = document.getElementById('tabla-ingredientes-calculadora').querySelector('tbody');
            tablaIngredientes.innerHTML = '';
            
            for (const [nombre, datos] of Object.entries(ingredientesTotales)) {
                const row = document.createElement('tr');
                row.innerHTML = `
                    <td>${nombre}</td>
                    <td>${datos.cantidad.toFixed(2)}</td>
                    <td>${datos.unidad}</td>
                `;
                tablaIngredientes.appendChild(row);
            }
        });
        
        document.getElementById('guardar-calculadora').addEventListener('click', async () => {
            if (!window.currentCalculo) {
                mostrarMensaje('status-calculadora', 'Primero debe calcular los ingredientes.', 'error');
                return;
            }
            
            calculosGuardados.push(window.currentCalculo);
            await guardarDatos();
            actualizarTablaCalculosGuardados();
            
            mostrarMensaje('status-calculadora', 'Cálculo guardado correctamente.', 'success');
        });
        
        document.getElementById('exportar-calculadora').addEventListener('click', () => {
            if (!window.currentCalculo) {
                mostrarMensaje('status-calculadora', 'Primero debe calcular los ingredientes.', 'error');
                return;
            }
            
            exportarCalculo(window.currentCalculo);
        });
        
        function actualizarTablaCalculosGuardados() {
            const tabla = document.getElementById('tabla-calculos-guardados').querySelector('tbody');
            tabla.innerHTML = '';
            
            calculosGuardados.forEach((calculo, index) => {
                const row = document.createElement('tr');
                row.innerHTML = `
                    <td>${calculo.fecha}</td>
                    <td>${calculo.recetas.length} recetas</td>
                    <td>${Object.keys(calculo.ingredientes).length} ingredientes</td>
                    <td>
                        <button class="btn-success" onclick="cargarCalculo(${index})">Ver</button>
                        <button class="btn-warning" onclick="exportarCalculo(calculosGuardados[${index}])">Exportar</button>
                        <button class="btn-danger" onclick="eliminarCalculo(${index})">Eliminar</button>
                    </td>
                `;
                tabla.appendChild(row);
            });
        }
        
        function cargarCalculo(index) {
            const calculo = calculosGuardados[index];
            
            // Mostrar resultado
            const resultadoDiv = document.getElementById('resultado-calculadora');
            resultadoDiv.textContent = `Total: ${calculo.total} unidades de ${calculo.recetas.length} recetas diferentes`;
            resultadoDiv.style.display = 'block';
            
            // Mostrar ingredientes totales
            const tablaIngredientes = document.getElementById('tabla-ingredientes-calculadora').querySelector('tbody');
            tablaIngredientes.innerHTML = '';
            
            for (const [nombre, datos] of Object.entries(calculo.ingredientes)) {
                const row = document.createElement('tr');
                row.innerHTML = `
                    <td>${nombre}</td>
                    <td>${datos.cantidad.toFixed(2)}</td>
                    <td>${datos.unidad}</td>
                `;
                tablaIngredientes.appendChild(row);
            }
            
            // Desplazar a la sección de resultados
            document.getElementById('calculadora').scrollIntoView({ behavior: 'smooth' });
        }
        
        async function eliminarCalculo(index) {
            if (confirm('¿Está seguro de que desea eliminar este cálculo?')) {
                calculosGuardados.splice(index, 1);
                await guardarDatos();
                actualizarTablaCalculosGuardados();
                mostrarMensaje('status-calculadora', 'Cálculo eliminado correctamente.', 'success');
            }
        }
        
        function exportarCalculo(calculo) {
            const workbook = XLSX.utils.book_new();
            
            // Hoja de resumen
            const resumenData = [{
                'Fecha': calculo.fecha,
                'Total Unidades': calculo.total,
                'Recetas Diferentes': calculo.recetas.length,
                'Ingredientes Diferentes': Object.keys(calculo.ingredientes).length
            }];
            
            const wsResumen = XLSX.utils.json_to_sheet(resumenData);
            XLSX.utils.book_append_sheet(workbook, wsResumen, "Resumen");
            
            // Hoja de recetas
            const recetasData = calculo.recetas.map(r => ({
                'Marca': r.marca === 'cheese' ? 'Cheese´N Burger' : 'Pit Masters',
                'Receta': r.nombre,
                'Cantidad': r.cantidad
            }));
            
            const wsRecetas = XLSX.utils.json_to_sheet(recetasData);
            XLSX.utils.book_append_sheet(workbook, wsRecetas, "Recetas");
            
            // Hoja de ingredientes
            const ingredientesData = Object.entries(calculo.ingredientes).map(([nombre, datos]) => ({
                'Ingrediente': nombre,
                'Cantidad Total': datos.cantidad.toFixed(2),
                'Unidad': datos.unidad
            }));
            
            const wsIngredientes = XLSX.utils.json_to_sheet(ingredientesData);
            XLSX.utils.book_append_sheet(workbook, wsIngredientes, "Ingredientes");
            
            // Generar nombre de archivo con fecha
            const fecha = new Date().toISOString().slice(0, 10).replace(/-/g, '');
            XLSX.writeFile(workbook, `Calculo_Produccion_${fecha}.xlsx`);
            mostrarMensaje('status-calculadora', 'Cálculo exportado correctamente.', 'success');
        }
        
        // Actualizar selector de semanas
        function actualizarSelectSemanas() {
            const select = document.getElementById('select-semana');
            select.innerHTML = '<option value="">-- Seleccione una semana --</option>';
            
            productionHistory[currentBrand].forEach(produccion => {
                const option = document.createElement('option');
                option.value = produccion.semana;
                option.textContent = `Semana ${produccion.semana} (${produccion.rangoFechas})`;
                select.appendChild(option);
            });
        }
        
        // Cargar producción histórica
        document.getElementById('cargar-produccion').addEventListener('click', () => {
            const semanaSeleccionada = document.getElementById('select-semana').value;
            
            if (!semanaSeleccionada) {
                mostrarMensaje('status-historico', 'Por favor, seleccione una semana.', 'error');
                return;
            }
            
            const produccion = productionHistory[currentBrand].find(p => p.semana === semanaSeleccionada);
            if (!produccion) return;
            
            // Mostrar detalle de producción
            const detalle = document.getElementById('detalle-produccion');
            detalle.innerHTML = `
                <h3>Producción de la semana ${produccion.semana} (${produccion.rangoFechas})</h3>
                <div class="production-summary">
                    <h4>Resumen</h4>
                    <p>Total de unidades: ${produccion.total}</p>
                    <p>Recetas diferentes: ${produccion.recetas.length}</p>
                </div>
                <div class="production-summary">
                    <h4>Recetas</h4>
                    <table>
                        <thead>
                            <tr>
                                <th>Receta</th>
                                <th>Cantidad</th>
                            </tr>
                        </thead>
                        <tbody>
                            ${produccion.recetas.map(r => `
                                <tr>
                                    <td>${r.nombre}</td>
                                    <td>${r.cantidad}</td>
                                </tr>
                            `).join('')}
                        </tbody>
                    </table>
                </div>
                <div class="production-summary">
                    <h4>Ingredientes Requeridos</h4>
                    <table>
                        <thead>
                            <tr>
                                <th>Ingrediente</th>
                                <th>Cantidad Total</th>
                                <th>Unidad</th>
                            </tr>
                        </thead>
                        <tbody>
                            ${Object.entries(produccion.ingredientes).map(([nombre, datos]) => `
                                <tr>
                                    <td>${nombre}</td>
                                    <td>${datos.cantidad.toFixed(2)}</td>
                                    <td>${datos.unidad}</td>
                                </tr>
                            `).join('')}
                        </tbody>
                    </table>
                </div>
            `;
        });
        
        // Actualizar tabla histórica
        function actualizarTablaHistorico() {
            const tabla = document.getElementById('tabla-historico').querySelector('tbody');
            tabla.innerHTML = '';
            
            productionHistory[currentBrand].forEach((produccion, index) => {
                const row = document.createElement('tr');
                row.innerHTML = `
                    <td>${produccion.rangoFechas}</td>
                    <td>${produccion.recetas.length} recetas</td>
                    <td>${produccion.total} unidades</td>
                    <td>
                        <button class="btn-danger" onclick="eliminarProduccion(${index})">Eliminar</button>
                    </td>
                `;
                tabla.appendChild(row);
            });
        }
        
        async function eliminarProduccion(index) {
            if (confirm('¿Está seguro de que desea eliminar este registro de producción?')) {
                productionHistory[currentBrand].splice(index, 1);
                await guardarDatos();
                actualizarSelectSemanas();
                actualizarTablaHistorico();
                mostrarMensaje('status-historico', 'Registro de producción eliminado correctamente.', 'success');
            }
        }
        
        // Limpiar datos
        document.getElementById('limpiar-datos').addEventListener('click', async () => {
            if (confirm('¿Está seguro de que desea eliminar TODOS los datos? Esta acción no se puede deshacer.')) {
                try {
                    // Limpiar Firebase
                    const ingredientesSnapshot = await db.collection('ingredientes').get();
                    ingredientesSnapshot.forEach(doc => doc.ref.delete());
                    
                    const recetasSnapshot = await db.collection('recetas').get();
                    recetasSnapshot.forEach(doc => doc.ref.delete());
                    
                    const produccionSnapshot = await db.collection('produccion').get();
                    produccionSnapshot.forEach(doc => doc.ref.delete());
                    
                    const calculosSnapshot = await db.collection('calculos').get();
                    calculosSnapshot.forEach(doc => doc.ref.delete());
                    
                    // Limpiar localStorage
                    localStorage.clear();
                    
                    // Limpiar variables locales
                    ingredientes = [];
                    recetas = { cheese: [], pitmaster: [] };
                    productionHistory = { cheese: [], pitmaster: [] };
                    calculosGuardados = [];
                    
                    // Recargar la página para reflejar los cambios
                    location.reload();
                } catch (error) {
                    console.error("Error limpiando datos:", error);
                    mostrarMensaje('status-ingredientes', 'Error limpiando datos en la nube.', 'error');
                }
            }
        });
        
        // Funcionalidad de exportación
        document.getElementById('exportar-recetas').addEventListener('click', () => {
            if (recetas[currentBrand].length === 0) {
                mostrarMensaje('status-recetas', 'No hay recetas para exportar.', 'error');
                return;
            }
            
            exportarRecetas();
        });
        
        document.getElementById('exportar-produccion').addEventListener('click', () => {
            if (productionHistory[currentBrand].length === 0) {
                mostrarMensaje('status-produccion', 'No hay producción para exportar.', 'error');
                return;
            }
            
            exportarProduccion();
        });
        
        document.getElementById('exportar-historico').addEventListener('click', () => {
            if (productionHistory[currentBrand].length === 0) {
                mostrarMensaje('status-historico', 'No hay histórico para exportar.', 'error');
                return;
            }
            
            exportarHistorico();
        });
        
        document.getElementById('exportar-todo').addEventListener('click', () => {
            if (recetas[currentBrand].length === 0 && productionHistory[currentBrand].length === 0) {
                mostrarMensaje('status-recetas', 'No hay datos para exportar.', 'error');
                return;
            }
            
            exportarTodo();
        });
        
        function exportarRecetas() {
            const workbook = XLSX.utils.book_new();
            const brandName = currentBrand === 'cheese' ? 'Cheese_N_Burger' : 'Pit_Masters';
            
            // Hoja de resumen de recetas
            const recetasData = recetas[currentBrand].map(r => ({
                'Receta': r.nombre,
                'Categoría': r.categoria,
                'Ingredientes': r.ingredientes.map(i => `${i.nombre} (${i.cantidad} ${i.unidad})`).join(', ')
            }));
            
            const wsRecetas = XLSX.utils.json_to_sheet(recetasData);
            XLSX.utils.book_append_sheet(workbook, wsRecetas, "Resumen Recetas");
            
            // Hoja detallada de ingredientes por receta
            const ingredientesData = [];
            recetas[currentBrand].forEach(r => {
                r.ingredientes.forEach(i => {
                    ingredientesData.push({
                        'Receta': r.nombre,
                        'Ingrediente': i.nombre,
                        'Cantidad': i.cantidad,
                        'Unidad': i.unidad
                    });
                });
            });
            
            const wsIngredientes = XLSX.utils.json_to_sheet(ingredientesData);
            XLSX.utils.book_append_sheet(workbook, wsIngredientes, "Ingredientes por Receta");
            
            XLSX.writeFile(workbook, `Recetas_${brandName}.xlsx`);
            mostrarMensaje('status-recetas', 'Recetas exportadas correctamente.', 'success');
        }
        
        function exportarProduccion() {
            if (!window.currentProduction) {
                mostrarMensaje('status-produccion', 'No hay producción calculada para exportar.', 'error');
                return;
            }
            
            const workbook = XLSX.utils.book_new();
            const brandName = currentBrand === 'cheese' ? 'Cheese_N_Burger' : 'Pit_Masters';
            
            // Hoja de producción actual
            const produccionData = [{
                'Semana': window.currentProduction.semana,
                'Rango de Fechas': window.currentProduction.rangoFechas,
                'Total Unidades': window.currentProduction.total,
                'Recetas Diferentes': window.currentProduction.recetas.length
            }];
            
            const wsProduccion = XLSX.utils.json_to_sheet(produccionData);
            XLSX.utils.book_append_sheet(workbook, wsProduccion, "Resumen Producción");
            
            // Hoja de recetas
            const recetasData = window.currentProduction.recetas.map(r => ({
                'Receta': r.nombre,
                'Cantidad': r.cantidad
            }));
            
            const wsRecetas = XLSX.utils.json_to_sheet(recetasData);
            XLSX.utils.book_append_sheet(workbook, wsRecetas, "Recetas");
            
            // Hoja de ingredientes
            const ingredientesData = Object.entries(window.currentProduction.ingredientes).map(([nombre, datos]) => ({
                'Ingrediente': nombre,
                'Cantidad Total': datos.cantidad.toFixed(2),
                'Unidad': datos.unidad
            }));
            
            const wsIngredientes = XLSX.utils.json_to_sheet(ingredientesData);
            XLSX.utils.book_append_sheet(workbook, wsIngredientes, "Ingredientes");
            
            XLSX.writeFile(workbook, `Producción_${brandName}_${window.currentProduction.semana}.xlsx`);
            mostrarMensaje('status-produccion', 'Producción exportada correctamente.', 'success');
        }
        
        function exportarHistorico() {
            const workbook = XLSX.utils.book_new();
            const brandName = currentBrand === 'cheese' ? 'Cheese_N_Burger' : 'Pit_Masters';
            
            // Hoja de resumen histórico
            const historicoData = productionHistory[currentBrand].map(p => ({
                'Semana': p.semana,
                'Rango de Fechas': p.rangoFechas,
                'Total Unidades': p.total,
                'Recetas Diferentes': p.recetas.length
            }));
            
            const wsHistorico = XLSX.utils.json_to_sheet(historicoData);
            XLSX.utils.book_append_sheet(workbook, wsHistorico, "Resumen Histórico");
            
            // Para cada semana, crear una hoja con el detalle
            productionHistory[currentBrand].forEach(produccion => {
                const recetasData = produccion.recetas.map(r => ({
                    'Receta': r.nombre,
                    'Cantidad': r.cantidad
                }));
                
                const wsRecetas = XLSX.utils.json_to_sheet(recetasData);
                XLSX.utils.book_append_sheet(workbook, wsRecetas, `Recetas ${produccion.semana}`);
                
                const ingredientesData = Object.entries(produccion.ingredientes).map(([nombre, datos]) => ({
                    'Ingrediente': nombre,
                    'Cantidad Total': datos.cantidad.toFixed(2),
                    'Unidad': datos.unidad
                }));
                
                const wsIngredientes = XLSX.utils.json_to_sheet(ingredientesData);
                XLSX.utils.book_append_sheet(workbook, wsIngredientes, `Ingredientes ${produccion.semana}`);
            });
            
            XLSX.writeFile(workbook, `Histórico_Completo_${brandName}.xlsx`);
            mostrarMensaje('status-historico', 'Histórico exportado correctamente.', 'success');
        }
        
        function exportarTodo() {
            const workbook = XLSX.utils.book_new();
            const brandName = currentBrand === 'cheese' ? 'Cheese_N_Burger' : 'Pit_Masters';
            
            // Hoja de ingredientes
            const ingredientesData = ingredientes.map(i => ({
                'Ingrediente': i.nombre,
                'Unidad': i.unidad
            }));
            
            const wsIngredientes = XLSX.utils.json_to_sheet(ingredientesData);
            XLSX.utils.book_append_sheet(workbook, wsIngredientes, "Ingredientes");
            
            // Hoja de recetas
            const recetasData = recetas[currentBrand].map(r => ({
                'Receta': r.nombre,
                'Categoría': r.categoria,
                'Ingredientes': r.ingredientes.map(i => `${i.nombre} (${i.cantidad} ${i.unidad})`).join(', ')
            }));
            
            const wsRecetas = XLSX.utils.json_to_sheet(recetasData);
            XLSX.utils.book_append_sheet(workbook, wsRecetas, "Resumen Recetas");
            
            // Hoja detallada de ingredientes por receta
            const ingredientesRecetaData = [];
            recetas[currentBrand].forEach(r => {
                r.ingredientes.forEach(i => {
                    ingredientesRecetaData.push({
                        'Receta': r.nombre,
                        'Ingrediente': i.nombre,
                        'Cantidad': i.cantidad,
                        'Unidad': i.unidad
                    });
                });
            });
            
            const wsIngredientesReceta = XLSX.utils.json_to_sheet(ingredientesRecetaData);
            XLSX.utils.book_append_sheet(workbook, wsIngredientesReceta, "Ingredientes por Receta");
            
            // Hoja de histórico
            if (productionHistory[currentBrand].length > 0) {
                const historicoData = productionHistory[currentBrand].map(p => ({
                    'Semana': p.semana,
                    'Rango de Fechas': p.rangoFechas,
                    'Total Unidades': p.total,
                    'Recetas Diferentes': p.recetas.length
                }));
                
                const wsHistorico = XLSX.utils.json_to_sheet(historicoData);
                XLSX.utils.book_append_sheet(workbook, wsHistorico, "Resumen Histórico");
                
                // Para cada semana, crear una hoja con el detalle
                productionHistory[currentBrand].forEach(produccion => {
                    const recetasData = produccion.recetas.map(r => ({
                        'Receta': r.nombre,
                        'Cantidad': r.cantidad
                    }));
                    
                    const wsRecetas = XLSX.utils.json_to_sheet(recetasData);
                    XLSX.utils.book_append_sheet(workbook, wsRecetas, `Recetas ${produccion.semana}`);
                    
                    const ingredientesData = Object.entries(produccion.ingredientes).map(([nombre, datos]) => ({
                        'Ingrediente': nombre,
                        'Cantidad Total': datos.cantidad.toFixed(2),
                        'Unidad': datos.unidad
                    }));
                    
                    const wsIngredientes = XLSX.utils.json_to_sheet(ingredientesData);
                    XLSX.utils.book_append_sheet(workbook, wsIngredientes, `Ingredientes ${produccion.semana}`);
                });
            }
            
            XLSX.writeFile(workbook, `Reporte_Completo_${brandName}.xlsx`);
            mostrarMensaje('status-recetas', 'Todos los datos exportados correctamente.', 'success');
        }
        
        // Función para mostrar mensajes de estado
        function mostrarMensaje(elementId, mensaje, tipo) {
            const elemento = document.getElementById(elementId);
            elemento.textContent = mensaje;
            elemento.className = `status-message status-${tipo}`;
            elemento.style.display = 'block';
            
            // Ocultar el mensaje después de 5 segundos
            setTimeout(() => {
                elemento.style.display = 'none';
            }, 5000);
        }
        
        // Inicializar la aplicación
        window.addEventListener('DOMContentLoaded', () => {
            cargarDatos();
        });
    </script>
</body>
</html>
