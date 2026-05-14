<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, user-scalable=yes">
    <title>SC-IntraNet | Sistema de Gestión Académica - CTP Santa Cruz</title>
    <!-- SheetJS para importación Excel (opcional) -->
    <script src="https://cdn.sheetjs.com/xlsx-0.20.2/package/dist/xlsx.full.min.js"></script>
    <style>
        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }

        body {
            background: #f0f4f8;
            font-family: 'Segoe UI', Roboto, 'Helvetica Neue', sans-serif;
            padding: 2rem;
            min-height: 100vh;
        }

        /* Contenedor principal estilo "app card" */
        .app-wrapper {
            max-width: 1400px;
            margin: 0 auto;
            background: white;
            border-radius: 2rem;
            box-shadow: 0 20px 40px -12px rgba(0, 0, 0, 0.2);
            overflow: hidden;
            transition: all 0.2s;
        }

        /* HEADER PROFESIONAL CON LOGO */
        .main-header {
            background: #0a2b3c;
            color: white;
            padding: 1rem 2rem;
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
            gap: 1rem;
            border-bottom: 4px solid #f4a261;
        }
        .title-area h1 {
            font-size: 1.8rem;
            font-weight: 600;
            letter-spacing: -0.5px;
            cursor: pointer;
            transition: opacity 0.2s;
        }
        .title-area h1:hover {
            opacity: 0.85;
        }
        .title-area p {
            font-size: 0.85rem;
            opacity: 0.85;
            margin-top: 0.2rem;
        }
        .logo-colegio {
            display: flex;
            align-items: center;
            gap: 12px;
            background: rgba(255, 255, 255, 0.1);
            padding: 0.5rem 1.2rem;
            border-radius: 60px;
            backdrop-filter: blur(4px);
        }
        .logo-icon {
            font-size: 2.2rem;
        }
        .logo-text {
            text-align: right;
            line-height: 1.2;
        }
        .logo-text strong {
            font-size: 1rem;
            display: block;
        }
        .logo-text span {
            font-size: 0.75rem;
            opacity: 0.9;
        }

        /* Paneles */
        .panel {
            padding: 2rem 2rem;
            transition: 0.2s;
        }
        .hidden-panel {
            display: none;
        }

        /* Tarjetas elegantes */
        .card {
            background: #ffffff;
            border-radius: 1.5rem;
            padding: 1.5rem;
            margin-bottom: 2rem;
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.05);
            border: 1px solid #e2e8f0;
            transition: box-shadow 0.2s;
        }
        .card:hover {
            box-shadow: 0 8px 20px rgba(0, 0, 0, 0.08);
        }
        .card-title {
            font-size: 1.5rem;
            font-weight: 600;
            margin-bottom: 1.5rem;
            color: #0a2b3c;
            border-left: 5px solid #f4a261;
            padding-left: 1rem;
        }

        /* Formularios */
        .form-row {
            display: flex;
            flex-wrap: wrap;
            gap: 1.5rem;
            margin-bottom: 1.5rem;
            align-items: flex-end;
        }
        .form-group {
            flex: 1;
            min-width: 180px;
        }
        label {
            font-weight: 600;
            display: block;
            margin-bottom: 0.4rem;
            color: #1e4a6e;
            font-size: 0.85rem;
            text-transform: uppercase;
            letter-spacing: 0.5px;
        }
        input, select {
            width: 100%;
            padding: 0.75rem 1rem;
            border: 1px solid #cbd5e1;
            border-radius: 2rem;
            font-size: 0.9rem;
            background: white;
            transition: 0.2s;
        }
        input:focus, select:focus {
            outline: none;
            border-color: #f4a261;
            box-shadow: 0 0 0 3px rgba(244, 162, 97, 0.2);
        }

        /* Botones */
        button {
            background: #1e5a7a;
            border: none;
            padding: 0.7rem 1.5rem;
            border-radius: 2rem;
            font-weight: 600;
            font-size: 0.85rem;
            color: white;
            cursor: pointer;
            transition: 0.15s;
            margin-right: 0.75rem;
            margin-bottom: 0.5rem;
            display: inline-flex;
            align-items: center;
            gap: 6px;
        }
        button:hover {
            background: #0e3f58;
            transform: scale(0.98);
        }
        .btn-secondary {
            background: #4b6f86;
        }
        .btn-danger {
            background: #b91c1c;
        }
        .btn-success {
            background: #2c6e2f;
        }
        .btn-warning {
            background: #b45309;
        }
        .grid-buttons {
            display: flex;
            flex-wrap: wrap;
            gap: 0.75rem;
            margin-top: 1rem;
        }

        /* Tablas */
        table {
            width: 100%;
            border-collapse: collapse;
            margin-top: 1rem;
        }
        th, td {
            text-align: left;
            padding: 0.75rem 0.5rem;
            border-bottom: 1px solid #e2e8f0;
        }
        th {
            background: #f8fafc;
            color: #0f172a;
            font-weight: 600;
        }
        .estado-select {
            background: #fef9e3;
            border-radius: 2rem;
            padding: 0.4rem 0.8rem;
            border: 1px solid #e2e8f0;
            font-weight: 500;
        }

        /* Previews */
        .preview-import {
            background: #fefce8;
            padding: 1rem;
            border-radius: 1rem;
            max-height: 250px;
            overflow: auto;
            font-size: 0.8rem;
            margin-top: 1rem;
        }

        /* Responsive */
        @media (max-width: 768px) {
            body { padding: 1rem; }
            .panel { padding: 1.2rem; }
            .form-row { flex-direction: column; gap: 1rem; }
        }

        /* Footer sutil */
        .footer-note {
            text-align: center;
            font-size: 0.7rem;
            color: #6c757d;
            padding: 1rem;
            border-top: 1px solid #e9ecef;
            background: #fafcfd;
        }
    </style>
</head>
<body>
<div class="app-wrapper">
    <div class="main-header">
    <div class="title-area">
        <h1>📋 SC-IntraNet</h1>
        <p>Gestión de Asistencia por Lecciones · CTP Santa Cruz</p>
    </div>
    <div class="logo-colegio">
        <img src="logo-colegio.png" alt="CTP Santa Cruz" style="height: 60px; width: auto; border-radius: 12px;">
        <div class="logo-text">
            <strong>Colegio Técnico Profesional</strong>
            <span>Santa Cruz · Guanacaste · 1972</span>
        </div>
    </div>
</div>

    <!-- PANEL LOGIN (sin pistas del panel secreto) -->
    <div id="loginPanel" class="panel">
        <div class="card">
            <h2 class="card-title">🔐 Acceso Docente</h2>
            <div class="form-row">
                <div class="form-group">
                    <label>👩‍🏫 Usuario</label>
                    <input type="text" id="loginUsername" placeholder="Ej: Arley, María, Carlos">
                </div>
                <div class="form-group">
                    <label>🔒 Contraseña</label>
                    <input type="password" id="loginPassword" placeholder="********">
                </div>
            </div>
            <div class="grid-buttons">
                <button id="btnLogin">▶ Iniciar Sesión</button>
                <button id="btnRegister" class="btn-secondary">📝 Registrar nuevo profesor</button>
            </div>
        </div>
    </div>

    <!-- PANEL PROFESOR -->
    <div id="dashboardPanel" class="panel hidden-panel">
        <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; margin-bottom: 1rem;">
            <h2 class="card-title" style="margin-bottom:0;">📌 Marcar asistencia por lecciones</h2>
            <button id="logoutBtnDashboard" class="btn-secondary">🚪 Cerrar sesión</button>
        </div>
        
        <div class="card">
            <div class="form-row">
                <div class="form-group"><label>📖 Materia</label><input type="text" id="profMateria" placeholder="Ej: Matemáticas"></div>
                <div class="form-group"><label>🧑‍🏫 Profesor</label><input type="text" id="profNombreAsist" placeholder="Tu nombre completo"></div>
            </div>
            <div class="form-row">
                <div class="form-group"><label>📅 Fecha</label><input type="text" id="fechaAuto" readonly style="background:#f0f2f5;"></div>
                <div class="form-group"><label>🏫 Sección</label><select id="seccionSelector"></select></div>
            </div>
            <div class="form-row">
                <div class="form-group">
                    <label>⏱️ Rango de lecciones (1 a 12)</label>
                    <div style="display:flex; gap:12px; align-items:center;">
                        <select id="leccionDesde" style="width:130px;">
                            <option value="1">Lección 1 (7:00-7:40)</option><option value="2">Lección 2 (7:40-8:20)</option><option value="3">Lección 3 (8:20-9:00)</option>
                            <option value="4">Lección 4 (9:20-10:00)</option><option value="5">Lección 5 (10:00-10:40)</option><option value="6">Lección 6 (10:40-11:20)</option>
                            <option value="7">Lección 7 (12:00-12:40)</option><option value="8">Lección 8 (12:40-13:20)</option><option value="9">Lección 9 (13:20-14:00)</option>
                            <option value="10">Lección 10 (14:20-15:00)</option><option value="11">Lección 11 (15:00-15:40)</option><option value="12">Lección 12 (15:40-16:20)</option>
                        </select>
                        <span>→</span>
                        <select id="leccionHasta" style="width:130px;">
                            <option value="1">Lec 1</option><option value="2">Lec 2</option><option value="3">Lec 3</option><option value="4">Lec 4</option>
                            <option value="5">Lec 5</option><option value="6">Lec 6</option><option value="7">Lec 7</option><option value="8">Lec 8</option>
                            <option value="9">Lec 9</option><option value="10">Lec 10</option><option value="11">Lec 11</option><option value="12">Lec 12</option>
                        </select>
                    </div>
                </div>
            </div>
        </div>

        <div class="card">
            <h3>📋 Lista de estudiantes de la sección seleccionada</h3>
            <div id="listaEstudiantesContainer"><p style="color:#6c757d;">Cargando estudiantes...</p></div>
            <div class="grid-buttons">
                <button id="btnEnviarLista" class="btn-success">✅ Guardar asistencia</button>
                <button id="btnResetEstados" class="btn-secondary">🔄 Reiniciar estados</button>
            </div>
        </div>
        <div class="card" style="background:#f8f9fa;">
            <p>✔️ <strong>Nota:</strong> Cada lección = 40 min. Horario: 7am-9am (1-3), recreo, 9:20-11:20 (4-6), almuerzo, 12m-2pm (7-9), recreo, 2:20-4:20pm (10-12). Seleccione el rango que desea registrar.</p>
        </div>
    </div>

    <!-- PANEL ADMIN SECRETO (contraseña cambiada a "admin") -->
    <div id="adminPanel" class="panel hidden-panel">
        <div style="display:flex; justify-content: space-between; align-items:center; flex-wrap:wrap;">
            <h2 class="card-title">👑 Panel de Supervisión - Secretaría</h2>
            <button id="closeAdminBtn" class="btn-secondary">✖ Cerrar</button>
        </div>
        <div class="card">
            <h3>📂 Importar lista de estudiantes desde Excel / CSV (opcional)</h3>
            <p>El sistema ya incluye todas las secciones y estudiantes del CTP Santa Cruz. Use esta opción solo si necesita actualizar o reemplazar las listas.</p>
            <div class="form-row">
                <div class="form-group"><label>Seleccionar archivo (.xlsx, .xls, .csv)</label><input type="file" id="excelFileInput" accept=".xlsx, .xls, .csv, .xlsm"></div>
                <button id="btnImportExcel" class="btn-success">📥 Importar y reemplazar</button>
            </div>
            <div id="importPreview" class="preview-import" style="display:none;"></div>
        </div>
        <div class="card">
            <h3>📋 Listas de asistencia enviadas (ordenadas por fecha)</h3>
            <div id="reportesAdminList"></div>
            <hr>
            <h3>✏️ Editar / Eliminar registros</h3>
            <div class="form-group"><label>ID del registro</label><input type="text" id="editRegId" placeholder="ID único"></div>
            <div class="grid-buttons">
                <button id="adminEditBtn" class="btn-success">✏️ Editar estado/lecciones</button>
                <button id="adminDeleteBtn" class="btn-danger">🗑 Eliminar registro</button>
            </div>
            <button id="adminRefreshBtn" class="btn-secondary">⟳ Refrescar listas</button>
        </div>
    </div>
    <div class="footer-note">
        SC-IntraNet · Sistema interno de asistencia · Colegio Técnico Profesional de Santa Cruz
    </div>
</div>

<script>
    // ===================== LISTA DE ESTUDIANTES INCORPORADA DIRECTAMENTE (CTP Santa Cruz) =====================
    const estudiantesPorSeccionPrecargado = {
        "12-3": ["SCARLETH AGULAR GARCÍA", "ANIELKA FERNANDA BARRANTES CHAVARRÍA", "CRISTIN ANETH BARRIOS ORDOÑEZ", "IRINA ABIGAIL CAMACHO BRENES", "KEISHA NAOMI CHÁVEZ RUÍZ", "ANDREA VICTORIA CONCEPCIÓN GÓMEZ", "ORIANA DIAZ RAMOS", "MARLON ELIAS DURÓN MOYA", "AHYLIN MASSIEL FLETEZ SANCHEZ", "KENDALL ALEJANDRO GALEANO REYES", "DEBORA SAMANTA GÓMEZ DENNIS", "KATHERIN PAMELA GUTIÉRREZ JEREZ", "JOSEPTH MATARRITA GUTIERREZ", "GÉNESIS MARIELA MONTES CHAVARRÍA", "JACK RICARDO MORENO GUTIERREZ", "ISAAC FELIPE NOGUERA GÓMEZ", "ABEL JOSÉ PINEDA RIOS", "KIMBERLY DEL ROSARIO POTOSME ZELEDÓN", "CAMILA REYES VILLAREAL", "JERICKSON TORRES GUTIERREZ", "ASHLY NICOLE TORRES MORALES", "MAVIC SOPHIA ZUÑIGA DÍAZ"],
        "12-2": ["SOFÍA DE LOS ÁNGELES ARCE MONTERO", "DEYRIS NERIANA CHÁVES RAMÍREZ", "XAVIER ALONSO MARIN PIZARRO", "ALEX JOSÉ MONTES RODRIGUEZ", "JOE SMITH MURILLO MATARRITA", "KEISHLY DAYANA PÉREZ CHÁVES", "AMY NATALIA RAMÍREZ ALEMÁN", "SHERLYN JIMENA SILVA GONZÁLEZ", "ANDRIELA DE LOS ANGELES TREJOS ARAYA", "JUAN DAVID URBINA BONILLA", "JOSE LUIS BERROCAL CRUZ", "CARLOS DANIEL CAMACHO AGUILAR", "LUCIANA DUARTE LARA", "DAVID FAJARDO MONTENEGRO", "CESAR ANDREY GÓMEZ GUTIERREZ", "ARIANA ZULEYKA GÓMEZ PEREIRA", "CARLOS ESTEBAN LEIVA OBANDO", "EDISSON ARIEL MATARRITA GUTIERREZ", "JOSÉ ANDRES PASTRANA RUIZ", "MATHIAS PIZARRO MORALES", "ASHLYE SOFIA QUIÑONES SANTANA", "SAJIRA MELISSA SANTAMARIA HIDALGO", "IAN EDUARDO SOLANO PEREZ"],
        "12-1": ["MAURICIO ALFARO VASQUEZ", "JEISSON ELIAS ANGULO SANDOVAL", "LUIS GERARDO ARRIETA CAMPOS", "GERALD ENRIQUE ARRIETA ZÚÑIGA", "KAREN JIMENA BUSTOS PEÑA", "JUSTIN JOSUÉ JIMÉNEZ MATARRITA", "YUSTIN MORALES DINARTE", "FABIÁN ENRIQUE ORIAS ROSALES", "MARÍA AMALIA RAMOS ARAYA", "GENESIS YULISSA RIVERA MEZA", "GABRIEL JOSÉ SANCHEZ GARCIA", "KEISLY VALEZCA SOLIS SILVA", "DERECK VILLALTA ESPINOZA", "BRATLY BARRANTES BRICEÑO", "BRYAN MAURICIO DÍAZ MARQUEZ", "PAULO ANDRÉS HENRIQUEZ CUBILLO", "MARÍA JOSÉ MATARRITA HERNÁNDEZ", "ANDRÉS EDUARDO MEDINA MORALES", "YURIDIS MARIELA MIDENCE VALLEJOS", "DYLAN RICARDO MONTERO VAGLIO", "ANDREY LENIN RIVAS PAGUAGA", "ROSS MEYLIN RODRÍGUEZ MALTEZ", "LUIS DIEGO RUIZ ORTIZ", "STHEPHANY SIBAR ANGULO"],
        "11-2": ["KATHERINE ARRIETA ANGULO", "NICOLE SOFIA BRENES ZUÑIGA", "DARIEL STIVEN BRICEÑO HERNANDEZ", "VIELKA SOFIA BRICEÑO ALVAREZ", "IVAN CUBILLO AGUILAR", "HENRY MARTIN DUARTES RUIZ", "LINARY YURTZA GAITAN MARCHENA", "SANTIAGO JOSUE GAMBOA CALERO", "ANGEL JOSEPH GUEVARA CHAVEZ", "MELANY SOFÍA GUEVARA ZÚÑIGA", "YURIDIA GUIDO JIMENEZ", "KISHA GUTIERREZ ZUÑIGA", "JOSIAS BISMARCK JOUBERT OBANDO", "KATHERINE PINEDA RUIZ", "SANTIAGO GABRIEL PIÑA REYES", "JHON ISAAC RIVERA HIDALGO", "JOHN ALEJANDRO RUBIANO ZUÑIGA", "BRITANY XIOMARA SOBALBARRO NARVAEZ", "LESLY VIVIANA ZUÑIGA AGUILAR", "MARIANA ACEBEDO RUIZ", "DYLAN SANTIAGO ALVAREZ ABURTO", "JHOSUA ENRIQUE BERROCAL CRUZ", "GABRIELA MARÍA BLANCO ALVARENGA", "ARLEY ANDREY ESPINOZA COLOM", "MONSERRAT FLORES GUEVARA", "HECTOR MATHIAS GUTIERREZ CABALCETA", "ALLAN MAURICIO MARCET BONILLA", "SARIT VIALES GOMEZ"],
        "11-1": ["SOFIA NATHASHA ALFARO ORTIZ", "J0RDAN BRENES ESPINOZA", "JOSÉ ANTONIO FAJARDO AGUILAR", "DIERIS ISMAEL LINDO MENA", "VITALIA CAMILA MENDOZA RIZO", "ALISSON ONISHA QUINTERO VILLALTA", "LEONEL ANDREY RAMIREZ VILLAFUERTE", "KENNETH ALBERTO RUIZ ENRRIQUEZ"],
        "10-4": ["SUJEY MARIA ALVAREZ RAMIREZ", "JANIER JAVIER ALVAREZ GUIDO", "KARLA SOFIA CHAVEZ MATAMOROS", "LUCIA MATARRITA HERNANDEZ", "CARLOS EDUARDO MONTES ALVAREZ", "HALINA MORAGA JAEN", "KIANNI JALET MUÑOZ REQUENES", "DEISHANY JULIANA MURILLO LEDEZMA", "ASHLY NAOMY NAVARRETE CASCANTE", "MONSERRATH DANIELA PEREZ CUBILLO", "ESNAYDER PIZARRO VASQUEZ", "TIFANNY MICHEL RODRIGUEZ JAEN", "MELANY YULISSA RUIZ CARMONA", "GREISSHELL SOFIA SALAS GUTIERREZ", "GABRIEL SEVILLA CORRALES"],
        "10-3": ["DERIAM CALED ALVAREZ GRIJALBA", "ESTEBAN DANIEL AMADOR HERNANDEZ", "EMANUEL ANGULO AVILES", "YARIANGEL ARAYA RODRIGUEZ", "DHANNA PAOLA BRICEÑO ALVARADO", "KIANY CUBILLO VILLAFUERTE", "DYLAN JESUS DELGADO DINARTE", "JOSÉ RICARDO FAJARDO AGUILAR", "TIFANNY MARIBEL GARCIA VANLAAR", "TIFFANY VALESKA GOMEZ MORAGA", "JOSSELYN ANDREA GONZALEZ ROSTRAN", "CARLOS ONIAS GUTIERREZ LEIVA", "YULEIKA GUTIERREZ CASTRO", "NERY MARIA JIMENEZ LOPEZ", "KEREN MARIS ZUÑIGA DIAZ", "EMMANUEL ALBERTO ANGULO MENDOZA", "MAITELIN NICOL ARNESTO ALFARO", "ANGELINA GEOVANA BALTODANO CHAVARRIA", "LUIS DANIEL CHAVEZ REYES", "MAYTE DESIREE DUARTE BALTODANO", "YURIETH GUTIERREZ SALDOVAL", "HAZYADI MARIA MARCHENA ROSALES", "KATHY NARYERI MARTINEZ CARRILLO", "MAREL LINDSAY MORALES RUIZ", "DANA ALEJANDRA RUIZ RUIZ", "MASSIEL VEGA VILLARREAL"],
        "10-2": ["KENDRA DILANA ACOSTA DINARTE", "JOSE MANUEL BERMUDEZ MONTIEL", "ESTRELLITA MARINA CARRANZA CHAVARRIA", "CHRISTHOFER JOSUE GOMEZ CERDAS", "OWEN JOSUE GUTIERREZ CISNEROS", "HAMINTON ALEJANDRO GUTIERREZ FLORES", "EMMANUEL LEAL AGUILAR", "LUANA YIRETH MENDOZA MENDOZA", "ANGEL DARIO MORAGA URBINA", "LEONEL JESUS MORALES OBREGON", "KENNY ISMAEL PEREZ VALLE", "SARA DARETH PINTO BRICEÑO", "GEINER DAVID RODRIGUEZ ARTAVIA", "MARCO ANDRES SEQUEIRA GUTIERREZ", "ALEJANDRO JOSE VEGA PORRAS", "HOWARD ISAAC VEGA ESPINOZA", "JOSE PABLO VILLAFUERTE GUIDO"],
        "10-1": ["MAYLIN ANDREZ ACHIO DIAZ", "HENLLEL MARIA ALVARADO GUTIERREZ", "CRISTHIAN JOSUÉ ALVAREZ CASCANTE", "MILAGRO JAZMIN ANGULO COREA", "BARBARA NATASHA APARICIO MOLINA", "BRAYAN FRANCISCO ARAGON MARIN", "KARIDI YENDERLENE BALTODANO VASQUEZ", "JAIRO GEOVANNY BOLAÑOS HERNANDEZ", "KIANNA CARDENAS GONZALEZ", "YAUBRYCEL ZULIANY CASCANTE GÓMEZ", "DARYELIN YARETHSY GÓMEZ CORDERO", "NICOLE GABRIELA VELASQUEZ GUTIERREZ", "JUSTIN JOSE ANGULO MATARRITA", "MATHIAS CORDERO MARCHENA", "FABIO JIMENEZ BARRANTES", "MARIA LAURA MARCET BONILLA", "ANGELLE FIDEL MARTINEZ VASQUEZ", "JOSUÉ MATIAS MONTENEGRO RODRÍGUEZ", "SOFIA ELENA OVIEDO VIALES", "LUIS GENARO QUINTERO ACEVEDO", "LEINER RAFAEL ROSALES ZUÑIGA", "ANA CRISTINA RUIZ RODRIGUEZ", "LIZMARLING GISSELL SANCHEZ MARTINEZ", "KEVIN ANDREY VALLEJOS GÓMEZ", "MARIAN CELESTE ZUÑIGA SILVA"],
        "9-5": ["ALEXANDER AGUILAR MORENO", "MEYDALIN JASMIN ARAGÓN RAMÍREZ", "JASLENE ADRIANA ARAGÓN ALEMÁN", "BERNAL MATIAS CARBONELL ROSALES", "JUAN JACSDANI LÓPEZ BONILLA", "ADRIAN FERNANDO MATARRITA CASTELLÓN", "DILAN INESTA MENA TALENO", "HILARY ROCIO RIASCOS CHAVARRÍA", "KADIR ANTONIO RODRÍGUEZ GARCÍA", "BRAYS RUIZ ORTIZ", "YORELYS DARIANA ALFARO LARGAESPADAD", "KRISTEND STEVEN CASCANTE ANGULO", "BRALIN ORLANDO CHINCHILLA MATARRITA", "JOSÉ ALEJANDRO CORTES MORENO", "REYLI ANDRES DUARTE BALTODANO", "CALEB GUTIERRÉZ MENDOZA", "DEREK SEBASTIAN MENDEZ CHAVES", "ELIAN YAIR MEZA CASCANTE", "LILIESKA DEL CARMEN RAMÍREZ ORTEGA", "JIMENA MARÍA RODRIGUEZ SOBALBARRO"],
        "9-4": ["ADRIANA VALENTINA ARRIETA GUTIÉRREZ", "VALERY TATIANA CONEJO VARELA", "LUCAS CALEB DÍAZ VIALES", "ITZEL SOFÍA MARCHENA CARRANZA", "MARÍA JOSÉ MORALES CASTILLO", "MARY PAZ ORTIZ GUTIÉRREZ", "BRITANY JIMENA PADILLA CHEVEZ", "JOSE YADIR RAMÍREZ MARCHENA", "MARIO STEVEN RAMÍREZ MARCHENA", "KEISHA DANED RAMOS ARAYA", "GÉNESIS ELENA SALGADO PIÑAR", "KIANY YATXIRY APÚ CAMPOS", "LUIS DIEGO BUSTOS GUTIERREZ", "NIKOLAS ALBERTO CASCANTE HERNÁNDEZ", "FÁTIMA DÍAZ CHAVES", "DERECK MATEO ESQUIVAL LEAL", "TAMMY NASHELL FUENTES MENDOZA", "LIAN MOISÉS GRANADOS CASCANTE", "ORIANA JUÁREZ MAYORGA", "YARIELA LARA VILLEGAS", "MATHIAS ORTEGA BASTOS", "NAOMI RUIZ JAÉN", "CRILEY LUCÍA VILLEGAS BONILLA"],
        "9-3": ["JONATHAN ALBERTO ARAYA CUBILLO", "KRISTEN GUADALUPE BASTOS GUTIÉRREZ", "NAIARA SOFIA GONZALEZ MEDRANO", "JEREMY GUTIÉRREZ MORALES", "ESTEBAN LÓPEZ CHEVEZ", "JHOVANN JOSÉ SOTO MORAGA", "NEYTHAN ANDRES VARGAS TOSCANO", "WINDEL JOSUHA VEGA PEÑA", "MELANY MARÍA BALTODANO BALTODANO", "CARLOS MARIO BRICEÑO SOLÍS", "ANGELLY ESTEFANI BRICEÑO GONZÁLEZ", "SHARIHT ALONDRA CHAVARRÍA CERDAS", "JUSTIN SAMUEL ESPINOZA HERRERA", "ANDERSON JOSÉ FLORES DÍAZ", "MARIANGEL GUTIÉRREZ LEIVA", "JOSIMAR JESUS JIMÉNEZ MATARRITA", "JOSHUA LÓPEZ JUÁREZ", "FABIANA SOFÍA MARTÍNEZ ANGULO", "AMBAR LIZANDRA MENDOZA ORTIZ", "JOSUA JORJANY RAMÍREZ LARA", "ANGEL MATIAS ZÚÑIGA SÁNCHEZ"],
        "9-2": ["AXEL DANIEL ALMENDARES GUILLEN", "NILSEN EDUARDO ANGULO GUTIÉRREZ", "ANTHONY ISAAC FERNÁNDEZ MENDOZA", "MELANIE PAMELA GONZÁLEZ TREJOS", "KEYBRANY ALEISHA GUTIÉRREZ DRACKET", "OWEN MATARRITA URBINA", "SHARLIE JOSÉ MENA DÍAZ", "EMMANUEL PERAZA VARELA", "CHRISTOFER ALEJANDRO RAMIREZ TERCERO", "SANTIAGO PEREZ PIÑA", "YARIELA MARÍA BONILLA HIDALGO", "GABRIEL SANTIAGO JIMÉNEZ MOLINA", "MILTON LEON MARTIN", "JOSÉ ALEJANDRO MENA ORTIZ", "ORIANA DAYANA NOGUERA ORTIZ", "CÉSAR MATIAS ORTIZ GUTIÉRREZ", "STEVEN JOSUÉ SALAS CONEJO", "MEYERLIN NATASH VARGAS CASARES"],
        "9-1": ["NATALIA ALVAREZ FERNÁNDEZ", "NAYDELIN JULISSA BETANCOURT BUSTOS", "ADRIAN BUSTOS GUEVARA", "GILARY TAMARA CABALCETA CABALCETA", "ANDRY AREL ESPINOZA UMAÑA", "EDISON ANTONIO FONSECA NAVARRETE", "SAIMON MATHIAS FONSECA VADO", "EVANYELINA JIMÉNEZ BARRANTES", "AISHA VERENA JUÁREZ ESPINOZA", "LIA MAIRENA ORTIZ", "KARINA MORALES ORTEGA", "KENDALL ALBERTO SOBALBARRO ARROYO", "GALILEA DE LOS ANGELES VANEGAS NAVARRETE", "YULEIDY CARTÍN GUTIÉRREZ", "JEAN CARLOS CRUZ HERNÁNDEZ", "ORIANA ESPINOZA MARCHENA", "FABIÁN ANDRES MARCHENA BRICEÑO", "AXEL GABRIEL MATARRITA GUTIÉRREZ", "DELANY DARIANA MORAGA MARCHENA", "MARÍA DE LOS ANGELES OBANDO RAMÍREZ", "BERERZON HAZIEL RAMÍREZ GÓMEZ", "NAHOMY RODRÍGUEZ DE LA O"],
        "8-5": ["IKER EFREN CARVAJAL MADRIGAL", "MARIFER CUBILLO AGUILAR", "ERLYN JOSÉ ESPINOZA RODRÍGUEZ", "JOSIAS HERNÁNDEZ GUTIÉRREZ", "JOSÉ LUIS RODIRGUEZ MONGE", "JHON CRISTOPHER VILLALOBOS CHACÓN", "MATTYAS JOAN ZAMORA RODRÍGUEZ", "MARÍA CELESTE MOLINA MONTERO", "TARIS NATACHA ALVAREZ ROJAS", "DIANE ANDRÉS BRICEÑO GÓMEZ", "JIKEL ABRAHAM ESPINOZA CASTRO", "KIANNY SOFÍA GUTIÉREZ CARRANZA", "YORDAN YACY LAGUNA LÓPEZ", "SEBASTIAN RUIZ VASQUEZ", "ALEXIA SOFÍA VELÁSQUEZ GUTIÉRREZ", "KATIELA PAOLA ZAMORA RUIZ", "ESNAIDER ZÚÑIGA BARRANTES"],
        "8-4": ["CRISTEL NAOMY BRENES NAVARRO", "ORIANA JARETH CHAVEZ", "DILAN JOSUE HERNÁNDEZ VILLARREAL", "KARLA YURIETH LOPEZ CERDAS", "AKYAABIL MORALES GÓMEZ", "ANDREY VENTURA CHAVARRÍA", "FIBER ANLLELINA ZÚÑIGA REYES", "MARILYN VANESSA ALVAREZ LÓPEZ", "MARÍA FERNANDA ARRIETA CAMPOS", "STEISY DARIANA GALEANO VILLALOBOS", "YIRETH PEÑA ALVAREZ", "LUIS FERNANDO SOBALBARRO NARVAEZ", "DERIAN JAFET UMAÑA DUARTE"],
        "8-3": ["KEIRY DENISHA AGUILAR MATARRITA", "YAMILA BARRANTES NOGUERA", "JUDITH NAOMY CERDAS MORA", "DAFNE DANIELA GÓMEZ CONTRERAS", "ASLEGDI HENRÍQUEZ JIRÓN", "MARIANGEL LÓPEZ ÁLVAREZ", "KISHA VARGAS GUTIÉRREZ", "BRENDEN MAXELL DÍAZ VIALES", "NAIBEL FABIÁN FAJARDO TORRES", "JOSÉ STEVEN GUTIERREZ SANDOVAL", "NEITHAN MORAGA BARRANTES", "NEISELL STHEFAN ORTIZ MARCHENA", "SANTOS ISMAEL ZAPATA MÉNDEZ", "GABRIEL ZÚÑIGA MOSQUEIRA"],
        "8-2": ["SOFÍA MARÍA ALVAREZ FERNÁNDEZ", "ANDRES ARIAS GUTIÉRREZ", "JATZIRY MARCELA MENDEZ TORRES", "ASHLYN CELESTE MENDOZA ALVAREZ", "MILIETH SELENY MORALES GARCÍA", "ETHAN JACOB PASOS VARGAS", "MAYLIN MABEL PEÑA DÍAZ", "IGNACIO ALEJANDRO PORRAS JUÁREZ", "LEMARK YADIER RAMÍREZ SERRANO", "DARIELA MARÍA ROSALES GUTIÉRREZ", "ANA VICTORIA URBINA VILLALOBOS", "MADELIN YURIELIS ZELEDÓN RUÍZ", "VICTORIA ZUÑIGA DÍAZ", "WINSTON JOSÉ ARRIETA GONZÁLEZ", "JIMENA CAMPOS MORENO", "ABNER ABDIEL DÁVILA BOLAÑOS", "REICHEL MARIELA GARCÍA CERDA", "HABRIL JAEN BUZANO", "EMILY KASSANDRA MATARRITA GUTIÉRREZ", "JOEL JOSUÉ RUÍZ CORRALES", "MARJORIE ANDREA SERRANO VILLAFUERTE", "YIMAHN SAMANTHA TSVI GUTIÉRREZ", "DERECK JOSÉ YESCA CORDERO"],
        "8-1": ["JAYSON ANDRES ARAGÓN MARÍN", "SHEILA NAYELI BERMÚDEZ MORAGA", "YEIDEN JOSUÉ CARRILLO VEGA", "VICTOR SNAYDER CUBILLO MARCHENA", "RONALDO GABRIEL GONZALEZ CASTILLO", "KENDAL JOSUÉ GUTIÉRREZ BRICEÑO", "SOFÍA ALEXANDRA JIMÉNEZ ORTIZ", "JEYSON FABIAN JIMÉNEZ AGUILAR", "YEURIN JOSUÉ LEAL RODRÍGUEZ", "ROSA IVANNIA MEJÍA LÓPEZ", "MARIANGEL PIÑAR RUIZ", "ASHLY MARÍA QUIROS GARCÍA", "MARÍA PAULA RODRIGUEZ PIZARRO", "GAEL FABIÁN RUIZ GÓMEZ", "ALEX HIROSHI BALTODANO CASTILLO", "JOSE MARIANO CASCANTE GONZÁLEZ", "JOSEPH SAID CRUZ MORA", "WILBERTH ANDREY DÍAZ OBANDO", "MARIA ESTHER ESPINOZA CABALCETA", "NAZARETH ESPINOZA CORONADO", "MARLON ANDREY GONZALEZ MARTINEZ", "JEDREK DAVID GONZALEZ CAMPOS", "SEBASTIAN SNAYDER GUTIERREZ RODRIGUEZ", "DILLAN DAVID ORTIZ OWENS", "CARLOS DANIEL RODRIGUEZ ARTAVIA", "JONATHAN JOHEL RODRÍGUEZ GUTIÉRREZ"],
        "7-4": ["IMARA DOMINGA ARAUZ GUADAMUZ", "ESTEISY DAYANA BUSTOS RAMOS", "SABRINA CHAVEZ MONTERO", "BRAINY DANISSA CHINCHILLA MATARRITA", "IAN JOSUE CONTRERAS GUTIERREZ", "SHIRLEY DE LOS ANGELES DÍAZ LÓPEZ", "LUIS DANIEL GÓMEZ GUTIERREZ", "GABRIEL LEAL LEIVA", "ANDERSON ORTIZ ZÚÑIGA", "KEYSHA VALENTINA PEÑA JIMENEZ", "KRISBEL JUDITH PRAVIA HUETE", "YULIETH ESTHER RODRIGUEZ GARCIA", "EDRIAN ANDRÉS SEQUEIRA CASTAÑEDA", "ANDRÉS AGUIRRE AVILES", "MARCO ALEJANDRO ALMENDARES GUILLEN", "IAM JAFFETH CHAVES GOMEZ", "ANA SOFÍA CORTES MORENO", "SEBASTIAN JESÚS GÓMEZ HERNÁNDEZ", "BRANDON JOSUE LÓPEZ DÍAZ", "JOSÉ DANIEL QUINTERO ACEVEDO", "ANDY STIF SILES MATARRITA", "HUGO EMMANUEL SOLÍS PERAZA", "NAHOMI SOFÍA VASQUEZ CHAVES", "MARÍA BELEN ZAMORA MORERA"],
        "7-3": ["ARIANNA VALERIA ARRIETA GUTIERREZ", "CIARA NAOMY BARRANTES REYES", "JEREMY DANIEL BATISTA MURILLO", "YONAILYS NOELIA CHAVARRIA DIAZ", "JAYLAH ARLETH CHAVARRIA MENDEZ", "ELIZABETH GARCIA VAN LAAR HOVEN", "BRYANA RACHELL GONZALEZ PERALTA", "NAZARET HERNANDEZ GUTIERREZ", "WILFREDY JOSE MARTINEZ ALVAREZ", "MATHEW PORRAS GÓMEZ", "MARIA FERNANDA REYES VILLARREAL", "DAMIAN LEONARDO VARGAS TOSCANO", "BRYANNA ZUÑIGA RAMIREZ", "MONSERRATH BRICEÑO REYES", "ARLYN SOFIA COREA ALFARO", "DYLAN ALEXANDER DÍAZ CASTELLÓN", "KEICHELL DARIANA GUEVARA ZUÑIGA", "YANELI TATIANA GUTIERREZ CORONADO", "ZAILYN JIRON ZUÑIGA", "ELIAB ANDRES JOBERT OBANDO", "ELI DONAISYS MAIRENA MONTENEGRO", "BRIANNY VANESSA ROJAS LEIVA", "MARLON ANTONIO RUIZ BENAVIDES", "ALEX DAMIAN SANTANA HERNÁNDEZ", "CARLOS SAUL SILVA ORTIZ", "DARIANA CORINA ZUÑIGA UMAÑA"],
        "7-2": ["MEYBELINE JIRETH CARMONA JIMENEZ", "EMILIANO DIAZ OVIEDO", "ETHAN SANTIAGO GOMEZ CONCEPCION", "SAMUEL ANTONIO GUTIEEREZ ZUÑIGA", "JIMENA GUTIERREZ MOLINA", "MARYPAZ GUTIERREZ ZUÑIGA", "JOSE SAMUEL HERNANDEZ PEREZ", "NEYMAR JOSE LEAL CARMONA", "MERGIE ALEXANDRA MELENDEZ MENDOZA", "ESLEYKER MIDOUGLAS NAVARRETE BERMUDEZ", "EPSY IRELA ORTIZ GUTIERREZ", "GERARD PEREZ RUIZ", "NEIMER OCTAVIO ROSALES ZUÑIGA", "MARITZA AGUILAR ORTIZ", "OLMAN GERARDO BALTODANO CRUZ", "VALERY BRICEÑO BUSTOS", "QUIENER ALEJANDRO DIAZ HERNANDEZ", "ANA PAOLA DUARTE CASTELLÓN", "BRIANNA MICHELLE LEWIS BALLESTEROS", "BREYLAN RICARDO MURILLO LEDEZMA", "SHERELDIN LIZELAINE ORTIZ AGUILAR", "ABIGAIL ORTIZ HERRERA", "AYEIKA MAIRETH VEGA PEÑA"],
        "7-1": ["MARIA CELESTE ANGULO AVILES", "RYAN STEVEN CARTÍN GUTIERREZ", "LILLIANA ISABEL DIAZ VADO", "ASHLEY DARIANA DINARTE COREA", "CHRISTOPHER JIMENEZ SOLANO", "THIAGO DARIEL JUAREZ ZUÑIGA", "LENY JOSUA MENA TALENO", "ISAAC DAVID MENDOZA VENEGAS", "MARÍA JOSE MONTES MARTINEZ", "EYNGEL YARIELA MORALES CERDAS", "DANNA VANESSA SOBALBARRO ARROYO", "ISAIAS DANIEL VARGAS CORTEZ", "BERNABET RAFAEL ACUÑA GÓMEZ", "AMBER DACHARY ALVAREZ GUTIERREZ", "SANTIAGO CASCANTE BONILLA", "EWARD DAIAN CEDEÑO SEGURA", "BRAYLEN COLLADO CASTRILLO", "JERRY STIFF CUBILLO PERAZA", "SAMANTHA DUARTE CASTELLÓN", "SAMIRAH ROSEMARY FLORES CALDERON", "YARA ABIGAIL GONZALEZ CAMPOS", "JOILYN ARIANY HERNANDEZ SOBALBARRO", "DERECK ANTHUAM MADRIGAL ARIAS", "LUIS ESNAIDER ORTIZ OVIEDO", "DILLAN SAIR QUIJANO AVELARES"]
    };

    // Variables globales
    let users = [];
    let secciones = [];
    let estudiantesPorSeccion = {};
    let registrosAsistencia = [];

    function inicializarDatos() {
        estudiantesPorSeccion = JSON.parse(JSON.stringify(estudiantesPorSeccionPrecargado));
        secciones = Object.keys(estudiantesPorSeccion).sort();
        persistAll();
    }

    function loadData() {
        const storedUsers = localStorage.getItem("sc_users_v6");
        users = storedUsers ? JSON.parse(storedUsers) : [{ username: "Arley", password: "mate123" }, { username: "Laura", password: "ciencias" }];
        
        const storedSecciones = localStorage.getItem("sc_secciones_v6");
        const storedEstudiantes = localStorage.getItem("sc_estudiantes_por_seccion_v6");
        if (storedSecciones && storedEstudiantes) {
            secciones = JSON.parse(storedSecciones);
            estudiantesPorSeccion = JSON.parse(storedEstudiantes);
        } else {
            inicializarDatos();
        }
        
        const storedRegistros = localStorage.getItem("sc_registros_asistencia_v6");
        registrosAsistencia = storedRegistros ? JSON.parse(storedRegistros) : [];
        persistAll();
    }
    
    function persistAll() {
        localStorage.setItem("sc_users_v6", JSON.stringify(users));
        localStorage.setItem("sc_secciones_v6", JSON.stringify(secciones));
        localStorage.setItem("sc_estudiantes_por_seccion_v6", JSON.stringify(estudiantesPorSeccion));
        localStorage.setItem("sc_registros_asistencia_v6", JSON.stringify(registrosAsistencia));
    }

    // === Funciones de importación Excel (opcional) ===
    function detectarColumnas(headers) {
        let colSeccion = null, colNombre = null;
        for (let i = 0; i < headers.length; i++) {
            const original = headers[i];
            const lower = original.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
            if (colSeccion === null && (lower.includes("seccion") || lower.includes("sección") || original === "SECCIÓN")) colSeccion = i;
            if (colNombre === null && (lower.includes("nombre completo") || lower.includes("estudiante") || lower.includes("alumno") || original === "NOMBRE COMPLETO")) colNombre = i;
        }
        if (colNombre === null) {
            let ap1 = headers.findIndex(h => h.toLowerCase().includes("apellido"));
            let ap2 = headers.findIndex(h => h.toLowerCase().includes("segundo apellido") || h.toLowerCase().includes("2º apellido"));
            let nom = headers.findIndex(h => h.toLowerCase().includes("nombre") && !h.toLowerCase().includes("apellido"));
            if (ap1 !== -1 && nom !== -1) return { colSeccion, colNombre: { type: "compound", ap1, ap2, nom } };
        }
        return { colSeccion, colNombre: colNombre !== null ? { type: "single", index: colNombre } : null };
    }

    function importarExcel(file) {
        const reader = new FileReader();
        reader.onload = function(e) {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const hoja = workbook.Sheets[workbook.SheetNames[0]];
            let rows = XLSX.utils.sheet_to_json(hoja, { header: 1, defval: "" });
            if (!rows.length) { alert("El archivo está vacío"); return; }
            const headers = rows[0].map(cell => String(cell || "").trim());
            const { colSeccion, colNombre } = detectarColumnas(headers);
            if (colSeccion === undefined) { alert("No se encontró columna de SECCIÓN"); return; }
            if (!colNombre) { alert("No se encontró columna de NOMBRE DE ESTUDIANTE"); return; }
            
            let nuevoMapa = {};
            for (let i = 1; i < rows.length; i++) {
                let seccionRaw = String(rows[i][colSeccion] || "").trim();
                if (seccionRaw === "") continue;
                let nombreCompleto = "";
                if (colNombre.type === "single") {
                    nombreCompleto = String(rows[i][colNombre.index] || "").trim();
                } else if (colNombre.type === "compound") {
                    let ap1 = String(rows[i][colNombre.ap1] || "").trim();
                    let ap2 = colNombre.ap2 !== -1 ? String(rows[i][colNombre.ap2] || "").trim() : "";
                    let nom = String(rows[i][colNombre.nom] || "").trim();
                    nombreCompleto = `${ap1} ${ap2} ${nom}`.replace(/\s+/g, " ").trim();
                }
                if (nombreCompleto === "") continue;
                if (!nuevoMapa[seccionRaw]) nuevoMapa[seccionRaw] = [];
                if (!nuevoMapa[seccionRaw].includes(nombreCompleto)) nuevoMapa[seccionRaw].push(nombreCompleto);
            }
            if (Object.keys(nuevoMapa).length === 0) { alert("No se extrajeron estudiantes"); return; }
            estudiantesPorSeccion = nuevoMapa;
            secciones = Object.keys(nuevoMapa).sort();
            persistAll();
            if (currentUser && !document.getElementById("dashboardPanel").classList.contains("hidden-panel")) {
                actualizarSelectSecciones("seccionSelector");
                if (secciones.length) renderListaEstudiantes(secciones[0]);
            }
            const previewDiv = document.getElementById("importPreview");
            previewDiv.style.display = "block";
            let previewHtml = `<strong>✅ Importación exitosa</strong><br>Secciones: ${secciones.length}<br>`;
            for (let sec in nuevoMapa) previewHtml += `<strong>${sec}</strong>: ${nuevoMapa[sec].length} estudiantes<br>`;
            previewDiv.innerHTML = previewHtml;
            renderAdminReportes();
            alert("Lista actualizada correctamente.");
        };
        reader.readAsArrayBuffer(file);
    }

    // === Funciones del profesor ===
    function actualizarSelectSecciones(selectorId) {
        const select = document.getElementById(selectorId);
        if (!select) return;
        select.innerHTML = "";
        secciones.forEach(sec => { let opt = document.createElement("option"); opt.value = sec; opt.textContent = sec; select.appendChild(opt); });
        if (secciones.length) select.value = secciones[0];
    }
    function renderListaEstudiantes(seccion) {
        const container = document.getElementById("listaEstudiantesContainer");
        if (!container) return;
        const estudiantes = estudiantesPorSeccion[seccion] || [];
        if (!estudiantes.length) { container.innerHTML = "<p>⚠️ No hay estudiantes asignados a esta sección.</p>"; return; }
        let html = `<table><thead><tr><th>Estudiante</th><th>Estado</th></tr></thead><tbody>`;
        estudiantes.forEach((est, idx) => {
            html += `<tr>
                        <td>${escapeHtml(est)}</td>
                        <td><select class="estado-select" id="estado_${idx}">
                                <option value="Presente">✅ Presente</option>
                                <option value="Tardía">⏰ Tardía</option>
                                <option value="Ausente">❌ Ausente</option>
                            </select>
                        </td>
                     </tr>`;
        });
        html += `</tbody></table>`;
        container.innerHTML = html;
    }
    function resetEstadosDefault() {
        const container = document.getElementById("listaEstudiantesContainer");
        if (container) container.querySelectorAll(".estado-select").forEach(sel => sel.value = "Presente");
    }
    function generarId() { return Date.now() + "-" + Math.random().toString(36).substr(2, 6); }
    function enviarAsistencia() {
        const materia = document.getElementById("profMateria").value.trim();
        const profesor = document.getElementById("profNombreAsist").value.trim();
        const seccion = document.getElementById("seccionSelector").value;
        const leccionDesde = document.getElementById("leccionDesde").value;
        const leccionHasta = document.getElementById("leccionHasta").value;
        const fechaActual = document.getElementById("fechaAuto").value;
        if (!materia || !profesor) { alert("Complete materia y nombre del profesor."); return; }
        if (parseInt(leccionDesde) > parseInt(leccionHasta)) { alert("Rango de lecciones inválido"); return; }
        const estudiantes = estudiantesPorSeccion[seccion] || [];
        const selects = document.querySelectorAll("#listaEstudiantesContainer .estado-select");
        if (selects.length !== estudiantes.length) { alert("Error al leer los estados"); return; }
        const estudiantesSeleccion = [];
        for (let i = 0; i < selects.length; i++) estudiantesSeleccion.push({ nombre: estudiantes[i], estado: selects[i].value });
        const nuevoRegistro = {
            id: generarId(), fecha: fechaActual, profesor, materia, seccion, leccionDesde, leccionHasta,
            rangoTexto: `Lección ${leccionDesde} a ${leccionHasta}`, estudiantes: estudiantesSeleccion, timestamp: Date.now()
        };
        registrosAsistencia.push(nuevoRegistro);
        persistAll();
        alert(`✅ Asistencia guardada para ${seccion} - ${materia} (${nuevoRegistro.rangoTexto})`);
        resetEstadosDefault();
    }
    function renderAdminReportes() {
        const container = document.getElementById("reportesAdminList");
        if (!container) return;
        if (!registrosAsistencia.length) { container.innerHTML = "<p>No hay registros de asistencia aún.</p>"; return; }
        let html = "";
        [...registrosAsistencia].sort((a,b)=>b.timestamp - a.timestamp).forEach(reg => {
            html += `<div style="border:1px solid #e2e8f0; border-radius:1rem; margin-bottom:1.5rem; padding:1rem;">
                        <div><strong>📅 ${reg.fecha}</strong> | ${escapeHtml(reg.profesor)} | ${escapeHtml(reg.materia)} | Sección ${reg.seccion} | ${reg.rangoTexto}</div>
                        <div><strong>ID:</strong> <code>${reg.id}</code></div>
                        <table style="width:100%; margin-top:0.75rem;"><thead><tr><th>Estudiante</th><th>Estado</th></tr></thead><tbody>`;
            reg.estudiantes.forEach(est => html += `<tr><td>${escapeHtml(est.nombre)}</td><td>${est.estado}</td></tr>`);
            html += `</tbody></table></div>`;
        });
        container.innerHTML = html;
    }
    function editarRegistroAdmin() {
        const id = document.getElementById("editRegId").value.trim();
        const index = registrosAsistencia.findIndex(r => r.id === id);
        if (index === -1) { alert("ID no encontrado"); return; }
        let nuevoRango = prompt("Editar rango de lecciones (ej. 1 a 3)", `${registrosAsistencia[index].leccionDesde} a ${registrosAsistencia[index].leccionHasta}`);
        if (nuevoRango && nuevoRango.includes("a")) {
            let [desde, hasta] = nuevoRango.split("a");
            registrosAsistencia[index].leccionDesde = desde.trim();
            registrosAsistencia[index].leccionHasta = hasta.trim();
            registrosAsistencia[index].rangoTexto = `Lección ${desde.trim()} a ${hasta.trim()}`;
        }
        if (confirm("¿Editar estados individualmente? (formato: nombre:estado; nombre2:estado2)")) {
            let nuevos = prompt("Ingrese pares nombre:estado separados por punto y coma. Ej: Ana Pérez:Presente; Carlos Ruiz:Tardía");
            if (nuevos) {
                nuevos.split(";").forEach(par => {
                    let [nom, estadoOk] = par.split(":");
                    if (nom && estadoOk) {
                        let estudiante = registrosAsistencia[index].estudiantes.find(e => e.nombre.trim().toLowerCase() === nom.trim().toLowerCase());
                        if (estudiante) estudiante.estado = estadoOk.trim();
                    }
                });
            }
        }
        persistAll();
        renderAdminReportes();
        alert("Registro editado");
    }
    function eliminarRegistroAdmin() {
        const id = document.getElementById("editRegId").value.trim();
        if (!id) return alert("Ingrese un ID válido");
        registrosAsistencia = registrosAsistencia.filter(r => r.id !== id);
        persistAll();
        renderAdminReportes();
        alert("Registro eliminado");
    }
    function escapeHtml(str) { return String(str).replace(/[&<>]/g, function(m){ if(m==='&') return '&amp;'; if(m==='<') return '&lt;'; if(m==='>') return '&gt;'; return m;}); }
    
    // === Autenticación ===
    let currentUser = null;
    function registrarUsuario() {
        let u = document.getElementById("loginUsername").value.trim();
        let p = document.getElementById("loginPassword").value.trim();
        if (!u || !p) { alert("Complete usuario y contraseña"); return; }
        if (users.find(us=>us.username===u)) { alert("El usuario ya existe"); return; }
        users.push({ username: u, password: p });
        persistAll();
        alert("✅ Registro exitoso. Ahora puede iniciar sesión.");
    }
    function iniciarSesion() {
        let u = document.getElementById("loginUsername").value.trim();
        let p = document.getElementById("loginPassword").value.trim();
        let user = users.find(us=>us.username===u && us.password===p);
        if (!user) { alert("Credenciales incorrectas"); return; }
        currentUser = u;
        document.getElementById("loginPanel").classList.add("hidden-panel");
        document.getElementById("dashboardPanel").classList.remove("hidden-panel");
        document.getElementById("adminPanel").classList.add("hidden-panel");
        document.getElementById("fechaAuto").value = new Date().toLocaleDateString('es-CR');
        actualizarSelectSecciones("seccionSelector");
        if (secciones.length) renderListaEstudiantes(secciones[0]);
        document.getElementById("seccionSelector").addEventListener("change", (e) => renderListaEstudiantes(e.target.value));
    }
    function cerrarSesion() { currentUser = null; document.getElementById("dashboardPanel").classList.add("hidden-panel"); document.getElementById("loginPanel").classList.remove("hidden-panel"); document.getElementById("adminPanel").classList.add("hidden-panel"); }
    
    // Panel secreto con nueva contraseña "admin"
    function mostrarAdminSecreto() {
        let clave = prompt("Acceso restringido - Ingrese contraseña de administración:");
        if (clave === "admin") {
            document.getElementById("loginPanel").classList.add("hidden-panel");
            document.getElementById("dashboardPanel").classList.add("hidden-panel");
            document.getElementById("adminPanel").classList.remove("hidden-panel");
            renderAdminReportes();
        } else if (clave !== null) {
            alert("Contraseña incorrecta. Acceso denegado.");
        }
    }
    
    function bindEvents() {
        document.getElementById("btnLogin").onclick = iniciarSesion;
        document.getElementById("btnRegister").onclick = registrarUsuario;
        document.getElementById("logoutBtnDashboard").onclick = cerrarSesion;
        document.getElementById("btnEnviarLista").onclick = enviarAsistencia;
        document.getElementById("btnResetEstados").onclick = resetEstadosDefault;
        document.getElementById("closeAdminBtn").onclick = () => { document.getElementById("adminPanel").classList.add("hidden-panel"); if(currentUser) document.getElementById("dashboardPanel").classList.remove("hidden-panel"); else document.getElementById("loginPanel").classList.remove("hidden-panel"); };
        document.getElementById("adminEditBtn").onclick = editarRegistroAdmin;
        document.getElementById("adminDeleteBtn").onclick = eliminarRegistroAdmin;
        document.getElementById("adminRefreshBtn").onclick = renderAdminReportes;
        document.querySelector(".main-header h1").ondblclick = mostrarAdminSecreto;
        document.getElementById("btnImportExcel").onclick = () => {
            const fileInput = document.getElementById("excelFileInput");
            if (fileInput.files.length === 0) { alert("Seleccione un archivo"); return; }
            importarExcel(fileInput.files[0]);
        };
    }
    
    loadData();
    bindEvents();
</script>
</body>
</html>
