let datosExcel = [];
let cursosDisponibles = [];
let alumnosCurso = [];
let alumnosPendientes = [];
let anguloActual = 0;
let girando = false;

let audioContext = null;
let intervaloSonidoRuleta = null;
let vocesDisponibles = [];

const colores = [
  "#60a5fa",
  "#34d399",
  "#fbbf24",
  "#f87171",
  "#a78bfa",
  "#fb7185",
  "#38bdf8",
  "#4ade80",
  "#f97316",
  "#22c55e",
  "#818cf8",
  "#e879f9",
  "#2dd4bf",
  "#facc15",
  "#fb923c",
  "#c084fc"
];

const inputExcel = document.getElementById("inputExcel");
const btnGirar = document.getElementById("btnGirar");
const btnReiniciar = document.getElementById("btnReiniciar");
const btnLimpiar = document.getElementById("btnLimpiar");

const selectCurso = document.getElementById("selectCurso");
const infoCurso = document.getElementById("infoCurso");
const resultado = document.getElementById("resultado");
const detalleResultado = document.getElementById("detalleResultado");
const tablaAlumnos = document.getElementById("tablaAlumnos");
const chkVoz = document.getElementById("chkVoz");

const canvas = document.getElementById("canvasRuleta");
const ctx = canvas.getContext("2d");

inputExcel.addEventListener("change", cargarExcelDesdeArchivo);
btnGirar.addEventListener("click", girarRuleta);
btnReiniciar.addEventListener("click", reiniciarCurso);
btnLimpiar.addEventListener("click", limpiarTodo);
selectCurso.addEventListener("change", cargarCursoSeleccionado);

dibujarRuletaVacia("Sin alumnos");
cargarVoces();

/* =====================================================
   CARGAR EXCEL DESDE LA COMPUTADORA
===================================================== */

function cargarExcelDesdeArchivo(event) {
  limpiarDatosDeExcel();

  const archivo = event.target.files[0];

  if (!archivo) {
    resultado.textContent = "No se seleccionó ningún archivo.";
    detalleResultado.textContent = "Selecciona un archivo Excel para continuar.";
    return;
  }

  resultado.textContent = "Cargando Excel...";
  detalleResultado.textContent = "Leyendo el archivo seleccionado.";

  const lector = new FileReader();

  lector.onload = function(e) {
    try {
      const data = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type: "array" });

      if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
        throw new Error("El Excel no tiene hojas disponibles.");
      }

      const primeraHoja = workbook.SheetNames[0];
      const hoja = workbook.Sheets[primeraHoja];

      const filas = XLSX.utils.sheet_to_json(hoja, {
        defval: "",
        raw: false
      });

      if (filas.length === 0) {
        throw new Error("El Excel está vacío.");
      }

      datosExcel = procesarFilasExcel(filas);

      if (datosExcel.length === 0) {
        const encabezados = Object.keys(filas[0]).join(", ");

        throw new Error(
          "No se encontraron alumnos válidos. Revisa los encabezados del Excel. Encabezados detectados: " +
          encabezados
        );
      }

      cargarCursosEnSelector();

      resultado.textContent = "Excel cargado correctamente.";
      detalleResultado.textContent = "Ahora selecciona un curso para cargar sus alumnos.";

    } catch (error) {
      console.error(error);

      resultado.textContent = "No se pudo cargar el Excel.";
      detalleResultado.textContent = error.message;

      alert(error.message);
    }
  };

  lector.onerror = function() {
    resultado.textContent = "Error al leer el archivo.";
    detalleResultado.textContent = "Intenta seleccionar nuevamente el Excel.";
  };

  lector.readAsArrayBuffer(archivo);
}

/* =====================================================
   PROCESAR DATOS DEL EXCEL
===================================================== */

function procesarFilasExcel(filas) {
  return filas
    .map((fila, index) => {
      const curso = obtenerValor(fila, [
        "Curso",
        "curso",
        "CURSO",
        "Nombre curso",
        "Nombre del curso",
        "Asignatura",
        "asignatura",
        "Materia",
        "materia",
        "Sección",
        "Seccion",
        "Aula"
      ]);

      const codigo = obtenerValor(fila, [
        "Código",
        "Codigo",
        "codigo",
        "CODIGO",
        "Código alumno",
        "Codigo alumno",
        "Código de alumno",
        "Codigo de alumno",
        "Código de alumnos",
        "Codigo de alumnos",
        "CodAlumno",
        "cod_alumno",
        "Cod. Alumno",
        "ID",
        "Id",
        "id"
      ]);

      const nombre = obtenerValor(fila, [
        "Nombres completos",
        "Nombre completo",
        "NOMBRES COMPLETOS",
        "Apellidos y nombres",
        "Apellidos y Nombres",
        "Nombres y apellidos",
        "Alumno",
        "alumno",
        "Estudiante",
        "estudiante",
        "Nombre",
        "Nombres"
      ]);

      return {
        idInterno: index + 1,
        curso: limpiarTexto(curso),
        codigo: limpiarTexto(codigo),
        nombre: limpiarTexto(nombre)
      };
    })
    .filter(item => item.curso !== "" && item.nombre !== "");
}

function obtenerValor(fila, posiblesColumnas) {
  const mapaNormalizado = {};

  Object.keys(fila).forEach(columnaOriginal => {
    const claveNormalizada = normalizarTexto(columnaOriginal);
    mapaNormalizado[claveNormalizada] = fila[columnaOriginal];
  });

  for (const columna of posiblesColumnas) {
    const claveBuscada = normalizarTexto(columna);

    if (
      mapaNormalizado[claveBuscada] !== undefined &&
      mapaNormalizado[claveBuscada] !== null &&
      String(mapaNormalizado[claveBuscada]).trim() !== ""
    ) {
      return String(mapaNormalizado[claveBuscada]).trim();
    }
  }

  return "";
}

function normalizarTexto(texto) {
  return String(texto)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/\s+/g, " ")
    .trim();
}

function limpiarTexto(texto) {
  return String(texto || "")
    .replace(/\s+/g, " ")
    .trim();
}

/* =====================================================
   CURSOS
===================================================== */

function cargarCursosEnSelector() {
  cursosDisponibles = [...new Set(datosExcel.map(item => item.curso))]
    .filter(curso => curso !== "")
    .sort();

  selectCurso.innerHTML = '<option value="">Selecciona un curso</option>';

  cursosDisponibles.forEach(curso => {
    const option = document.createElement("option");
    option.value = curso;
    option.textContent = curso;
    selectCurso.appendChild(option);
  });

  selectCurso.disabled = false;

  infoCurso.innerHTML = `
    Cursos encontrados: ${cursosDisponibles.length} <br>
    Alumnos cargados: 0 <br>
    Pendientes: 0
  `;

  btnGirar.disabled = true;
}

function cargarCursoSeleccionado() {
  const cursoSeleccionado = selectCurso.value;

  if (cursoSeleccionado === "") {
    limpiarCursoActual();

    resultado.textContent = "Resultado: todavía no se ha sorteado";
    detalleResultado.textContent = "Selecciona un curso para iniciar.";

    return;
  }

  alumnosCurso = datosExcel
    .filter(item => item.curso === cursoSeleccionado)
    .map(item => {
      return {
        idInterno: item.idInterno,
        codigo: item.codigo,
        nombre: item.nombre,
        salio: false
      };
    });

  alumnosPendientes = alumnosCurso.filter(alumno => !alumno.salio);

  anguloActual = 0;
  girando = false;

  dibujarRuleta(alumnosPendientes);
  actualizarTabla();
  actualizarInfoCurso();

  resultado.textContent = "Curso cargado.";
  detalleResultado.textContent = "Ya puedes girar la ruleta.";

  btnGirar.disabled = alumnosPendientes.length === 0;
}

/* =====================================================
   RULETA
===================================================== */

function girarRuleta() {
  if (girando) {
    return;
  }

  if (alumnosPendientes.length === 0) {
    alert("Ya salieron todos los alumnos. Presiona Reiniciar curso para volver a sortear.");
    return;
  }

  girando = true;
  btnGirar.disabled = true;

  resultado.textContent = "Girando...";
  detalleResultado.textContent = "La ruleta está seleccionando un alumno.";

  detenerVoz();
  iniciarSonidoRuleta();

  const indiceGanador = Math.floor(Math.random() * alumnosPendientes.length);
  const alumnoGanador = alumnosPendientes[indiceGanador];

  const total = alumnosPendientes.length;
  const gradosPorAlumno = 360 / total;
  const centroSegmento = indiceGanador * gradosPorAlumno + gradosPorAlumno / 2;

  const anguloActualNormalizado = normalizarAngulo(anguloActual);

  let giroNecesario = 270 - centroSegmento - anguloActualNormalizado;
  giroNecesario = normalizarAngulo(giroNecesario);

  const vueltasCompletas = 360 * 6;
  const anguloInicio = anguloActual;
  const anguloFinal = anguloActual + vueltasCompletas + giroNecesario;

  const duracion = 4500;
  const tiempoInicio = performance.now();

  function animar(tiempoActual) {
    const progreso = Math.min((tiempoActual - tiempoInicio) / duracion, 1);
    const suavizado = 1 - Math.pow(1 - progreso, 4);

    anguloActual = anguloInicio + (anguloFinal - anguloInicio) * suavizado;

    ctx.clearRect(0, 0, canvas.width, canvas.height);

    ctx.save();
    ctx.translate(canvas.width / 2, canvas.height / 2);
    ctx.rotate((anguloActual * Math.PI) / 180);
    ctx.translate(-canvas.width / 2, -canvas.height / 2);

    dibujarRuleta(alumnosPendientes, false);

    ctx.restore();

    if (progreso < 1) {
      requestAnimationFrame(animar);
    } else {
      finalizarSorteo(alumnoGanador);
    }
  }

  requestAnimationFrame(animar);
}

function finalizarSorteo(alumnoGanador) {
  detenerSonidoRuleta();
  reproducirSonidoGanador();

  const alumnoOriginal = alumnosCurso.find(alumno => alumno.idInterno === alumnoGanador.idInterno);

  if (alumnoOriginal) {
    alumnoOriginal.salio = true;
  }

  alumnosPendientes = alumnosCurso.filter(alumno => !alumno.salio);

  resultado.textContent = alumnoGanador.nombre;

  detalleResultado.textContent =
    "Código: " + (alumnoGanador.codigo || "Sin código") +
    " | Pendientes: " + alumnosPendientes.length;

  actualizarTabla();
  actualizarInfoCurso();

  setTimeout(() => {
    leerNombreGanador(alumnoGanador.nombre);
  }, 700);

  girando = false;

  setTimeout(() => {
    anguloActual = 0;

    if (alumnosPendientes.length > 0) {
      dibujarRuleta(alumnosPendientes);
      btnGirar.disabled = false;
    } else {
      dibujarRuletaVacia("Todos salieron");
      btnGirar.disabled = true;
      detalleResultado.textContent = "Todos los alumnos del curso ya fueron sorteados.";
    }
  }, 700);
}

function normalizarAngulo(angulo) {
  return ((angulo % 360) + 360) % 360;
}

/* =====================================================
   DIBUJAR RULETA
===================================================== */

function dibujarRuleta(lista, limpiar = true) {
  if (limpiar) {
    ctx.clearRect(0, 0, canvas.width, canvas.height);
  }

  const total = lista.length;

  if (total === 0) {
    dibujarRuletaVacia("Sin alumnos");
    return;
  }

  const centroX = canvas.width / 2;
  const centroY = canvas.height / 2;
  const radio = 200;
  const anguloPorAlumno = (2 * Math.PI) / total;

  for (let i = 0; i < total; i++) {
    const anguloInicio = i * anguloPorAlumno;
    const anguloFin = anguloInicio + anguloPorAlumno;

    ctx.beginPath();
    ctx.moveTo(centroX, centroY);
    ctx.arc(centroX, centroY, radio, anguloInicio, anguloFin);
    ctx.closePath();

    ctx.fillStyle = colores[i % colores.length];
    ctx.fill();

    ctx.strokeStyle = "white";
    ctx.lineWidth = 2;
    ctx.stroke();

    dibujarTextoSegmento(lista[i].nombre, anguloInicio, anguloPorAlumno, radio);
  }

  dibujarCentroRuleta();
}

function dibujarTextoSegmento(nombre, anguloInicio, anguloPorAlumno, radio) {
  const centroX = canvas.width / 2;
  const centroY = canvas.height / 2;

  const anguloTexto = anguloInicio + anguloPorAlumno / 2;

  ctx.save();
  ctx.translate(centroX, centroY);
  ctx.rotate(anguloTexto);

  ctx.textAlign = "right";
  ctx.textBaseline = "middle";
  ctx.fillStyle = "#111827";

  const totalAlumnos = alumnosPendientes.length;

  if (totalAlumnos <= 12) {
    ctx.font = "bold 13px Arial";
  } else if (totalAlumnos <= 25) {
    ctx.font = "bold 10px Arial";
  } else {
    ctx.font = "bold 8px Arial";
  }

  const nombreCorto = obtenerNombreCorto(nombre, totalAlumnos);

  ctx.fillText(nombreCorto, radio - 12, 0);

  ctx.restore();
}

function obtenerNombreCorto(nombre, totalAlumnos) {
  let limite = 24;

  if (totalAlumnos > 12 && totalAlumnos <= 25) {
    limite = 18;
  }

  if (totalAlumnos > 25) {
    limite = 13;
  }

  if (nombre.length > limite) {
    return nombre.substring(0, limite) + "...";
  }

  return nombre;
}

function dibujarCentroRuleta() {
  const centroX = canvas.width / 2;
  const centroY = canvas.height / 2;

  ctx.beginPath();
  ctx.arc(centroX, centroY, 58, 0, 2 * Math.PI);
  ctx.fillStyle = "white";
  ctx.fill();

  ctx.strokeStyle = "#1f2937";
  ctx.lineWidth = 5;
  ctx.stroke();

  ctx.fillStyle = "#1f2937";
  ctx.font = "bold 16px Arial";
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";
  ctx.fillText("GIRAR", centroX, centroY);
}

function dibujarRuletaVacia(texto = "Sin alumnos") {
  ctx.clearRect(0, 0, canvas.width, canvas.height);

  const centroX = canvas.width / 2;
  const centroY = canvas.height / 2;
  const radio = 200;

  ctx.beginPath();
  ctx.arc(centroX, centroY, radio, 0, 2 * Math.PI);
  ctx.fillStyle = "#e5e7eb";
  ctx.fill();

  ctx.strokeStyle = "#1f2937";
  ctx.lineWidth = 5;
  ctx.stroke();

  ctx.fillStyle = "#374151";
  ctx.font = "bold 24px Arial";
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";
  ctx.fillText(texto, centroX, centroY);
}

/* =====================================================
   TABLA E INFORMACIÓN
===================================================== */

function actualizarTabla() {
  tablaAlumnos.innerHTML = "";

  if (alumnosCurso.length === 0) {
    tablaAlumnos.innerHTML = `
      <tr>
        <td colspan="3">Todavía no se ha cargado ningún curso.</td>
      </tr>
    `;
    return;
  }

  alumnosCurso.forEach(alumno => {
    const fila = document.createElement("tr");

    const estadoClase = alumno.salio ? "estado-salio" : "estado-pendiente";
    const estadoTexto = alumno.salio ? "Ya salió" : "Pendiente";

    fila.innerHTML = `
      <td>${escaparHTML(alumno.codigo || "-")}</td>
      <td>${escaparHTML(alumno.nombre)}</td>
      <td class="${estadoClase}">${estadoTexto}</td>
    `;

    tablaAlumnos.appendChild(fila);
  });
}

function actualizarInfoCurso() {
  const cursoSeleccionado = selectCurso.value || "No seleccionado";

  infoCurso.innerHTML = `
    Curso seleccionado: ${escaparHTML(cursoSeleccionado)} <br>
    Alumnos cargados: ${alumnosCurso.length} <br>
    Pendientes: ${alumnosPendientes.length}
  `;
}

function escaparHTML(texto) {
  return String(texto)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

/* =====================================================
   REINICIAR Y LIMPIAR
===================================================== */

function reiniciarCurso() {
  if (selectCurso.value === "" || alumnosCurso.length === 0) {
    alert("Primero selecciona un curso.");
    return;
  }

  detenerSonidoRuleta();
  detenerVoz();

  alumnosCurso.forEach(alumno => {
    alumno.salio = false;
  });

  alumnosPendientes = alumnosCurso.filter(alumno => !alumno.salio);
  anguloActual = 0;
  girando = false;

  dibujarRuleta(alumnosPendientes);
  actualizarTabla();
  actualizarInfoCurso();

  resultado.textContent = "Curso reiniciado.";
  detalleResultado.textContent = "Puedes volver a sortear desde el inicio.";

  btnGirar.disabled = alumnosPendientes.length === 0;
}

function limpiarTodo() {
  detenerSonidoRuleta();
  detenerVoz();

  datosExcel = [];
  cursosDisponibles = [];
  alumnosCurso = [];
  alumnosPendientes = [];
  anguloActual = 0;
  girando = false;

  inputExcel.value = "";

  selectCurso.innerHTML = '<option value="">Primero selecciona el Excel</option>';
  selectCurso.disabled = true;

  infoCurso.innerHTML = `
    Cursos encontrados: 0 <br>
    Alumnos cargados: 0 <br>
    Pendientes: 0
  `;

  tablaAlumnos.innerHTML = `
    <tr>
      <td colspan="3">Todavía no se ha cargado ningún curso.</td>
    </tr>
  `;

  resultado.textContent = "Resultado: todavía no se ha sorteado";
  detalleResultado.textContent = "Selecciona un Excel para iniciar.";

  btnGirar.disabled = true;

  dibujarRuletaVacia("Sin alumnos");
}

function limpiarDatosDeExcel() {
  detenerSonidoRuleta();
  detenerVoz();

  datosExcel = [];
  cursosDisponibles = [];
  alumnosCurso = [];
  alumnosPendientes = [];
  anguloActual = 0;
  girando = false;

  selectCurso.innerHTML = '<option value="">Primero selecciona el Excel</option>';
  selectCurso.disabled = true;

  infoCurso.innerHTML = `
    Cursos encontrados: 0 <br>
    Alumnos cargados: 0 <br>
    Pendientes: 0
  `;

  tablaAlumnos.innerHTML = `
    <tr>
      <td colspan="3">Todavía no se ha cargado ningún curso.</td>
    </tr>
  `;

  resultado.textContent = "Resultado: todavía no se ha sorteado";
  detalleResultado.textContent = "Selecciona un Excel para iniciar.";

  btnGirar.disabled = true;

  dibujarRuletaVacia("Sin alumnos");
}

function limpiarCursoActual() {
  detenerSonidoRuleta();
  detenerVoz();

  alumnosCurso = [];
  alumnosPendientes = [];
  anguloActual = 0;
  girando = false;

  tablaAlumnos.innerHTML = `
    <tr>
      <td colspan="3">Selecciona un curso para ver sus alumnos.</td>
    </tr>
  `;

  infoCurso.innerHTML = `
    Cursos encontrados: ${cursosDisponibles.length} <br>
    Alumnos cargados: 0 <br>
    Pendientes: 0
  `;

  btnGirar.disabled = true;

  dibujarRuletaVacia("Sin alumnos");
}

/* =====================================================
   SONIDOS
===================================================== */

function obtenerAudioContext() {
  if (!audioContext) {
    audioContext = new (window.AudioContext || window.webkitAudioContext)();
  }

  if (audioContext.state === "suspended") {
    audioContext.resume();
  }

  return audioContext;
}

function reproducirClickRuleta() {
  const audio = obtenerAudioContext();

  const oscilador = audio.createOscillator();
  const ganancia = audio.createGain();

  oscilador.type = "square";
  oscilador.frequency.setValueAtTime(650, audio.currentTime);

  ganancia.gain.setValueAtTime(0.08, audio.currentTime);
  ganancia.gain.exponentialRampToValueAtTime(0.001, audio.currentTime + 0.05);

  oscilador.connect(ganancia);
  ganancia.connect(audio.destination);

  oscilador.start(audio.currentTime);
  oscilador.stop(audio.currentTime + 0.05);
}

function iniciarSonidoRuleta() {
  detenerSonidoRuleta();

  reproducirClickRuleta();

  intervaloSonidoRuleta = setInterval(() => {
    reproducirClickRuleta();
  }, 90);
}

function detenerSonidoRuleta() {
  if (intervaloSonidoRuleta) {
    clearInterval(intervaloSonidoRuleta);
    intervaloSonidoRuleta = null;
  }
}

function reproducirSonidoGanador() {
  const audio = obtenerAudioContext();

  const notas = [523.25, 659.25, 783.99, 1046.50];

  notas.forEach((frecuencia, index) => {
    const oscilador = audio.createOscillator();
    const ganancia = audio.createGain();

    const inicio = audio.currentTime + index * 0.12;
    const fin = inicio + 0.25;

    oscilador.type = "sine";
    oscilador.frequency.setValueAtTime(frecuencia, inicio);

    ganancia.gain.setValueAtTime(0.12, inicio);
    ganancia.gain.exponentialRampToValueAtTime(0.001, fin);

    oscilador.connect(ganancia);
    ganancia.connect(audio.destination);

    oscilador.start(inicio);
    oscilador.stop(fin);
  });
}

/* =====================================================
   VOZ EN ESPAÑOL PERÚ
===================================================== */

function cargarVoces() {
  if (!("speechSynthesis" in window)) {
    return;
  }

  vocesDisponibles = window.speechSynthesis.getVoices();

  window.speechSynthesis.onvoiceschanged = () => {
    vocesDisponibles = window.speechSynthesis.getVoices();
  };
}

function leerNombreGanador(nombreAlumno) {
  if (!chkVoz || !chkVoz.checked) {
    return;
  }

  if (!("speechSynthesis" in window)) {
    console.warn("El navegador no soporta lectura por voz.");
    return;
  }

  detenerVoz();

  const mensaje = new SpeechSynthesisUtterance(
    "El alumno seleccionado es " + nombreAlumno
  );

  mensaje.lang = "es-PE";
  mensaje.rate = 0.9;
  mensaje.pitch = 1;
  mensaje.volume = 1;

  const vozPeruana = obtenerVozPeruana();

  if (vozPeruana) {
    mensaje.voice = vozPeruana;
  }

  window.speechSynthesis.speak(mensaje);
}

function obtenerVozPeruana() {
  const voces = vocesDisponibles.length > 0
    ? vocesDisponibles
    : window.speechSynthesis.getVoices();

  const vozPeruana = voces.find(voz => voz.lang === "es-PE");

  return vozPeruana || null;
}

function detenerVoz() {
  if ("speechSynthesis" in window) {
    window.speechSynthesis.cancel();
  }
}