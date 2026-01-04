const USER = "Jvillanueva";
const PASS = "12345";

// ================= ELEMENTOS =================
const loginScreen = document.getElementById("loginScreen");
const app = document.getElementById("app");
const txtUser = document.getElementById("txtUser");
const txtPass = document.getElementById("txtPass");
const btnLogin = document.getElementById("btnLogin");
const btnLogout = document.getElementById("btnLogout");
const welcome = document.getElementById("welcome");

const inputFiles = document.getElementById("inputFiles");
const btnLeer = document.getElementById("btnLeer");
const btnLimpiar = document.getElementById("btnLimpiar"); // 👈 NUEVO
const btnUnir = document.getElementById("btnUnir");
const listaHojas = document.getElementById("listaHojas");
const chkAll = document.getElementById("chkAll");

// ================= LOGIN =================
btnLogin.onclick = () => {
  if (txtUser.value === USER && txtPass.value === PASS) {
    loginScreen.classList.add("hidden");
    app.classList.remove("hidden");
    welcome.innerText = "Usuario: Jvillanueva";
  } else {
    alert("Credenciales incorrectas");
  }
};

btnLogout.onclick = () => location.reload();

// ================= ESTADO =================
let hojas = [];

// ================= EXTRAER GRADO / SECCIÓN =================
function extraerInfo(nombre) {
  const limpio = nombre.toUpperCase();
  const m = limpio.match(/(\d+)\s*([A-Z])/);
  if (!m) return { grado: 999, seccion: "Z" };
  return {
    grado: parseInt(m[1], 10),
    seccion: m[2]
  };
}

// ================= LEER ARCHIVOS =================
btnLeer.onclick = async () => {

  if (!inputFiles.files.length) {
    alert("Seleccione al menos un archivo Excel");
    return;
  }

  hojas = [];
  listaHojas.innerHTML = "";
  listaHojas.classList.remove("hidden");

  for (const file of inputFiles.files) {
    const data = await file.arrayBuffer();
    const wb = XLSX.read(data, { type: "array" });

    wb.SheetNames.forEach(sheetName => {
      hojas.push({
        wb,
        sheetName,
        info: extraerInfo(sheetName),
        checked: true
      });
    });
  }

  // ORDENAR POR GRADO Y SECCIÓN
  hojas.sort((a, b) => {
    if (a.info.grado !== b.info.grado)
      return a.info.grado - b.info.grado;
    return a.info.seccion.localeCompare(b.info.seccion);
  });

  hojas.forEach(h => {
    const chk = document.createElement("input");
    chk.type = "checkbox";
    chk.checked = true;
    chk.onchange = () => h.checked = chk.checked;

    h.chk = chk;

    const div = document.createElement("div");
    div.className = "sheet-item";
    div.appendChild(chk);
    div.append(` ${h.sheetName}`);
    listaHojas.appendChild(div);
  });

  chkAll.checked = true;
};

// ================= LIMPIAR ARCHIVOS =================
btnLimpiar.onclick = () => {
  inputFiles.value = "";
  hojas = [];
  listaHojas.innerHTML = "";
  listaHojas.classList.add("hidden");
  chkAll.checked = true;
};

// ================= SELECCIONAR TODAS =================
chkAll.onchange = () => {
  hojas.forEach(h => {
    h.checked = chkAll.checked;
    if (h.chk) h.chk.checked = chkAll.checked;
  });
};

// ================= UNIR EN UNA SOLA HOJA =================
btnUnir.onclick = () => {
  const seleccionadas = hojas.filter(h => h.checked);

  if (!seleccionadas.length) {
    alert("No hay hojas seleccionadas");
    return;
  }

  let dataFinal = [];
  let ultimoGrado = null;

  seleccionadas.forEach(h => {
    let rows = XLSX.utils.sheet_to_json(
      h.wb.Sheets[h.sheetName],
      { header: 1, defval: "" }
    );

    // eliminar filas vacías del final
    while (
      rows.length &&
      rows[rows.length - 1].every(c => c === "")
    ) {
      rows.pop();
    }

    if (!rows.length) return;

    if (ultimoGrado !== null && ultimoGrado !== h.info.grado) {
      dataFinal.push([], [], []);
    }

    if (dataFinal.length === 0) {
      dataFinal.push(...rows);
    } else {
      dataFinal.push(...rows.slice(1));
    }

    ultimoGrado = h.info.grado;
  });

  if (!dataFinal.length) {
    alert("Las hojas están vacías");
    return;
  }

  const ws = XLSX.utils.aoa_to_sheet(dataFinal);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "INFORME GENERAL");
  XLSX.writeFile(wb, "Informe_Jose_Pardo_Barrera.xlsx");
};
