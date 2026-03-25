/**
 * 1. CONFIGURACIÓN Y USUARIOS
 */
const CONFIG = {
    URL_EXCEL: "https://onedrive.live.com/download?resid=00098489F3B5F313&authkey=!AOR42Cn1_uAtzbA&em=2", 
    SESION_KEY: "rrhh_auth_token",
    USER_KEY: "rrhh_user_name"
};

const listaUsuarios = [
    { user: "josue.rrhh", pass: "Admin123456", nombre: "Josué Hernandez" },
    { user: "Anny.rrhh", pass: "Admin123456", nombre: "Anny Osejo" }
];

/**
 * 2. LÓGICA DE SESIÓN (LOGIN)
 */
function login() {
    const uInput = document.getElementById('user').value.trim();
    const pInput = document.getElementById('pass').value;
    const errorMsg = document.getElementById('login-error');

    const auth = listaUsuarios.find(u => u.user === uInput && u.pass === pInput);

    if (auth) {
        sessionStorage.setItem(CONFIG.SESION_KEY, "true");
        sessionStorage.setItem(CONFIG.USER_KEY, auth.nombre);
        mostrarDashboard();
    } else {
        errorMsg.classList.remove('hidden');
        setTimeout(() => errorMsg.classList.add('hidden'), 3000);
    }
}

function mostrarDashboard() {
    document.getElementById('section-login').classList.add('hidden');
    document.getElementById('section-dashboard').classList.remove('hidden');
    
    const display = document.getElementById('userNameDisplay');
    if (display) {
        display.innerText = `Hola, ${sessionStorage.getItem(CONFIG.USER_KEY)}`;
    }
    // Inicializar iconos de Lucide
    lucide.createIcons();
}

function logout() {
    sessionStorage.clear();
    location.reload();
}

/**
 * 3. BUSCADOR POR IDENTIDAD
 */
async function buscarEnOneDrive() {
    const input = document.getElementById('inputCodigo');
    // Limpieza de guiones para la comparación
    const identidadBuscada = input.value.trim().replace(/-/g, ""); 
    const btn = document.getElementById('btnBuscar');
    const loader = document.getElementById('loader');
    const resDiv = document.getElementById('resultado');
    const errDiv = document.getElementById('errorBusqueda');

    if (!identidadBuscada) {
        input.classList.add('border-red-500');
        return;
    }

    // Reset UI
    input.classList.remove('border-red-500');
    resDiv.classList.add('hidden');
    errDiv.classList.add('hidden');
    loader.classList.remove('hidden');
    btn.disabled = true;

    try {
        const response = await fetch(CONFIG.URL_EXCEL, { cache: "no-store" });
        if (!response.ok) throw new Error("Error al conectar con OneDrive");
        
        const arrayBuffer = await response.arrayBuffer();
        const data = new Uint8Array(arrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet);

        // BUSCAR POR COLUMNA "IDENTIDAD"
        const empleado = rows.find(r => {
            const idEnExcel = String(r.IDENTIDAD || "").replace(/-/g, "");
            return idEnExcel === identidadBuscada;
        });

        if (empleado) {
            document.getElementById('resNombre').innerText = empleado.Nombre || 'No Registrado';
            document.getElementById('resPuesto').innerText = empleado.Puesto || 'N/D';
            document.getElementById('resUnidad').innerText = empleado.Unidad || 'N/D';
            resDiv.classList.remove('hidden');
        } else {
            errDiv.classList.remove('hidden');
        }
    } catch (error) {
        console.error(error);
        alert("⚠️ Error: Asegúrese de estar usando Live Server para ver los datos.");
    } finally {
        loader.classList.add('hidden');
        btn.disabled = false;
    }
}

/**
 * 4. INICIO AUTOMÁTICO
 */
window.onload = () => {
    if (sessionStorage.getItem(CONFIG.SESION_KEY) === "true") {
        mostrarDashboard();
    }
    lucide.createIcons();
};