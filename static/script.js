const $ = (sel) => document.querySelector(sel);
const logEl = $('#log');
const badgeRun = $('#badgeRunning');
const badgePaused = $('#badgePaused');
const linkLog = $('#linkLog');


async function api(path, opts = {}) {
    const res = await fetch(path, { headers: { 'Content-Type': 'application/json' }, ...opts });
    if (!res.ok) {
        const err = await res.json().catch(() => ({ error: res.statusText }));
        throw new Error(err.error || 'Falha na requisição');
    }
    return res.json();
}


function setButtons({ running, paused }) {
    $('#btnStart').disabled = running;
    $('#btnPause').disabled = !running || paused;
    $('#btnResume').disabled = !running || !paused;
    $('#btnStop').disabled = !running;
}


async function refresh() {
    try {
        const data = await api('/api/status');
        setButtons(data);
        badgeRun.textContent = data.running ? 'Executando' : 'Parado';
        badgeRun.className = 'badge ' + (data.running ? 'ok' : '');
        badgePaused.textContent = data.running ? (data.paused ? 'Pausado' : 'Rodando') : '—';
        badgePaused.className = 'badge ' + (data.paused ? 'warn' : '');


        if (data.logfile) {
            linkLog.style.display = 'inline-block';
            linkLog.href = '/logs/' + data.logfile;
        } else {
            linkLog.style.display = 'none';
        }


        logEl.textContent = (data.messages || []).reverse().join('\n');
        logEl.scrollTop = logEl.scrollHeight;
    } catch (e) {
        // opcionalmente exibir erro discreto no status
    }
}


// polling
setInterval(refresh, 1200);
refresh();


// Upload
$('#uploadForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    const file = $('#file').files[0];
    if (!file) return;
    const fd = new FormData();
    fd.append('file', file);
    const res = await fetch('/api/upload', { method: 'POST', body: fd });
    const data = await res.json();
    if (data.ok) {
        $('#uploadStatus').textContent = `Enviado: ${data.filename}`;
        $('#excel').value = data.filename;
    } else {
        $('#uploadStatus').textContent = 'Falha no upload';
    }
});


// Controles
$('#btnStart').addEventListener('click', async () => {
    try {
        const user = $('#user').value.trim();
        const password = $('#password').value.trim();
        const excel = $('#excel').value.trim();
        await api('/api/start', { method: 'POST', body: JSON.stringify({ user, password, excel }) });
        refresh();
    } catch (e) { alert(e.message); }
});


$('#btnPause').addEventListener('click', async () => {
    try { await api('/api/pause', { method: 'POST' }); refresh(); } catch (e) { alert(e.message); }
});
$('#btnResume').addEventListener('click', async () => {
    try { await api('/api/resume', { method: 'POST' }); refresh(); } catch (e) { alert(e.message); }
});
$('#btnStop').addEventListener('click', async () => {
    if (!confirm('Interromper a execução?')) return;
    try { await api('/api/stop', { method: 'POST' }); refresh(); } catch (e) { alert(e.message); }
});