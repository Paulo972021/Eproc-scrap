#!/usr/bin/env python3
"""
Automação TJSP v05 — nodriver + GUI + SQLite + navegação via portal.

Novidades desta versão:
  - Acessa o portal (consulta_1g/) antes de iniciar o loop
  - Clica no menu item #main-menu > li:nth-child(8) > a para chegar na consulta
  - Turnstile resolvido uma vez na entrada do portal
"""

from __future__ import annotations
import re, asyncio, random, sqlite3, threading, tkinter as tk, json, time
from tkinter import ttk, scrolledtext, messagebox
from datetime import datetime
from pathlib import Path
import nodriver as uc
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
try:
    from PIL import Image
    PIL_OK = True
except ImportError:
    PIL_OK = False

# ── URL & Regex ───────────────────────────────────────────────────────────────

URL_PORTAL  = "https://eproc-consulta.tjsp.jus.br/consulta_1g/"
URL_CONSULTA = (
    "https://eproc-consulta.tjsp.jus.br/consulta_1g/externo_controlador.php"
    "?acao=tjsp@consulta_unificada_publica/consultar"
)
PROCESSO_REGEX = re.compile(r"\d{7}-\d{2}\.\d{4}\.\d\.\d{2}\.\d{4}")
DEBUG_ROOT = "debug_eproc_tjsp_v08"

# ── Configurações ─────────────────────────────────────────────────────────────

path = r"C:\Users\Rotina_rast\Bases_rast\SP_Extintos"

CONFIG = {
    "excel": {
        "arquivo":     r"C:\Users\Rotina_rast\Bases_rast\proc_sp_rast.xlsx",
        "aba":          None,
        "coluna":       "A",
        "linha_inicio": 2,
    },
    "saida":    fr"{path}\resultados_eproc.xlsx",
    "db":       fr"{path}\resultados_eproc.db",
    "capturas": fr"{path}\capturas_eproc",   # pasta para prints
    "chrome":   r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    "timeout_s": 10,

    "pausas": {
        "apos_carregar_pagina":  (2.0, 3.5),
        "apos_turnstile":        (0.8, 1.5),
        "apos_selecionar":       (0.4, 0.8),
        "apos_digitar":          (0.3, 0.7),
        "apos_clicar_consultar": (3.0, 5.0),
        "apos_clicar_processo":  (2.5, 4.5),
        "entre_processos":       (4.0, 8.0),
        "digitacao_char":        (0.05, 0.18),
        "digitacao_pausa_extra": (0.2, 0.5),
    },
}

# ── Estado compartilhado ──────────────────────────────────────────────────────

class Estado:
    def __init__(self):
        self._lock        = threading.Lock()
        self._logs: list  = []
        self._pause_event = threading.Event()
        self._pause_event.set()
        self.pausado  = False
        self.parar    = False
        self.atual    = ""
        self.total    = 0
        self.concluidos = 0
        self.finalizado = False   # sinaliza que a thread terminou

    def log(self, msg: str):
        ts = datetime.now().strftime("%H:%M:%S")
        linha = f"[{ts}] {msg}"
        with self._lock:
            self._logs.append(linha)
        print(linha)

    def get_logs_novos(self, desde: int) -> list[str]:
        with self._lock:
            return self._logs[desde:]

    def pausar(self):
        with self._lock:
            self.pausado = True
        self._pause_event.clear()

    def continuar(self):
        with self._lock:
            self.pausado = False
        self._pause_event.set()

    def parar_tudo(self):
        with self._lock:
            self.parar = True
        self._pause_event.set()

    async def aguarda_se_pausado(self):
        while not self._pause_event.is_set():
            await asyncio.sleep(0.3)

estado = Estado()

# ── SQLite ────────────────────────────────────────────────────────────────────

DB_LOCK = threading.Lock()

def inicializar_db(caminho: str) -> sqlite3.Connection:
    conn = sqlite3.connect(caminho, check_same_thread=False)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS resultados (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            processo   TEXT UNIQUE,
            status     TEXT,
            situacao   TEXT,
            autor      TEXT,
            reu        TEXT,
            movimentos TEXT,
            mensagem   TEXT,
            timestamp  TEXT
        )
    """)
    conn.commit()
    return conn

def salvar_no_db(conn: sqlite3.Connection, dados: dict):
    with DB_LOCK:
        conn.execute("""
            INSERT OR REPLACE INTO resultados
                (processo, status, situacao, autor, reu, movimentos, mensagem, timestamp)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            dados["processo"],
            dados["status"],
            dados.get("situacao", ""),
            dados.get("autor", ""),
            dados.get("reu", ""),
            json.dumps(dados.get("movimentos", []), ensure_ascii=False),
            dados.get("mensagem", ""),
            dados.get("timestamp", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ))
        conn.commit()

def processos_ja_consultados(conn: sqlite3.Connection) -> set[str]:
    cur = conn.execute("SELECT processo FROM resultados")
    return {row[0] for row in cur.fetchall()}

def exportar_excel(conn: sqlite3.Connection, caminho: str):
    cur = conn.execute(
        "SELECT processo, status, situacao, autor, reu, movimentos, mensagem, timestamp FROM resultados ORDER BY id"
    )
    registros = []
    for row in cur.fetchall():
        processo, status, situacao, autor, reu, movimentos_json, mensagem, timestamp = row
        try:
            movimentos = json.loads(movimentos_json) if movimentos_json else []
        except Exception:
            movimentos = []

        if movimentos:
            for mov in movimentos:
                registros.append({
                    "Processo":  processo, "Status": status, "Situação": situacao,
                    "Autor":     autor,    "Réu":    reu,
                    "Data":      mov.get("data", ""), "Descrição": mov.get("descricao", ""),
                    "Mensagem":  mensagem, "Timestamp": timestamp,
                })
        else:
            registros.append({
                "Processo":  processo, "Status": status, "Situação": situacao,
                "Autor":     autor,    "Réu":    reu,
                "Data":      "",       "Descrição": "",
                "Mensagem":  mensagem, "Timestamp": timestamp,
            })

    df = pd.DataFrame(registros)
    with pd.ExcelWriter(caminho, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Resultados")
        ws = writer.sheets["Resultados"]
        for col, w in zip("ABCDEFGHI", [35,16,22,30,30,14,60,40,22]):
            ws.column_dimensions[col].width = w
    estado.log(f"Excel exportado: {caminho}")

# ── JS helpers injetados na página ───────────────────────────────────────────

# Intercepta alert/confirm nativos E captura toast/overlay do TJSP
DIALOG_INTERCEPT = """
    window.__tjspMsg__ = null;

    // 1) Intercepta dialogs nativos
    window.alert   = (m) => { window.__tjspMsg__ = String(m); };
    window.confirm = (m) => { window.__tjspMsg__ = String(m); return true; };
    window.prompt  = (m) => { window.__tjspMsg__ = String(m); return ''; };

    // 2) MutationObserver — varre TODO o DOM a cada mutação
    function _varrerMensagens() {
        // Seletores nomeados do eproc
        const SELS = [
            '#divInfraMensagem', '#divMensagem', '#divInfraBarraDica',
            '.infraMensagem', '.infraBarraDica', '.infraBarraAtencao',
            '.infraBarraErro', '[id*="Mensagem"]', '[id*="mensagem"]',
            '[class*="mensagem"]', '[class*="aviso"]', '[class*="alerta"]',
            '[class*="erro"]', '[class*="Erro"]',
        ];
        for (const s of SELS) {
            try {
                const el = document.querySelector(s);
                if (el && el.innerText.trim().length > 3) {
                    window.__tjspMsg__ = el.innerText.trim();
                    return;
                }
            } catch(e) {}
        }
        // Overlay/toast fixo no topo (eproc usa isso para alertas)
        document.querySelectorAll('div, span, p').forEach(el => {
            try {
                const st = window.getComputedStyle(el);
                const z  = parseInt(st.zIndex || '0');
                const txt = el.innerText.trim();
                if (
                    (st.position === 'fixed' || st.position === 'absolute')
                    && z > 50
                    && el.offsetTop < 300
                    && txt.length > 3
                    && txt.length < 500
                    && !window.__tjspMsg__
                ) {
                    window.__tjspMsg__ = txt;
                }
            } catch(e) {}
        });
    }

    const _obsMsg = new MutationObserver(_varrerMensagens);
    _obsMsg.observe(document.documentElement, {
        childList: true, subtree: true, characterData: true
    });
"""

# Detecta resolução do Turnstile via MutationObserver (mais confiável que polling)
TURNSTILE_OBSERVER = """
    window.__turnstileOk__ = false;

    // Verifica imediatamente se já estava resolvido
    (function checar() {
        const el = document.querySelector('input[name="cf-turnstile-response"]');
        if (el && el.value && el.value.length > 10) {
            window.__turnstileOk__ = true;
            return;
        }
    })();

    // Polling via setInterval (MutationObserver não captura mudança de .value)
    var _tsInterval = setInterval(function() {
        const el = document.querySelector('input[name="cf-turnstile-response"]');
        if (el && el.value && el.value.length > 10) {
            window.__turnstileOk__ = true;
            clearInterval(_tsInterval);
        }
    }, 500);

    // MutationObserver como complemento (captura reinjeção do widget)
    var _tsObs = new MutationObserver(function() {
        const el = document.querySelector('input[name="cf-turnstile-response"]');
        if (el && el.value && el.value.length > 10) {
            window.__turnstileOk__ = true;
        }
    });
    _tsObs.observe(document.body, { childList: true, subtree: true });
"""

CLIENT_DEBUG_INSTRUMENTATION = """
    (() => {
      if (window.__debugInstrumentationInit__) return;
      window.__debugInstrumentationInit__ = true;

      window.__debugNetwork__ = [];
      window.__debugConsole__ = [];

      const nowIso = () => new Date().toISOString();
      const pushConsole = (level, args) => {
        let text = '';
        try { text = args.map(a => (typeof a === 'string' ? a : JSON.stringify(a))).join(' '); }
        catch (e) { text = String(args); }
        window.__debugConsole__.push({ ts: nowIso(), level, text, url: location.href });
      };

      ['log', 'warn', 'error'].forEach(level => {
        const original = console[level];
        console[level] = function(...args) {
          pushConsole(level, args);
          return original.apply(console, args);
        };
      });

      window.addEventListener('error', (ev) => {
        window.__debugConsole__.push({
          ts: nowIso(), level: 'error', text: ev.message || 'window.error',
          source: ev.filename || '', line: ev.lineno || 0, col: ev.colno || 0,
          url: location.href
        });
      });

      window.addEventListener('unhandledrejection', (ev) => {
        let reason = '';
        try { reason = typeof ev.reason === 'string' ? ev.reason : JSON.stringify(ev.reason); }
        catch (e) { reason = String(ev.reason || 'unhandledrejection'); }
        window.__debugConsole__.push({ ts: nowIso(), level: 'error', text: `unhandledrejection: ${reason}`, url: location.href });
      });

      const collectReq = (entry) => window.__debugNetwork__.push({ ...entry, ts: nowIso() });

      const originalFetch = window.fetch;
      window.fetch = async function(input, init = {}) {
        const method = (init.method || 'GET').toUpperCase();
        const url = typeof input === 'string' ? input : (input && input.url ? input.url : String(input));
        const reqHeaders = init.headers || {};
        const payload = typeof init.body === 'string' ? init.body.slice(0, 5000) : (init.body ? '[non-string-body]' : null);
        try {
          const response = await originalFetch(input, init);
          let body = null;
          try {
            const clone = response.clone();
            body = await clone.text();
            if (body && body.length > 5000) body = body.slice(0, 5000) + '...[truncated]';
          } catch (e) {}
          collectReq({
            source: 'fetch', method, url, status: response.status,
            request_headers: reqHeaders, request_payload: payload,
            response_headers: Object.fromEntries(response.headers.entries()),
            response_body: body, resource_type: 'fetch'
          });
          return response;
        } catch (err) {
          collectReq({
            source: 'fetch', method, url, status: null,
            request_headers: reqHeaders, request_payload: payload,
            response_headers: {}, response_body: null,
            resource_type: 'fetch', error: String(err)
          });
          throw err;
        }
      };

      const Open = XMLHttpRequest.prototype.open;
      const SetHeader = XMLHttpRequest.prototype.setRequestHeader;
      const Send = XMLHttpRequest.prototype.send;

      XMLHttpRequest.prototype.open = function(method, url) {
        this.__dbg = { method: String(method || 'GET').toUpperCase(), url: String(url || ''), headers: {} };
        return Open.apply(this, arguments);
      };
      XMLHttpRequest.prototype.setRequestHeader = function(k, v) {
        if (this.__dbg) this.__dbg.headers[k] = v;
        return SetHeader.apply(this, arguments);
      };
      XMLHttpRequest.prototype.send = function(body) {
        const payload = typeof body === 'string' ? body.slice(0, 5000) : (body ? '[non-string-body]' : null);
        this.addEventListener('loadend', function() {
          let responseBody = null;
          try {
            if (typeof this.responseText === 'string') {
              responseBody = this.responseText;
              if (responseBody.length > 5000) responseBody = responseBody.slice(0, 5000) + '...[truncated]';
            }
          } catch (e) {}
          collectReq({
            source: 'xhr', method: this.__dbg?.method || 'GET', url: this.__dbg?.url || '',
            status: this.status || null, request_headers: this.__dbg?.headers || {},
            request_payload: payload, response_headers: this.getAllResponseHeaders() || '',
            response_body: responseBody, resource_type: 'xhr'
          });
        });
        return Send.apply(this, arguments);
      };

      window.__drainDebugData__ = () => {
        const network = [...window.__debugNetwork__];
        const consoleLogs = [...window.__debugConsole__];
        window.__debugNetwork__ = [];
        window.__debugConsole__ = [];
        return { network, consoleLogs };
      };
    })();
"""

def _slugify(valor: str) -> str:
    return re.sub(r"[^\w\-.]", "_", str(valor))

def get_debug_dirs(numero: str) -> dict[str, Path]:
    proc = _slugify(numero)
    base = Path(DEBUG_ROOT) / proc
    dirs = {
        "base": base,
        "html": base / "html",
        "screenshots": base / "screenshots",
        "network_open": base / "network" / "abrir_pagina",
        "network_consultar": base / "network" / "consultar",
        "console": base / "console_logs",
    }
    for d in dirs.values():
        d.mkdir(parents=True, exist_ok=True)
    return dirs

def salvar_json(caminho: Path, dados):
    caminho.parent.mkdir(parents=True, exist_ok=True)
    caminho.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")

async def _page_info(page) -> dict:
    try:
        return await page.evaluate("""() => ({
            url: window.location.href,
            title: document.title,
            readyState: document.readyState,
            navigation: performance.getEntriesByType('navigation')[0]?.toJSON?.() || null,
            ts: new Date().toISOString()
        })""")
    except Exception as e:
        return {"erro": str(e)}

async def salvar_html_momento(page, dirs: dict, nome: str):
    try:
        html = await page.evaluate("() => document.documentElement.outerHTML")
        (dirs["html"] / f"{nome}.html").write_text(html or "", encoding="utf-8")
        estado.log(f"[DEBUG][HTML] salvo: {nome}.html")
    except Exception as e:
        estado.log(f"[DEBUG][HTML-erro] {nome}: {e}")

async def salvar_screenshot_momento(page, dirs: dict, nome: str):
    try:
        await page.save_screenshot(str(dirs["screenshots"] / f"{nome}.png"))
        estado.log(f"[DEBUG][SHOT] salvo: {nome}.png")
    except Exception as e:
        estado.log(f"[DEBUG][SHOT-erro] {nome}: {e}")

async def detectar_elementos_dinamicos(page, dirs: dict, nome: str):
    try:
        achados = await page.evaluate("""() => {
            const checks = {
              modal: ['.modal', '[role="dialog"]', '.swal2-container'],
              toast: ['.toast', '.Toastify__toast', '[class*="toast"]'],
              alert: ['.alert', '[role="alert"]', '[class*="alert"]'],
              overlay: ['.overlay', '.loading-overlay', '[class*="overlay"]', '.blockUI'],
              banner: ['.banner', '[class*="banner"]', '#cookie-banner'],
              popup: ['[class*="popup"]', '[id*="popup"]'],
              iframe: ['iframe']
            };
            const out = { found: [], url: location.href, text: [] };
            for (const [tipo, sels] of Object.entries(checks)) {
              for (const sel of sels) {
                const els = Array.from(document.querySelectorAll(sel));
                for (const el of els) {
                  const st = getComputedStyle(el);
                  const visible = st.display !== 'none' && st.visibility !== 'hidden' && Number(st.opacity || '1') > 0 && el.getBoundingClientRect().width > 0;
                  if (!visible) continue;
                  const txt = (el.innerText || '').trim().slice(0, 500);
                  out.found.push({ tipo, selector: sel, tag: el.tagName, zIndex: st.zIndex || '', pointerEvents: st.pointerEvents || '' });
                  if (txt) out.text.push({ tipo, selector: sel, texto: txt });
                }
              }
            }
            out.blockingElements = Array.from(document.querySelectorAll('body *')).filter(el => {
              const st = getComputedStyle(el);
              const r = el.getBoundingClientRect();
              return (st.position === 'fixed' || st.position === 'absolute') && st.pointerEvents !== 'none' && (r.width * r.height) > (window.innerWidth * window.innerHeight * 0.3);
            }).slice(0, 10).map(el => ({ tag: el.tagName, id: el.id || '', className: el.className || '' }));
            return out;
        }""")
        salvar_json(dirs["console"] / f"dynamic_{nome}.json", achados)
        if achados.get("found") or achados.get("blockingElements"):
            estado.log(f"[DEBUG][DINAMICO] {nome}: encontrados={len(achados.get('found', []))}, bloqueios={len(achados.get('blockingElements', []))}")
            await salvar_screenshot_momento(page, dirs, f"suspeito_{nome}")
        else:
            estado.log(f"[DEBUG][DINAMICO] {nome}: sem elementos suspeitos visíveis")
    except Exception as e:
        estado.log(f"[DEBUG][DINAMICO-erro] {nome}: {e}")

async def init_debug_js(page):
    try:
        await page.evaluate(CLIENT_DEBUG_INSTRUMENTATION)
    except Exception as e:
        estado.log(f"[DEBUG][INIT-erro] {e}")

async def drenar_dados_debug(page) -> dict:
    try:
        data = await page.evaluate("() => window.__drainDebugData__ ? window.__drainDebugData__() : ({network: [], consoleLogs: []})")
        if not isinstance(data, dict):
            return {"network": [], "consoleLogs": []}
        return {"network": data.get("network", []), "consoleLogs": data.get("consoleLogs", [])}
    except Exception as e:
        estado.log(f"[DEBUG][DRAIN-erro] {e}")
        return {"network": [], "consoleLogs": []}

def salvar_network_por_request(reqs: list, pasta: Path, prefixo: str):
    salvar_json(pasta / f"{prefixo}_resumo.json", reqs)
    for idx, req in enumerate(reqs, start=1):
        salvar_json(pasta / f"{prefixo}_{idx:03d}.json", req)

def salvar_console_logs(logs: list, pasta_console: Path, nome: str):
    salvar_json(pasta_console / f"{nome}.json", logs)

# ── Funções de automação ──────────────────────────────────────────────────────

def delay(mn: float, mx: float) -> float:
    return random.uniform(mn, mx)

async def aguarda_turnstile(page, timeout_s: int) -> bool:
    """
    Aguarda o Cloudflare Turnstile resolver via MutationObserver.
    Retorna True se resolvido, False se timeout.
    """
    estado.log("Aguardando Turnstile (MutationObserver)...")

    # Injeta o observer assim que a página carrega
    try:
        await page.evaluate(TURNSTILE_OBSERVER)
    except Exception:
        pass

    for i in range(timeout_s):
        try:
            ok = await page.evaluate("() => !!window.__turnstileOk__")
            if ok:
                estado.log(f"Turnstile resolvido ({i}s).")
                return True
        except Exception:
            pass

        # Polling direto no campo como fallback
        try:
            token = await page.evaluate(
                "() => { const e = document.querySelector('input[name=\"cf-turnstile-response\"]'); return e ? e.value : ''; }"
            )
            if token and len(token) > 10:
                estado.log(f"Turnstile detectado via polling ({i}s).")
                return True
        except Exception:
            pass

        await asyncio.sleep(1)

    estado.log("Turnstile: timeout — continuando mesmo assim.")
    return False

async def checar_mensagem_pagina(page, numero: str = "") -> str | None:
    """
    Captura mensagens de erro/aviso do TJSP.
    Combina: observer acumulado + varredura forçada síncrona.
    """
    try:
        # Força uma varredura imediata antes de ler o resultado
        await page.evaluate("() => { try { _varrerMensagens(); } catch(e) {} }")
    except Exception:
        pass

    try:
        msg = await page.evaluate("() => window.__tjspMsg__ || null")
        if msg:
            await page.evaluate("() => { window.__tjspMsg__ = null; }")
            msg = str(msg).strip()
            estado.log(f"[POPUP] {numero}: {msg}")
            return msg

        # Varredura direta como último fallback
        msg2 = await page.evaluate("""() => {
            const SELS = [
                '#divInfraMensagem','#divMensagem','#divInfraBarraDica',
                '.infraMensagem','.infraBarraDica','.infraBarraAtencao',
                '.infraBarraErro',
            ];
            for (const s of SELS) {
                const el = document.querySelector(s);
                if (el && el.innerText.trim().length > 3)
                    return el.innerText.trim();
            }
            // Qualquer div fixo no topo com texto curto (típico de toast)
            let found = null;
            document.querySelectorAll('div').forEach(el => {
                if (found) return;
                const st  = window.getComputedStyle(el);
                const txt = el.innerText.trim();
                if (
                    (st.position === 'fixed' || st.position === 'absolute')
                    && parseInt(st.zIndex||'0') > 50
                    && el.offsetTop < 300
                    && txt.length > 3 && txt.length < 500
                ) found = txt;
            });
            return found;
        }""")
        if msg2:
            msg2 = str(msg2).strip()
            estado.log(f"[POPUP-fallback] {numero}: {msg2}")
            return msg2

    except Exception as e:
        estado.log(f"[POPUP-erro] checar_mensagem_pagina: {e}")

    return None

async def selecionar_option(page, selector: str, value: str):
    await page.evaluate(f"""() => {{
        const el = document.querySelector('{selector}');
        if (el) {{
            el.value = '{value}';
            el.dispatchEvent(new Event('change', {{ bubbles: true }}));
        }}
    }}""")

async def digitar_humano(campo, texto: str, pausas: dict):
    await campo.click()
    await asyncio.sleep(delay(0.2, 0.4))

    # Limpa o campo via JS (garante limpeza mesmo com texto residual)
    try:
        await campo.apply("(el) => { el.value = ''; el.dispatchEvent(new Event('input', {bubbles:true})); }")
    except Exception:
        pass

    # Fallback: Ctrl+A + Delete via teclado
    await campo.send_keys("\ue009a")   # Ctrl+A
    await asyncio.sleep(0.1)
    await campo.send_keys("\ue017")    # Delete
    await asyncio.sleep(delay(0.1, 0.3))

    for char in texto:
        await campo.send_keys(char)
        await asyncio.sleep(delay(*pausas["digitacao_char"]))
        if random.random() < 0.08:
            await asyncio.sleep(delay(*pausas["digitacao_pausa_extra"]))

async def pagina_de_detalhes(page) -> bool:
    """Verifica se já estamos na página de detalhes do processo."""
    try:
        # URL muda após clicar no processo
        url = await page.evaluate("() => window.location.href")
        if "acao=processo_selecionar" in url or "acao=acessar_processo" in url:
            return True

        # Presença de elementos exclusivos da página de detalhes
        existe = await page.evaluate("""() => {
            return !!(
                document.querySelector('#txtSituacao') ||
                document.querySelector('#fldPartes')   ||
                document.querySelector('#divInfraAreaProcesso')
            );
        }""")
        return existe
    except Exception:
        return False

async def raspar_detalhes(page) -> dict:
    """Raspa todos os dados da página de detalhes usando ACFCommon + fallback direto."""
    dados = {"situacao": "", "autor": "", "reu": "", "movimentos": []}

    try:
        # Usa ACFCommon.getElements do próprio TJSP se disponível
        raw = await page.evaluate("""async () => {
            const acf = window.ACFCommon?.default || window.ACFCommon;

            async function pegar(seletor) {
                if (acf) {
                    const els = await acf.getElements(seletor);
                    return els?.[0]?.innerText?.trim() || '';
                }
                // fallback direto
                const el = document.querySelector(seletor.replace(/^(id::|#)/, '#'));
                return el?.innerText?.trim() || '';
            }

            // Situação
            const situacao = await pegar('#txtSituacao');

            // Partes — linha 2 da tabela (índice 1)
            let autor = '', reu = '';
            const tabelaPartes = document.querySelector('#fldPartes table tbody');
            if (tabelaPartes) {
                const linhas = tabelaPartes.querySelectorAll('tr');
                if (linhas[1]) {
                    const tds = linhas[1].querySelectorAll('td');
                    autor = tds[0]?.innerText?.trim() || '';
                    reu   = tds[1]?.innerText?.trim() || '';
                }
            }

            // Movimentos — TODAS as linhas da tabela de movimentação
            const movimentos = [];
            const tabelaMov = document.querySelector('#divInfraAreaProcesso table tbody');
            if (tabelaMov) {
                const linhas = Array.from(tabelaMov.querySelectorAll('tr'));
                // pula linha 0 (cabeçalho)
                for (let i = 1; i < linhas.length; i++) {
                    const tds = linhas[i].querySelectorAll('td');
                    if (tds.length >= 3) {
                        const data      = tds[1]?.innerText?.trim() || '';
                        const descricao = tds[2]?.innerText?.trim() || '';
                        if (data || descricao)
                            movimentos.push({ data, descricao });
                    }
                }
            }

            return { situacao, autor, reu, movimentos };
        }""")

        if raw:
            dados.update(raw)

    except Exception as e:
        estado.log(f"Erro ao raspar detalhes: {e}")

    return dados

async def voltar_para_formulario(page, pausas: dict) -> bool:
    """
    Retorna ao formulário de busca após cada consulta.
    Tenta #btnVoltar primeiro; se não encontrar, verifica se já está no form.
    """
    # Verifica se já está no formulário (campo de número visível)
    try:
        campo = await page.select("#txtNumProcesso")
        if campo:
            estado.log("Formulário já está ativo.")
            return True
    except Exception:
        pass

    # Tenta clicar em Voltar
    try:
        btn = await page.select("#btnVoltar")
        if btn:
            await btn.mouse_click()
            await asyncio.sleep(delay(*pausas["apos_carregar_pagina"]))
            estado.log("Retornou ao formulário via #btnVoltar.")
            return True
    except Exception:
        pass

    estado.log("[Aviso] Não encontrou formulário nem botão Voltar.")
    return False


# ── Consulta principal ────────────────────────────────────────────────────────

async def tirar_print(page, numero: str, pasta: str) -> str:
    """Salva screenshot da página atual. Retorna o caminho do arquivo."""
    try:
        Path(pasta).mkdir(parents=True, exist_ok=True)
        nome = re.sub(r"[^\w\-]", "_", numero)
        ts   = datetime.now().strftime("%Y%m%d_%H%M%S")
        path = str(Path(pasta) / f"{nome}_{ts}.png")
        await page.save_screenshot(path)
        estado.log(f"[PRINT] Captura salva: {Path(path).name}")
        return path
    except Exception as e:
        estado.log(f"[PRINT-erro] {e}")
        return ""


async def consultar_processo(page, numero: str, pausas: dict, timeout_s: int,
                             pasta_capturas: str) -> dict:
    resultado = {
        "processo": numero, "status": "erro",
        "situacao": "", "autor": "", "reu": "",
        "movimentos": [], "mensagem": "",
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }

    debug_dirs = get_debug_dirs(numero)
    etapa_inicio = time.perf_counter()

    try:
        await init_debug_js(page)
        await salvar_html_momento(page, debug_dirs, "open_browser")
        await salvar_screenshot_momento(page, debug_dirs, "open_browser")

        await estado.aguarda_se_pausado()
        if estado.parar:
            resultado["status"] = "interrompido"
            return resultado

        # ── 1. Verifica se o formulário está presente ─────────────────────────
        # Não navega para URL_CONSULTA — a página já deve estar aberta
        # pelo clique no menu ou pelo #btnVoltar do processo anterior.
        campo = await page.select("#txtNumProcesso")
        if not campo:
            estado.log("[Aviso] Formulário não encontrado — aguardando 2s...")
            await asyncio.sleep(2)
            campo = await page.select("#txtNumProcesso")
            if not campo:
                raise RuntimeError("Formulário de consulta (#txtNumProcesso) não está disponível.")

        info_loaded = await _page_info(page)
        estado.log(f"[DEBUG] page_loaded | url={info_loaded.get('url','')} | titulo={info_loaded.get('title','')}")
        sel_info = await page.evaluate("""() => ({
            txtNumProcesso: !!document.querySelector('#txtNumProcesso'),
            sbmNovo: !!document.querySelector('#sbmNovo'),
            selInstancia: !!document.querySelector('#selInstancia')
        })""")
        estado.log(f"[DEBUG] seletores carregados: {sel_info}")
        await salvar_html_momento(page, debug_dirs, "page_loaded")
        await salvar_screenshot_momento(page, debug_dirs, "page_loaded")
        await detectar_elementos_dinamicos(page, debug_dirs, "page_loaded")

        dados_abrir = await drenar_dados_debug(page)
        salvar_network_por_request(dados_abrir.get("network", []), debug_dirs["network_open"], "abrir_pagina")
        salvar_console_logs(dados_abrir.get("consoleLogs", []), debug_dirs["console"], "abrir_pagina")

        # Injeta interceptores a cada consulta
        try:
            await page.evaluate(DIALOG_INTERCEPT)
        except Exception:
            pass

        # ── 2. Aguarda Turnstile (se aparecer) ───────────────────────────────
        await aguarda_turnstile(page, timeout_s)
        await asyncio.sleep(delay(*pausas["apos_turnstile"]))

        await estado.aguarda_se_pausado()
        if estado.parar:
            resultado["status"] = "interrompido"
            return resultado

        # ── 3. Seleciona instância ────────────────────────────────────────────
        await selecionar_option(page, "#selInstancia", "SP")
        await asyncio.sleep(delay(*pausas["apos_selecionar"]))

        # ── 4. Preenche número do processo ────────────────────────────────────
        await digitar_humano(campo, numero, pausas)
        await asyncio.sleep(delay(*pausas["apos_digitar"]))

        before_info = await _page_info(page)
        estado.log(f"[DEBUG] before_search | url={before_info.get('url','')} | titulo={before_info.get('title','')}")
        await salvar_html_momento(page, debug_dirs, "before_search")
        await salvar_screenshot_momento(page, debug_dirs, "before_search")
        await detectar_elementos_dinamicos(page, debug_dirs, "before_search")

        # ── 5. Clica em Consultar ─────────────────────────────────────────────
        botao = await page.select("#sbmNovo")
        if not botao:
            raise RuntimeError("Botão #sbmNovo não encontrado.")
        await botao.mouse_click()

        await salvar_html_momento(page, debug_dirs, "after_search")
        await salvar_screenshot_momento(page, debug_dirs, "after_search")
        await detectar_elementos_dinamicos(page, debug_dirs, "after_search")

        await asyncio.sleep(delay(*pausas["apos_clicar_consultar"]))

        # ── Fallback: se ainda estiver no formulário, popup pode estar bloqueando
        # Pressiona Enter para fechar qualquer dialog/overlay e re-submete
        campo_ainda = await page.select("#txtNumProcesso")
        if campo_ainda:
            estado.log("[Aviso] Formulário ainda visível após consultar — pressionando Enter...")
            await page.keyboard.send("Enter")
            await asyncio.sleep(delay(*pausas["apos_clicar_consultar"]))

        # ── Screenshot da resposta após consultar ─────────────────────────────
        await tirar_print(page, numero, pasta_capturas)

        dados_consultar = await drenar_dados_debug(page)
        salvar_network_por_request(dados_consultar.get("network", []), debug_dirs["network_consultar"], "consultar")
        salvar_console_logs(dados_consultar.get("consoleLogs", []), debug_dirs["console"], "consultar")

        # ── 6. Verifica popup de não localizado ──────────────────────────────
        msg = await checar_mensagem_pagina(page, numero)
        if msg and any(p in msg.lower() for p in ["não localizado", "nao localizado", "não encontrado", "nenhum"]):
            resultado["status"]   = "não localizado"
            resultado["mensagem"] = msg
            return resultado

        # ── 7. Clica no link do processo na lista ─────────────────────────────
        await estado.aguarda_se_pausado()

        link = await page.select("#frmProcessoLista > a")
        if not link:
            link = await page.select("a[href*='processo_selecionar']")

        if not link:
            msg2 = await checar_mensagem_pagina(page, numero)
            resultado["status"]   = "não localizado"
            resultado["mensagem"] = msg2 or "Link do processo não encontrado na lista."
            return resultado

        estado.log(f"Link do processo encontrado — clicando...")
        await link.mouse_click()
        await asyncio.sleep(delay(*pausas["apos_clicar_processo"]))

        # ── 8. Confirma página de detalhes ────────────────────────────────────
        na_pagina = await pagina_de_detalhes(page)
        if not na_pagina:
            await asyncio.sleep(2)
            na_pagina = await pagina_de_detalhes(page)

        if not na_pagina:
            resultado["status"]   = "erro"
            resultado["mensagem"] = "Página de detalhes não carregou."
            return resultado

        # ── 9. Raspa os dados ─────────────────────────────────────────────────
        detalhes = await raspar_detalhes(page)
        resultado.update({
            "status":     "localizado",
            "situacao":   detalhes["situacao"],
            "autor":      detalhes["autor"],
            "reu":        detalhes["reu"],
            "movimentos": detalhes["movimentos"],
            "mensagem":   f"{len(detalhes['movimentos'])} movimento(s) raspado(s).",
        })
        estado.log(
            f"OK: {numero} | {detalhes['situacao']} | "
            f"{len(detalhes['movimentos'])} movimentos"
        )

        await salvar_html_momento(page, debug_dirs, "final")
        await salvar_screenshot_momento(page, debug_dirs, "final")

    except Exception as e:
        resultado["status"]   = "erro"
        resultado["mensagem"] = str(e)
        estado.log(f"ERRO {numero}: {e}")

        await salvar_html_momento(page, debug_dirs, "final")
        await salvar_screenshot_momento(page, debug_dirs, "final")

    finally:
        await salvar_html_momento(page, debug_dirs, "final")
        await salvar_screenshot_momento(page, debug_dirs, "final")
        await detectar_elementos_dinamicos(page, debug_dirs, "final")
        dados_finais = await drenar_dados_debug(page)
        salvar_console_logs(dados_finais.get("consoleLogs", []), debug_dirs["console"], "final")

        fim_info = await _page_info(page)
        tempo_total = time.perf_counter() - etapa_inicio
        estado.log(
            f"[DEBUG] fim_consulta {numero} | tempo={tempo_total:.2f}s | "
            f"url={fim_info.get('url','')} | titulo={fim_info.get('title','')}"
        )
        # ── Sempre volta ao formulário para o próximo processo ────────────────
        await voltar_para_formulario(page, pausas)

    return resultado

async def fechar_banner_chrome(page):
    """
    Fecha o banner 'Agora estamos sincronizando seus dados...' do Chrome.
    Tenta clicar no botão 'Entendi'; se não achar, pressiona Enter/Escape.
    """
    await asyncio.sleep(1.5)  # aguarda o banner aparecer
    try:
        # Botão "Entendi" aparece em diferentes formas dependendo da versão do Chrome
        fechou = await page.evaluate("""() => {
            const textos = ['entendi', 'got it', 'ok', 'dismiss', 'fechar'];
            const btns = Array.from(document.querySelectorAll('button, [role="button"]'));
            for (const b of btns) {
                if (textos.some(t => b.innerText.toLowerCase().includes(t))) {
                    b.click();
                    return true;
                }
            }
            return false;
        }""")
        if fechou:
            estado.log("Banner do Chrome fechado via botão.")
            await asyncio.sleep(0.5)
            return
    except Exception:
        pass

    # Fallback: pressiona Enter e depois Escape para fechar qualquer overlay
    try:
        await page.keyboard.send("Return")
        await asyncio.sleep(0.3)
        await page.keyboard.send("Escape")
        estado.log("Banner do Chrome dispensado via teclado.")
    except Exception:
        pass


async def navegar_para_consulta(page, pausas: dict, timeout_s: int):
    """
    Acessa o portal e clica no menu de consulta.
    Executado UMA vez antes do loop de processos.
    """
    estado.log("Acessando portal TJSP...")
    await page.get(URL_PORTAL)
    await asyncio.sleep(delay(*pausas["apos_carregar_pagina"]))

    # ✅ Fecha banner de sincronização do Chrome antes de qualquer ação
    await fechar_banner_chrome(page)

    try:
        await page.evaluate(DIALOG_INTERCEPT)
    except Exception:
        pass

    # Aguarda Turnstile resolver na página inicial do portal
    await aguarda_turnstile(page, timeout_s)
    await asyncio.sleep(delay(*pausas["apos_turnstile"]))

    # Clica no item de menu que leva à consulta unificada
    estado.log("Procurando link do menu de consulta unificada...")
    menu = await page.select("#main-menu > li:nth-child(8) > a")
    if not menu:
        raise RuntimeError("Link #main-menu > li:nth-child(8) > a não encontrado na página.")
    await menu.mouse_click()
    estado.log("✅ Clique no menu de consulta unificada realizado com sucesso.")
    await asyncio.sleep(delay(*pausas["apos_carregar_pagina"]))
    estado.log("Navegação inicial concluída. Iniciando consultas...")


# ── Runner ────────────────────────────────────────────────────────────────────

async def main_async(processos: list[str], pausas: dict, timeout_s: int,
                     caminho_db: str, caminho_excel: str, pasta_capturas: str):
    conn           = inicializar_db(caminho_db)
    ja_feitos      = processos_ja_consultados(conn)
    pendentes      = [p for p in processos if p not in ja_feitos]
    estado.total      = len(processos)
    estado.concluidos = len(ja_feitos)

    estado.log(f"Total: {estado.total} | Já consultados: {estado.concluidos} | Pendentes: {len(pendentes)}")

    if not pendentes:
        estado.log("Todos os processos já foram consultados.")
        _finalizar(conn, caminho_db, caminho_excel, pasta_capturas)
        return

    browser = await uc.start(
        headless=False,
        browser_executable_path=CONFIG["chrome"],
        browser_args=[
            "--start-maximized",
            "--disable-notifications",
            "--disable-extensions",            # ✅ evita popups de plugins
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-popup-blocking",
            "--disable-infobars",
            f"--window-size={random.randint(1280,1400)},{random.randint(768,900)}",
        ],
    )

    try:
        page = await browser.get("about:blank")

        # ✅ Navegação inicial: portal → Turnstile → menu de consulta
        await navegar_para_consulta(page, pausas, timeout_s)

        for idx, processo in enumerate(pendentes, start=1):
            await estado.aguarda_se_pausado()
            if estado.parar:
                estado.log("Interrompido pelo usuário.")
                break

            estado.atual = processo
            estado.log(f"({estado.concluidos + 1}/{estado.total}) → {processo}")

            dados = await consultar_processo(page, processo, pausas, timeout_s, pasta_capturas)
            salvar_no_db(conn, dados)
            estado.concluidos += 1

            if estado.concluidos % 10 == 0:
                exportar_excel(conn, caminho_excel)
                estado.log(f"Backup parcial: {estado.concluidos}/{estado.total}")

            if not estado.parar and idx < len(pendentes):
                pausa = delay(*pausas["entre_processos"])
                estado.log(f"Aguardando {pausa:.1f}s...")
                await asyncio.sleep(pausa)

    finally:
        browser.stop()
        _finalizar(conn, caminho_db, caminho_excel, pasta_capturas)

def juntar_prints_em_pdf(pasta: str, caminho_pdf: str):
    """Junta todos os PNGs da pasta em um PDF e apaga as imagens."""
    if not PIL_OK:
        estado.log("[PDF] Pillow não instalado — instale com: pip install Pillow")
        return
    pasta_path = Path(pasta)
    imgs = sorted(pasta_path.glob("*.png"))
    if not imgs:
        estado.log("[PDF] Nenhuma imagem encontrada para gerar PDF.")
        return
    try:
        frames = []
        for img_path in imgs:
            img = Image.open(img_path).convert("RGB")
            frames.append(img)
        frames[0].save(
            caminho_pdf,
            save_all=True,
            append_images=frames[1:],
        )
        estado.log(f"[PDF] PDF gerado: {Path(caminho_pdf).name} ({len(frames)} página(s))")
        # Apaga as imagens após juntar
        for img_path in imgs:
            try:
                img_path.unlink()
            except Exception:
                pass
        estado.log(f"[PDF] {len(frames)} imagem(ns) removida(s).")
    except Exception as e:
        estado.log(f"[PDF-erro] {e}")


def _finalizar(conn, caminho_db, caminho_excel, pasta_capturas=""):
    exportar_excel(conn, caminho_excel)
    conn.close()
    try:
        Path(caminho_db).unlink()
        estado.log("Arquivo DB removido.")
    except Exception as e:
        estado.log(f"Não foi possível remover DB: {e}")

    # Junta prints em PDF
    if pasta_capturas and Path(pasta_capturas).exists():
        ts_pdf = datetime.now().strftime("%Y%m%d_%H%M%S")
        caminho_pdf = str(Path(pasta_capturas) / f"capturas_{ts_pdf}.pdf")
        juntar_prints_em_pdf(pasta_capturas, caminho_pdf)

    estado.log("✅ Concluído!")
    estado.atual    = "Finalizado"
    estado.finalizado = True

def rodar_em_thread(processos, pausas, timeout_s, db, excel, capturas):
    uc.loop().run_until_complete(
        main_async(processos, pausas, timeout_s, db, excel, capturas)
    )

# ── GUI ───────────────────────────────────────────────────────────────────────

class PainelControle:
    BG      = "#1e1e2e"
    BG2     = "#2a2a3e"
    FG      = "#cdd6f4"
    VERDE   = "#a6e3a1"
    AMARELO = "#f9e2af"
    VERMELHO= "#f38ba8"
    FONTE   = ("Consolas", 10)

    def __init__(self, root: tk.Tk, processos: list[str]):
        self.root     = root
        self._log_idx = 0

        root.title("TJSP — Controle de Raspagem")
        root.geometry("660x500")
        root.resizable(False, False)
        root.configure(bg=self.BG)

        # Título
        tk.Label(root, text="⚖  TJSP Extrator de Processos",
                 bg=self.BG, fg=self.FG,
                 font=("Consolas", 13, "bold")).pack(pady=(14, 4))

        # Processo atual
        f = tk.Frame(root, bg=self.BG2, pady=8)
        f.pack(fill="x", padx=20, pady=4)
        tk.Label(f, text="Processo atual:", bg=self.BG2, fg=self.FG,
                 font=self.FONTE).pack(side="left", padx=10)
        self.lbl_atual = tk.Label(f, text="—", bg=self.BG2,
                                  fg=self.AMARELO, font=("Consolas", 10, "bold"))
        self.lbl_atual.pack(side="left")

        # Progresso
        fp = tk.Frame(root, bg=self.BG)
        fp.pack(fill="x", padx=20, pady=4)
        self.lbl_prog = tk.Label(fp, text="0 / 0", bg=self.BG,
                                 fg=self.FG, font=self.FONTE)
        self.lbl_prog.pack(side="right")
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("g.Horizontal.TProgressbar",
                        troughcolor=self.BG2, background=self.VERDE,
                        lightcolor=self.VERDE, darkcolor=self.VERDE)
        self.progress = ttk.Progressbar(fp, style="g.Horizontal.TProgressbar",
                                        length=480, mode="determinate")
        self.progress.pack(side="left")

        # Log
        self.log_area = scrolledtext.ScrolledText(
            root, height=17, bg=self.BG2, fg=self.FG,
            font=("Consolas", 9), state="disabled",
            insertbackground=self.FG, relief="flat",
        )
        self.log_area.pack(fill="both", padx=20, pady=6, expand=True)

        # Botões
        fb = tk.Frame(root, bg=self.BG)
        fb.pack(pady=10)
        self.btn_pausa = tk.Button(
            fb, text="⏸  Pausar", width=14,
            bg=self.AMARELO, fg="#1e1e2e",
            font=("Consolas", 10, "bold"),
            relief="flat", cursor="hand2",
            command=self.toggle_pausa,
        )
        self.btn_pausa.pack(side="left", padx=8)
        self.btn_parar = tk.Button(
            fb, text="⏹  Parar", width=14,
            bg=self.VERMELHO, fg="#1e1e2e",
            font=("Consolas", 10, "bold"),
            relief="flat", cursor="hand2",
            command=self.parar,
        )
        self.btn_parar.pack(side="left", padx=8)

        # Inicia thread
        self._thread = threading.Thread(
            target=rodar_em_thread,
            args=(processos, CONFIG["pausas"], CONFIG["timeout_s"],
                  CONFIG["db"], CONFIG["saida"],
                  CONFIG.get("capturas", r"C:\Users\henri\Desktop\capturas_eproc")),
            daemon=True,
        )
        self._thread.start()
        self._atualizar()

    def toggle_pausa(self):
        if estado.pausado:
            estado.continuar()
            self.btn_pausa.config(text="⏸  Pausar")
        else:
            estado.pausar()
            self.btn_pausa.config(text="▶  Continuar")

    def parar(self):
        estado.parar_tudo()
        self.btn_parar.config(state="disabled", text="⏳ Parando...")
        self.btn_pausa.config(state="disabled")
        self._aguardando_parada = True

    def _atualizar(self):
        self.lbl_atual.config(text=estado.atual or "—")
        total = max(estado.total, 1)
        self.progress["maximum"] = total
        self.progress["value"]   = estado.concluidos
        self.lbl_prog.config(text=f"{estado.concluidos} / {total}")

        novos = estado.get_logs_novos(self._log_idx)
        if novos:
            self.log_area.config(state="normal")
            for l in novos:
                self.log_area.insert("end", l + "\n")
            self.log_area.see("end")
            self.log_area.config(state="disabled")
            self._log_idx += len(novos)

        # Thread terminou
        if not self._thread.is_alive() and not getattr(self, "_finalizou_notificado", False):
            self._finalizou_notificado = True
            self.btn_pausa.config(state="disabled")

            foi_parado = estado.parar
            concluidos = estado.concluidos
            total_real = estado.total

            # Atualiza botão Parar com status final
            if foi_parado:
                self.btn_parar.config(
                    state="normal",
                    text="⏹ Parado",
                    bg="#888888",
                    cursor="arrow",
                    command=lambda: None,
                )
            else:
                self.btn_parar.config(
                    state="normal",
                    text="✅ Concluído",
                    bg=self.VERDE,
                    fg="#1e1e2e",
                    cursor="arrow",
                    command=lambda: None,
                )

            # Mini popup de aviso
            if foi_parado:
                msg = (
                    f"Raspagem interrompida manualmente.\n\n"
                    f"✅ Concluídos: {concluidos} de {total_real}\n"
                    f"⏭ Pendentes:  {total_real - concluidos}\n\n"
                    f"Os resultados coletados foram salvos\n"
                    f"e os prints exportados para PDF."
                )
                messagebox.showwarning("Raspagem Interrompida", msg, parent=self.root)
            else:
                msg = (
                    f"Raspagem concluída com sucesso!\n\n"
                    f"✅ Total processado: {concluidos} processo(s)\n\n"
                    f"Resultados salvos em:\n{CONFIG['saida']}"
                )
                messagebox.showinfo("Raspagem Concluída", msg, parent=self.root)

        self.root.after(500, self._atualizar)

# ── Leitura Excel entrada ─────────────────────────────────────────────────────

def processos_do_excel(caminho, aba, coluna, linha_inicio) -> list[str]:
    wb    = load_workbook(filename=caminho, read_only=True, data_only=True)
    ws    = wb[aba] if aba else wb.active
    col   = column_index_from_string(coluna)
    vals  = []
    for row in ws.iter_rows(min_row=linha_inicio, min_col=col, max_col=col, values_only=True):
        if row[0]:
            txt   = str(row[0]).strip()
            match = PROCESSO_REGEX.search(txt)
            vals.append(match.group(0) if match else txt)
    wb.close()
    return vals

# ── Entry point ───────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import traceback
    try:
        procs = processos_do_excel(
            CONFIG["excel"]["arquivo"], CONFIG["excel"]["aba"],
            CONFIG["excel"]["coluna"],  CONFIG["excel"]["linha_inicio"],
        )
        if not procs:
            print("[Aviso] Nenhum processo encontrado.")
        else:
            print(f"[INFO] {len(procs)} processo(s). Abrindo painel...")
            root = tk.Tk()
            PainelControle(root, procs)
            root.mainloop()
    except Exception:
        traceback.print_exc()
