/* Puente: ofrece a la página las mismas funciones que tenía dentro de Claude
   (window.claude.use: "db", "user" y "downloads"), pero con Firebase.
   El código del calendario (index.html y excel.js) no cambia. */
(() => {
  const listo = window.RKS_FIREBASE && window.RKS_FIREBASE.projectId !== "PENDIENTE";
  if (listo) firebase.initializeApp(window.RKS_FIREBASE);
  const auth = listo ? firebase.auth() : null, fs = listo ? firebase.firestore() : null;
  if (auth) auth.languageCode = "es";

  /* ---------- errores: mismos códigos que espera la página ---------- */
  const traducir = e => {
    const c = String((e && e.code) || "").replace(/^firestore\//, "");
    const code = c === "permission-denied" ? "invalid_argument" : (c === "unavailable" || c === "deadline-exceeded") ? "unavailable" : c || "unknown";
    return Object.assign(new Error((e && e.message) || code), {code});
  };

  /* ---------- datos ---------- */
  // Se escribe con transacción: o llega al servidor o falla. Así nunca pone «guardado» sin estarlo
  // ni queda un cambio en espera que se aplique más tarde por su cuenta.
  let pendientes = 0;
  async function escribir(hacer) {
    pendientes++;
    try {
      if (navigator.onLine === false) throw {code: "unavailable", message: "Sin conexión"};
      await fs.runTransaction(async tx => { hacer(tx); });
    } catch (e) { throw traducir(e); }
    finally { pendientes--; }
  }
  window.addEventListener("beforeunload", e => { if (pendientes) { e.preventDefault(); e.returnValue = ""; } });

  const documento = ref => ({
    id: ref.id,
    set: v => { const copia = JSON.parse(JSON.stringify(v)); return escribir(tx => tx.set(ref, copia)); },
    delete: () => escribir(tx => tx.delete(ref)),
    onSnapshot: (ok, ko) => ref.onSnapshot(s => { if (!s.exists && s.metadata.fromCache) return; ok(s); }, e => ko && ko(traducir(e)))
  });
  const db = {
    doc: ruta => documento(fs.doc(ruta)),
    collection: ruta => {
      const col = fs.collection(ruta);
      return {
        doc: id => documento(id === undefined ? col.doc() : col.doc(id)),
        // Una lista vacía sin haber hablado con el servidor no es «no hay tiendas»: se espera a la buena.
        onSnapshot: (ok, ko) => col.onSnapshot(s => { if (s.empty && s.metadata.fromCache) return; ok(s); }, e => ko && ko(traducir(e)))
      };
    }
  };

  /* ---------- permisos ---------- */
  // permisos/edicion solo la pueden leer las editoras: si las reglas la niegan, es de solo lectura.
  let puede;
  const puedeEditar = () => puede ||= fs.doc("permisos/edicion").get({source: "server"})
    .then(() => true, e => { if (traducir(e).code === "invalid_argument") return false; puede = null; return null; });
  const user = {
    id: async () => auth.currentUser.uid,
    canEdit: async () => (await puedeEditar()) === true,
    can: async nombre => nombre === "data.write" ? puedeEditar() : null
  };

  /* ---------- descargas ---------- */
  const downloads = {
    save: async ({filename, data}) => {
      const url = URL.createObjectURL(data instanceof Blob ? data : new Blob([data]));
      const a = document.createElement("a"); a.href = url; a.download = filename;
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 60000);
    }
  };

  /* ---------- entrada ---------- */
  const ERR = {
    "auth/invalid-credential": "El correo o la contraseña no son correctos.",
    "auth/wrong-password": "El correo o la contraseña no son correctos.",
    "auth/user-not-found": "El correo o la contraseña no son correctos.",
    "auth/invalid-email": "Escribe un correo válido.",
    "auth/missing-password": "Escribe la contraseña.",
    "auth/missing-email": "Escribe tu correo.",
    "auth/user-disabled": "Este usuario está desactivado.",
    "auth/too-many-requests": "Demasiados intentos. Espera unos minutos.",
    "auth/network-request-failed": "No hay conexión con el servidor. Inténtalo de nuevo."
  };
  let caja;
  function mostrarEntrada() {
    if (caja) return;
    caja = document.createElement("div");
    // Va aparte (shadow DOM) para no tocar los estilos del calendario.
    const r = caja.attachShadow({mode: "open"});
    r.innerHTML = `<style>
      :host{position:fixed;inset:0;z-index:100;display:grid;place-items:center;padding:16px;background:var(--bg);color:var(--ink);font:14px/1.45 var(--f-body)}
      form{width:min(360px,100%);box-sizing:border-box;display:flex;flex-direction:column;gap:12px;padding:24px;background:var(--surface);border:1px solid var(--line);border-radius:var(--r)}
      h1{margin:0;font:800 22px var(--f-display);font-stretch:118%} label{display:flex;flex-direction:column;gap:4px;font-size:12px;color:var(--muted)}
      input{font:inherit;font-size:16px;padding:8px 10px;color:var(--ink);background:var(--bg);border:1px solid var(--line);border-radius:6px}
      button{font:inherit;font-weight:600;cursor:pointer;padding:8px 12px;border-radius:999px;border:1px solid var(--ink);background:var(--ink);color:var(--surface)}
      button.l{border:0;background:none;color:var(--muted);font-size:13px;text-decoration:underline} button:disabled{opacity:.5}
      :focus-visible{outline:2px solid var(--focus);outline-offset:2px} p{margin:0;font-size:13px;min-height:1.4em;color:var(--bad)} p.ok{color:var(--ok)}
    </style><form novalidate><h1>Calendario RKS</h1>
      <label>Correo<input type="email" name="email" autocomplete="username" required></label>
      <label>Contraseña<input type="password" name="password" autocomplete="current-password" required></label>
      <button type="submit">Entrar</button><button type="button" class="l">Primera vez o contraseña olvidada</button><p role="alert"></p></form>`;
    const f = r.querySelector("form"), p = r.querySelector("p"), bs = r.querySelectorAll("button");
    const di = (t, ok) => { p.textContent = t; p.className = ok ? "ok" : ""; };
    const correo = () => f.elements.email.value.trim();
    const hacer = async fn => { bs.forEach(b => b.disabled = true); di(""); try { await fn(); } catch (e) { di(ERR[e.code] || "No se ha podido completar. Inténtalo de nuevo."); } bs.forEach(b => b.disabled = false); };
    f.addEventListener("submit", e => { e.preventDefault(); hacer(() => auth.signInWithEmailAndPassword(correo(), f.elements.password.value)); });
    bs[1].addEventListener("click", () => hacer(async () => { await auth.sendPasswordResetEmail(correo()); di("Si el correo está dado de alta, recibirás un enlace para poner la contraseña.", true); }));
    document.body.appendChild(caja);
    f.elements.email.focus();
  }
  function pieSesion(u) {
    const d = document.createElement("div"); d.className = "wrap status"; d.id = "sesion";
    d.append(u.email + " · ");
    const b = document.createElement("button"); b.textContent = "Salir";
    b.style.cssText = "border:0;background:none;padding:0;text-decoration:underline;color:inherit;font:inherit";
    b.addEventListener("click", async e => { e.stopPropagation(); await auth.signOut(); });
    d.append(b); document.body.appendChild(d);
  }
  const conPagina = fn => document.readyState === "loading" ? document.addEventListener("DOMContentLoaded", fn, {once: true}) : fn();
  let dentro = false;
  const sesion = new Promise(ok => {
    if (!listo) return ok(null);
    auth.onAuthStateChanged(u => {
      if (u && !dentro) { dentro = true; ok(u); conPagina(() => { caja && caja.remove(); caja = null; pieSesion(u); }); }
      else if (!u && dentro) location.reload();
      else if (!u) conPagina(mostrarEntrada);
    });
  });
  const todo = {db, user, downloads};
  window.claude = Object.freeze({use: async nombre => (await sesion) ? (todo[nombre] || null) : null});
})();
