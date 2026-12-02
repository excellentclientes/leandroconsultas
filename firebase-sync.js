import { initializeApp } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js";
import { getFirestore, doc, setDoc, getDoc, getDocs, collection, writeBatch } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";

const firebaseConfig = {
  apiKey: "AIzaSyDBvaH9horH7suq2X5gw-oteW1l7cBoIh0",
  authDomain: "consultadata.firebaseapp.com",
  projectId: "consultadata",
  storageBucket: "consultadata.firebasestorage.app",
  messagingSenderId: "39056656782",
  appId: "1:39056656782:web:04f2a3bd02134c8905bcdf"
};

const app = initializeApp(firebaseConfig);
const db = getFirestore(app);

let statusCb = () => {};
const clean = o => JSON.parse(JSON.stringify(o));
const ok = () => statusCb("ok", "Nuvem: sincronizado");
const fail = e => { console.error("Firebase:", e); statusCb("err", "Nuvem: erro (veja as regras do Firestore)"); };

export const cloud = {
  onStatus(fn) { statusCb = fn; },

  // Carrega histórico de consultas e estado (contador + objetivo)
  async load() {
    try {
      statusCb("wait", "Nuvem: conectando…");
      const snap = await getDocs(collection(db, "consultas"));
      const results = snap.docs.map(d => d.data());
      const st = await getDoc(doc(db, "estado", "principal"));
      ok();
      return { results, state: st.exists() ? st.data() : null };
    } catch (e) { fail(e); return null; }
  },

  // Salva uma consulta (id = documento consultado)
  async saveResult(entry) {
    try { await setDoc(doc(db, "consultas", entry.doc), clean(entry)); ok(); }
    catch (e) { fail(e); }
  },

  // Salva contador de consultas, limite e objetivo
  async saveState(state) {
    try { await setDoc(doc(db, "estado", "principal"), clean(state), { merge: true }); ok(); }
    catch (e) { fail(e); }
  },

  // Apaga todo o histórico de consultas na nuvem
  async clear() {
    try {
      const snap = await getDocs(collection(db, "consultas"));
      let batch = writeBatch(db), n = 0;
      for (const d of snap.docs) {
        batch.delete(d.ref);
        if (++n % 400 === 0) { await batch.commit(); batch = writeBatch(db); }
      }
      await batch.commit(); ok();
    } catch (e) { fail(e); }
  }
};
