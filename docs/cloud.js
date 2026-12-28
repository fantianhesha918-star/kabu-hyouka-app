/* Googleログイン + Firestore。画面側(index.html)は window.KabuCloud だけを使う。
   保存の形: records/{コード_評価日} = {j: 記録のJSON文字列} / meta/overrides, meta/targets = {j: JSON文字列} */
const V = "https://www.gstatic.com/firebasejs/10.14.1/";

async function init() {
  const [A, U, F] = await Promise.all([
    import(V + "firebase-app.js"), import(V + "firebase-auth.js"), import(V + "firebase-firestore.js")
  ]);
  const app = A.initializeApp(window.KABU_FIREBASE);
  const auth = U.getAuth(app);
  const fs = F.initializeFirestore(app, { localCache: F.persistentLocalCache({ tabManager: F.persistentMultipleTabManager() }) });
  let unsubs = [];

  window.KabuCloud = {
    onUser(cb) { U.onAuthStateChanged(auth, cb); },
    async login() {
      const p = new U.GoogleAuthProvider(); p.setCustomParameters({ prompt: "select_account" });
      try { await U.signInWithPopup(auth, p); }
      catch (e) {
        if (e.code === "auth/popup-closed-by-user" || e.code === "auth/cancelled-popup-request") return;
        await U.signInWithRedirect(auth, p);
      }
    },
    logout() { return U.signOut(auth); },
    /* h.records(Map<id,json>, fromCache) / h.meta(name, json|null, fromCache) / h.error(e) */
    watch(h) {
      this.stop();
      unsubs.push(F.onSnapshot(F.collection(fs, "records"), { includeMetadataChanges: true }, (s) => {
        const m = new Map(); s.forEach((d) => m.set(d.id, d.data().j));
        h.records(m, s.metadata.fromCache);
      }, h.error));
      ["overrides", "targets"].forEach((n) => {
        unsubs.push(F.onSnapshot(F.doc(fs, "meta", n), { includeMetadataChanges: true }, (d) => {
          h.meta(n, d.exists() ? d.data().j : null, d.metadata.fromCache);
        }, h.error));
      });
    },
    stop() { unsubs.forEach((u) => u()); unsubs = []; },
    // 書き込みは待たない(圏外では端末に保存され、つながったときに送られる)
    put(id, json) { return F.setDoc(F.doc(fs, "records", id), { j: json }); },
    del(id) { return F.deleteDoc(F.doc(fs, "records", id)); },
    putMeta(name, json) { return F.setDoc(F.doc(fs, "meta", name), { j: json }); }
  };
  window.dispatchEvent(new Event("kabucloud-ready"));
}

init().catch((e) => window.dispatchEvent(new CustomEvent("kabucloud-failed", { detail: String((e && e.message) || e) })));
