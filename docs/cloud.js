/* Googleログイン + Firestore。画面側(index.html)は window.KabuCloud だけを使う。
   保存の形: records/{コード_評価日} = {j: 記録のJSON文字列} / meta/targets = {j: JSON文字列}
   meta/overrides = {m: {銘柄コード: 指定}}(旧形式の j も読む)
   history/{自動ID} = {at, dev, op, id, j: 変更後, prev: 変更前}(追加のみ。消さない) */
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
          let j = null;
          if (d.exists()) {
            j = d.data().j || null;
            if (n === "overrides") {   // 旧形式(j: 全体)に、銘柄ごとの指定(m)を重ねる。"" は指定なし
              const o = Object.assign(JSON.parse(j || "{}"), d.data().m || {});
              Object.keys(o).forEach((k) => { if (!o[k]) delete o[k]; });
              j = JSON.stringify(o);
            }
          }
          h.meta(n, j, d.metadata.fromCache);
        }, h.error));
      });
    },
    stop() { unsubs.forEach((u) => u()); unsubs = []; },
    // 書き込みは待たない(圏外では端末に保存され、つながったときに送られる)
    // json が null なら削除。記録の書き込みと変更履歴(history)の追加は、まとめて成功・失敗する
    write(id, json, hist) {
      const b = F.writeBatch(fs);
      if (json === null) b.delete(F.doc(fs, "records", id)); else b.set(F.doc(fs, "records", id), { j: json });
      b.set(F.doc(F.collection(fs, "history")), hist);
      return b.commit();
    },
    history() { return F.getDocsFromServer(F.collection(fs, "history")).then((s) => s.docs.map((d) => d.data())); },
    putOverride(code, value) { return F.setDoc(F.doc(fs, "meta", "overrides"), { m: { [code]: value } }, { merge: true }); },
    putMeta(name, json) { return F.setDoc(F.doc(fs, "meta", name), { j: json }); }
  };
  window.dispatchEvent(new Event("kabucloud-ready"));
}

init().catch((e) => window.dispatchEvent(new CustomEvent("kabucloud-failed", { detail: String((e && e.message) || e) })));
