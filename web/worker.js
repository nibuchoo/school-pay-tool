// 在背景執行 pay.py。只會讀取本站的程式檔，不會送出任何資料。
import { loadPyodide } from "./vendor/pyodide.mjs";
const v = new URL(self.location.href).search;
const get = async p => { const r = await fetch(new URL(p, self.location.href)); if (!r.ok) throw new Error(`${p} ${r.status}`); return r.arrayBuffer(); };
const ready = (async () => {
  const [py, et, ox, pay, api, rules] = await Promise.all([
    loadPyodide({ indexURL: new URL("./vendor/", self.location.href).href }),
    get("./vendor/et_xmlfile-2.0.0-py3-none-any.whl"), get("./vendor/openpyxl-3.1.5-py2.py3-none-any.whl"),
    get("../pay.py" + v), get("./web_api.py" + v), get("../rules.toml" + v)]);
  py.unpackArchive(et, "wheel"); py.unpackArchive(ox, "wheel");
  for (const [n, b] of [["pay.py", pay], ["web_api.py", api], ["rules.toml", rules]]) py.FS.writeFile(n, new Uint8Array(b));
  py.runPython("import sys, os; sys.path.insert(0, os.getcwd()); import web_api");
  return py.pyimport("web_api");
})();
ready.then(() => postMessage({ ready: true }), e => postMessage({ failed: String(e) }));
onmessage = async ({ data: { id, name, args, blob } }) => {
  try {
    const api = await ready, out = api.call(name, JSON.stringify(args), blob);
    const [json, f] = [out.get(0), out.get(1)];
    let file = null; if (f) { file = f.toJs(); f.destroy?.(); } out.destroy();
    postMessage({ id, ...JSON.parse(json), file });
  } catch (e) { postMessage({ id, error: "程式發生沒預期的問題，請重新整理再試一次。\n" + String(e).split("\n").slice(-3).join("\n") }); }
};
