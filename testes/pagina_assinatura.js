// Lista antes das assinaturas no formato automático: documento timbrado relido traz os itens como texto simples, e
// texto tem o método nativo "sub". A medida tem de sair, e igual à do mesmo item em objeto.
// Uso: node testes/pagina_assinatura.js MARCA.json
const fs = require("fs"), path = require("path"), assert = require("assert");
const { JSDOM } = require("jsdom");
const dom = new JSDOM(fs.readFileSync(path.join(__dirname, "..", "pagina", "timbrador.html"), "utf8"), {
  runScripts: "dangerously", url: "https://timbrador.local/",
  beforeParse(w) {
    Object.assign(w, { Blob, File, TextEncoder, TextDecoder, DecompressionStream, CompressionStream, Response });
    w.HTMLCanvasElement.prototype.getContext = () => ({ measureText: t => ({ width: t.length * 7 }) });   // jsdom não mede texto
    w.localStorage.setItem("timbrador.marca", fs.readFileSync(process.argv[2], "utf8"));
  } });
const w = dom.window, itens = ["um", "dois"];
for (const t of ["marcadores", "numerada", "alineas", "checklist"]) {
  const texto = w.medidas({ t, itens }, 453.5), objeto = w.medidas({ t, itens: itens.map(texto => ({ texto })) }, 453.5);
  assert.strictEqual(texto.c, objeto.c, t);
  assert.ok(w.medidas({ t, itens: ["um", { texto: "dois", sub: ["a"] }] }, 453.5).c > texto.c, `${t}: subitem conta`);
}
assert.strictEqual(w.assinaturasSozinhas({ variante: "longo" }, [{ t: "marcadores", itens }, { t: "assinaturas", itens: [{ nome: "Fulano" }] }]), false);
console.log("9 casos");
process.exit(0);
