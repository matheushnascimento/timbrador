// Cabeçalho de configuração do texto: carrega .md na página (jsdom) e confere formulário, corpo e avisos.
// Uso: node testes/pagina_cabecalho.js MARCA.json POP_OFICIAL.docx
const fs = require("fs"), path = require("path"), assert = require("assert");
const { JSDOM, VirtualConsole } = require("jsdom");
const vc = new VirtualConsole(); vc.on("jsdomError", e => { console.error("erro na página:", e.message); process.exitCode = 1; });
const dom = new JSDOM(fs.readFileSync(path.join(__dirname, "..", "pagina", "timbrador.html"), "utf8"), {
  runScripts: "dangerously", url: "https://timbrador.local/", virtualConsole: vc,
  beforeParse(w) { Object.assign(w, { Blob, File, TextEncoder, TextDecoder, DecompressionStream, CompressionStream, Response });
    w.localStorage.setItem("timbrador.marca", fs.readFileSync(process.argv[2], "utf8")); } });
const w = dom.window, $ = id => w.document.getElementById(id), espera = ms => new Promise(r => setTimeout(r, ms));
// a página mostra "Lendo o arquivo…" até terminar
const lido = async () => { for (let i = 0; i < 500; i++) { await espera(10); if (!$("msg").textContent.startsWith("Lendo")) return $("msg").textContent; } throw new Error("a leitura não terminou"); };
const abrir = async (texto, nome = "teste.md") => {
  Object.defineProperty($("arquivo"), "files", { value: [new File([texto], nome)], configurable: true });
  $("arquivo").dispatchEvent(new w.Event("change")); return lido();
};
const corpo = "\n# Assunto do teste\n\n## Objetivo\n\nTexto.\n\n## Escopo\n\nTexto.\n";
const v = id => $(id).value;
let n = 0; const caso = async (nome, fn) => { try { await fn(); n++; } catch (e) { console.error(`${nome}: ${e.message}`); process.exitCode = 1; } };
(async () => {
  await espera(50);
  const area0 = v("area"), tipo0 = v("tipo");
  await caso("todos os campos", async () => {
    const m = await abrir("\uFEFF---\r\nempresa: pf\r\nTipo: Plano\r\nárea: ti\r\nprojeto: \"Novo Site\"\r\nestado: Em aprovação\r\nclassificação: publico\r\nelaborado_por: Fulano: de Tal\r\ndata_emissao: 05/01/2027\r\n---\r\n" + corpo);
    assert.deepStrictEqual(["empresa", "tipo", "area", "projeto", "estado", "classificacao", "elaborado_por", "data_emissao", "titulo"].map(v),
      ["PF", "PLN", "TI", "Novo Site", "EM_APROVACAO", "Público", "Fulano: de Tal", "2027-01-05", "Assunto do teste"]);
    assert(/Preenchido pelo cabeçalho/.test(m) && !/Cabeçalho:/.test(m), m);
  });
  await caso("arquivo seguinte não herda o cabeçalho", async () => {
    await abrir(corpo);
    assert.deepStrictEqual([v("projeto"), v("estado"), v("area"), v("tipo")], ["", "MINUTA", area0, tipo0]);
    assert.strictEqual($("msg").textContent, "");
  });
  await caso("o que a pessoa mudou fica", async () => {
    await abrir("---\nprojeto: A\n---\n" + corpo); $("projeto").value = "Meu"; await abrir(corpo);
    assert.strictEqual(v("projeto"), "Meu"); $("projeto").value = "";
  });
  await caso("oficial e obsoleto recusados", async () => {
    for (const e of ["OFICIAL", "Obsoleto"]) { const m = await abrir(`---\nestado: ${e}\n---\n` + corpo); assert.strictEqual(v("estado"), "MINUTA"); assert(/não entra pelo arquivo/.test(m), m); }
  });
  await caso("valores inválidos", async () => {
    const data = v("data_emissao"), m = await abrir("---\ntipo: XYZ\ndata_emissao: 31/02/2027\nnumero: 7\nprojeto: [definir]\n---\n" + corpo);
    assert.deepStrictEqual([v("tipo"), v("data_emissao"), v("projeto"), v("titulo")], [tipo0, data, "", "Assunto do teste"]);
    assert(/Tipo "XYZ" não está/.test(m) && /não é uma data válida/.test(m) && /ignorei "numero: 7"/.test(m), m);
  });
  await caso("sem cabeçalho, --- é texto", async () => {
    const ler = w.eval("lerCabecalho");
    for (const t of ["---\nTexto qualquer\n---\nMais", "# T\n\n---\ntipo: CI\n---\n", "Tipo: CI\n\nTexto"]) assert.strictEqual(ler(t).corpo, t);
    const a = ler("---\ntipo: CI\n\nTexto"); assert(a.avisos.length === 1 && !Object.keys(a.campos).length);
  });
  await caso("só o cabeçalho, sem texto", async () => {
    const m = await abrir("---\nprojeto: Vazio\n---\n"); assert(/Não encontrei texto/.test(m), m); assert.strictEqual(v("projeto"), "");
  });
  await caso("texto colado", async () => {
    $("texto-colado").value = "---\narea: TI\n---\n" + corpo; $("usar-texto").click(); await lido();
    assert.deepStrictEqual([v("area"), v("titulo")], ["TI", "Assunto do teste"]);
  });
  await caso("atualização mantém a identificação da ficha", async () => {
    await abrir(fs.readFileSync(process.argv[3]), "vigente.docx");
    const ficha = ["empresa", "tipo", "area", "projeto"].map(v);
    const m = await abrir("---\ntipo: CI\narea: TI\nprojeto: Outro\nestado: EM_APROVACAO\n---\n" + corpo);
    assert.deepStrictEqual(["empresa", "tipo", "area", "projeto"].map(v), ficha);
    assert.strictEqual(ficha[1], "POP"); assert.strictEqual(v("estado"), "EM_APROVACAO"); assert.strictEqual(v("versao"), "2.0-r1");
    assert((m.match(/não foi usado/g) || []).length === 3, m);
  });
  console.log(`${n} casos`); process.exit(process.exitCode || 0);
})();
