// Formatador ABNT (corpo do texto): gera um .docx no navegador com a biblioteca "docx".
// A biblioteca fica na pasta (docx.js), então funciona sem internet.

const CM = 567; // 1 cm em twips
const MARGENS = { top: 3 * CM, left: 3 * CM, bottom: 2 * CM, right: 2 * CM };
const RECUO_PRIMEIRA_LINHA = Math.round(1.25 * CM);
const ENTRELINHAS_15 = 360;
const SIZE = 24; // 12 pt

const $ = (id) => document.getElementById(id);

// Cada linha do texto colado vira um parágrafo; limpa espaços extras e linhas vazias.
function paragrafos(texto) {
  return texto
    .replace(/\r/g, "")
    .split("\n")
    .map((l) => l.replace(/[ \t\u00A0]+/g, " ").trim())
    .filter(Boolean);
}

function construir(texto, fonte) {
  const { Document, Paragraph, TextRun, AlignmentType, Header, PageNumber } = window.docx;

  const filhos = paragrafos(texto).map(
    (t) =>
      new Paragraph({
        alignment: AlignmentType.JUSTIFIED,
        indent: { firstLine: RECUO_PRIMEIRA_LINHA },
        spacing: { line: ENTRELINHAS_15, before: 0, after: 0 },
        children: [new TextRun({ text: t, font: fonte, size: SIZE })],
      })
  );

  return new Document({
    title: "Texto formatado ABNT",
    styles: { default: { document: { run: { font: fonte, size: SIZE } } } },
    sections: [
      {
        properties: {
          page: {
            size: { width: 11906, height: 16838 }, // A4
            margin: { ...MARGENS, header: 1134 },
          },
        },
        headers: {
          default: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ children: [PageNumber.CURRENT], font: fonte, size: SIZE })],
              }),
            ],
          }),
        },
        children: filhos,
      },
    ],
  });
}

$("formatar").addEventListener("click", async () => {
  const texto = $("texto").value;
  if (!window.docx) {
    $("status").textContent = "A biblioteca docx.js não carregou. Confira se o arquivo docx.js está na mesma pasta do index.html.";
    return;
  }
  if (!texto.trim()) {
    $("status").textContent = "Cole um texto primeiro.";
    return;
  }
  try {
    $("status").textContent = "Gerando...";
    const doc = construir(texto, $("fonte").value);
    const blob = await window.docx.Packer.toBlob(doc);
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = "texto-abnt.docx";
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
    $("status").textContent = "Pronto! Arquivo baixado.";
  } catch (e) {
    console.error(e);
    $("status").textContent = "Erro ao gerar o arquivo: " + e.message;
  }
});

// ---------- Visualizar e copiar (sem baixar) ----------
function escapar(t) {
  return t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

// HTML com estilos inline, para o Word / Google Docs manterem a formatação ao colar
function htmlFormatado(texto, fonte) {
  const estilo = `margin:0;text-align:justify;text-indent:1.25cm;line-height:150%;font-family:'${fonte}';font-size:12pt`;
  return paragrafos(texto).map((t) => `<p style="${estilo}">${escapar(t)}</p>`).join("");
}

function visualizar() {
  const texto = $("texto").value;
  if (!texto.trim()) { $("status").textContent = "Cole um texto primeiro."; return false; }
  const fonte = $("fonte").value;
  $("previa").style.fontFamily = `'${fonte}', serif`;
  $("previa").innerHTML = paragrafos(texto).map((t) => `<p>${escapar(t)}</p>`).join("");
  $("areaPrevia").hidden = false;
  $("status").textContent = "";
  return true;
}

$("visualizar").addEventListener("click", () => {
  if (visualizar()) $("areaPrevia").scrollIntoView({ behavior: "smooth" });
});

// Se o usuário mudar a fonte com a prévia aberta, atualiza
$("fonte").addEventListener("change", () => { if (!$("areaPrevia").hidden) visualizar(); });

$("copiar").addEventListener("click", async () => {
  const texto = $("texto").value;
  const fonte = $("fonte").value;
  const html = htmlFormatado(texto, fonte);
  const simples = paragrafos(texto).join("\n\n");
  try {
    await navigator.clipboard.write([
      new ClipboardItem({
        "text/html": new Blob([html], { type: "text/html" }),
        "text/plain": new Blob([simples], { type: "text/plain" }),
      }),
    ]);
    $("status").textContent = "Texto formatado copiado!";
  } catch (e) {
    // Alternativa: seleciona a prévia e copia
    const r = document.createRange();
    r.selectNodeContents($("previa"));
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(r);
    const ok = document.execCommand("copy");
    sel.removeAllRanges();
    $("status").textContent = ok ? "Texto formatado copiado!" : "Não foi possível copiar. Selecione a prévia e use Ctrl+C.";
  }
});
