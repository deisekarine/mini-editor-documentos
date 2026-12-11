const docxInput = document.getElementById("docxInput");
const editorArea = document.getElementById("editorArea");
const downloadBtn = document.getElementById("downloadBtn");
const clearBtn = document.getElementById("clearBtn");
const statusText = document.getElementById("statusText");
const commandInput = document.getElementById("commandInput");
const applyCmdBtn = document.getElementById("applyCmdBtn");
const feedbackMsg = document.getElementById("feedbackMsg");

let currentFileName = "documento_editado.docx";

function setFeedback(msg, isError = false) {
  feedbackMsg.textContent = msg;
  feedbackMsg.className = `feedback ${isError ? "err" : "ok"}`;
}

function setEditorEnabled(enabled) {
  editorArea.contentEditable = enabled ? "true" : "false";
  commandInput.disabled = !enabled;
  applyCmdBtn.disabled = !enabled;
  downloadBtn.disabled = !enabled;
  clearBtn.disabled = !enabled;
}

// Aceita apenas .docx (nunca PDF ou outros formatos)
docxInput.addEventListener("change", async (event) => {
  const file = event.target.files[0];
  if (!file) return;

  const isDocx =
    file.name.toLowerCase().endsWith(".docx") ||
    file.type === "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

  if (!isDocx) {
    setFeedback("Apenas arquivos Word (.docx) são aceitos. PDF não é permitido.", true);
    docxInput.value = "";
    return;
  }

  try {
    const arrayBuffer = await file.arrayBuffer();
    // Converte o .docx inteiro em um único HTML contínuo (sem dividir em 2 partes)
    const result = await mammoth.convertToHtml({ arrayBuffer });

    editorArea.innerHTML = result.value || "<p></p>";
    const baseName = file.name.replace(/\.docx$/i, "");
    currentFileName = `${baseName}_editado.docx`;

    setEditorEnabled(true);
    statusText.textContent = `Arquivo carregado: ${file.name}`;
    setFeedback("Documento carregado por completo em um único editor.");
  } catch (err) {
    console.error(err);
    setFeedback("Não foi possível ler o arquivo .docx.", true);
  }
});

// Aplica comandos de edição diretamente no documento inteiro
function applyCommand(rawCmd) {
  const cmd = rawCmd.trim();
  if (!cmd) {
    setFeedback("Digite um comando antes de aplicar.", true);
    return;
  }

  // 1) trocar "A" por "B" ou substituir A por B
  const quotedReplace = cmd.match(/^(?:trocar|substituir)\s+"(.+?)"\s+por\s+"(.+?)"$/i);
  const plainReplace = cmd.match(/^(?:trocar|substituir)\s+(.+?)\s+por\s+(.+)$/i);
  const replaceMatch = quotedReplace || plainReplace;

  if (replaceMatch) {
    const [, searchText, replaceText] = replaceMatch;
    let count = 0;

    const walker = document.createTreeWalker(editorArea, NodeFilter.SHOW_TEXT);
    const textNodes = [];
    while (walker.nextNode()) {
      textNodes.push(walker.currentNode);
    }

    for (const node of textNodes) {
      if (node.nodeValue && node.nodeValue.includes(searchText)) {
        const parts = node.nodeValue.split(searchText);
        count += parts.length - 1;
        node.nodeValue = parts.join(replaceText);
      }
    }

    if (count > 0) {
      setFeedback(`Substituição concluída (${count} ocorrência(s)).`);
    } else {
      setFeedback(`Trecho "${searchText}" não encontrado no documento.`, true);
    }
    return;
  }

  // 2) adicionar no final: texto
  const appendMatch = cmd.match(/^adicionar\s+no\s+(?:final|fim)\s*:\s*(.+)$/i);
  if (appendMatch) {
    const p = document.createElement("p");
    p.textContent = appendMatch[1].trim();
    editorArea.appendChild(p);
    setFeedback("Parágrafo adicionado ao final do documento.");
    return;
  }

  // 3) adicionar no inicio: texto
  const prependMatch = cmd.match(/^adicionar\s+no\s+(?:inicio|início)\s*:\s*(.+)$/i);
  if (prependMatch) {
    const p = document.createElement("p");
    p.textContent = prependMatch[1].trim();
    editorArea.prepend(p);
    setFeedback("Parágrafo adicionado ao início do documento.");
    return;
  }

  // 4) remover trecho: texto
  const removeMatch = cmd.match(/^remover\s+trecho\s*:\s*(.+)$/i);
  if (removeMatch) {
    const target = removeMatch[1].trim();
    let removed = 0;

    const walker = document.createTreeWalker(editorArea, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      const node = walker.currentNode;
      if (node.nodeValue && node.nodeValue.includes(target)) {
        const occurrences = node.nodeValue.split(target).length - 1;
        removed += occurrences;
        node.nodeValue = node.nodeValue.split(target).join("");
      }
    }

    if (removed > 0) {
      setFeedback(`Trecho removido (${removed} ocorrência(s)).`);
    } else {
      setFeedback(`Trecho "${target}" não encontrado para remover.`, true);
    }
    return;
  }

  setFeedback(
    'Comando não reconhecido. Use: trocar "A" por "B", adicionar no final: texto, adicionar no inicio: texto ou remover trecho: texto.',
    true
  );
}

applyCmdBtn.addEventListener("click", () => applyCommand(commandInput.value));
commandInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    applyCommand(commandInput.value);
  }
});

// Gera e baixa um novo arquivo .docx editável (não PDF)
downloadBtn.addEventListener("click", async () => {
  try {
    const { Document, Packer, Paragraph, TextRun } = window.docx;

    const children = [];
    for (const el of editorArea.children) {
      const text = el.innerText ? el.innerText.trim() : "";
      if (!text) continue;

      const isHeading = /^H[1-6]$/.test(el.tagName);
      children.push(
        new Paragraph({
          heading: isHeading ? el.tagName : undefined,
          children: [new TextRun(text)]
        })
      );
    }

    if (children.length === 0) {
      const fallbackText = editorArea.innerText.trim();
      children.push(new Paragraph({ children: [new TextRun(fallbackText)] }));
    }

    const doc = new Document({
      sections: [{ properties: {}, children }]
    });

    const blob = await Packer.toBlob(doc);
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = currentFileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);

    setFeedback(`Arquivo "${currentFileName}" baixado em formato .docx editável.`);
  } catch (err) {
    console.error(err);
    setFeedback("Erro ao gerar o arquivo .docx editável.", true);
  }
});

clearBtn.addEventListener("click", () => {
  editorArea.innerHTML = "";
  commandInput.value = "";
  docxInput.value = "";
  setEditorEnabled(false);
  statusText.textContent = "Nenhum arquivo .docx carregado.";
  setFeedback("Editor limpo.");
});
