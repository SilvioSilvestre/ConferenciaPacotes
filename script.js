// ==============================
// VARIÁVEIS GLOBAIS
// ==============================
let lista = [];
let colunaCodigo = "";
let quantidadeEsperada = 0;
let quantidadeConferida = 0;

// ==============================
// ELEMENTOS DA TELA
// ==============================
const transportadora = document.getElementById("transportadora");
const quantidadeInput = document.getElementById("quantidadeEsperada");
const arquivoExcel = document.getElementById("arquivoExcel");
const leitor = document.getElementById("leitor");

const contador = document.getElementById("contador");
const spanBipados = document.getElementById("bipados");
const spanEsperados = document.getElementById("esperados");
const progressBar = document.getElementById("progressBar");

// ==============================
// INICIALIZAÇÃO
// ==============================
resetarTudo();
quantidadeInput.style.display = "none";
arquivoExcel.style.display = "none";

// ==============================
// TROCA DE TRANSPORTADORA
// ==============================
transportadora.addEventListener("change", () => {
  resetarTudo();

  const tipo = transportadora.value;

  if (tipo === "amazon" || tipo === "mercadolivre") {
    quantidadeInput.style.display = "block";
    arquivoExcel.style.display = "none";
  } else if (tipo === "outros") {
    quantidadeInput.style.display = "none";
    arquivoExcel.style.display = "block";
  } else {
    quantidadeInput.style.display = "none";
    arquivoExcel.style.display = "none";
  }
});

// ==============================
// QUANTIDADE ESPERADA (AMAZON / ML)
// ==============================
quantidadeInput.addEventListener("input", e => {
  quantidadeEsperada = Number(e.target.value) || 0;
  atualizarContador();
});

// ==============================
// LEITURA DO EXCEL
// ==============================
arquivoExcel.addEventListener("change", e => {
  const file = e.target.files[0];
  if (!file) return;

  const reader = new FileReader();

  reader.onload = evt => {
    const wb = XLSX.read(evt.target.result, { type: "binary" });
    const ws = wb.Sheets[wb.SheetNames[0]];
    lista = XLSX.utils.sheet_to_json(ws);

    if (!lista.length) {
      alert("Excel vazio ou inválido");
      return;
    }

    colunaCodigo = detectarColunaCodigo(lista);
    quantidadeEsperada = lista.length;

    atualizarContador();
    alert("Excel carregado com sucesso");
  };

  reader.readAsBinaryString(file);
});

// ==============================
// BIPAGEM (TECLADO + LEITOR)
// ==============================
leitor.addEventListener("keyup", e => {
  if (e.key !== "Enter") return;

  e.preventDefault();
  e.stopPropagation();

  const tipo = transportadora.value;

  if (!tipo) {
    alert("Selecione a transportadora");
    leitor.value = "";
    return;
  }

  // AMAZON / MERCADO LIVRE → 1 ENTER = +1
  if (tipo === "amazon" || tipo === "mercadolivre") {
    quantidadeConferida++;
    atualizarContador();
    animarBip();
    leitor.value = "";
    return;
  }

  // OUTRAS TRANSPORTADORAS → CÓDIGO
  const codigo = leitor.value.trim();
  if (!codigo) return;

  if (!lista.length) {
    alert("Carregue o Excel primeiro");
    leitor.value = "";
    return;
  }

  const ok = conferirCodigo(codigo);
  if (!ok) alert("Código não encontrado: " + codigo);

  leitor.value = "";
});

// ==============================
// FUNÇÕES PRINCIPAIS
// ==============================
function detectarColunaCodigo(dados) {
  const colunas = Object.keys(dados[0]);

  for (let col of colunas) {
    const validos = dados.filter(l =>
      typeof l[col] === "string" && l[col].length > 6
    );
    if (validos.length > dados.length * 0.6) return col;
  }

  return colunas[0];
}

function conferirCodigo(codigo) {
  const limpo = codigo.replace(/[\r\n\t]/g, "").toLowerCase();
  let encontrado = false;

  lista.forEach(linha => {
    if (
      linha[colunaCodigo] &&
      linha[colunaCodigo].toString().toLowerCase() === limpo &&
      linha.STATUS !== "CONFERIDO"
    ) {
      linha.STATUS = "CONFERIDO";
      linha.DATA_HORA = new Date().toLocaleString("pt-BR");
      quantidadeConferida++;
      encontrado = true;
    }
  });

  if (encontrado) {
    atualizarContador();
    animarBip();
  }

  return encontrado;
}

function atualizarContador() {
  spanBipados.innerText = quantidadeConferida;
  spanEsperados.innerText = quantidadeEsperada;

  contador.classList.remove("ok", "erro");

  if (quantidadeEsperada > 0 && quantidadeConferida === quantidadeEsperada) {
    contador.classList.add("ok");
  }

  if (quantidadeEsperada > 0 && quantidadeConferida > quantidadeEsperada) {
    contador.classList.add("erro");
  }

  atualizarProgresso();
}

function atualizarProgresso() {
  if (quantidadeEsperada <= 0) {
    progressBar.style.width = "0%";
    return;
  }

  const percent = Math.min(
    (quantidadeConferida / quantidadeEsperada) * 100,
    100
  );

  progressBar.style.width = percent + "%";
}

function animarBip() {
  leitor.classList.remove("pulse");
  void leitor.offsetWidth;
  leitor.classList.add("pulse");
}

function resetarTudo() {
  lista = [];
  colunaCodigo = "";
  quantidadeEsperada = 0;
  quantidadeConferida = 0;

  quantidadeInput.value = "";
  arquivoExcel.value = "";
  leitor.value = "";

  spanBipados.innerText = "0";
  spanEsperados.innerText = "0";
  progressBar.style.width = "0%";

  contador.classList.remove("ok", "erro");
}

// ==============================
// GERAR RELATÓRIO
// ==============================
function gerarRelatorio() {
  const wb = XLSX.utils.book_new();

  const resumo = [{
    Transportadora: transportadora.value,
    Esperado: quantidadeEsperada,
    Conferido: quantidadeConferida,
    Data: new Date().toLocaleString("pt-BR")
  }];

  const wsResumo = XLSX.utils.json_to_sheet(resumo);
  XLSX.utils.book_append_sheet(wb, wsResumo, "Resumo");

  if (lista.length) {
    const wsDetalhe = XLSX.utils.json_to_sheet(lista);
    XLSX.utils.book_append_sheet(wb, wsDetalhe, "Detalhado");
  }

  XLSX.writeFile(wb, "relatorio_conferencia.xlsx");
}