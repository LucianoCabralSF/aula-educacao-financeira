// Educação Financeira para Jovens (turma CF27-EDF4): registra o progresso de cada aluno
// na aba "Registro" da planilha da turma (uma linha por aluno, uma coluna por atividade).
var ABA = 'Registro';
// total = número real de itens de cada atividade (o servidor não confia no total enviado pelo site)
var ETAPAS = {
  habitos:      { titulo: 'E1·1 Hábitos (escolhidos)', total: 2 },
  impulso:      { titulo: 'E1·2 Necessidade x desejo (acertos)', total: 8 },
  orcamento:    { titulo: 'E1·3 Orçamento montado', total: 1 },
  controle:     { titulo: 'E1·4 Gastos por categoria (acertos)', total: 10 },
  quiz1:        { titulo: 'E1 Quiz (acertos)', total: 5 },
  juros:        { titulo: 'E2·5 Custo do parcelado', total: 1 },
  fatura:       { titulo: 'E2·6 Rotativo explicado', total: 1 },
  golpes:       { titulo: 'E2·7 Golpes (acertos)', total: 8 },
  apostas:      { titulo: 'E2·8 Por que a casa ganha', total: 1 },
  quiz2:        { titulo: 'E2 Quiz (acertos)', total: 5 },
  metas:        { titulo: 'E3·9 Metas definidas', total: 3 },
  renda:        { titulo: 'E3·10 Possibilidades de renda', total: 1 },
  contracheque: { titulo: 'E3·11 Contracheque (acertos)', total: 2 },
  quiz3:        { titulo: 'E3 Quiz (acertos)', total: 5 },
  entrega:      { titulo: 'ENTREGA FINAL', total: 1 }
};
// Respostas escritas pelo aluno (guardam sempre a última versão)
var TEXTOS = {
  origem: 'De onde vem o dinheiro',
  habitos: 'Hábitos que quer mudar',
  orcamento: 'Orçamento',
  metas: 'Metas',
  renda: 'Renda possível',
  plano: 'Plano final'
};
// A coluna "Código" guarda um código secreto de cada navegador: só ele atualiza a própria linha.
// Para liberar o aluno em outro computador, apague o código dele na planilha.
var FIXAS = ['Aluno', 'Idade', 'Entrou em', 'Última atividade'];

// Aba "Controle" (só o professor mexe): B1 = senha do professor,
// B2 = atividades liberadas (códigos separados por vírgula, ex.: e1b1,e1b2),
// B3 = SIM/NÃO (site completo liberado para os alunos). Pode ser editada direto na planilha.
var CONTROLE = 'Controle';
var ATIVIDADES = ['e1b1', 'e1b2', 'e1b3', 'e1b4', 'e1q', 'e2b5', 'e2b6', 'e2b7', 'e2b8', 'e2q',
  'e3b9', 'e3b10', 'e3b11', 'e3q', 'e3b12'];

function soValidas(lista) {
  return ATIVIDADES.filter(function (a) { return lista.indexOf(a) >= 0; });
}

function lerControle() {
  var aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONTROLE);
  if (!aba) return { senha: '', liberadas: [], completo: false };
  var v = aba.getRange('B1:B3').getValues();
  return {
    senha: String(v[0][0] || '').trim(),
    liberadas: soValidas(String(v[1][0] || '').toLowerCase().split(/[\s,;]+/)),
    completo: chave(v[2][0]) === 'sim'
  };
}

function senhaCerta(senha) {
  var c = lerControle();
  var ok = c.senha && String(senha || '') === c.senha;
  if (!ok) Utilities.sleep(1500); // atrasa quem tenta adivinhar
  return ok;
}

function doGet(e) {
  var c = lerControle();
  return json({ ok: true, liberadas: c.liberadas, completo: c.completo });
}

// Ações do professor: {acao:'login', senha} e {acao:'config', senha, liberadas:[...], completo}
function acaoProfessor(d) {
  if (!senhaCerta(d.senha)) return json({ ok: false, erro: 'Senha incorreta.' });
  if (d.acao === 'config') {
    if (!Array.isArray(d.liberadas) || typeof d.completo !== 'boolean') return json({ ok: false, erro: 'Valores inválidos.' });
    var aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONTROLE);
    aba.getRange('B2:B3').setNumberFormat('@')
      .setValues([[soValidas(d.liberadas.map(String)).join(',')], [d.completo ? 'SIM' : 'NÃO']]);
  }
  var c = lerControle();
  return json({ ok: true, liberadas: c.liberadas, completo: c.completo });
}

// Recebe {nome, codigo, idade?, etapa?, valor?, textos?}; guarda a melhor tentativa de cada etapa
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.acao === 'login' || d.acao === 'config') return acaoProfessor(d);
    var nome = limpar(d.nome, 60);
    if (!nome) return json({ ok: false, erro: 'Informe o nome.' });
    var codigo = String(d.codigo || '');
    if (!/^[a-z0-9]{16,40}$/.test(codigo)) return json({ ok: false, erro: 'Código do navegador inválido.' });
    var etapa = ETAPAS[d.etapa];
    if (d.etapa && !etapa) return json({ ok: false, erro: 'Atividade desconhecida.' });
    if (etapa && !inteiro(d.valor, 0, etapa.total)) return json({ ok: false, erro: 'Valores inválidos.' });
    if (d.idade !== undefined && !inteiro(d.idade, 10, 40)) return json({ ok: false, erro: 'Idade inválida.' });

    var aba = prepararAba();
    var cab = aba.getRange(1, 1, 1, aba.getLastColumn()).getValues()[0];
    var agora = Utilities.formatDate(new Date(), 'America/Manaus', 'dd/MM/yyyy HH:mm');
    var linha = acharLinha(aba, nome);
    var atual = linha ? aba.getRange(linha, 1, 1, cab.length).getValues()[0] : cab.map(function () { return ''; });
    var colCodigo = cab.indexOf('Código');
    if (!linha) {
      linha = Math.max(aba.getLastRow(), 1) + 1;
      atual[0] = nome;
      atual[2] = agora;
    }
    if (!atual[colCodigo]) atual[colCodigo] = codigo;
    else if (atual[colCodigo] !== codigo) {
      return json({ ok: false, erro: 'Esse nome já está sendo usado em outro aparelho. Peça ajuda ao professor.' });
    }
    if (d.idade !== undefined) atual[1] = String(d.idade);
    if (etapa) {
      var col = cab.indexOf(etapa.titulo);
      if (d.etapa === 'entrega') atual[col] = 'Enviada em ' + agora;
      else {
        var antes = parseInt(atual[col], 10);
        if (isNaN(antes) || d.valor >= antes) atual[col] = d.valor + ' de ' + etapa.total;
      }
    }
    if (d.textos && typeof d.textos === 'object') {
      Object.keys(TEXTOS).forEach(function (k) {
        if (d.textos[k] !== undefined) atual[cab.indexOf(TEXTOS[k])] = limpar(d.textos[k], 1500);
      });
    }
    atual[3] = agora;
    aba.getRange(linha, 1, 1, cab.length).setNumberFormat('@').setValues([atual]);
    return json({ ok: true, linha: linha });
  } catch (err) {
    return json({ ok: false, erro: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Cria a aba e as colunas que faltarem (pode acrescentar atividades depois sem apagar nada)
function prepararAba() {
  var planilha = SpreadsheetApp.getActiveSpreadsheet();
  var aba = planilha.getSheetByName(ABA);
  if (!aba) aba = planilha.insertSheet(ABA);
  if (aba.getLastRow() === 0) {
    aba.getRange(1, 1, 1, FIXAS.length).setValues([FIXAS]);
    aba.setFrozenRows(1);
    aba.setFrozenColumns(1);
  }
  var cab = aba.getRange(1, 1, 1, Math.max(aba.getLastColumn(), 1)).getValues()[0];
  var titulos = Object.keys(ETAPAS).map(function (k) { return ETAPAS[k].titulo; })
    .concat(Object.keys(TEXTOS).map(function (k) { return TEXTOS[k]; }))
    .concat(['Código']);
  titulos.forEach(function (t) {
    if (cab.indexOf(t) < 0) {
      aba.getRange(1, cab.length + 1).setValue(t);
      cab.push(t);
    }
  });
  aba.getRange(1, 1, 1, cab.length).setFontWeight('bold').setBackground('#14284B').setFontColor('#FFFFFF').setWrap(true);
  return aba;
}

function acharLinha(aba, nome) {
  var ultima = aba.getLastRow();
  if (ultima < 2) return 0;
  var nomes = aba.getRange(2, 1, ultima - 1, 1).getValues();
  var alvo = chave(nome);
  for (var i = 0; i < nomes.length; i++) {
    if (chave(String(nomes[i][0])) === alvo) return i + 2;
  }
  return 0;
}

function inteiro(v, min, max) {
  return typeof v === 'number' && Math.floor(v) === v && v >= min && v <= max;
}

function chave(s) {
  return String(s).trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ');
}

// Tira espaços extras, limita o tamanho e impede que o texto vire fórmula na planilha
function limpar(s, max) {
  s = String(s || '').replace(/[\x00-\x09\x0B-\x1F\x7F]/g, ' ').replace(/[ \t]+/g, ' ').trim().slice(0, max || 60);
  while (/^[\s=+\-@'"]/.test(s)) s = s.slice(1);
  return s;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Rode esta função uma vez no editor para autorizar o acesso à planilha
function autorizar() {
  Logger.log(SpreadsheetApp.getActiveSpreadsheet().getName());
}
