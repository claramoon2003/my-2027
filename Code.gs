const CFG = {
  parcelas: '_Parcelas',
  reservas: '_Reservas',
  intercambio: '_IntercambioMeses',
  listas: '_ListasApp',
  registros: '_RegistrosApp',
  etapas: '_EtapasApp'
};

const MESES = [
  'Janeiro','Fevereiro','Março','Abril','Maio','Junho',
  'Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'
];


function db_() {
  const props = PropertiesService.getScriptProperties();
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) {
    props.setProperty('MY2027_SPREADSHEET_ID', ss.getId());
    return ss;
  }
  const id = props.getProperty('MY2027_SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  throw new Error('Não foi possível localizar a planilha conectada ao My 2027. Abra a planilha e execute setup uma vez.');
}

function persistMutation_(operation, sheetName, row, data) {
  // O registro auxiliar nunca pode impedir a gravação principal.
  try {
    const log = sheet_('_DadosApp', ['Data e hora','Operação','Aba de origem','Linha','Dados salvos']);
    log.appendRow([new Date(), String(operation || ''), String(sheetName || ''), Number(row) || '', JSON.stringify(data === undefined ? null : data)]);
    SpreadsheetApp.flush();
  } catch (err) {
    console.error('Não foi possível registrar o histórico auxiliar: ' + err.message);
  }
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('My 2027')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    // Permite que a página oficial do My 2027 (PWA) exiba este app em um iframe.
    // A gravação dos dados continua sendo feita por google.script.run neste projeto.
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function sheet_(name, headers) {
  const ss = db_();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.appendRow(headers);
  } else if (s.getLastRow() === 0) {
    s.appendRow(headers);
  }
  ensureHeaders_(s, headers);
  return s;
}

function ensureHeaders_(s, headers) {
  const last = Math.max(s.getLastColumn(), 1);
  const current = s.getRange(1, 1, 1, last).getValues()[0].map(x => String(x).trim());
  headers.forEach(h => {
    if (!current.includes(h)) {
      s.getRange(1, s.getLastColumn() + 1).setValue(h);
      current.push(h);
    }
  });
}

function setup() {
  const ss = db_();
  const f = sheet_(CFG.parcelas, ['Compromisso','Categoria','Mês','Valor','Quitado','Status']);
  if (f.getLastRow() > 1) {
    const values = f.getDataRange().getValues();
    values.slice(1).forEach((r,i) => {
      if (String(r[0]).toLowerCase().trim() === 'arca') f.getRange(i + 2, 4).setValue(111.47);
    });
  }

  const reservas = sheet_(CFG.reservas, ['Reserva','Mês','Valor','Guardado']);
  if (reservas.getLastRow() > 1) {
    const values = reservas.getDataRange().getValues();
    values.slice(1).forEach((r,i) => {
      if (String(r[0]).toLowerCase().includes('fins')) {
        reservas.getRange(i + 2, 1).setValue('Poupança fixa — 6% do salário');
      }
    });
  }

  const meses = sheet_(CFG.intercambio, ['Mês','Valor guardado']);
  if (meses.getLastRow() < 2) meses.getRange(2,1,12,2).setValues(MESES.map(m => [m,0]));

  const tripConfig = sheet_('_IntercambioConfig', ['Campo','Valor']);
  const tripFields = tripConfig.getLastRow() > 1 ? tripConfig.getRange(2,1,tripConfig.getLastRow()-1,1).getValues().flat().map(String) : [];
  ['Destino desejado','Meta financeira'].forEach(campo => {
    if (!tripFields.includes(campo)) tripConfig.appendRow([campo,'']);
  });

  const documentos = sheet_('Documentos', ['Documento','Situação']);
  // Remove uma única vez os documentos de exemplo/preenchidos anteriormente.
  // Depois dessa limpeza, os documentos adicionados pela usuária são preservados.
  const docProps = PropertiesService.getScriptProperties();
  if (docProps.getProperty('MY2027_DOCUMENTOS_INICIAIS_LIMPOS_V1') !== '1') {
    if (documentos.getLastRow() > 1) {
      documentos.getRange(2,1,documentos.getLastRow()-1,documentos.getLastColumn()).clearContent();
    }
    docProps.setProperty('MY2027_DOCUMENTOS_INICIAIS_LIMPOS_V1', '1');
  }
  sheet_('Lista de compras', ['Item','Preço']);
  sheet_('_DadosApp', ['Data e hora','Operação','Aba de origem','Linha','Dados salvos']);

  sheet_(CFG.listas, ['Área','Lista','Item','Site','Qualis','Área de publicação','Prioridade','Status','Observações']);
  sheet_(CFG.registros, ['Área','Lista','Título','Gênero','Veículo','Área','Periódico','Link','Qualis','Situação','Páginas','Tipo']);

  const etapas = sheet_(CFG.etapas, ['Área','Item','Etapa','Concluída','Situação']);
  const existentes = etapas.getLastRow() > 1 ? etapas.getRange(2,1,etapas.getLastRow()-1,3).getValues() : [];
  const modelos = [
    ['Metas pessoais','Emitir segunda via do passaporte',[
      'Solicitação pela internet','Preencher o formulário','Pagar a taxa',
      'Aguardar a compensação do pagamento','Agendar atendimento',
      'Comparecer ao atendimento com os documentos','Acompanhar a emissão e retirar o passaporte'
    ]],
    ['Metas pessoais','Tirar CNH categoria AB',[
      'Pesquisar e escolher uma autoescola','Realizar a inscrição','Separar e apresentar os documentos',
      'Realizar os exames exigidos','Completar a fase teórica','Realizar a prova teórica',
      'Iniciar as aulas práticas','Agendar e realizar a prova prática','Acompanhar a emissão da CNH'
    ]],
    ['Produções','Registrar My Everything',[
      'Revisar a letra e finalizar a versão definitiva','Identificar os autores e titulares da obra',
      'Reunir os dados e documentos necessários','Consultar o procedimento de registro na Biblioteca Nacional',
      'Preencher o formulário de registro','Pagar a taxa, quando aplicável',
      'Enviar a documentação e a obra','Guardar o protocolo e acompanhar o pedido',
      'Arquivar o certificado de registro'
    ]]
  ];

  modelos.forEach(modelo => {
    const existe = existentes.some(r => r[0] === modelo[0] && r[1] === modelo[1]);
    if (!existe) modelo[2].forEach(etapa => etapas.appendRow([modelo[0],modelo[1],etapa,false,'Pendente']));
  });

  [CFG.parcelas,CFG.reservas,CFG.intercambio,CFG.listas,CFG.registros,CFG.etapas,'_IntercambioConfig','_DadosApp'].forEach(nome => {
    const sh = ss.getSheetByName(nome);
    if (sh && !sh.isSheetHidden()) sh.hideSheet();
  });
  return true;
}

function read_(name) {
  const s = db_().getSheetByName(name);
  if (!s || s.getLastRow() < 1) return {headers:[],rows:[]};
  const values = s.getDataRange().getValues();
  return {
    headers: values[0].map(String),
    rows: values.slice(1).map((r,i) => ({row:i + 2,values:r})).filter(x => x.values.some(v => v !== ''))
  };
}

function getAppData() {
  setup();
  const ss = db_();
  const excluded = [
    'Painel 2027','Financeiro','Intercâmbio 2029','Lista de compras','Etapas','Documentos','Periódicos',
    'Produções literárias','Produções acadêmicas',CFG.parcelas,CFG.reservas,CFG.intercambio,
    CFG.listas,CFG.registros,CFG.etapas,'_IntercambioConfig','_DadosApp'
  ];
  const areas = ss.getSheets()
    .filter(s => !excluded.includes(s.getName()) && !s.getName().startsWith('_'))
    .map(s => ({name:s.getName(),...read_(s.getName())}));
  return {
    areas,
    finance:read_(CFG.parcelas), savings:read_(CFG.reservas), months:read_(CFG.intercambio),
    lists:read_(CFG.listas), records:read_(CFG.registros), tasks:read_(CFG.etapas),
    documents:read_('Documentos'), shopping:read_('Lista de compras'),
    tripSettings:readTripSettings_()
  };
}

function updateValue(sheetName,row,col,value) {
  const s = db_().getSheetByName(sheetName);
  if (!s || row < 2 || col < 1 || col > s.getLastColumn()) throw new Error('Registro não encontrado.');
  s.getRange(row,col).setValue(value);
  persistMutation_('atualizar célula', sheetName, row, {col:col,value:value});
  SpreadsheetApp.flush();
  return true;
}

// Compatibilidade com o formulário de cadastro do Index.html.
function addRecord(area,list,title,subject,vehicle,link,qualis,status,pages,type) {
  const s = db_().getSheetByName(CFG.registros);
  if (!s) throw new Error('A lista de registros não foi encontrada.');
  const record = [area,list,title,subject,vehicle,subject,'',link,qualis,status,Number(pages)||0,type];
  s.appendRow(record);
  persistMutation_('adicionar registro', CFG.registros, s.getLastRow(), record);
  SpreadsheetApp.flush();
  return true;
}

function saveRecord(data) {
  const s = db_().getSheetByName(CFG.registros);
  if (!s) throw new Error('A lista de registros não foi encontrada.');
  const row = [data.area||'',data.list||'',data.title||'',data.genre||'',data.vehicle||'',data.subject||'',data.journal||'',data.link||'',data.qualis||'',data.status||'',Number(data.pages)||0,data.type||''];
  let savedRow;
  if (data.row && Number(data.row) >= 2) { savedRow=Number(data.row); s.getRange(savedRow,1,1,row.length).setValues([row]); }
  else { s.appendRow(row); savedRow=s.getLastRow(); }
  persistMutation_('salvar registro', CFG.registros, savedRow, row);
  SpreadsheetApp.flush();
  return true;
}


function updateRowValues(sheetName, row, values) {
  const s = db_().getSheetByName(sheetName);
  const n = Number(row);
  if (!s || !Number.isInteger(n) || n < 2 || !Array.isArray(values)) throw new Error('Não foi possível salvar este registro.');
  const count = s.getLastColumn();
  if (values.length !== count) throw new Error('Os campos do registro mudaram. Atualize a página e tente novamente.');
  s.getRange(n,1,1,count).setValues([values]);
  persistMutation_('salvar linha completa', sheetName, n, values);
  SpreadsheetApp.flush();
  return true;
}

function updateRecord(row,field,value) {
  const s = db_().getSheetByName(CFG.registros);
  if (!s || row < 2 || field < 1 || field > s.getLastColumn()) throw new Error('Registro não encontrado.');
  s.getRange(row,field).setValue(value);
  persistMutation_('atualizar registro', CFG.registros, row, {field:field,value:value});
  SpreadsheetApp.flush();
  return true;
}

function deleteRecord(row) {
  const s = db_().getSheetByName(CFG.registros);
  const n = Number(row);
  if (!s || !Number.isInteger(n) || n < 2 || n > s.getLastRow()) {
    throw new Error('Não foi possível localizar este curso na lista. Atualize a página e tente novamente.');
  }
  const deleted = s.getRange(n,1,1,s.getLastColumn()).getValues()[0];
  s.deleteRow(n);
  persistMutation_('excluir registro', CFG.registros, n, deleted);
  SpreadsheetApp.flush();
  return true;
}

function addTask(area,item,task) {
  const s = db_().getSheetByName(CFG.etapas);
  s.appendRow([area,item,task,false,'Pendente']);
  persistMutation_('adicionar etapa', CFG.etapas, s.getLastRow(), [area,item,task,false,'Pendente']);
  SpreadsheetApp.flush();
  return true;
}

function updateTask(row,checked) {
  return updateTaskStatus(row, checked ? 'Resolvido' : 'Pendente');
}

function updateTaskStatus(row,status) {
  const s = db_().getSheetByName(CFG.etapas);
  if (!s || row < 2) throw new Error('Etapa não encontrada.');
  s.getRange(row,5).setValue(status);
  s.getRange(row,4).setValue(status === 'Resolvido');
  persistMutation_('atualizar etapa', CFG.etapas, row, {status:status});
  SpreadsheetApp.flush();
  return true;
}

function updateFinance(row,checked) {
  const s = db_().getSheetByName(CFG.parcelas);
  s.getRange(row,5).setValue(checked);
  s.getRange(row,6).setValue(checked ? 'Pago' : 'Pendente');
  persistMutation_('atualizar financeiro', CFG.parcelas, row, {quitado:checked,status:checked?'Pago':'Pendente'});
  SpreadsheetApp.flush();
  return true;
}

function updateSaving(row,checked) {
  db_().getSheetByName(CFG.reservas).getRange(row,4).setValue(checked);
  persistMutation_('atualizar reserva', CFG.reservas, row, {guardado:checked});
  SpreadsheetApp.flush();
  return true;
}

function readTripSettings_() {
  const s = db_().getSheetByName('_IntercambioConfig');
  const result = {destination:'', goal:''};
  if (!s || s.getLastRow() < 2) return result;
  s.getRange(2,1,s.getLastRow()-1,2).getValues().forEach(r => {
    if (r[0] === 'Destino desejado') result.destination = r[1] || '';
    if (r[0] === 'Meta financeira') result.goal = r[1] || '';
  });
  return result;
}

function updateTripSettings(destination,goal) {
  const s = sheet_('_IntercambioConfig', ['Campo','Valor']);
  const values = s.getLastRow() > 1 ? s.getRange(2,1,s.getLastRow()-1,2).getValues() : [];
  const updates = {'Destino desejado':String(destination || ''),'Meta financeira':String(goal || '')};
  Object.keys(updates).forEach(campo => {
    const index = values.findIndex(r => r[0] === campo);
    if (index >= 0) s.getRange(index+2,2).setValue(updates[campo]);
    else s.appendRow([campo,updates[campo]]);
  });
  persistMutation_('salvar configurações de intercâmbio', '_IntercambioConfig', '', updates);
  SpreadsheetApp.flush();
  return true;
}

function updateTrip(row,value) {
  db_().getSheetByName(CFG.intercambio).getRange(row,2).setValue(Number(value)||0);
  persistMutation_('atualizar valor do intercâmbio', CFG.intercambio, row, {valor:Number(value)||0});
  SpreadsheetApp.flush();
  return true;
}

function documentStatusOptions_() {
  return [
    'Pendente','Não iniciado','Em andamento','Aguardando resposta',
    'Enviado e-mail','Pendente enviar e-mail','Cobrar novamente',
    'Inscrição realizada','Solicitei bolsa','Atrasado','Completo',
    'Resolvido','Publicado'
  ];
}

function saveDocument(row, name, status) {
  // Cadastro somente por inclusão; a situação deve vir da lista de opções.
  const s = sheet_('Documentos', ['Documento','Situação']);
  const cleanName = String(name == null ? '' : name).trim();
  const cleanStatus = String(status == null ? '' : status).trim();
  if (!cleanName) throw new Error('Digite o nome do documento antes de adicionar.');
  if (!documentStatusOptions_().includes(cleanStatus)) throw new Error('Selecione uma situação válida na lista.');
  const headers = s.getRange(1,1,1,s.getLastColumn()).getDisplayValues()[0].map(v => String(v).trim().toLowerCase());
  const nameCol = headers.findIndex(h => h.includes('documento') || h.includes('nome')) + 1;
  const statusCol = headers.findIndex(h => h.includes('situação') || h.includes('situacao') || h.includes('status')) + 1;
  if (!nameCol || !statusCol) throw new Error('A aba Documentos precisa ter as colunas Documento e Situação.');
  const targetRow = s.getLastRow() + 1;
  s.getRange(targetRow,nameCol).setValue(cleanName);
  s.getRange(targetRow,statusCol).setValue(cleanStatus);
  SpreadsheetApp.flush();
  persistMutation_('adicionar documento', 'Documentos', targetRow, {documento:cleanName,situacao:cleanStatus});
  return {ok:true,row:targetRow,documento:cleanName,situacao:cleanStatus};
}

function updateDocumentStatus(row, status) {
  const s = db_().getSheetByName('Documentos');
  const n = Number(row);
  if (!s || !Number.isInteger(n) || n < 2 || n > s.getLastRow()) throw new Error('Documento não encontrado.');
  const headers = s.getRange(1,1,1,s.getLastColumn()).getDisplayValues()[0].map(v => String(v).trim().toLowerCase());
  const statusCol = headers.findIndex(h => h.includes('situação') || h.includes('situacao') || h.includes('status')) + 1;
  if (!statusCol) throw new Error('Coluna Situação não encontrada.');
  const cleanStatus = String(status || '').trim();
  if (!documentStatusOptions_().includes(cleanStatus)) throw new Error('Selecione uma situação válida na lista.');
  s.getRange(n,statusCol).setValue(cleanStatus);
  SpreadsheetApp.flush();
  persistMutation_('atualizar situação do documento', 'Documentos', n, {situacao:cleanStatus});
  return true;
}

function updateDocument(row,col,value) {
  return updateValue('Documentos',row,col,value);
}

function cleanupShoppingSeedValues_() {
  const s = db_().getSheetByName('Lista de compras');
  if (!s || s.getLastRow() < 2) return;
  const unwanted = [165.90,305.00,179.99,299.00,39.99,18.99,640.00,450.00,42.90,50.00,15.90,700.00,87.19,161.41,26.00,17.50,13.00,13.76,21.90,62.90,21.51,20.31,12.99,16.49,15.99,46.90];
  const values = s.getDataRange().getValues();
  const rowsToDelete = [];
  for (let i = 1; i < values.length; i++) {
    const hasUnwantedAmount = values[i].some(raw => {
      const amount = typeof raw === 'number' ? raw : Number(String(raw).replace('R$', '').replace(/\./g, '').replace(',', '.').trim());
      return Number.isFinite(amount) && unwanted.some(n => Math.abs(n - amount) < 0.005);
    });
    if (hasUnwantedAmount) rowsToDelete.push(i + 1);
  }
  rowsToDelete.reverse().forEach(row => s.deleteRow(row));
  SpreadsheetApp.flush();
}

function addShopping(item, price) {
  const s = db_().getSheetByName('Lista de compras');
  if (!s) throw new Error('A aba Lista de compras não foi encontrada.');
  const headers = s.getRange(1,1,1,Math.max(s.getLastColumn(),1)).getValues()[0].map(v => String(v).trim().toLowerCase());
  let itemCol = headers.findIndex(h => h.includes('item') || h.includes('compra') || h.includes('produto')) + 1;
  let priceCol = headers.findIndex(h => h.includes('preço') || h.includes('preco') || h.includes('valor')) + 1;
  if (!itemCol) { itemCol = s.getLastColumn() + 1; s.getRange(1,itemCol).setValue('Item'); }
  if (!priceCol) { priceCol = s.getLastColumn() + 1; s.getRange(1,priceCol).setValue('Preço'); }
  const newRow = s.getLastRow() + 1;
  s.getRange(newRow,itemCol).setValue(String(item || '').trim());
  s.getRange(newRow,priceCol).setValue(Number(price) || 0);
  persistMutation_('adicionar compra', 'Lista de compras', newRow, {item:String(item||'').trim(),preco:Number(price)||0});
  SpreadsheetApp.flush();
  return true;
}
