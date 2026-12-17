/**
 * COZY SITTER · recebe as fichas do formulário e salva na planilha.
 * Cole este código em: Planilha Google > Extensões > Apps Script.
 * Cria sozinho duas abas: "Fichas" (1 linha por cliente) e "Pets" (1 linha por pet).
 */

const COLUNAS_FICHA = [
  ["Recebido em", null],
  ["Tutor", "tutor_nome"],
  ["WhatsApp", "tutor_whatsapp"],
  ["Endereço", "endereco"],
  ["Bairro", "bairro"],
  ["Cidade", "cidade"],
  ["Referência", "referencia"],
  ["Emergência - nome", "emergencia_nome"],
  ["Emergência - telefone", "emergencia_telefone"],
  ["Quem tem chave", "quem_tem_chave"],
  ["Início", "data_inicio"],
  ["Fim", "data_fim"],
  ["Visitas/dia", "visitas_por_dia"],
  ["Horários", "horarios"],
  ["Acesso", "acesso"],
  ["Onde ficam as coisas", "onde_ficam"],
  ["Casa - observações", "casa_observacoes"],
  ["Veterinário", "vet_nome"],
  ["Vet - telefone", "vet_telefone"],
  ["Vet - endereço", "vet_endereco"],
  ["Autoriza vet", "autoriza_vet"],
  ["Pagamento emergência", "emergencia_pagamento"],
  ["Fotos no Instagram", "autoriza_fotos"],
  ["Observações gerais", "obs_gerais"],
  ["Consentimento", "consentimento"],
  ["Pets", null]
];

const COLUNAS_PET = [
  ["Recebido em", null], ["Tutor", null], ["WhatsApp", null],
  ["Nome", "nome"], ["Espécie", "especie"], ["Raça", "raca"], ["Idade", "idade"],
  ["Sexo", "sexo"], ["Castrado", "castrado"],
  ["Ração e quantidade", "racao"], ["Horário refeições", "horario_refeicoes"],
  ["Petiscos", "petiscos"], ["Não pode comer", "proibido"],
  ["Necessidades", "necessidades"], ["Passeio", "passeio"],
  ["Medos", "medos"], ["Morde/arranha", "reacoes"], ["Esconderijo", "esconderijo"],
  ["O que acalma", "acalma"], ["Brincadeiras", "brincadeiras"],
  ["Remédios", "remedios"], ["Saúde/alergias", "saude"], ["Vacinas em dia", "vacinas"],
  ["Observações", "obs"], ["Fotos", null]
];

const PASTA_FOTOS = "Fotos Cozy Sitter";

function pastaFotos_() {
  const it = DriveApp.getFoldersByName(PASTA_FOTOS);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PASTA_FOTOS);
}

function salvarFotos_(fotos, tutor, pet, agora) {
  if (!fotos || !fotos.length) return "";
  const pasta = pastaFotos_();
  const data = Utilities.formatDate(agora, "America/Belem", "yyyy-MM-dd");
  return fotos.slice(0, 3).map((b64, i) => {
    const nome = `${data} - ${tutor || "tutor"} - ${pet || "pet"} - ${i + 1}.jpg`;
    const blob = Utilities.newBlob(Utilities.base64Decode(b64), "image/jpeg", nome);
    return pasta.createFile(blob).getUrl();
  }).join("\n");
}

function aba_(nome, colunas) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nome) || ss.insertSheet(nome);
  if (sh.getLastRow() === 0) {
    sh.appendRow(colunas.map(c => c[0]));
    sh.getRange(1, 1, 1, colunas.length)
      .setFontWeight("bold").setBackground("#A95752").setFontColor("#FFFFFF");
    sh.setFrozenRows(1);
  }
  return sh;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const dados = JSON.parse(e.postData.contents);
    const f = dados.ficha || {};
    const pets = dados.pets || [];
    const agora = new Date();
    const nomesPets = pets.map(p => p.nome).filter(Boolean).join(", ");

    const linha = COLUNAS_FICHA.map(([titulo, chave]) => {
      if (titulo === "Recebido em") return agora;
      if (titulo === "Pets") return nomesPets;
      return f[chave] || "";
    });
    aba_("Fichas", COLUNAS_FICHA).appendRow(linha);

    const shPets = aba_("Pets", COLUNAS_PET);
    pets.forEach(p => {
      shPets.appendRow(COLUNAS_PET.map(([titulo, chave]) => {
        if (titulo === "Recebido em") return agora;
        if (titulo === "Tutor") return f.tutor_nome || "";
        if (titulo === "WhatsApp") return f.tutor_whatsapp || "";
        if (titulo === "Fotos") return salvarFotos_(p.fotos, f.tutor_nome, p.nome, agora);
        return p[chave] || "";
      }));
    });

    return ContentService.createTextOutput("ok");
  } catch (err) {
    return ContentService.createTextOutput("erro: " + err);
  } finally {
    lock.releaseLock();
  }
}

/* Opcional: rode esta função uma vez (botão ▶ Executar) para criar as abas
   e autorizar o script antes do primeiro cliente preencher. */
function prepararPlanilha() {
  aba_("Fichas", COLUNAS_FICHA);
  aba_("Pets", COLUNAS_PET);
  pastaFotos_(); // cria a pasta no Drive e pede a permissão do Drive
}
