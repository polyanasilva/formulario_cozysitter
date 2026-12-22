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

    try { avisarPorEmail_(f, pets); } catch (err) { console.error(err); }

    return ContentService.createTextOutput("ok");
  } catch (err) {
    return ContentService.createTextOutput("erro: " + err);
  } finally {
    lock.releaseLock();
  }
}

/* ---------- AVISO POR E-MAIL ----------
   Manda um e-mail para você a cada ficha nova.
   Para mandar para outro e-mail, troque "" pelo endereço, ex.: "meuemail@gmail.com". */
const EMAIL_AVISO = "";

function br_(d) {               // "2026-12-27" -> "27/12"
  const m = String(d || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? `${m[3]}/${m[2]}` : (d || "?");
}
function esc_(s) {
  return String(s || "").replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
}

function avisarPorEmail_(f, pets) {
  const para = EMAIL_AVISO || Session.getEffectiveUser().getEmail();
  const nomesPets = pets.map(p => p.nome).filter(Boolean).join(", ") || "pet";
  const periodo = `${br_(f.data_inicio)} a ${br_(f.data_fim)}`;
  const zap = String(f.tutor_whatsapp || "").replace(/\D/g, "");
  const linkZap = zap ? `https://wa.me/55${zap.replace(/^55/, "")}` : "";
  const planilha = SpreadsheetApp.getActiveSpreadsheet().getUrl();

  const listaPets = pets.map(p => {
    const extra = [p.especie, p.raca, p.idade].filter(Boolean).join(" · ");
    const alerta = [p.remedios && "toma remédio", p.reacoes && "atenção ao comportamento"]
      .filter(Boolean).join(", ");
    const fotos = (p.fotos || []).length;
    return `<li><b>${esc_(p.nome)}</b>${extra ? " — " + esc_(extra) : ""}` +
           `${alerta ? `<br><span style="color:#A95752">⚠ ${esc_(alerta)}</span>` : ""}` +
           `${fotos ? `<br>${fotos} foto(s) na pasta do Drive` : ""}</li>`;
  }).join("");

  const html = `
  <div style="font-family:Arial,sans-serif;background:#F7EBDD;padding:20px;color:#161214">
    <div style="max-width:520px;margin:auto;background:#fff;border:3px solid #161214">
      <div style="background:#A95752;color:#fff;padding:10px 16px;font-family:monospace;letter-spacing:1px">nova_ficha.exe</div>
      <div style="padding:18px 20px;line-height:1.5">
        <h2 style="margin:0 0 6px;color:#A95752">🐾 Ficha nova: ${esc_(f.tutor_nome)}</h2>
        <p style="margin:0 0 12px"><b>${periodo}</b> · ${esc_(f.visitas_por_dia || "1")} visita(s) por dia<br>
        ${esc_(f.bairro)}${f.bairro ? ", " : ""}${esc_(f.cidade)}</p>
        <ul style="padding-left:18px;margin:0 0 14px">${listaPets}</ul>
        <p style="margin:0 0 6px">WhatsApp: ${esc_(f.tutor_whatsapp)}</p>
        <p style="margin:16px 0 0">
          ${linkZap ? `<a href="${linkZap}" style="background:#788064;color:#fff;padding:9px 14px;border-radius:20px;text-decoration:none;margin-right:6px">Chamar no WhatsApp</a>` : ""}
          <a href="${planilha}" style="background:#161214;color:#fff;padding:9px 14px;border-radius:20px;text-decoration:none">Abrir planilha</a>
        </p>
      </div>
    </div>
  </div>`;

  MailApp.sendEmail({
    to: para,
    subject: `🐾 Nova ficha: ${f.tutor_nome || "cliente"} (${nomesPets}) · ${periodo}`,
    htmlBody: html,
    name: "Cozy Sitter · Fichas"
  });
}

/* Rode uma vez para testar o aviso (e autorizar o envio de e-mail). */
function testarAviso() {
  avisarPorEmail_(
    { tutor_nome: "Teste", tutor_whatsapp: "(91) 90000-0000", data_inicio: "2026-12-27",
      data_fim: "2026-12-29", visitas_por_dia: "2", bairro: "Marco", cidade: "Belém" },
    [{ nome: "Mel", especie: "Gato", idade: "3 anos", remedios: "x", fotos: [] }]
  );
}

/* Opcional: rode esta função uma vez (botão ▶ Executar) para criar as abas
   e autorizar o script antes do primeiro cliente preencher. */
function prepararPlanilha() {
  aba_("Fichas", COLUNAS_FICHA);
  aba_("Pets", COLUNAS_PET);
  pastaFotos_(); // cria a pasta no Drive e pede a permissão do Drive
}
