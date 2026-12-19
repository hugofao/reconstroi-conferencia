/** @OnlyCurrentDoc */
// Recebe as inscrições do site e escreve-as na folha de cálculo (uma linha por inscrição).
const ABA = "Inscrições";
const WORKER_EMAIL = "https://reconstroi-conferencia.hugofao.workers.dev/email";
const LIMITE_EMAILS_DIA = 300;
const IBAN = "PT50356000019001892861742";
const MORADA = "R. Julião Quintinha 16, 1500-381 Lisboa";
const MAPS = "https://www.google.com/maps/place//data=!4m2!3m1!1s0xd1ecd27a697c509:0xe3be3ae9aeb91972?sa=X&ved=1t:8290&ictx=111";
const EMAIL_COMPROVATIVO = "reconstroi.adb@gmail.com";
const CABECALHO = ["Ref", "Data/hora (Lisboa)", "Nome", "Email", "Telemóvel", "Faixa etária", "Igreja / comunidade", "Domingo (culto)", "Almoço", "Observações"];

function limpar(v) {
  v = String(v == null ? "" : v).trim().slice(0, 500);
  return /^[=+\-@]/.test(v) ? "'" + v : v; // evita fórmulas maliciosas
}

// Devolve a folha a que o script está ligado (criado via Extensões → Apps Script, dentro da folha).
function folha() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Este script não está ligado a nenhuma folha. Abre a folha Google e usa Extensões → Apps Script.");
  return ss;
}

// Corre isto no editor (menu de funções → "ondeEscreve" → Executar) para ver o link da folha.
function ondeEscreve() {
  const ss = folha();
  Logger.log("Folha: " + ss.getName() + "\nLink: " + ss.getUrl() + "\nSeparador: " + ABA);
}

// Corre isto no editor (→ "testar" → Executar): pede autorização e escreve uma linha de teste.
function testar() {
  const r = doPost({ postData: { contents: JSON.stringify({ id: "TESTE" + Date.now(), name: "Teste do editor", email: "teste@exemplo.pt", phone: "", age: "40", church: "", notes: "", sunday: "Não", lunch: "Não" }) } });
  Logger.log("Resultado: " + r.getContent() + "\nLink da folha: " + folha().getUrl());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.tipo === "inquerito") return guardarInquerito(d); // página /inquerito/ do site
    if (d.website || !String(d.name || "").trim()) return ContentService.createTextOutput("ignorado");
    const ss = folha();
    const sh = ss.getSheetByName(ABA) || ss.insertSheet(ABA);
    if (sh.getLastRow() === 0) {
      sh.appendRow(CABECALHO);
      sh.getRange(1, 1, 1, CABECALHO.length).setFontWeight("bold");
      sh.setFrozenRows(1);
    }
    const ref = String(d.id || "").slice(0, 12).toUpperCase();
    if (ref && sh.getLastRow() > 1) {
      // repetido = mesma referência E mesmo email (reenvio); referência igual com outro email é só coincidência e regista-se na mesma
      const mail = String(limpar(d.email)).toLowerCase();
      const linhas = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();
      if (linhas.some((l) => String(l[0]) === ref && String(l[3]).toLowerCase() === mail)) return ContentService.createTextOutput("repetido");
    }
    const quando = Utilities.formatDate(new Date(), "Europe/Lisbon", "yyyy-MM-dd HH:mm");
    sh.appendRow([ref, quando, limpar(d.name), limpar(d.email), "'" + limpar(d.phone), limpar(d.age), limpar(d.church), limpar(d.sunday), limpar(d.lunch), limpar(d.notes)]);
    try { enviarEmail(ref, d); } catch (err) { console.error("Email não enviado: " + err); } // nunca impede o registo
    return ContentService.createTextOutput("ok");
  } finally {
    lock.releaseLock();
  }
}

// ───────────────────────── Inquérito de avaliação (página /inquerito/) ─────────────────────────
// Escreve cada resposta numa linha do separador "Inquérito" (criado automaticamente na 1.ª resposta).
// Não envia emails.
const ABA_INQUERITO = "Inquérito";
const CABECALHO_INQUERITO = [
  "ID", "Data/hora (Lisboa)",
  "1. Avaliação geral (1-5)", "2. Sessão que mais marcou", "3. Relevância dos temas (1-5)", "4. O que vai pôr em prática",
  "5. Org.: Inscrição (1-5)", "5. Org.: Receção (1-5)", "5. Org.: Almoço (1-5)", "5. Org.: Horários (1-5)", "5. Org.: Espaço (1-5)",
  "6. O que melhoraria", "7. Temas para o futuro", "8. Participaria de novo", "9. Recomendaria (0-10)",
  "10. Testemunho", "Autoriza partilhar testemunho", "Nome para o testemunho",
];
const SESSOES = ["Literacia Emocional e Solidão", "Redefinir o Silêncio Masculino"];

function guardarInquerito(d) {
  if (d.website) return ContentService.createTextOutput("ignorado");
  const nota = (v, de, ate) => { const n = Number(v); return String(v).trim() !== "" && Number.isInteger(n) && n >= de && n <= ate ? n : ""; };
  const opcao = (v, lista) => (lista.indexOf(String(v)) !== -1 ? String(v) : "");
  const linha = [
    nota(d.geral, 1, 5), opcao(d.sessao, SESSOES), nota(d.relevancia, 1, 5), textoLongo(d.pratica),
    nota(d.org_inscricao, 1, 5), nota(d.org_rececao, 1, 5), nota(d.org_almoco, 1, 5), nota(d.org_horarios, 1, 5), nota(d.org_espaco, 1, 5),
    textoLongo(d.melhorar), textoLongo(d.temas), opcao(d.proxima, ["Sim", "Talvez", "Não"]), nota(d.recomenda, 0, 10),
    textoLongo(d.testemunho), d.autoriza === "Sim" ? "Sim" : "Não", d.autoriza === "Sim" ? limpar(d.nome).slice(0, 80) : "",
  ];
  if (linha.every((v, i) => v === "" || (i === 14 && v === "Não"))) return ContentService.createTextOutput("ignorado"); // nada respondido

  const ss = folha();
  const sh = ss.getSheetByName(ABA_INQUERITO) || ss.insertSheet(ABA_INQUERITO);
  if (sh.getLastRow() === 0) {
    sh.appendRow(CABECALHO_INQUERITO);
    sh.getRange(1, 1, 1, CABECALHO_INQUERITO.length).setFontWeight("bold").setWrap(true);
    sh.setFrozenRows(1);
  }
  const id = String(d.id || "").replace(/[^A-Za-z0-9]/g, "").slice(0, 16).toUpperCase();
  if (id && sh.getLastRow() > 1) {
    const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
    if (ids.some((l) => String(l[0]) === id)) return ContentService.createTextOutput("repetido"); // reenvio da mesma resposta
  }
  const quando = Utilities.formatDate(new Date(), "Europe/Lisbon", "yyyy-MM-dd HH:mm");
  sh.appendRow([id, quando].concat(linha));
  return ContentService.createTextOutput("ok");
}

function textoLongo(v) {
  v = String(v == null ? "" : v).trim().slice(0, 1500);
  return /^[=+\-@]/.test(v) ? "'" + v : v; // evita fórmulas maliciosas
}

// Corre isto no editor ("testarInquerito" → Executar): escreve uma resposta de teste no separador "Inquérito".
function testarInquerito() {
  const r = guardarInquerito({ tipo: "inquerito", id: "TESTE" + Date.now(), geral: "5", sessao: SESSOES[0], relevancia: "4", pratica: "Teste do editor",
    org_inscricao: "5", org_rececao: "5", org_almoco: "4", org_horarios: "4", org_espaco: "5", melhorar: "", temas: "", proxima: "Sim", recomenda: "9",
    testemunho: "", autoriza: "Não", nome: "" });
  Logger.log("Resultado: " + r.getContent() + "\nApaga a linha de teste no separador \"" + ABA_INQUERITO + "\": " + folha().getUrl());
}

function esc(v) {
  return String(v == null ? "" : v).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/\n/g, "<br>");
}

// Email de confirmação com o resumo da inscrição e uma mensagem de agradecimento.
function enviarEmail(ref, d) {
  const email = String(d.email || "").trim();
  if (!/^[^\s@<>"]+@[^\s@<>"]+\.[^\s@<>"]+$/.test(email) || email.length > 120) return;
  const nome = String(d.name || "").trim().slice(0, 100);
  const primeiro = nome.split(/\s+/)[0] || nome;
  const sim = (v) => String(v) === "Sim";
  const linhas = [
    ["Referência", ref],
    ["Nome", nome],
    ["Email", email],
    ["Telemóvel", String(d.phone || "").trim() || "—"],
    ["Idade", String(d.age || "").trim()],
    ["Igreja / comunidade", String(d.church || "").trim() || "—"],
    ["Almoço de sábado (5 €)", sim(d.lunch) ? "Sim, quero reservar" : "Não"],
    ["Celebração e Encerramento Domingo", sim(d.sunday) ? "Sim, quero participar" : "Não"],
    ["Observações", String(d.notes || "").trim() || "—"],
  ].map(([k, v]) => [k, v.slice(0, 500)]);

  const agradecimento =
    "Caro " + primeiro + ",\n\n" +
    "Obrigado por te inscreveres na conferência [re]constrói. A tua presença é uma bênção para nós. " +
    "Acreditamos que, quando os homens se reúnem para buscar a Deus, se fortalecem os lares, as famílias e as gerações que vêm depois. " +
    "\"Se o Senhor não edificar a casa, em vão trabalham os que a edificam.\" (Salmo 127:1)\n\n" +
    "Vem de coração aberto: vamos [re]construir juntos.";

  const evento = "28 e 29 de Novembro de 2026 · AD Benfica\n" +
    "Sábado de manhã: 09:30 às 13:00\n" +
    "Sábado de tarde: 14:30 às 17:00\n" +
    "Domingo: 10:00 às 11:30\n" +
    "Onde: AD Benfica, " + MORADA + "\n" +
    MAPS;

  // Dados de pagamento: só aparecem quando a pessoa reservou almoço
  const almoco = sim(d.lunch);
  const pagamentoTxt = "Reservaste o almoço de sábado (Bifana do Trolha: bifana no pão, batatas, bebida e café) — custo 5 €.\n" +
    "Para garantires a refeição, faz o pagamento em avanço por transferência bancária:\n" +
    "IBAN: " + IBAN + "\n" +
    "Valor: 5 €\n" +
    "Descrição sugerida: RECONSTROI " + ref + "\n" +
    "Depois envia o comprovativo para " + EMAIL_COMPROVATIVO + ".\n" +
    "Nota: existe um limite de 100 refeições e só garantimos com comprovativo de pagamento.";

  const texto = agradecimento + "\n\n— O TEU REGISTO —\n" + linhas.map(([k, v]) => k + ": " + v).join("\n") +
    (almoco ? "\n\n— PAGAMENTO DO ALMOÇO —\n" + pagamentoTxt : "") +
    "\n\n— QUANDO E ONDE —\n" + evento +
    "\n\nGuarda este email: a referência " + ref + " identifica a tua inscrição.\n\nAté 28 de Novembro!\nEquipa [RE]CONSTRÓI · AD Benfica";

  const html =
    '<div style="font-family:Arial,Helvetica,sans-serif;max-width:560px;margin:0 auto;color:#222;line-height:1.55">' +
    '<div style="background:#1a1410;color:#fff;padding:22px 24px;border-radius:10px 10px 0 0"><div style="font-size:24px;font-weight:800"><span style="color:#f26b1d">[</span>re<span style="color:#f26b1d">]</span>constrói</div>' +
    '<div style="color:#f26b1d;font-size:14px;margin-top:2px">Conferência de Homens · 28 e 29 Nov 2026 · AD Benfica</div></div>' +
    '<div style="border:1px solid #e5ddd5;border-top:0;padding:24px;border-radius:0 0 10px 10px">' +
    '<p style="font-size:18px;margin:0 0 12px"><b>Caro ' + esc(primeiro) + ',</b></p>' +
    '<p>Obrigado por te inscreveres na conferência <b>[re]constrói</b>. A tua presença é uma bênção para nós. ' +
    'Acreditamos que, quando os homens se reúnem para buscar a Deus, se fortalecem os lares, as famílias e as gerações que vêm depois.</p>' +
    '<p style="border-left:4px solid #f26b1d;padding-left:12px;color:#555"><i>"Se o Senhor não edificar a casa, em vão trabalham os que a edificam."</i> — Salmo 127:1</p>' +
    '<p>Vem de coração aberto: vamos [re]construir juntos.</p>' +
    '<h3 style="margin:24px 0 8px;color:#f26b1d">O teu registo</h3>' +
    '<table style="border-collapse:collapse;width:100%;font-size:14px">' +
    linhas.map(([k, v]) => '<tr><td style="padding:6px 10px;border-bottom:1px solid #eee;color:#777;width:42%">' + esc(k) + '</td><td style="padding:6px 10px;border-bottom:1px solid #eee"><b>' + esc(v) + '</b></td></tr>').join("") +
    '</table>' +
    (almoco
      ? '<h3 style="margin:24px 0 8px;color:#f26b1d">Pagamento do almoço 🥪</h3>' +
        '<div style="background:#fff6ee;border:1px solid #f4cfae;border-radius:8px;padding:14px 16px;font-size:14px">' +
        '<p style="margin:0 0 8px">Reservaste o almoço de sábado (<b>Bifana do Trolha</b>: bifana no pão, batatas, bebida e café) — <b>custo 5 €</b>.</p>' +
        '<p style="margin:0 0 8px">Para garantires a refeição, faz o pagamento em avanço por transferência bancária:</p>' +
        '<p style="margin:0 0 8px">IBAN: <b style="font-size:15px;letter-spacing:.3px">' + esc(IBAN) + '</b><br>Valor: <b>5 €</b><br>Descrição sugerida: <b>RECONSTROI ' + esc(ref) + '</b></p>' +
        '<p style="margin:0 0 8px">Depois envia o comprovativo para <b>' + esc(EMAIL_COMPROVATIVO) + '</b>.</p>' +
        '<p style="margin:0;font-size:13px;color:#777"><i>Nota: existe um limite de 100 refeições e só garantimos com comprovativo de pagamento.</i></p>' +
        '</div>'
      : '') +
    '<h3 style="margin:24px 0 8px;color:#f26b1d">Quando e onde</h3>' +
    '<p style="margin:0">' + esc(evento.split("\nOnde:")[0]) + '</p>' +
    '<p style="margin:10px 0 0"><b>Onde:</b> AD Benfica<br><a href="' + esc(MAPS) + '" style="color:#f26b1d">' + esc(MORADA) + '</a></p>' +
    '<p style="margin-top:22px;font-size:13px;color:#777">Guarda este email: a referência <b>' + esc(ref) + '</b> identifica a tua inscrição.</p>' +
    '<p style="margin-top:18px"><b>Até 28 de Novembro!</b><br>Equipa [RE]CONSTRÓI · AD Benfica</p>' +
    '</div></div>';

  // Envio por SMTP através do Cloudflare Worker (rota /email). Propriedade do script necessária
  // (Definições do projeto → Propriedades do script):  EMAIL_SECRET = o mesmo valor do secret do Worker
  const props = PropertiesService.getScriptProperties();
  const segredo = props.getProperty("EMAIL_SECRET");
  if (!segredo) throw new Error("Falta EMAIL_SECRET nas propriedades do script.");
  // limite diário de segurança contra abuso do formulário
  const hoje = Utilities.formatDate(new Date(), "Europe/Lisbon", "yyyyMMdd");
  const [dia, n] = String(props.getProperty("EMAILS_DIA") || "").split(":");
  const enviados = dia === hoje ? Number(n) : 0;
  if (enviados >= LIMITE_EMAILS_DIA) throw new Error("Limite diário de emails atingido (" + LIMITE_EMAILS_DIA + ").");
  const resp = UrlFetchApp.fetch(WORKER_EMAIL, {
    method: "post",
    contentType: "application/json",
    headers: { "x-secret": segredo },
    muteHttpExceptions: true,
    payload: JSON.stringify({
      to: email,
      name: nome,
      subject: "RE-CONSTRÓI · A tua inscrição está confirmada (Ref. " + ref + ")",
      html: html,
      text: texto,
    }),
  });
  if (resp.getResponseCode() >= 300) throw new Error("Envio falhou " + resp.getResponseCode() + ": " + resp.getContentText().slice(0, 300));
  props.setProperty("EMAILS_DIA", hoje + ":" + (enviados + 1));
}

// Corre no editor ("testarEmail" → Executar): envia um email de exemplo para a tua própria conta.
function testarEmail() {
  const eu = Session.getEffectiveUser().getEmail();
  enviarEmail("TESTE0001", { name: "Hugo Oliveira", email: eu, phone: "", age: "40", church: "AD Benfica", notes: "Teste de email", sunday: "Sim", lunch: "Sim" });
  Logger.log("Email de teste enviado para " + eu + " (se não chegar, vê o erro em Execuções).");
}

function doGet() { return ContentService.createTextOutput("ok"); }


// ───────────────────────── Email "countdown" para os inscritos ─────────────────────────
// Usa o mesmo envio do email de confirmação (Cloudflare Worker /email, propriedade EMAIL_SECRET).
// 1) Teste: "enviarCountdownTeste" → Executar (envia só para a inscrição com a Ref. abaixo).
// 2) Todos: "enviarCountdownTodos" → Executar (um email por endereço; não repete quem já recebeu).
const COUNTDOWN_REF_TESTE = "E94UD4";
const COUNTDOWN_DATA = "2026-11-28";

function countdownFaltam() {
  const hoje = Utilities.formatDate(new Date(), "Europe/Lisbon", "yyyy-MM-dd");
  const dias = Math.round((Date.parse(COUNTDOWN_DATA + "T00:00:00Z") - Date.parse(hoje + "T00:00:00Z")) / 86400000);
  if (dias < 1) throw new Error("A conferência já começou: não há contagem decrescente para enviar.");
  return dias === 1 ? "Falta 1 dia" : "Faltam " + dias + " dias";
}

const COUNTDOWN_HTML = `<div style="margin:0;padding:0;background:#f4f1ec;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f4f1ec;">
<tr><td align="center" style="padding:12px 12px 24px 12px;">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:600px;background:#ffffff;border-radius:8px;overflow:hidden;font-family:Arial,Helvetica,sans-serif;color:#222222;font-size:16px;line-height:1.55;">

<!-- Banner -->
<tr><td style="padding:0;background:#14100d;">
<a href="https://hugofao.github.io/reconstroi-conferencia/#programa" style="text-decoration:none;">
<img src="https://hugofao.github.io/reconstroi-conferencia/assets/banner-email.jpg" width="600" alt="[RE]CONSTRÓI — Conferência de Homens · 28 e 29 de Novembro de 2026 · AD Benfica" style="display:block;width:100%;max-width:600px;height:auto;border:0;">
</a>
</td></tr>

<tr><td style="padding:28px 28px 8px 28px;">
<p style="margin:0 0 16px 0;">Olá {{NOME}},</p>
<p style="margin:0 0 16px 0;font-size:20px;font-weight:bold;">{{FALTAM}} para a Conferência de Homens [RE]CONSTRÓI!</p>
<p style="margin:0 0 16px 0;">Por estes dias está tudo a ser construído para vivermos juntos um tempo excelente. Os andaimes já estão montados, as fundações estão a ser preparadas e cada detalhe está a ser pensado para ti.</p>
<!-- Aviso de obra com o versículo lema -->
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:4px 0 22px 0;border:3px solid #14100d;border-radius:6px;overflow:hidden;">
<tr><td style="background:#f26a1b;padding:8px 16px;font-size:13px;font-weight:800;letter-spacing:3px;color:#14100d;text-align:center;">⚠ AVISO DE OBRA ⚠</td></tr>
<tr><td style="background:#14100d;padding:18px 20px;color:#f4ece4;font-size:14px;line-height:1.7;">
<span style="color:#b9aa9a;">Obra:</span> <strong>[RE]CONSTRÓI · Conferência de Homens</strong><br>
<span style="color:#b9aa9a;">Dono da obra:</span> <strong>O Senhor</strong><br>
<span style="color:#b9aa9a;">Licença de construção:</span> <strong>Salmo 127:1</strong>
<p style="margin:14px 0 4px 0;font-size:18px;line-height:1.45;font-style:italic;color:#ffffff;">“Se o Senhor não edificar a casa, em vão trabalham os que a edificam.”</p>
</td></tr>
</table>
<p style="margin:0 0 16px 0;">Por isso, antes de pegarmos nos tijolos, entregamos a planta a Quem sabe construir. Vem com o coração aberto.</p>
<p style="margin:0 0 16px 0;">
📅 <strong>Sábado, 28 de novembro</strong>, das 09:30 às 17:00<br>
📍 <strong>AD Benfica</strong><br>
⛪ <strong>Domingo, 29 de novembro</strong>: Celebração e Encerramento
</p>
<p style="margin:0 0 20px 0;">🌐 <a href="https://hugofao.github.io/reconstroi-conferencia/#programa" style="color:#f26a1b;font-weight:bold;">Consulta aqui o programa completo</a></p>
<p style="margin:0 0 6px 0;"><strong>🍽️ Ainda há almoços disponíveis</strong></p>
<p style="margin:0 0 16px 0;">Se ainda não reservaste, responde a este e-mail a dizer que queres reservar.</p>
<p style="margin:0 0 16px 0;">Traz um amigo ou familiar e vem fazer a obra em equipa.</p>
<p style="margin:0 0 24px 0;">Até sábado!<br><strong>A equipa [RE]CONSTRÓI</strong></p>
</td></tr>
</table>
</td></tr>
</table></div>`;

const COUNTDOWN_TEXT = `Olá {{NOME}},

{{FALTAM}} para a Conferência de Homens [RE]CONSTRÓI!

Por estes dias está tudo a ser construído para vivermos juntos um tempo excelente. Os andaimes já estão montados, as fundações estão a ser preparadas e cada detalhe está a ser pensado para ti.

⚠ AVISO DE OBRA ⚠
Obra: [RE]CONSTRÓI · Conferência de Homens
Dono da obra: O Senhor
Licença de construção: Salmo 127:1
"Se o Senhor não edificar a casa, em vão trabalham os que a edificam."

Por isso, antes de pegarmos nos tijolos, entregamos a planta a Quem sabe construir. Vem com o coração aberto.

📅 Sábado, 28 de novembro, das 09:30 às 17:00
📍 AD Benfica
⛪ Domingo, 29 de novembro: Celebração e Encerramento

🌐 Programa completo: https://hugofao.github.io/reconstroi-conferencia/#programa

🍽️ Ainda há almoços disponíveis
Se ainda não reservaste, responde a este e-mail a dizer que queres reservar.

Traz um amigo ou familiar e vem fazer a obra em equipa.

Até sábado!
A equipa [RE]CONSTRÓI`;

function enviarCountdownPara(email, nome) {
  const faltam = countdownFaltam();
  const primeiro = String(nome || "").trim().split(/\s+/)[0].slice(0, 40);
  const preencher = (t, html) => t.split("{{FALTAM}}").join(faltam)
    .split(primeiro ? "{{NOME}}" : " {{NOME}}").join(primeiro ? (html ? esc(primeiro) : primeiro) : "");
  const props = PropertiesService.getScriptProperties();
  const segredo = props.getProperty("EMAIL_SECRET");
  if (!segredo) throw new Error("Falta EMAIL_SECRET nas propriedades do script.");
  const hoje = Utilities.formatDate(new Date(), "Europe/Lisbon", "yyyyMMdd");
  const [dia, n] = String(props.getProperty("EMAILS_DIA") || "").split(":");
  const enviados = dia === hoje ? Number(n) : 0;
  if (enviados >= LIMITE_EMAILS_DIA) throw new Error("Limite diário de emails atingido (" + LIMITE_EMAILS_DIA + ").");
  const resp = UrlFetchApp.fetch(WORKER_EMAIL, {
    method: "post",
    contentType: "application/json",
    headers: { "x-secret": segredo },
    muteHttpExceptions: true,
    payload: JSON.stringify({
      to: email,
      name: nome,
      subject: "[RE] CONSTRÓI - " + faltam + " - A obra está quase a começar",
      html: preencher(COUNTDOWN_HTML, true),
      text: preencher(COUNTDOWN_TEXT, false),
    }),
  });
  if (resp.getResponseCode() >= 300) throw new Error("Envio falhou para " + email + " (" + resp.getResponseCode() + "): " + resp.getContentText().slice(0, 300));
  props.setProperty("EMAILS_DIA", hoje + ":" + (enviados + 1));
}

function linhasInscritos() {
  const sh = folha().getSheetByName(ABA);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .map((l) => ({ ref: String(l[0]).trim().toUpperCase(), nome: String(l[2]).trim(), email: String(l[3]).trim() }))
    .filter((l) => /^[^\s@<>"]+@[^\s@<>"]+\.[^\s@<>"]+$/.test(l.email));
}

function enviarCountdownTeste() {
  const l = linhasInscritos().find((x) => x.ref === COUNTDOWN_REF_TESTE);
  if (!l) throw new Error("Não encontrei nenhuma inscrição com a Ref. " + COUNTDOWN_REF_TESTE + " e um email válido.");
  enviarCountdownPara(l.email, l.nome);
  Logger.log("Email de teste enviado para " + l.nome + " <" + l.email + "> (Ref. " + l.ref + ").");
}

function enviarCountdownTodos() {
  const props = PropertiesService.getScriptProperties();
  const chave = "COUNTDOWN_ENVIADOS_" + Utilities.formatDate(new Date(), "Europe/Lisbon", "yyyyMMdd");
  const ja = new Set(String(props.getProperty(chave) || "").split("\n").filter(String));
  let ok = 0, falhas = [];
  const vistos = new Set();
  for (const l of linhasInscritos()) {
    const mail = l.email.toLowerCase();
    if (vistos.has(mail) || ja.has(mail)) continue;
    vistos.add(mail);
    try {
      enviarCountdownPara(l.email, l.nome);
      ja.add(mail); ok++;
      props.setProperty(chave, Array.from(ja).join("\n"));
      Utilities.sleep(1500);
    } catch (err) {
      falhas.push(l.email + ": " + err);
      if (String(err).indexOf("Limite diário") !== -1) break;
    }
  }
  Logger.log("Enviados agora: " + ok + ". Já tinham recebido hoje: " + (ja.size - ok) + "." + (falhas.length ? "\nFalhas:\n" + falhas.join("\n") : ""));
}
