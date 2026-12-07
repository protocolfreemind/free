// === CONFIGURE SEUS LINKS AQUI ===
const LINK_DIA_2 = "https://SEU-USUARIO.github.io/SEU-REPO/d2-trance.html";
const LINK_DIA_3 = "https://SEU-USUARIO.github.io/SEU-REPO/d3-trailer.html";
const LINK_STRIPE = "https://buy.stripe.com/9B64gB9Zm10MdiVa2M8k800";
const NOME_REMETENTE = "Free Mind Protocol";

// Mantido como false para rodar enxuto (1 e-mail/dia) e proteger a cota gratuita do Gmail
const ATIVAR_MOTIVACIONAIS = false;

// Recebe o e-mail enviado pelo formulário da Página 1 (index.html)
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    if (!e || !e.parameter || !e.parameter.email) {
      return ContentService.createTextOutput("INVALID");
    }

    const email = String(e.parameter.email).trim().toLowerCase();
    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    if (!emailRegex.test(email)) {
      return ContentService.createTextOutput("INVALID");
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

    // Cria cabeçalho automaticamente se a planilha estiver vazia (8 colunas)
    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        "Email",
        "DataCadastro",
        "MotDia1",
        "Dia2Enviado",
        "MotDia2",
        "Dia3Enviado",
        "MotDia3",
        "Dia4Enviado"
      ]);
    }

    // Evita duplicar o mesmo e-mail
    const dados = sheet.getDataRange().getValues();
    for (let i = 1; i < dados.length; i++) {
      if (String(dados[i][0]).trim().toLowerCase() === email) {
        return ContentService.createTextOutput("EXISTS");
      }
    }

    sheet.appendRow([email, new Date(), "NO", "NO", "NO", "NO", "NO", "NO"]);
    return ContentService.createTextOutput("OK");
  } catch (err) {
    return ContentService.createTextOutput("ERROR");
  } finally {
    lock.releaseLock();
  }
}

// Roda de hora em hora via Acionador (Trigger) para enviar os desbloqueios no tempo exato
function enviarEmailsDiarios() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  if (sheet.getLastRow() < 2) return;

  const dados = sheet.getDataRange().getValues();
  const agoraDate = new Date();
  const agora = agoraDate.getTime();

  // Horário atual em Nova York (EUA) caso os motivacionais sejam ativados no futuro
  const horaNY = Number(Utilities.formatDate(agoraDate, "America/New_York", "H"));
  const janelaDiurnaEUA = (horaNY >= 8 && horaNY <= 21);

  for (let i = 1; i < dados.length; i++) {
    // Interrompe com segurança se a cota diária do Gmail acabar
    if (MailApp.getRemainingDailyQuota() <= 1) break;

    const email = String(dados[i][0] || "").trim();
    const dataCadastro = new Date(dados[i][1]).getTime();
    const mot1 = String(dados[i][2] || "").trim().toUpperCase();
    const dia2 = String(dados[i][3] || "").trim().toUpperCase();
    const mot2 = String(dados[i][4] || "").trim().toUpperCase();
    const dia3 = String(dados[i][5] || "").trim().toUpperCase();
    const mot3 = String(dados[i][6] || "").trim().toUpperCase();
    const dia4 = String(dados[i][7] || "").trim().toUpperCase();

    if (!email || isNaN(dataCadastro)) continue;

    const horasPassadas = (agora - dataCadastro) / (1000 * 60 * 60);

    // 1) Motivacional Dia 1 (opcional)
    if (ATIVAR_MOTIVACIONAIS && janelaDiurnaEUA && horasPassadas >= 6 && horasPassadas < 22 && mot1 !== "YES") {
      MailApp.sendEmail({
        to: email,
        name: NOME_REMETENTE,
        subject: "Stay sharp on Day 1 — Day 2 unlocks soon",
        body:
          "Hey,\n\n" +
          "Quick check-in: stay firm on Day 1.\n\n" +
          "Every time you swipe past visual bait in under half a second today, you starve the algorithm of data. Remember—don't fight the urge, just swap the screen for something real.\n\n" +
          "Your private Day 2 link unlocks automatically when your 24-hour clock hits zero.\n\n" +
          "— Free Mind Protocol"
      });
      sheet.getRange(i + 1, 3).setValue("YES");
      continue;
    }

    // 2) 24h -> Libera Dia 2
    if (horasPassadas >= 24 && dia2 !== "YES") {
      MailApp.sendEmail({
        to: email,
        name: NOME_REMETENTE,
        subject: "Level 2 unlocked: Why fighting urges backfires",
        body:
          "Hey,\n\n" +
          "Your 24 hours are up—and if you felt even a slight itch to peek early, that's proof your brain is rewiring.\n\n" +
          "Yesterday you blinded the algorithm. Today goes deeper: why fighting cravings in your head makes them 2x stronger—plus the 60-second nervous-system reset that drops tension on command.\n\n" +
          "Open Day 2 here:\n" + LINK_DIA_2 + "\n\n" +
          "— Free Mind Protocol"
      });
      sheet.getRange(i + 1, 4).setValue("YES");
      continue;
    }

    // 3) Motivacional Dia 2 (opcional)
    if (ATIVAR_MOTIVACIONAIS && janelaDiurnaEUA && horasPassadas >= 30 && horasPassadas < 46 && mot2 !== "YES") {
      MailApp.sendEmail({
        to: email,
        name: NOME_REMETENTE,
        subject: "Hold the line on Day 2 — Day 3 is almost here",
        body:
          "Hey,\n\n" +
          "You're building real momentum.\n\n" +
          "If restlessness hits today, don't negotiate with it: name it out loud in the third person, take 5 physiological sighs, and move your body for 3 minutes.\n\n" +
          "Day 3—the turning point of the reset—unlocks in your inbox soon.\n\n" +
          "— Free Mind Protocol"
      });
      sheet.getRange(i + 1, 5).setValue("YES");
      continue;
    }

    // 4) 48h -> Libera Dia 3
    if (horasPassadas >= 48 && dia3 !== "YES") {
      MailApp.sendEmail({
        to: email,
        name: NOME_REMETENTE,
        subject: "Day 3 is live: The illusion that keeps pulling you back",
        body:
          "Hey,\n\n" +
          "Today is the turning point of the 3-day reset.\n\n" +
          "You'll see the neuroscience behind why one more click never satisfies you (the Coolidge Effect), learn the 10-second mental fast-forward that kills the urge before you tap, and see what to prepare for starting tomorrow on Day 4.\n\n" +
          "Open Day 3 here:\n" + LINK_DIA_3 + "\n\n" +
          "— Free Mind Protocol"
      });
      sheet.getRange(i + 1, 6).setValue("YES");
      continue;
    }

    // 5) Motivacional Dia 3 (opcional)
    if (ATIVAR_MOTIVACIONAIS && janelaDiurnaEUA && horasPassadas >= 54 && horasPassadas < 70 && mot3 !== "YES") {
      MailApp.sendEmail({
        to: email,
        name: NOME_REMETENTE,
        subject: "Day 3 check-in: Don't hand tonight back to the algorithm",
        body:
          "Hey,\n\n" +
          "Quick reminder before tonight hits: charge your phone outside your bedroom and enjoy your 10-minute offline win.\n\n" +
          "Tomorrow is when the Day 4 Negotiator usually shows up. Ready to unlock the full Day 4–30 Interactive System + Live Craving Navigator + Clickable 16-Chapter PDF?\n" +
          LINK_STRIPE + "\n\n" +
          "— Free Mind Protocol"
      });
      sheet.getRange(i + 1, 7).setValue("YES");
      continue;
    }

    // 6) 72h -> Resgate do Dia 4 ($19.90)
    if (horasPassadas >= 72 && dia4 !== "YES") {
      MailApp.sendEmail({
        to: email,
        name: NOME_REMETENTE,
        subject: "Watch out for the voice today (Day 4)",
        body:
          "Hey,\n\n" +
          "Right around Day 4, a quiet, rational-sounding voice usually shows up:\n" +
          "\"You proved you can stop. Just 5 minutes won't ruin anything.\"\n\n" +
          "That's not logic—that's your dopamine system negotiating to get its old supply back.\n\n" +
          "More than 800 people are using the full Day 4–30 Interactive Reset System—including the 24/7 Live Craving Navigator (tap what you feel anytime an urge hits) plus the complete 16-chapter clickable PDF for offline access.\n\n" +
          "You already built real momentum over the last 3 days. Don't hand it back to the algorithm tonight.\n\n" +
          "Continue to Day 4 here ($19.90 one-time • discreet billing • 7-day guarantee):\n" +
          LINK_STRIPE + "\n\n" +
          "— Free Mind Protocol"
      });
      sheet.getRange(i + 1, 8).setValue("YES");
    }
  }
}