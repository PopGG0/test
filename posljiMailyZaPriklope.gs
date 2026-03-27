function posljiMailyZaPriklope() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  // Stolpci:
  // A = Ime
  // B = Email
  // C = Datum_priklopa
  // D = Paket
  // E = Poslano
  // F = Opombe

  for (let i = 1; i < data.length; i++) {
    const ime = data[i][0];
    const email = data[i][1];
    const datumPriklopa = data[i][2];
    const paket = data[i][3];
    const poslano = data[i][4];

    // Če ni emaila ali datuma, preskoči
    if (!email || !datumPriklopa) continue;

    // Če je že poslano, preskoči
    if (String(poslano).toUpperCase() === "DA") continue;

    let rowDate = new Date(datumPriklopa);
    rowDate.setHours(0, 0, 0, 0);

    // Če je datum priklopa danes
    if (rowDate.getTime() === today.getTime()) {
      const subject = `Dobrodošli v T-2, ${ime} – vaš paket ${paket}`;

      const plainBody = `Pozdravljeni ${ime},

dobrodošli v T-2 in hvala za zaupanje.

Upam, da vam priklop deluje brez težav in da ste z novo storitvijo zadovoljni.

Vaš paket: ${paket}

Rad bi vas samo na hitro obvestil še o eni super ugodnosti, ki jo ima T-2:

T-2 referral program – priporočite prijatelja in prejmete 100 € dobroimetja

Če se preko vas na T-2 priklopi prijatelj, sorodnik ali znanec, prejmete kar 100 € dobroimetja.

Kako deluje:
- vi priporočite T-2 prijatelju
- prijatelj se priklopi preko mene
- vi prejmete 100 € dobroimetja

Ni omejitve, koliko ljudi lahko povabite.
Za vsakega novega priklopa prejmete 100 € dobroimetja.

Če poznate koga, ki razmišlja o menjavi operaterja ali ureja nov priklop, mi samo pošljite kontakt ali naj me pokliče direktno.

📞 064 281 721

Vedno z veseljem preverim, kaj se da urediti in pripravim najboljšo možno ponudbo.

Lep pozdrav,
Jan Pohorec
📞 064 281 721`;

      const htmlBody = `
        <div style="font-family: Arial, sans-serif; font-size: 15px; line-height: 1.6; color: #222;">
          <p>Pozdravljeni <strong>${ime}</strong>,</p>

          <p>dobrodošli v <strong>T-2</strong> in hvala za zaupanje </p>

          <p>Upam, da vam priklop deluje brez težav in da ste z novo storitvijo zadovoljni.</p>

          <p>Vaš paket: <strong>${paket}</strong></p>

          <p>Rad bi vas samo na hitro obvestil še o eni super ugodnosti, ki jo ima T-2:</p>

          <h2 style="font-size: 20px; margin-top: 24px; margin-bottom: 12px;">
            T-2 referral program – priporočite prijatelja in prejmete 100 € dobroimetja
          </h2>

          <p>Če se preko vas na T-2 priklopi prijatelj, sorodnik ali znanec, <strong>prejmete kar 100 € dobroimetja</strong>.</p>

          <h3 style="font-size: 17px; margin-top: 20px; margin-bottom: 10px;">Kako deluje:</h3>

          <ul>
            <li>vi priporočite T-2 prijatelju</li>
            <li>prijatelj se priklopi preko mene</li>
            <li>vi prejmete <strong>100 € dobroimetja</strong></li>
          </ul>

          <p>✅ <strong>Ni omejitve</strong>, koliko ljudi lahko povabite<br>
          ✅ Za <strong>vsakega novega priklopa</strong> prejmete <strong>100 € dobroimetja</strong></p>

          <p>Če poznate koga, ki razmišlja o menjavi operaterja ali ureja nov priklop, mi samo pošljite kontakt ali naj me pokliče direktno.</p>

          <p style="font-size: 20px; font-weight: bold; margin: 20px 0;"> 064 281 721</p>

          <p>Vedno z veseljem preverim, kaj se da urediti in pripravim najboljšo možno ponudbo.</p>

          <p>Lep pozdrav,<br>
          <strong>Jan Pohorec</strong></p>

        </div>
      `;

      try {
        GmailApp.sendEmail(email, subject, plainBody, {
          htmlBody: htmlBody
        });

        // Označi kot poslano
        sheet.getRange(i + 1, 5).setValue("DA");

        // Zapiše opombo
        sheet.getRange(i + 1, 6).setValue("Mail poslan: " + new Date());
      } catch (error) {
        sheet.getRange(i + 1, 6).setValue("NAPAKA: " + error.message);
      }
    }
  }
}
