function sendWhatsAppLinks() {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet1');
    const rows = sheet.getDataRange().getValues();

    for (let i = 1; i < rows.length; i++) {
        const [
            serial, fullName, email, phone, gender, age, numPeople, numSingle, numMales, numFemales,
            ticketOption, safari, groupMembers, notes, hearAbout, totalCost, paymentMethod, instapayId,
            bankTransfer, media, approve, checkin, ticketLink, whatsappLink
        ] = rows[i];

        // 1. Skip if Ticket Link (column 23) is empty
        if (!ticketLink || ticketLink.trim() === '') {
            Logger.log(`Skipping row ${i + 1}: Ticket Link in column 23 is empty.`);
            continue;
        }

        // 2. Skip if WhatsApp Link (column 24) is already filled
        if (whatsappLink && whatsappLink.trim() !== '') {
            Logger.log(`Skipping row ${i + 1}: WhatsApp Link in column 24 already exists.`);
            continue;
        }

        // 3. Ensure phone number starts with +20
        const formattedPhone = phone.startsWith('+20') ? phone : `+20${phone.replace(/[^0-9]/g, '')}`;

        // 4. Generate a personalized WhatsApp message
        const eventDate = '31/12'; // Replace with your event date
        const shortLink = ticketLink.split('?')[0]; // Shorten link before query params
        const message = `*Hello ${fullName},*\n\nWe are thrilled to invite you to our event on *${eventDate}* .\n\nYour ticket is ready! Click here to view it: ${shortLink}.\n\n_We can't wait to see you there!`;
        const encodedMessage = encodeURIComponent(message);

        // 5. Generate WhatsApp link
        const waLink = `https://wa.me/${formattedPhone}?text=${encodedMessage}`;

        // 6. Insert the hyperlink into column 24
        const cell = sheet.getRange(i + 1, 24); // Column 24 for WhatsApp link
        cell.setValue(`=HYPERLINK("${waLink}", "Send WhatsApp")`)
            .setFontColor('#0000EE')
            .setFontStyle('italic')
            .setFontSize(10); // Format the hyperlink

        Logger.log(`WhatsApp link added for row ${i + 1}`);
    }
    Logger.log('WhatsApp links generated successfully.');
}
