function generateTicketsInSlides() {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet1'); // Replace with your sheet name
    const rows = sheet.getDataRange().getValues(); // Fetch data from the sheet
    const slideTemplateId = '1aDIsSTjW4t7xC-J1woZdxJaiSPK8HJgLMxxY9GD_E3A'; // Replace with your Google Slides template ID
    const folderId = '1Z3T-kOE_VwH_jzcydofcrmaOy9ey5DEJ'; // Replace with your output folder ID
    const folder = DriveApp.getFolderById(folderId);
    const templateSlides = DriveApp.getFileById(slideTemplateId);

    for (let i = 1; i < rows.length; i++) {
        const [
          serial, fullName, email, phone, gender, age, numPeople, numSingle, numMales, numFemales, 
          ticketOption, safari, groupMembers, notes, hearAbout, totalCost, paymentMethod, instapayId, 
          bankTransfer, media, approve, , , pdfLink // Column 23 (PDF link) is indexed as 22 in the array
        ] = rows[i];

        // Skip rows where column 23 (PDF link) is already filled
        if (pdfLink && pdfLink.trim() !== '') {
            Logger.log(`Row ${i + 1} already has a PDF link. Skipping.`);
            continue;
        }

        if (approve !== true) {
            continue; // Skip rows where 'approve' is not TRUE
        }

        if (!serial || serial.trim() === '') {
            console.error(`Invalid serial at row ${i + 1}: "${serial}"`);
            continue;
        }

        const qrCodeUrl = "https://api.qrserver.com/v1/create-qr-code/?data=" + encodeURIComponent(serial) + "&size=150x150";

        let image;
        try {
            const response = UrlFetchApp.fetch(qrCodeUrl, { muteHttpExceptions: true });
            if (response.getResponseCode() !== 200) {
                console.error(`Error fetching QR code for serial "${serial}": ${response.getContentText()}`);
                continue;
            }
            image = response.getBlob();
        } catch (e) {
            console.error(`Failed to fetch QR code for serial "${serial}": ${e.message}`);
            continue;
        }

        // Create a temporary copy of the template for this ticket
        const tempCopy = templateSlides.makeCopy('Temporary_Presentation', folder);
        const presentation = SlidesApp.openById(tempCopy.getId());

        // Duplicate the first slide and customize it
        const slide = presentation.getSlides()[0].duplicate();
        slide.replaceAllText('{{NAME}}', fullName);
        slide.replaceAllText('{{Type}}', ticketOption);

        // Insert QR Code
        slide.insertImage(image).setWidth(110).setHeight(110).setLeft(133).setTop(170);

        // Remove the original slide (template slide)
        presentation.getSlides()[0].remove(); // Ensure only the template slide is removed

        // Save the presentation before exporting it
        presentation.saveAndClose();

        // Export this ticket as a PDF using DriveApp
        const pdfFile = DriveApp.getFileById(tempCopy.getId()).getAs(MimeType.PDF);
        const pdf = folder.createFile(pdfFile).setName(`Ticket_${serial}.pdf`);

        // Make the file publicly accessible
        pdf.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

        // Add public PDF link to column 23 (W)
        sheet.getRange(i + 1, 23).setValue(pdf.getUrl()); // Set the link to column W

        // Delete the temporary presentation file after exporting as PDF
        DriveApp.getFileById(tempCopy.getId()).setTrashed(true);
    }
    
    Logger.log('Tickets have been generated, saved as separate PDFs in your Drive folder, and shared publicly.');

    sendWhatsAppLinks();
}
