const path = require('path');
const fs = require('fs');
const XLSX = require('xlsx');
const { PDFDocument, rgb, StandardFonts } = require('pdf-lib');

module.exports = async (req, res) => {
    // Garantir que a requisição seja POST
    if (req.method !== 'POST') {
        res.setHeader('Allow', ['POST']);
        return res.status(405).end(`Método ${req.method} não permitido`);
    }

    // Coletar os módulos selecionados (suporta um ou múltiplos módulos)
    let modulosDesejados = req.body.modulo || [];
    if (!Array.isArray(modulosDesejados)) {
        modulosDesejados = [modulosDesejados];
    }

    if (modulosDesejados.length === 0) {
        return res.status(400).send('Erro: selecione pelo menos um módulo antes de avançar!');
    }

    // Caminho da planilha na raiz do projeto
    const filePath = path.join(process.cwd(), 'matriz_cfp.xlsx');
    if (!fs.existsSync(filePath)) {
        return res.status(500).send("Erro Crítico: A planilha 'matriz_cfp.xlsx' não foi encontrada.");
    }

    // Ler dados do Excel
    const workbook = XLSX.readFile(filePath);
    const sheetName = workbook.SheetNames[0];
    const datasheet = workbook.Sheets[sheetName];
    const dadosbrutos = XLSX.utils.sheet_to_json(datasheet);

    // Filtrar linhas com base no módulo da coluna G ('Módulo')
    const dadosFiltrados = dadosbrutos.filter(row => modulosDesejados.includes(row['Módulo']));

    if (dadosFiltrados.length === 0) {
        return res.status(404).send('Nenhum dado encontrado para os módulos selecionados.');
    }

    // Criar o documento PDF do zero
    const pdfDoc = await PDFDocument.create();
    const fontHelvetica = await pdfDoc.embedFont(StandardFonts.Helvetica);
    const fontHelveticaBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);

    // Configurações de layout
    const margin = 30;
    const pageWith = 612; // Padrão Letter
    let pageHeight = 792;
    let page = pdfDoc.addPage([pageWith, pageHeight]);
    let y = pageHeight - 50;

    // Cores da marca
    const corLaranja = rgb(0.88, 0.53, 0.26); // #e28743
    const corMarinho = rgb(0.07, 0.09, 0.20); // #131732
    const corCinzaBorda = rgb(0.80, 0.83, 0.88); // #cbd5e1

    // 1. Escrever Cabeçalho
    page.drawText('CFP® — CRONOGRAMA CUSTOMIZADO', { x: margin, y: y, size: 18, font: fontHelveticaBold, color: corLaranja });
    y -= 18;
    page.drawText(`Módulos Selecionados: ${modulosDesejados.join(', ')}`, { x: margin, y: y, size: 10, font: fontHelveticaBold, color: rgb(0.11, 0.22, 0.54) });
    y -= 25;

    // 2. Desenhar o cabeçalho da tabela
    page.drawRectangle({ x: margin, y: y - 15, width: pageWith - (margin * 2), height: 20, color: corMarinho });
    page.drawText('Código', { x: margin + 10, y: y - 10, size: 9, font: fontHelveticaBold, color: rgb(1,1,1) });
    page.drawText('Check', { x: margin + 100, y: y - 10, size: 9, font: fontHelveticaBold, color: rgb(1,1,1) });
    page.drawText('Conteúdo da Aula', { x: margin + 150, y: y - 10, size: 9, font: fontHelveticaBold, color: rgb(1,1,1) });
    page.drawText('Check', { x: margin + 460, y: y - 10, size: 9, font: fontHelveticaBold, color: rgb(1,1,1) });
    page.drawText('Plataforma', { x: margin + 510, y: y - 10, size: 9, font: fontHelveticaBold, color: rgb(1,1,1) });
    y -= 15;

    // 3. Iterar e listar as linhas de conteúdo
    dadosFiltrados.forEach((row, index) => {
        // Nova página se estourar o limite vertical
        if (y < 40) {
            page = pdfDoc.addPage([pageWith, pageHeight]);
            y = pageHeight - 50;
        }

        // Fundo zebrado alternado
        if (index % 2 === 0) {
            page.drawRectangle({ x: margin, y: y - 18, width: pageWith - (margin * 2), height: 18, color: rgb(0.95, 0.96, 0.98) });
        }
        
        // Linha de grade inferior
        page.drawLine({ start: { x: margin, y: y - 18 }, end: { x: pageWith - margin, y: y - 18 }, strokeWidth: 0.5, color: corCinzaBorda });

        // Textos das colunas
        const codText = String(row['Código da Aula'] || '-');
        const aulaText = String(row['Aula'] || '-').substring(0, 55); // Corta o texto se for longo demais

        page.drawText(codText, { x: margin + 5, y: y - 13, size: 8, font: fontHelvetica, color: corMarinho });
        page.drawText(aulaText, { x: margin + 150, y: y - 13, size: 8, font: fontHelvetica, color: corMarinho });

        // Desenhar Caixinhas de Check Duplo (⬜)
        page.drawRectangle({ x: margin + 110, y: y - 14, width: 10, height: 10, borderColor: corMarinho, borderWidth: 1 });
        page.drawRectangle({ x: margin + 470, y: y - 14, width: 10, height: 10, borderColor: corMarinho, borderWidth: 1 });

        // Link da Plataforma
        if (row['Link Plataforma']) {
            page.drawText('Link Aula', { x: margin + 510, y: y - 13, size: 8, font: fontHelvetica, color: rgb(0.11, 0.30, 0.85) });
        } else {
            page.drawText('-', { x: margin + 515, y: y - 13, size: 8, font: fontHelvetica, color: corMarinho });
        }

        y -= 18;
    });

    // Compilar os bytes do PDF finalizado
    const pdfBytes = await pdfDoc.save();

    // Responder entregando o arquivo para download no navegador
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', 'attachment; filename=cronograma_customizado.pdf');
    res.status(200).send(Buffer.from(pdfBytes));
};