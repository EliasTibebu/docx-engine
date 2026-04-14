import { promises as fs } from 'node:fs';
import path from 'node:path';
import { DocxTemplateEngine } from './docx-template-engine.js';

async function main(): Promise<void> {
  const engine = new DocxTemplateEngine();
  const templatePath = path.resolve('templates/tender-template.docx');
  const annexPath = path.resolve('templates/technical-specification.docx');
  const outputPath = path.resolve('out/tender-generated.docx');

  const template = await fs.readFile(templatePath);

  const context = {
    sys: {
      submissionDeadline: '2026-04-25 10:00 AM',
      openingDate: '2026-04-25 10:30 AM',
      bidSecurityRequired: true,
      bidSecurityAmount: '500,000 ETB',
      currency: 'ETB',
    },
    pe: {
      BDS_10_2: 'A pre-bid meeting will be held at FPPA Hall, Addis Ababa.',
      SCC_5_1: 'Delivery shall be completed within 45 calendar days after contract signature.',
    },
    lots: [
      { number: 1, title: 'Desktop Computers', budget: '2,000,000 ETB' },
      { number: 2, title: 'Printers', budget: '500,000 ETB' },
    ],
  };

  const result = await engine.render(template, context, {
    failOnMissing: true,
    insertDocs: {
      technicalSpec: annexPath,
    },
  });

  await fs.mkdir(path.dirname(outputPath), { recursive: true });
  await fs.writeFile(outputPath, result);

  const validation = await engine.validate(template, context, {
    insertDocs: {
      technicalSpec: annexPath,
    },
  });
  console.log(JSON.stringify(validation, null, 2));
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
