const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, BorderStyle, WidthType, ShadingType, UnderlineType,
  LevelFormat, Header, Footer, PageNumber
} = require('docx');
const { Resend } = require('resend');

const RECIPIENT = 'drjsdaesthetics@gmail.com';
const NAVY  = '1B3A6B';
const TEAL  = '1A7A8A';
const BLACK = '000000';

// ── Helpers ──────────────────────────────────────────────────────
function run(text, opts = {}) {
  return new TextRun({ text: String(text || ''), font: 'Arial', size: 20, color: BLACK, ...opts });
}
function bold(text, opts = {}) { return run(text, { bold: true, ...opts }); }
function italic(text, opts = {}) { return run(text, { italics: true, ...opts }); }

function para(children, opts = {}) {
  if (typeof children === 'string') children = [run(children)];
  return new Paragraph({ children, spacing: { after: 140 }, ...opts });
}
function blankLine() { return new Paragraph({ children: [run('')], spacing: { after: 80 } }); }

function sectionHeading(text) {
  return new Paragraph({
    children: [new TextRun({ text, font: 'Arial', size: 22, bold: true, color: NAVY,
      underline: { type: UnderlineType.SINGLE } })],
    spacing: { before: 280, after: 100 }
  });
}

function subHeading(text) {
  return new Paragraph({
    children: [new TextRun({ text, font: 'Arial', size: 20, bold: true, color: TEAL })],
    spacing: { before: 200, after: 80 }
  });
}

function numberedPara(text) {
  return new Paragraph({
    children: [run(text)],
    numbering: { reference: 'numbers', level: 0 },
    spacing: { after: 100 }
  });
}

function bulletPara(text) {
  return new Paragraph({
    children: [run(text)],
    numbering: { reference: 'bullets', level: 0 },
    spacing: { after: 80 }
  });
}

function signatureLine(label) {
  return new Paragraph({
    children: [
      run(`${label}  `),
      run('...............................................................................', { color: '888888' }),
      run('  Date  '),
      run('................................', { color: '888888' })
    ],
    spacing: { before: 240, after: 120 }
  });
}

function initialsLine(label) {
  return new Paragraph({
    children: [run(label + '  '), run('.....................', { color: '888888' })],
    spacing: { after: 80 }
  });
}

function feeRow(label, amount, isTotal = false) {
  const cb = { style: BorderStyle.SINGLE, size: 1, color: 'AABCCC' };
  const borders = { top: cb, bottom: cb, left: cb, right: cb };
  const bg = isTotal ? NAVY : 'F0F4F8';
  const textColor = isTotal ? 'FFFFFF' : BLACK;
  const sz = isTotal ? 22 : 20;
  return new TableRow({
    children: [
      new TableCell({
        borders, width: { size: 6500, type: WidthType.DXA },
        shading: { fill: bg, type: ShadingType.CLEAR },
        margins: { top: 60, bottom: 60, left: 120, right: 120 },
        children: [new Paragraph({ children: [new TextRun({ text: label, font: 'Arial', size: sz, bold: isTotal, color: textColor })] })]
      }),
      new TableCell({
        borders, width: { size: 2500, type: WidthType.DXA },
        shading: { fill: bg, type: ShadingType.CLEAR },
        margins: { top: 60, bottom: 60, left: 120, right: 120 },
        children: [new Paragraph({
          alignment: AlignmentType.RIGHT,
          children: [new TextRun({
            text: amount ? `£${parseFloat(amount).toLocaleString('en-GB')}` : '—',
            font: 'Arial', size: sz, bold: isTotal, color: isTotal ? 'C9A84C' : BLACK
          })]
        })]
      })
    ]
  });
}

// ── Letter builder ────────────────────────────────────────────────
function buildLetter(d) {
  const addrLines = (d.address || '').split(',').map(s => s.trim()).filter(Boolean);
  const fees = [d.ph1Fee, d.ph2Fee, d.ph3Fee, d.ph4Fee].map(f => parseFloat(f) || 0);
  const totalFee = fees.reduce((a, b) => a + b, 0);
  const sinusRisk = (d.sinusRisk || '').toLowerCase().startsWith('y');
  const boneGraft = (d.boneGraft || '').toLowerCase().startsWith('y');
  const animalOk  = (d.animalOk || 'Yes').toLowerCase().startsWith('y');
  const animalText = animalOk
    ? 'You confirmed you are happy for animal-derived materials to be used.'
    : 'Please note: you have indicated you do not wish animal-derived materials to be used. We will discuss alternatives before surgery.';

  const phases = [];
  if (d.ph1Desc) phases.push({ label: 'Treatment Phase 1 — Surgical Phase', desc: d.ph1Desc, fee: d.ph1Fee });
  if (d.ph2Desc) phases.push({ label: 'Treatment Phase 2 — Restorative Phase', desc: d.ph2Desc, fee: d.ph2Fee });
  if (d.ph3Desc) phases.push({ label: 'Treatment Phase 3', desc: d.ph3Desc, fee: d.ph3Fee });
  if (d.ph4Desc) phases.push({ label: 'Treatment Phase 4', desc: d.ph4Desc, fee: d.ph4Fee });

  const smokerFlag   = (d.smoker  || 'No').toLowerCase().startsWith('y') || (d.smoker||'').toLowerCase().startsWith('ex');
  const diabeticFlag = (d.diabetic|| 'No').toLowerCase().startsWith('y');
  const bruxistFlag  = (d.bruxist || 'No').toLowerCase().startsWith('y') || (d.bruxist||'').toLowerCase().startsWith('s');

  const doc = new Document({
    numbering: {
      config: [
        { reference: 'bullets', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•',
          alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
        { reference: 'numbers', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.',
          alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }
      ]
    },
    sections: [{
      properties: {
        page: { size: { width: 11906, height: 16838 }, margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 } }
      },
      headers: {
        default: new Header({ children: [
          new Paragraph({
            children: [
              new TextRun({ text: 'Parklands Dental Care', font: 'Arial', size: 18, bold: true, color: NAVY }),
              new TextRun({ text: '  ·  Private & Confidential', font: 'Arial', size: 16, color: '888888' })
            ],
            border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: TEAL, space: 1 } },
            spacing: { after: 60 }
          })
        ]})
      },
      footers: {
        default: new Footer({ children: [
          new Paragraph({
            children: [new TextRun({ text: 'Dr Jagdeep S Deogan  BDS MFDS MSc Rest Aest Dent PgDip Perio', font: 'Arial', size: 16, color: '888888' })],
            border: { top: { style: BorderStyle.SINGLE, size: 4, color: TEAL, space: 1 } },
            spacing: { before: 60 }
          })
        ]})
      },
      children: [
        para([bold(`Date: ${d.letterDate || ''}`)]),
        blankLine(),
        ...addrLines.map(line => para(line)),
        blankLine(),
        para([bold(`Dear ${d.patientName || ''}`)]),
        blankLine(),
        para('Following your initial implant consultation at Parklands Dental Care, please accept this letter as a summary of the discussions held at that visit. It outlines your possible treatment options together with a provisional treatment plan and estimate for your treatment at the practice.'),
        para('I was able to carry out a full clinical examination, take radiographs and a full clinical history from you. With the information gained I have formulated your possible treatment options.'),
        para(`At the site of ${d.implantSite || ''}, it was decided to ${(d.implantType || '').toLowerCase().includes('immediate') ? 'place a dental implant immediately following extraction' : 'place a dental implant at the ' + d.implantSite + ' position'}. ${d.alternatives ? 'Alternative options considered included: ' + d.alternatives + '.' : ''} You opted for the ${d.implantType || ''}.`),
        blankLine(),
        para('Any changes to the treatment plan detailed below would be discussed with you and amendments made where necessary prior to treatment being undertaken.'),
        para('This information is to help you make an informed decision about having implant treatment.'),
        para([run('You should take as much time as you wish to make your decision. You are encouraged to ask any questions and have these answered to your satisfaction '), bold('before'), run(' you give permission for treatment to be carried out.')]),
        blankLine(),
        para('Within this letter I have described your proposed dental implant treatment and the formal terms and conditions of my engagement. Please read it carefully and keep it in a safe place — this treatment is long-term and it can be difficult to remember exact details several months later. If anything is unclear, please contact us.'),
        blankLine(),
        para('It is important to remember that dental implant treatment is complicated dentistry involving surgery and complex restorative procedures. While every effort is made to provide treatment to the highest possible standard, complications can still occur in a small number of cases. At all times the clinicians and staff at Parklands Dental Care will put your welfare first.'),
        blankLine(),
        para('During implant treatment it is important you keep us informed of any changes to your general medical condition (including medication) and any other treatment you may be receiving. Failure to do so may adversely affect or delay your treatment.'),
        blankLine(),

        // Medical history section
        ...((d.medHistory && d.medHistory !== 'NAD') || d.medications !== 'None' ? [
          sectionHeading('Relevant Medical Information'),
          ...(d.medHistory ? [para([bold('Medical history: '), run(d.medHistory)])] : []),
          ...(d.medications ? [para([bold('Current medications: '), run(d.medications)])] : []),
          blankLine()
        ] : []),

        para([bold('Once you have read and understood the information, please sign, date and initial the individual areas of your plan.')]),
        blankLine(),

        // Treatment phases
        sectionHeading('Treatment Plan'),
        ...phases.flatMap(ph => [
          subHeading(ph.label),
          para(ph.desc),
          ...(ph.label.toLowerCase().includes('surgical') && boneGraft ? [
            new Paragraph({
              children: [new TextRun({
                text: `Bone Augmentation: It may be necessary to carry out a bone augmentation procedure at the time of implant placement. The preferred material at the practice is Bio-Oss (bovine origin). A collagen membrane of porcine origin will be used to protect the graft. ${animalText}`,
                font: 'Arial', size: 20, italics: true, color: '444444'
              })],
              spacing: { after: 140 }
            })
          ] : []),
          blankLine()
        ]),

        // Fee table
        sectionHeading('Cost Summary'),
        new Table({
          width: { size: 9000, type: WidthType.DXA },
          columnWidths: [6500, 2500],
          rows: [
            ...phases.map(ph => feeRow(ph.label, ph.fee)),
            feeRow('OVERALL COST OF TREATMENT', String(totalFee), true)
          ]
        }),
        blankLine(),
        para([italic('Any deposit will be applied to the final cost.')]),
        ...(d.deposit ? [para([bold('Deposit received: '), run(`£${parseFloat(d.deposit).toLocaleString('en-GB')}`)])] : []),
        blankLine(),

        // Complications
        sectionHeading('Possible Complications'),
        subHeading('Surgical Complications'),
        numberedPara('Pain, swelling and bruising may occur after surgery and normally lasts approximately one week.'),
        numberedPara('Sutures will be placed during surgery and may or may not be dissolving. Non-dissolving sutures require removal approximately one to two weeks post-surgery.'),
        numberedPara('It may be difficult opening your mouth and eating in this area for up to one week.'),
        numberedPara('You may be unable to wear a denture in the area for at least one week.'),
        numberedPara('Failure of implant placement or bone augmentation is possible. If this occurs we are normally able to replace the implant in a short period of time, though it will increase overall treatment time.'),
        numberedPara('In the very small percentage of implants which fail to integrate, the implant may need to be removed and replaced. If this occurs within the first five years of placement, we will cover the cost of replacement of the implants and associated crowns.'),
        numberedPara('Rarely, during a surgical procedure, we become aware that an implant cannot be placed despite thorough planning. If this occurs patients do not suffer any detriment and are closed with stitches; all alternatives will be discussed fully following surgery.'),
        numberedPara('You will be required to attend for at least yearly review appointments, which will generally include an x-ray examination. Frequency will be determined by your individual risk profile.'),
        numberedPara('Following implant surgery, the healing process can occasionally lead to recession and shrinkage of gum around adjacent teeth and over the implant site. Corrective measures are available where required.'),
        numberedPara('Patients with gum disease are more at risk of implant failure. It is vital to maintain gum health on an ongoing basis through regular hygienist visits.'),
        ...(sinusRisk ? [numberedPara('Placement of implants in close proximity to the sinus can lead to indirect perforation of the sinus lining or, very rarely, loss of the implant into the sinus. If this occurs we will manage this promptly or refer as appropriate.')] : []),
        blankLine(),

        subHeading('Prosthetic (Tooth) Complications'),
        numberedPara('Porcelain on crowns and bridgework may fracture.'),
        numberedPara('Screws attaching the teeth to the implant may fracture.'),
        numberedPara('Perfect colour matching, although very good, may not always be possible with single tooth replacements.'),
        numberedPara('Where there is extensive bone loss, longer teeth extending from gum level may result.'),
        numberedPara('From time to time parts of the implant metal can become visible either at the neck of the new tooth or by shining through the gum as a grey area. We will make every effort to correct or conceal this.'),
        blankLine(),

        // Pre-op
        sectionHeading('Pre-operative Instructions'),
        bulletPara('Use Corsodyl mouthwash four times a day: the day before surgery, the day of surgery, and for approximately 5 days after surgery.'),
        bulletPara('Take Ibuprofen 400mg (providing you have no contraindication: asthma, stomach ulcer, or relevant allergy) approximately 30 minutes prior to your implant surgery appointment. If unable to take Ibuprofen, take Paracetamol 1,000mg instead.'),
        blankLine(),

        // Hygiene maintenance
        sectionHeading('Hygiene Maintenance'),
        para('This is a bespoke package tailored to each individual and will be re-evaluated at each appointment. We work closely with any maintenance programmes you already follow from your referring practice.'),
        para([
          run('Based on your clinical profile, your recommended hygiene recall interval will be '),
          bold(`${d.hygieneInt} months`),
          run('.')
        ]),
        para([
          run('You will undergo '),
          bold('yearly implant maintenance reviews'),
          run(' including radiographic assessment, gum health checks and implant health checks. Annual maintenance appointments are available '),
          bold('from £150 per year'),
          run('.')
        ]),
        ...(smokerFlag || diabeticFlag || bruxistFlag ? [
          para(`As ${[smokerFlag ? 'a smoker' : '', diabeticFlag ? 'a diabetic' : '', bruxistFlag ? 'a bruxist' : ''].filter(Boolean).join(', ')}, you are considered higher risk and more frequent appointments may be required.`)
        ] : []),
        para('We recommend Oral-B electric toothbrushes and interdental brushes following your implant treatment.'),
        blankLine(),

        // Guarantee
        sectionHeading('5-Year Guarantee'),
        para('All implant work is covered by our 5-year guarantee. However, failure to attend for review appointments as advised may mean we cannot fully guarantee our work. Under normal circumstances the costs listed in this letter are guaranteed for one year from the date of publication.'),
        blankLine(),

        // Photography
        sectionHeading('Clinical Photography'),
        para('We take photographs at the beginning, during and end of treatment as part of a teaching portfolio, used for education, lectures, and where appropriate, marketing. If you do not wish to be photographed or wish to withdraw consent at any time, please contact us.'),
        blankLine(),

        // Payment
        sectionHeading('Payment'),
        para('Payments become due at appointments as listed. The restorative stage will take a number of visits and the total cost of that phase will be split accordingly. Payments can be made by cash or debit/credit card (our preferred method).'),
        para("All treatment must be paid for during the treatment process. Any insurance claims are the patient's responsibility. We are happy to provide all receipts and documentation required by your insurer."),
        ...(d.paymentPlan === 'Yes' ? [para([bold('Payment plan: '), run('You have indicated you wish to spread the cost of treatment. Please discuss our easy payment plan options with reception.')])] : []),
        blankLine(),
        para([bold('We offer all patients a free oral hygiene instruction appointment following their final implant restoration appointment.')]),
        blankLine(),

        // Consent
        sectionHeading('Consent'),
        para('I hereby consent to undergo the enclosed Treatment Plan under the care of Dr Jagdeep Deogan. The procedure has been explained to me in terms I fully understand and I agree to abide by any post-operative instructions given to me relating to the treatment. A list of possible complications has been discussed with me and I agree to undertake the treatment informed of these complications.'),
        blankLine(),
        signatureLine('Patient Signature'),
        blankLine(),
        para('I confirm that I have had the treatment plan explained to me and been given the chance to ask questions.'),
        blankLine(),
        signatureLine('Dentist Signature'),
        blankLine(),
        para('Please do not hesitate to contact us if we can be of any further assistance.'),
        blankLine(),
        para('Yours sincerely,'),
        blankLine(),
        blankLine(),
        para([bold('Dr Jagdeep S Deogan')]),
        para('BDS MFDS MSc Rest Aest Dent PgDip Perio'),
        blankLine(),

        // Initials
        sectionHeading('Areas to Initial'),
        para('We realise that these letters are complex and detailed. Please initial the areas below to confirm they have been explained carefully and you have had the chance to ask any questions:'),
        blankLine(),
        initialsLine('Surgical warnings regarding bone grafting'),
        initialsLine('Photos taken for teaching purposes'),
        ...(sinusRisk ? [initialsLine('Risks of placement of implants close to the sinus')] : []),
      ]
    }]
  });

  return doc;
}

// ── Vercel handler ────────────────────────────────────────────────
module.exports = async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');

  if (req.method === 'OPTIONS') { res.status(200).end(); return; }
  if (req.method !== 'POST')    { res.status(405).json({ error: 'Method not allowed' }); return; }

  try {
    const d = req.body;
    if (!d || !d.patientName) { res.status(400).json({ error: 'Missing patient data' }); return; }

    // Build Word doc
    const doc    = buildLetter(d);
    const buffer = await Packer.toBuffer(doc);
    const base64 = buffer.toString('base64');
    const slug   = (d.patientName || 'Patient').replace(/\s+/g, '_');
    const filename = `Implant_Letter_${slug}.docx`;

    // Send email via Resend
    const resend = new Resend(process.env.RESEND_API_KEY);
    await resend.emails.send({
      from:    'Parklands Intake <onboarding@resend.dev>',
      to:      RECIPIENT,
      subject: `Implant letter — ${d.patientName} (${d.letterDate || 'today'})`,
      html:    `<p>New implant intake submitted for <strong>${d.patientName}</strong>.</p>
                <p>Site: ${d.implantSite || '—'} &nbsp;|&nbsp; Total: £${[d.ph1Fee,d.ph2Fee,d.ph3Fee,d.ph4Fee].map(f=>parseFloat(f)||0).reduce((a,b)=>a+b,0).toLocaleString('en-GB')}</p>
                <p>Letter attached as Word document.</p>`,
      attachments: [{ filename, content: base64 }]
    });

    // Return Word doc for browser download
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.send(buffer);

  } catch (err) {
    console.error(err);
    res.status(500).json({ error: err.message });
  }
};
