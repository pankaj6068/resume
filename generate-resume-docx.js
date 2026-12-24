const { Document, Packer, Paragraph, TextRun, ExternalHyperlink, AlignmentType,
  HeadingLevel, LevelFormat, BorderStyle, ShadingType, Header, Footer,
  PageNumber, VerticalAlign, WidthType, Table, TableRow, TableCell } = require("docx");
const fs = require("fs");

const TEAL = "123C3A";
const TEAL_SOFT = "0F5F56";
const INK = "1C2423";
const MUTED = "3D4A48";
const CREAM = "F7F3EA";
const MINT = "8FE0D2";

const pageBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorder = { top: pageBorder, bottom: pageBorder, left: pageBorder, right: pageBorder };

function linkRun(text, url) {
  return new ExternalHyperlink({
    link: url,
    children: [new TextRun({ text, font: "Calibri", size: 19, color: CREAM, underline: {} })],
  });
}

function bodyLink(text, url) {
  return new ExternalHyperlink({
    link: url,
    children: [new TextRun({ text, font: "Calibri", size: 21, color: TEAL_SOFT, underline: {} })],
  });
}

function heading(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: TEAL, space: 1 } },
    spacing: { before: 180, after: 80 },
    children: [new TextRun({ text, font: "Calibri", size: 22, bold: true, color: TEAL, characterSpacing: 60 })],
  });
}

function body(text) {
  return new Paragraph({
    spacing: { after: 80, line: 240 },
    children: [new TextRun({ text, font: "Calibri", size: 21, color: INK })],
  });
}

function bullet(children) {
  return new Paragraph({
    numbering: { reference: "resume-bullets", level: 0 },
    spacing: { after: 40, line: 230 },
    children,
  });
}

function bulletText(text) {
  return bullet([new TextRun({ text, font: "Calibri", size: 21, color: INK })]);
}

function jobTitle(title, dates) {
  return new Paragraph({
    spacing: { before: 120, after: 20 },
    children: [
      new TextRun({ text: title, font: "Calibri", size: 22, bold: true, color: TEAL }),
      new TextRun({ text: "   " + dates, font: "Calibri", size: 20, bold: true, color: TEAL_SOFT }),
    ],
  });
}

function projectLine(name, url, rest) {
  return new Paragraph({
    spacing: { after: 40, line: 230 },
    children: [
      bodyLink(name, url),
      new TextRun({ text: " — " + rest, font: "Calibri", size: 21, color: INK }),
    ],
  });
}

const headerTable = new Table({
  width: { size: 10466, type: WidthType.DXA },
  columnWidths: [10466],
  rows: [
    new TableRow({
      children: [
        new TableCell({
          width: { size: 10466, type: WidthType.DXA },
          shading: { type: ShadingType.CLEAR, fill: TEAL },
          margins: { top: 140, bottom: 140, left: 180, right: 180 },
          borders: noBorder,
          verticalAlign: VerticalAlign.CENTER,
          children: [
            new Paragraph({
              spacing: { after: 40 },
              children: [new TextRun({ text: "Pankaj Kumar Soni", font: "Calibri", size: 40, bold: true, color: CREAM })],
            }),
            new Paragraph({
              spacing: { after: 80 },
              children: [new TextRun({ text: "Senior Full Stack Developer | Team Lead", font: "Calibri", size: 22, bold: true, color: MINT })],
            }),
            new Paragraph({
              spacing: { after: 20 },
              children: [
                new TextRun({ text: "Jaipur, Rajasthan, India  |  ", font: "Calibri", size: 19, color: CREAM }),
                linkRun("Psoni6068@gmail.com", "mailto:Psoni6068@gmail.com"),
                new TextRun({ text: "  |  +91 9571358701  |  +91 8005829740", font: "Calibri", size: 19, color: CREAM }),
              ],
            }),
            new Paragraph({
              children: [
                new TextRun({ text: "LinkedIn: ", font: "Calibri", size: 19, color: CREAM }),
                linkRun("linkedin.com/in/pankaj-soni-965054209", "https://www.linkedin.com/in/pankaj-soni-965054209/"),
                new TextRun({ text: "  |  Portfolio: ", font: "Calibri", size: 19, color: CREAM }),
                linkRun("https://pankaj6068.github.io/resume/", "https://pankaj6068.github.io/resume/"),
              ],
            }),
          ],
        }),
      ],
    }),
  ],
});

const doc = new Document({
  styles: {
    default: {
      document: { run: { font: "Calibri", size: 21 } },
    },
    paragraphStyles: [
      {
        id: "Heading1",
        name: "Heading 1",
        basedOn: "Normal",
        next: "Normal",
        quickStyle: true,
        run: { font: "Calibri", size: 22, bold: true, color: TEAL },
        paragraph: { spacing: { before: 180, after: 80 }, keepNext: true },
      },
    ],
  },
  numbering: {
    config: [
      {
        reference: "resume-bullets",
        levels: [
          {
            level: 0,
            format: LevelFormat.BULLET,
            text: "•",
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 280, hanging: 180 } } },
          },
        ],
      },
    ],
  },
  sections: [
    {
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: { top: 560, right: 620, bottom: 560, left: 620 },
        },
      },
      headers: {
        default: new Header({ children: [new Paragraph("")] }),
      },
      footers: {
        default: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              children: [
                new TextRun({ text: "Pankaj Kumar Soni  |  Page ", font: "Calibri", size: 16, color: MUTED }),
                new TextRun({ children: [PageNumber.CURRENT], font: "Calibri", size: 16, color: MUTED }),
              ],
            }),
          ],
        }),
      },
      children: [
        headerTable,
        heading("PROFESSIONAL SUMMARY"),
        body("Senior-level Full Stack Developer and Team Lead with 5 years of experience designing, building, and delivering live web and mobile products. Hands-on across Laravel, PHP, Node.js, Express, React, MySQL, and MongoDB, with ownership from requirement gathering and architecture through release and client communication. Led delivery on production platforms for booking, hospitality, dating, restaurants, live tracking, pool service, fuel delivery, and on-demand services for clients in the US, Qatar, and Guam. Experienced with high-usage databases, payment systems, real-time features, and AI product work, including self-built AI agents and live products that use AI models."),
        heading("LEADERSHIP & DELIVERY"),
        bulletText("Lead technical delivery and coordinate frontend, mobile, and QA teams through planning, reviews, and release."),
        bulletText("Act as the technical point of contact for clients, turning business needs into clear implementation plans."),
        bulletText("Drive code quality through code reviews, unit testing, and MVC practices across production releases."),
        bulletText("Recognized as Employee of the Month three times at JPLoft Solutions."),
        heading("TECHNICAL SKILLS"),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Backend: ", bold: true, font: "Calibri", size: 21, color: TEAL }),
            new TextRun({ text: "PHP, Laravel, CakePHP, Node.js, Express.js", font: "Calibri", size: 21, color: INK }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Frontend: ", bold: true, font: "Calibri", size: 21, color: TEAL }),
            new TextRun({ text: "JavaScript, React, HTML5, CSS3", font: "Calibri", size: 21, color: INK }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Data & APIs: ", bold: true, font: "Calibri", size: 21, color: TEAL }),
            new TextRun({ text: "MySQL, MongoDB, high-usage databases, REST APIs, payment gateways, Socket.io", font: "Calibri", size: 21, color: INK }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "AI & Practices: ", bold: true, font: "Calibri", size: 21, color: TEAL }),
            new TextRun({ text: "AI agents, AI model integration, MVC, Git, unit testing, team leadership, client handling", font: "Calibri", size: 21, color: INK }),
          ],
        }),
        heading("PROFESSIONAL EXPERIENCE"),
        jobTitle("Full Stack Developer — JPLoft Solutions", "Jul 2022 – Present"),
        new Paragraph({
          spacing: { after: 40 },
          children: [new TextRun({ text: "Team lead and client-facing delivery for live Laravel, Node.js, and React products.", italics: true, font: "Calibri", size: 20, color: MUTED })],
        }),
        bulletText("Lead and deliver live Laravel and Node.js applications for booking, hospitality, dating, restaurant, tracking, pool service, fuel delivery, and marketplace products."),
        bulletText("Design backend architecture and REST APIs for web and Flutter mobile clients, keeping releases maintainable for production use."),
        bulletText("Build real-time tracking, in-app chat, and push notifications with Node.js and Socket.io."),
        bulletText("Integrate payment gateways, third-party APIs, and AI features into live product flows."),
        bulletText("Handle client communication, requirement gathering, code reviews, and cross-team coordination from kickoff to launch."),
        bulletText("Support high-usage live products, including GoSplash, Equigenix.ai, and Juiced Fuel, where 10 lakh+ records are managed in the database."),
        jobTitle("Laravel Developer — UWS Inc.", "Jul 2022 – Oct 2023"),
        bulletText("Built and maintained Laravel applications, including centralized payment and form-processing systems."),
        bulletText("Created reusable MVC components and scalable backend solutions with cross-functional teams."),
        jobTitle("Software Developer — Desert Greens Pvt. Ltd., Jaipur", "Dec 2021 – Jun 2022"),
        bulletText("Developed Core PHP backend features and responsive HTML, CSS, and JavaScript interfaces."),
        bulletText("Started Laravel development, which continued in later full-stack roles."),
        heading("AI EXPERIENCE"),
        body("Use AI in live product work and have built AI agents of my own. On live products, AI models are part of the user flow, and the AI output is connected to the application, the user, and the business process."),
        bulletText("Built AI agents that take a task, use context, and return a useful result inside a product or workflow."),
        bulletText("Integrated AI model features into live applications across Laravel, Node.js, React, and API-based product flows."),
        bullet([
          new TextRun({ text: "Hirdle: ", bold: true, font: "Calibri", size: 21, color: INK }),
          new TextRun({ text: "live VoiceTag platform where a visitor scans a code, hears a recorded voice, and can get AI-powered answers, booking help, and support.", font: "Calibri", size: 21, color: INK }),
        ]),
        bullet([
          new TextRun({ text: "Equigenix.ai: ", bold: true, font: "Calibri", size: 21, color: INK }),
          new TextRun({ text: "live AI platform that uses AI models to analyze horse photos and videos for conformation, balance, movement, and soundness, then returns structured results.", font: "Calibri", size: 21, color: INK }),
        ]),
        heading("SELECTED LIVE PROJECTS"),
        projectLine("GoSplash", "https://gosplashapp.com/", "Live pool service software. High-usage revenue product with 10 lakh+ records managed in the database."),
        projectLine("Juiced Fuel", "https://juicedfuel.com/", "Live on-demand fuel delivery platform. High-usage revenue product with 10 lakh+ records managed in the database."),
        projectLine("Equigenix.ai", "https://www.equigenix.ai/", "Live AI platform using AI models for horse analysis. High-usage revenue product with 10 lakh+ records managed in the database. React + Node.js + AI models."),
        projectLine("Hirdle", "https://hirdle.com/", "Live VoiceTag platform with AI answers. High-usage product. Laravel + Flutter + AI."),
        projectLine("Advanced Trichology", "https://advancedtrichology.com/", "Live high-usage hair care website. React + Node.js."),
        projectLine("Guam Solid Waste Authority", "https://gswa.guampayments.com/online-bill-pay/guam-solid-waste-authority", "Live high-usage online bill pay portal."),
        projectLine("Renue.io", "https://renue.io/", "Live on-demand car detailing booking platform. Laravel + Flutter."),
        projectLine("PressBoxStats", "https://www.pressboxstats.com/", "Live sports stats platform with GameCast and mobile apps. Laravel + Flutter."),
        projectLine("Stickeys Garage", "https://stickeysgarage.com/", "Live maintenance tracking app. Laravel + Flutter."),
        projectLine("Riders To The Rescue", "https://riderstotherescue.org/", "Live motorcycle rider assistance network. Laravel + Flutter."),
        projectLine("Weekozy", "https://weekozy.com/", "Live hotel booking club. Laravel + Flutter."),
        projectLine("TeliMed Health", "https://telimed.health/", "Live online healthcare booking platform. Laravel + Flutter."),
        projectLine("TapDine Qatar", "https://www.tapdine.qa/", "Live digital QR menu platform. Laravel."),
        projectLine("Astrology and Vastu", "https://www.astrologyandvastu.com/", "Live consultation website. Laravel."),
        projectLine("Guam Alerts", "https://guamalerts.hafaweb.com/dev", "Government of Guam alert platform."),
        projectLine("Guam Forms Portal", "https://secure.guamforms.com/", "Online forms portal for Guam applications."),
        projectLine("Guam Payments Portal", "https://secure.guampayments.com/", "Secure online payment portal for Guam organizations."),
        projectLine("Give Guam", "https://secure.giveguam.com/", "Online donation platform for Guam organizations."),
        heading("EDUCATION"),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "B.Tech in Computer Science Engineering", bold: true, font: "Calibri", size: 21, color: TEAL }),
            new TextRun({ text: " — Rajasthan Technical University (RTU), Jaipur    2018 – 2022 | 8.2 CGPA", font: "Calibri", size: 21, color: INK }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Senior Secondary (12th)", bold: true, font: "Calibri", size: 21, color: TEAL }),
            new TextRun({ text: " — Board of Secondary Education, Rajasthan (RBSE)    Completed", font: "Calibri", size: 21, color: INK }),
          ],
        }),
        heading("CERTIFICATIONS & ACHIEVEMENTS"),
        bulletText("Web Development — Coursera; Python for Beginners — edX; HTML, CSS & JavaScript — edX"),
        bulletText("Introduction to Cyber Security — Coursera; Cyber Attacks and Tools — Coursera"),
        bulletText("2nd Prize, 8th National Level Project Exhibition (2019)"),
        bulletText("Employee of the Month three times at JPLoft Solutions"),
      ],
    },
  ],
});

Packer.toBuffer(doc).then((buffer) => {
  fs.writeFileSync("Pankaj_Kumar_Soni_Resume.docx", buffer);
  console.log("Wrote Pankaj_Kumar_Soni_Resume.docx");
});
