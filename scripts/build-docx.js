const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, ExternalHyperlink, AlignmentType, LevelFormat,
  BorderStyle, TabStopType,
} = require("docx");

const HEAD = "Noto Sans", BODY = "Carlito", SZ = 20; // 10pt body
const out = process.argv[2];

// "**bold**" segments inside a line
const runs = (text, size = SZ, font = BODY) =>
  text.split(/(\*\*[^*]+\*\*)/).filter(Boolean).map((t) =>
    t.startsWith("**") ? new TextRun({ text: t.slice(2, -2), bold: true, size, font })
                       : new TextRun({ text: t, size, font }));

const link = (text, url) => new ExternalHyperlink({ link: url,
  children: [new TextRun({ text, style: "Hyperlink", size: SZ, font: BODY })] });

const section = (title) => new Paragraph({ keepNext: true,
  spacing: { before: 170, after: 90 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "999999", space: 2 } },
  children: [new TextRun({ text: title, bold: true, size: 28, font: HEAD })],
});

const bullet = (text) => new Paragraph({
  numbering: { reference: "dots", level: 0 }, spacing: { after: 30 }, children: runs(text),
});

const job = (company, roleLine, dates, bullets, stack) => [
  new Paragraph({ spacing: { before: 140 }, keepNext: true,
    children: [new TextRun({ text: company, bold: true, size: 23, font: HEAD })] }),
  new Paragraph({ keepNext: true, spacing: { after: 60 },
    tabStops: [{ type: TabStopType.RIGHT, position: 9900 }],
    children: [new TextRun({ text: roleLine, size: 18, font: HEAD }),
               new TextRun({ text: `\t${dates}`, size: 18, font: HEAD })] }),
  ...bullets.map(bullet),
  ...(stack ? [new Paragraph({ indent: { left: 720 }, spacing: { before: 40 },
    children: runs(`**Stack: ${stack}**`) })] : []),
];

const project = (title, url, tag, bullets, stack) => [
  new Paragraph({ spacing: { before: 100 }, keepNext: true, children: [new ExternalHyperlink({ link: url,
    children: [new TextRun({ text: title, bold: true, size: 23, font: HEAD, style: "Hyperlink" })] }),
    new TextRun({ text: `  ${tag}`, size: 18, font: HEAD })] }),
  ...bullets.map(bullet),
  new Paragraph({ indent: { left: 720 }, children: runs(`**Stack: ${stack}**`) }),
];

const skill = (label, items) => new Paragraph({ numbering: { reference: "dots", level: 0 }, spacing: { after: 40 },
  children: [new TextRun({ text: `${label} | `, bold: true, size: SZ, font: HEAD }),
             new TextRun({ text: items, size: SZ, font: BODY })] });

const children = [
  new Paragraph({ alignment: AlignmentType.CENTER, children: [
    new TextRun({ text: "MD Ashraful ", size: 56, font: HEAD }),
    new TextRun({ text: "Islam", bold: true, size: 56, font: HEAD })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [
    new TextRun({ text: "Full-Stack Software Engineer | Team Lead", bold: true, size: 24, font: HEAD }),
    new TextRun({ text: "  |  Dhaka, Bangladesh", size: 22, font: HEAD })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [
    new TextRun({ text: "(+880) 1675996598 | ", size: SZ, font: BODY }),
    link("ashraful.codesmith@gmail.com", "mailto:ashraful.codesmith@gmail.com")] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: "AAAAAA", space: 6 } },
    children: [link("Github", "https://github.com/Srabon444"), new TextRun({ text: " | ", size: SZ, font: BODY }),
      link("ashraful-islam-rabby", "https://www.linkedin.com/in/ashraful-islam-rabby/"),
      new TextRun({ text: " | ", size: SZ, font: BODY }), link("www.ashraful.uk", "https://www.ashraful.uk")] }),

  section("PROFILE SUMMARY"),
  new Paragraph({ spacing: { after: 60 }, children: runs("Full-Stack Software Engineer with **3.7+ years** building **enterprise SaaS, ERP and booking platforms** with TypeScript, React, Next.js, Node.js and PostgreSQL. Builds a **multi-industry SaaS ERP for BDO Singapore** on SAP Business One workflows, leads a team of **5 engineers** and is the main technical contact for **2 clients**. Builds AI products, from RAG and document AI to human-in-the-loop LLM triage, and ships through an agentic workflow with custom coding agents, with a record of large performance gains (**8s to 225ms**).") }),

  section("EXPERIENCE"),
  ...job("Techzu Ichicode Pte Ltd.", "Software Engineer II (Team Lead) | Singapore (Hybrid)", "November 2025 – Present", [
    "**Ownership:** Own Purchasing end to end and most of Administration and Service, plus the testing strategy, reusable components and security gates, of a **multi-industry SaaS ERP for BDO Singapore**, live for medical-equipment and food & beverage businesses.",
    "**Team & Delivery:** Lead **5 engineers** on one of two SaaS ERP products built on SAP Business One workflows: sprint planning, task breakdown, system design decisions, code review and technical hiring assessments.",
    "**Client Management:** Main technical contact for **2 BDO clients**; run requirement meetings and turn procurement, accounting and service-contract processes into specs and delivery plans.",
    "**Procure-to-Pay:** Designed the purchasing flow of **6 linked documents**, Purchase Request to Goods Return, with automated journal entries and GL determination feeding the financial statements.",
    "**Shared Platform:** Built the config-driven reporting engine, a distributed cron scheduler with cross-replica locking and configurable rate limiting on public endpoints.",
    "**Performance:** Rebuilt the Item Master API as a two-phase paginated query with parallel sub-queries, cutting response time from **~8s to ~225ms (97%)**.",
    "**AI Engineering:** Designed the team's agentic workflow on Claude Code: custom agents for implementation, PR review, regression checks and E2E smoke tests, custom skills and evals, and hooks that block unsafe changes; adopted team-wide, it cut code review time by **70%+**.",
  ], "React, TypeScript, Node.js, Express, PostgreSQL, Sequelize, Vitest, Playwright, Sentry, Docker, Azure, Claude Code"),
  ...job("Tech Analytica Limited", "Full-Stack Software Engineer | Dhaka, Bangladesh", "August 2024 – Sep 2025", [
    "**Ambufast (Project Lead):** Led delivery of Bangladesh's largest ambulance booking platform on Next.js, NestJS and Prisma: Google Maps routing and the full booking → dispatch → billing → payment flow.",
    "**Operations CMS:** Built the admin and call-operator CMS for bookings, payments and billing, with KPI dashboards and automated invoices, raising operational efficiency by **40%**.",
    "**JS Green Media:** Delivered an SEO-optimised landscaping booking platform with a dynamic form builder and admin CMS, cutting missed client inquiries by **50%**.",
    "**Performance:** Cut API call overhead by **25%** through caching and leaner data handling; pages load **35% faster** for **1,000+** monthly users.",
    "**Mentorship:** Mentored a junior developer through task planning and code review; kept a **94%** on-schedule delivery rate.",
  ], "Next.js, React, TypeScript, TanStack Query, Zustand, NestJS, PostgreSQL, Prisma, Google Maps, Docker"),
  ...job("RISIDIO", "Software Developer | London, UK (Remote, Contract)", "June 2024 – July 2024", [
    "**Codebase Overhaul:** Refactored a Next.js codebase for a UK blockchain and digital collectibles client, cutting its size by **15%** through Tailwind refactoring and component consolidation.",
    "**Content & Stability:** Streamlined content updates in Prismic CMS and fixed key production bugs before release.",
  ]),
  ...job("GALAXY-NET BD", "Jr. Full-Stack Developer | Dhaka, Bangladesh", "Jan 2023 – Mar 2024", [
    "**Client Projects:** Built React and Tailwind CSS frontends from client designs, and Node.js/Express APIs on MongoDB and Firebase.",
    "**Process:** Introduced Agile sprints, cutting development cycle time by **25%**; ran manual QA before each release.",
  ]),

  section("PROJECTS"),
  ...project("MailTriage Pro", "https://github.com/Srabon444/mailtriage-pro", "Human-in-the-loop AI email triage", [
    "Answers a bank's support inbox 24/7: keyword rules and sentence embeddings (all-mpnet-base-v2) vote on every email, a local LLM (Qwen2.5 on Ollama/vLLM) breaks ties under a JSON schema, and complaints go to a person.",
    "**90%** auto-reply precision at **2×** keyword-only coverage on a held-out test set, **~60 ms** per email, no cloud AI; crash-safe sends, PII masking and prompt-injection guards.",
  ], "Python, FastAPI, sentence-transformers, Ollama, vLLM, SQLite, Docker, pytest, GitHub Actions CI"),
  ...project("FormLens Pro", "https://github.com/Srabon444/formlens-pro", "Document AI for bank forms", [
    "Turns scanned bank forms into validated JSON: a vision-language model extracts fields under a strict JSON schema, banking rules check every field twice, and four-eyes approval gates the core-banking hand-off.",
    "**97.9%** field accuracy, **2.9 s** per form, async API with a background worker and retry with backoff; every step lands in a hash-chained, tamper-evident audit log.",
  ], "Python, FastAPI, Gemini API, Qwen3-VL (vLLM), SQLite, Docker, pytest, GitHub Actions CI"),
  ...project("HRMS Pro", "https://hrms.ashraful.uk/", "Multi-tenant SaaS HR platform", [
    "Hiring to payroll to exit, with Postgres row-level security per tenant, server-checked scoped permissions, BullMQ workers and read-only AI tools that run with the asker's access.",
    "p95 latency cut from **766ms to 156ms** (k6), **1,700+** automated tests, HR work **35% faster**.",
  ], "SvelteKit, TypeScript, PostgreSQL, Redis, Drizzle, BullMQ, Playwright, k6, Docker"),
  ...project("Porashona", "https://youtu.be/xep1fDpQrZE", "AI study companion", [
    "RAG tutor for Class 11–12 students over NCTB textbooks that cites the page behind every answer, with bring-your-own LLM keys (Anthropic, OpenAI, Gemini), per-user budgets and an audit log.",
  ], "FastAPI, Next.js, PostgreSQL, pgvector"),
  ...project("Claude Auto-Resume", "https://marketplace.visualstudio.com/items?itemName=ashraful.claude-auto-resume", "VS Code Marketplace", [
    "Published extension that resumes Claude Code sessions after a usage limit resets, on Windows, macOS, X11 and Wayland.",
  ], "JavaScript, VS Code Extension API"),

  section("SKILLS"),
  skill("ARCHITECTURE", "System design • SaaS ERP architecture • Multi-tenancy • REST API design • Message queues & event-driven workflows • Caching strategies • Licensing & reporting systems"),
  skill("LANGUAGES", "TypeScript • JavaScript • SQL • Go • Python"),
  skill("FRONT-END", "React • Next.js • React Native • Svelte/SvelteKit • TanStack Query • Zustand"),
  skill("BACK-END", "Node.js • Bun • Express • NestJS • FastAPI • WebSocket • BullMQ"),
  skill("DATA", "PostgreSQL • MySQL • Redis • MongoDB • RabbitMQ • pgvector • Supabase • Firebase • Sequelize • Prisma • TypeORM • Mongoose • Drizzle"),
  skill("AI & AGENTS", "LLM integration (OpenAI, Anthropic, Gemini) • RAG • Embeddings & semantic search • Vision-language models • Document AI • Local LLMs (Ollama, vLLM) • Agentic development • Custom coding agents • Claude Code • MCP"),
  skill("CLOUD & DEVOPS", "Azure • DigitalOcean • Docker • Coolify • Linux • PM2 • CI/CD (GitHub Actions) • Nginx • Cloudflare • Vercel • Git"),
  skill("QUALITY & OBSERVABILITY", "Playwright • Cypress • Vitest • Jest • Supertest • k6 load testing • E2E test strategy • Sentry • Pino structured logging • ESLint • Husky • Security gates"),
  skill("ERP DOMAIN", "SAP Business One workflows • Procure-to-pay • Journal entries & GL determination"),

  section("EDUCATION"),
  new Paragraph({ children: [new TextRun({ text: "UNITED INTERNATIONAL UNIVERSITY (UIU) | Dhaka", bold: true, size: 23, font: HEAD })] }),
  new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: 9900 }], children: [
    new TextRun({ text: "B.Sc., Computer Science & Engineering", size: 18, font: HEAD }),
    new TextRun({ text: "\tMar 2016 – Aug 2021", size: 18, font: HEAD })] }),
];

const doc = new Document({
  styles: { default: { document: { run: { font: BODY, size: SZ } } } },
  numbering: { config: [{ reference: "dots", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•",
    alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 220 } } } }] }] },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 },
    margin: { top: 560, bottom: 560, left: 1000, right: 1000 } } }, children }],
});
fs.mkdirSync(require("path").dirname(out), { recursive: true });
Packer.toBuffer(doc).then((b) => fs.writeFileSync(out, b));
