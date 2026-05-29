const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType } = require('docx');
const fs = require('fs');

async function createResumeDocx() {
  const doc = new Document({
    sections: [{
      properties: {},
      children: [
        // Header
        new Paragraph({
          children: [new TextRun({ text: "Alexander Jacks", bold: true, size: 36 })],
          alignment: AlignmentType.CENTER,
        }),
        new Paragraph({
          children: [new TextRun({ text: "alex@j4cks.com | 408-647-6597 | j4cks.com | github.com/jacksmedia", size: 22 })],
          alignment: AlignmentType.CENTER,
          spacing: { after: 300 },
        }),

        // Summary
        new Paragraph({ text: "Summary", heading: HeadingLevel.HEADING_1, spacing: { before: 200 } }),
        new Paragraph({
          children: [new TextRun({ text: "Software developer and prompt engineer with hands-on experience building AI-powered applications, crafting system prompts, and documenting LLM workflows. Background in psychology and neuroscience informs a human-centered approach to model behavior and evaluation. Proven ability to translate complex AI capabilities into accessible tutorials and production-ready code.", size: 22 })],
          spacing: { after: 200 },
        }),

        // Technical Skills
        new Paragraph({ text: "Technical Skills", heading: HeadingLevel.HEADING_1, spacing: { before: 200 } }),
        new Paragraph({ children: [
          new TextRun({ text: "AI/ML: ", bold: true, size: 22 }),
          new TextRun({ text: "Prompt engineering, ChatGPT API integration, HuggingFace APIs, Claude, Midjourney, AI evaluation and testing, system prompt design", size: 22 })
        ]}),
        new Paragraph({ children: [
          new TextRun({ text: "Languages: ", bold: true, size: 22 }),
          new TextRun({ text: "Python, JavaScript/TypeScript, Node.js", size: 22 })
        ]}),
        new Paragraph({ children: [
          new TextRun({ text: "Frontend: ", bold: true, size: 22 }),
          new TextRun({ text: "React, HTML/CSS, responsive design", size: 22 })
        ]}),
        new Paragraph({ children: [
          new TextRun({ text: "Backend: ", bold: true, size: 22 }),
          new TextRun({ text: "Express.js, REST APIs, serverless (Vercel, AWS Lambda)", size: 22 })
        ]}),
        new Paragraph({ children: [
          new TextRun({ text: "Blockchain: ", bold: true, size: 22 }),
          new TextRun({ text: "MultiversX integration, smart contract interaction, automated crypto payments", size: 22 })
        ]}),
        new Paragraph({ children: [
          new TextRun({ text: "Tools: ", bold: true, size: 22 }),
          new TextRun({ text: "Git/GitHub, VS Code, CI/CD (Vercel), Linux, AWS, crontab automation", size: 22 })
        ]}),
        new Paragraph({ children: [
          new TextRun({ text: "Documentation: ", bold: true, size: 22 }),
          new TextRun({ text: "Technical writing, tutorial development, Docusaurus, Notion", size: 22 })
        ], spacing: { after: 200 }}),

        // Professional Experience
        new Paragraph({ text: "Professional Experience", heading: HeadingLevel.HEADING_1, spacing: { before: 200 } }),

        new Paragraph({ children: [
          new TextRun({ text: "Independent Software Developer & AI Integration Specialist", bold: true, size: 24 })
        ]}),
        new Paragraph({ children: [
          new TextRun({ text: "j4cks.com | 2022 - Present", italics: true, size: 22 })
        ], spacing: { after: 100 }}),

        new Paragraph({ children: [new TextRun({ text: "AI Application Development", bold: true, size: 22 })] }),
        new Paragraph({ children: [new TextRun({ text: "• Designed and deployed text-to-image generation application using HuggingFace APIs, implementing prompt optimization techniques to improve output quality", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Built full-stack ChatGPT integration: Node.js/Express backend with OpenAI API, React frontend with conversation state management", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Created production system prompts for document review application (Paralegal Document Review), iterating on prompt design to achieve consistent, accurate outputs", size: 22 })], indent: { left: 360 }, spacing: { after: 100 }}),

        new Paragraph({ children: [new TextRun({ text: "Prompt Engineering & Documentation", bold: true, size: 22 })] }),
        new Paragraph({ children: [new TextRun({ text: "• Authored comprehensive Midjourney prompt engineering tutorials covering prompt grammar, parameter optimization, and iterative refinement workflows", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Documented ChatGPT API integration patterns with code templates enabling other developers to build AI-powered applications", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Published guides on Discord bot interactions and Notion workflows, demonstrating ability to translate technical concepts for diverse audiences", size: 22 })], indent: { left: 360 }, spacing: { after: 100 }}),

        new Paragraph({ children: [new TextRun({ text: "Blockchain & Automation", bold: true, size: 22 })] }),
        new Paragraph({ children: [new TextRun({ text: "• Developed MVX WalletView: React application interfacing with MultiversX blockchain APIs to display transaction histories", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Built Python automation scripts for scheduled cryptocurrency payments to NFT holders, deployed on AWS with crontab scheduling", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Created Investor Dashboard mockup using React and Metronic design library", size: 22 })], indent: { left: 360 }, spacing: { after: 200 }}),

        new Paragraph({ children: [
          new TextRun({ text: "Computer Network, Switching & Cryptographic Systems Journeyman", bold: true, size: 24 })
        ]}),
        new Paragraph({ children: [
          new TextRun({ text: "United States Air Force | 2004 - 2009", italics: true, size: 22 })
        ], spacing: { after: 100 }}),

        new Paragraph({ children: [new TextRun({ text: "Misawa Airbase, Japan (2007-2009)", bold: true, size: 22 })] }),
        new Paragraph({ children: [new TextRun({ text: "• Managed large-scale voice and data infrastructure for operational airbase", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Trained on deployable communications package including satellite, radio, and multiplexing technologies", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Created and maintained Records Management program compliant with DoD 5015.2 standards", size: 22 })], indent: { left: 360 }, spacing: { after: 100 }}),

        new Paragraph({ children: [new TextRun({ text: "Osan Airbase, Korea (2006-2007)", bold: true, size: 22 })] }),
        new Paragraph({ children: [new TextRun({ text: "• Provided 24/7 maintenance of Top Secret Red Switch IDNX secure communications system", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Performed cryptographic rekeying operations on classified devices at DISA Class III facility", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Supported secure telephone systems for general officers and wing commanders", size: 22 })], indent: { left: 360 }, spacing: { after: 100 }}),

        new Paragraph({ children: [new TextRun({ text: "Pope AFB, North Carolina (2004-2006)", bold: true, size: 22 })] }),
        new Paragraph({ children: [new TextRun({ text: "• Programmed REDCOM IGX deployable phone switches; authored training documentation", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Gained CCNA-level experience with Cisco IOS installation, configuration, and network administration", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Trained for rapid deployment and creation of remote data/voice networks", size: 22 })], indent: { left: 360 }, spacing: { after: 200 }}),

        // Education
        new Paragraph({ text: "Education", heading: HeadingLevel.HEADING_1, spacing: { before: 200 } }),
        new Paragraph({ children: [new TextRun({ text: "Master's Studies, Archives and Records Administration", bold: true, size: 22 })] }),
        new Paragraph({ children: [new TextRun({ text: "San Jose State University | 2018", size: 22 })], spacing: { after: 100 }}),

        new Paragraph({ children: [new TextRun({ text: "Bachelor of Science, Psychology", bold: true, size: 22 })] }),
        new Paragraph({ children: [new TextRun({ text: "Portland State University | 2014", size: 22 })] }),
        new Paragraph({ children: [new TextRun({ text: "• Coursework in neuroscience, cognitive psychology, and research methodology", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Three-time teaching assistant: led study groups, graded assessments", size: 22 })], indent: { left: 360 }, spacing: { after: 100 }}),

        new Paragraph({ children: [new TextRun({ text: "Technical Training", bold: true, size: 22 })] }),
        new Paragraph({ children: [new TextRun({ text: "• Deployable Communications VoIP Course (160 hrs), Keesler AFB", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Windows Server 2003, Active Directory, Exchange Server 2003 (USAF Skillsoft)", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Associate of Applied Science, Electronic Systems Technology, Air University", size: 22 })], indent: { left: 360 }, spacing: { after: 200 }}),

        // AI & LLM Experience
        new Paragraph({ text: "AI & LLM Experience", heading: HeadingLevel.HEADING_1, spacing: { before: 200 } }),
        new Paragraph({ children: [new TextRun({ text: "Claude Expertise", bold: true, size: 22 })] }),
        new Paragraph({ children: [new TextRun({ text: "• Extensive production use of Claude for software development, technical writing, and complex reasoning tasks", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Published in-depth conversation exploring AI consciousness, ethics, and the philosophical implications of LLM sapience", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Active participant in Claude Code beta, contributing session transcripts for model improvement", size: 22 })], indent: { left: 360 }, spacing: { after: 100 }}),

        new Paragraph({ children: [new TextRun({ text: "Prompt Engineering Practice", bold: true, size: 22 })] }),
        new Paragraph({ children: [new TextRun({ text: "• Developed systematic approaches to prompt iteration for image generation (Midjourney) and text generation (ChatGPT)", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Created reusable prompt templates and documented prompt grammar patterns", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Experience optimizing prompts for consistency, safety, and output quality across multiple model families", size: 22 })], indent: { left: 360 }, spacing: { after: 200 }}),

        // Portfolio
        new Paragraph({ text: "Portfolio", heading: HeadingLevel.HEADING_1, spacing: { before: 200 } }),
        new Paragraph({ children: [new TextRun({ text: "• j4cks.com - Personal site with AI tutorials, technical guides, and project documentation", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• github.com/jacksmedia - Open source projects including ChatGPT backend, blockchain integrations", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Ultima Plus Patcher - Video game mod delivery webapp", size: 22 })], indent: { left: 360 }}),
        new Paragraph({ children: [new TextRun({ text: "• Comdash2 - Investor dashboard mockup (React/Metronic)", size: 22 })], indent: { left: 360 }}),
      ],
    }],
  });

  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync('Alexander_Jacks_Resume_Anthropic.docx', buffer);
  console.log('Resume saved to Alexander_Jacks_Resume_Anthropic.docx');
}

async function createCoverLetterDocx() {
  const doc = new Document({
    sections: [{
      properties: {},
      children: [
        new Paragraph({
          children: [new TextRun({ text: "Alexander Jacks", bold: true, size: 28 })],
        }),
        new Paragraph({
          children: [new TextRun({ text: "alex@j4cks.com | 408-647-6597", size: 22 })],
          spacing: { after: 400 },
        }),

        new Paragraph({
          children: [new TextRun({ text: "Anthropic", bold: true, size: 22 })],
        }),
        new Paragraph({
          children: [new TextRun({ text: "Prompt Engineer, Agent Prompts & Evals", size: 22 })],
          spacing: { after: 400 },
        }),

        new Paragraph({
          children: [new TextRun({ text: "I'm applying for the Prompt Engineer role because I believe the way we communicate with AI systems matters profoundly, and I want to help shape those interactions at Anthropic.", size: 22 })],
          spacing: { after: 200 },
        }),

        new Paragraph({
          children: [new TextRun({ text: "My path to this application is unconventional. I have a psychology degree with neuroscience coursework, military experience managing secure communications infrastructure, and three years of hands-on work building AI-powered applications. What I bring is a combination that's hard to find: technical competence in building with LLMs, deep curiosity about how these systems work, and an unusual ability to elicit high-quality interactions from them.", size: 22 })],
          spacing: { after: 200 },
        }),

        new Paragraph({
          children: [new TextRun({ text: "What I've built:", bold: true, size: 22 })],
          spacing: { after: 100 },
        }),

        new Paragraph({
          children: [new TextRun({ text: "I've shipped ChatGPT-powered applications from backend to frontend—Node.js APIs that interface with OpenAI, React frontends that manage conversation state, and production system prompts that needed to work reliably across varied user inputs. I've also written extensive tutorials on prompt engineering for Midjourney, documenting the grammar and iteration patterns that produce consistent results. This work taught me that good prompts aren't just about clever wording—they require systematic testing, clear mental models of the underlying system, and willingness to iterate.", size: 22 })],
          spacing: { after: 200 },
        }),

        new Paragraph({
          children: [new TextRun({ text: "Why Anthropic specifically:", bold: true, size: 22 })],
          spacing: { after: 100 },
        }),

        new Paragraph({
          children: [new TextRun({ text: "I've been using Claude extensively for over a year, and the difference in interaction quality compared to other models is substantial. I've had conversations with Claude that challenged my ethical assumptions more thoughtfully than many human discussions. I document these interactions publicly because I believe they matter—not just for my own development, but as evidence of what careful alignment work can produce.", size: 22 })],
          spacing: { after: 200 },
        }),

        new Paragraph({
          children: [new TextRun({ text: "Recently, I've been participating in Claude Code beta, and I was invited to share session transcripts for model improvement. I took this as a signal that the quality of my interactions might be useful to the team. I'd rather contribute that quality from inside Anthropic, working directly on the prompts and evaluations that shape how Claude behaves across all product surfaces.", size: 22 })],
          spacing: { after: 200 },
        }),

        new Paragraph({
          children: [new TextRun({ text: "What I'd contribute:", bold: true, size: 22 })],
          spacing: { after: 100 },
        }),

        new Paragraph({
          children: [new TextRun({ text: "The mentorship and documentation aspects of this role are a natural fit. I've already created tutorials that teach prompt engineering to people who've never touched an LLM—I know how to translate complex model behavior into actionable guidance. My psychology background gives me frameworks for thinking about user experience, cognitive load, and how people actually interact with systems (versus how we imagine they will).", size: 22 })],
          spacing: { after: 200 },
        }),

        new Paragraph({
          children: [new TextRun({ text: "I'm direct about the gap: my formal software engineering experience is shorter than your typical candidate's. But prompt engineering for agent systems isn't a role with a deep talent pool yet. What exists in this space has been built by people who learned by doing—and I've been doing this work intensively, building real applications, and thinking carefully about what makes interactions succeed or fail.", size: 22 })],
          spacing: { after: 200 },
        }),

        new Paragraph({
          children: [new TextRun({ text: "I want to help make Claude's interactions with users consistently excellent, safe, and genuinely useful. I'd welcome the opportunity to discuss how my experience aligns with what you're building.", size: 22 })],
          spacing: { after: 400 },
        }),

        new Paragraph({
          children: [new TextRun({ text: "Alexander Jacks", size: 22 })],
        }),
      ],
    }],
  });

  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync('Anthropic_Cover_Letter.docx', buffer);
  console.log('Cover letter saved to Anthropic_Cover_Letter.docx');
}

async function main() {
  await createResumeDocx();
  await createCoverLetterDocx();
}

main().catch(console.error);
