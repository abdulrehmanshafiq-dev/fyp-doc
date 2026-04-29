const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType,
  PageBreak, LevelFormat
} = require('/home/claude/.npm-global/lib/node_modules/docx');
const fs = require('fs');

const border = { style: BorderStyle.SINGLE, size: 1, color: "AAAAAA" };
const borders = { top: border, bottom: border, left: border, right: border };

function p(text, opts = {}) {
  return new Paragraph({
    alignment: opts.align || AlignmentType.LEFT,
    spacing: { before: opts.spaceBefore || 0, after: opts.spaceAfter || 120 },
    heading: opts.heading || undefined,
    children: [new TextRun({
      text: text,
      bold: opts.bold || false,
      italics: opts.italic || false,
      size: opts.size || 24,
      font: "Times New Roman",
    })]
  });
}

function heading(text, level) {
  return new Paragraph({
    heading: level,
    spacing: { before: 240, after: 120 },
    children: [new TextRun({ text, font: "Times New Roman", bold: true, size: level === HeadingLevel.HEADING_1 ? 32 : level === HeadingLevel.HEADING_2 ? 28 : 24 })]
  });
}

function centered(text, opts = {}) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: opts.spaceBefore || 0, after: opts.spaceAfter || 120 },
    children: [new TextRun({ text, bold: opts.bold || false, size: opts.size || 24, font: "Times New Roman" })]
  });
}

function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

function empty(n = 1) {
  return Array(n).fill(null).map(() => new Paragraph({ children: [new TextRun("")] }));
}

const doc = new Document({
  styles: {
    default: { document: { run: { font: "Times New Roman", size: 24 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: "Times New Roman", color: "000000" },
        paragraph: { spacing: { before: 360, after: 180 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Times New Roman", color: "000000" },
        paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: "Times New Roman", color: "000000" },
        paragraph: { spacing: { before: 180, after: 60 }, outlineLevel: 2 } },
    ]
  },
  numbering: {
    config: [
      { reference: "bullets",
        levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    children: [
      // ============ TITLE PAGE ============
      ...empty(4),
      centered("TITLE OF THE PROJECT/THESIS", { bold: true, size: 28, spaceBefore: 0, spaceAfter: 480 }),
      ...empty(2),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 480, after: 480 },
        children: [new TextRun({ text: "[GC University Lahore Logo]", italics: true, size: 22, font: "Times New Roman" })] }),
      ...empty(2),
      new Paragraph({ alignment: AlignmentType.LEFT, spacing: { before: 120, after: 120 },
        children: [
          new TextRun({ text: "Submitted by\t\t", size: 24, font: "Times New Roman" }),
          new TextRun({ text: "Student Name", size: 24, font: "Times New Roman" })
        ]
      }),
      new Paragraph({ alignment: AlignmentType.LEFT, spacing: { before: 120, after: 120 },
        children: [
          new TextRun({ text: "Roll. No\t\t\t", size: 24, font: "Times New Roman" }),
          new TextRun({ text: "123-BSCS-14", size: 24, font: "Times New Roman" })
        ]
      }),
      new Paragraph({ alignment: AlignmentType.LEFT, spacing: { before: 120, after: 120 },
        children: [
          new TextRun({ text: "Session\t\t\t", size: 24, font: "Times New Roman" }),
          new TextRun({ text: "2014 - 2018", size: 24, font: "Times New Roman" })
        ]
      }),
      new Paragraph({ alignment: AlignmentType.LEFT, spacing: { before: 120, after: 240 },
        children: [
          new TextRun({ text: "Supervised by\t\t", size: 24, font: "Times New Roman" }),
          new TextRun({ text: "abc", size: 24, font: "Times New Roman" })
        ]
      }),
      centered("Assistant Professor", { spaceAfter: 480 }),
      ...empty(2),
      centered("BS(HONS)", { bold: true, size: 24, spaceAfter: 60 }),
      centered("IN", { bold: true, size: 24, spaceAfter: 60 }),
      centered("COMPUTER SCIENCE", { bold: true, size: 24, spaceAfter: 480 }),
      ...empty(2),
      centered("DEPARTMENT OF COMPUTER SCIENCE", { bold: true, size: 26, spaceAfter: 60 }),
      centered("GC UNIVERSITY LAHORE", { bold: true, size: 26 }),
      pageBreak(),

      // ============ INNER TITLE PAGE ============
      ...empty(2),
      centered("Teachers Evaluation System", { bold: true, size: 28, spaceAfter: 240 }),
      centered("Submitted to GC University Lahore in partial fulfillment", { spaceAfter: 60 }),
      centered("of the requirements for the award of degree of", { spaceAfter: 60 }),
      centered("BS(HONS)", { bold: true, size: 24, spaceAfter: 60 }),
      centered("IN", { bold: true, size: 24, spaceAfter: 60 }),
      centered("COMPUTER SCIENCE", { bold: true, size: 24, spaceAfter: 360 }),
      new Paragraph({ alignment: AlignmentType.LEFT, spacing: { before: 120, after: 120 },
        children: [
          new TextRun({ text: "Submitted by\t\t", size: 24, font: "Times New Roman" }),
          new TextRun({ text: "Zainab", size: 24, font: "Times New Roman" })
        ]
      }),
      new Paragraph({ alignment: AlignmentType.LEFT, spacing: { before: 120, after: 120 },
        children: [
          new TextRun({ text: "Roll. No\t\t\t", size: 24, font: "Times New Roman" }),
          new TextRun({ text: "289-BSCS-15", size: 24, font: "Times New Roman" })
        ]
      }),
      new Paragraph({ alignment: AlignmentType.LEFT, spacing: { before: 120, after: 120 },
        children: [
          new TextRun({ text: "Session\t\t\t", size: 24, font: "Times New Roman" }),
          new TextRun({ text: "2019 - 2023", size: 24, font: "Times New Roman" })
        ]
      }),
      new Paragraph({ alignment: AlignmentType.LEFT, spacing: { before: 120, after: 480 },
        children: [
          new TextRun({ text: "Supervised by\t\t", size: 24, font: "Times New Roman" }),
          new TextRun({ text: "abc", size: 24, font: "Times New Roman" })
        ]
      }),
      centered("Assistant Professor", { spaceAfter: 480 }),
      ...empty(2),
      centered("DEPARTMENT OF COMPUTER SCIENCE", { bold: true, size: 26, spaceAfter: 60 }),
      centered("GC UNIVERSITY LAHORE", { bold: true, size: 26 }),
      pageBreak(),

      // ============ DECLARATION ============
      heading("Declaration", HeadingLevel.HEADING_1),
      p("I, ..... student of BS(Hons) in the subject of Computer Science session 2014-2018, hereby declare that the matter printed in this thesis titled, abc... is my own work and has not been printed, published and submitted as research work, thesis or publication in any form in any University, Research Institution etc in Pakistan or abroad.", { spaceAfter: 360 }),
      ...empty(2),
      new Paragraph({ spacing: { before: 240, after: 120 }, children: [
        new TextRun({ text: "Date: _______________\t\t\t\tSignatures of Deponent: _______________", size: 24, font: "Times New Roman" })
      ]}),
      pageBreak(),

      // ============ RESEARCH COMPLETION CERTIFICATE ============
      heading("Research Completion Certificate", HeadingLevel.HEADING_1),
      p("It is certified that the research work contained in this thesis titled US Collabz has been carried out by Muhammad Saman Saddiqui and Anas Sajid Roll. No 058-BSCS-16 and 100-BSCS-16 under my supervision.", { spaceAfter: 360 }),
      ...empty(2),
      p("Dr. Muhammad Ilyas Fakhir", { spaceAfter: 60 }),
      p("Assistant Professor", { spaceAfter: 60 }),
      p("Date: _______________", { spaceAfter: 360 }),
      ...empty(1),
      p("Submitted Through", { spaceAfter: 120 }),
      ...empty(1),
      new Paragraph({ spacing: { before: 60, after: 60 }, children: [
        new TextRun({ text: "Prof. Dr. Muhammad Waqas Anwar\t\t\tController of Examination", size: 24, font: "Times New Roman" })
      ]}),
      new Paragraph({ spacing: { before: 60, after: 60 }, children: [
        new TextRun({ text: "Chairperson\t\t\t\t\t\tGC University Lahore", size: 24, font: "Times New Roman" })
      ]}),
      new Paragraph({ spacing: { before: 60, after: 60 }, children: [
        new TextRun({ text: "Department of Computer Science", size: 24, font: "Times New Roman" })
      ]}),
      new Paragraph({ spacing: { before: 60, after: 60 }, children: [
        new TextRun({ text: "GC University Lahore", size: 24, font: "Times New Roman" })
      ]}),
      pageBreak(),

      // ============ ACKNOWLEDGEMENTS ============
      heading("Acknowledgements", HeadingLevel.HEADING_1),
      p("Optional", { italic: true }),
      pageBreak(),

      // ============ DEDICATION ============
      heading("Dedication", HeadingLevel.HEADING_1),
      p("OPTIONAL", { italic: true }),
      pageBreak(),

      // ============ ABSTRACT ============
      heading("Abstract", HeadingLevel.HEADING_1),
      p("abc.."),
      pageBreak(),

      // ============ TABLE OF CONTENTS ============
      heading("Contents", HeadingLevel.HEADING_1),
      p("Declaration\ti"),
      p("Research Completion Certificate\tii"),
      p("Acknowledgements\tiii"),
      p("Dedication\tiv"),
      p("Abstract\tv"),
      p("Contents\tvi"),
      p("List of Tables\tviii"),
      p("List of Figures\tix"),
      p("1   Introduction\t1"),
      p("    1.1   Introduction\t1"),
      p("        1.1.1   Abc\t1"),
      p("    1.2   Literature Review\t2"),
      p("2   Requirement Specification\t3"),
      p("    2.1   Functional Requirements\t3"),
      p("    2.2   Non-functional Requirements\t3"),
      p("3   Project Design\t4"),
      p("    3.1   Methodology\t4"),
      p("    3.2   Architecture Overview\t4"),
      p("    3.3   Design Description\t4"),
      p("4   Implementation and Evaluation\t5"),
      p("    4.1   Development Stages\t5"),
      p("        4.1.1   Stage abc..\t5"),
      p("        4.1.2   Stage def..\t6"),
      p("    4.2   System Integration\t6"),
      p("    4.3   User Interface\t6"),
      p("    4.4   Evaluation\t6"),
      p("    4.5   Unit Testing\t6"),
      p("    4.6   Functional Testing\t6"),
      p("        4.6.1   Testing Requirements\t6"),
      p("    4.7   Requirements\t6"),
      p("        4.7.1   Accurate Specified Run\t8"),
      p("        4.7.2   Synchronized Specification\t10"),
      p("5   Conclusion & Future Work\t12"),
      p("    5.1   Conclusion\t15"),
      p("A   Appendix Title Here\t16"),
      p("Bibliography\t17"),
      pageBreak(),

      // ============ LIST OF TABLES ============
      heading("List of Tables", HeadingLevel.HEADING_1),
      p("1.1   Summarized view of LTL and CTL\t2"),
      p("4.1   (a) Results after running the Transition System\t8"),
      p("4.2   (b) Results after running the Transition System\t9"),
      pageBreak(),

      // ============ LIST OF FIGURES ============
      heading("List of Figures", HeadingLevel.HEADING_1),
      p("1.1   Roomba - a mobile robot\t1"),
      p("1.2   History of Asimo\t2"),
      p("5.1   Result after simulation\t13"),
      p("5.2   Result after verification\t14"),
      pageBreak(),

      // ============ CHAPTER 1 ============
      heading("Chapter 1", HeadingLevel.HEADING_1),
      heading("Introduction", HeadingLevel.HEADING_1),

      heading("1.1  Introduction", HeadingLevel.HEADING_2),
      p("How to insert reference is illustrated here [1] remaining text contents"),

      heading("1.1.1  Abc", HeadingLevel.HEADING_3),
      p("Below are sample how to enter a figure in the document"),
      centered("[Figure 1.1: Roomba - a mobile robot]", { italic: true, spaceAfter: 240 }),
      centered("[Figure 1.2: History of Asimo]", { italic: true, spaceAfter: 240 }),
      p("How to insert a table in latex:"),

      // Table 1.1
      centered("Table 1.1: Summarized view of LTL and CTL", { bold: true, spaceAfter: 120 }),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2340, 3510, 3510],
        rows: [
          new TableRow({
            tableHeader: true,
            children: [
              new TableCell({ borders, width: { size: 2340, type: WidthType.DXA },
                shading: { fill: "D5E8F0", type: ShadingType.CLEAR },
                margins: { top: 80, bottom: 80, left: 120, right: 120 },
                children: [new Paragraph({ children: [new TextRun({ text: "Aspect", bold: true, font: "Times New Roman", size: 24 })] })] }),
              new TableCell({ borders, width: { size: 3510, type: WidthType.DXA },
                shading: { fill: "D5E8F0", type: ShadingType.CLEAR },
                margins: { top: 80, bottom: 80, left: 120, right: 120 },
                children: [new Paragraph({ children: [new TextRun({ text: "Linear time", bold: true, font: "Times New Roman", size: 24 })] })] }),
              new TableCell({ borders, width: { size: 3510, type: WidthType.DXA },
                shading: { fill: "D5E8F0", type: ShadingType.CLEAR },
                margins: { top: 80, bottom: 80, left: 120, right: 120 },
                children: [new Paragraph({ children: [new TextRun({ text: "Branching time", bold: true, font: "Times New Roman", size: 24 })] })] }),
            ]
          }),
          new TableRow({ children: [
            new TableCell({ borders, width: { size: 2340, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Behaviour in states", bold: true, font: "Times New Roman", size: 24 })] })] }),
            new TableCell({ borders, width: { size: 3510, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Path based", font: "Times New Roman", size: 24 })] })] }),
            new TableCell({ borders, width: { size: 3510, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "State based", font: "Times New Roman", size: 24 })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, width: { size: 2340, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Fairness", bold: true, font: "Times New Roman", size: 24 })] })] }),
            new TableCell({ borders, width: { size: 3510, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "No special techniques needed", font: "Times New Roman", size: 24 })] })] }),
            new TableCell({ borders, width: { size: 3510, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Special techniques needed", font: "Times New Roman", size: 24 })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, width: { size: 2340, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Implementation relation", bold: true, font: "Times New Roman", size: 24 })] })] }),
            new TableCell({ borders, width: { size: 3510, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "Trace inclusion", font: "Times New Roman", size: 24 })] })] }),
            new TableCell({ borders, width: { size: 3510, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: "simulation and bisimulation", font: "Times New Roman", size: 24 })] })] }),
          ]}),
        ]
      }),
      ...empty(1),

      heading("1.2  Literature Review", HeadingLevel.HEADING_2),
      pageBreak(),

      // ============ CHAPTER 2 ============
      heading("Chapter 2", HeadingLevel.HEADING_1),
      heading("Requirement Specification", HeadingLevel.HEADING_1),

      heading("2.1  Functional Requirements", HeadingLevel.HEADING_2),
      p("The functional requirements"),

      heading("2.2  Non-functional Requirements", HeadingLevel.HEADING_2),
      p("The Non-Functional requirements"),
      pageBreak(),

      // ============ CHAPTER 3 ============
      heading("Chapter 3", HeadingLevel.HEADING_1),
      heading("Project Design", HeadingLevel.HEADING_1),

      heading("3.1  Methodology", HeadingLevel.HEADING_2),

      heading("3.2  Architecture Overview", HeadingLevel.HEADING_2),
      p("A sample for mathematical writing"),
      p("A team of three robots moving in an environment that is modelled by G. Motion primitives of robots are given by the transition system T=(Q\u1D40, q\u2080\u1D40, \u03B4\u1D40, \u03A0\u1D40, L\u1D40, w\u1D40), where Q\u1D40\u2286V, q\u2080\u1D40 is the initial vertex, \u03B4\u1D40\u2286e is a relation that models the capabilities of robot to move along the vertices, \u03A0\u1D40\u2286\u03A0 presents the set of propositions that a robot satisfies, L\u1D40 is mapping that how propositions are satisfied at some vertex and w\u1D40 is weight that a robot went from one vertex to another."),

      heading("3.3  Design Description", HeadingLevel.HEADING_2),
      p("Another format"),
      p("\u03C6 := \u03C8 \u2227 GF \u03C3\t\t\t\t\t\t\t\t(3.1)"),
      pageBreak(),

      // ============ CHAPTER 4 ============
      heading("Chapter 4", HeadingLevel.HEADING_1),
      heading("Implementation and Evaluation", HeadingLevel.HEADING_1),

      heading("4.1  Development Stages", HeadingLevel.HEADING_2),
      p("the following ..."),

      heading("4.1.1  Stage abc..", HeadingLevel.HEADING_3),
      p("Another example how to add reference"),
      p("The concept is given in [?]"),

      heading("4.1.2  Stage def..", HeadingLevel.HEADING_3),

      heading("4.2  System Integration", HeadingLevel.HEADING_2),
      heading("4.3  User Interface", HeadingLevel.HEADING_2),
      heading("4.4  Evaluation", HeadingLevel.HEADING_2),
      heading("4.5  Unit Testing", HeadingLevel.HEADING_2),
      heading("4.6  Functional Testing", HeadingLevel.HEADING_2),
      heading("4.6.1  Testing Requirements", HeadingLevel.HEADING_3),
      heading("4.7  Requirements", HeadingLevel.HEADING_2),
      p("Some more samples of tables"),
      p("Another sample for Table"),
      p("Algorithm 1: Group-TS", { bold: true }),
      p("Input: Transition system of each member {T1, T2, T3}."),
      p("Output: Combined Transition System of members that is T."),
      p("1.  Let m = 1, 2, 3"),
      p("2.  q\u2080T = q\u2080m."),
      p("3.  recursive search on T starting from initial state (q\u2080T)."),
      p("4.  qm \u2208 q."),
      p("5.  The transition of Tm is defined as \u2192m. where \u2192m = (q,q')"),
      p("6.  \u03C4 : set of possible transitions and \u2192m \u2208 \u03C4 then do."),
      p("7.  \u03C9 = minimum weight of \u2192m when the robot finds some region."),
      p("8.  Find new state of transition system that is q' and if q' not exists then."),
      p("9.  Insert the state q' to T."),
      p("10. Insert new transition to \u03B4T with assigning the weight \u03C9. where \u03B4T is the set of transitions."),
      p("11. prolong search from new state q'"),
      p("12. else if there is no transition for (q,q') then"),
      p("13. Include transition that is from (q,q') to \u03B4T with assigning the weight \u03C9"),
      ...empty(1),

      centered("Table 4.1: (a) Results after running the Transition System", { bold: true, spaceAfter: 120 }),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [900, 900, 900, 900, 900, 900, 900, 900, 900, 660],
        rows: [
          new TableRow({ tableHeader: true, children: ["T","0","2","3","4","6","8","10","..."].map((t, i) => new TableCell({
            borders, width: { size: i === 8 ? 660 : 900, type: WidthType.DXA },
            shading: { fill: "D5E8F0", type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: t, bold: true, font: "Times New Roman", size: 18 })] })]
          }))}),
          new TableRow({ children: ["r*group","q0,q0,q0","q1,q1,q1","q1q01,q2,q3","q0,q1,q2","q1,q0,q3","q0,q1,q2","q1,q0,q3","..."].map((t, i) => new TableCell({
            borders, width: { size: i === 8 ? 660 : 900, type: WidthType.DXA },
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [new Paragraph({ children: [new TextRun({ text: t, font: "Times New Roman", size: 16 })] })]
          }))}),
          new TableRow({ children: ["LT(.)",".","\u03C11,\u03C12,\u03C14,\u03C3","\u03C13,\u03C15","\u03C12,\u03C16,\u03C3","\u03C11,\u03C15,\u03C3","\u03C12,\u03C16,\u03C3","\u03C11,\u03C15,\u03C3","..."].map((t, i) => new TableCell({
            borders, width: { size: i === 8 ? 660 : 900, type: WidthType.DXA },
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [new Paragraph({ children: [new TextRun({ text: t, font: "Times New Roman", size: 16 })] })]
          }))}),
          new TableRow({ children: ["r1*","q0","q1",".","q0","q1","q0","q1","..."].map((t, i) => new TableCell({
            borders, width: { size: i === 8 ? 660 : 900, type: WidthType.DXA },
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [new Paragraph({ children: [new TextRun({ text: t, font: "Times New Roman", size: 16 })] })]
          }))}),
          new TableRow({ children: ["r2*","q0","q1","q2","q1","q0","q1","q0","..."].map((t, i) => new TableCell({
            borders, width: { size: i === 8 ? 660 : 900, type: WidthType.DXA },
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [new Paragraph({ children: [new TextRun({ text: t, font: "Times New Roman", size: 16 })] })]
          }))}),
          new TableRow({ children: ["r3*","q0","q1","q3","q1","q0","q1","q0","..."].map((t, i) => new TableCell({
            borders, width: { size: i === 8 ? 660 : 900, type: WidthType.DXA },
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [new Paragraph({ children: [new TextRun({ text: t, font: "Times New Roman", size: 16 })] })]
          }))}),
        ]
      }),
      ...empty(1),

      p("We assume in Table 4.1 the first row shows the time when the transition occur, second row represents the run r*group, third row corresponds to the satisfied propositions, and last three rows shows the separate run of these three robots. We observed in the optimal run that (q0,q0,q0), (q1,q1,q1), (q1q01,q2,q3) is prefix and (q0,q1,q2), (q1,q0,q3) is suffix cycle and that will be repeated an infinite number of times. The given time which satisfies the \u03C3 is T\u03C3 = {2,4,6,8,10,...} and the function defined in (3.2) is C(T) = 2."),
      p("Now, the time sequence when \u03C3 is repeatedly satisfied is T\u03C3 = {2,4,6,8,10,...} and cost function is given as;"),
      p("C(T) = lim\u2096\u2192+\u221E (T(k+1) - T(k))"),
      p("     = T(k+1) - T(k)"),
      p("     = 4 - 2 = 2"),
      p("As C(T) = 2 is the obtained function where the \u03C3 is repeatedly satisfied. At t=3, robot2 has reached at q2 while the robot1 is still moving from q1 to q0, therefore r1* has no correlated state to t=3."),

      heading("4.7.1  Accurate Specified Run", HeadingLevel.HEADING_3),
      p("In Algorithm.2 the exact solution is summarized and it shows that a particular solution is given to a specified problem for that case where robots have exact time information."),
      p("Algorithm 2: Accurate-Run", { bold: true }),
      p("Input: {T1,T2, T3} & LTL formula \u03C6."),
      p("Result: Different runs of each system in the form {r1*,r2*,r3*} that satisfies \u03C6."),
      p("1.  n = 1, 2, 3"),
      p("2.  Model the group transition system T."),
      p("3.  Now search runs r*group for the system as done in Table.1."),
      p("4.  Trace runs r*group on the transition systems Tn to obtain the runs rn*."),
      p("5.  Then find obtained function where \u03C3 is satisfied."),
      p("As the grouped transition system T is constructed by using Algorithm.1 to model the team. After that we obtain a run r*group on T that satisfies the LTL formula."),
      ...empty(1),

      centered("Table 4.2: (b) Results after running the Transition System", { bold: true, spaceAfter: 120 }),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [820, 820, 820, 820, 820, 820, 820, 820, 820, 820, 600],
        rows: [
          new TableRow({ tableHeader: true, children: ["T","0","2","3","4","5","6","7","8","9","..."].map((t, i) => new TableCell({
            borders, width: { size: i === 10 ? 600 : 820, type: WidthType.DXA },
            shading: { fill: "D5E8F0", type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 60, right: 60 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: t, bold: true, font: "Times New Roman", size: 16 })] })]
          }))}),
          new TableRow({ children: ["r*group","q0,q0,q0","q1,q1,q1","q1q01,q2,q3","q0,q1,q2","q0q11,q2,q3","q1,q1,q1","q1q01,q2,q3","q0,q1,q2","q0q11,q2,q3","..."].map((t, i) => new TableCell({
            borders, width: { size: i === 10 ? 600 : 820, type: WidthType.DXA },
            margins: { top: 60, bottom: 60, left: 60, right: 60 },
            children: [new Paragraph({ children: [new TextRun({ text: t, font: "Times New Roman", size: 14 })] })]
          }))}),
          new TableRow({ children: ["LT(.)",".","\u03C11,\u03C12,\u03C14,\u03C3","\u03C13,\u03C15","\u03C12,\u03C16,\u03C3","\u03C13,\u03C15","\u03C11,\u03C12,\u03C14,\u03C3","\u03C13,\u03C15","\u03C12,\u03C16,\u03C3","\u03C13,\u03C15","..."].map((t, i) => new TableCell({
            borders, width: { size: i === 10 ? 600 : 820, type: WidthType.DXA },
            margins: { top: 60, bottom: 60, left: 60, right: 60 },
            children: [new Paragraph({ children: [new TextRun({ text: t, font: "Times New Roman", size: 14 })] })]
          }))}),
          new TableRow({ children: ["r1*","q0","q1",".","q0",".","q1",".","q0",".","..."].map((t, i) => new TableCell({
            borders, width: { size: i === 10 ? 600 : 820, type: WidthType.DXA },
            margins: { top: 60, bottom: 60, left: 60, right: 60 },
            children: [new Paragraph({ children: [new TextRun({ text: t, font: "Times New Roman", size: 14 })] })]
          }))}),
          new TableRow({ children: ["r2*","q0","q1","q2","q1","q2","q1","q2","q1","q2","..."].map((t, i) => new TableCell({
            borders, width: { size: i === 10 ? 600 : 820, type: WidthType.DXA },
            margins: { top: 60, bottom: 60, left: 60, right: 60 },
            children: [new Paragraph({ children: [new TextRun({ text: t, font: "Times New Roman", size: 14 })] })]
          }))}),
          new TableRow({ children: ["r3*","q0","q1","q3","q1","q3","q1","q3","q1","q3","..."].map((t, i) => new TableCell({
            borders, width: { size: i === 10 ? 600 : 820, type: WidthType.DXA },
            margins: { top: 60, bottom: 60, left: 60, right: 60 },
            children: [new Paragraph({ children: [new TextRun({ text: t, font: "Times New Roman", size: 14 })] })]
          }))}),
        ]
      }),
      ...empty(1),

      p("Now similarly in Table 4.2 the first row shows the time when the transition occur, second row represents the run r*group, third row corresponds to the satisfied propositions, and last three rows shows the separate run of three robots. As we observed in the optimal run that (q0,q0,q0), (q1,q1,q1) is the prefix and (q1q01,q2,q3), (q0,q1,q2), (q0q11,q2,q3), (q1,q1,q1) is the suffix cycle and that will be repeated an infinite number of times. The given time which satisfies the \u03C3 is T\u03C3 = {2,4,6,8,10,...} and the function defined in (3.2) is C(T) = 2."),
      p("Now as we done in Table 4.1 similarly the same procedure for this run shown in Table 4.2, the time sequence when \u03C3 is repeatedly satisfied is T\u03C3 = {2,4,6,8,10,...} and cost function is given as;"),
      p("C(T) = lim\u2096\u2192+\u221E (T(k+1) - T(k))"),
      p("     = T(k+1) - T(k)"),
      p("     = 4 - 2 = 2"),
      p("As C(T) = 2 is the obtained function where the \u03C3 is repeatedly satisfied."),
      p("For some applications including new states and corresponding transitions to the structure of the robotic system may indicate to introducing advance stages or motion commands at some lower level. So the proper way in which the changes of these models are strictly application specific and we do not consider such details in our work. Assuming that these changes can be implemented in future."),

      heading("4.7.2  Synchronized Specification", HeadingLevel.HEADING_3),
      p("If there is a situation in which robots are moving at uncertain time and \u03C6 is not satisfied then we consider individual synchronization run for the robots that helps in guarantee the correctness of the model. In Algorithm.3 the protocols which is followed by the robots for synchronization in the field."),
      p("Algorithm 3: Synchronized-Move", { bold: true }),
      p("Input: ri and sequence si of roboti"),
      p("Result: Simple synchronized moves for each robot that satisfies \u03C6."),
      p("Initialized z at 0 and while True do"),
      p("1.  report all the members."),
      p("2.  wait until all members received their information message."),
      p("3.  after satisfying propositions at r\u1D7Ai create a transition to r\u1D7A\u207A\u00B9i."),
      p("4.  z = z+1."),
      pageBreak(),

      // ============ CHAPTER 5 ============
      heading("Chapter 5", HeadingLevel.HEADING_1),
      heading("Conclusion & Future Work", HeadingLevel.HEADING_1),
      centered("[Figure 5.1: Result after simulation]", { italic: true, spaceAfter: 240 }),
      centered("[Figure 5.2: Result after verification]", { italic: true, spaceAfter: 240 }),

      heading("5.1  Conclusion", HeadingLevel.HEADING_2),
      p("A method is presented in this work for modeling the concurrent activities of a group of robots using temporal logics. The specifications are expressed in LTL formula and an algorithm is provided to model the transition system for the group of robots. Our method is optimal in a computational way as compared to previous methods, in which they constructed a model that captures all group members and their mission specification. The main drawback is the complexity of previous models that are time consuming processes."),
      p("Our approach is optimal to handle such cases where robots can take an action after confirmation of path availability according to the plan, and in some applications they has practical value where a series of different tasks performed by multiple robots in an environment. For some applications including new states and corresponding transitions to the structure of the robotic system may indicate to introducing advance stages or motion commands at some lower level. So the proper way in which the changes of these models are strictly application specific and we do not consider such details in our work. Assuming that these changes can be implemented in future."),
      pageBreak(),

      // ============ APPENDIX ============
      heading("Appendix A", HeadingLevel.HEADING_1),
      heading("Appendix Title Here", HeadingLevel.HEADING_1),
      p("Write your Appendix content here."),
      pageBreak(),

      // ============ BIBLIOGRAPHY ============
      heading("Bibliography", HeadingLevel.HEADING_1),
      p("[1] http://scribd.com"),
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("/mnt/user-data/outputs/thesis_template.docx", buffer);
  console.log("Done!");
}).catch(err => console.error(err));