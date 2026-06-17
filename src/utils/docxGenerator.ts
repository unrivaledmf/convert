import { Document, HeadingLevel, Packer, Paragraph, TextRun, Table, TableRow, TableCell, BorderStyle, WidthType, AlignmentType, Math as DocxMath, MathRun, MathFraction } from "docx";
import { saveAs } from "file-saver";
import { ExportSettings, CM_TO_TWIP, PT_TO_HALF_PT } from "../types";
import { mapTextEquationToLatex } from "./mathParser";
import { buildMathObjectFromLatex } from "./latexParser";

function buildEquationBlock(mathObj: any, eqNumber: string, settings: ExportSettings) {
  const childrenNodes = Array.isArray(mathObj) ? mathObj : [mathObj];
  const isLeftAlign = settings.equation.alignEq === AlignmentType.LEFT;

  if (!eqNumber) {
    return new Paragraph({
      children: childrenNodes,
      alignment: settings.equation.alignEq,
      indent: isLeftAlign && settings.equation.indentLeft > 0 ? { left: Math.round(settings.equation.indentLeft * CM_TO_TWIP) } : undefined,
      spacing: { before: Math.round(settings.equation.spaceBefore * 20), after: Math.round(settings.equation.spaceAfter * 20) },
    });
  }

  if (isLeftAlign) {
    return new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: {
        top: { style: BorderStyle.NONE, size: 0, color: "auto" },
        bottom: { style: BorderStyle.NONE, size: 0, color: "auto" },
        left: { style: BorderStyle.NONE, size: 0, color: "auto" },
        right: { style: BorderStyle.NONE, size: 0, color: "auto" },
        insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "auto" },
        insideVertical: { style: BorderStyle.NONE, size: 0, color: "auto" },
      },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              width: { size: 85, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  children: childrenNodes,
                  alignment: AlignmentType.LEFT,
                  indent: settings.equation.indentLeft > 0 ? { left: Math.round(settings.equation.indentLeft * CM_TO_TWIP) } : undefined,
                })
              ],
              verticalAlign: "center",
              borders: { top: { style: BorderStyle.NONE, size: 0, color: "auto" }, bottom: { style: BorderStyle.NONE, size: 0, color: "auto" }, left: { style: BorderStyle.NONE, size: 0, color: "auto" }, right: { style: BorderStyle.NONE, size: 0, color: "auto" } }
            }),
            new TableCell({
              width: { size: 15, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  text: eqNumber,
                  alignment: AlignmentType.RIGHT,
                  style: "StandardBody"
                })
              ],
              verticalAlign: "center",
              borders: { top: { style: BorderStyle.NONE, size: 0, color: "auto" }, bottom: { style: BorderStyle.NONE, size: 0, color: "auto" }, left: { style: BorderStyle.NONE, size: 0, color: "auto" }, right: { style: BorderStyle.NONE, size: 0, color: "auto" } }
            })
          ]
        })
      ]
    });
  }
  
  const isRightAlign = settings.equation.alignEq === AlignmentType.RIGHT;
  if (isRightAlign) {
    return new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: {
        top: { style: BorderStyle.NONE, size: 0, color: "auto" },
        bottom: { style: BorderStyle.NONE, size: 0, color: "auto" },
        left: { style: BorderStyle.NONE, size: 0, color: "auto" },
        right: { style: BorderStyle.NONE, size: 0, color: "auto" },
        insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "auto" },
        insideVertical: { style: BorderStyle.NONE, size: 0, color: "auto" },
      },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              width: { size: 85, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  children: childrenNodes,
                  alignment: AlignmentType.RIGHT,
                })
              ],
              verticalAlign: "center",
              borders: { top: { style: BorderStyle.NONE, size: 0, color: "auto" }, bottom: { style: BorderStyle.NONE, size: 0, color: "auto" }, left: { style: BorderStyle.NONE, size: 0, color: "auto" }, right: { style: BorderStyle.NONE, size: 0, color: "auto" } }
            }),
            new TableCell({
              width: { size: 15, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  text: eqNumber,
                  alignment: AlignmentType.RIGHT,
                  style: "StandardBody"
                })
              ],
              verticalAlign: "center",
              borders: { top: { style: BorderStyle.NONE, size: 0, color: "auto" }, bottom: { style: BorderStyle.NONE, size: 0, color: "auto" }, left: { style: BorderStyle.NONE, size: 0, color: "auto" }, right: { style: BorderStyle.NONE, size: 0, color: "auto" } }
            })
          ]
        })
      ]
    });
  }

  // To perfectly center the math object and right align the equation number,
  // we use a 1x3 borderless table. This is the most reliable method in an OMML Docx format.
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.NONE, size: 0, color: "auto" },
      bottom: { style: BorderStyle.NONE, size: 0, color: "auto" },
      left: { style: BorderStyle.NONE, size: 0, color: "auto" },
      right: { style: BorderStyle.NONE, size: 0, color: "auto" },
      insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "auto" },
      insideVertical: { style: BorderStyle.NONE, size: 0, color: "auto" },
    },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 15, type: WidthType.PERCENTAGE },
            children: [new Paragraph("")],
            borders: { top: { style: BorderStyle.NONE, size: 0, color: "auto" }, bottom: { style: BorderStyle.NONE, size: 0, color: "auto" }, left: { style: BorderStyle.NONE, size: 0, color: "auto" }, right: { style: BorderStyle.NONE, size: 0, color: "auto" } }
          }),
          new TableCell({
            width: { size: 70, type: WidthType.PERCENTAGE },
            children: [
              new Paragraph({
                children: childrenNodes,
                alignment: AlignmentType.CENTER,
              })
            ],
            verticalAlign: "center",
            borders: { top: { style: BorderStyle.NONE, size: 0, color: "auto" }, bottom: { style: BorderStyle.NONE, size: 0, color: "auto" }, left: { style: BorderStyle.NONE, size: 0, color: "auto" }, right: { style: BorderStyle.NONE, size: 0, color: "auto" } }
          }),
          new TableCell({
            width: { size: 15, type: WidthType.PERCENTAGE },
            children: [
              new Paragraph({
                text: eqNumber,
                alignment: AlignmentType.RIGHT,
                style: "StandardBody"
              })
            ],
            verticalAlign: "center",
            borders: { top: { style: BorderStyle.NONE, size: 0, color: "auto" }, bottom: { style: BorderStyle.NONE, size: 0, color: "auto" }, left: { style: BorderStyle.NONE, size: 0, color: "auto" }, right: { style: BorderStyle.NONE, size: 0, color: "auto" } }
          })
        ]
      })
    ]
  });
}

function parseMarkdownInlineToRuns(text: string): TextRun[] {
  const runs: TextRun[] = [];
  let currentText = "";
  let i = 0;
  
  while (i < text.length) {
    if (text.substring(i).startsWith("**")) {
      if (currentText) {
        runs.push(new TextRun({ text: currentText }));
        currentText = "";
      }
      i += 2;
      const endBold = text.indexOf("**", i);
      if (endBold !== -1) {
        runs.push(new TextRun({ text: text.substring(i, endBold), bold: true }));
        i = endBold + 2;
      } else {
        currentText += "**";
      }
    } else if (text.substring(i).startsWith("*")) {
      if (currentText) {
        runs.push(new TextRun({ text: currentText }));
        currentText = "";
      }
      i += 1;
      const endItalic = text.indexOf("*", i);
      if (endItalic !== -1) {
        runs.push(new TextRun({ text: text.substring(i, endItalic), italics: true }));
        i = endItalic + 1;
      } else {
        currentText += "*";
      }
    } else {
      currentText += text[i];
      i++;
    }
  }

  if (currentText) {
     runs.push(new TextRun({ text: currentText }));
  }
  return runs;
}

export const generateDocx = async (rawText: string, settings: ExportSettings) => {
  const processedText = rawText;

  const lines = processedText.split("\n").map(l => l.trimEnd());
  const docElements: any[] = [];
  
  let currentChapterNumber = 0;
  let currentChapterEqCounter = 0;
  let globalEqCounter = 0;
  
  let i = 0;
  while (i < lines.length) {
    const line = lines[i];

    if (!line) {
      i++;
      continue;
    }

    if (line === "---") {
      docElements.push(new Paragraph({ pageBreakBefore: true }));
      i++;
      continue;
    }

    // Heading 1
    if (line.startsWith("# ")) {
      currentChapterNumber++;
      currentChapterEqCounter = 0;
      docElements.push(
        new Paragraph({
          text: line.substring(2).trim(),
          heading: HeadingLevel.HEADING_1,
          alignment: settings.h1.align,
          spacing: { before: Math.round(settings.h1.spaceBefore * 20), after: Math.round(settings.h1.spaceAfter * 20) },
          pageBreakBefore: settings.h1.pageBreak,
        })
      );
      i++;
      continue;
    }

    // Heading 2
    if (line.startsWith("## ")) {
      docElements.push(
        new Paragraph({
          text: line.substring(3).trim(),
          heading: HeadingLevel.HEADING_2,
          alignment: settings.h2.align,
          spacing: { before: Math.round(settings.h2.spaceBefore * 20), after: Math.round(settings.h2.spaceAfter * 20) },
        })
      );
      i++;
      continue;
    }

    // Heading 3
    if (line.startsWith("### ")) {
      docElements.push(
        new Paragraph({
          text: line.substring(4).trim(),
          heading: HeadingLevel.HEADING_3,
          alignment: settings.h3.align,
          spacing: { before: Math.round(settings.h3.spaceBefore * 20), after: Math.round(settings.h3.spaceAfter * 20) },
        })
      );
      i++;
      continue;
    }

    // Heading 4
    if (line.startsWith("#### ")) {
      docElements.push(
        new Paragraph({
          text: line.substring(5).trim(),
          heading: HeadingLevel.HEADING_4,
          alignment: settings.h4.align,
          spacing: { before: Math.round(settings.h4.spaceBefore * 20), after: Math.round(settings.h4.spaceAfter * 20) },
        })
      );
      i++;
      continue;
    }

    // Heading 4 - Fallback for short bold lines (< 8 words)
    if (line.startsWith("**") && line.endsWith("**") && line.length > 4 && line.split(/\s+/).length < 8) {
      docElements.push(
        new Paragraph({
          text: line.substring(2, line.length - 2).trim(),
          heading: HeadingLevel.HEADING_4,
          alignment: settings.h4.align,
          spacing: { before: Math.round(settings.h4.spaceBefore * 20), after: Math.round(settings.h4.spaceAfter * 20) },
        })
      );
      i++;
      continue;
    }

    // Table
    if (line.startsWith("|") && line.endsWith("|")) {
      const tableRows = [];
      let isHeader = true;
      let j = i;
      while (j < lines.length && lines[j].startsWith("|") && lines[j].endsWith("|")) {
        const rowText = lines[j];
        if (rowText.includes("---")) { 
          // Markdown divider
          j++;
          isHeader = false;
          continue; 
        }

        const cellsText = rowText.split("|").filter((_, idx, arr) => idx !== 0 && idx !== arr.length - 1);
        
        let borderObj = undefined;
        if (settings.table.border === "none") {
           borderObj = { top: { style: BorderStyle.NONE, size: 0, color: "auto" }, bottom: { style: BorderStyle.NONE, size: 0, color: "auto" }, left: { style: BorderStyle.NONE, size: 0, color: "auto" }, right: { style: BorderStyle.NONE, size: 0, color: "auto" }, insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "auto" }, insideVertical: { style: BorderStyle.NONE, size: 0, color: "auto" } };
        } else if (settings.table.border === "header" && !isHeader) {
           borderObj = { top: { style: BorderStyle.NONE, size: 0, color: "auto" }, bottom: { style: BorderStyle.NONE, size: 0, color: "auto" }, left: { style: BorderStyle.NONE, size: 0, color: "auto" }, right: { style: BorderStyle.NONE, size: 0, color: "auto" }, insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "auto" }, insideVertical: { style: BorderStyle.NONE, size: 0, color: "auto" } };
        }

        tableRows.push(
          new TableRow({
            children: cellsText.map(cellText => {
              const cleanedText = cellText.trim();
              const isNumber = !isNaN(Number(cleanedText));
              const align = isNumber ? AlignmentType.CENTER : settings.table.alignContent;

              return new TableCell({
                children: [new Paragraph({ 
                  text: cleanedText, 
                  alignment: align,
                  style: "TableText" 
                })],
                borders: borderObj,
                verticalAlign: "center",
              });
            }),
          })
        );
        j++;
      }
      
      const widthVal = 100;
      docElements.push(
        new Table({
          rows: tableRows,
          width: { size: widthVal, type: WidthType.PERCENTAGE },
          borders: settings.table.border === "header" ? { insideHorizontal: { style: BorderStyle.SINGLE, size: 1, color: "000000" } } : undefined,
        })
      );
      
      i = j;
      continue;
    }

    // Detect LaTeX Blocks
    if (line.trim().startsWith("$$") || line.trim().startsWith("\\[") || line.trim().startsWith("\\begin{equation}")) {
      let isLatexBlock = true;
      let latexContent = line.trim();
      let peek = i + 1;
      let closed = false;
      
      const isInlineClosed = 
         (latexContent.startsWith("$$") && latexContent.endsWith("$$") && latexContent.length > 2) ||
         (latexContent.startsWith("\\[") && latexContent.endsWith("\\]") && latexContent.length > 2) ||
         (latexContent.startsWith("\\begin{equation}") && latexContent.includes("\\end{equation}"));
         
      if (!isInlineClosed) {
          while (peek < lines.length) {
            latexContent += "\n" + lines[peek];
            if (lines[peek].trim().endsWith("$$") || lines[peek].trim().endsWith("\\]") || lines[peek].trim().includes("\\end{equation}")) {
              closed = true;
              i = peek;
              break;
            }
            peek++;
          }
          if (!closed) {
             i = peek; // End of file
          }
      }

      globalEqCounter++;
      let finalNumber = `(${globalEqCounter})`;
      if (settings.equation.numberingStyle === "chapter") {
        currentChapterEqCounter++;
        const chapStr = currentChapterNumber > 0 ? currentChapterNumber : 1;
        finalNumber = `(${chapStr}.${currentChapterEqCounter})`;
      } else if (settings.equation.numberingStyle === "keep") {
        finalNumber = "";
      }

      const mathObj = buildMathObjectFromLatex(latexContent);
      
      if (settings.equation.spaceBefore > 0) {
         docElements.push(new Paragraph({ spacing: { before: Math.round(settings.equation.spaceBefore * 20) } }));
      }
      docElements.push(buildEquationBlock(mathObj, finalNumber, settings));
      if (settings.equation.spaceAfter > 0) {
         docElements.push(new Paragraph({ spacing: { after: Math.round(settings.equation.spaceAfter * 20) } }));
      }

      i++;
      continue;
    }

    // Equations (Strict Format: Ends with "(N)" or "...(N)")
    // Any line not ending with this pattern is treated as text.
    const eqSuffixMatch = line.match(/^(.*?)\s*(?:\.\.\.)?\s*\(([^)]+)\)$/);

    if (eqSuffixMatch) {
      let eqTextLine = eqSuffixMatch[1].trim();
      let originalNumber = eqSuffixMatch[2].trim();
      
      // If it doesn't have an equal sign, it's not an equation
      const hasMathOp = eqTextLine.includes("=");
      const isCitation = /^\d{4}$/.test(originalNumber) || /^[A-Za-z\s&.,]+,\s*\d{4}[a-z]?$/.test(originalNumber);
      const isShort = eqTextLine.split(/\s+/).length < 35; // Equations shouldn't have too many words, but 15 is too restrictive
      
      if (hasMathOp && !isCitation && isShort && !line.trim().startsWith("* ") && !line.trim().startsWith("- ") && !/^\d+\.\s/.test(line.trim())) {
        let finalNumber = `(${originalNumber})`;
        if (settings.equation.numberingStyle === "global") {
        globalEqCounter++;
        finalNumber = `(${globalEqCounter})`;
      } else if (settings.equation.numberingStyle === "chapter") {
        currentChapterEqCounter++;
        const chapStr = currentChapterNumber > 0 ? currentChapterNumber : 1;
        finalNumber = `(${chapStr}.${currentChapterEqCounter})`;
      } else if (settings.equation.numberingStyle === "keep") {
        finalNumber = `(${originalNumber})`;
      }

      let latexEq = eqTextLine;
      let annotation = "";
      if (eqTextLine.includes("(GPa, untuk RMR89 > 50)")) {
        latexEq = eqTextLine.replace("(GPa, untuk RMR89 > 50)", "").trim();
        annotation = "   (GPa, untuk RMR89 > 50)";
      }

      // Convert text to latex notation using the specialized mapping function
      const latexContent = mapTextEquationToLatex(latexEq);
      const mathObj = buildMathObjectFromLatex(latexContent);

      const blockChildren = [mathObj];
      if (annotation) {
         blockChildren.push(new TextRun({ text: annotation, italics: true }));
      }

      if (settings.equation.spaceBefore > 0) {
         docElements.push(new Paragraph({ spacing: { before: Math.round(settings.equation.spaceBefore * 20) } }));
      }

      // Build the table with children correctly
      const eqBlock = buildEquationBlock(blockChildren, finalNumber, settings);
      docElements.push(eqBlock);
      
      // Add post-spacing
      if (settings.equation.spaceAfter > 0) {
         docElements.push(new Paragraph({ spacing: { after: Math.round(settings.equation.spaceAfter * 20) } }));
      }

      i++;
      continue;
      }
    }

    // Captions (Sumber:)
    if (line.toLowerCase().startsWith("sumber:")) {
      let captionText = line;
      let peek = i + 1;
      while (peek < lines.length && lines[peek].trim() !== "" && !lines[peek].startsWith("|") && !lines[peek].toLowerCase().startsWith("sumber:")) {
        captionText += " " + lines[peek].trim();
        i = peek;
        peek++;
      }
      docElements.push(
        new Paragraph({
          children: [
            new TextRun({ 
              text: captionText, 
              italics: settings.caption.italic, 
              size: Math.round(settings.caption.size * PT_TO_HALF_PT) 
            })
          ],
          alignment: settings.caption.align,
          spacing: { after: 120 }, // slight spacing
        })
      );
      i++;
      continue;
    }

    // Variable Definitions (Keterangan: / dimana:)
    const lowerLine = line.trim().toLowerCase();
    if (lowerLine === "keterangan:" || lowerLine === "dimana:" || lowerLine === "keterangan" || lowerLine === "dimana" || lowerLine === "notation:" || lowerLine === "note:") {
      docElements.push(
        new Paragraph({
          text: line.trim(),
          style: "StandardBody",
          spacing: { after: 60 }
        })
      );
      
      let peek = i + 1;
      while (peek < lines.length) {
        const nextLine = lines[peek];
        if (nextLine.trim() === "" || nextLine.startsWith("#") || nextLine.startsWith("|") || nextLine.toLowerCase().startsWith("sumber:") || nextLine.toLowerCase().startsWith("keterangan:") || nextLine.toLowerCase().startsWith("dimana:")) {
          break;
        }

        // Check if it's a variable definition (e.g. "- V = ..." or "V = ...")
        const cleanVarLine = nextLine.replace(/^-?\s*/, "");
        const eqIndex = cleanVarLine.indexOf("=");
        
        if (eqIndex !== -1) {
          const varName = cleanVarLine.substring(0, eqIndex).trim();
          const varDesc = cleanVarLine.substring(eqIndex + 1).trim();
          
          docElements.push(
            new Paragraph({
              children: [
                new TextRun({ text: varName + " ", italics: true }),
                new TextRun({ text: "\t= " + varDesc })
              ],
              tabStops: [
                { type: "left", position: 15 * 56.7 } // basic indention for alignment
              ],
              style: "StandardBody",
              indent: { left: Math.round(1.5 * CM_TO_TWIP), hanging: Math.round(0.5 * CM_TO_TWIP) },
              spacing: { after: 60 }
            })
          );
        } else {
           docElements.push(
            new Paragraph({
              text: nextLine.trim(),
              style: "StandardBody",
              spacing: { after: 60 }
            })
          );
        }
        
        i = peek;
        peek++;
      }
      i++;
      continue;
    }

    // Derivations (starts with ↓ or empty spaces then ↓)
    if (line.trim().startsWith("↓") || line.trim().toLowerCase().startsWith("substitusi")) {
      docElements.push(
        new Paragraph({
          children: [
            new TextRun({ text: line.trim(), italics: true, size: (settings.body.size - Math.round(1) * PT_TO_HALF_PT) }),
          ],
          indent: { left: Math.round(1 * CM_TO_TWIP) },
          alignment: AlignmentType.LEFT,
          spacing: { before: 60, after: 60 }
        })
      );
      i++;
      continue;
    }

    // Check for Equations that don't have numbering but resemble them
    if (line.includes("=") && !line.startsWith("|") && !line.startsWith("#")) {
        // Just a safe guard: we check if there are math operators and it looks like an isolated formula block
        const isFormulaLike = /[+*/^_\(\)\[\]αβγδεζηθικλμνξοπρστυφχψωΣΦ]/.test(line);
        // It could just be a random line with equal sign, let it pass if not wrapped properly
    }

    if (line.includes("TABEL_RMR_RATING")) {
      // Create a genuine docx Table for RMR Rating Placeholder
      docElements.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          borders: {
            top: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
            bottom: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
            left: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
            right: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
            insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
            insideVertical: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
          },
          rows: [
            new TableRow({
              children: [
                new TableCell({ children: [new Paragraph({ text: "Parameter Rating RMR", style: "TableText" })] }),
                new TableCell({ children: [new Paragraph({ text: "Nilai", style: "TableText" })] }),
              ]
            }),
            new TableRow({
              children: [
                new TableCell({ children: [new Paragraph({ text: "[Data Rating akan disisipkan di sini]", style: "TableText" })] }),
                new TableCell({ children: [new Paragraph({ text: "...", style: "TableText" })] }),
              ]
            })
          ]
        })
      );
      i++;
      continue;
    }

    // List Items
    let isList = false;
    let listLevel = 0;
    let listText = line;
    if (line.trim().startsWith("- ") || line.trim().startsWith("* ") || /^\d+\.\s/.test(line.trim())) {
       isList = true;
       // Extremely basic bullet parsing
       listText = line.trim().replace(/^[-*]\s/, "").replace(/^\d+\.\s/, "");
    }

    // Regular Paragraph
    const paragraphChildren: any[] = [];
    let textLeft = isList ? listText : line;
    
    if (!textLeft.includes("$")) {
      paragraphChildren.push(...parseMarkdownInlineToRuns(textLeft));
      textLeft = "";
    }

    while (textLeft.includes("$")) {
      // Find if we have a pattern of $$
      const doubleDollar = textLeft.indexOf("$$");
      const singleDollar = textLeft.indexOf("$");
      
      let isDouble = false;
      let startIdx = -1;
      let endIdx = -1;
      
      if (doubleDollar !== -1 && doubleDollar === singleDollar) {
         isDouble = true;
         startIdx = doubleDollar;
         endIdx = textLeft.indexOf("$$", startIdx + 2);
      } else {
         startIdx = singleDollar;
         endIdx = textLeft.indexOf("$", startIdx + 1);
      }
      
      if (endIdx !== -1) {
        // Text before the $
        if (startIdx > 0) {
          paragraphChildren.push(...parseMarkdownInlineToRuns(textLeft.substring(0, startIdx)));
        }
        
        // The inline equation
        const inlineEq = textLeft.substring(startIdx + (isDouble ? 2 : 1), endIdx);
        paragraphChildren.push(buildMathObjectFromLatex(inlineEq));
        
        textLeft = textLeft.substring(endIdx + (isDouble ? 2 : 1));
      } else {
        // No closing dollar found, consider rest as text
        paragraphChildren.push(...parseMarkdownInlineToRuns(textLeft));
        textLeft = "";
        break;
      }
    }
    
    if (textLeft.length > 0) {
       paragraphChildren.push(...parseMarkdownInlineToRuns(textLeft));
    }

    docElements.push(
      new Paragraph({
        children: paragraphChildren,
        style: "StandardBody",
        bullet: isList ? { level: 0 } : undefined,
        alignment: settings.body.align,
        indent: isList ? { left: 720, hanging: 360 } : { firstLine: Math.round(settings.body.firstLineIndent * CM_TO_TWIP) },
        spacing: { 
          after: Math.round(settings.body.spaceAfter * 20),
          line: settings.body.lineSpacing
        },
      })
    );

    i++;
  }

  // Generate Document with Styles
  const doc = new Document({
    styles: {
      default: {
        heading1: {
          run: { size: Math.round(settings.h1.size * PT_TO_HALF_PT), bold: settings.h1.bold, font: settings.h1.font, color: "000000" },
          paragraph: { spacing: { before: Math.round(settings.h1.spaceBefore * 20), after: Math.round(settings.h1.spaceAfter * 20) }, alignment: settings.h1.align },
        },
        heading2: {
          run: { size: Math.round(settings.h2.size * PT_TO_HALF_PT), bold: settings.h2.bold, font: settings.h2.font, color: "000000" },
          paragraph: { spacing: { before: Math.round(settings.h2.spaceBefore * 20), after: Math.round(settings.h2.spaceAfter * 20) }, alignment: settings.h2.align },
        },
        heading3: {
          run: { size: Math.round(settings.h3.size * PT_TO_HALF_PT), bold: settings.h3.bold, italics: settings.h3.italic, font: settings.h3.font, color: "000000" },
          paragraph: { spacing: { before: Math.round(settings.h3.spaceBefore * 20), after: Math.round(settings.h3.spaceAfter * 20) }, alignment: settings.h3.align },
        },
        heading4: {
          run: { size: Math.round(settings.h4.size * PT_TO_HALF_PT), bold: settings.h4.bold, italics: settings.h4.italic, font: settings.h4.font, color: "000000" },
          paragraph: { spacing: { before: Math.round(settings.h4.spaceBefore * 20), after: Math.round(settings.h4.spaceAfter * 20) }, alignment: settings.h4.align },
        },
      },
      paragraphStyles: [
        {
          id: "StandardBody",
          name: "Standard Body",
          basedOn: "Normal",
          next: "Normal",
          run: {
            size: Math.round(settings.body.size * PT_TO_HALF_PT),
            font: settings.body.font,
          },
        },
        {
          id: "TableText",
          name: "Table Text",
          basedOn: "Normal",
          run: { size: Math.round(settings.table.size * PT_TO_HALF_PT), font: settings.body.font },
        }
      ],
    },
    sections: [
      {
        properties: {
          page: {
            size:
              settings.page.size === "A4" ? { width: 11906, height: 16838 } :
              settings.page.size === "B5" ? { width: 10318, height: 14570 } :
              settings.page.size === "Letter" ? { width: 12240, height: 15840 } :
              settings.page.size === "Legal" ? { width: 12240, height: 20160 } :
              settings.page.size === "F4" ? { width: 12190, height: 18711 } : undefined,
            margin: {
              top: Math.round(settings.margin.top * CM_TO_TWIP),
              bottom: Math.round(settings.margin.bottom * CM_TO_TWIP),
              left: Math.round(settings.margin.left * CM_TO_TWIP),
              right: Math.round(settings.margin.right * CM_TO_TWIP),
            },
          },
        },
        children: docElements,
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  saveAs(blob, "Document_Academic.docx");
};
