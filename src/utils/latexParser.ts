import {
  Math as MathComponent,
  MathRun,
  MathFraction,
  MathSuperScript,
  MathSubScript,
  MathSubSuperScript,
  MathRadical,
  MathIntegral,
  MathSum,
  MathRoundBrackets,
  MathSquareBrackets,
  MathCurlyBrackets
} from "docx";

// Map common latex symbols to unicode
const latexSymbols: Record<string, string> = {
  "\\alpha": "\u03B1", "\\beta": "\u03B2", "\\gamma": "\u03B3", "\\delta": "\u03B4",
  "\\epsilon": "\u03B5", "\\zeta": "\u03B6", "\\eta": "\u03B7", "\\theta": "\u03B8",
  "\\iota": "\u03B9", "\\kappa": "\u03BA", "\\lambda": "\u03BB", "\\mu": "\u03BC",
  "\\nu": "\u03BD", "\\xi": "\u03BE", "\\pi": "\u03C0", "\\rho": "\u03C1",
  "\\sigma": "\u03C3", "\\tau": "\u03C4", "\\upsilon": "\u03C5", "\\phi": "\u03D5",
  "\\chi": "\u03C7", "\\psi": "\u03C8", "\\omega": "\u03C9",
  "\\Gamma": "\u0393", "\\Delta": "\u0394", "\\Theta": "\u0398", "\\Lambda": "\u039B",
  "\\Xi": "\u039E", "\\Pi": "\u03A0", "\\Sigma": "\u03A3", "\\Upsilon": "\u03A5",
  "\\Phi": "\u03A6", "\\Psi": "\u03A8", "\\Omega": "\u03A9",
  "\\times": "\u00D7", "\\div": "\u00F7", "\\cdot": "\u22C5", "\\pm": "\u00B1",
  "\\mp": "\u2213", "\\leq": "\u2264", "\\geq": "\u2265", "\\neq": "\u2260",
  "\\approx": "\u2248", "\\infty": "\u221E", "\\rightarrow": "\u2192", 
  "\\leftarrow": "\u2190", "\\partial": "\u2202", "\\nabla": "\u2207",
  "\\sin": "sin", "\\cos": "cos", "\\tan": "tan", "\\log": "log", "\\ln": "ln", "\\exp": "exp",
  "\\sum": "\u2211", "\\int": "\u222B", "\\%": "%", "\\{": "{", "\\}": "}",
  "\\circ": "\u00B0", "\\le": "\u2264", "\\ge": "\u2265"
};

/**
 * Super lightweight and basic LaTeX to docx.Math OMML parser
 */
export function buildMathObjectFromLatex(latex: string): MathComponent {
  // basic preprocessing
  latex = latex.replace(/\\begin\{equation\}/g, "").replace(/\\end\{equation\}/g, "");
  latex = latex.replace(/^\$\$/, "").replace(/\$\$$/, "");
  latex = latex.replace(/^\\\[/, "").replace(/\\\]$/, "");
  latex = latex.trim();

  const runs = parseLatexSnippet(latex);
  return new MathComponent({ children: runs });
}

function parseLatexSnippet(latex: string): any[] {
  let i = 0;
  
  function parseLoop(endChar: string | null = null): any[] {
    const runs: any[] = [];
    while (i < latex.length) {
      if (latex[i] === endChar) {
        break; // don't increment i, let caller handle it
      }
      if (latex[i] === ' ' || latex[i] === '\n' || latex[i] === '\t') {
        i++;
        continue;
      }

      if (latex[i] === '\\') {
        let cmdMatch = latex.substring(i).match(/^\\([a-zA-Z]+|.)/);
        if (cmdMatch) {
          const cmd = cmdMatch[1];
          const fullCmd = "\\" + cmd;
          i += fullCmd.length;

          if (fullCmd === "\\frac") {
            const num = consumeGroup();
            const den = consumeGroup();
            runs.push(new MathFraction({
              numerator: parseLatexSnippet(num),
              denominator: parseLatexSnippet(den)
            }));
          } else if (fullCmd === "\\sqrt") {
            let degree = "";
            if (latex[i] === '[') {
               degree = consumeBracketGroup();
            }
            const base = consumeGroup();
            // Fallback for Radical since type is strict
            runs.push(new MathRun("\u221A" + (degree ? `[${degree}]` : "")));
            runs.push(new MathRoundBrackets({ children: parseLatexSnippet(base) }));
          } else if (fullCmd === "\\int" || fullCmd === "\\sum") {
            let subScriptText = "";
            let superScriptText = "";
            
            // Lookahead for limits
            while (i < latex.length) {
              if (latex[i] === ' ') { i++; continue; }
              if (latex[i] === '_') {
                i++;
                subScriptText = consumeGroup();
              } else if (latex[i] === '^') {
                i++;
                superScriptText = consumeGroup();
              } else {
                break;
              }
            }
            
            // The rest of the current block is the integrand/summand!
            const remaining = parseLoop(endChar);
            const children = remaining.length > 0 ? remaining : [new MathRun(" ")];
            
            const subScript = subScriptText ? parseLatexSnippet(subScriptText) : undefined;
            const superScript = superScriptText ? parseLatexSnippet(superScriptText) : undefined;
            
            if (fullCmd === "\\int") {
              runs.push(new MathIntegral({ children, subScript, superScript }));
            } else {
              runs.push(new MathSum({ children, subScript, superScript }));
            }
          } else if (fullCmd === "\\left") {
             const bracketType = latex[i];
             i++;
             
             let depth = 1;
             let start = i;
             while (i < latex.length && depth > 0) {
               if (latex.substring(i).startsWith("\\left")) depth++;
               else if (latex.substring(i).startsWith("\\right")) depth--;
               
               if (depth > 0) i++;
             }
             
             const innerLatex = latex.substring(start, i);
             if (latex.substring(i).startsWith("\\right")) {
                i += 6;
                const rightBracketType = latex[i];
                i++;
             }

             const childrenContent = parseLatexSnippet(innerLatex);

             if (bracketType === "[") {
               runs.push(new MathSquareBrackets({ children: Array.isArray(childrenContent) ? childrenContent : [childrenContent] }));
             } else {
               runs.push(new MathRoundBrackets({ children: Array.isArray(childrenContent) ? childrenContent : [childrenContent] }));
             }
          } else if (fullCmd === "\\right") {
             // should be caught by \left
          } else if (latexSymbols[fullCmd]) {
            runs.push(new MathRun(latexSymbols[fullCmd]));
          } else if (fullCmd === "\\,") {
            runs.push(new MathRun(" "));
          } else if (fullCmd === "\\text" || fullCmd === "\\mathrm") {
            const textGroup = consumeGroup();
            runs.push(new MathRun(textGroup));
          } else if (fullCmd === "\\left[" || fullCmd === "\\right]" || fullCmd === "\\left(" || fullCmd === "\\right)") {
             // basic skip
          } else {
            runs.push(new MathRun(fullCmd));
          }
          continue;
        } else {
          runs.push(new MathRun("\\"));
          i++;
        }
      } else {
        let char = latex[i];
        i++;
        
        if (char === '^') {
          const exponent = consumeGroup();
          let baseObj = runs.pop();
          if (!baseObj) baseObj = new MathRun("");
          
          // Check if followed by subscript (e.g. ^2_1)
          let subscriptText = "";
          let tempI = i;
          while (tempI < latex.length && latex[tempI] === ' ') tempI++;
          if (tempI < latex.length && latex[tempI] === '_') {
             i = tempI + 1;
             subscriptText = consumeGroup();
          }

          if (subscriptText) {
             runs.push(new MathSubSuperScript({
                children: [baseObj],
                superScript: parseLatexSnippet(exponent),
                subScript: parseLatexSnippet(subscriptText)
             }));
          } else {
             runs.push(new MathSuperScript({
                children: [baseObj],
                superScript: parseLatexSnippet(exponent)
             }));
          }
        } else if (char === '_') {
          const subscript = consumeGroup();
          let baseObj = runs.pop();
          if (!baseObj) baseObj = new MathRun("");
          
          // Check if followed by superscript (e.g. _1^2)
          let superscriptText = "";
          let tempI = i;
          while (tempI < latex.length && latex[tempI] === ' ') tempI++;
          if (tempI < latex.length && latex[tempI] === '^') {
             i = tempI + 1;
             superscriptText = consumeGroup();
          }

          if (superscriptText) {
             runs.push(new MathSubSuperScript({
                children: [baseObj],
                subScript: parseLatexSnippet(subscript),
                superScript: parseLatexSnippet(superscriptText)
             }));
          } else {
             runs.push(new MathSubScript({
                children: [baseObj],
                subScript: parseLatexSnippet(subscript)
             }));
          }
        } else if (char === ',') {
           // \, is a space in latex, but literal , is just comma
           runs.push(new MathRun(","));
        } else {
          runs.push(new MathRun(char));
        }
      }
    }
    return runs;
  }

  function consumeGroup(): string {
    while (i < latex.length && latex[i] === ' ') i++;
    if (i >= latex.length) return "";
    
    if (latex[i] === '{') {
      let depth = 1;
      let start = i + 1;
      i++;
      while (i < latex.length && depth > 0) {
        if (latex[i] === '{') depth++;
        if (latex[i] === '}') depth--;
        i++;
      }
      return latex.substring(start, i - 1);
    } else {
      let char = latex[i];
      if (char === '\\') {
         let cmdMatch = latex.substring(i).match(/^\\([a-zA-Z]+|.)/);
         if (cmdMatch) {
            i += cmdMatch[0].length;
            return cmdMatch[0];
         }
      }
      i++;
      return char || "";
    }
  }

  function consumeBracketGroup(): string {
    if (latex[i] === '[') {
      let depth = 1;
      let start = i + 1;
      i++;
      while (i < latex.length && depth > 0) {
        if (latex[i] === '[') depth++;
        if (latex[i] === ']') depth--;
        i++;
      }
      return latex.substring(start, i - 1);
    }
    return "";
  }

  const resultRuns = parseLoop();
  return resultRuns.length > 0 ? resultRuns : [new MathRun("")];
}
