import { Math as DocxMath, MathFraction, MathRun } from "docx";
/**
 * Parses plain text math strings into latex strings.
 */
export function mapTextEquationToLatex(text: string): string {
  text = text.trim();
  // We want to translate custom functions and Greek symbols too.

  // Preprocess custom keywords to tokens
  const GREEK = new Set(["alpha", "beta", "gamma", "delta", "epsilon", "zeta", "eta", "theta", "iota", "kappa", "lambda", "mu", "nu", "xi", "pi", "rho", "sigma", "tau", "upsilon", "phi", "chi", "psi", "omega"]);
  const FUNC = new Set(["sin", "cos", "tan", "exp", "log", "ln", "sqrt"]);
  
  function getLatexSymbol(word) {
      if (word === "sigma_n") return "\\sigma_n";
      if (word === "sigma_ci") return "\\sigma_{ci}";
      if (word === "sigma_1") return "\\sigma_1";
      if (word === "sigma_3") return "\\sigma_3";
      if (word === "RMR89") return "RMR_{89}";
      if (word === "RMR_basic") return "RMR_{basic}";
      if (word === "phi_massa") return "\\phi_{massa}";
      if (word === "c_massa") return "c_{massa}";
      if (word === "Rw_ratio") return "R_{w,ratio}";
      if (word === "Is") return "I_s";
      if (word === "Lt") return "L_t";
      if (word === "Sd") return "S_d";
      if (word === "R1") return "R_1";
      if (word === "R2") return "R_2";
      if (word === "R3") return "R_3";
      if (word === "R4") return "R_4";
      if (word === "R5") return "R_5";
      if (word === "R6") return "R_6";
      if (word === "Rj") return "R_j";
      if (word === "Rp") return "R_p";
      if (word === "Ra") return "R_a";
      if (word === "Rr") return "R_r";
      if (word === "Ri") return "R_i";
      if (word === "Rw") return "R_w";
      if (word === "mb") return "m_b";
      if (word === "mi") return "m_i";
      if (word === "Ei") return "E_i";
      if (word === "Em") return "E_m";
      if (word === "uw") return "u_w";
      
      const lower = word.toLowerCase();
      if (GREEK.has(lower)) {
         return word === lower ? "\\" + word : "\\" + word[0].toUpperCase() + lower.substring(1);
      }
      if (FUNC.has(word)) return "\\" + word;
      return word;
  }

  function tokenize(str) {
      // replace special multi-words first
      str = str.replace(/sigma Li/g, "\\sum L_i");
      str = str.replace(/ x /g, " * ");
      
      let tokens = [];
      let i = 0;
      while (i < str.length) {
          if (str[i] === ' ') {
              i++; continue;
          }
          if (str.substring(i).startsWith("\\sum L_i")) {
              tokens.push({type: 'var', val: "\\sum L_i"});
              i += 8;
              continue;
          }
          
          let numMatch = str.substring(i).match(/^[0-9]+([.,][0-9]+)?[A-Za-z0-9_]*/); 
          // Wait, if it matches 14D -> '14' and 'D' should be separated, or D is part of number?
          // Actually matching number strictly.
          let realNumMatch = str.substring(i).match(/^[0-9]+([.,][0-9]+)?/);
          if (realNumMatch) {
              tokens.push({type: 'num', val: realNumMatch[0]});
              i += realNumMatch[0].length;
              continue;
          }
          
          let wordMatch = str.substring(i).match(/^[A-Za-z][A-Za-z0-9_]*/);
          if (wordMatch) {
              tokens.push({type: 'var', val: getLatexSymbol(wordMatch[0])});
              i += wordMatch[0].length;
              continue;
          }
          
          tokens.push({type: 'op', val: str[i]});
          i++;
      }
      return tokens;
  }

  let tokens = tokenize(text);
  let pos = 0;

  function parseExpression() {
      let node = parseTerm();
      while (pos < tokens.length && (tokens[pos].val === '+' || tokens[pos].val === '-' || tokens[pos].val === '=' || tokens[pos].val === '==' )) {
          let op = tokens[pos].val === '==' ? '=' : tokens[pos].val; // treat == as = just in case
          pos++;
          let right = parseTerm();
          node = `${node} ${op} ${right}`;
      }
      return node;
  }

  function parseTerm() {
      let node = parseFactor();
      while (pos < tokens.length && (tokens[pos].val === '*' || tokens[pos].val === 'x' || tokens[pos].val === '/')) {
          let op = tokens[pos].val;
          pos++;
          let right = parseFactor();
          if (op === '/') {
              node = `\\frac{${stripParen(node)}}{${stripParen(right)}}`;
          } else {
              node = `${node} \\times ${right}`;
          }
      }
      
      // Implicit multiplication handled here
      // Handle function like \exp( ... )
      return node;
  }
  
  function stripParen(str) {
      if (str.startsWith("\\left(") && str.endsWith("\\right)")) return str.substring(6, str.length - 7);
      if (str.startsWith("(") && str.endsWith(")")) return str.substring(1, str.length - 1);
      return str;
  }

  function parseFactor() {
      if (pos >= tokens.length) return "";
      let t = tokens[pos];
      
      if (t.val === '+' || t.val === '-') {
          pos++;
          return t.val + parseFactor();
      }
      
      if (t.val === '(' || t.val === '[' || t.val === '{') {
          pos++;
          let inner = parseExpression();
          if (pos < tokens.length && (tokens[pos].val === ')' || tokens[pos].val === ']' || tokens[pos].val === '}')) {
              pos++;
          }
          // Wrap with large brackets if requested, but for latex normally we do \left( \right)
          // except for simple fractions.
          return `\\left(${inner}\\right)`;
      }
      
      if (t.type === 'var' || t.type === 'num') {
          pos++;
          let val = t.val;
          
          if (val === '\\sqrt') {
              let next = parseFactor(); // should grab the ( ... )
              val = `\\sqrt{${stripParen(next)}}`;
          } else if (val === '\\exp' || val === '\\log' || val === '\\sin' || val === '\\cos' || val === '\\tan' || val === '\\ln') {
              // exp( ... )
              // sometimes it's just exp
              if (pos < tokens.length && tokens[pos].val === '(') {
                 let next = parseFactor(); // grabs (...)
                 val = `${val}${next}`;  // Use negative space for exp
              }
          } else if (val === "I_s") {
              // check if followed by (50)
              if (pos + 2 < tokens.length && tokens[pos].val === '(' && tokens[pos+1].val === '50' && tokens[pos+2].val === ')') {
                  pos += 3;
                  val = "I_{s(50)}";
              }
          }
          
          if (pos < tokens.length && tokens[pos].val === '%') {
              val += '\\%';
              pos++;
          }
          
          // superscript/subscript directly attaching to this var/num?
          if (pos < tokens.length && (tokens[pos].val === '^' || tokens[pos].val === '_')) {
              let op = tokens[pos].val;
              pos++;
              let power = parseFactor();
              val = `${val}${op}{${stripParen(power)}}`;
          }
          
          // Implicit multiplication if next is a var or '(' or num?
          // "14D" -> num "14" var "D"
          if (pos < tokens.length && (tokens[pos].type === 'var' || tokens[pos].type === 'num' || tokens[pos].val === '(')) {
             // In text, mb = mi * exp(..) is explicit, but 14D is implicit.
             // If we have implicit multiplication, we just append it, or we insert \times?
             // Usually implicit is left appended.
             if (tokens[pos].val !== '\\exp' && tokens[pos].val !== '\\sqrt') {
                let right = parseFactor();
                val = `${val}${right}`; 
             }
          }
          
          return val;
      }
      
      // Fallback
      pos++;
      return t.val;
  }

  let finalLatex = parseExpression();
  // basic fix
  finalLatex = finalLatex.replace(/\\left\(\\left\(/g, "\\left(").replace(/\\right\)\\right\)/g, "\\right)");
  return finalLatex;
}