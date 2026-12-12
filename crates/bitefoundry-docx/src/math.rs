//! Bounded OMML math: the equations of the body's paragraphs as a small tree ([`MathNode`]), LaTeX
//! to and from that tree, and equation edits. An equation no edit names is never
//! rewritten: its bytes stay as they are.
//!
//! The LaTeX subset: letters, digits, operators, Greek letters and common symbols, `\frac`, `^`, `_`,
//! `\sqrt` with an optional degree, the n-ary operators (`\sum`, `\int`, `\prod`, ...) with limits,
//! `\left ... \right` delimiters and the `matrix`, `pmatrix` and `bmatrix` environments. An n-ary
//! operator takes the rest of its group as its operand.

use crate::edit::{canonical, invalid, scan, splice, Batch};
use crate::reader::{decode_ref, is_opaque, xml_err, xml_reader, Mark, Ns, Tracker, MC_NS, WML_NS};
use crate::types::{DocxError, MathEquation, MathNode};
use quick_xml::escape::escape;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use std::ops::Range;

/// Namespace of Office Math Markup Language.
pub const OMML_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/math";

/// Elements nested deeper than this inside one equation are left out of its tree.
const MAX_DEPTH: usize = 200;

/// LaTeX command and the character it stands for; the first entry of a character names it.
const SYMBOLS: &[(&str, char)] = &[
    ("alpha", 'α'),
    ("beta", 'β'),
    ("gamma", 'γ'),
    ("delta", 'δ'),
    ("epsilon", 'ϵ'),
    ("varepsilon", 'ε'),
    ("zeta", 'ζ'),
    ("eta", 'η'),
    ("theta", 'θ'),
    ("vartheta", 'ϑ'),
    ("iota", 'ι'),
    ("kappa", 'κ'),
    ("lambda", 'λ'),
    ("mu", 'μ'),
    ("nu", 'ν'),
    ("xi", 'ξ'),
    ("pi", 'π'),
    ("rho", 'ρ'),
    ("sigma", 'σ'),
    ("tau", 'τ'),
    ("upsilon", 'υ'),
    ("phi", 'ϕ'),
    ("varphi", 'φ'),
    ("chi", 'χ'),
    ("psi", 'ψ'),
    ("omega", 'ω'),
    ("Gamma", 'Γ'),
    ("Delta", 'Δ'),
    ("Theta", 'Θ'),
    ("Lambda", 'Λ'),
    ("Xi", 'Ξ'),
    ("Pi", 'Π'),
    ("Sigma", 'Σ'),
    ("Upsilon", 'Υ'),
    ("Phi", 'Φ'),
    ("Psi", 'Ψ'),
    ("Omega", 'Ω'),
    ("pm", '±'),
    ("mp", '∓'),
    ("times", '×'),
    ("div", '÷'),
    ("cdot", '⋅'),
    ("ast", '∗'),
    ("circ", '∘'),
    ("leq", '≤'),
    ("le", '≤'),
    ("geq", '≥'),
    ("ge", '≥'),
    ("neq", '≠'),
    ("ne", '≠'),
    ("approx", '≈'),
    ("equiv", '≡'),
    ("sim", '∼'),
    ("simeq", '≃'),
    ("cong", '≅'),
    ("propto", '∝'),
    ("ll", '≪'),
    ("gg", '≫'),
    ("infty", '∞'),
    ("partial", '∂'),
    ("nabla", '∇'),
    ("forall", '∀'),
    ("exists", '∃'),
    ("in", '∈'),
    ("notin", '∉'),
    ("ni", '∋'),
    ("subset", '⊂'),
    ("supset", '⊃'),
    ("subseteq", '⊆'),
    ("supseteq", '⊇'),
    ("cup", '∪'),
    ("cap", '∩'),
    ("emptyset", '∅'),
    ("varnothing", '∅'),
    ("wedge", '∧'),
    ("land", '∧'),
    ("vee", '∨'),
    ("lor", '∨'),
    ("neg", '¬'),
    ("lnot", '¬'),
    ("oplus", '⊕'),
    ("otimes", '⊗'),
    ("perp", '⊥'),
    ("angle", '∠'),
    ("to", '→'),
    ("rightarrow", '→'),
    ("leftarrow", '←'),
    ("gets", '←'),
    ("leftrightarrow", '↔'),
    ("uparrow", '↑'),
    ("downarrow", '↓'),
    ("Rightarrow", '⇒'),
    ("Leftarrow", '⇐'),
    ("Leftrightarrow", '⇔'),
    ("iff", '⇔'),
    ("mapsto", '↦'),
    ("ldots", '…'),
    ("dots", '…'),
    ("cdots", '⋯'),
    ("vdots", '⋮'),
    ("ddots", '⋱'),
    ("prime", '′'),
    ("hbar", 'ℏ'),
    ("ell", 'ℓ'),
    ("Re", 'ℜ'),
    ("Im", 'ℑ'),
    ("aleph", 'ℵ'),
    ("therefore", '∴'),
    ("because", '∵'),
    ("degree", '°'),
    ("backslash", '\\'),
    ("langle", '⟨'),
    ("rangle", '⟩'),
    ("lbrace", '{'),
    ("rbrace", '}'),
];

/// LaTeX command and operator character of each n-ary operator.
const NARY: &[(&str, &str)] = &[
    ("sum", "∑"),
    ("prod", "∏"),
    ("coprod", "∐"),
    ("int", "∫"),
    ("iint", "∬"),
    ("iiint", "∭"),
    ("oint", "∮"),
    ("bigcup", "⋃"),
    ("bigcap", "⋂"),
    ("bigvee", "⋁"),
    ("bigwedge", "⋀"),
];

/// Function names LaTeX sets upright; read as their letters.
const FUNCTIONS: &[&str] = &[
    "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
    "log", "ln", "lg", "exp", "lim", "max", "min", "sup", "inf", "det", "gcd", "dim", "ker", "deg",
    "arg", "mod",
];

fn bad<T>(message: impl Into<String>) -> Result<T, DocxError> {
    invalid(format!("LaTeX: {}", message.into()))
}

/// Joins runs that follow each other, so a tree does not depend on how its text was split.
fn merged(nodes: Vec<MathNode>) -> Vec<MathNode> {
    let mut out: Vec<MathNode> = Vec::with_capacity(nodes.len());
    for node in nodes {
        if let (Some(MathNode::Run(text)), MathNode::Run(more)) = (out.last_mut(), &node) {
            text.push_str(more);
            continue;
        }
        out.push(node);
    }
    out
}

// ---- LaTeX to tree ----

/// What ends the sequence being read.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Stop {
    /// the end of the input
    End,
    /// the closing brace of a group
    Brace,
    /// the closing bracket of a root's degree
    Bracket,
    /// the command `\right`, which is left unread
    Right,
    /// a cell of a matrix: `&`, `\\` or `\end`, each left unread
    Cell,
}

struct Latex {
    chars: Vec<char>,
    pos: usize,
    depth: usize,
}

impl Latex {
    fn peek(&self) -> Option<char> {
        self.chars.get(self.pos).copied()
    }

    fn skip_space(&mut self) {
        while self.peek().is_some_and(char::is_whitespace) {
            self.pos += 1;
        }
    }

    /// The name of the command at the cursor: its letters, or its one other character.
    fn command_ahead(&self) -> Option<String> {
        if self.peek() != Some('\\') {
            return None;
        }
        let rest = &self.chars[self.pos + 1..];
        let letters = rest.iter().take_while(|c| c.is_ascii_alphabetic()).count();
        Some(rest.iter().take(letters.max(1)).collect())
    }

    fn take_command(&mut self, name: &str) {
        self.pos += 1 + name.chars().count();
    }

    fn sequence(&mut self, stop: Stop) -> Result<Vec<MathNode>, DocxError> {
        self.depth += 1;
        if self.depth > MAX_DEPTH {
            return bad("nested too deep");
        }
        let nodes = self.sequence_nodes(stop)?;
        self.depth -= 1;
        Ok(merged(nodes))
    }

    fn sequence_nodes(&mut self, stop: Stop) -> Result<Vec<MathNode>, DocxError> {
        let mut out: Vec<MathNode> = Vec::new();
        // where the last atom starts in out, and whether it is a script made right here
        let (mut atom, mut scripted) = (0, false);
        loop {
            self.skip_space();
            let command = self.command_ahead();
            let Some(c) = self.peek() else {
                return match stop {
                    Stop::End => Ok(out),
                    Stop::Brace => bad("a { is never closed"),
                    Stop::Bracket => bad("a [ after \\sqrt is never closed"),
                    Stop::Right => bad("\\left without \\right"),
                    Stop::Cell => bad("\\begin without \\end"),
                };
            };
            match (c, command.as_deref()) {
                ('}', _) if stop == Stop::Brace => {
                    self.pos += 1;
                    return Ok(out);
                }
                ('}', _) => return bad("} without {"),
                (']', _) if stop == Stop::Bracket => {
                    self.pos += 1;
                    return Ok(out);
                }
                ('&', _) | (_, Some("\\" | "end")) if stop == Stop::Cell => return Ok(out),
                ('&', _) | (_, Some("\\")) => return bad("& and \\\\ belong inside a matrix"),
                (_, Some("end")) => return bad("\\end without \\begin"),
                (_, Some("right")) if stop == Stop::Right => return Ok(out),
                (_, Some("right")) => return bad("\\right without \\left"),
                ('^' | '_', _) => {
                    if atom >= out.len() {
                        return bad(format!("nothing before {c} to attach it to"));
                    }
                    self.pos += 1;
                    let arg = self.argument()?;
                    let base = out.split_off(atom);
                    out.push(script(base, c == '^', arg, scripted)?);
                    (atom, scripted) = (out.len() - 1, true);
                }
                (_, Some(name)) if nary_char(name).is_some() => {
                    // the operator takes the rest of this sequence, and with it the terminator
                    let mut node = self.atom()?;
                    let body = self.sequence(stop)?;
                    if let Some(MathNode::Nary { body: slot, .. }) = node.last_mut() {
                        *slot = body;
                    }
                    out.append(&mut node);
                    return Ok(out);
                }
                _ => {
                    (atom, scripted) = (out.len(), false);
                    let mut nodes = self.atom()?;
                    out.append(&mut nodes);
                }
            }
        }
    }

    /// A braced group, or the single atom LaTeX takes when there are no braces.
    fn argument(&mut self) -> Result<Vec<MathNode>, DocxError> {
        self.skip_space();
        match self.peek() {
            Some('{') => self.atom(),
            Some('}' | '^' | '_' | '&' | ']') | None => bad("an argument is missing"),
            Some(_) => Ok(merged(self.atom()?)),
        }
    }

    /// One group, command or character. A character alone is one atom, so a script binds to it.
    fn atom(&mut self) -> Result<Vec<MathNode>, DocxError> {
        let Some(c) = self.peek() else {
            return bad("an argument is missing");
        };
        let Some(name) = self.command_ahead() else {
            self.pos += 1;
            return match c {
                '{' => self.sequence(Stop::Brace),
                _ => Ok(vec![MathNode::Run(c.to_string())]),
            };
        };
        self.take_command(&name);
        let run = |text: &str| Ok(vec![MathNode::Run(text.to_string())]);
        if let Some(op) = nary_char(&name) {
            let (mut sub, mut sup) = (None, None);
            loop {
                self.skip_space();
                let slot = match self.peek() {
                    Some('_') if sub.is_none() => &mut sub,
                    Some('^') if sup.is_none() => &mut sup,
                    _ => break,
                };
                self.pos += 1;
                *slot = Some(self.argument()?);
            }
            let (op, body) = (op.to_string(), Vec::new());
            return Ok(vec![MathNode::Nary { op, sub, sup, body }]);
        }
        if let Some((_, symbol)) = SYMBOLS.iter().find(|s| s.0 == name) {
            return run(&symbol.to_string());
        }
        match name.as_str() {
            "frac" | "dfrac" | "tfrac" => {
                let (num, den) = (self.argument()?, self.argument()?);
                Ok(vec![MathNode::Frac { num, den }])
            }
            "sqrt" => {
                self.skip_space();
                let mut degree = None;
                if self.peek() == Some('[') {
                    self.pos += 1;
                    degree = Some(self.sequence(Stop::Bracket)?);
                }
                let body = self.argument()?;
                Ok(vec![MathNode::Sqrt { degree, body }])
            }
            "left" => {
                let open = self.delimiter()?;
                let inner = self.sequence(Stop::Right)?;
                self.take_command("right");
                let close = self.delimiter()?;
                Ok(vec![MathNode::Delim { open, close, inner }])
            }
            "begin" => self.environment(),
            "text" | "mathrm" | "operatorname" => {
                let text = self.braced_text()?;
                Ok(Some(text)
                    .filter(|t| !t.is_empty())
                    .map(MathNode::Run)
                    .into_iter()
                    .collect())
            }
            "{" | "}" | "_" | "&" | "%" | "#" | "$" => run(&name),
            " " | "," | ";" | ":" | "quad" | "qquad" => run(" "),
            "!" => Ok(Vec::new()),
            "right" => bad("\\right without \\left"),
            "end" => bad("\\end without \\begin"),
            "\\" => bad("& and \\\\ belong inside a matrix"),
            _ if FUNCTIONS.contains(&name.as_str()) => run(&name),
            _ => bad(format!("\\{name} is not supported")),
        }
    }

    /// The delimiter after `\left` or `\right`; `.` is no delimiter at all.
    fn delimiter(&mut self) -> Result<String, DocxError> {
        self.skip_space();
        if let Some(name) = self.command_ahead() {
            self.take_command(&name);
            return match name.as_str() {
                "{" | "lbrace" => Ok("{".into()),
                "}" | "rbrace" => Ok("}".into()),
                "|" => Ok("‖".into()),
                "langle" => Ok("⟨".into()),
                "rangle" => Ok("⟩".into()),
                _ => bad(format!("\\{name} is not a delimiter")),
            };
        }
        match self.peek() {
            Some('.') => {
                self.pos += 1;
                Ok(String::new())
            }
            Some(c) if !c.is_alphanumeric() && !c.is_whitespace() && !"{}^_&".contains(c) => {
                self.pos += 1;
                Ok(c.to_string())
            }
            _ => bad("\\left and \\right need a delimiter"),
        }
    }

    /// The text between the braces at the cursor, which holds no braces of its own.
    fn braced_text(&mut self) -> Result<String, DocxError> {
        self.skip_space();
        if self.peek() != Some('{') {
            return bad("an argument is missing");
        }
        let rest = &self.chars[self.pos + 1..];
        let Some(len) = rest.iter().position(|c| matches!(c, '{' | '}')) else {
            return bad("a { is never closed");
        };
        if rest[len] == '{' {
            return bad("braces inside a name or \\text are not supported");
        }
        let text: String = rest[..len].iter().collect();
        self.pos += len + 2;
        Ok(text)
    }

    fn environment(&mut self) -> Result<Vec<MathNode>, DocxError> {
        let name = self.braced_text()?;
        let fence = match name.as_str() {
            "matrix" => None,
            "pmatrix" => Some(("(", ")")),
            "bmatrix" => Some(("[", "]")),
            _ => return bad(format!("\\begin{{{name}}} is not supported")),
        };
        let mut rows = vec![Vec::new()];
        loop {
            let cell = self.sequence(Stop::Cell)?;
            if let Some(row) = rows.last_mut() {
                row.push(cell);
            }
            if self.peek() == Some('&') {
                self.pos += 1;
            } else if self.command_ahead().as_deref() == Some("\\") {
                self.take_command("\\");
                rows.push(Vec::new());
            } else {
                self.take_command("end");
                break;
            }
        }
        if self.braced_text()? != name {
            return bad(format!("\\begin{{{name}}} is closed by another \\end"));
        }
        // a row break before \end starts no row
        let blank = |row: &Vec<Vec<MathNode>>| row.iter().all(Vec::is_empty);
        if rows.len() > 1 && rows.last().is_some_and(blank) {
            rows.pop();
        }
        let matrix = MathNode::Matrix { rows };
        Ok(vec![match fence {
            Some((open, close)) => MathNode::Delim {
                open: open.into(),
                close: close.into(),
                inner: vec![matrix],
            },
            None => matrix,
        }])
    }
}

fn nary_char(name: &str) -> Option<&'static str> {
    NARY.iter().find(|n| n.0 == name).map(|n| n.1)
}

/// base with arg above (sup) or below it. A script written right after the other one of the
/// same base joins it.
fn script(
    mut base: Vec<MathNode>,
    sup: bool,
    arg: Vec<MathNode>,
    scripted: bool,
) -> Result<MathNode, DocxError> {
    let twice = || {
        bad(if sup {
            "two ^ in a row"
        } else {
            "two _ in a row"
        })
    };
    let last = if scripted { base.pop() } else { None };
    match (last, sup) {
        (Some(MathNode::Sub { base, sub }), true) => Ok(MathNode::SubSup {
            base,
            sub,
            sup: arg,
        }),
        (Some(MathNode::Sup { base, sup }), false) => Ok(MathNode::SubSup {
            base,
            sub: arg,
            sup,
        }),
        (Some(_), _) => twice(),
        (None, true) => Ok(MathNode::Sup { base, sup: arg }),
        (None, false) => Ok(MathNode::Sub { base, sub: arg }),
    }
}

/// Reads LaTeX of the supported subset into a tree. Anything outside the subset, an unclosed
/// group and a command without its arguments are refused.
pub fn parse_latex(input: &str) -> Result<Vec<MathNode>, DocxError> {
    let mut latex = Latex {
        chars: input.chars().collect(),
        pos: 0,
        depth: 0,
    };
    let nodes = latex.sequence(Stop::End)?;
    if nodes.is_empty() {
        return bad("the equation is empty");
    }
    Ok(nodes)
}

// ---- tree to LaTeX ----

#[derive(Default)]
struct Tex {
    out: String,
    /// the output ends in a command made of letters, which a letter must not run into
    word: bool,
}

impl Tex {
    fn command(&mut self, name: &str) {
        self.out.push('\\');
        self.out.push_str(name);
        self.word = true;
    }

    fn raw(&mut self, text: &str) {
        if self.word && text.starts_with(|c: char| c.is_ascii_alphabetic()) {
            self.out.push(' ');
        }
        self.out.push_str(text);
        self.word = false;
    }

    fn text(&mut self, text: &str) {
        for c in text.chars() {
            match (SYMBOLS.iter().find(|s| s.1 == c), c) {
                (_, '{' | '}' | '_' | '&' | '%' | '#' | '$' | ' ') => self.raw(&format!("\\{c}")),
                (_, '^' | '~') => self.raw(&format!("\\text{{{c}}}")),
                (Some((name, _)), _) => self.command(name),
                (None, _) => self.raw(c.encode_utf8(&mut [0; 4])),
            }
        }
    }

    fn group(&mut self, nodes: &[MathNode]) {
        self.raw("{");
        self.nodes(nodes);
        self.raw("}");
    }

    /// What a script hangs on: bare when LaTeX reads it back as one atom.
    fn base(&mut self, nodes: &[MathNode]) {
        match nodes {
            [MathNode::Run(t)] if t.chars().count() == 1 => self.text(t),
            [MathNode::Delim { .. }] => self.nodes(nodes),
            _ => self.group(nodes),
        }
    }

    fn script(&mut self, mark: &str, nodes: &[MathNode]) {
        self.raw(mark);
        match nodes {
            [MathNode::Run(t)] if t.len() == 1 && t.chars().all(char::is_alphanumeric) => {
                self.raw(t)
            }
            _ => self.group(nodes),
        }
    }

    fn delimiter(&mut self, d: &str) {
        match d {
            "" => self.raw("."),
            "{" | "}" => self.raw(&format!("\\{d}")),
            "‖" => self.raw("\\|"),
            "⟨" => self.command("langle"),
            "⟩" => self.command("rangle"),
            _ => self.raw(d),
        }
    }

    fn matrix(&mut self, env: &str, rows: &[Vec<Vec<MathNode>>]) {
        self.raw(&format!("\\begin{{{env}}}"));
        for (r, row) in rows.iter().enumerate() {
            if r > 0 {
                self.raw(" \\\\ ");
            }
            for (c, cell) in row.iter().enumerate() {
                if c > 0 {
                    self.raw(" & ");
                }
                self.nodes(cell);
            }
        }
        self.raw(&format!("\\end{{{env}}}"));
    }

    fn nodes(&mut self, nodes: &[MathNode]) {
        for node in nodes {
            match node {
                MathNode::Run(t) => self.text(t),
                MathNode::Raw(t) => {
                    let plain: String = t.chars().filter(|c| !"{}\\".contains(*c)).collect();
                    if !plain.is_empty() {
                        self.raw(&format!("\\text{{{plain}}}"));
                    }
                }
                MathNode::Frac { num, den } => {
                    self.command("frac");
                    self.group(num);
                    self.group(den);
                }
                MathNode::Sup { base, sup } => {
                    self.base(base);
                    self.script("^", sup);
                }
                MathNode::Sub { base, sub } => {
                    self.base(base);
                    self.script("_", sub);
                }
                MathNode::SubSup { base, sub, sup } => {
                    self.base(base);
                    self.script("_", sub);
                    self.script("^", sup);
                }
                MathNode::Sqrt { degree, body } => {
                    self.command("sqrt");
                    if let Some(degree) = degree {
                        let inner = nodes_to_latex(degree);
                        match inner.contains(']') {
                            true => self.raw(&format!("[{{{inner}}}]")),
                            false => self.raw(&format!("[{inner}]")),
                        }
                    }
                    self.group(body);
                }
                MathNode::Nary { op, sub, sup, body } => {
                    match NARY.iter().find(|n| n.1 == op) {
                        Some((name, _)) => self.command(name),
                        None => self.text(op),
                    }
                    for (mark, limit) in [("_", sub), ("^", sup)] {
                        if let Some(limit) = limit {
                            self.raw(mark);
                            self.group(limit);
                        }
                    }
                    if !body.is_empty() {
                        self.raw(" ");
                        self.nodes(body);
                    }
                }
                MathNode::Delim { open, close, inner } => {
                    let fence = (open.as_str(), close.as_str(), inner.as_slice());
                    match fence {
                        ("(", ")", [MathNode::Matrix { rows }]) => self.matrix("pmatrix", rows),
                        ("[", "]", [MathNode::Matrix { rows }]) => self.matrix("bmatrix", rows),
                        _ => {
                            self.command("left");
                            self.delimiter(open);
                            self.nodes(inner);
                            self.command("right");
                            self.delimiter(close);
                        }
                    }
                }
                MathNode::Matrix { rows } => self.matrix("matrix", rows),
            }
        }
    }
}

/// The tree as LaTeX of the supported subset, which [`parse_latex`] reads back.
pub fn nodes_to_latex(nodes: &[MathNode]) -> String {
    let mut tex = Tex::default();
    tex.nodes(nodes);
    tex.out
}

// ---- tree to OMML ----

fn wrap(out: &mut String, name: &str, nodes: &[MathNode]) {
    if nodes.is_empty() {
        out.push_str(&format!("<m:{name}/>"));
        return;
    }
    out.push_str(&format!("<m:{name}>"));
    write_omml(out, nodes);
    out.push_str(&format!("</m:{name}>"));
}

fn val(name: &str, value: &str) -> String {
    format!(r#"<m:{name} m:val="{}"/>"#, escape(value))
}

fn write_omml(out: &mut String, nodes: &[MathNode]) {
    for node in nodes {
        match node {
            MathNode::Run(t) | MathNode::Raw(t) => {
                let text = escape(t.as_str());
                out.push_str(&format!(
                    r#"<m:r><m:t xml:space="preserve">{text}</m:t></m:r>"#
                ));
            }
            MathNode::Frac { num, den } => {
                out.push_str("<m:f>");
                wrap(out, "num", num);
                wrap(out, "den", den);
                out.push_str("</m:f>");
            }
            MathNode::Sup { base, sup } => {
                out.push_str("<m:sSup>");
                wrap(out, "e", base);
                wrap(out, "sup", sup);
                out.push_str("</m:sSup>");
            }
            MathNode::Sub { base, sub } => {
                out.push_str("<m:sSub>");
                wrap(out, "e", base);
                wrap(out, "sub", sub);
                out.push_str("</m:sSub>");
            }
            MathNode::SubSup { base, sub, sup } => {
                out.push_str("<m:sSubSup>");
                wrap(out, "e", base);
                wrap(out, "sub", sub);
                wrap(out, "sup", sup);
                out.push_str("</m:sSubSup>");
            }
            MathNode::Sqrt { degree, body } => {
                out.push_str("<m:rad>");
                match degree {
                    Some(degree) => wrap(out, "deg", degree),
                    None => out.push_str(r#"<m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>"#),
                }
                wrap(out, "e", body);
                out.push_str("</m:rad>");
            }
            MathNode::Nary { op, sub, sup, body } => {
                // limits sit beside an integral sign and above and below any other operator
                let integral = op.starts_with(['∫', '∬', '∭', '∮']);
                let loc = if integral { "subSup" } else { "undOvr" };
                out.push_str(&format!(
                    "<m:nary><m:naryPr>{}{}",
                    val("chr", op),
                    val("limLoc", loc)
                ));
                for (name, limit) in [("subHide", sub), ("supHide", sup)] {
                    if limit.is_none() {
                        out.push_str(&val(name, "1"));
                    }
                }
                out.push_str("</m:naryPr>");
                wrap(out, "sub", sub.as_deref().unwrap_or_default());
                wrap(out, "sup", sup.as_deref().unwrap_or_default());
                wrap(out, "e", body);
                out.push_str("</m:nary>");
            }
            MathNode::Delim { open, close, inner } => {
                out.push_str(&format!(
                    "<m:d><m:dPr>{}{}</m:dPr>",
                    val("begChr", open),
                    val("endChr", close)
                ));
                wrap(out, "e", inner);
                out.push_str("</m:d>");
            }
            MathNode::Matrix { rows } => {
                let cols = rows.iter().map(Vec::len).max().unwrap_or(0).max(1);
                out.push_str(&format!(
                    r#"<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="{cols}"/><m:mcJc m:val="center"/></m:mcPr></m:mc></m:mcs></m:mPr>"#
                ));
                for row in rows {
                    out.push_str("<m:mr>");
                    row.iter().for_each(|cell| wrap(out, "e", cell));
                    out.push_str("</m:mr>");
                }
                out.push_str("</m:m>");
            }
        }
    }
}

/// The tree as an `<m:oMath>`, inside an `<m:oMathPara>` when `display`. The `m:` prefix is
/// left for the document to declare as [`OMML_NS`].
pub fn nodes_to_omml(nodes: &[MathNode], display: bool) -> String {
    let mut out = String::from("<m:oMath>");
    write_omml(&mut out, nodes);
    out.push_str("</m:oMath>");
    match display {
        true => format!("<m:oMathPara>{out}</m:oMathPara>"),
        false => out,
    }
}

/// [`parse_latex`] then [`nodes_to_omml`].
pub fn latex_to_omml(latex: &str, display: bool) -> Result<String, DocxError> {
    Ok(nodes_to_omml(&parse_latex(latex)?, display))
}

// ---- OMML to tree ----

/// One element of an equation, as far as the tree needs it.
#[derive(Default)]
struct El {
    math: bool,
    name: String,
    /// its `m:val`
    val: Option<String>,
    text: String,
    kids: Vec<El>,
}

impl El {
    fn new(math: bool, e: &BytesStart) -> Self {
        El {
            math,
            name: e.local_name().as_ref().to_string(),
            val: crate::reader::attr(e, "val"),
            ..El::default()
        }
    }

    fn kid(&self, name: &str) -> Option<&El> {
        self.kids.iter().find(|k| k.math && k.name == name)
    }

    fn arg(&self, name: &str) -> Vec<MathNode> {
        self.kid(name)
            .map(|k| sequence(&k.kids))
            .unwrap_or_default()
    }

    /// The property name of this element's properties child props.
    fn prop(&self, props: &str, name: &str) -> Option<&El> {
        self.kid(props)?.kid(name)
    }

    /// Whether the on/off property name is on.
    fn on(&self, props: &str, name: &str) -> bool {
        let off = |k: &El| matches!(k.val.as_deref(), Some("0" | "false" | "off"));
        self.prop(props, name).is_some_and(|k| !off(k))
    }

    fn all_text(&self, out: &mut String) {
        if self.math && self.name == "t" {
            out.push_str(&self.text);
        }
        self.kids.iter().for_each(|k| k.all_text(out));
    }
}

fn next_event<'i>(
    reader: &mut NsReader<&'i [u8]>,
    part: &str,
) -> Result<(Ns, bool, Event<'i>), DocxError> {
    let (ns, event) = reader.read_resolved_event().map_err(|e| xml_err(part, e))?;
    let (ns, math) = match ns {
        ResolveResult::Bound(Namespace(WML_NS)) => (Ns::W, false),
        ResolveResult::Bound(Namespace(MC_NS)) => (Ns::Mc, false),
        ResolveResult::Bound(Namespace(OMML_NS)) => (Ns::Other, true),
        _ => (Ns::Other, false),
    };
    Ok((ns, math, event))
}

/// Reads the content of root, whose start tag was just read, through its end tag.
fn read_tree(reader: &mut NsReader<&[u8]>, part: &str, root: El) -> Result<El, DocxError> {
    let mut stack = vec![root];
    loop {
        let (_, math, event) = next_event(reader, part)?;
        let ended = || xml_err(part, "an <m:oMath> is never closed");
        match &event {
            Event::Start(e) if stack.len() >= MAX_DEPTH => {
                reader
                    .read_to_end(e.name())
                    .map_err(|err| xml_err(part, err))?;
            }
            Event::Start(e) => stack.push(El::new(math, e)),
            Event::End(_) => {
                let done = stack.pop().ok_or_else(ended)?;
                match stack.last_mut() {
                    Some(parent) => parent.kids.push(done),
                    None => return Ok(done),
                }
            }
            Event::Eof => return Err(ended()),
            _ => {}
        }
        let top = stack.last_mut().ok_or_else(ended)?;
        match &event {
            Event::Empty(e) => top.kids.push(El::new(math, e)),
            Event::Text(t) => top.text.push_str(&t.xml10_content()),
            Event::CData(t) => top.text.push_str(&t.xml10_content()),
            Event::GeneralRef(r) => top.text.push(decode_ref(r, part)?),
            _ => {}
        }
    }
}

fn sequence(kids: &[El]) -> Vec<MathNode> {
    let mut out = Vec::new();
    kids.iter().for_each(|k| node(k, &mut out));
    merged(out)
}

fn node(el: &El, out: &mut Vec<MathNode>) {
    let properties = el.name.ends_with("Pr");
    if !el.math {
        // WordprocessingML around math (a tracked change, a bookmark) is looked through
        if !properties {
            el.kids.iter().for_each(|k| node(k, out));
        }
        return;
    }
    let chr = |props: &str, name: &str, default: &str| {
        let set = el
            .prop(props, name)
            .map(|k| k.val.clone().unwrap_or_default());
        set.unwrap_or_else(|| default.to_string())
    };
    let made = match el.name.as_str() {
        _ if properties => return,
        "oMath" => return el.kids.iter().for_each(|k| node(k, out)),
        "r" => {
            let texts = el.kids.iter().filter(|k| k.math && k.name == "t");
            let text: String = texts.map(|k| k.text.as_str()).collect();
            if text.is_empty() {
                return;
            }
            MathNode::Run(text)
        }
        "f" => MathNode::Frac {
            num: el.arg("num"),
            den: el.arg("den"),
        },
        "sSup" => MathNode::Sup {
            base: el.arg("e"),
            sup: el.arg("sup"),
        },
        "sSub" => MathNode::Sub {
            base: el.arg("e"),
            sub: el.arg("sub"),
        },
        "sSubSup" => MathNode::SubSup {
            base: el.arg("e"),
            sub: el.arg("sub"),
            sup: el.arg("sup"),
        },
        "rad" => {
            let degree = Some(el.arg("deg")).filter(|d| !d.is_empty());
            MathNode::Sqrt {
                degree: degree.filter(|_| !el.on("radPr", "degHide")),
                body: el.arg("e"),
            }
        }
        "nary" => {
            let limit = |name: &str, hide: &str| {
                let shown = !el.on("naryPr", hide);
                shown.then(|| el.arg(name)).filter(|l| !l.is_empty())
            };
            MathNode::Nary {
                op: chr("naryPr", "chr", "∫"),
                sub: limit("sub", "subHide"),
                sup: limit("sup", "supHide"),
                body: el.arg("e"),
            }
        }
        "d" => {
            let separator = chr("dPr", "sepChr", "|");
            let mut inner = Vec::new();
            for (i, part) in el
                .kids
                .iter()
                .filter(|k| k.math && k.name == "e")
                .enumerate()
            {
                if i > 0 && !separator.is_empty() {
                    inner.push(MathNode::Run(separator.clone()));
                }
                inner.extend(sequence(&part.kids));
            }
            MathNode::Delim {
                open: chr("dPr", "begChr", "("),
                close: chr("dPr", "endChr", ")"),
                inner: merged(inner),
            }
        }
        "m" => {
            let cells = |row: &El| -> Vec<Vec<MathNode>> {
                let cells = row.kids.iter().filter(|k| k.math && k.name == "e");
                cells.map(|c| sequence(&c.kids)).collect()
            };
            let rows = el.kids.iter().filter(|k| k.math && k.name == "mr");
            MathNode::Matrix {
                rows: rows.map(cells).collect(),
            }
        }
        // anything else keeps its text only
        _ => {
            let mut text = String::new();
            el.all_text(&mut text);
            if text.is_empty() {
                return;
            }
            MathNode::Raw(text)
        }
    };
    out.push(made);
}

struct EquationSpan {
    equation: MathEquation,
    range: Range<usize>,
    sole_display: Option<Range<usize>>,
}

struct Display {
    start: usize,
    depth: usize,
    equations: usize,
    has_siblings: bool,
}

/// Every `<m:oMath>` in a paragraph of the body or of a table cell, in document order, with
/// the byte range of the element in xml. Like paragraph paths, this leaves out what sits in a
/// text box, a drawing or `<mc:AlternateContent>`.
fn scan_equations(xml: &str, part: &str) -> Result<Vec<EquationSpan>, DocxError> {
    let mut reader = xml_reader(xml);
    let (mut tracker, mut out) = (Tracker::default(), Vec::new());
    let (mut para, mut display): (Option<(String, usize)>, Option<Display>) = (None, None);
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, math, event) = next_event(&mut reader, part)?;
        let closes = match &event {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(event, Event::Empty(_));
                let local = e.local_name();
                let local = local.as_ref();
                let mark = tracker.open(ns, local);
                if let Some(d) = display.as_mut().filter(|d| tracker.depth == d.depth + 1) {
                    match (math, local) {
                        (true, "oMath") => d.equations += 1,
                        (true, "oMathParaPr") => {}
                        _ => d.has_siblings = true,
                    }
                }
                if let Mark::Para(path) = mark {
                    para = Some((path, 0));
                    empty
                } else if para.is_some() && is_opaque(ns, local) && !empty {
                    reader
                        .read_to_end(e.name())
                        .map_err(|err| xml_err(part, err))?;
                    true
                } else if math && local == "oMathPara" && !empty && para.is_some() {
                    display = Some(Display {
                        start,
                        depth: tracker.depth,
                        equations: 0,
                        has_siblings: false,
                    });
                    false
                } else if let (true, "oMath", Some((path, count))) = (math, local, para.as_mut()) {
                    let root = El::new(true, e);
                    let tree = match empty {
                        true => root,
                        false => read_tree(&mut reader, part, root)?,
                    };
                    let nodes = sequence(&tree.kids);
                    *count += 1;
                    let equation = MathEquation {
                        target: format!("{path}/math[{count}]"),
                        para_path: path.clone(),
                        index: *count - 1,
                        display: display.is_some(),
                        latex: nodes_to_latex(&nodes),
                        nodes,
                    };
                    out.push(EquationSpan {
                        equation,
                        range: start..reader.buffer_position() as usize,
                        sole_display: None,
                    });
                    true
                } else {
                    empty
                }
            }
            Event::End(_) => true,
            Event::Eof => return Ok(out),
            _ => false,
        };
        if closes {
            if let Some(d) = display.take_if(|d| d.depth == tracker.depth) {
                if d.equations == 1 && !d.has_siblings {
                    if let Some(last) = out.last_mut() {
                        last.sole_display = Some(d.start..reader.buffer_position() as usize);
                    }
                }
            }
            if matches!(tracker.close(), Mark::ParaEnd) {
                para = None;
            }
        }
    }
}

/// The equations of the main part, for [`crate::DocxDocument::equations`].
pub(crate) fn equations(xml: &str, part: &str) -> Result<Vec<MathEquation>, DocxError> {
    Ok(scan_equations(xml, part)?
        .into_iter()
        .map(|e| e.equation)
        .collect())
}

/// The tree of the first `<m:oMath>` of an OMML fragment whose `m:` prefix may be undeclared.
pub fn omml_to_nodes(omml: &str) -> Result<Vec<MathNode>, DocxError> {
    let part = "OMML";
    let wrapped = format!(r#"<x xmlns:m="{OMML_NS}" xmlns:w="{WML_NS}">{omml}</x>"#);
    let mut reader = xml_reader(&wrapped);
    loop {
        match next_event(&mut reader, part)? {
            (_, true, Event::Start(e)) if e.local_name().as_ref() == "oMath" => {
                let tree = read_tree(&mut reader, part, El::new(true, &e))?;
                return Ok(sequence(&tree.kids));
            }
            (_, true, Event::Empty(e)) if e.local_name().as_ref() == "oMath" => {
                return Ok(Vec::new());
            }
            (_, _, Event::Eof) => return Err(xml_err(part, "no <m:oMath> element")),
            _ => {}
        }
    }
}

/// [`omml_to_nodes`] then [`nodes_to_latex`].
pub fn omml_to_latex(omml: &str) -> Result<String, DocxError> {
    Ok(nodes_to_latex(&omml_to_nodes(omml)?))
}

// ---- edits ----

/// xml with the `m:` prefix declared on its root element, which new math is written with.
fn with_math_namespace(xml: &str, part: &str) -> Result<String, DocxError> {
    let mut reader = xml_reader(xml);
    loop {
        let start = reader.buffer_position() as usize;
        let (_, _, event) = next_event(&mut reader, part)?;
        let (Event::Start(e) | Event::Empty(e)) = &event else {
            if matches!(event, Event::Eof) {
                return Err(xml_err(part, "no root element"));
            }
            continue;
        };
        let tag = &xml[start..reader.buffer_position() as usize];
        if e.attributes()
            .flatten()
            .any(|a| a.key.as_ref() == "xmlns:m")
        {
            return match tag.contains(OMML_NS) {
                true => Ok(xml.to_string()),
                false => Err(DocxError::Unsupported(format!(
                    "{part} uses the prefix m: for a namespace that is not Office math"
                ))),
            };
        }
        let close = if tag.ends_with("/>") { 2 } else { 1 };
        let at = start + tag.len() - close;
        let declaration = format!(r#" xmlns:m="{OMML_NS}""#);
        return Ok(splice(xml, vec![(at..at, declaration)]));
    }
}

/// Adds the equation latex as the last thing in the paragraph at path.
pub(crate) fn apply_insert_equation(
    batch: &Batch<'_>,
    xml: &str,
    path: &str,
    latex: &str,
    display: bool,
) -> Result<String, DocxError> {
    let omml = latex_to_omml(latex, display)?;
    let found = scan(xml, batch.main, batch.root, None)?;
    let block = &found.blocks[found.index(&canonical(path)?)?];
    if !block.para {
        return invalid(format!(
            "{path} is not a paragraph, so it cannot hold an equation"
        ));
    }
    let edit = block.append(xml, omml);
    with_math_namespace(&splice(xml, vec![edit]), batch.main)
}

fn find_equation(xml: &str, part: &str, target: &str) -> Result<EquationSpan, DocxError> {
    let wanted = target.trim();
    scan_equations(xml, part)?
        .into_iter()
        .find(|e| e.equation.target == wanted)
        .ok_or_else(|| DocxError::TargetNotFound(format!("equation {wanted}")))
}

pub(crate) fn apply_delete_equation(
    batch: &Batch<'_>,
    xml: &str,
    target: &str,
) -> Result<String, DocxError> {
    let found = find_equation(xml, batch.main, target)?;
    let range = found.sole_display.unwrap_or(found.range);
    crate::sdt::guard_block_edit(
        xml,
        batch.main,
        batch.root,
        &found.equation.para_path,
        &range,
    )?;
    Ok(splice(xml, vec![(range, String::new())]))
}

/// Replaces the equation at target (`/body/p[2]/math[1]`) with latex; an `<m:oMathPara>`
/// around it and everything beside it stay as written.
pub(crate) fn apply_set_equation(
    batch: &Batch<'_>,
    xml: &str,
    target: &str,
    latex: &str,
) -> Result<String, DocxError> {
    let omml = latex_to_omml(latex, false)?;
    let range = find_equation(xml, batch.main, target)?.range;
    with_math_namespace(&splice(xml, vec![(range, omml)]), batch.main)
}
