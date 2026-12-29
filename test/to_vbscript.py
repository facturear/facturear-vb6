#!/usr/bin/env python3
"""Turns the VB6 sources into one VBScript file, to run the tests with what Windows ships.

    python3 test/to_vbscript.py 32|64 out.vbs

VBScript shares the engine family, the COM calls and most of the syntax with VB6, but it has no types, no optional
parameters, no `On Error GoTo` and no `Declare`. This translates those: every typed variable, parameter and result is
converted on assignment, so a value VB6 would refuse is refused here too. What it cannot translate is an error, never
skipped. The functions VBScript lacks are in shim.vbs, and the Declares are tested apart, in declares.py.
"""
import pathlib
import re
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
SOURCES = [*sorted(ROOT.glob("src/*")), ROOT / "examples/Ejemplos.bas", ROOT / "test/FakeTransport.cls", ROOT / "test/Tests.bas"]
CONVERT = {"long": "CLng", "integer": "CInt", "string": "CStr", "boolean": "CBool", "double": "CDbl", "byte": "CByte",
           "currency": "CCur", "longptr": "CLng"}
ZERO = {"long": "CLng(0)", "integer": "0", "string": '""', "boolean": "False", "double": "CDbl(0)", "byte": "CByte(0)",
        "currency": "CCur(0)", "longptr": "CLng(0)"}
RENAMED = {"Str": "VbsStr", "Val": "VbsVal", "CDec": "VbsDec", "Format": "VbsFormat", "Environ": "VbsEnviron",
           "IsMissing": "VbsIsMissing", "StrPtr": "VbsPointer", "Collection": "VbsCollection"}
# Which class each way of naming an object leads to
OWNERS = {"invoices": "FacturearInvoices", "batches": "FacturearBatches", "webhooks": "FacturearWebhooks",
          "api": "Facturear", "mclient": "Facturear", "fake": "FakeTransport"}
KEYWORDS = set("if else elseif end do loop for next select case dim redim set exit on call const private public".split())

strings = []


def protect(line):
    def keep(found):
        strings.append(found[0])
        return f"«{len(strings) - 1}»"
    return re.sub(r'"(?:[^"]|"")*"', keep, line).split("'", 1)[0].rstrip()


def restore(text):
    return re.sub(r"«(\d+)»", lambda found: strings[int(found[1])], text)


def closing(text, start):
    """The position of the parenthesis that closes the one at start."""
    depth = 0
    for i in range(start, len(text)):
        depth += (text[i] == "(") - (text[i] == ")")
        if depth == 0:
            return i
    raise SyntaxError(f"unbalanced: {restore(text)}")


def split_top(text, separator=","):
    parts, depth, first = [], 0, 0
    for i, c in enumerate(text):
        depth += (c == "(") - (c == ")")
        if c == separator and depth == 0:
            parts.append(text[first:i].strip())
            first = i + 1
    return [*parts, text[first:].strip()]


def logical_lines(path, bits):
    """The code of a file: no headers or comments, continuations joined, #If resolved, one statement each."""
    raw = path.read_text("ascii").replace("\r\n", "\n")
    raw = re.sub(r"\AVERSION 1\.0 CLASS\nBEGIN\n.*?\nEND\n", "", raw, flags=re.S)
    skipping, pending = False, ""
    for line in raw.split("\n"):
        line = protect(line).strip()
        if line.startswith("#"):
            skipping = {"#If VBA7 Then": bits == 32, "#Else": bits == 64, "#End If": False}[line]
            continue
        if line.endswith(" _"):
            pending += line[:-1]
            continue
        line, pending = pending + line, ""
        if skipping or not line or line == "Option Explicit" or line.startswith("Attribute "):
            continue
        if re.fullmatch(r"\w+:", line):
            yield line
            continue
        for statement in split_top(line, ":"):
            yield from single_if(statement)


def single_if(line):
    found = re.fullmatch(r"If (.+?) Then (.+)", line)
    if not found:
        yield line
        return
    then, _, other = found[2].partition(" Else ")
    yield f"If {found[1]} Then"
    yield then
    if other:
        yield "Else"
        yield other
    yield "End If"


class Variable:
    def __init__(self, text):
        found = re.fullmatch(r"(Optional )?(ByVal |ByRef )?(ParamArray )?(\w+)(\([^)]*\))?(?: As (New )?(\w+))?(?: = (.+))?", text)
        if not found:
            raise SyntaxError(f"declaration: {restore(text)}")
        self.optional, self.many, self.name = bool(found[1]), bool(found[3]), found[4]
        self.by_value, self.bounds, self.new = found[2] == "ByVal ", found[5], bool(found[6])
        self.type, self.default = (found[7] or "Variant"), found[8]

    @property
    def kind(self):
        name = self.type.lower()
        return "long" if name in enums else name

    def missing(self):
        """What a call that leaves this parameter out passes."""
        if self.kind == "variant":
            return "VbsMissing"
        return self.default or ZERO.get(self.kind, "Nothing")

    def declare(self, prefix="Dim"):
        size = re.fullmatch(r"\(0 To (\d+)\)", self.bounds or "")
        yield f"{prefix} {self.name}" + (f"({size[1]})" if size else "")

    def initialize(self):
        if self.bounds is not None or self.kind in ("variant", "any"):
            return
        if self.new or self.type in records:
            yield f"Set {self.name} = New {self.type}"
        elif self.kind in ZERO:
            yield f"{self.name} = {ZERO[self.kind]}"
        else:
            yield f"Set {self.name} = Nothing"


class Procedure:
    def __init__(self, found, owner):
        self.owner, self.private = owner, found["scope"] == "Private"
        self.kind, self.name, rest = found["kind"], found["name"], found["rest"]
        end = closing(rest, 0)
        self.parameters = [Variable(p) for p in split_top(rest[1:end]) if p]
        self.result = Variable("result" + (rest[end + 1:] or " As Variant").replace("()", ""))
        self.array_result = rest.endswith("()")
        self.body = []


enums, records, constants, procedures, classes = {}, {}, {}, [], {}
PROCEDURE = re.compile(r"(?P<scope>Public|Private|Friend) (?P<kind>Sub|Function|Property (?:Get|Let|Set)) (?P<name>\w+)(?P<rest>\(.*)")


def read(path, bits):
    owner = path.stem if path.suffix == ".cls" else ""
    if owner:
        classes[owner] = []
    lines, own = list(logical_lines(path, bits)), {}
    i = 0
    while i < len(lines):
        line = lines[i]
        i += 1
        if found := re.fullmatch(r"(?:Public|Private) (Enum|Type) (\w+)", line):
            members = []
            while lines[i] != f"End {found[1]}":
                members.append(lines[i])
                i += 1
            i += 1
            if found[1] == "Type":
                records[found[2]] = [Variable(m) for m in members]
            else:
                enums[found[2].lower()] = True
                for member in members:
                    name, value = member.split(" = ")
                    constants[name] = str(eval(value.replace("vbObjectError", "-2147221504")))
        elif found := re.fullmatch(r"(Public|Private) Const (\w+) As \w+ = (.+)", line):
            name = found[2] if found[1] == "Public" else f"{path.stem}_{found[2]}"
            own[found[2]] = name
            constants[name] = found[3]
        elif re.match(r"Private Declare ", line):
            continue
        elif found := PROCEDURE.fullmatch(line):
            procedure = Procedure(found, owner)
            end = "End " + found["kind"].split()[0]
            while lines[i] != end:
                procedure.body.append(lines[i])
                i += 1
            i += 1
            procedures.append(procedure)
        elif found := re.fullmatch(r"(Public|Private) (.+)", line):
            target = classes[owner] if owner else module_variables
            target.append((found[1], Variable(found[2])))
        else:
            raise SyntaxError(f"{path.name}: {restore(line)}")
    # VBScript has no constants inside a class, and all the modules end up in one file
    for procedure in procedures:
        if own and not hasattr(procedure, "renamed"):
            procedure.body = [re.sub(r"\b(" + "|".join(own) + r")\b", lambda f: own[f[1]], s) for s in procedure.body]
            for parameter in procedure.parameters:
                if parameter.default in own:
                    parameter.default = own[parameter.default]
        procedure.renamed = True


module_variables = []


def signature(owner, name):
    return next((p for p in procedures if p.owner == owner and p.name.lower() == name.lower()), None)


class Translator:
    def __init__(self, procedure):
        self.p = procedure
        self.known = {v.name.lower(): v for _, v in module_variables}
        self.known |= {v.name.lower(): v for _, v in classes.get(procedure.owner, [])}
        self.known |= {v.name.lower(): v for v in procedure.parameters}
        self.locals = []
        self.selects = 0

    def callee(self, chain, dotted):
        """The signature behind a name, when leaving out an argument could matter."""
        *path, name = chain.split(".")
        if path:
            owner = OWNERS.get(path[-1].lower())
            return owner and signature(owner, name)
        if dotted or name.lower() in self.known:
            return None
        return (self.p.owner and signature(self.p.owner, name)) or signature("", name)

    def arguments(self, chain, dotted, inside):
        given = split_top(inside) if inside.strip() else []
        target = self.callee(chain, dotted)
        if target is None:
            if "" in given:
                raise SyntaxError(f"argument left out of an unknown call: {chain}({restore(inside)})")
            return [self.expression(a) for a in given]
        expected = target.parameters
        if expected and expected[-1].many:
            return ["Array(" + ", ".join(self.expression(a) for a in given) + ")"]
        named = {n: v for n, v in (a.split(":=") for a in given if ":=" in a)}
        given = [a for a in given if ":=" not in a]
        # A property used without its arguments, and then its default member: LastError.Body("x")
        if not expected and given:
            return [self.expression(a) for a in given]
        if len(given) > len(expected):
            raise SyntaxError(f"too many arguments: {chain}({restore(inside)})")
        result = []
        for i, parameter in enumerate(expected):
            value = given[i] if i < len(given) else named.get(parameter.name, "")
            if value:
                result.append(self.expression(value))
            elif parameter.optional:
                result.append(parameter.missing())
            else:
                raise SyntaxError(f"missing {parameter.name}: {chain}({restore(inside)})")
        return result

    def expression(self, text):
        text = re.sub(r"\bTypeOf (\w+) Is (\w+)", r'(TypeName(\1) = "\2")', text)
        text = re.sub(r"\b(\d+(?:\.\d+)?)#", r"CDbl(\1)", text)
        text = re.sub(r"(\w)\$", r"\1", text)
        # The address of the first element stands for the whole array
        while found := re.search(r"\bVarPtr\(", text):
            end = closing(text, found.end() - 1)
            text = text[:found.start()] + text[found.end():end].split("(")[0] + text[end + 1:]
        out, i = "", 0
        for found in iter(lambda: re.compile(r"([A-Za-z_]\w*(?:\.[A-Za-z_]\w*)*)?\(").search(text, i), None):
            end = closing(text, found.end() - 1)
            chain, inside = found[1], text[found.end():end]
            out += text[i:found.start()]
            if chain and chain.split(".")[-1] not in ("And", "Or", "Not", "Mod", "Is"):
                dotted = text[:found.start()].endswith(".")
                out += f"{RENAMED.get(chain, chain)}({', '.join(self.arguments(chain, dotted, inside))})"
            else:
                out += f"{chain or ''}({self.expression(inside)})"
            i = end + 1
        return out + re.sub(r"\bNew Collection\b", "New VbsCollection", text[i:])

    def convert(self, variable, value):
        if variable is None or variable.kind == "variant":
            return value
        return f"{CONVERT[variable.kind]}({value})" if variable.kind in CONVERT else value

    def assignment(self, target, value):
        found = re.fullmatch(r"(\w+)(\(.*\))?", target)
        variable = found and self.known.get(found[1].lower())
        if found and found[1].lower() == self.p.name.lower() and self.p.kind != "Sub":
            variable = self.p.result
            if self.p.array_result:
                return f"{target} = VbsBytes({value})"
        if variable and variable.bounds is not None and not found[2]:
            return f"{target} = VbsBytes({value})" if variable.kind == "byte" else f"{target} = {value}"
        if found and found[2] and (not variable or variable.bounds is None):
            variable = None
        return f"{self.expression(target)} = {self.convert(variable, value)}"

    def left_side(self, text):
        """Where the target of an assignment ends, or None if the statement is not one."""
        i = 0
        while found := re.compile(r"\.?[A-Za-z_]\w*").match(text, i):
            i = found.end()
            while i < len(text) and text[i] == "(":
                i = closing(text, i) + 1
        return i if i and text[i:i + 3] == " = " else None

    def statement(self, line):
        first = re.match(r"\w*", line)[0]
        if line == "DoEvents" or line == "Randomize":
            return
        if first == "Dim":
            variable = Variable(line[4:])
            self.known[variable.name.lower()] = variable
            if not variable.name.startswith("vbsSelect"):
                self.locals.append(variable)
            yield from variable.declare()
            yield from variable.initialize()
        elif found := re.fullmatch(r"ReDim (Preserve )?(\w+)\(0 To (.+?)\)", line):
            yield f"ReDim {found[1] or ''}{found[2]}({self.expression(found[3])})"
        elif found := re.fullmatch(r"Mid\$?\((.+)\) = (.+)", line):
            yield f"VbsMid {self.expression(found[1])}, {self.expression(found[2])}"
        elif found := re.fullmatch(r"Debug\.Print (.+)", line):
            yield f"WScript.Echo {self.expression(found[1])}"
        elif first == "Next":
            yield "Next"
        elif first == "Set":
            cut = self.left_side(line[4:])
            yield f"Set {self.expression(line[4:4 + cut])} = {self.expression(line[7 + cut:])}"
        elif first.lower() in KEYWORDS:
            if first == "On" and line not in ("On Error Resume Next", "On Error GoTo 0"):
                raise SyntaxError(line)
            yield self.expression(line)
        elif cut := self.left_side(line):
            yield self.assignment(line[:cut], self.expression(line[cut + 3:]))
        else:
            chain, _, rest = line.partition(" ")
            values = self.arguments(chain, False, rest)
            receiver = self.known.get(chain.split(".")[0].lower())
            if receiver and receiver.type == "Object":
                # Windows wants an array of Byte, which VBScript can hold but not build
                values = [f"VbsRaw({v})" if self.known.get(v.lower()) and self.known[v.lower()].bounds is not None else v for v in values]
            yield f"{chain} {', '.join(values)}".rstrip()

    def select(self, lines):
        """Case 1 To 5 and Case Is < 32 do not exist in VBScript: each case becomes a condition."""
        lines, stack = list(lines), []
        for i, line in enumerate(lines):
            if line.startswith("Select Case "):
                self.selects += 1
                stack.append(f"vbsSelect{self.selects}")
                lines[i] = [f"Dim {stack[-1]}", f"{stack[-1]} = {line[12:]}", "Select Case True"]
            elif line == "End Select":
                stack.pop()
            elif line.startswith("Case ") and line != "Case Else":
                conditions = []
                for item in split_top(line[5:]):
                    if found := re.fullmatch(r"(.+) To (.+)", item):
                        conditions.append(f"({stack[-1]} >= {found[1]} And {stack[-1]} <= {found[2]})")
                    elif found := re.fullmatch(r"Is ([<>=]+) (.+)", item):
                        conditions.append(f"({stack[-1]} {found[1]} {found[2]})")
                    else:
                        conditions.append(f"({stack[-1]} = {item})")
                lines[i] = "Case " + ", ".join(conditions)
        return [s for line in lines for s in (line if isinstance(line, list) else [line])]

    def block(self, lines):
        return [out for line in self.select(lines) for out in self.statement(line)]

    def translate(self):
        p = self.p
        is_sub = p.kind in ("Sub", "Property Let", "Property Set")
        scope = "Private" if p.private else "Public"
        default = "Default " if p.owner == "FacturearJson" and p.kind == "Property Get" and p.name == "Value" else ""
        names = ", ".join(("ByVal " if v.by_value or v.many else "ByRef ") + v.name for v in p.parameters)
        yield f"{scope} {default}{p.kind} {p.name}({names})"
        for v in p.parameters:
            if v.by_value and v.kind in CONVERT:
                yield f"{v.name} = {self.convert(v, v.name)}"
        result = Variable(f"{p.name} As {p.result.type}")
        if not is_sub and not p.array_result:
            yield from result.initialize()

        jump = next((i for i, s in enumerate(p.body) if re.fullmatch(r"On Error GoTo [A-Za-z]\w*", s)), None)
        if jump is None:
            yield from self.block(p.body)
        else:
            yield from self.guarded(jump, is_sub)
        yield "End " + p.kind.split()[0]

    def guarded(self, jump, is_sub):
        """On Error GoTo: the body moves to a Sub of its own, and what follows the label runs if that Sub fails.

        VB6 leaves Err set for the caller when a handler ends without Err.Clear, and so does this.
        """
        p, label = self.p, self.p.body[jump].split()[-1] + ":"
        at = p.body.index(label)
        yield from self.block(p.body[:jump])
        inside, handler = p.body[jump + 1:at], p.body[at + 1:]
        if inside[-1].startswith("Exit "):
            inside.pop()
        elif handler:
            raise SyntaxError(f"{p.name} falls into its error handler")
        inside = self.block(inside)
        # The Sub works on the variables of this one
        declared = [s for s in inside if s.startswith("Dim ")]
        if [s for s in declared if "vbsSelect" not in s]:
            raise SyntaxError(f"{p.name}: Dim after On Error GoTo")
        shared = ["vbsDone", *(v.name for v in p.parameters), *(v.name for v in self.locals)]
        result = lambda s: re.sub(r"^((?:Set )?)" + p.name + r"\b", r"\1vbsResult", s)
        self.extra = [f"Private Sub {p.name}__try({', '.join('ByRef ' + n for n in ['vbsResult', *shared])})",
                      *(re.sub(r"^Exit (Function|Property|Sub)$", "vbsDone = True: Exit Sub", result(s)) for s in inside),
                      "vbsDone = True", "End Sub"]
        yield "Dim vbsResult, vbsNumber, vbsText, vbsDone"
        yield "vbsDone = False"
        for s in Variable(f"vbsResult As {p.result.type}").initialize():
            yield s
        yield "On Error Resume Next"
        yield f"{p.name}__try {', '.join(['vbsResult', *shared])}"
        yield "vbsNumber = Err.Number"
        yield "vbsText = Err.Description"
        yield "On Error GoTo 0"
        yield "If Not vbsDone Then"
        for s in self.block(handler):
            yield result(s).replace("Err.Number", "vbsNumber").replace("Err.Description", "vbsText").replace("Err.Clear", "vbsNumber = 0")
        yield "If vbsNumber <> 0 Then Err.Number = vbsNumber"
        yield "End If"
        if not is_sub:
            yield f"If IsObject(vbsResult) Then Set {p.name} = vbsResult Else {p.name} = vbsResult"


def emit(procedure):
    translator = Translator(procedure)
    lines = list(translator.translate())
    return lines + getattr(translator, "extra", [])


def main(bits, target):
    for path in SOURCES:
        read(path, bits)
    out = ["Option Explicit"]
    out += [f"Const {name} = {value}" for name, value in constants.items()]
    for name, fields in records.items():
        out += [f"Class {name}", *(f"Public {v.name}" for v in fields), "End Class"]
    for _, variable in module_variables:
        out += [*variable.declare(), *variable.initialize()]
    repeated = [p.name for p in procedures if not p.owner]
    if len(repeated) != len(set(map(str.lower, repeated))):
        raise SyntaxError("two modules have a procedure with the same name")
    for name, variables in classes.items():
        out += [f"Class {name}", *(s for scope, v in variables for s in v.declare(scope))]
        start = [s for _, v in variables for s in v.initialize()]
        mine = [p for p in procedures if p.owner == name]
        for procedure in mine:
            lines = emit(procedure)
            if procedure.name == "Class_Initialize":
                lines[1:1], start = start, []
            out += lines
        if start:
            out += ["Private Sub Class_Initialize()", *start, "End Sub"]
        out.append("End Class")
    for procedure in procedures:
        if not procedure.owner:
            out += emit(procedure)
    text = restore("\n".join(out)) + "\n" + (ROOT / "test/shim.vbs").read_text("ascii") + "\nMain\n"
    pathlib.Path(target).write_bytes(text.replace("\n", "\r\n").encode("ascii"))
    print(f"{target}: {len(procedures)} procedures, {len(classes)} classes")


if __name__ == "__main__":
    main(int(sys.argv[1]), sys.argv[2])
