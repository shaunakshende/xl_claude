// The xl command. "xl help" lists what it does.
import AppKit

setvbuf(stdout, nil, _IOFBF, 1 << 16)

// MARK: Arguments

struct Arguments {
    var plain: [String] = [], options: [String: String] = [:]

    /// Options in `flags` stand alone; those in `named` take a value. Anything after "--" is plain.
    init(_ all: [String], flags: Set<String> = [], named: Set<String> = []) throws {
        var i = 0, optionsEnded = false
        while i < all.count {
            let word = all[i]
            if optionsEnded || !word.hasPrefix("-") || word.count == 1 || word.dropFirst().first?.isNumber == true || word.dropFirst().first == "." { plain.append(word) }
            else if word == "--" { optionsEnded = true }
            else {
                let name = word == "-w" ? "workbook" : String(word.drop { $0 == "-" })
                if flags.contains(name) { options[name] = "" }
                else if named.contains(name) || name == "workbook" {
                    i += 1
                    guard i < all.count else { throw Problem("\(word) needs a value.") }
                    options[name] = all[i]
                } else { throw Problem("Unknown option \(word). Run \"xl help\". To write a value that starts with a dash, put -- before it.") }
            }
            i += 1
        }
    }
    func has(_ name: String) -> Bool { options[name] != nil }
}

func note(_ text: String) { fflush(stdout); FileHandle.standardError.write(Data((text + "\n").utf8)) }

func printJSON(_ value: Any) throws {
    print(String(decoding: try JSONSerialization.data(withJSONObject: value, options: [.prettyPrinted, .sortedKeys, .withoutEscapingSlashes]), as: UTF8.self))
}

// MARK: Finding the right cells

/// A sheet that is known to exist.
struct Sheet {
    let book: String, name: String

    static func book(_ wanted: String?) throws -> String {
        let found = try Excel.call("books").items
        guard found.count == 2 else { throw Problem("No workbook is open. Run: xl open FILE, or: xl new") }
        guard let wanted else { return found[0].stringValue ?? "" }
        let names = found[1].descriptorType == typeAEList ? found[1].strings : [found[1].stringValue ?? ""]
        guard let match = names.first(where: { $0.caseInsensitiveCompare(wanted) == .orderedSame }) else {
            throw Problem("No open workbook is called \"\(wanted)\". Open now: \(names.joined(separator: ", ")).")
        }
        return match
    }
    static func all(_ book: String) throws -> (active: String, names: [String]) {
        let found = try Excel.call("sheets", book).items
        guard found.count == 2 else { throw Problem("Excel didn't list the sheets of \(book).") }
        return (found[0].stringValue ?? "", found[1].descriptorType == typeAEList ? found[1].strings : [found[1].stringValue ?? ""])
    }
    static func find(_ name: String?, in book: String) throws -> Sheet {
        let (active, names) = try all(book), wanted = name ?? active
        guard let match = names.first(where: { $0.caseInsensitiveCompare(wanted) == .orderedSame }) else {
            throw Problem(name == nil ? "The active sheet, \"\(active)\", has no cells. Name a sheet, like Data!A1." : "There is no sheet called \"\(wanted)\". Sheets: \(names.joined(separator: ", ")).")
        }
        return Sheet(book: book, name: match)
    }

    func used() throws -> Block {
        guard let block = Block(try Excel.call("usedrange", book, name).stringValue ?? "") else { throw Problem("Excel didn't say which cells of \(name) are in use.") }
        return block.isOpen ? Block(top: 1, left: 1, rows: block.rows, columns: block.columns) : block
    }
    func label(_ block: Block) -> String { Reference.quoted(name) + "!" + block.address }

    /// Reading the values of several cells at once can crash Excel (seen in 16.105) if one of them is an error like #N/A.
    /// So this finds the errors first, and splits the block to read only the cells around them.
    func values(_ block: Block) throws -> [[Value]] {
        let top = block.top!, left = block.left!
        var result = Array(repeating: Array(repeating: Value.empty, count: block.columns), count: block.rows)
        let errors = try errorCells(block)
        var waiting = [block], asked = 0, formulas: [[String]]?, shown: [[String]]?
        while let next = waiting.popLast() {
            let clean = errors.map { errors in !(next.top!...next.bottom!).contains { row in errors[row - top][(next.left! - left)...(next.right! - left)].contains(true) } } ?? (next.count == 1)
            if clean, asked < 1000 {
                asked += 1
                for (r, row) in try Excel.call("getvalues", book, name, next.address).table.enumerated() { for (c, cell) in row.enumerated() { result[next.top! - top + r][next.left! - left + c] = cell.value } }
                guard errors == nil, result[next.top! - top][next.left! - left] == .empty else { continue }
            } else if !clean, next.count > 1, asked < 1000 {
                let (a, b) = next.halves
                waiting += [a, b]
                continue
            }
            // An error, or a sheet with so many of them that the text has to do for the rest.
            if formulas == nil { formulas = try self.formulas(block); shown = try text(block) }
            for row in next.top!...next.bottom! { for column in next.left!...next.right! {
                let r = row - top, c = column - left, formula = formulas![r][c], text = shown![r][c]
                if formula.isEmpty { continue }
                if text.hasPrefix("#") { result[r][c] = .error(text) }
                else if formula.hasPrefix("=") { result[r][c] = Double(text).map { .number($0) } ?? (text.isEmpty ? .empty : .text(text)) }
                else { result[r][c] = Double(formula).map { .number($0) } ?? .text(formula) }
            } }
        }
        return result
    }
    /// Which cells are errors. nil if Excel can't say.
    private func errorCells(_ block: Block) throws -> [[Bool]]? {
        func escaped(_ text: String) -> String { text.replacingOccurrences(of: "'", with: "''") }
        let answer = try Excel.call("evaluated", "--ISERROR('[\(escaped(book))]\(escaped(name))'!\(block.address))")
        // One cell comes back by itself and one row as a plain list.
        let rows = answer.descriptorType != typeAEList ? [[answer]] : answer.items.first?.descriptorType == typeAEList ? answer.items.map(\.items) : [answer.items]
        guard rows.count == block.rows, rows.allSatisfy({ $0.count == block.columns && $0.allSatisfy { if case .number = $0.value { return true } else { return false } } }) else { return nil }
        return rows.map { $0.map { $0.doubleValue != 0 } }
    }
    func formulas(_ block: Block) throws -> [[String]] { try Excel.call("getformulas", book, name, block.address).table.map { $0.map { $0.stringValue ?? "" } } }
    func text(_ block: Block) throws -> [[String]] { try Excel.call("gettext", book, name, block.address).table.map { $0.map { $0.stringValue ?? "" } } }

    /// The number formats of a block, as few pieces as possible. nil if they are too mixed to list.
    func looks(_ block: Block) throws -> [[String]]? {
        var pieces: [[String]] = [], waiting = [block], asked = 0
        while let next = waiting.popLast() {
            asked += 1
            guard asked <= 1500 else { return nil }
            let answer = try Excel.call("getlook", book, name, next.address)
            if answer.descriptorType != typeType, let format = answer.stringValue { pieces.append([next.address, format]); continue }
            guard next.count > 1 else { continue }
            let (a, b) = next.halves
            waiting += [a, b]
        }
        return pieces
    }
    func set(_ block: Block, _ rows: [[String]]) throws {
        try Excel.call("setvalues", book, name, block.address, block.count == 1 ? rows[0][0] as Any : rows as Any)
    }
}

struct Target {
    let sheet: Sheet, block: Block?
    init(_ text: String?, _ arguments: Arguments) throws {
        let reference = try text.map { try Reference($0) }
        sheet = try Sheet.find(reference?.sheet, in: try Sheet.book(arguments.options["workbook"]))
        block = reference?.block
    }
}

// MARK: Changing cells, with undo

struct Change: Codable { var id: String, book: String, sheet: String, range: String, before: [[String]], after: [[String]], looks: [[String]] }

enum History {
    /// Kept private to this user, because it holds cell contents.
    static let folder = FileManager.default.urls(for: .applicationSupportDirectory, in: .userDomainMask)[0].appendingPathComponent("localXL/undo")
    static func files() -> [URL] {
        ((try? FileManager.default.contentsOfDirectory(at: folder, includingPropertiesForKeys: nil)) ?? []).filter { $0.pathExtension == "json" }.sorted { $0.lastPathComponent < $1.lastPathComponent }
    }
    static func add(_ change: Change) throws {
        try FileManager.default.createDirectory(at: folder, withIntermediateDirectories: true, attributes: [.posixPermissions: 0o700])
        let file = folder.appendingPathComponent(String(format: "%.6f.json", Date().timeIntervalSince1970))
        guard FileManager.default.createFile(atPath: file.path, contents: try JSONEncoder().encode(change), attributes: [.posixPermissions: 0o600]) else { throw Problem("Couldn't record the undo step, so nothing was changed.") }
        for old in files().dropLast(20) { try? FileManager.default.removeItem(at: old) }
    }
    static func update(_ change: Change) throws { if let last = files().last { try JSONEncoder().encode(change).write(to: last) } }
}

let largest = 200_000

/// Records the cells, makes the change, and reads the cells back.
func change(_ sheet: Sheet, _ block: Block, _ make: () throws -> Void) throws -> Change {
    guard block.count <= largest else { throw Problem("That is \(block.count) cells. The most in one go is \(largest).") }
    if case .bool(true) = try Excel.call("isprotected", sheet.book, sheet.name).value { throw Problem("The sheet \"\(sheet.name)\" is protected. The user can unprotect it in Excel's Review tab.") }
    guard case .bool(false) = try Excel.call("isarray", sheet.book, sheet.name, block.address).value else { throw Problem("\(sheet.label(block)) includes an array formula. Change that in Excel.") }
    let old = try sheet.formulas(block), values = try sheet.values(block)
    guard let looks = try sheet.looks(block) else { throw Problem("Those cells have too many different number formats to undo safely. Change fewer cells at a time.") }
    let before = zip(old, values).map { zip($0, $1).map { retyped(formula: $0, value: $1) } }
    var change = Change(id: try Excel.call("bookinfo", sheet.book).items.first?.stringValue ?? sheet.book, book: sheet.book, sheet: sheet.name, range: block.address, before: before, after: old, looks: looks)
    try History.add(change)
    defer { // even if Excel complained, it may have changed something
        if let now = try? sheet.formulas(block) { change.after = now; try? History.update(change) }
    }
    try make()
    change.after = try sheet.formulas(block)
    return change
}

func firstLost(_ typed: (Int, Int) -> String, _ change: Change) -> (Int, Int)? {
    for (r, row) in change.after.enumerated() { for (c, now) in row.enumerated() where !kept(typed: typed(r, c), now: now) { return (r, c) } }
    return nil
}

func summary(_ sheet: Sheet, _ block: Block, _ verb: String) {
    print("\(verb) \(sheet.label(block)) in \(sheet.book) (\(block.count) cell\(block.count == 1 ? "" : "s")).")
}

func hexColor(_ text: String) throws -> [Int] {
    let hex = text.hasPrefix("#") ? String(text.dropFirst()) : text
    guard hex.count == 6, let number = Int(hex, radix: 16) else { throw Problem("\"\(text)\" isn't a color. Use six digits, like FFE699.") }
    return [number >> 16, number >> 8 & 255, number & 255]
}

func onOff(_ text: String) throws -> Bool {
    guard ["on", "off"].contains(text) else { throw Problem("Say on or off, not \"\(text)\".") }
    return text == "on"
}

func guide() throws -> String {
    let program = URL(fileURLWithPath: Bundle.main.executablePath ?? CommandLine.arguments[0]).resolvingSymlinksInPath().deletingLastPathComponent()
    for place in ["../Resources/guide.md", "guide.md"] {
        if let text = try? String(contentsOf: program.appendingPathComponent(place), encoding: .utf8) { return text }
    }
    throw Problem("guide.md is missing. Reinstall localXL.")
}

// MARK: Commands

func run(_ command: String, _ rest: [String]) throws {
    switch command {
    case "help", "--help", "-h":
        let text = try guide()
        print("xl works on the workbook that is open in Excel.\n")
        print(text.components(separatedBy: "```")[1].trimmingCharacters(in: .newlines))
        print("\nREF is like B2, B2:D9, A:C or 'My sheet'!B2. Add -w \"Name.xlsx\" to choose a workbook.\n\"xl guide\" prints the full instructions, for Claude or another assistant.")

    case "guide": print(try guide())

    case "status":
        let a = try Arguments(rest, flags: ["json"])
        let found = try Excel.call("books").items
        guard found.count == 2 else { throw Problem("Excel is open, but no workbook is.") }
        let active = found[0].stringValue ?? "", names = found[1].descriptorType == typeAEList ? found[1].strings : [active]
        let info = try Excel.call("bookinfo", active).items, path = info[0].stringValue ?? "", saved = info[1].booleanValue
        let sheet = try Sheet.all(active).active
        let selection = Block((try? Excel.call("selected").stringValue) ?? "")?.address
        if a.has("json") {
            try printJSON(["workbook": active, "path": path.contains("/") ? path : "", "saved": saved, "sheet": sheet,
                           "selection": selection.map { Reference.quoted(sheet) + "!" + $0 } ?? "", "open": names] as [String: Any])
        } else {
            print("Workbook   \(active)\(saved ? "" : " (has unsaved changes)")\nFile       \(path.contains("/") ? path : "never saved")\nSheet      \(sheet)\nSelection  \(selection.map { Reference.quoted(sheet) + "!" + $0 } ?? "not a single block of cells")")
            if names.count > 1 { print("Also open  \(names.filter { $0 != active }.joined(separator: ", "))") }
        }

    case "sheets":
        let a = try Arguments(rest), book = try Sheet.book(a.options["workbook"]), (active, names) = try Sheet.all(book)
        for name in names { print("\(name == active ? "*" : " ") \(name)\t\(try Sheet(book: book, name: name).used().address)") }

    case "read":
        let a = try Arguments(rest, flags: ["formulas", "text", "csv", "json", "all"])
        guard a.plain.count <= 1 else { throw Problem("Read one range at a time.") }
        let target = try Target(a.plain.first, a), used = try target.sheet.used()
        var block = (target.block ?? used).within(used)
        let rows = block.rows
        if rows > 500, !a.has("all") { block.bottom = block.top! + 499 }
        guard block.count <= largest else { throw Problem("That is \(block.count) cells. The most in one go is \(largest).") }
        if a.has("json") {
            let cells: [[Any]] = a.has("formulas") ? try target.sheet.formulas(block) : a.has("text") ? try target.sheet.text(block) : try target.sheet.values(block).map { $0.map(\.json) }
            print(String(decoding: try JSONSerialization.data(withJSONObject: ["range": target.sheet.label(block), "rows": cells] as [String: Any], options: [.sortedKeys, .withoutEscapingSlashes]), as: UTF8.self))
        } else {
            let cells = a.has("formulas") ? try target.sheet.formulas(block) : a.has("text") ? try target.sheet.text(block) : try target.sheet.values(block).map { $0.map(\.text) }
            print(Table.write(cells, separator: a.has("csv") ? "," : "\t"))
        }
        note("(\(target.sheet.label(block))\(block.rows < rows ? ", the first 500 of \(rows) rows; add --all for the rest" : ""))")

    case "find", "errors":
        let a = try Arguments(rest), book = try Sheet.book(a.options["workbook"])
        guard a.plain.count == (command == "find" ? 1 : 0) else { throw Problem(command == "find" ? "Usage: xl find TEXT" : "Usage: xl errors") }
        let kinds = ["#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"]
        var hits = 0
        for name in try Sheet.all(book).names {
            let sheet = Sheet(book: book, name: name), used = try sheet.used()
            guard used.count <= largest else { note("Skipped \(name): it has more than \(largest) cells."); continue }
            let values = try sheet.values(used), formulas = try sheet.formulas(used)
            for r in values.indices { for c in values[r].indices {
                let value = values[r][c].text, formula = formulas[r][c]
                let hit = command == "find" ? (value.localizedCaseInsensitiveContains(a.plain[0]) || formula.localizedCaseInsensitiveContains(a.plain[0])) : (kinds.contains(value) && formula.hasPrefix("="))
                guard hit else { continue }
                hits += 1
                if hits <= 200 { print("\(Reference.quoted(name))!\(Block.cell(used.top! + r, used.left! + c))\t\(value)\(formula.hasPrefix("=") ? "\t" + formula : "")") }
            } }
        }
        note(hits > 200 ? "(\(hits) cells; the first 200 are shown)" : "(\(hits) cell\(hits == 1 ? "" : "s"))")

    case "write":
        let a = try Arguments(rest, flags: ["csv", "tsv", "json"])
        guard let place = a.plain.first else { throw Problem("Usage: xl write REF VALUE...   or: xl write REF < table.tsv") }
        var rows: [[String]]
        if a.plain.count > 1 { rows = [Array(a.plain.dropFirst())] } else {
            guard isatty(0) == 0 else { throw Problem("Give values after \(place), or send a table to standard input.") }
            let data = FileHandle.standardInput.readDataToEndOfFile()
            guard let text = String(data: data, encoding: .utf8) else { throw Problem("The input isn't UTF-8 text.") }
            rows = a.has("json") ? try Table.parseJSON(data) : try Table.parse(text, separator: a.has("csv") ? "," : "\t")
        }
        rows = Table.squared(rows)
        guard let width = rows.first?.count, width > 0 else { throw Problem("There is nothing to write.") }
        let target = try Target(place, a)
        guard let given = target.block, !given.isOpen else { throw Problem("Say which cell to start at, like Data!B2.") }
        let block = Block(top: given.top!, left: given.left!, rows: rows.count, columns: width)
        guard block.bottom! <= Block.maxRow, block.right! <= Block.maxColumn else { throw Problem("The table runs off the edge of the sheet.") }
        guard given.count == 1 || given == block else { throw Problem("The table is \(rows.count) x \(width) but \(given.address) is \(given.rows) x \(given.columns). Give only the first cell, or use \"xl fill\" to repeat one value.") }
        let made = try change(target.sheet, block) { try target.sheet.set(block, rows) }
        if let (r, c) = firstLost({ rows[$0][$1] }, made) {
            let formula = rows.flatMap { $0 }.first { $0.hasPrefix("=") }
            throw Problem("Excel didn't accept everything. \(Block.cell(block.top! + r, block.left! + c)) was given \(rows[r][c].debugDescription) and now holds \(made.after[r][c].debugDescription)." + (formula != nil && block.count > 1 ? " One bad formula makes Excel drop the whole table, so check the formulas." : "") + " \"xl undo\" puts back what was there.")
        }
        summary(target.sheet, block, "Wrote")

    case "fill":
        let a = try Arguments(rest)
        guard a.plain.count == 2 else { throw Problem("Usage: xl fill RANGE VALUE") }
        let target = try Target(a.plain[0], a)
        guard let block = target.block, !block.isOpen else { throw Problem("Say exactly which cells to fill, like C2:C50.") }
        let made = try change(target.sheet, block) { try Excel.call("setvalues", target.sheet.book, target.sheet.name, block.address, a.plain[1]) }
        // Formulas move with each cell, so only the first one looks the way it was typed.
        // A formula moves with each cell, so only the first one still looks the way it was typed.
        let formula = a.plain[1].hasPrefix("=")
        if let (r, c) = firstLost({ !formula || ($0 == 0 && $1 == 0) ? a.plain[1] : made.after[$0][$1].isEmpty ? "?" : "'" }, made) {
            throw Problem("Excel didn't accept that. \(Block.cell(block.top! + r, block.left! + c)) now holds \(made.after[r][c].debugDescription). \"xl undo\" puts back what was there.")
        }
        summary(target.sheet, block, "Filled")

    case "clear":
        let a = try Arguments(rest)
        guard a.plain.count == 1 else { throw Problem("Usage: xl clear RANGE") }
        let target = try Target(a.plain[0], a)
        guard let block = target.block?.within(try target.sheet.used()) else { throw Problem("Say which cells to clear, like B2:D9.") }
        let made = try change(target.sheet, block) { try Excel.call("clearcells", target.sheet.book, target.sheet.name, block.address) }
        guard made.after.allSatisfy({ $0.allSatisfy(\.isEmpty) }) else { throw Problem("Some of those cells still have contents. \"xl undo\" puts back what was there.") }
        summary(target.sheet, block, "Cleared")

    case "undo":
        let a = try Arguments(rest, flags: ["force"])
        guard let file = History.files().last else { throw Problem("There is nothing to undo.") }
        let last = try JSONDecoder().decode(Change.self, from: Data(contentsOf: file))
        let sheet = try Sheet.find(last.sheet, in: try Sheet.book(last.book)), block = Block(last.range)!
        guard try a.has("force") || Excel.call("bookinfo", sheet.book).items.first?.stringValue == last.id else { throw Problem("The open \(last.book) is a different file from the one that was changed, or it was saved somewhere else since. Check, then use \"xl undo --force\".") }
        guard try a.has("force") || sheet.formulas(block) == last.after else { throw Problem("\(sheet.label(block)) has changed since then. \"xl undo --force\" replaces it anyway.") }
        try sheet.set(block, last.before)
        for look in last.looks { try Excel.call("setlook", sheet.book, sheet.name, look[0], "number", look[1]) }
        let now = try sheet.formulas(block)
        for (r, row) in last.before.enumerated() { for (c, old) in row.enumerated() where !kept(typed: old, now: now[r][c]) { throw Problem("Excel didn't take back \(Block.cell(block.top! + r, block.left! + c)). The undo step is still kept.") } }
        try FileManager.default.removeItem(at: file)
        summary(sheet, block, "Put back")

    case "format":
        let a = try Arguments(rest, named: ["bold", "italic", "size", "color", "fill", "number", "align", "wrap", "width"])
        guard a.plain.count == 1, let block = try Reference(a.plain[0]).block else { throw Problem("Usage: xl format RANGE --bold on --fill FFE699 --number '0.00' ...") }
        var looks: [(String, Any)] = []
        for (name, text) in a.options.sorted(by: { $0.key < $1.key }) where name != "workbook" {
            switch name {
            case "bold", "italic", "wrap": looks.append((name, try onOff(text)))
            case "color": looks.append((name, try hexColor(text)))
            case "fill": looks.append(text == "none" ? ("nofill", "") : (name, try hexColor(text)))
            case "number": looks.append((name, text))
            case "align":
                guard ["left", "center", "right"].contains(text) else { throw Problem("--align is left, center or right.") }
                looks.append((text, ""))
            case "width" where text == "auto": looks.append(("autofit", ""))
            default:
                guard let number = Double(text), number > 0, number <= 409 else { throw Problem("--\(name) needs a number\(name == "width" ? " or auto" : "").") }
                looks.append((name, number))
            }
        }
        guard !looks.isEmpty else { throw Problem("Say what to change, like --bold on.") }
        let target = try Target(a.plain[0], a)
        for (kind, value) in looks { try Excel.call("setlook", target.sheet.book, target.sheet.name, block.address, kind, value) }
        summary(target.sheet, block, "Formatted")

    case "chart":
        let a = try Arguments(rest, named: ["type", "title", "at"]), kind = a.options["type"] ?? "column"
        guard a.plain.count == 1 else { throw Problem("Usage: xl chart RANGE --type line --title T --at F2") }
        guard ["column", "bar", "line", "area", "pie", "scatter"].contains(kind) else { throw Problem("--type is column, bar, line, area, pie or scatter.") }
        let target = try Target(a.plain[0], a)
        guard let block = target.block, !block.isOpen else { throw Problem("Say exactly which cells to plot, like A1:B9.") }
        let at = try a.options["at"] ?? Block.cell(block.top!, min(target.sheet.used().right! + 2, Block.maxColumn))
        guard let corner = Block(at), corner.count == 1 else { throw Problem("--at needs one cell, like F2.") }
        let name = try Excel.call("addchart", target.sheet.book, target.sheet.name, block.address, kind, a.options["title"] ?? "", corner.address).stringValue ?? "a chart"
        print("Added \(name) at \(target.sheet.label(corner)) in \(target.sheet.book).")

    case "sheet":
        let a = try Arguments(rest), book = try Sheet.book(a.options["workbook"]), names = try Sheet.all(book).names
        func check(_ name: String) throws {
            guard (1...31).contains(name.count), !name.contains(where: { ":\\/?*[]".contains($0) }), !name.hasPrefix("'"), !name.hasSuffix("'") else { throw Problem("A sheet name has at most 31 characters and none of : \\ / ? * [ ]") }
            guard !names.contains(where: { $0.caseInsensitiveCompare(name) == .orderedSame }) else { throw Problem("There is already a sheet called \"\(name)\".") }
        }
        if a.plain.count == 2, a.plain[0] == "add" {
            try check(a.plain[1])
            try Excel.call("addsheet", book, a.plain[1])
        } else if a.plain.count == 3, a.plain[0] == "rename" {
            let old = try Sheet.find(a.plain[1], in: book)
            try check(a.plain[2])
            try Excel.call("renamesheet", book, old.name, a.plain[2])
        } else { throw Problem("Usage: xl sheet add NAME   or: xl sheet rename OLD NEW") }
        guard try Sheet.all(book).names.contains(a.plain.last!) else { throw Problem("Excel didn't make that change.") }
        print("\(a.plain[0] == "add" ? "Added" : "Renamed to") \(a.plain.last!) in \(book).")

    case "select":
        let a = try Arguments(rest)
        guard a.plain.count == 1 else { throw Problem("Usage: xl select REF") }
        let target = try Target(a.plain[0], a), block = target.block ?? Block("A1")!
        try Excel.call("selectcells", target.sheet.book, target.sheet.name, block.address)
        print("Selected \(target.sheet.label(block)).")

    case "open":
        guard rest.count == 1 else { throw Problem("Usage: xl open FILE") }
        let file = URL(fileURLWithPath: (rest[0] as NSString).expandingTildeInPath)
        guard FileManager.default.fileExists(atPath: file.path) else { throw Problem("There is no file at \(file.path).") }
        // Opening it this way lets Excel, which is sandboxed, use the file without asking.
        let open = Process()
        open.executableURL = URL(fileURLWithPath: "/usr/bin/open")
        open.arguments = ["-b", "com.microsoft.Excel", file.path]
        try open.run()
        open.waitUntilExit()
        guard open.terminationStatus == 0 else { throw Problem("Excel couldn't be opened.") }
        for _ in 0..<60 {
            Thread.sleep(forTimeInterval: 0.5)
            if Excel.isRunning, let name = try? Sheet.book(file.lastPathComponent) { return print("Opened \(name).") }
        }
        throw Problem("Excel hasn't opened \(file.lastPathComponent) yet. It may be showing a dialog.")

    case "new": print("Made \(try Excel.call("newbook").stringValue ?? "a workbook"). It isn't saved yet.")

    case "save": throw Problem("Excel refuses to save when a script asks. Press Command-S in Excel.")

    case "arrange": // used by the app: left, top, right, bottom
        let edges = rest.compactMap(Int.init)
        guard edges.count == 4 else { throw Problem("Usage: xl arrange LEFT TOP RIGHT BOTTOM") }
        try Excel.call("setbounds", edges[0], edges[1], edges[2], edges[3])

    default: throw Problem("There is no \"\(command)\" command. Run \"xl help\".")
    }
}

let words = Array(CommandLine.arguments.dropFirst())
do { try run(words.first ?? "help", Array(words.dropFirst())) } catch {
    note("xl: \((error as? Problem)?.description ?? error.localizedDescription)")
    exit(1)
}
