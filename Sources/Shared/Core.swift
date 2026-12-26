// Cell references and tables of text. Nothing here talks to Excel, so Tests/main.swift can check it.
import AppKit

struct Problem: Error, CustomStringConvertible {
    let description: String
    init(_ text: String) { description = text }
}

/// A block of cells, counted from 1. Whole columns and rows leave the other side open (nil).
struct Block: Equatable {
    var top: Int?, left: Int?, bottom: Int?, right: Int?
    static let maxRow = 1_048_576, maxColumn = 16_384

    static func letters(_ column: Int) -> String {
        var n = column, text = ""
        while n > 0 { text = String(UnicodeScalar(UInt8(65 + (n - 1) % 26))) + text; n = (n - 1) / 26 }
        return text
    }
    static func cell(_ row: Int, _ column: Int) -> String { letters(column) + String(row) }

    /// Reads "B2", "$B$2:D9", "A:C" or "3:5".
    init?(_ text: String) {
        func corner(_ part: Substring) -> (row: Int?, column: Int?)? {
            let part = part.uppercased().replacingOccurrences(of: "$", with: "")
            let letters = part.prefix { ("A"..."Z").contains($0) }, digits = part.dropFirst(letters.count)
            guard !part.isEmpty, letters.count <= 3, digits.count <= 7, digits.allSatisfy({ ("0"..."9").contains($0) }) else { return nil }
            let column = letters.isEmpty ? nil : letters.unicodeScalars.reduce(0) { $0 * 26 + Int($1.value) - 64 }
            let row = digits.isEmpty ? nil : Int(digits)
            if let column, column > Self.maxColumn { return nil }
            if let row, !(1...Self.maxRow).contains(row) { return nil }
            return (row, column)
        }
        let parts = text.split(separator: ":", omittingEmptySubsequences: false)
        guard (1...2).contains(parts.count), let a = corner(parts[0]), let b = corner(parts[parts.count - 1]),
              (a.row == nil) == (b.row == nil), (a.column == nil) == (b.column == nil),
              parts.count == 2 || (a.row != nil && a.column != nil) else { return nil }
        if let x = a.row, let y = b.row { top = min(x, y); bottom = max(x, y) }
        if let x = a.column, let y = b.column { left = min(x, y); right = max(x, y) }
    }
    init(top: Int, left: Int, rows: Int, columns: Int) {
        self.top = top; self.left = left; bottom = top + rows - 1; right = left + columns - 1
    }

    /// Whole columns and rows, cut down to the part of the sheet in use.
    func within(_ used: Block) -> Block {
        Block(top: top ?? 1, left: left ?? 1, rows: (bottom ?? max(used.bottom ?? 1, 1)) - (top ?? 1) + 1, columns: (right ?? max(used.right ?? 1, 1)) - (left ?? 1) + 1)
    }
    var rows: Int { (bottom ?? Self.maxRow) - (top ?? 1) + 1 }
    var columns: Int { (right ?? Self.maxColumn) - (left ?? 1) + 1 }
    var count: Int { rows * columns }
    var isOpen: Bool { top == nil || left == nil }
    /// Two halves, across the longer side.
    var halves: (Block, Block) {
        var a = self, b = self
        if columns > rows { a.right = left! + columns / 2 - 1; b.left = left! + columns / 2 } else { a.bottom = top! + rows / 2 - 1; b.top = top! + rows / 2 }
        return (a, b)
    }
    var address: String {
        guard let top, let bottom else { return "\(Self.letters(left!)):\(Self.letters(right!))" }
        guard let left, let right else { return "\(top):\(bottom)" }
        let first = Self.cell(top, left)
        return top == bottom && left == right ? first : first + ":" + Self.cell(bottom, right)
    }
}

/// "Sheet!A1:B2", "'My sheet'!A1", "A1:B2" or "Sheet!".
struct Reference: Equatable {
    var sheet: String?, block: Block?

    init(_ text: String) throws {
        var cells = text
        if let mark = text.lastIndex(of: "!") {
            var name = String(text[..<mark])
            if name.count >= 2, name.hasPrefix("'"), name.hasSuffix("'") { name = String(name.dropFirst().dropLast()).replacingOccurrences(of: "''", with: "'") }
            guard !name.isEmpty else { throw Problem("There is no sheet name before the ! in \"\(text)\".") }
            sheet = name
            cells = String(text[text.index(after: mark)...])
            if cells.isEmpty { return }
        }
        guard let block = Block(cells) else { throw Problem("\"\(cells)\" isn't a cell or range. Use forms like B2, B2:D9, A:C or 'My sheet'!B2.") }
        self.block = block
    }

    static func quoted(_ sheet: String) -> String {
        let plain = sheet.first?.isLetter == true && sheet.allSatisfy { $0.isLetter || $0.isNumber || $0 == "_" } && Block(sheet) == nil
        return plain ? sheet : "'" + sheet.replacingOccurrences(of: "'", with: "''") + "'"
    }
}

enum Table {
    /// Reads comma or tab separated text, with "quoted" cells.
    static func parse(_ text: String, separator: Character) throws -> [[String]] {
        var rows: [[String]] = [], row: [String] = [], cell = "", quoted = false, wasQuoted = false
        let all = Array(text.replacingOccurrences(of: "\r\n", with: "\n").replacingOccurrences(of: "\r", with: "\n"))
        var i = 0
        func endCell() { row.append(cell); cell = ""; wasQuoted = false }
        while i < all.count {
            let c = all[i]
            if quoted {
                if c == "\"" { if i + 1 < all.count, all[i + 1] == "\"" { cell.append(c); i += 1 } else { quoted = false } } else { cell.append(c) }
            } else if c == "\"", cell.isEmpty, !wasQuoted { quoted = true; wasQuoted = true }
            else if c == separator { endCell() }
            else if c == "\n" { endCell(); rows.append(row); row = [] }
            else { cell.append(c) }
            i += 1
        }
        guard !quoted else { throw Problem("A quoted cell never ends: a \" is missing.") }
        if !cell.isEmpty || !row.isEmpty || wasQuoted { endCell(); rows.append(row) }
        return rows
    }

    static func write(_ rows: [[String]], separator: Character) -> String {
        rows.map { $0.map { cell in
            cell.contains { $0 == separator || $0 == "\"" || $0.isNewline } ? "\"" + cell.replacingOccurrences(of: "\"", with: "\"\"") + "\"" : cell
        }.joined(separator: String(separator)) }.joined(separator: "\n")
    }

    /// Reads [[1, "a"], [true, null]], or one row as [1, "a"].
    static func parseJSON(_ data: Data) throws -> [[String]] {
        guard let list = try? JSONSerialization.jsonObject(with: data) as? [Any] else { throw Problem("That isn't a JSON list of rows, like [[1, \"a\"], [2, \"b\"]].") }
        func cell(_ value: Any) throws -> String {
            switch value {
            case is NSNull: return ""
            case let text as String: return text
            case let number as NSNumber: return CFGetTypeID(number) == CFBooleanGetTypeID() ? (number.boolValue ? "TRUE" : "FALSE") : number.stringValue
            default: throw Problem("A JSON cell must be text, a number, true, false or null.")
            }
        }
        let rows = list.first is [Any] ? list : [list]
        return try rows.map { row in
            guard let row = row as? [Any] else { throw Problem("Every JSON row must be a list.") }
            return try row.map(cell)
        }
    }

    /// Makes every row as long as the longest one.
    static func squared(_ rows: [[String]]) -> [[String]] {
        let width = rows.map(\.count).max() ?? 0
        return rows.map { $0 + Array(repeating: "", count: width - $0.count) }
    }
}

/// A cell's value as Excel reports it.
enum Value: Equatable {
    case empty, number(Double), bool(Bool), text(String), date(Date), error(String)

    static let calendar: Calendar = { var calendar = Calendar(identifier: .gregorian); calendar.timeZone = .current; return calendar }()

    var text: String {
        switch self {
        case .empty: return ""
        case .number(let n): return n == n.rounded() && abs(n) < 1e15 ? String(Int64(n)) : "\(n)"
        case .bool(let b): return b ? "TRUE" : "FALSE"
        case .text(let t), .error(let t): return t
        case .date(let d):
            let p = Self.calendar.dateComponents([.year, .month, .day, .hour, .minute, .second], from: d)
            let day = String(format: "%04d-%02d-%02d", p.year!, p.month!, p.day!)
            return p.hour == 0 && p.minute == 0 && p.second == 0 ? day : day + String(format: " %02d:%02d:%02d", p.hour!, p.minute!, p.second!)
        }
    }
    var json: Any {
        switch self {
        case .empty: return NSNull()
        case .number(let n): return n == n.rounded() && abs(n) < 1e15 ? Int64(n) as Any : n as Any
        case .bool(let b): return b
        case .text, .date, .error: return text
        }
    }
}

/// What to type into a cell to get its present contents back. Excel gives text like "007" without its hidden apostrophe.
func retyped(formula: String, value: Value) -> String {
    if case .text(let text) = value, !text.isEmpty, text == formula { return "'" + formula }
    return formula
}

/// Whether Excel kept a formula. It may change the spaces, capitals and @ signs.
func kept(typed: String, now: String) -> Bool {
    if typed.isEmpty { return now.isEmpty }
    guard typed.hasPrefix("="), typed.count > 1 else { return !now.isEmpty || typed == "'" }
    func plain(_ text: String) -> String { text.uppercased().filter { !$0.isWhitespace && $0 != "@" } }
    return plain(typed) == plain(now)
}

/// A cd command that is safe for any folder name. nil if the name has characters a terminal would act on.
func changeFolderCommand(_ path: String) -> String? {
    guard !path.unicodeScalars.contains(where: { $0.value < 32 || $0.value == 127 }) else { return nil }
    return " cd '" + path.replacingOccurrences(of: "'", with: "'\\''") + "'"
}

/// Where to put the terminal and, if it needs to give way, Excel. Both use the screen's normal bottom-left coordinates.
func sideBySide(excel: CGRect, width: CGFloat, screen: CGRect) -> (excel: CGRect, terminal: CGRect) {
    var excel = excel.intersection(screen).isNull ? screen : excel.intersection(screen)
    let width = min(width, screen.width / 2)
    if excel.maxX + width > screen.maxX {
        excel.origin.x = max(screen.minX, screen.maxX - width - excel.width)
        excel.size.width = min(excel.width, screen.maxX - width - excel.minX)
    }
    return (excel, CGRect(x: excel.maxX, y: excel.minY, width: width, height: excel.height))
}
