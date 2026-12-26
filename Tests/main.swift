// Quick tests that don't need Excel.
import AppKit

var failures = 0
func check(_ name: String, _ passed: Bool) { if !passed { failures += 1 }; print(passed ? "ok    \(name)" : "FAIL  \(name)") }
func fails(_ body: () throws -> Any) -> Bool { (try? body()) == nil }

check("letters", [1, 26, 27, 702, 703, 16384].map(Block.letters) == ["A", "Z", "AA", "ZZ", "AAA", "XFD"])
check("one cell", Block("$b$2") == Block(top: 2, left: 2, rows: 1, columns: 1))
check("backwards range", Block("D9:B2")?.address == "B2:D9")
check("whole columns and rows", Block("C:A")?.address == "A:C" && Block("5:3")?.address == "3:5")
check("not ranges", ["", "A", "5", "A0", "XFE1", "A1048577", "A1:B", "A1:B2:C3", "1A", "A-1", "é1"].allSatisfy { Block($0) == nil })
check("cut to the used part", Block("A:C")!.within(Block("B2:F9")!).address == "A1:C9")
check("sheet names", (try? Reference("'It''s new'!B2"))?.sheet == "It's new" && (try? Reference("Data!"))?.block == nil && (try? Reference("B2"))?.sheet == nil)
check("bad references", fails { try Reference("Data!nope") } && fails { try Reference("!A1") })
check("quoting names", Reference.quoted("Data") == "Data" && Reference.quoted("It's") == "'It''s'" && Reference.quoted("Q1") == "'Q1'" && Reference.quoted("2024") == "'2024'")
let odd = [["a\tb", "say \"hi\""], ["two\nlines", ""]]
check("table there and back", (try? Table.parse(Table.write(odd, separator: "\t"), separator: "\t")) == odd && (try? Table.parse(Table.write(odd, separator: ","), separator: ",")) == odd)
check("Windows line ends", (try? Table.parse("1,2\r\n3,4\r\n", separator: ",")) == [["1", "2"], ["3", "4"]])
check("missing quote", fails { try Table.parse("\"a,b", separator: ",") })
check("JSON", (try? Table.parseJSON(Data("[[1, \"a\", true], [2.5, null, false]]".utf8))) == [["1", "a", "TRUE"], ["2.5", "", "FALSE"]])
check("JSON row", (try? Table.parseJSON(Data("[1, \"a\"]".utf8))) == [["1", "a"]] && fails { try Table.parseJSON(Data("{}".utf8)) })
check("squared", Table.squared([["a"], ["b", "c"]]) == [["a", ""], ["b", "c"]])
check("numbers", Value.number(3).text == "3" && Value.number(0.1).text == "0.1" && Value.number(1e20).text == "1e+20")
check("undo keeps text as text", retyped(formula: "007", value: .text("007")) == "'007" && retyped(formula: "7", value: .number(7)) == "7" && retyped(formula: "=A1", value: .text("x")) == "=A1" && retyped(formula: "=A1", value: .text("=A1")) == "'=A1")
check("undo keeps errors as errors", retyped(formula: "#N/A", value: .error("#N/A")) == "#N/A")
let halves = Block("A1:D3")!.halves, tall = Block("A1:A3")!.halves
check("halves", halves.0.address == "A1:B3" && halves.1.address == "C1:D3" && tall.0.address == "A1" && tall.1.address == "A2:A3")
check("noticing refused formulas", kept(typed: "=sum(a1:a2)", now: "=SUM(A1:A2)") && !kept(typed: "=1+", now: "") && !kept(typed: "=1+", now: "=2") && !kept(typed: "x", now: "") && kept(typed: "12%", now: "0.12"))
check("cd command", changeFolderCommand("/a b/it's") == " cd '/a b/it'\\''s'" && changeFolderCommand("/a\nb") == nil)
let screen = CGRect(x: 0, y: 0, width: 1600, height: 1000)
let roomy = sideBySide(excel: CGRect(x: 100, y: 100, width: 800, height: 700), width: 500, screen: screen)
check("room beside Excel", roomy.excel == CGRect(x: 100, y: 100, width: 800, height: 700) && roomy.terminal == CGRect(x: 900, y: 100, width: 500, height: 700))
let moved = sideBySide(excel: CGRect(x: 600, y: 0, width: 900, height: 1000), width: 500, screen: screen)
check("Excel moves over", moved.excel == CGRect(x: 200, y: 0, width: 900, height: 1000) && moved.terminal.maxX == 1600)
let full = sideBySide(excel: screen, width: 500, screen: screen)
check("Excel gets narrower", full.excel == CGRect(x: 0, y: 0, width: 1100, height: 1000) && full.terminal == CGRect(x: 1100, y: 0, width: 500, height: 1000))
exit(failures == 0 ? 0 : 1)
