// Talks to the running Excel through AppleScript. Text and numbers are passed as data, never pasted into the script.
import AppKit
import Carbon

enum Excel {
    // Excel quietly uses the active sheet or workbook when a name doesn't exist, so callers check names first.
    private static let source = """
    on books()
        with timeout of 15 seconds
            tell application id "com.microsoft.Excel"
                if (count of workbooks) is 0 then return {}
                return {name of active workbook, name of every workbook}
            end tell
        end timeout
    end books
    on sheets(b)
        with timeout of 15 seconds
            tell application id "com.microsoft.Excel" to return {name of active sheet of workbook b, name of every worksheet of workbook b}
        end timeout
    end sheets
    on bookinfo(b)
        with timeout of 15 seconds
            tell application id "com.microsoft.Excel" to return {full name of workbook b, saved of workbook b}
        end timeout
    end bookinfo
    on usedrange(b, s)
        with timeout of 15 seconds
            tell application id "com.microsoft.Excel" to return get address of used range of worksheet s of workbook b
        end timeout
    end usedrange
    on selected()
        with timeout of 15 seconds
            tell application id "com.microsoft.Excel" to return get address of selection
        end timeout
    end selected
    on evaluated(f)
        with timeout of 60 seconds
            tell application id "com.microsoft.Excel" to return evaluate name f
        end timeout
    end evaluated
    -- Never for several cells that include an error: that can crash Excel. Use Sheet.values.
    on getvalues(b, s, r)
        with timeout of 60 seconds
            tell application id "com.microsoft.Excel" to return value of range r of worksheet s of workbook b
        end timeout
    end getvalues
    on getformulas(b, s, r)
        with timeout of 60 seconds
            tell application id "com.microsoft.Excel" to return formula of range r of worksheet s of workbook b
        end timeout
    end getformulas
    on gettext(b, s, r)
        with timeout of 60 seconds
            tell application id "com.microsoft.Excel" to return string value of range r of worksheet s of workbook b
        end timeout
    end gettext
    on setvalues(b, s, r, v)
        with timeout of 60 seconds
            tell application id "com.microsoft.Excel" to set value of range r of worksheet s of workbook b to v
        end timeout
    end setvalues
    on clearcells(b, s, r)
        with timeout of 60 seconds
            tell application id "com.microsoft.Excel" to clear contents range r of worksheet s of workbook b
        end timeout
    end clearcells
    on getlook(b, s, r)
        with timeout of 15 seconds
            tell application id "com.microsoft.Excel" to return number format of range r of worksheet s of workbook b
        end timeout
    end getlook
    on isarray(b, s, r)
        with timeout of 15 seconds
            tell application id "com.microsoft.Excel" to return has array of range r of worksheet s of workbook b
        end timeout
    end isarray
    on isprotected(b, s)
        with timeout of 15 seconds
            tell application id "com.microsoft.Excel" to return protect contents of worksheet s of workbook b
        end timeout
    end isprotected
    on setlook(b, s, r, k, v)
        with timeout of 30 seconds
            tell application id "com.microsoft.Excel"
                set c to range r of worksheet s of workbook b
                if k is "number" then
                    set number format of c to v
                else if k is "bold" then
                    set bold of font object of c to v
                else if k is "italic" then
                    set italic of font object of c to v
                else if k is "size" then
                    set font size of font object of c to v
                else if k is "color" then
                    set color of font object of c to v
                else if k is "fill" then
                    set color of interior object of c to v
                else if k is "nofill" then
                    set pattern of interior object of c to pattern none
                else if k is "wrap" then
                    set wrap text of c to v
                else if k is "width" then
                    set column width of c to v
                else if k is "autofit" then
                    autofit (entire column of c)
                else if k is "left" then
                    set horizontal alignment of c to horizontal align left
                else if k is "center" then
                    set horizontal alignment of c to horizontal align center
                else if k is "right" then
                    set horizontal alignment of c to horizontal align right
                end if
            end tell
        end timeout
    end setlook
    on addchart(b, s, r, k, t, spot)
        with timeout of 30 seconds
            tell application id "com.microsoft.Excel"
                set w to worksheet s of workbook b
                set p to range spot of w
                set o to make new chart object at w with properties {left position:left position of p, top:top of p, width:480, height:288}
                set c to chart of o
                set source data c source (range r of w)
                if k is "line" then
                    set chart type of c to line chart
                else if k is "column" then
                    set chart type of c to column clustered
                else if k is "bar" then
                    set chart type of c to bar clustered
                else if k is "pie" then
                    set chart type of c to pie chart
                else if k is "area" then
                    set chart type of c to area chart
                else if k is "scatter" then
                    set chart type of c to xyscatter
                end if
                if t is not "" then
                    set has title of c to true
                    set caption of chart title of c to t
                end if
                return name of o
            end tell
        end timeout
    end addchart
    on addsheet(b, n)
        with timeout of 15 seconds
            tell application id "com.microsoft.Excel" to make new worksheet at end of workbook b with properties {name:n}
        end timeout
    end addsheet
    on renamesheet(b, s, n)
        with timeout of 15 seconds
            tell application id "com.microsoft.Excel" to set name of worksheet s of workbook b to n
        end timeout
    end renamesheet
    on selectcells(b, s, r)
        with timeout of 15 seconds
            tell application id "com.microsoft.Excel"
                activate object workbook b
                activate object worksheet s of workbook b
                select range r of worksheet s of workbook b
            end tell
        end timeout
    end selectcells
    on newbook()
        with timeout of 30 seconds
            tell application id "com.microsoft.Excel" to return name of (make new workbook)
        end timeout
    end newbook
    on setbounds(l, t, r, m)
        with timeout of 5 seconds
            tell application id "com.microsoft.Excel" to set bounds of window 1 to {l, t, r, m}
        end timeout
    end setbounds
    """

    private static let script: NSAppleScript = NSAppleScript(source: source)!

    static var isRunning: Bool { !NSRunningApplication.runningApplications(withBundleIdentifier: "com.microsoft.Excel").isEmpty }

    @discardableResult static func call(_ handler: String, _ arguments: Any...) throws -> NSAppleEventDescriptor {
        guard isRunning else { throw Problem("Excel isn't open. Open a workbook first, or run: xl open FILE") }
        let event = NSAppleEventDescriptor(eventClass: AEEventClass(kASAppleScriptSuite), eventID: AEEventID(kASSubroutineEvent), targetDescriptor: nil,
                                           returnID: AEReturnID(kAutoGenerateReturnID), transactionID: AETransactionID(kAnyTransactionID))
        event.setParam(NSAppleEventDescriptor(string: handler.lowercased()), forKeyword: AEKeyword(keyASSubroutineName))
        event.setParam(descriptor(arguments), forKeyword: AEKeyword(keyDirectObject))
        var error: NSDictionary?
        let result = script.executeAppleEvent(event, error: &error)
        guard let error else { return result }
        let number = error[NSAppleScript.errorNumber] as? Int ?? 0, message = error[NSAppleScript.errorMessage] as? String ?? "Unknown error."
        switch number {
        case -1712: throw Problem("Excel isn't answering. Finish typing in the cell (press Return) or close Excel's open dialog, then try again.")
        case -1743: throw Problem("macOS is blocking access to Excel. Allow it in System Settings > Privacy & Security > Automation, then try again.")
        case -600, -609: throw Problem("Excel closed or stopped responding.")
        default: throw Problem("Excel said: \(message) (\(number))")
        }
    }

    private static func descriptor(_ value: Any) -> NSAppleEventDescriptor {
        switch value {
        case let list as [Any]:
            let result = NSAppleEventDescriptor.list()
            for (index, item) in list.enumerated() { result.insert(descriptor(item), at: index + 1) }
            return result
        case let flag as Bool: return NSAppleEventDescriptor(boolean: flag)
        case let number as Int: return NSAppleEventDescriptor(int32: Int32(number))
        case let number as Double: return NSAppleEventDescriptor(double: number)
        default: return NSAppleEventDescriptor(string: "\(value)")
        }
    }
}

extension NSAppleEventDescriptor {
    var items: [NSAppleEventDescriptor] { numberOfItems == 0 ? [] : (1...numberOfItems).compactMap { atIndex($0) } }
    var strings: [String] { items.map { $0.stringValue ?? "" } }
    /// Excel gives a single cell by itself, and anything bigger as a list of rows.
    var table: [[NSAppleEventDescriptor]] { descriptorType == typeAEList ? items.map(\.items) : [[self]] }
    var value: Value {
        switch descriptorType {
        case typeTrue: return .bool(true)
        case typeFalse: return .bool(false)
        case typeBoolean: return .bool(booleanValue)
        case typeIEEE64BitFloatingPoint, typeSInt32, typeSInt16, typeSInt64, typeIEEE32BitFloatingPoint: return .number(doubleValue)
        case typeLongDateTime: return dateValue.map { .date($0) } ?? .empty
        case typeType, typeNull: return .empty // "missing value"
        default: let text = stringValue ?? ""; return text.isEmpty ? .empty : .text(text)
        }
    }
}
