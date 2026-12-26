// A terminal that sits beside Excel's window and moves with it.
import AppKit

final class App: NSObject, NSApplicationDelegate, NSWindowDelegate, NSToolbarDelegate, NSMenuItemValidation {
    private static let excelID = "com.microsoft.Excel"
    private var window: NSWindow!
    private let terminal = TerminalPane()
    private let tools = Bundle.main.bundleURL.appendingPathComponent("Contents/Helpers")
    private var timer: Timer?
    private var lastExcel: CGRect?      // where Excel's window was when last seen
    private var moving = false          // true while this app moves its own window

    private var attached: Bool {
        get { UserDefaults.standard.object(forKey: "attached") as? Bool ?? true }
        set { UserDefaults.standard.set(newValue, forKey: "attached"); window.toolbar?.validateVisibleItems(); showAttached() }
    }
    private var excel: NSRunningApplication? { NSRunningApplication.runningApplications(withBundleIdentifier: Self.excelID).first }

    // MARK: Starting up

    func applicationWillFinishLaunching(_ notification: Notification) {
        NSWindow.allowsAutomaticWindowTabbing = false
        buildMenus()
        window = NSWindow(contentRect: NSRect(x: 0, y: 0, width: 520, height: 800), styleMask: [.titled, .closable, .miniaturizable, .resizable], backing: .buffered, defer: false)
        window.title = "localXL"
        window.isReleasedWhenClosed = false
        window.minSize = NSSize(width: 320, height: 240)
        window.contentView = terminal
        let toolbar = NSToolbar(identifier: "main")
        toolbar.delegate = self
        toolbar.displayMode = .iconOnly
        window.toolbar = toolbar
        window.toolbarStyle = .unifiedCompact
        window.setContentSize(NSSize(width: 520, height: 800))
        window.center()
        window.setFrameAutosaveName("main")
        window.delegate = self
        terminal.tools = tools.path
        terminal.onEmpty = { [weak self] in self?.window.close() }
        showAttached()
    }

    func applicationDidFinishLaunching(_ notification: Notification) {
        window.makeKeyAndOrderFront(nil)
        NSApp.activate(ignoringOtherApps: true)
        NSWorkspace.shared.notificationCenter.addObserver(self, selector: #selector(appActivated(_:)), name: NSWorkspace.didActivateApplicationNotification, object: nil)
        if excel == nil, let app = NSWorkspace.shared.urlForApplication(withBundleIdentifier: Self.excelID) {
            let quietly = NSWorkspace.OpenConfiguration()
            quietly.activates = false
            NSWorkspace.shared.openApplication(at: app, configuration: quietly)
        }
        let timer = Timer(timeInterval: 0.2, repeats: true) { [weak self] _ in self?.follow() }
        RunLoop.main.add(timer, forMode: .common)
        self.timer = timer
        // Start in the workbook's folder when there is one.
        workbookFolder { [weak self] folder in self?.terminal.start(in: folder) }
    }

    func applicationShouldTerminateAfterLastWindowClosed(_ sender: NSApplication) -> Bool { true }
    func applicationSupportsSecureRestorableState(_ app: NSApplication) -> Bool { true }
    func applicationWillTerminate(_ notification: Notification) { terminal.stop() }
    func applicationShouldTerminate(_ sender: NSApplication) -> NSApplication.TerminateReply {
        guard terminal.isBusy else { return .terminateNow }
        return confirmStop() ? .terminateNow : .terminateCancel
    }
    func windowShouldClose(_ sender: NSWindow) -> Bool { NSApp.terminate(nil); return false }

    private func confirmStop() -> Bool {
        let alert = NSAlert()
        alert.messageText = "A program is still running in the terminal."
        alert.informativeText = "Quitting localXL will stop it. Excel stays open."
        alert.addButton(withTitle: "Cancel")
        alert.addButton(withTitle: "Quit").hasDestructiveAction = true
        return alert.runModal() == .alertSecondButtonReturn
    }

    // MARK: Staying beside Excel

    /// Excel's front window, in normal screen coordinates. This needs no special permission.
    private func excelFrame() -> CGRect? {
        guard let excel, !excel.isHidden, let top = NSScreen.screens.first?.frame.maxY,
              let list = CGWindowListCopyWindowInfo([.optionOnScreenOnly, .excludeDesktopElements], kCGNullWindowID) as? [[String: Any]] else { return nil }
        for info in list where info[kCGWindowOwnerPID as String] as? Int32 == excel.processIdentifier && info[kCGWindowLayer as String] as? Int == 0 {
            guard let bounds = info[kCGWindowBounds as String] as? NSDictionary, let frame = CGRect(dictionaryRepresentation: bounds), frame.width > 400, frame.height > 300 else { continue }
            return CGRect(x: frame.minX, y: top - frame.maxY, width: frame.width, height: frame.height)
        }
        return nil
    }
    private func screen(of frame: CGRect) -> NSScreen? {
        func overlap(_ screen: NSScreen) -> CGFloat { let part = screen.frame.intersection(frame); return part.isNull ? 0 : part.width * part.height }
        return NSScreen.screens.max { overlap($0) < overlap($1) }
    }

    private func follow() {
        guard attached, window.isVisible, !window.isMiniaturized, !window.inLiveResize, let frame = excelFrame() else { return }
        guard let screen = screen(of: frame), frame.height < screen.frame.height else { return } // full screen
        let isFirst = lastExcel == nil
        guard frame != lastExcel else { return }
        lastExcel = frame
        if isFirst { return dock(frame, screen) }
        place(CGRect(x: min(frame.maxX, screen.visibleFrame.maxX - window.frame.width), y: frame.minY, width: window.frame.width, height: frame.height))
    }

    /// Puts the two side by side, making Excel narrower if there isn't enough room.
    private func dock(_ frame: CGRect, _ screen: NSScreen) {
        let goal = sideBySide(excel: frame, width: window.frame.width, screen: screen.visibleFrame)
        place(goal.terminal)
        guard goal.excel != frame, let top = NSScreen.screens.first?.frame.maxY else { return }
        let edges = [goal.excel.minX, top - goal.excel.maxY, goal.excel.maxX, top - goal.excel.minY].map { String(Int($0.rounded())) }
        xl(["arrange"] + edges) { [weak self] _, problem in if let problem { self?.show(problem) } }
    }
    private func place(_ frame: CGRect) {
        moving = true
        window.setFrame(frame, display: true)
        moving = false
    }

    /// Dragging the terminal away lets go of Excel.
    func windowWillMove(_ notification: Notification) { if !moving, attached { attached = false } }

    /// When the user goes to Excel, the terminal comes along, without taking the keyboard.
    @objc private func appActivated(_ notification: Notification) {
        guard attached, window.isVisible, !window.isMiniaturized,
              (notification.userInfo?[NSWorkspace.applicationUserInfoKey] as? NSRunningApplication)?.bundleIdentifier == Self.excelID else { return }
        window.orderFrontRegardless()
    }

    @objc private func toggleAttached(_ sender: Any?) {
        attached.toggle()
        lastExcel = nil // dock again from the start
        follow()
    }
    private func showAttached() {
        guard let item = window.toolbar?.items.first(where: { $0.itemIdentifier == Self.attachItem }) else { return }
        item.image = NSImage(systemSymbolName: attached ? "pin.fill" : "pin", accessibilityDescription: "Stay Beside Excel")
        item.toolTip = attached ? "Staying beside Excel. Click to let go." : "Stay beside Excel"
    }

    // MARK: Talking to Excel

    /// Runs the xl command in the background, so a busy Excel can't freeze this window.
    private func xl(_ arguments: [String], _ done: @escaping (String, String?) -> Void) {
        let process = Process(), out = Pipe(), errors = Pipe()
        process.executableURL = tools.appendingPathComponent("xl")
        process.arguments = arguments
        process.standardInput = FileHandle.nullDevice
        process.standardOutput = out
        process.standardError = errors
        do { try process.run() } catch { return done("", error.localizedDescription) }
        DispatchQueue.global().async {
            let text = String(decoding: out.fileHandleForReading.readDataToEndOfFile(), as: UTF8.self)
            let problem = String(decoding: errors.fileHandleForReading.readDataToEndOfFile(), as: UTF8.self)
            process.waitUntilExit()
            DispatchQueue.main.async { done(text, process.terminationStatus == 0 ? nil : problem.replacingOccurrences(of: "xl: ", with: "")) }
        }
    }
    private func status(_ done: @escaping ([String: Any]?, String?) -> Void) {
        xl(["status", "--json"]) { text, problem in done((try? JSONSerialization.jsonObject(with: Data(text.utf8))) as? [String: Any], problem) }
    }
    private func workbookFolder(_ done: @escaping (URL) -> Void) {
        let home = FileManager.default.homeDirectoryForCurrentUser
        guard excel != nil else { return done(home) }
        status { info, _ in
            let path = info?["path"] as? String ?? "", folder = URL(fileURLWithPath: path).deletingLastPathComponent()
            var isFolder: ObjCBool = false
            done(path.hasPrefix("/") && FileManager.default.fileExists(atPath: folder.path, isDirectory: &isFolder) && isFolder.boolValue ? folder : home)
        }
    }
    private func show(_ problem: String) {
        let alert = NSAlert()
        alert.messageText = "localXL couldn't do that."
        alert.informativeText = problem.trimmingCharacters(in: .whitespacesAndNewlines)
        alert.beginSheetModal(for: window)
    }

    /// Starts Claude with the xl instructions. Commands that only look at the workbook don't need a yes each time.
    @objc private func startClaude(_ sender: Any?) {
        let looking = ["status", "sheets", "read", "find", "errors", "guide", "help"].map { "'Bash(xl \($0):*)'" }.joined(separator: " ")
        let command = " claude --append-system-prompt \"$(xl guide)\" --allowedTools \(looking)"
        workbookFolder { [weak self] folder in self?.terminal.run(command, in: folder) }
    }

    @objc private func insertSelection(_ sender: Any?) {
        status { [weak self] info, problem in
            guard let self else { return }
            if let problem { return self.show(problem) }
            guard let cells = info?["selection"] as? String, !cells.isEmpty, let book = info?["workbook"] as? String else { return self.show("Select one block of cells in Excel first.") }
            // Names could hold characters a terminal acts on.
            let text = "\(cells) in \(book) ".unicodeScalars.filter { $0.value >= 32 && $0.value != 127 }
            self.terminal.type(String(String.UnicodeScalarView(text)))
        }
    }

    @objc private func splitTerminal(_ sender: Any?) { terminal.splitShell() }
    @objc private func closeTerminal(_ sender: Any?) { terminal.closeShell() }
    @objc private func nextTerminal(_ sender: Any?) { terminal.focusNext(1) }
    @objc private func previousTerminal(_ sender: Any?) { terminal.focusNext(-1) }

    // MARK: Toolbar and menus

    private static let claudeItem = NSToolbarItem.Identifier("claude"), cellsItem = NSToolbarItem.Identifier("cells"), attachItem = NSToolbarItem.Identifier("attach")

    func toolbarDefaultItemIdentifiers(_ toolbar: NSToolbar) -> [NSToolbarItem.Identifier] { [.flexibleSpace, Self.claudeItem, Self.cellsItem, Self.attachItem] }
    func toolbarAllowedItemIdentifiers(_ toolbar: NSToolbar) -> [NSToolbarItem.Identifier] { toolbarDefaultItemIdentifiers(toolbar) }
    func toolbar(_ toolbar: NSToolbar, itemForItemIdentifier id: NSToolbarItem.Identifier, willBeInsertedIntoToolbar flag: Bool) -> NSToolbarItem? {
        let item = NSToolbarItem(itemIdentifier: id)
        func set(_ symbol: String, _ label: String, _ tip: String, _ action: Selector) {
            item.image = NSImage(systemSymbolName: symbol, accessibilityDescription: label)
            item.label = label
            item.toolTip = tip
            item.isBordered = true
            item.target = self
            item.action = action
        }
        switch id {
        case Self.claudeItem: set("sparkles", "Start Claude", "Start Claude for this workbook (⌘L)", #selector(startClaude(_:)))
        case Self.cellsItem: set("tablecells", "Insert Selected Cells", "Type the address of the cells selected in Excel (⌘E)", #selector(insertSelection(_:)))
        case Self.attachItem: set(attached ? "pin.fill" : "pin", "Stay Beside Excel", "Stay beside Excel", #selector(toggleAttached(_:)))
        default: return nil
        }
        return item
    }

    func validateMenuItem(_ item: NSMenuItem) -> Bool {
        if item.action == #selector(toggleAttached(_:)) { item.state = attached ? .on : .off }
        if item.action == #selector(nextTerminal(_:)) || item.action == #selector(previousTerminal(_:)) { return terminal.hasSeveral }
        return true
    }

    private func buildMenus() {
        let main = NSMenu()
        func menu(_ title: String, _ items: [NSMenuItem]) {
            let menu = NSMenu(title: title), holder = NSMenuItem()
            items.forEach(menu.addItem)
            holder.submenu = menu
            main.addItem(holder)
        }
        func item(_ title: String, _ action: Selector, _ key: String = "", _ modifiers: NSEvent.ModifierFlags = .command, mine: Bool = true) -> NSMenuItem {
            let item = NSMenuItem(title: title, action: action, keyEquivalent: key)
            item.keyEquivalentModifierMask = modifiers
            if mine { item.target = self }
            return item
        }
        menu("localXL", [
            item("About localXL", #selector(NSApplication.orderFrontStandardAboutPanel(_:)), mine: false), .separator(),
            item("Hide localXL", #selector(NSApplication.hide(_:)), "h", mine: false), .separator(),
            item("Quit localXL", #selector(NSApplication.terminate(_:)), "q", mine: false),
        ])
        menu("Edit", [
            item("Copy", #selector(NSText.copy(_:)), "c", mine: false), item("Paste", #selector(NSText.paste(_:)), "v", mine: false),
            item("Select All", #selector(NSText.selectAll(_:)), "a", mine: false),
        ])
        menu("Excel", [
            item("Start Claude", #selector(startClaude(_:)), "l"), item("Insert Selected Cells", #selector(insertSelection(_:)), "e"), .separator(),
            item("Stay Beside Excel", #selector(toggleAttached(_:)), "b"),
        ])
        menu("Terminal", [
            item("Split Terminal", #selector(splitTerminal(_:)), "\\"), item("Close Terminal", #selector(closeTerminal(_:)), "w"), .separator(),
            item("Next Terminal", #selector(nextTerminal(_:)), "]"), item("Previous Terminal", #selector(previousTerminal(_:)), "["),
        ])
        NSApp.mainMenu = main
    }
}

let app = NSApplication.shared, delegate = App()
app.delegate = delegate
app.setActivationPolicy(.regular)
app.run()
