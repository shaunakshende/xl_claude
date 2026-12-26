// The terminals, side by side. From localTex. SwiftTerm draws them and talks to the shells.
import AppKit
import SwiftTerm

/// One shell.
final class ShellView: NSView, LocalProcessTerminalViewDelegate {
    private let terminal = LocalProcessTerminalView(frame: NSRect(x: 0, y: 0, width: 400, height: 200))
    /// Called when the shell ends by itself, for example after typing "exit".
    var onExit: (ShellView) -> Void = { _ in }

    init() {
        super.init(frame: terminal.frame)
        wantsLayer = true
        terminal.font = NSFont.monospacedSystemFont(ofSize: 12, weight: .regular)
        terminal.processDelegate = self
        terminal.translatesAutoresizingMaskIntoConstraints = false
        addSubview(terminal)
        let edges = [
            terminal.leadingAnchor.constraint(equalTo: leadingAnchor, constant: 8), terminal.trailingAnchor.constraint(equalTo: trailingAnchor),
            terminal.topAnchor.constraint(equalTo: topAnchor, constant: 2), terminal.bottomAnchor.constraint(equalTo: bottomAnchor, constant: -4),
        ]
        for edge in edges { edge.priority = .init(999) } // a split view may briefly make this very small
        NSLayoutConstraint.activate(edges)
    }
    required init?(coder: NSCoder) { fatalError() }

    /// True while a program started from the shell is running.
    var isBusy: Bool {
        guard terminal.process.running else { return false }
        let front = tcgetpgrp(terminal.process.childfd)
        return front > 0 && front != terminal.process.shellPid
    }

    /// The folder the shell is in now.
    var folder: URL? {
        var info = proc_vnodepathinfo()
        let size = Int32(MemoryLayout<proc_vnodepathinfo>.size)
        guard terminal.process.running, proc_pidinfo(terminal.process.shellPid, PROC_PIDVNODEPATHINFO, 0, &info, size) == size else { return nil }
        let path = withUnsafeBytes(of: &info.pvi_cdir.vip_path) { String(decoding: $0.prefix { $0 != 0 }, as: UTF8.self) }
        return path.isEmpty ? nil : URL(fileURLWithPath: path)
    }

    func focus() { window?.makeFirstResponder(terminal) }

    func start(in folder: URL, tools: String) {
        layoutSubtreeIfNeeded() // so the shell starts with the right number of columns
        setColors()
        var environment = ProcessInfo.processInfo.environment
        environment["TERM"] = "xterm-256color"
        environment["COLORTERM"] = "truecolor"
        environment["TERM_PROGRAM"] = "localXL"
        environment["PATH"] = (environment["PATH"] ?? "/usr/bin:/bin:/usr/sbin:/sbin") + ":" + tools // where xl is
        environment["LANG"] = environment["LANG"] ?? "en_US.UTF-8"
        let shell = environment["SHELL"].flatMap { FileManager.default.isExecutableFile(atPath: $0) ? $0 : nil } ?? "/bin/zsh"
        // The dash makes it a login shell, like Terminal's, so it reads the user's usual settings.
        terminal.startProcess(executable: shell, environment: environment.map { "\($0)=\($1)" },
                              execName: "-" + (shell as NSString).lastPathComponent, currentDirectory: folder.path)
    }

    /// Returns false if a program is running, because it would receive the command as input.
    @discardableResult func go(to folder: URL) -> Bool {
        guard !isBusy, let command = changeFolderCommand(folder.path) else { return false }
        terminal.send(txt: "\u{15}" + command + "\r") // Control-U first clears anything half typed
        return true
    }

    /// Puts text at the prompt. Without "run" the user can still change it.
    func type(_ text: String, run: Bool = false) { terminal.send(txt: text + (run ? "\r" : "")) }

    func stop() {
        let shell = terminal.process.shellPid
        guard terminal.process.running, shell > 0 else { return }
        terminal.processDelegate = nil
        kill(shell, SIGHUP) // what closing a Terminal window does
        terminal.terminate()
        DispatchQueue.global().async { var status: Int32 = 0; waitpid(shell, &status, 0) }
    }

    override func viewDidChangeEffectiveAppearance() {
        super.viewDidChangeEffectiveAppearance()
        setColors()
    }

    private func setColors() {
        effectiveAppearance.performAsCurrentDrawingAppearance {
            layer?.backgroundColor = NSColor.textBackgroundColor.cgColor
            terminal.configureNativeColors()
        }
    }

    func processTerminated(source: TerminalView, exitCode: Int32?) { onExit(self) }
    func sizeChanged(source: LocalProcessTerminalView, newCols: Int, newRows: Int) {}
    func setTerminalTitle(source: LocalProcessTerminalView, title: String) {}
    func hostCurrentDirectoryUpdate(source: TerminalView, directory: String?) {}
}

/// All the shells, with a bar of buttons above them.
final class TerminalPane: NSView, NSSplitViewDelegate {
    private let split = NSSplitView()
    private var shells: [ShellView] { split.arrangedSubviews.compactMap { $0 as? ShellView } }
    /// The shell in use, or the last one that was. Splitting and closing act on it.
    private weak var active: ShellView?
    private var watchingFocus: NSKeyValueObservation?
    private static let narrowest: CGFloat = 140

    /// The folder with the xl command, added to every shell's PATH.
    var tools = ""
    /// Called when the last shell ends.
    var onEmpty: () -> Void = {}

    init() {
        super.init(frame: NSRect(x: 0, y: 0, width: 585, height: 300))
        let title = NSTextField(labelWithString: "Terminal")
        title.font = .systemFont(ofSize: 11, weight: .medium)
        title.textColor = .secondaryLabelColor
        func button(_ symbol: String, _ label: String, _ action: Selector) -> NSButton {
            let button = NSButton(image: NSImage(systemSymbolName: symbol, accessibilityDescription: label)!, target: self, action: action)
            button.isBordered = false
            button.contentTintColor = .secondaryLabelColor
            button.toolTip = label
            button.widthAnchor.constraint(equalToConstant: 24).isActive = true
            return button
        }
        let bar = NSStackView(views: [title, NSView(), button("rectangle.split.2x1", "Split Terminal (⌘\\)", #selector(splitShell)),
                                      button("trash", "Close This Terminal", #selector(closeShell))])
        bar.spacing = 4
        bar.edgeInsets = NSEdgeInsets(top: 0, left: 12, bottom: 0, right: 8)
        split.isVertical = true
        split.dividerStyle = .thin
        split.delegate = self
        for view in [bar, split] { view.translatesAutoresizingMaskIntoConstraints = false; addSubview(view) }
        NSLayoutConstraint.activate([
            bar.topAnchor.constraint(equalTo: topAnchor), bar.heightAnchor.constraint(equalToConstant: 26),
            bar.leadingAnchor.constraint(equalTo: leadingAnchor), bar.trailingAnchor.constraint(equalTo: trailingAnchor),
            split.topAnchor.constraint(equalTo: bar.bottomAnchor), split.bottomAnchor.constraint(equalTo: bottomAnchor),
            split.leadingAnchor.constraint(equalTo: leadingAnchor), split.trailingAnchor.constraint(equalTo: trailingAnchor),
        ])
    }
    required init?(coder: NSCoder) { fatalError() }

    var isBusy: Bool { shells.contains(where: \.isBusy) }
    var hasSeveral: Bool { shells.count > 1 }
    var hasFocus: Bool { (window?.firstResponder as? NSView)?.isDescendant(of: self) == true }

    func focus() { (active ?? shells.first)?.focus() }

    /// Starts a shell in a folder, unless there is one already.
    func start(in folder: URL) { if shells.isEmpty { add(in: folder) } }

    /// Adds text where the user is typing, in a shell or a program such as Claude.
    func type(_ text: String) { let shell = active ?? shells.first; shell?.type(text); shell?.focus() }

    /// Runs a command in the shell in use, or in a new one if that is busy.
    func run(_ command: String, in folder: URL) {
        if (active ?? shells.first)?.isBusy != false {
            let count = shells.count
            add(in: folder)
            guard shells.count > count else { return }
        }
        active?.type("\u{15}" + command, run: true) // Control-U first clears anything half typed
        active?.focus()
    }

    /// Goes to a folder in the shell in use. If that is running a program, opens another beside it.
    func go(to folder: URL) {
        if let shell = active ?? shells.first, shell.go(to: folder) { shell.focus() } else { add(in: folder) }
    }

    /// Follows the user to another project. Running programs are left alone.
    func follow(_ folder: URL) { for shell in shells { shell.go(to: folder) } }

    func stop() { for shell in shells { shell.stop() } }

    /// Opens another shell to the right of the one in use, in the same folder.
    @objc func splitShell() {
        if let folder = (active ?? shells.first)?.folder { add(in: folder) }
    }

    func focusNext(_ step: Int) {
        let all = shells
        guard let active, let index = all.firstIndex(of: active) else { return focus() }
        all[(index + step + all.count) % all.count].focus()
    }

    private func add(in folder: URL) {
        let count = shells.count
        guard count == 0 || split.bounds.width / CGFloat(count + 1) >= Self.narrowest else { return NSSound.beep() }
        let shell = ShellView()
        shell.onExit = { [weak self] in self?.remove($0) }
        split.insertArrangedSubview(shell, at: active.flatMap { shells.firstIndex(of: $0) }.map { $0 + 1 } ?? count)
        shareWidth()
        shell.start(in: folder, tools: tools)
        activate(shell)
        shell.focus()
    }

    @objc func closeShell() {
        guard let shell = active ?? shells.first else { return }
        if shell.isBusy {
            let alert = NSAlert()
            alert.messageText = "A program is still running in this terminal."
            alert.informativeText = "Closing the terminal will stop it."
            alert.addButton(withTitle: "Cancel")
            alert.addButton(withTitle: "Close").hasDestructiveAction = true
            guard alert.runModal() == .alertSecondButtonReturn else { return }
        }
        shell.stop()
        remove(shell)
    }

    private func remove(_ shell: ShellView) {
        guard let index = shells.firstIndex(of: shell) else { return }
        let hadFocus = hasFocus, wasActive = active === shell
        split.removeArrangedSubview(shell)
        shell.removeFromSuperview()
        guard !shells.isEmpty else { active = nil; return onEmpty() }
        shareWidth()
        if wasActive { activate(shells[max(index - 1, 0)]) }
        if hadFocus { focus() }
    }

    private func activate(_ shell: ShellView) {
        active = shell
        for other in shells { other.alphaValue = other === shell ? 1 : 0.6 }
    }

    /// Gives every shell the same width.
    private func shareWidth() {
        split.adjustSubviews()
        layoutSubtreeIfNeeded()
        let count = shells.count, width = (split.bounds.width - CGFloat(count - 1) * split.dividerThickness) / CGFloat(count)
        for index in 0..<max(count - 1, 0) { split.setPosition(CGFloat(index + 1) * width + CGFloat(index) * split.dividerThickness, ofDividerAt: index) }
        layoutSubtreeIfNeeded()
    }

    override func viewDidMoveToWindow() {
        super.viewDidMoveToWindow()
        watchingFocus = window?.observe(\.firstResponder) { [weak self] window, _ in
            guard let self, let view = window.firstResponder as? NSView, let shell = self.shells.first(where: { view.isDescendant(of: $0) }) else { return }
            self.activate(shell)
        }
    }

    func splitView(_ view: NSSplitView, constrainMinCoordinate proposed: CGFloat, ofSubviewAt index: Int) -> CGFloat {
        view.arrangedSubviews[index].frame.minX + 80
    }
    func splitView(_ view: NSSplitView, constrainMaxCoordinate proposed: CGFloat, ofSubviewAt index: Int) -> CGFloat {
        view.arrangedSubviews[index + 1].frame.maxX - 80
    }
}
