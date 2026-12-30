# 📸 StepRecorder

StepRecorder is a project exploring the creation of documentation through step-by-step workflow recording. It is built with **WPF (.NET 9)** and an **Avalonia-based Linux client** designed to streamline the creation of step-by-step documentation. 

It allows users to capture workflows through screenshots, automatic step numbering, and rich metadata (timestamps, process names, pressed keys) with a "no-friction" experience.

## ✨ Key Features

- **Multi-Platform Support**: Native Windows (WPF) and Linux (Avalonia) clients.
- **Smart Capture**:
  - Capture via mouse clicks or hotkeys.
  - **Selective Window Capture**: Focus on a specific application.
  - **Automatic Numbering**: Every step is automatically indexed.
- **Rich Metadata**: Every step records the timestamp, window/process name, and keys pressed.
- **Visual Annotations**: Click highlights (color/radius) and optional step badges on image.
- **Safety First**: Double-click protection and unique session folder management.

## 🚀 Export Options

Generate professional documentation in:
- **PDF**
- **MHT**
- **Word (.docx)**

The application provides a built-in previewer to open the generated files immediately after export.

## 🛠 Tech Stack

- **Frameworks**: .NET 9, WPF, Avalonia UI
- **Libraries**: 
  - `QuestPDF` (PDF generation)
  - `DocumentFormat.OpenXml` (Word export)

## 🐧 Linux Client

The Linux client targets **.NET 10** and supports:
- **X11 & XWayland** environments.
- **AppImage** bundles (prebuilt x86_64).
- **Screen Capture**: Requires `grim`, `spectacle`, or `gnome-screenshot`.

## 📖 Quick Start

1. **Configure**: In the **Session** tab, define the name, folder, and export formats.
2. **Setup**: In the **Recording** tab, choose your capture behavior (e.g., window-only or full-screen).
3. **Record**: Click **Start recording**, perform your workflow, and hit **Stop and export**.
4. **Review**: View your generated files in the **Export** tab.

---

## 📂 Project Structure

- `StepRecorder/` - Core UI (WPF) and Logic.
- `StepRecorder.Linux/` - Avalonia-based client.
- `Services/` - Orchestration (Recording, ScreenCapture, Export).
- `Models/` - Data schemas and Settings.

## 🤝 Contributing

Contributions are welcome! Please see the [Issues](https://github.com/RychlyOndrej/StepRecorder/issues) page for open tasks.
