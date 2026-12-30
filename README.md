# 📸 StepRecorder

StepRecorder is a project exploring the creation of documentation through step-by-step workflow recording. It is built with **WPF (.NET 9)** and an **Avalonia-based Linux client** designed to streamline the creation of step-by-step documentation. 

It allows users to capture workflows through screenshots, automatic step numbering, and rich metadata (timestamps, process names, pressed keys) with a "no-friction" experience.

## 🚀 Getting Started (Quick Start)

To use StepRecorder, follow these steps:

1.  **Prerequisites**: Ensure you have the **.NET 9 Runtime** installed on your system.
2.  **Configuration**: Open the application and navigate to the **Session** tab. Here you can define your session name, select the output folder, and choose your preferred export formats (PDF, MHT, or Word).
3.  **Setup**: Go to the **Recording** tab. Choose your capture behavior—for example, you can select "Selective Window Capture" to focus on a specific application or "Full Screen" for a broader overview.
4.  **Recording**: Click **Start recording**. Perform your workflow as usual. The app will automatically capture screenshots and index every step.
5.  **Export**: Click **Stop and export**. Your documentation will be generated automatically. You can review the final result in the **Export** tab.

## ✨ Key Features

- **Multi-Platform Support**: Native Windows (WPF) and Linux (Avalonia) clients.
- **Smart Capture**: Capture via mouse clicks, hotkeys, or selective window focus.
- **Automatic Numbering**: Every captured step is automatically indexed for clarity.
- **Rich Metadata**: Every step records timestamps, window/process names, and keys pressed.
- **Visual Annotations**: Click highlights (color/radius) and optional step badges on images.
- **Safety First**: Double-click protection and unique session folder management.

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

## 📂 Project Structure

- `StepRecorder/` - Core UI (WPF) and Logic.
- `StepRecorder.Linux/` - Avalonia-based client.
- `Services/` - Orchestration (Recording, ScreenCapture, Export).
- `Models/` - Data schemas and Settings.

## 🤝 Contributing

Contributions are welcome! Please see the [Issues](https://github.com/RychlyOndrej/StepRecorder/issues) page for open tasks.

---

## 📄 License

This project is licensed under the **GNU General Public License (GPL) v3.0**. 

**What this means for you:**
If you use this code, even partially, in any of your own projects, you are required to release your entire project's source code under the same license. This ensures the software remains open-source for everyone.