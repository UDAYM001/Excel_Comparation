# FileMergeApp

![License](https://img.shields.io/badge/license-MIT-green)
![Platform](https://img.shields.io/badge/platform-Windows-blue)
![Language](https://img.shields.io/badge/language-C%23-orange)

**FileMergeApp** is a Windows Forms desktop application to merge CSV/Excel files, manage a master database, detect new add-ons, and download the latest add-on files efficiently.

---

## 🌟 Features

### Merge Files
- Select multiple CSV or Excel files.
- Merge into a single file with header validation.
- Clean date formatting (`dd/MM/yyyy`) and automatic sorting.
- Save merged output as CSV or Excel.

### Master File Management
- Upload, save, and delete a master file.
- Master files stored in `%AppData%\FileMergeApp\MasterDB`.
- Config file remembers the last saved master file.

### Add-on Detection
- Detect new add-ons compared to the master file.
- Save add-ons in `%AppData%\FileMergeApp\AddonsDB`.
- Download the latest add-on with a single click.

### User Interface
- Minimalistic and intuitive Windows Forms UI.
- Copy Add-ons folder path to clipboard easily.
- Clear distinction for master vs conversion files.

---

## 📂 Folder Structure
├─ MasterDB
├─ AddonsDB
├─ config.txt

---

## ⚙️ Requirements
- Windows OS
- .NET Framework 4.7.2 or later
- [ClosedXML](https://github.com/ClosedXML/ClosedXML) (NuGet)

---

## 🛠 Installation
1. Clone or download the repository.
2. Open `FileMergeApp.sln` in Visual Studio.
3. Restore NuGet packages (ClosedXML).
4. Build and run the project.

---

## 📝 Usage
1. **Merge Files:**  
   Click **Select Files**, choose CSV/Excel files, then click **Merge**.  
   ![Merge Files](screenshots/merge_files.png)

2. **Master File:**  
   Upload a master file to track existing data. Save or delete it as needed.  
   ![Master File](screenshots/master_file.png)

3. **Add-ons:**  
   Select a file to convert, detect new add-ons, save the add-on file, or download the latest one.  
   ![Add-ons](screenshots/addons.png)

---

## 🛡 Notes
- All date fields are automatically normalized to `dd/MM/yyyy`.
- Application stores its data in `%AppData%\FileMergeApp`.
- Ensure all files have matching headers when merging.

---

## 📄 License
MIT License


