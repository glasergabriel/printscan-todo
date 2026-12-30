# Print and scan: to do

1. Copy **[todo.ps1](todo.ps1)** again each time, and run it on the print server, in PowerShell ISE as administrator. It checks everything on the list and writes one report to the Desktop. It only reads, unless you answer yes to a question.
2. Mail the report. It has no real names, addresses or branch numbers in it.
3. Do what is left by hand: **[To do: printers and scanners](https://github.com/glasergabriel/printscan-todo/issues/1)**

## Let the script mail the report: `-Debug`

Once:

1. Make a folder for it on the print server, for example `C:\Todo`. Not in the web folder of the portal.
2. Copy **[todo.example.psd1](todo.example.psd1)** to that folder with the name `todo.psd1`, and fill in your address in `To`. Leave the mail server empty to use the one of the portal.

Each time: save the newest `todo.ps1` in that folder, open PowerShell as administrator, and run:

```powershell
Set-Location C:\Todo
.\todo.ps1 -Debug
```

The to-do part is the text of the mail and the whole report is the attachment. The report is also saved on the Desktop. If the mail server refuses it, the script says why, and you can send the file yourself.

`todo.psd1` holds real addresses: keep it on the server. No password belongs in it.

---

Printer names are stand-ins (DEV numbers). This repository is public: never write a real printer name, address, branch or user name here.
