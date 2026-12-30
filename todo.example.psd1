# Example settings for  .\todo.ps1 -Debug
#
# 1. Copy this file to the name todo.psd1, in the same folder as todo.ps1.
# 2. Fill in your own address in To.
# 3. Keep todo.psd1 on the print server. Do not put it on GitHub: it holds real addresses.

@{
    # Who gets the report. For more than one: 'first@example.com', 'second@example.com'
    To = 'you@example.com'

    # Mail server. Leave these empty to use the settings of the portal
    # (SmtpFrom, SmtpServer and SmtpPort in its web.config).
    From       = ''         # 'printscan@example.com'
    SmtpServer = ''         # 'smtp.example.com'
    SmtpPort   = 0          # 25, or 587 together with UseTls

    # Secure connection (STARTTLS). The certificate of the mail server is checked.
    UseTls = $false

    # Only when the mail server refuses the report: sign in with your Windows account.
    # A password is not supported, and must not be written here.
    WindowsLogin = $false
}
