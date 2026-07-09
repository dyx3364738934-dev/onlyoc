param(
    [string]$title = "AI Bridge",
    [string]$msg = ""
)
# Win10/11 真正的 toast 通知（支持自定义图标）
# 用 Windows.UI.Notifications API，图标走 AppIdLogo
$ErrorActionPreference = "Stop"

# 图标路径（必须是绝对路径）
$iconPath = "C:\Users\33647\Desktop\大宗\ai-bridge-plugin\resources\img\icon.png"

# 构造 toast XML（带自定义图标）
$xmlStr = @"
<toast>
  <visual>
    <binding template="ToastGeneric">
      <text>$title</text>
      <text>$msg</text>
    </binding>
  </visual>
</toast>
"@

try {
    # 加载 WinRT 类型
    [Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime] | Out-Null
    [Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom.XmlDocument, ContentType = WindowsRuntime] | Out-Null

    $xml = New-Object Windows.Data.Xml.Dom.XmlDocument
    $xml.LoadXml($xmlStr)

    # 用自定义 AppId（带图标），如果没有就用 PowerShell 的
    $appId = "AI Bridge"
    $toast = New-Object Windows.UI.Notifications.ToastNotification $xml

    # 尝试用自定义 AppId（需要先注册），失败则用默认
    try {
        $notifier = [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($appId)
    } catch {
        # 回退：用 Windows 默认 AppId
        $notifier = [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier("Windows.SystemToast.Default")
    }
    $notifier.Show($toast)
} catch {
    # WinRT 不可用，回退到 BalloonTip
    Add-Type -AssemblyName System.Windows.Forms
    $notify = New-Object System.Windows.Forms.NotifyIcon
    $notify.Icon = [System.Drawing.SystemIcons]::Information
    $notify.BalloonTipTitle = $title
    $notify.BalloonTipText = $msg
    $notify.Visible = $true
    $notify.ShowBalloonTip(5000)
    Start-Sleep -Seconds 6
    $notify.Dispose()
}
