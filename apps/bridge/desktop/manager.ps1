Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Net.Http
Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class OfficeBridgeWindow { [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hwnd, int command); }'
[System.Windows.Forms.Application]::EnableVisualStyles()
$form = New-Object System.Windows.Forms.Form
$form.Text = $env:OB_TITLE
$form.ClientSize = New-Object Drawing.Size(540, 330)
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.Font = New-Object Drawing.Font('Microsoft YaHei UI', 10)
$form.BackColor = [Drawing.Color]::White
$heading = New-Object Windows.Forms.Label
$heading.Text = $env:OB_TITLE
$heading.Font = New-Object Drawing.Font('Microsoft YaHei UI', 19, [Drawing.FontStyle]::Bold)
$heading.SetBounds(28, 24, 480, 42)
$form.Controls.Add($heading)
$version = New-Object Windows.Forms.Label
$version.Text = '版本 ' + $env:OB_VERSION
$version.ForeColor = [Drawing.Color]::DimGray
$version.SetBounds(30, 72, 480, 25)
$form.Controls.Add($version)
$status = New-Object Windows.Forms.Label
$status.Text = '正在检查安装状态…'
$status.SetBounds(30, 110, 480, 70)
$form.Controls.Add($status)
$startup = New-Object Windows.Forms.CheckBox
$startup.Text = '登录 Windows 时自动启动后台'
$startup.SetBounds(30, 185, 470, 28)
$form.Controls.Add($startup)
$script:buttons = @()
$script:busy = $false
$script:pending = $null
$script:kind = ''
$script:firstStatus = $true
$script:removed = $false
$client = New-Object Net.Http.HttpClient
$client.Timeout = [TimeSpan]::FromSeconds(180)
$client.DefaultRequestHeaders.Add('X-OfficeBridge-Manager', $env:OB_MANAGER_TOKEN)
function Request-Action($action) {
    if ($script:pending) { return }
    $script:kind = $action
    $script:busy = $action -ne 'status'
    if ($script:busy) {
        foreach ($button in $script:buttons) { $button.Enabled = $false }
        $startup.Enabled = $false
        $status.Text = '正在处理，请稍候。安装时请留意 WPS 的信任确认窗口。'
        [void]$client.DefaultRequestHeaders.Remove('X-OfficeBridge-Autostart')
        $client.DefaultRequestHeaders.Add('X-OfficeBridge-Autostart', $startup.Checked.ToString().ToLowerInvariant())
        $script:pending = $client.PostAsync($env:OB_MANAGER_URL + '/' + $action, (New-Object Net.Http.StringContent('')))
    } else { $script:pending = $client.GetAsync($env:OB_MANAGER_URL + '/status') }
}
$labels = @('安装并启动', '启动', '停止', '卸载')
$actions = @('install', 'start', 'stop', 'uninstall')
for ($i=0; $i -lt 4; $i++) {
    $button = New-Object Windows.Forms.Button
    $button.Text = $labels[$i]
    $button.Tag = $actions[$i]
    $button.SetBounds((30 + $i * 122), 230, 114, 38)
    $button.FlatStyle = 'Flat'
    $button.Add_Click({
        $action = $this.Tag
        if ($action -eq 'uninstall' -and [Windows.Forms.MessageBox]::Show('卸载将停止办公桥任务并移除加载项。用户表格和 AI 客户端不受影响。继续吗？', $env:OB_TITLE, 'YesNo', 'Question') -ne 'Yes') { return }
        Request-Action $action
    })
    $script:buttons += $button
    $form.Controls.Add($button)
}
$hint = New-Object Windows.Forms.Label
$hint.Text = '关闭此窗口后，已启动的后台继续运行。'
$hint.ForeColor = [Drawing.Color]::DimGray
$hint.SetBounds(30, 285, 480, 28)
$form.Controls.Add($hint)
$timer = New-Object Windows.Forms.Timer
$timer.Interval = 150
$timer.Add_Tick({
    if (-not $script:windowShown) { [void][OfficeBridgeWindow]::ShowWindow($form.Handle, 5); $script:windowShown = $true }
    if (-not $script:pending -or -not $script:pending.IsCompleted) { return }
    try {
        $response = $script:pending.GetAwaiter().GetResult()
        $text = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
        $data = $text | ConvertFrom-Json
        if (-not $response.IsSuccessStatusCode) { throw $data.message }
        if ($script:kind -eq 'status') {
            if ($data.conflict) { $status.Text = '端口被其他程序占用。未停止或修改其他程序。' }
            elseif ($data.running) { $status.Text = '后台运行中，可以在 WPS 中使用。' + "`r`n" + '运行版本 ' + $data.runningVersion }
            elseif ($data.installed) { $status.Text = '已安装，后台未运行。点击“启动”即可使用。' }
            else { $status.Text = '尚未安装。点击“安装并启动”开始使用。' }
            if ($data.installed -and -not $data.registered) { $status.Text += [Environment]::NewLine + 'WPS 登记尚未完成，请点击安装并启动重试。' }
            if ($script:firstStatus) { $startup.Checked = $data.autostart; $script:firstStatus = $false }
        } else { $status.Text = $data.message }
        if ($data.selfRemoval) { $script:removed = $true; $hint.Text = '请关闭窗口，完成最后的程序文件清理。' }
        $response.Dispose()
    } catch { $status.Text = '操作未完成：' + $_.Exception.Message }
    finally {
        $script:pending = $null
        $script:busy = $false
        foreach ($button in $script:buttons) { $button.Enabled = -not $script:removed }
        $startup.Enabled = -not $script:removed
    }
})
$form.Add_FormClosing({ if ($script:busy) { $_.Cancel = $true; [void][Windows.Forms.MessageBox]::Show('请等待安装、停止或卸载操作完成。', $env:OB_TITLE) } })
Request-Action 'status'
$timer.Start()
[void]$form.ShowDialog()
$timer.Stop()
$timer.Dispose()
$client.Dispose()
$form.Dispose()
