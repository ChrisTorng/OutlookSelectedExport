$ErrorActionPreference = 'Stop'
$clsid = [Guid]'7BEA6EDD-9C43-4584-A939-ED37F25B379D'
$instance = $null
$unknown = [IntPtr]::Zero
try {
    $instance = [Activator]::CreateInstance([Type]::GetTypeFromCLSID($clsid, $true))
    $unknown = [Runtime.InteropServices.Marshal]::GetIUnknownForObject($instance)
    foreach ($id in @('B65AD801-ABAF-11D0-BB8B-00A0C90F2744','000C0396-0000-0000-C000-000000000046','A956C1D1-26DC-4852-BF1B-100BECDE26F6')) {
        $iid = [Guid]$id
        $ptr = [IntPtr]::Zero
        $hr = [Runtime.InteropServices.Marshal]::QueryInterface($unknown, [ref]$iid, [ref]$ptr)
        if ($hr -ne 0) { throw "QueryInterface failed for $id : $hr" }
        [void][Runtime.InteropServices.Marshal]::Release($ptr)
    }
    [xml]$ribbon = $instance.GetCustomUI('Microsoft.Outlook.Explorer')
    $ns = [Xml.XmlNamespaceManager]::new($ribbon.NameTable)
    $ns.AddNamespace('r', 'http://schemas.microsoft.com/office/2009/07/customui')
    $buttons = @($ribbon.SelectNodes('//r:button', $ns))
    if ($buttons.Count -ne 2 -or $buttons[0].onAction -ne 'ExportMsg' -or $buttons[1].onAction -ne 'ExportTxt') { throw 'Invalid Ribbon buttons.' }
    if ($instance.GetCustomUI('Microsoft.Outlook.Mail.Read') -ne '') { throw 'Unexpected Inspector Ribbon.' }
    Write-Host "COM activation and Ribbon dispatch passed ($([IntPtr]::Size * 8)-bit)."
} finally {
    if ($unknown -ne [IntPtr]::Zero) { [void][Runtime.InteropServices.Marshal]::Release($unknown) }
    if ($null -ne $instance -and [Runtime.InteropServices.Marshal]::IsComObject($instance)) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($instance) }
}
