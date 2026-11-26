param(
    [Parameter(Mandatory=$true)][string]$Pptx,
    [string]$OutPptx = ""
)
$ErrorActionPreference = "Continue"
if (-not $OutPptx) { $OutPptx = $Pptx }

$app = $null
$log = @()
try {
    $app = New-Object -ComObject PowerPoint.Application
    $pres = $app.Presentations.Open($Pptx, $false, $false, $true)

    for ($pi = 1; $pi -le $pres.Slides.Count; $pi++) {
        # 切页后必须激活视图，否则 Select 报 "view must be active"
        try { $app.ActiveWindow.View.GotoSlide($pi) } catch { $log += "  GotoSlide fail on " + $pi }
        Start-Sleep -Milliseconds 300
        $sld = $pres.Slides.Item($pi)
        $log += "slide " + $pi + " start shapes=" + $sld.Shapes.Count

        $round = 0
        while ($true) {
            $round++
            if ($round -gt 12) { $log += "  round limit hit"; break }

            # 每轮重新扫描：找第一个 SUB_TRIM 与它配对的 SUB_TOOL
            $trimIdx = @()
            $toolIdx = @()
            for ($i = 1; $i -le $sld.Shapes.Count; $i++) {
                $nm = [string]$sld.Shapes.Item($i).Name
                if ($nm.StartsWith("SUB_TRIM_")) { $trimIdx += $i }
                if ($nm.StartsWith("SUB_TOOL_")) { $toolIdx += $i }
            }
            if ($trimIdx.Count -eq 0 -or $toolIdx.Count -eq 0) { break }

            $t = $trimIdx[0]
            if ($trimIdx.Count -eq 1) {
                $useTools = $toolIdx            # 单个底板配全部工具形（如 4 个泪滴）
            } else {
                $useTools = @($toolIdx[0])      # 多底板时一对一
            }

            $tr = $sld.Shapes.Item($t)
            $tr.Select()
            for ($k = $useTools.Count - 1; $k -ge 0; $k--) {
                $sld.Shapes.Item($useTools[$k]).Select(0)
            }
            $selCount = $app.ActiveWindow.Selection.ShapeRange.Count

            try {
                $app.CommandBars.ExecuteMso("ShapesSubtract")
                Start-Sleep -Milliseconds 700
                # 结果改名为 MERGED_n，避免下一轮被当成 SUB_*
                for ($i = 1; $i -le $sld.Shapes.Count; $i++) {
                    $nm = [string]$sld.Shapes.Item($i).Name
                    if ($nm.StartsWith("Freeform")) {
                        try { $sld.Shapes.Item($i).Name = "MERGED_" + $round } catch {}
                    }
                }
                $log += "  round " + $round + ": sel=" + $selCount + " shapes=" + $sld.Shapes.Count
            } catch {
                $log += "  round " + $round + " FAIL: " + $_.Exception.Message
                break
            }
        }
    }

    if ($OutPptx -ne $Pptx) { $pres.SaveAs($OutPptx) } else { $pres.Save() }
    $pres.Close()
    $log += "SAVED " + $OutPptx
} catch {
    $log += "FATAL: " + $_.Exception.Message
} finally {
    if ($app) { try { $app.Quit() } catch {} }
}
$log -join "`n"
