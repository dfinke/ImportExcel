[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Scope='Function', Target='New*', Justification='Does not change system State')]
param()
function New-PSItem {
    param()
    $totalArgs = $args.Count

    if($args[-1] -is [array]) {
        $script:PSItemHeader=$args[-1]
        $totalArgs-=1
    }

    $h=[ordered]@{}

    for ($idx = 0; $idx -lt $totalArgs; $idx+=1) {
        $key = if ($PSItemHeader -and $idx -lt $PSItemHeader.Count) {
            $PSItemHeader[$idx]
        }
        if ([string]::IsNullOrEmpty($key)) {
            # A later column may already be named P2, for example.
            $n = $idx
            do {
                $n++
                $key = "P$n"
            } while ($h.Contains($key) -or $PSItemHeader -contains $key)
        }

        $h.$key=$args[$idx]
    }

    [PSCustomObject]$h
}