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
    $propertyNumber = 1

    for ($idx = 0; $idx -lt $totalArgs; $idx+=1) {
        if ($PSItemHeader -and $idx -lt $PSItemHeader.Count) {
            $key = $PSItemHeader[$idx]
        } else {
            # A supplied header may already use a positional name.
            while ($h.Contains("P$propertyNumber")) {
                $propertyNumber++
            }
            $key = "P$propertyNumber"
        }

        $h.$key=$args[$idx]
        $propertyNumber++
    }

    [PSCustomObject]$h
}