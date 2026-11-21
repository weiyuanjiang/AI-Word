$ErrorActionPreference='Stop'
$streamEncoding=[System.Text.UTF8Encoding]::new($false)
[Console]::InputEncoding=$streamEncoding
[Console]::OutputEncoding=$streamEncoding
$app=$null
$owned=$false
$inventory=$null
$discard=0
$ProgressPreference='SilentlyContinue'

function Get-Items($collection) {
    $items=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    for($offset=1;$offset -le $collection.Count;$offset++) {
        $item=$collection.Item($offset)
        if($item.Id -and -not $items.ContainsKey($item.Id)) { $items.Add($item.Id,$item) }
    }
    return ,$items
}

function Get-Rgb($value) {
    $hex=$value.TrimStart('#')
    $r=[Convert]::ToInt32($hex.Substring(0,2),16)
    $g=[Convert]::ToInt32($hex.Substring(2,2),16)
    $b=[Convert]::ToInt32($hex.Substring(4,2),16)
    return [int]($r + 256*$g + 65536*$b)
}

function Create-Graphic($request) {
    $document=$null
    try {
        if(-not $layouts.ContainsKey([string]$request.layout)) { throw 'Layout unavailable.' }
        $document=$app.Documents.Add()
        $document.SetCompatibilityMode(15)
        $left=[single]60
        $top=[single]60
        $width=[single]($request.width*.75)
        $height=[single]($request.height*.75)
        $shape=$document.Shapes.AddSmartArt($layouts[[string]$request.layout],[ref]$left,[ref]$top,[ref]$width,[ref]$height)
        $graphic=$shape.SmartArt
        $root=$graphic.Nodes
        while($root.Count -gt 1) {
            $oldCount=$root.Count
            $root.Item($oldCount).Delete()
            if($root.Count -ge $oldCount) { throw 'Default placeholders cannot be resized.' }
        }
        if($root.Count -gt 0) {
            $first=$root.Item(1)
            while($first.Nodes.Count -gt 0) {
                $oldCount=$first.Nodes.Count
                $first.Nodes.Item($oldCount).Delete()
                if($first.Nodes.Count -ge $oldCount) { throw 'Default children cannot be resized.' }
            }
        }
        $nodes=[System.Collections.Generic.List[object]]::new()
        foreach($entry in $request.nodes) {
            if($entry.level -gt $nodes.Count) { throw 'Invalid hierarchy.' }
            if($entry.level -eq 0) {
                $node=if($nodes.Count -eq 0 -and $root.Count -eq 1) { $root.Item(1) } else { $root.Add() }
            } else {
                $parent=$nodes[[int]$entry.level-1]
                $node=if($entry.assistant) { $parent.AddNode(5,2) } else { $parent.Nodes.Add() }
            }
            while($nodes.Count -gt $entry.level) { $nodes.RemoveAt($nodes.Count-1) }
            $nodes.Add($node)
            $node.TextFrame2.TextRange.Text=([string]$entry.text).Replace("`n","`r")
            $node | Out-Null
        }
        if($colors.ContainsKey([string]$request.color)) { $graphic.Color=$colors[[string]$request.color] }
        if($styles.ContainsKey([string]$request.style)) { $graphic.QuickStyle=$styles[[string]$request.style] }
        $reverseApplied=$false
        if($request.reverse) {
            try { $graphic.Reverse=-1; $reverseApplied=$graphic.Reverse -eq -1 } catch {}
        }
        if($graphic.AllNodes.Count -ne $request.nodes.Count) { throw 'Word changed the number of semantic nodes.' }
        for($i=0;$i -lt $request.nodes.Count;$i++) {
            $entry=$request.nodes[$i]
            $node=$graphic.AllNodes.Item($i+1)
            if($entry.orgLayout) { try { $node.OrgChartLayout=[int]$entry.orgLayout } catch {} }
            if($entry.size -gt 0) { for($step=0;$step -lt $entry.size;$step++) { try { $node.Larger() } catch {} } }
            if($entry.size -lt 0) { for($step=0;$step -lt (-$entry.size);$step++) { try { $node.Smaller() } catch {} } }
            if($entry.textFill) {
                try {
                    $node.TextFrame2.TextRange.Font.Fill.Solid()
                    $node.TextFrame2.TextRange.Font.Fill.ForeColor.RGB=Get-Rgb $entry.textFill
                } catch {}
            }
            for($j=1;$j -le $node.Shapes.Count;$j++) {
                $item=$node.Shapes.Item($j)
                if($entry.kind) {
                    $shapeKind=@{rect=1;roundRect=5;ellipse=9;diamond=4}[[string]$entry.kind]
                    if($shapeKind) { try {$item.AutoShapeType=$shapeKind} catch {} }
                }
                if($entry.fill) {
                    $item.Fill.Solid()
                    $item.Fill.ForeColor.RGB=Get-Rgb $entry.fill
                }
                if($entry.stroke) { $item.Line.ForeColor.RGB=Get-Rgb $entry.stroke }
            }
        }
        $shape.Width=[single]($request.width*.75)
        $shape.Height=[single]($request.height*.75)
        return @{xml=$document.Content.WordOpenXML;reverse=$reverseApplied}
    } finally {
        if($document) { $document.Close([ref]$discard) }
    }
}

try {
    while($null -ne ($line=[Console]::ReadLine())) {
        $request=$null
        try {
            $request=$line|ConvertFrom-Json
            if(-not $app) {
                $app=New-Object -ComObject Word.Application
                $owned=$app.Documents.Count -eq 0 -and -not $app.Visible
                if(-not $owned) { $app=$null; throw 'Isolated Word unavailable.' }
                $app.DisplayAlerts=0
                $app.AutomationSecurity=3
                $inventory=$app.Documents.Add()
                $layouts=Get-Items $app.SmartArtLayouts
                $colors=Get-Items $app.SmartArtColors
                $styles=Get-Items $app.SmartArtQuickStyles
            }
            $result=Create-Graphic $request
            [Console]::WriteLine((@{id=$request.id;result=$result}|ConvertTo-Json -Depth 6 -Compress))
        } catch {
            [Console]::WriteLine((@{id=$request.id;error=$_.Exception.Message}|ConvertTo-Json -Compress))
        }
    }
} finally {
    if($owned -and $app) {
        if($inventory) { try { $inventory.Close([ref]$discard) } catch {} }
        try { $app.Quit([ref]$discard) } catch {}
    }
}
