#requires -Version 5.1
# Extract only the definitions under test. Never dot-source the application.
# These checks prevent accidental live calls as code evolves. Review changes
# to the repository before testing, as with any source code.
function Get-TestDefinition {
    param(
        [string[]]$Functions,
        [string[]]$Tables = @(),
        [string[]]$Commands = @(),
        [string[]]$Methods = @(),
        [Collections.IDictionary]$Substitute = @{}
    )
    $path = [IO.Path]::GetFullPath([IO.Path]::Combine($PSScriptRoot,'..\Win11-Optimizer.ps1'))
    $tokens = $null
    $errors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile($path,[ref]$tokens,[ref]$errors)
    if ($errors.Count) { throw ($errors -join [Environment]::NewLine) }
    $parts = @(
        foreach ($name in $Tables) {
            $nodes = @($ast.EndBlock.Statements | Where-Object {
                $_ -is [Management.Automation.Language.AssignmentStatementAst] -and
                $_.Left.Extent.Text -ceq ('$' + $name)
            })
            if ($nodes.Count -ne 1 -or $nodes[0].Right.Extent.Text -notmatch '^\[ordered\]@\{') {
                throw "Expected a unique ordered table for $name."
            }
            $nodes[0].Extent.Text
        }
        foreach ($name in $Functions) {
            $nodes = @($ast.EndBlock.Statements | Where-Object {
                $_ -is [Management.Automation.Language.FunctionDefinitionAst] -and $_.Name -ceq $name
            })
            if ($nodes.Count -ne 1) { throw "Expected one top-level definition of $name." }
            $nodes[0].Extent.Text
        }
    )
    $code = $parts -join [Environment]::NewLine
    foreach ($before in $Substitute.Keys) {
        if (!$code.Contains($before)) { throw "Missing test boundary $before." }
        $code = $code.Replace($before,$Substitute[$before])
    }

    # Check the final code after replacing every external operation with a stub.
    $tree = [Management.Automation.Language.Parser]::ParseInput($code,[ref]$tokens,[ref]$errors)
    if ($errors.Count) { throw ($errors -join [Environment]::NewLine) }
    $types = 'string','switch','StringComparison','Environment','guid','pscustomobject',
             'uri','byte[]','IO.Stream','Text.Encoding','IO.Path','ordered'
    foreach ($node in $tree.FindAll({param($n) $true},$true)) {
        if ($node -is [Management.Automation.Language.CommandAst]) {
            if (!$node.GetCommandName() -or $node.GetCommandName() -cnotin $Commands) {
                throw "Unexpected command in test fixture: $($node.Extent.Text)"
            }
        }
        if ($node -is [Management.Automation.Language.InvokeMemberExpressionAst] -and
            $node.Member.Value -cnotin $Methods) {
            throw "Unexpected method in test fixture: $($node.Extent.Text)"
        }
        if (($node -is [Management.Automation.Language.TypeExpressionAst] -or
             $node -is [Management.Automation.Language.TypeConstraintAst]) -and $node.TypeName.Name -notin $types) {
            throw "Unexpected type in test fixture: $($node.Extent.Text)"
        }
        if ($node -is [Management.Automation.Language.RedirectionAst]) {
            throw 'Unexpected redirection in test fixture.'
        }
    }
    return [scriptblock]::Create($code)
}
