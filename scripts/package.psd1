# What scripts/Build-Package.ps1 packs: patterns of `git ls-files`.
@{
    Name = 'wfc-git'
    Folder = 'wfcgit'
    About = 'A Visual Basic 6 class for Git: source files for WFC'
    Tags = 'git,wfc,vb6'
    License = 'GPL-3.0-only'
    Files = @(
        'WfcGit.cls'
        'wfcgit.vbp'
        'README.md'
        'LICENSE'
        'VERSION'
    )
}
