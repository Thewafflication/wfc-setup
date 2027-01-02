# What scripts/Build-Package.ps1 packs: patterns of `git ls-files`.
@{
    Name = 'wfc-setup'
    Folder = 'wfcsetup'
    About = 'Setup wizards for Visual Basic 6 programs: source files for WFC'
    Tags = 'setup,installer,wfc,vb6'
    License = 'GPL-3.0-only'
    Files = @(
        '*.cls'
        '*.bas'
        '*.frm'
        'example'
        'wpm'
        'tools'
        'installers'
        'README.md'
        'LICENSE'
        'VERSION'
        ':!tests'
    )
}
