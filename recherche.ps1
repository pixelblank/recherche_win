Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

# ---------- Fonctions utilitaires ----------

# Supprime les accents et met en minuscules
function Normaliser([string]$texte) {
    if ([string]::IsNullOrEmpty($texte)) { return "" }
    $d = $texte.ToLowerInvariant().Normalize([System.Text.NormalizationForm]::FormD)
    $sb = New-Object System.Text.StringBuilder
    foreach ($c in $d.ToCharArray()) {
        if ([System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($c) -ne [System.Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$sb.Append($c)
        }
    }
    return $sb.ToString().Normalize([System.Text.NormalizationForm]::FormC)
}

# Décode les entités XML courantes (&eacute; est rare, mais & etc. existent)
function DecoderXml([string]$t) {
    return [System.Net.WebUtility]::HtmlDecode($t)
}

# Extrait du texte brut d'un .docx / .odt
function TexteZipXml($chemin) {
    $zip = [System.IO.Compression.ZipFile]::OpenRead($chemin)
    try {
        $entree = $zip.Entries | Where-Object { $_.FullName -in @("word/document.xml", "content.xml") }
        if (-not $entree) { return "" }
        $lecteur = New-Object System.IO.StreamReader($entree.Open(), [System.Text.Encoding]::UTF8)
        $xml = $lecteur.ReadToEnd(); $lecteur.Close()
        # On retire les balises pour recoller les mots coupés par Word
        $xml = $xml -replace '<[^>]+>', ''
        return DecoderXml $xml
    } finally { $zip.Dispose() }
}

# Extrait du texte d'un ancien .doc (lecture binaire ANSI + UTF-16)
function TexteDoc($chemin) {
    $octets = [System.IO.File]::ReadAllBytes($chemin)
    $ansi  = [System.Text.Encoding]::GetEncoding(1252).GetString($octets)
    $utf16 = [System.Text.Encoding]::Unicode.GetString($octets)
    return $ansi + "`n" + $utf16
}

# Extrait du texte d'un PDF (décompression des flux + chaînes de texte)
function TextePdf($chemin) {
    $octets = [System.IO.File]::ReadAllBytes($chemin)
    $latin = [System.Text.Encoding]::GetEncoding(28591)
    $brut = $latin.GetString($octets)
    $resultat = New-Object System.Text.StringBuilder
    [void]$resultat.Append($brut)

    $pos = 0
    while ($true) {
        $debut = $brut.IndexOf("stream", $pos, [StringComparison]::Ordinal)
        if ($debut -lt 0) { break }
        $debut += 6
        if ($brut[$debut] -eq "`r") { $debut++ }
        if ($brut[$debut] -eq "`n") { $debut++ }
        $fin = $brut.IndexOf("endstream", $debut, [StringComparison]::Ordinal)
        if ($fin -lt 0) { break }
        $longueur = $fin - $debut
        if ($longueur -gt 2) {
            try {
                $ms = New-Object System.IO.MemoryStream(, $octets[$debut..($fin - 1)])
                $ms.Position = 2   # saute l'en-tête zlib
                $def = New-Object System.IO.Compression.DeflateStream($ms, [System.IO.Compression.CompressionMode]::Decompress)
                $sr = New-Object System.IO.StreamReader($def, $latin)
                $flux = $sr.ReadToEnd()
                [void]$resultat.Append("`n" + $flux)
            } catch {}
        }
        $pos = $fin + 9
    }

    # Récupère le contenu des chaînes (...) et <hex> des opérateurs de texte
    $texte = $resultat.ToString()
    $morceaux = New-Object System.Text.StringBuilder
    foreach ($m in [regex]::Matches($texte, '\(((?:\\.|[^\\()])*)\)')) {
        [void]$morceaux.Append($m.Groups[1].Value)
    }
    # Version "collée" (les PDF découpent souvent les mots) + version brute
    return $texte + "`n" + $morceaux.ToString()
}

# ---------- Ouverture dans LibreOffice, positionné sur le mot ----------

# Appels à LibreOffice (PowerShell ne sait pas les faire directement)
function Invoke-Uno($obj, $nom, [object[]]$params = @()) {
    [System.__ComObject].InvokeMember($nom, [Reflection.BindingFlags]::InvokeMethod, $null, $obj, $params)
}
function Set-UnoProp($obj, $nom, $valeur) {
    [void][System.__ComObject].InvokeMember($nom, [Reflection.BindingFlags]::SetProperty, $null, $obj, @($valeur))
}

# Transforme "elephant" en motif qui accepte aussi "éléphant", "Éléphant"...
function MotifSansAccents([string]$mot) {
    $classes = @{ 'a'='[aàâäáã]'; 'e'='[eéèêë]'; 'i'='[iîïíì]'; 'o'='[oôöóòõ]'; 'u'='[uùûüú]'; 'c'='[cç]'; 'y'='[yÿ]'; 'n'='[nñ]' }
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in (Normaliser $mot).ToCharArray()) {
        $k = [string]$ch
        if ($classes.ContainsKey($k)) { [void]$sb.Append($classes[$k]) }
        else { [void]$sb.Append([regex]::Escape($k)) }
    }
    return $sb.ToString()
}

# Ouvre le document dans LibreOffice et sélectionne la 1re occurrence du mot
function OuvrirAuMot([string]$chemin, [string]$mot) {
    $sm = New-Object -ComObject com.sun.star.ServiceManager
    $bureau = Invoke-Uno $sm "createInstance" @("com.sun.star.frame.Desktop")
    $doc = Invoke-Uno $bureau "loadComponentFromURL" @(([Uri]$chemin).AbsoluteUri, "_blank", 0, [object[]]@())
    $recherche = Invoke-Uno $doc "createSearchDescriptor"
    Set-UnoProp $recherche "SearchString" (MotifSansAccents $mot)
    Set-UnoProp $recherche "SearchRegularExpression" $true
    $resultat = Invoke-Uno $doc "findFirst" @($recherche)
    $ctl = Invoke-Uno $doc "getCurrentController"
    if ($resultat) { [void](Invoke-Uno $ctl "select" @($resultat)) }
    # Met la fenêtre LibreOffice au premier plan
    try { [void](Invoke-Uno (Invoke-Uno (Invoke-Uno $ctl "getFrame") "getContainerWindow") "toFront") } catch {}
}

# ---------- Fenêtre ----------
$form = New-Object System.Windows.Forms.Form
$form.Text = "Recherche de documents"
$form.Size = New-Object System.Drawing.Size(660, 590)
$form.StartPosition = "CenterScreen"

$lblChemin = New-Object System.Windows.Forms.Label
$lblChemin.Text = "Dossier :"
$lblChemin.Location = New-Object System.Drawing.Point(10, 15)
$lblChemin.AutoSize = $true

$txtChemin = New-Object System.Windows.Forms.TextBox
$txtChemin.Location = New-Object System.Drawing.Point(70, 12)
$txtChemin.Size = New-Object System.Drawing.Size(460, 22)

$btnParcourir = New-Object System.Windows.Forms.Button
$btnParcourir.Text = "Parcourir..."
$btnParcourir.Location = New-Object System.Drawing.Point(540, 10)
$btnParcourir.Size = New-Object System.Drawing.Size(90, 26)

$lblMot = New-Object System.Windows.Forms.Label
$lblMot.Text = "Mot :"
$lblMot.Location = New-Object System.Drawing.Point(10, 50)
$lblMot.AutoSize = $true

$txtMot = New-Object System.Windows.Forms.TextBox
$txtMot.Location = New-Object System.Drawing.Point(70, 47)
$txtMot.Size = New-Object System.Drawing.Size(300, 22)

$btnRecherche = New-Object System.Windows.Forms.Button
$btnRecherche.Text = "Rechercher"
$btnRecherche.Location = New-Object System.Drawing.Point(380, 45)
$btnRecherche.Size = New-Object System.Drawing.Size(130, 28)

$btnStop = New-Object System.Windows.Forms.Button
$btnStop.Text = "Arrêter"
$btnStop.Location = New-Object System.Drawing.Point(520, 45)
$btnStop.Size = New-Object System.Drawing.Size(110, 28)
$btnStop.Enabled = $false

$lblTypes = New-Object System.Windows.Forms.Label
$lblTypes.Text = "Types :"
$lblTypes.Location = New-Object System.Drawing.Point(10, 85)
$lblTypes.AutoSize = $true

# Une case par type de fichier (seuls .docx et .odt sont cochés par défaut)
$typesFichiers = @(".pdf", ".docx", ".doc", ".odt", ".txt", ".md", ".csv")
$typesParDefaut = @(".docx", ".odt")
$casesTypes = @()
$x = 70
foreach ($ext in $typesFichiers) {
    $cb = New-Object System.Windows.Forms.CheckBox
    $cb.Text = $ext.TrimStart(".").ToUpper()
    $cb.Tag = $ext
    $cb.Checked = $ext -in $typesParDefaut
    $cb.Location = New-Object System.Drawing.Point($x, 82)
    $cb.Size = New-Object System.Drawing.Size(65, 22)
    $casesTypes += $cb
    $x += 70
}

$lblStatut = New-Object System.Windows.Forms.Label
$lblStatut.Text = "Double-cliquez sur un résultat pour ouvrir le fichier."
$lblStatut.Location = New-Object System.Drawing.Point(10, 115)
$lblStatut.Size = New-Object System.Drawing.Size(620, 20)

$liste = New-Object System.Windows.Forms.ListBox
$liste.Location = New-Object System.Drawing.Point(10, 140)
$liste.Size = New-Object System.Drawing.Size(620, 400)
$liste.HorizontalScrollbar = $true
$liste.Font = New-Object System.Drawing.Font("Segoe UI", 12)

$form.Controls.AddRange(@($lblChemin, $txtChemin, $btnParcourir, $lblMot, $txtMot, $btnRecherche, $btnStop, $lblTypes) + $casesTypes + @($lblStatut, $liste))

$script:arret = $false

# Touche Entrée = clic sur "Rechercher" (la vérification des champs reste faite au clic)
$form.AcceptButton = $btnRecherche

# ---------- Actions ----------
$btnParcourir.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    if ($dlg.ShowDialog() -eq "OK") { $txtChemin.Text = $dlg.SelectedPath }
})

$btnStop.Add_Click({ $script:arret = $true })

$liste.Add_DoubleClick({
    $chemin = $liste.SelectedItem
    if (-not $chemin) { return }
    $ext = [System.IO.Path]::GetExtension($chemin).ToLower()
    if ($ext -in ".docx", ".odt", ".doc") {
        try {
            $lblStatut.Text = "Ouverture dans LibreOffice..."
            $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
            OuvrirAuMot $chemin $script:motCherche
            $lblStatut.Text = "Ouvert : $chemin"
        } catch {
            # Si LibreOffice ne répond pas, ouverture classique
            Start-Process $chemin
        } finally { $form.Cursor = [System.Windows.Forms.Cursors]::Default }
    } else {
        Start-Process $chemin
    }
})

$btnRecherche.Add_Click({
    $dossier = $txtChemin.Text
    $mot = $txtMot.Text

    if (-not (Test-Path $dossier) -or [string]::IsNullOrWhiteSpace($mot)) {
        [System.Windows.Forms.MessageBox]::Show("Indiquez un dossier valide et un mot à chercher.")
        return
    }

    $extensions = @($casesTypes | Where-Object { $_.Checked } | ForEach-Object { $_.Tag })
    if ($extensions.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("Cochez au moins un type de fichier.")
        return
    }

    $liste.Items.Clear()
    $script:arret = $false
    $btnRecherche.Enabled = $false
    $btnStop.Enabled = $true
    $lblStatut.Text = "Recherche en cours (nom et contenu des fichiers)..."
    $form.Refresh()

    $motNorm = Normaliser $mot
    $script:motCherche = $mot   # gardé pour l'ouverture au bon endroit
    $nb = 0
    $analyses = 0

    $fichiers = @(Get-ChildItem -Path $dossier -Recurse -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Extension.ToLower() -in $extensions })

    foreach ($f in $fichiers) {
        if ($script:arret) { break }
        $trouve = $false
        try {
            # D'abord le nom du fichier : si le mot y est, inutile de lire le contenu
            if ((Normaliser $f.BaseName).Contains($motNorm)) { $trouve = $true }
            else {
            switch ($f.Extension.ToLower()) {
                { $_ -in ".docx", ".odt" } { $contenu = TexteZipXml $f.FullName }
                ".doc"                     { $contenu = TexteDoc $f.FullName }
                ".pdf"                     { $contenu = TextePdf $f.FullName }
                default                    { $contenu = [System.IO.File]::ReadAllText($f.FullName) }
            }
            $trouve = (Normaliser $contenu).Contains($motNorm)
            }
        } catch {}

        $analyses++
        if ($trouve) {
            [void]$liste.Items.Add($f.FullName)
            $nb++
        }
        $lblStatut.Text = "Analysés : $analyses / $($fichiers.Count) - Trouvés : $nb"
        [System.Windows.Forms.Application]::DoEvents()
    }

    if ($script:arret) { $etat = "Arrêté" } else { $etat = "Terminé" }
    $lblStatut.Text = "$etat : $nb fichier(s) trouvé(s) sur $analyses analysé(s). Double-cliquez pour ouvrir."
    $btnRecherche.Enabled = $true
    $btnStop.Enabled = $false
})

[void]$form.ShowDialog()