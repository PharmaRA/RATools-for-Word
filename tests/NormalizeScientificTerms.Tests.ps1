$ErrorActionPreference = "Stop"

Import-Module (Join-Path $PSScriptRoot "..\scripts\RATools.Build.psm1") -Force

$repoRoot = Resolve-Path (Join-Path $PSScriptRoot "..")
$modulePath = Join-Path $repoRoot "modules\Macro_NormalizeScientificTerms.bas"
$logPath = Join-Path ([System.IO.Path]::GetTempPath()) "RATools_NormalizeScientificTerms_Test.log"

function Write-Step {
    param([string]$Message)

    $line = "{0} {1}" -f (Get-Date -Format "HH:mm:ss"), $Message
    Add-Content -LiteralPath $logPath -Value $line
    Write-Host $line
}

function Assert-True {
    param(
        [bool]$Condition,
        [string]$Message
    )

    if (-not $Condition) {
        throw $Message
    }
}

function Assert-Equal {
    param(
        $Expected,
        $Actual,
        [string]$Message
    )

    if ($Expected -ne $Actual) {
        throw "$Message Expected <$Expected>, got <$Actual>."
    }
}

function Assert-Subscript {
    param(
        $Document,
        [int]$Start,
        [int]$End,
        [bool]$Expected,
        [string]$Message
    )

    $range = $Document.Range($Start, $End)
    $actual = [int]$range.Font.Subscript
    $expectedValue = if ($Expected) { -1 } else { 0 }
    Assert-Equal $expectedValue $actual $Message
}

function Assert-TokenRange {
    param(
        $Document,
        [int]$Start,
        [string]$Term,
        [int]$BaseLength
    )

    Assert-Subscript $Document $Start ($Start + $BaseLength) $false "$Term base should not be subscript."
    Assert-Subscript $Document ($Start + $BaseLength) ($Start + $Term.Length) $true "$Term suffix should be subscript."
}

function Assert-TermFormatting {
    param(
        $Document,
        [string]$Text,
        [string]$Term,
        [int]$BaseLength,
        [int]$SearchStart = 0
    )

    $start = $Text.IndexOf($Term, $SearchStart, [System.StringComparison]::Ordinal)
    Assert-True ($start -ge 0) "Test setup could not find term <$Term>."
    Assert-TokenRange $Document $start $Term $BaseLength
}

function Assert-TokenUnchanged {
    param(
        $Document,
        [string]$Text,
        [string]$Token
    )

    $pattern = "(?:^|\s)" + [regex]::Escape($Token) + "(?=\s|$)"
    $m = [regex]::Match($Text, $pattern)
    Assert-True $m.Success "Test setup could not find standalone token <$Token>."
    $offset = $m.Index
    if ($Text.Substring($offset, 1) -match "\s") {
        $offset++
    }
    Assert-Subscript $Document $offset ($offset + $Token.Length) $false "$Token should remain unchanged."
}

function Assert-PrefixSlashSuffix {
    param(
        $Document,
        [string]$Text,
        [string]$Token,
        [int]$BaseLength,
        [int]$SubLength
    )

    $pattern = "(?:^|\s)" + [regex]::Escape($Token) + "(?=\s|$)"
    $m = [regex]::Match($Text, $pattern)
    Assert-True $m.Success "Test setup could not find standalone token <$Token>."
    $start = $m.Index
    if ($Text.Substring($start, 1) -match "\s") {
        $start++
    }

    Assert-Subscript $Document $start ($start + $BaseLength) $false "$Token base should not be subscript."
    Assert-Subscript $Document ($start + $BaseLength) ($start + $BaseLength + $SubLength) $true "$Token subscript part should be subscript."
    Assert-Subscript $Document ($start + $BaseLength + $SubLength) ($start + $Token.Length) $false "$Token trailing part should not be subscript."
}

if (-not (Test-Path $modulePath)) {
    throw "Expected VBA module not found: $modulePath"
}

Move-RAToolsToRecycleBin -Path $logPath -SafeRoot ([System.IO.Path]::GetTempPath())
Write-Step "Starting Word COM test"

$word = $null
$doc = $null

try {
    Write-Step "Creating Word.Application"
    $word = Start-RAToolsWordSession

    Write-Step "Creating document"
    $doc = $word.Documents.Add()

    try {
        Write-Step "Importing VBA module"
        [void]$doc.VBProject.VBComponents.Import($modulePath)
    }
    catch {
        throw "Could not import VBA module. Enable 'Trust access to the VBA project object model' in Word Trust Center to run this test. $($_.Exception.Message)"
    }

    $infinity = [char]0x221E
    $tau      = [char]0x03C4
    $lambda   = [char]0x03BB
    $alpha    = [char]0x03B1
    $beta     = [char]0x03B2
    $gamma    = [char]0x03B3
    $enDash   = [char]0x2013
    $minus    = [char]0x2212
    $half     = [char]0x00BD

    # =========================================================================
    # Scenario 1: Original baseline terms + steady-state Tmax,ss
    # =========================================================================
    $aucInfinity = "AUC0-$infinity"
    $aucTau = "AUC0-$tau"
    $baselineText = "STD10 Cmax Cmin Tmax Tmin AUC0-t AUC0-inf AUCtau AUClast t1/2 " +
        "AUC0-last AUC0-24h $aucInfinity $aucTau AUC0-tau " +
        "C0 Ct Css Cavg Cave Ctrough Vd Vz/F Vd/F CLz/F CL/F " +
        "Cmax,ss Cmin,ss Tmax,ss IC50 EC50 ED50 ID50 LD50 LC50 CC50 TC50 TD50 GI50 MIC50 " +
        "Emax Emin E0 Imax Imin I0 Bmax Bmin B0 Kd Ki Ka pKd pKi pKa " +
        "kon koff kel ka ke k10 k12 k21 k01 AUC0-12h " +
        "AUMClast AUMCinf AUMCtau MRTlast MRTinf MRTtau " +
        "Vss Vc Vp V1 V2 V3 CLr CLh CLnr CLint tmax tmin tlag " +
        "MYSTD20 Cmaxed Cmax,ssed Tmax,ssed CD50 EC50like XIC50Y"

    Write-Step "Scenario 1: Writing baseline test text"
    $doc.Range().Text = $baselineText
    $fullRange = $doc.Range()
    $count = $word.Run("NormalizeScientificTermsInRange", [ref]$fullRange)
    Assert-Equal 83 $count "Scenario 1 formatted term count mismatch."

    foreach ($pair in @(
        @("STD10", 3), @("Cmax", 1), @("Cmin", 1), @("Tmax", 1), @("Tmin", 1),
        @("AUC0-t", 3), @("AUC0-inf", 3), @("AUCtau", 3), @("AUClast", 3), @("t1/2", 1),
        @("AUC0-last", 3), @("AUC0-24h", 3), @($aucInfinity, 3), @($aucTau, 3), @("AUC0-tau", 3),
        @("C0", 1), @("Ct", 1), @("Css", 1), @("Cavg", 1), @("Cave", 1), @("Ctrough", 1),
        @("Vd", 1), @("Cmax,ss", 1), @("Cmin,ss", 1), @("Tmax,ss", 1),
        @("IC50", 2), @("EC50", 2), @("ED50", 2), @("ID50", 2), @("LD50", 2),
        @("LC50", 2), @("CC50", 2), @("TC50", 2), @("TD50", 2), @("GI50", 2),
        @("MIC50", 3),
        @("Emax", 1), @("Emin", 1), @("E0", 1), @("Imax", 1), @("Imin", 1), @("I0", 1),
        @("Bmax", 1), @("Bmin", 1), @("B0", 1),
        @("Kd", 1), @("Ki", 1), @("Ka", 1), @("pKd", 2), @("pKi", 2), @("pKa", 2),
        @("kon", 1), @("koff", 1), @("kel", 1), @("ka", 1), @("ke", 1),
        @("k10", 1), @("k12", 1), @("k21", 1), @("k01", 1),
        @("AUC0-12h", 3),
        @("AUMClast", 4), @("AUMCinf", 4), @("AUMCtau", 4),
        @("MRTlast", 3), @("MRTinf", 3), @("MRTtau", 3),
        @("Vss", 1), @("Vc", 1), @("Vp", 1), @("V1", 1), @("V2", 1), @("V3", 1),
        @("CLr", 2), @("CLh", 2), @("CLnr", 2), @("CLint", 2),
        @("tmax", 1), @("tmin", 1), @("tlag", 1)
    )) {
        Assert-TermFormatting $doc $baselineText $pair[0] $pair[1]
    }

    Assert-PrefixSlashSuffix $doc $baselineText "Vz/F" 1 1
    Assert-PrefixSlashSuffix $doc $baselineText "Vd/F" 1 1
    Assert-PrefixSlashSuffix $doc $baselineText "CLz/F" 2 1

    foreach ($neg in @("CL/F", "MYSTD20", "Cmaxed", "Cmax,ssed", "Tmax,ssed", "CD50", "EC50like", "XIC50Y")) {
        Assert-TokenUnchanged $doc $baselineText $neg
    }
    Write-Step "Scenario 1 PASS (83 baseline terms verified)"

    # =========================================================================
    # Scenario 2: Expanded WinNonlin/NCA, PK/PD, pharmacology, tox & CMC terms
    # =========================================================================
    $expandedTerms = @(
        # User's 11 reference terms
        @("AUCINF_obs", 3),
        @("AUClast", 3),
        @("Cl_obs", 2),
        @("Cmax", 1),
        @("AUC_%Extrap_obs", 3),
        @("MRTINF_obs", 3),
        @("MRTlast", 3),
        @("T1/2_z", 1),
        @("Tmax", 1),
        @("Vz_obs", 1),
        @("Vss_obs", 1),
        # Extended AUC / AUMC / AUEC / AURC / MRT
        @("AUCINF_pred", 3),
        @("AUCINF_D_obs", 3),
        @("AUCINF_D_pred", 3),
        @("AUClast_D", 3),
        @("AUCall", 3),
        @("AUCall_D", 3),
        @("AUC_TAU", 3),
        @("AUC_TAU_D", 3),
        @("AUC_TAU_%Extrap", 3),
        @("AUC_%Extrap_pred", 3),
        @("AUC_%Back_Ext_obs", 3),
        @("AUC%Extrap_obs", 3),
        @("AUC0-24", 3),
        @("AUC0-tlast", 3),
        @("AUC0-1.5h", 3),
        @("AUC4-8h", 3),
        @("AUCt1-t2", 3),
        @("AUC_0_inf", 3),
        @("AUC0${enDash}t", 3),
        @("AUC0${minus}${infinity}", 3),
        @("AUC0-24h,ss", 3),
        @("AUC0-inf_obs", 3),
        @("AUC0-24h,u", 3),
        @("AUClast,u", 3),
        @("AUCss,0-tau", 3),
        @("AUC_u", 3),
        @("AUMCINF_obs", 4),
        @("AUMC_%Extrap_obs", 4),
        @("AUMC_TAU", 4),
        @("AUMC0-inf", 4),
        @("AUEC0-24h", 4),
        @("AUEClast", 4),
        @("AUECINF_obs", 4),
        @("AURClast", 4),
        @("AURCINF_obs", 4),
        @("AURC_%Extrap_obs", 4),
        @("MRTINF_pred", 3),
        @("MRT_TAU", 3),
        @("MRT0-inf", 3),
        @("MRTiv", 3),
        @("MRT_po", 3),
        # Extended Concentration (C)
        @("Cmax_D", 1),
        @("Cmax_ss", 1),
        @("Cmax_u", 1),
        @("Cmax,u", 1),
        @("Cmax_tau", 1),
        @("C_max", 1),
        @("Cmin_ss", 1),
        @("Clast", 1),
        @("Clast_pred", 1),
        @("Ctau", 1),
        @("C_TAU", 1),
        @("Ctau,ss", 1),
        @("Css,max", 1),
        @("Css_min", 1),
        @("Css_avg", 1),
        @("Cav", 1),
        @("Cav,ss", 1),
        @("Cavg_ss", 1),
        @("Ctrough_ss", 1),
        @("Cpre", 1),
        @("Cpred", 1),
        @("Cobs", 1),
        @("Cpeak", 1),
        @("C24h", 1),
        @("C0.5h", 1),
        @("C_u", 1),
        # Extended Half-life & Time
        @("T1/2", 1),
        @("t1/2_z", 1),
        @("T1/2_Z", 1),
        @("T1/2z", 1),
        @("t1/2z", 1),
        @("T1/2,z", 1),
        @("t1/2,z", 1),
        @("t1/2,z,ss", 1),
        @("T1/2_${lambda}z", 1),
        @("t1/2${lambda}z", 1),
        @("T1/2_Lambda_z", 1),
        @("t1/2${alpha}", 1),
        @("t1/2${beta}", 1),
        @("t1/2${gamma}", 1),
        @("t1/2eff", 1),
        @("t1/2_el", 1),
        @("t1/2_term", 1),
        @("t${half}", 1),
        @("T${half}_z", 1),
        @("HL_Lambda_z", 2),
        @("Tlast", 1),
        @("tlast", 1),
        @("Tlag", 1),
        @("Tinf", 1),
        @("tinf", 1),
        @("tmax,ss", 1),
        @("Tmax_ss", 1),
        @("Tmax_tau", 1),
        @("Tmax_Rate", 1),
        @("Tm", 1),
        @("Tm1", 1),
        @("Tonset", 1),
        @("Tagg", 1),
        @("T_g", 1),
        # Extended Clearance (CL / Cl)
        @("Cl_pred", 2),
        @("CL_obs", 2),
        @("CL_pred", 2),
        @("Cl_F_obs", 2),
        @("Cl_F_pred", 2),
        @("CL_F_obs", 2),
        @("Cl_ss", 2),
        @("CL_ss", 2),
        @("Cl_ss_F", 2),
        @("CL_ss_F", 2),
        @("CL/F_obs", 4),
        @("Cl/F_obs", 4),
        @("CL_R", 2),
        @("Cl_R", 2),
        @("CL_H", 2),
        @("CL_NR", 2),
        @("CLint,u", 2),
        @("CLint,h", 2),
        @("CLu,int", 2),
        @("CLtot", 2),
        @("CLcr", 2),
        @("CLp", 2),
        @("CLu", 2),
        # Extended Volume (V)
        @("Vz_pred", 1),
        @("Vz_F_obs", 1),
        @("Vz_F_pred", 1),
        @("Vss_pred", 1),
        @("Vss_F_obs", 1),
        @("Vd_ss", 1),
        @("Vd,ss", 1),
        @("Vd_obs", 1),
        @("Vd,area", 1),
        @("Vd,${beta}", 1),
        @("Varea", 1),
        @("Vbeta", 1),
        @("Vmax", 1),
        @("V0", 1),
        @("Vp1", 1),
        @("Vp2", 1),
        @("V/F_obs", 3),
        # Terminal slope, rate & binding constants
        @("${lambda}z", 1),
        @("${lambda}_z", 1),
        @("${lambda}max", 1),
        @("${lambda}em", 1),
        @("${lambda}ex", 1),
        @("Lambda_z", 6),
        @("lambda_z", 6),
        @("Lambda_z_lower", 6),
        @("Lambda_z_upper", 6),
        @("kcat", 1),
        @("kdeg", 1),
        @("ksyn", 1),
        @("kinact", 1),
        @("kobs", 1),
        @("ke0", 1),
        @("ktr", 1),
        @("k_in", 1),
        @("k_d", 1),
        @("Km", 1),
        @("Kb", 1),
        @("Keq", 1),
        @("Kp", 1),
        @("Kpu", 1),
        @("Kpuu", 1),
        @("Kp,uu", 1),
        @("Kinact", 1),
        @("K0.5", 1),
        @("Ki,u", 1),
        @("K_D", 1),
        @("pKa1", 2),
        @("pKb", 2),
        @("pKw", 2),
        @("pA2", 2),
        @("pD2", 2),
        @("pIC50", 3),
        @("pEC50", 3),
        # Pharmacology, toxicology, microbiology, PD, excretion & CMC
        @("IC50,u", 2),
        @("EC50_u", 2),
        @("IC_50", 2),
        @("AC50", 2),
        @("DC50", 2),
        @("DC90", 2),
        @("SC50", 2),
        @("MBC50", 3),
        @("MBC90", 3),
        @("MFC90", 3),
        @("MEC50", 3),
        @("MPC90", 3),
        @("BMD10", 3),
        @("BMDL10", 4),
        @("BMDU10", 4),
        @("TCID50", 4),
        @("CCID50", 4),
        @("EID50", 3),
        @("TGI50", 3),
        @("Imax,u", 1),
        @("Imax,gut", 1),
        @("Imax,ss", 1),
        @("Emax,ss", 1),
        @("Eavg", 1),
        @("Smax", 1),
        @("Rmax", 1),
        @("R0", 1),
        @("Rac", 1),
        @("R_ac", 1),
        @("Rac,AUC", 1),
        @("Rac_Cmax", 1),
        @("R_AUC", 1),
        @("Dmax", 1),
        @("Dv10", 1),
        @("Dv50", 1),
        @("Dv90", 1),
        @("Dx50", 1),
        @("Dn50", 1),
        @("dv50", 1),
        @("Fabs", 1),
        @("Frel", 1),
        @("Fbio", 1),
        @("Foral", 1),
        @("F_a", 1),
        @("Papp", 1),
        @("Peff", 1),
        @("Ae0-24h", 1),
        @("Ae0-inf", 1),
        @("Aelast", 1),
        @("Ae_last", 1),
        @("fu", 1),
        @("f_u", 1),
        @("fu,p", 1),
        @("fu,b", 1),
        @("fu,mic", 1),
        @("fu,hep", 1),
        @("fup", 1),
        @("fub", 1),
        @("f_m", 1),
        @("fe0-24h", 1),
        @("fe_last", 1)
    )

    $slashTerms = @(
        @("Cmax/D", 1, 3),
        @("AUClast/D", 3, 4),
        @("AUCINF_obs/D", 3, 7),
        @("Clz/F", 2, 1),
        @("CLss/F", 2, 2),
        @("Vss/F", 1, 2)
    )

    $percentPrefixed = @(
        @("%AUCextrap", 4, 6),
        @("%AUCex", 4, 2)
    )

    $negativeTokens = @(
        "CL/F", "Cl/F", "V/F", "Tmax,ssed", "T1/2,zed", "t1/2x", "t1/2_foo",
        "AUC0-24x", "AUC0-t,ssed", "C18", "C12", "C8", "C3", "Cu", "Ca", "Cl2",
        "Clint", "CLR", "Tg", "T0", "T1", "T2", "T3", "T4", "D10", "D50", "D90",
        "A4", "AE", "Fe", "F1", "F2", "R1", "R2", "Rsq", "Rsq_adjusted",
        "Q1", "Q3", "V4", "V6", "kin", "kd", "km", "kDa", "KI", "KD",
        "fg", "fm", "PD1", "PD50", "AC2", "DC1", "QTcF", "H2O", "CO2", "O2",
        "Rac1", "Cav1.2", "MYAUCINF_obs", "AUC_%Extrap_observed"
    )

    $allTokens = @()
    foreach ($p in $expandedTerms) { $allTokens += $p[0] }
    foreach ($s in $slashTerms) { $allTokens += $s[0] }
    foreach ($pp in $percentPrefixed) { $allTokens += $pp[0] }
    foreach ($n in $negativeTokens) { $allTokens += $n }

    $expandedText = $allTokens -join " "
    $expectedExpandedCount = $expandedTerms.Count + $slashTerms.Count + $percentPrefixed.Count

    Write-Step "Scenario 2: Writing $($allTokens.Count) expanded + negative tokens"
    $doc.Range().Text = $expandedText
    $doc.Range().Font.Subscript = $false

    $fullRange = $doc.Range()
    $expandedCount = $word.Run("NormalizeScientificTermsInRange", [ref]$fullRange)
    Assert-Equal $expectedExpandedCount $expandedCount "Scenario 2 formatted term count mismatch."

    $cursor = 0
    foreach ($pair in $expandedTerms) {
        $term = $pair[0]
        $baseLen = $pair[1]
        Assert-TokenRange $doc $cursor $term $baseLen
        $cursor += $term.Length + 1
    }

    foreach ($st in $slashTerms) {
        Assert-PrefixSlashSuffix $doc $expandedText $st[0] $st[1] $st[2]
    }

    foreach ($pp in $percentPrefixed) {
        $tok = $pp[0]
        $idx = $expandedText.IndexOf($tok, [System.StringComparison]::Ordinal)
        Assert-True ($idx -ge 0) "Missing percent-prefixed token <$tok>."
        Assert-Subscript $doc $idx ($idx + $pp[1]) $false "$tok leading part should not be subscript."
        Assert-Subscript $doc ($idx + $pp[1]) ($idx + $pp[1] + $pp[2]) $true "$tok suffix should be subscript."
    }

    foreach ($neg in $negativeTokens) {
        Assert-TokenUnchanged $doc $expandedText $neg
    }
    Write-Step "Scenario 2 PASS ($expectedExpandedCount expanded terms + $($negativeTokens.Count) negative guards verified)"

    # =========================================================================
    # Scenario 3: Word table, Chinese prose, tight comma list & idempotency
    # =========================================================================
    Write-Step "Scenario 3: Testing Word table, Chinese prose, tight comma list & idempotency"
    $doc.Range().Text = ""
    $doc.Range().Font.Subscript = $false

    # Chinese prose: "PK Cmax, AUClast, AUCINF_obs & T1/2_z" with CJK chars directly adjacent
    $cjkPrefix = [string]([char]0x5355) + [char]0x6B21 + [char]0x7ED9 + [char]0x836F + [char]0x540E
    $cjkComma  = [string]([char]0x3001)
    $cjkAnd    = [string]([char]0x4E0E)
    $cjkSuffix = [string]([char]0x5747) + [char]0x7B26 + [char]0x5408 + [char]0x9884 + [char]0x671F + [char]0x3002
    $proseLine = "${cjkPrefix}Cmax${cjkComma}AUClast${cjkComma}AUCINF_obs${cjkAnd}T1/2_z${cjkSuffix}"
    $commaLine = "AUCINF_obs,AUClast,Cl_obs,Cmax,T1/2_z"

    $doc.Range().Text = "$proseLine`r$commaLine`r"
    $endRange = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    $table = $doc.Tables.Add($endRange, 3, 2)
    $table.Cell(1, 1).Range.Text = "AUC_%Extrap_obs"
    $table.Cell(1, 2).Range.Text = "MRTINF_obs"
    $table.Cell(2, 1).Range.Text = "Cl_obs"
    $table.Cell(2, 2).Range.Text = "T1/2_z"
    $table.Cell(3, 1).Range.Text = "Vz_obs"
    $table.Cell(3, 2).Range.Text = "Vss_obs"
    $afterTableRange = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    $afterTableRange.InsertAfter("Post-table MRTINF_obs and Vz_obs.")

    $fullRange = $doc.Range()
    $run1Count = $word.Run("NormalizeScientificTermsInRange", [ref]$fullRange)
    Assert-Equal 17 $run1Count "Scenario 3 first pass count mismatch."

    # Verify table cell formatting directly
    $cellChecks = @(
        @($table.Cell(1, 1).Range, "AUC_%Extrap_obs", 3),
        @($table.Cell(1, 2).Range, "MRTINF_obs", 3),
        @($table.Cell(2, 1).Range, "Cl_obs", 2),
        @($table.Cell(2, 2).Range, "T1/2_z", 1),
        @($table.Cell(3, 1).Range, "Vz_obs", 1),
        @($table.Cell(3, 2).Range, "Vss_obs", 1)
    )
    foreach ($cc in $cellChecks) {
        $cellStart = $cc[0].Start
        Assert-TokenRange $doc $cellStart $cc[1] $cc[2]
    }

    # Verify paragraph AFTER the table has zero offset drift
    $lastPara = $doc.Paragraphs.Item($doc.Paragraphs.Count).Range
    $lastParaText = $lastPara.Text
    foreach ($pair in @(@("MRTINF_obs", 3), @("Vz_obs", 1))) {
        $idx = $lastParaText.IndexOf($pair[0], [System.StringComparison]::Ordinal)
        Assert-True ($idx -ge 0) "Missing post-table term <$($pair[0])>."
        Assert-TokenRange $doc ($lastPara.Start + $idx) $pair[0] $pair[1]
    }

    # Verify Chinese prose paragraph formatting
    $p1Text = $doc.Paragraphs.Item(1).Range.Text
    $p1Start = $doc.Paragraphs.Item(1).Range.Start
    foreach ($pair in @(@("Cmax", 1), @("AUClast", 3), @("AUCINF_obs", 3), @("T1/2_z", 1))) {
        $idx = $p1Text.IndexOf($pair[0], [System.StringComparison]::Ordinal)
        Assert-True ($idx -ge 0) "Missing term <$($pair[0])> in CJK paragraph."
        Assert-TokenRange $doc ($p1Start + $idx) $pair[0] $pair[1]
    }

    # Verify tight comma-separated list
    $p2Text = $doc.Paragraphs.Item(2).Range.Text
    $p2Start = $doc.Paragraphs.Item(2).Range.Start
    foreach ($pair in @(@("AUCINF_obs", 3), @("AUClast", 3), @("Cl_obs", 2), @("Cmax", 1), @("T1/2_z", 1))) {
        $idx = $p2Text.IndexOf($pair[0], [System.StringComparison]::Ordinal)
        Assert-True ($idx -ge 0) "Missing term <$($pair[0])> in comma list."
        Assert-TokenRange $doc ($p2Start + $idx) $pair[0] $pair[1]
    }

    # Idempotency: running a second time yields identical count and formatting
    $fullRange = $doc.Range()
    $run2Count = $word.Run("NormalizeScientificTermsInRange", [ref]$fullRange)
    Assert-Equal $run1Count $run2Count "Scenario 3 idempotency count mismatch."
    Assert-TokenRange $doc $table.Cell(1, 1).Range.Start "AUC_%Extrap_obs" 3
    Write-Step "Scenario 3 PASS (table, CJK prose, tight comma list & idempotency verified)"

    # =========================================================================
    # Scenario 4: Word Field Code offset alignment & field protection
    # =========================================================================
    Write-Step "Scenario 4: Testing Word field code offset alignment & protection"
    $doc.Range().Text = ""
    $doc.Range().Font.Subscript = $false
    $doc.Range().InsertBefore("See ")
    $fieldPos = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    $field = $doc.Fields.Add($fieldPos, -1, 'QUOTE "Table 1"', $false)
    $field.Update() | Out-Null
    $afterField = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    $afterField.InsertAfter(" for AUCINF_obs and T1/2_z.")

    $fullRange = $doc.Range()
    $fieldCount = $word.Run("NormalizeScientificTermsInRange", [ref]$fullRange)
    Assert-Equal 2 $fieldCount "Scenario 4 should format exactly 2 terms after the field."

    # Verify the two terms AFTER the field are formatted at exact story positions
    $postFieldStart = $field.Result.End + 1
    $postFieldText = $doc.Range($postFieldStart, $doc.Content.End).Text

    $aucPos = $postFieldStart + $postFieldText.IndexOf("AUCINF_obs", [System.StringComparison]::Ordinal)
    $tHalfPos = $postFieldStart + $postFieldText.IndexOf("T1/2_z", [System.StringComparison]::Ordinal)
    Assert-True ($aucPos -ge $postFieldStart -and $tHalfPos -gt $aucPos) "Could not locate terms after field."
    Assert-TokenRange $doc $aucPos "AUCINF_obs" 3
    Assert-TokenRange $doc $tHalfPos "T1/2_z" 1
    Assert-Equal ' QUOTE "Table 1" ' $field.Code.Text "Field code should remain intact."
    Write-Step "Scenario 4 PASS (field offset alignment & code protection verified)"

    # =========================================================================
    # Scenario 5: Selection-only target & single-step Undo
    # =========================================================================
    Write-Step "Scenario 5: Testing selection-only formatting & single-step Undo"
    $selectionText = "AUCINF_obs Cl_obs T1/2_z"
    $doc.Range().Text = $selectionText
    $doc.Range().Font.Subscript = $false

    $selectionStart = $selectionText.IndexOf("Cl_obs", [System.StringComparison]::Ordinal)
    $doc.Range($selectionStart, $selectionStart + 6).Select()

    $showMessage = $false
    $selectionCount = $word.Run("NormalizeScientificTermsForCurrentTarget", [ref]$showMessage)
    Assert-Equal 1 $selectionCount "Selection-only run should format exactly one term."

    Assert-Subscript $doc 0 10 $false "AUCINF_obs outside the selection should remain unchanged."
    Assert-TermFormatting $doc $selectionText "Cl_obs" 2
    Assert-Subscript $doc ($selectionText.IndexOf("T1/2_z")) $selectionText.Length $false "T1/2_z outside the selection should remain unchanged."

    # Full-document run via insertion point, then single Undo reverts all 3 terms
    $doc.Range(0, 0).Select()
    $allCount = $word.Run("NormalizeScientificTermsForCurrentTarget", [ref]$showMessage)
    Assert-Equal 3 $allCount "Insertion-point run should format all 3 terms."
    Assert-TermFormatting $doc $selectionText "AUCINF_obs" 3
    Assert-TermFormatting $doc $selectionText "T1/2_z" 1

    [void]$doc.Undo()
    Assert-Subscript $doc 0 10 $false "Single Undo should revert AUCINF_obs subscript."
    Assert-Subscript $doc ($selectionText.IndexOf("T1/2_z")) $selectionText.Length $false "Single Undo should revert T1/2_z subscript."
    Write-Step "Scenario 5 PASS (selection-only & single-step Undo verified)"

    # =========================================================================
    # Scenario 6: Hidden-text fallback path & boundary guard (Cmaxed vs Cmax)
    # =========================================================================
    Write-Step "Scenario 6: Testing hidden-text fallback path & boundary guard"
    $doc.Range().Text = "HIDDEN_NOTE Cmaxed Cmax AUCINF_obs"
    $doc.Range().Font.Subscript = $false
    $doc.Range().Font.Hidden = $false
    $doc.Range(0, 11).Font.Hidden = $true

    $fullRange = $doc.Range()
    $hiddenCount = $word.Run("NormalizeScientificTermsInRange", [ref]$fullRange)
    Assert-Equal 2 $hiddenCount "Scenario 6 should format exactly Cmax and AUCINF_obs (not Cmaxed)."

    Assert-Subscript $doc 12 18 $false "Cmaxed should remain unchanged on fallback path."
    Assert-TokenRange $doc 19 "Cmax" 1
    Assert-TokenRange $doc 24 "AUCINF_obs" 3
    Write-Step "Scenario 6 PASS (hidden-text fallback & boundary guard verified)"

    Write-Step "PASS NormalizeScientificTerms"
}
finally {
    if ($doc -ne $null) {
        Write-Step "Closing document"
        $doc.Close($false) | Out-Null
    }
    if ($word -ne $null) {
        Write-Step "Quitting Word"
    }
    Stop-RAToolsWordSession -Word $word
    Move-RAToolsToRecycleBin -Path $logPath -SafeRoot ([System.IO.Path]::GetTempPath())
}
