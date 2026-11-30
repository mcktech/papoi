# Mck-lib.ps1 - utilidades comunes de los scripts (by Mck)
# Se carga con dot-source: . "$PSScriptRoot\Mck-lib.ps1"  (pisa las versiones basicas del script)
# Usa del script que la carga: $TIMEOUT_S y, opcionales, $cSpin $cTimeout $cTitulo $cError $cLista (si no, defaults)
# OJO: mismos nombres y parametros que los fallback de cada script

# Sin tecla en $seg segundos: devuelve $def. Mientras espera: spinner + cuenta regresiva en el margen derecho
function Read-Tecla([int]$seg = $TIMEOUT_S, [string]$def = 'N') {
    $color  = if ($cSpin)    { $cSpin }    else { 'DarkYellow' }
    $colEco = if ($cTitulo)  { $cTitulo }  else { 'White' }
    $colTo  = if ($cTimeout) { $cTimeout } else { 'DarkGray' }
    $palos = '|', '/', '-', '\'
    $fin = (Get-Date).AddSeconds($seg)
    $x = [Console]::CursorLeft
    $m = [Math]::Max($x, [Console]::WindowWidth - 8)
    $i = 0
    [Console]::CursorVisible = $false   # evita el parpadeo del cursor junto al spinner
    try {
        while (-not [Console]::KeyAvailable -and (Get-Date) -lt $fin) {
            [Console]::CursorLeft = $m
            $resta = [int][Math]::Ceiling(($fin - (Get-Date)).TotalSeconds)
            Write-Host ('{0} {1,3}s' -f $palos[$i % 4], $resta) -ForegroundColor $color -NoNewline
            $i++
            Start-Sleep -Milliseconds 200
        }
        [Console]::CursorLeft = $m
        Write-Host (' ' * 6) -NoNewline   # borra el spinner
        [Console]::CursorLeft = $x
    } finally {
        [Console]::CursorVisible = $true   # vuelve aunque se corte con Ctrl+C
    }
    if (-not [Console]::KeyAvailable) { Write-Host "$def (sin respuesta)" -ForegroundColor $colTo; return $def }
    $k = [Console]::ReadKey($true)
    if ([int]$k.KeyChar -ge 32) { Write-Host $k.KeyChar.ToString().ToUpper() -ForegroundColor $colEco } else { Write-Host '' }
    $k.Key.ToString()
}

# Log comun. Mismo formato que el de funciones.ps1, sin depender del perfil (sirve con -NoProfile)
# Destino: -logFile, si no $mckLogs, si no <carpeta de la lib>\logs\mcklog.txt
function Write-Log([string]$msg, [string]$logFile) {
    if (-not $logFile) { $logFile = if ($mckLogs) { $mckLogs } else { Join-Path $PSScriptRoot 'logs\mcklog.txt' } }
    try {
        $dir = Split-Path -Parent $logFile
        if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        "$(Get-Date -Format 'dd-MM-yyyy HH:mm:ss'): [PS1] $msg" | Out-File -FilePath $logFile -Append -Encoding UTF8 -ErrorAction Stop
    } catch { Write-Host "Log: $($_.Exception.Message)" -ForegroundColor DarkYellow }
}

# Opciones de una pregunta: letra en rojo, accion en cyan; el timeout (gris oscuro) va pegado a la opcion por defecto. Ej: 'S=si','N=no' 'N'
function Write-Teclas([string[]]$pares, [string]$def) {
    $colTecla  = if ($cError)   { $cError }   else { 'Red' }
    $colAccion = if ($cLista)   { $cLista }   else { 'Cyan' }
    $colTo     = if ($cTimeout) { $cTimeout } else { 'DarkGray' }
    foreach ($par in $pares) {
        $k, $a = $par -split '=', 2
        Write-Host $k -ForegroundColor $colTecla -NoNewline
        Write-Host "=$a" -ForegroundColor $colAccion -NoNewline
        if ($k -eq $def) { Write-Host " (${TIMEOUT_S}s)" -ForegroundColor $colTo -NoNewline }
        Write-Host '  ' -NoNewline
    }
}

# ---------- Botones estilo BIOS / Clipper ----------
# Devuelve el texto del boton elegido. OJO: mismos nombres de parametros que el fallback de cada script
#   -Botones   'Guardar Lista,Reproducir,Salir' (o array)
#   -Letras    'G,R' por posicion, vacio = sin letra. Sin -Letras: inicial (si no se repite) y numeros 1-9
#   -Default   boton resaltado al entrar (default: el ultimo)
#   -Cancel    boton que activa Esc (default: Salir / Cancelar si existen; si no, Esc no hace nada)
#   -OnTimeout boton al vencer el tiempo o sin consola (default: -Default)
#   -Timeout   segundos; 0 = sin limite. La primera tecla cancela la cuenta de ESE menu (espera sin limite)
#   -TimeoutLoop  cada tecla reinicia la cuenta en vez de cancelarla
#   -MsgLF     botones en la linea siguiente al mensaje
#   -Color     Texto/Fondo del activo. -P 1=[ x ] 2=flechas 3=lista 4=marco doble
#   -ShortcutColor color de la letra atajo (default: Red; Yellow sobre el activo si el fondo es rojo/magenta)
#   -Spinner   animacion del reloj: Barra (default, se vacia) | Palos | Pulso | PacMan | Flechas | Puntos | Lunas | Braille
#              Lunas y Braille dependen de la fuente de la consola
#   -SpinnerColor color de todo el reloj (default: $cSpin / $ColSpin del script, si no DarkYellow)
#   -SpinnerPad   espacios entre el ultimo boton y el reloj, solo P 1 y 2 (default 10; se achica si no entra)
# Teclas: flechas / Tab / Home / End = mover | Enter / Espacio = activar
function mck-retro-input {
    param(
        [Alias('Msg')][string]$Mensaje = 'Continuar?',
        [string[]]$Botones = @('OK', 'Salir'),
        [string[]]$Letras,
        [string]$Default,
        [string]$Cancel,
        [string]$OnTimeout,
        [int]$Timeout = $TIMEOUT_S,
        [string]$Color = 'Black/Yellow',
        [Alias('P')][ValidateRange(1, 4)][int]$Plantilla = 1,
        [switch]$TimeoutLoop,
        [switch]$MsgLF,
        [string]$ShortcutColor,
        [ValidateSet('Barra', 'Palos', 'Pulso', 'PacMan', 'Flechas', 'Puntos', 'Lunas', 'Braille', 'Braile')][string]$Spinner = 'Barra',
        [string]$SpinnerColor,
        [ValidateRange(0, 60)][int]$SpinnerPad = 10
    )

    $Botones = @($Botones | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $nb = $Botones.Count
    if ($nb -eq 0) { Write-Host 'mck-retro-input: sin botones' -ForegroundColor Red; return '' }

    $sel = $nb - 1
    $iCancel = -1
    for ($i = $nb - 1; $i -ge 0; $i--) {
        if ($Default -and $Botones[$i] -eq $Default) { $sel = $i }
        if ($Cancel) { if ($Botones[$i] -eq $Cancel) { $iCancel = $i } }
        elseif ($Botones[$i] -eq 'Salir' -or $Botones[$i] -eq 'Cancelar') { $iCancel = $i }
    }
    if (-not $OnTimeout) { $OnTimeout = $Botones[$sel] }

    $fg = 'Black'; $bg = 'Yellow'
    $par = $Color -split '/'
    if ($par.Count -eq 2 -and $null -ne ($par[0] -as [ConsoleColor]) -and $null -ne ($par[1] -as [ConsoleColor])) { $fg = $par[0]; $bg = $par[1] }
    if ($ShortcutColor -and $null -eq ($ShortcutColor -as [ConsoleColor])) {
        Write-Host "mck-retro-input: ShortcutColor '$ShortcutColor' invalido, se usa el automatico" -ForegroundColor DarkYellow
        $ShortcutColor = ''
    }
    $colMsg   = if ($cPrompt) { $cPrompt } elseif ($ColPregunta) { $ColPregunta } else { 'Yellow' }
    $colReloj = if ($cSpin) { $cSpin } elseif ($ColSpin) { $ColSpin } else { 'DarkYellow' }
    if ($SpinnerColor) {
        if ($null -ne ($SpinnerColor -as [ConsoleColor])) { $colReloj = $SpinnerColor }
        else { Write-Host "mck-retro-input: SpinnerColor '$SpinnerColor' invalido, se usa el default" -ForegroundColor DarkYellow }
    }

    # Sin consola interactiva (input redirigido, ISE)
    try {
        if ([Console]::IsInputRedirected) { throw 'redirigido' }
        $null = [Console]::KeyAvailable
        $w = [Console]::WindowWidth
    } catch {
        Write-Host "$Mensaje $OnTimeout (sin consola)" -ForegroundColor DarkGray
        return $OnTimeout
    }

    # Atajos: los de -Letras (por posicion) o la inicial no repetida
    $conLetras = $PSBoundParameters.ContainsKey('Letras')
    if ($conLetras) {
        $partes = @(($Letras -join ',') -split ',')
        $hot = @(for ($i = 0; $i -lt $nb; $i++) {
            $x = if ($i -lt $partes.Count) { $partes[$i].Trim() } else { '' }
            if ($x) { $x.Substring(0, 1).ToUpper() } else { '' }
        })
    } else {
        $hot = @(foreach ($b in $Botones) {
            $ini = $b.Substring(0, 1).ToUpper()
            if (@($Botones | Where-Object { $_.Substring(0, 1) -eq $ini }).Count -eq 1) { $ini } else { '' }
        })
    }
    # Texto visible: si la letra no esta en el nombre, se agrega al lado
    $etq = @(for ($i = 0; $i -lt $nb; $i++) {
        if ($hot[$i] -and $Botones[$i].IndexOf($hot[$i], [StringComparison]::OrdinalIgnoreCase) -lt 0) { "$($Botones[$i]) ($($hot[$i]))" }
        else { $Botones[$i] }
    })

    # Reloj: indica a donde va el timeout si no es el boton resaltado al entrar
    $destino = if ($OnTimeout -ne $Botones[$sel]) { " > $OnTimeout" } else { '' }
    # Animacion del reloj: cuadros y ancho fijo de cada estilo (todo generado con [char]: archivo ASCII)
    $cuadros = switch ($Spinner) {
        'Pulso'   { [char[]](0x2591, 0x2592, 0x2593, 0x2588) }
        'Flechas' { [char[]](0x2190, 0x2191, 0x2192, 0x2193) }
        'Lunas'   { [char[]](0x25D0, 0x25D3, 0x25D1, 0x25D2) }
        { $_ -eq 'Braille' -or $_ -eq 'Braile' } { [char[]](0x280B, 0x2819, 0x2839, 0x2838, 0x283C, 0x2834, 0x2826, 0x2827, 0x2807, 0x280F) }
        'Puntos'  { '.  ', '.. ', '...', '   ' }
        default   { '|', '/', '-', '\' }
    }
    $wSpin = switch ($Spinner) { 'Barra' { 8 } 'PacMan' { 8 } 'Puntos' { 3 } default { 1 } }
    $wReloj = $wSpin + 6 + $destino.Length

    $maxMsg = [Math]::Max(10, $w - 8)
    if ($Mensaje.Length -gt $maxMsg) { $Mensaje = $Mensaje.Substring(0, $maxMsg - 3) + '...' }
    $maxLen = ($etq | ForEach-Object { $_.Length } | Measure-Object -Maximum).Maximum

    # Horizontales: si no entran, el mensaje va arriba; si ni asi, lista vertical
    $anchoBot = 0
    foreach ($e in $etq) { $anchoBot += $e.Length + 6 }
    if ($Plantilla -le 2 -and ($anchoBot + $wReloj + 2) -ge $w) { $Plantilla = 3 }
    if ($Plantilla -le 2) { $SpinnerPad = [Math]::Max(0, [Math]::Min($SpinnerPad, $w - $anchoBot - $wReloj)) }   # que no corte la linea
    $msgArriba = $MsgLF -or (($Mensaje.Length + 2 + $anchoBot + $wReloj + $SpinnerPad) -ge $w)

    function Write-Boton([string]$texto, [int]$i, [bool]$activo) {
        $base = if ($activo) { @{ ForegroundColor = $fg; BackgroundColor = $bg } } else { @{ ForegroundColor = 'Gray' } }
        $pos = if ($hot[$i]) { $texto.IndexOf($hot[$i], [StringComparison]::OrdinalIgnoreCase) } else { -1 }
        if ($pos -lt 0) { Write-Host $texto @base -NoNewline; return }
        $tecla = @{} + $base   # letra rapida en color, tambien sobre el boton activo
        $tecla.ForegroundColor = if ($ShortcutColor) { $ShortcutColor } elseif ($activo -and "$bg" -match 'Red|Magenta') { 'Yellow' } else { 'Red' }
        Write-Host $texto.Substring(0, $pos) @base -NoNewline
        Write-Host $texto.Substring($pos, 1) @tecla -NoNewline
        Write-Host $texto.Substring($pos + 1) @base -NoNewline
    }

    # Dibuja el bloque y devuelve cuantas lineas ocupo
    function Show-Botones([string]$reloj) {
        $lineas = 0
        if ($Plantilla -le 2) {
            Write-Host $Mensaje -ForegroundColor $colMsg -NoNewline
            if ($msgArriba) { Write-Host ''; $lineas++ } else { Write-Host '  ' -NoNewline }
            for ($i = 0; $i -lt $nb; $i++) {
                $act = ($i -eq $sel)
                if ($Plantilla -eq 1) { $txt = "[ $($etq[$i]) ]" }
                elseif ($act)         { $txt = "$([char]0x25BA) $($etq[$i]) $([char]0x25C4)" }
                else                  { $txt = "  $($etq[$i])  " }
                Write-Boton $txt $i $act
                if ($i -lt $nb - 1) { Write-Host '  ' -NoNewline }
            }
            Write-Host (' ' * $SpinnerPad) -NoNewline
            Write-Host $reloj.PadRight($wReloj) -ForegroundColor $colReloj
            $lineas++
        }
        elseif ($Plantilla -eq 3) {
            Write-Host $Mensaje -ForegroundColor $colMsg
            for ($i = 0; $i -lt $nb; $i++) {
                $act = ($i -eq $sel)
                $marca = if ($act) { '>' } else { ' ' }
                Write-Host '  ' -NoNewline
                Write-Boton (" $marca " + $etq[$i].PadRight($maxLen) + '  ') $i $act
                Write-Host ''
            }
            Write-Host ('  ' + $reloj.PadRight($wReloj)) -ForegroundColor $colReloj
            $lineas = $nb + 2
        }
        else {
            $h = [string][char]0x2550
            $v = [string][char]0x2551
            $ancho = [Math]::Max(20, [Math]::Max($wReloj + 4, [Math]::Max($maxLen + 4, $Mensaje.Length + 4)))
            Write-Host "$([char]0x2554)$h " -ForegroundColor Cyan -NoNewline
            Write-Host $Mensaje -ForegroundColor $colMsg -NoNewline
            Write-Host (' ' + ($h * ($ancho - $Mensaje.Length - 3)) + [char]0x2557) -ForegroundColor Cyan
            for ($i = 0; $i -lt $nb; $i++) {
                Write-Host $v -ForegroundColor Cyan -NoNewline
                Write-Boton ('  ' + $etq[$i].PadRight($ancho - 2)) $i ($i -eq $sel)
                Write-Host $v -ForegroundColor Cyan
            }
            Write-Host ([string][char]0x255A) -ForegroundColor Cyan -NoNewline
            if ($reloj) {
                Write-Host "$h " -ForegroundColor Cyan -NoNewline
                Write-Host $reloj -ForegroundColor $colReloj -NoNewline
                Write-Host (' ' + ($h * ($ancho - $reloj.Length - 3))) -ForegroundColor Cyan -NoNewline
            } else {
                Write-Host ($h * $ancho) -ForegroundColor Cyan -NoNewline
            }
            Write-Host ([string][char]0x255D) -ForegroundColor Cyan
            $lineas = $nb + 2
        }
        $lineas
    }

    $paso = if ($Plantilla -le 2) { 200 } else { 1000 }   # vertical: redibuja menos (parpadeo)
    $inicio = Get-Date
    $fin = $inicio.AddSeconds($Timeout)
    $previo = $null
    $alto = 0
    $res = $null
    $vencido = $false
    [Console]::CursorVisible = $false
    try {
        while ($null -eq $res) {
            $reloj = ''
            if ($Timeout -gt 0) {
                $resta = [int][Math]::Ceiling(($fin - (Get-Date)).TotalSeconds)
                if ($resta -le 0) {
                    $res = $OnTimeout
                    $vencido = $true
                    for ($i = 0; $i -lt $nb; $i++) { if ($Botones[$i] -eq $OnTimeout) { $sel = $i } }
                    break
                }
                $fase = [int][Math]::Floor(((Get-Date) - $inicio).TotalMilliseconds / $paso)
                if ($Spinner -eq 'Barra') {
                    $lleno = [Math]::Min($wSpin, [int][Math]::Ceiling($resta * $wSpin / $Timeout))
                    $anim = ([string][char]0x2588 * $lleno) + ([string][char]0x2591 * ($wSpin - $lleno))
                } elseif ($Spinner -eq 'PacMan') {
                    # avanza segun el tiempo consumido y se come las 'o'
                    $pos = [Math]::Max(0, [Math]::Min($wSpin - 1, [int][Math]::Floor(($Timeout - $resta) * $wSpin / $Timeout)))
                    $boca = if ($fase % 2) { 'c' } else { 'C' }
                    $anim = (' ' * $pos) + $boca + ('o' * ($wSpin - 1 - $pos))
                } else {
                    $anim = [string]$cuadros[$fase % $cuadros.Count]
                }
                $reloj = ('{0} {1,3}s' -f $anim, $resta) + $destino
            }
            $estado = "$sel|$reloj"
            if ($estado -ne $previo) {
                # Reposiciona relativo a la linea actual: aguanta el scroll del buffer
                if ($alto -gt 0) { [Console]::SetCursorPosition(0, [Math]::Max(0, [Console]::CursorTop - $alto)) }
                $alto = Show-Botones $reloj
                $previo = $estado
            }
            if (-not [Console]::KeyAvailable) { Start-Sleep -Milliseconds 50; continue }

            $k = [Console]::ReadKey($true)
            if ($TimeoutLoop) { $fin = (Get-Date).AddSeconds($Timeout) } else { $Timeout = 0 }
            switch ($k.Key.ToString()) {
                'LeftArrow'  { $sel = ($sel - 1 + $nb) % $nb }
                'UpArrow'    { $sel = ($sel - 1 + $nb) % $nb }
                'RightArrow' { $sel = ($sel + 1) % $nb }
                'DownArrow'  { $sel = ($sel + 1) % $nb }
                'Tab'        {
                    $dir = if ($k.Modifiers -band [ConsoleModifiers]::Shift) { -1 } else { 1 }
                    $sel = ($sel + $dir + $nb) % $nb
                }
                'Home'       { $sel = 0 }
                'End'        { $sel = $nb - 1 }
                'Enter'      { $res = $Botones[$sel] }
                'Spacebar'   { $res = $Botones[$sel] }
                'Escape'     { if ($iCancel -ge 0) { $sel = $iCancel; $res = $Botones[$sel] } }
                default {
                    $ch = $k.KeyChar.ToString().ToUpper()
                    for ($i = 0; $i -lt $nb; $i++) {
                        if ($hot[$i] -and $hot[$i] -eq $ch) { $sel = $i; $res = $Botones[$i]; break }
                    }
                    if ($null -eq $res -and -not $conLetras -and $ch -match '^[1-9]$' -and [int]$ch -le $nb) {
                        $sel = [int]$ch - 1
                        $res = $Botones[$sel]
                    }
                }
            }
        }
        # Redibujo final: queda marcado lo elegido, sin reloj
        if ($alto -gt 0) { [Console]::SetCursorPosition(0, [Math]::Max(0, [Console]::CursorTop - $alto)) }
        $null = Show-Botones ''
        if ($vencido) { Write-Host "  sin respuesta: $res" -ForegroundColor DarkGray }
    } finally {
        [Console]::CursorVisible = $true   # vuelve aunque se corte con Ctrl+C
    }
    $res
}
