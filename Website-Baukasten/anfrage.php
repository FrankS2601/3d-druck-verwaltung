<?php
/* Anfrageformular für die 3D-Druck-Verwaltung (Website-Baukasten).
   Speichert die Anfrage im geschützten Ordner „anfragen“ und schickt eine kurze Mail an die Adresse aus konfig.php.
   Das Programm holt die Anfragen alle paar Minuten ab und löscht sie hier. */
declare(strict_types=1);
date_default_timezone_set('Europe/Berlin');

const MAX_DATEI = 25 * 1024 * 1024;
const ENDUNGEN  = ['stl', '3mf', 'step', 'stp', 'obj', 'zip', 'pdf', 'jpg', 'jpeg', 'png'];
const PRO_STUNDE = 5;                       // höchstens so viele Anfragen je Anschluss und Stunde

$ordner = __DIR__ . '/anfragen';
$konfig = is_file("$ordner/konfig.php") ? (include "$ordner/konfig.php") : [];
if (!is_array($konfig)) { $konfig = []; }
$mail_an = (string)($konfig['mail'] ?? '');
$firma   = (string)($konfig['firma'] ?? '');
// ---- Hier anpassen ----------------------------------------------------------------------------------------
const ABHOLORT  = '';                    // z. B. 'Musterstadt' → Auswahl „Abholung in Musterstadt“; leer = „Abholung“
const DANKE     = 'Ich melde mich in der Regel innerhalb von zwei Tagen per E-Mail bei dir.';
const STARTSEITE = 'index.html';         // wohin „Zur Startseite“ führt
// ------------------------------------------------------------------------------------------------------------
$abholung = ABHOLORT !== '' ? 'Abholung in ' . ABHOLORT : 'Abholung';
function kontakt(): string {
    global $mail_an;
    return $mail_an !== '' ? '<a href="mailto:' . h($mail_an) . '">' . h($mail_an) . '</a>' : 'die E-Mail-Adresse im Impressum';
}

function h(string $s): string { return htmlspecialchars($s, ENT_QUOTES, 'UTF-8'); }

function seite(string $titel, string $text, bool $ok): void {
    http_response_code($ok ? 200 : 400);
    header('Content-Type: text/html; charset=utf-8');
    header('Cache-Control: no-store');
    $farbe = $ok ? '#9ad12b' : '#ff6a13';
    echo '<!doctype html><html lang="de"><head><meta charset="utf-8">'
       . '<meta name="viewport" content="width=device-width, initial-scale=1">'
       . '<title>' . h($titel) . ($GLOBALS['firma'] !== '' ? ' – ' . h($GLOBALS['firma']) : '') . '</title><style>'
       . ':root{color-scheme:light dark;--bg:#fff;--ink:#16191c;--mute:#4d565e}'
       . '@media (prefers-color-scheme:dark){:root{--bg:#121416;--ink:#eceef0;--mute:#a9b1b8}}'
       . 'body{margin:0;background:var(--bg);color:var(--ink);font:17px/1.6 system-ui,sans-serif}'
       . 'main{max-width:36em;margin:0 auto;padding:clamp(40px,10vh,110px) max(16px,5vw)}'
       . 'h1{font-weight:800;font-size:clamp(30px,6vw,44px);line-height:1.05;margin:18px 0 14px}'
       . '.bar{height:10px;width:120px;border-radius:5px;background:' . $farbe . '}'
       . 'a.btn{display:inline-flex;align-items:center;min-height:46px;padding:0 20px;border-radius:8px;font-weight:600;'
       . 'text-decoration:none;background:#ff6a13;color:#16191c;margin-top:14px}p{color:var(--mute)}'
       . '</style></head><body><main><div class="bar"></div><h1>' . h($titel) . '</h1><p>' . $text . '</p>'
       . '<a class="btn" href="' . STARTSEITE . ($ok ? '' : '#kontakt') . '">' . ($ok ? 'Zur Startseite' : 'Zurück zum Formular') . '</a>'
       . '</main></body></html>';
    exit;
}

function feld(string $name, int $max): string {
    $v = $_POST[$name] ?? '';
    if (!is_string($v)) { return ''; }
    $v = trim(str_replace("\r", '', $v));
    $v = preg_replace('/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/u', '', $v) ?? '';
    return mb_substr($v, 0, $max);
}

if (($_SERVER['REQUEST_METHOD'] ?? '') !== 'POST') {
    header('Location: ' . STARTSEITE . '#kontakt');
    exit;
}

// Datei größer als der Server erlaubt → PHP liefert gar keine Felder
if (empty($_POST) && (int)($_SERVER['CONTENT_LENGTH'] ?? 0) > 0) {
    seite('Die Datei ist zu groß', 'Bitte schick Dateien über 25 MB lieber per E-Mail an '
        . kontakt() . ' oder als Link (z. B. MakerWorld).', false);
}

$danke = ['Danke für deine Anfrage!', DANKE];

// Spam-Schutz ohne Cookies und ohne fremde Dienste: unsichtbares Feld und Mindestzeit zum Ausfüllen
if (feld('website', 200) !== '') { seite($danke[0], $danke[1], true); }
$t = (int)feld('t', 20);
if ($t > 0 && (time() * 1000 - $t) < 3000) { seite($danke[0], $danke[1], true); }

if (!is_dir($ordner)) { @mkdir($ordner, 0700, true); }

// Begrenzung je Anschluss (gespeichert wird nur ein Prüfwert, nicht die IP-Adresse)
$ip_wert = hash('sha256', ($_SERVER['REMOTE_ADDR'] ?? '') . '|' . date('Y-m-d'));
$limit_datei = "$ordner/limit.json";
$limits = is_file($limit_datei) ? (json_decode((string)file_get_contents($limit_datei), true) ?: []) : [];
$jetzt = time();
foreach ($limits as $k => $zeiten) {
    $limits[$k] = array_values(array_filter((array)$zeiten, fn($z) => $jetzt - (int)$z < 3600));
    if (!$limits[$k]) { unset($limits[$k]); }
}
if (count($limits[$ip_wert] ?? []) >= PRO_STUNDE) {
    seite('Bitte etwas später noch einmal', 'Es wurden gerade sehr viele Anfragen gesendet. Probier es bitte in einer Stunde '
        . 'noch einmal oder schreib an ' . kontakt() . '.', false);
}

$name     = feld('name', 100);
$email    = feld('email', 150);
$wunsch   = feld('wunsch', 4000);
$menge    = feld('menge', 50);
$material = feld('material', 100);
$liefer   = feld('lieferung', 40);
$link     = feld('link', 300);
$fehler   = [];
if ($name === '') { $fehler[] = 'deinen Namen'; }
if (!filter_var($email, FILTER_VALIDATE_EMAIL)) { $fehler[] = 'eine gültige E-Mail-Adresse'; }
if ($wunsch === '') { $fehler[] = 'was gedruckt werden soll'; }
if (($_POST['datenschutz'] ?? '') !== 'ja') { $fehler[] = 'dein Häkchen bei der Datenschutzerklärung'; }
if (!in_array($liefer, [$abholung, 'Abholung', 'Versand', 'Noch offen'], true)) { $liefer = 'Noch offen'; }
if ($link !== '' && !preg_match('~^https?://~i', $link)) { $link = 'https://' . $link; }
if ($link !== '' && !filter_var($link, FILTER_VALIDATE_URL)) { $fehler[] = 'einen gültigen Link (oder das Feld leer lassen)'; }

// Datei (freiwillig)
$datei = null;
$f = $_FILES['datei'] ?? null;
if (is_array($f) && ($f['error'] ?? UPLOAD_ERR_NO_FILE) !== UPLOAD_ERR_NO_FILE) {
    if (in_array($f['error'], [UPLOAD_ERR_INI_SIZE, UPLOAD_ERR_FORM_SIZE], true) || $f['size'] > MAX_DATEI) {
        $fehler[] = 'eine Datei bis 25 MB (größere bitte per E-Mail oder als Link)';
    } elseif ($f['error'] !== UPLOAD_ERR_OK || !is_uploaded_file($f['tmp_name'])) {
        $fehler[] = 'die Datei noch einmal (sie kam nicht vollständig an)';
    } else {
        $orig = basename(str_replace('\\', '/', (string)$f['name']));
        $endung = strtolower(pathinfo($orig, PATHINFO_EXTENSION));
        if (!in_array($endung, ENDUNGEN, true)) {
            $fehler[] = 'eine Datei im Format ' . strtoupper(implode(', ', ENDUNGEN));
        } else {
            $sauber = preg_replace('/[^A-Za-z0-9._ -]+/', '_', $orig) ?: "datei.$endung";
            $datei = ['tmp' => $f['tmp_name'], 'name' => mb_substr($sauber, 0, 120), 'groesse' => (int)$f['size']];
        }
    }
}
if ($fehler) {
    seite('Da fehlt noch etwas', 'Bitte gib noch ' . h(implode(', ', $fehler)) . ' an. Mit „Zurück“ im Browser bleiben deine Eingaben erhalten.', false);
}

$id = date('Ymd-His') . '-' . bin2hex(random_bytes(4));
if ($datei) {
    if (!move_uploaded_file($datei['tmp'], "$ordner/$id.datei")) {
        seite('Das hat leider nicht geklappt', 'Die Datei konnte nicht gespeichert werden. Bitte schick sie per E-Mail an '
            . kontakt() . '.', false);
    }
    @chmod("$ordner/$id.datei", 0600);
}
$anfrage = ['id' => $id, 'eingang' => date('c'), 'name' => $name, 'email' => $email, 'wunsch' => $wunsch, 'menge' => $menge,
            'material' => $material, 'lieferung' => $liefer, 'link' => $link,
            'datei' => $datei ? ['name' => $datei['name'], 'groesse' => $datei['groesse']] : null];
$json = json_encode($anfrage, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES | JSON_PRETTY_PRINT);
if ($json === false || file_put_contents("$ordner/$id.tmp", $json, LOCK_EX) === false || !rename("$ordner/$id.tmp", "$ordner/$id.json")) {
    seite('Das hat leider nicht geklappt', 'Deine Anfrage konnte gerade nicht gespeichert werden. Bitte schreib an '
        . kontakt() . '.', false);
}
@chmod("$ordner/$id.json", 0600);
$limits[$ip_wert][] = $jetzt;
@file_put_contents($limit_datei, json_encode($limits), LOCK_EX);

// kurze Benachrichtigung (Antworten gehen direkt an den Kunden)
$zeilen = ["Neue Anfrage über " . ($_SERVER['HTTP_HOST'] ?? 'die Website'), "", "Name: $name", "E-Mail: $email",
           "Menge: " . ($menge ?: '–'), "Material/Farbe: " . ($material ?: '–'), "Lieferung: $liefer",
           "Link: " . ($link ?: '–'), "Datei: " . ($datei ? "{$datei['name']} (" . round($datei['groesse'] / 1048576, 1) . " MB)" : '–'),
           "", "Was soll gedruckt werden?", $wunsch, "",
           "Die Anfrage erscheint in wenigen Minuten auch in der 3D-Druck-Verwaltung (Aufträge → Angefragt)."];
$betreff = 'Neue Anfrage: ' . preg_replace('/[\r\n]+/', ' ', $name);
$absender = $firma !== '' ? mb_encode_mimeheader($firma, 'UTF-8') . " <$mail_an>" : $mail_an;
$kopf = "From: $absender\r\nReply-To: $email\r\nMIME-Version: 1.0\r\n"
      . "Content-Type: text/plain; charset=UTF-8\r\nContent-Transfer-Encoding: 8bit";
if ($mail_an !== '') @mail($mail_an, mb_encode_mimeheader($betreff, 'UTF-8'), implode("\n", $zeilen), $kopf, '-f' . $mail_an);

seite($danke[0], $danke[1], true);
