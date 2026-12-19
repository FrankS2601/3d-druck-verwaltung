<?php
/* Galerie: das Programm (3D-Druck-Verwaltung) lädt hier freigegebene Auftragsfotos hoch.
   Nur mit dem geheimen Schlüssel aus anfragen/konfig.php nutzbar. Die Fotos liegen öffentlich in galerie/,
   die Liste in galerie/galerie.json – die eigene Seite liest sie (siehe beispiel.html). */
declare(strict_types=1);
date_default_timezone_set('Europe/Berlin');
header('Cache-Control: no-store');
header('X-Robots-Tag: noindex');

$ordner = __DIR__ . '/galerie';
$liste_datei = "$ordner/galerie.json";
function antwort(int $code, array $daten): void {
    http_response_code($code);
    header('Content-Type: application/json; charset=utf-8');
    echo json_encode($daten, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES);
    exit;
}
if (($_SERVER['REQUEST_METHOD'] ?? '') !== 'POST') { antwort(405, ['fehler' => 'nur POST']); }
$k = is_file(__DIR__ . '/anfragen/konfig.php') ? (include __DIR__ . '/anfragen/konfig.php') : null;
if (!is_array($k) || empty($k['token_hash'])) { antwort(503, ['fehler' => 'Zugangsdatei anfragen/konfig.php fehlt']); }
$token = is_string($_POST['token'] ?? null) ? $_POST['token'] : '';
if ($token === '' || !hash_equals((string)$k['token_hash'], hash('sha256', $token))) {
    sleep(2);
    antwort(403, ['fehler' => 'Schlüssel falsch']);
}
if (!is_dir($ordner) && !mkdir($ordner, 0755, true)) { antwort(500, ['fehler' => 'Ordner galerie fehlt']); }

function lesen(string $f): array {
    $d = is_file($f) ? json_decode((string)file_get_contents($f), true) : [];
    return is_array($d) ? array_values(array_filter($d, 'is_array')) : [];
}
function schreiben(string $f, array $liste): void {
    usort($liste, fn($a, $b) => ($a['pos'] ?? 0) <=> ($b['pos'] ?? 0));
    $tmp = "$f.tmp";
    file_put_contents($tmp, json_encode(array_values($liste), JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES | JSON_PRETTY_PRINT), LOCK_EX);
    rename($tmp, $f);
}
function text(string $k, int $max): string {
    $v = is_string($_POST[$k] ?? null) ? $_POST[$k] : '';
    $v = trim(preg_replace('/\s+/u', ' ', strip_tags($v)) ?? '');
    return mb_substr($v, 0, $max);
}

$aktion = (string)($_POST['aktion'] ?? 'liste');
$id = (string)($_POST['id'] ?? '');
if ($id !== '' && !preg_match('/^\d{1,10}$/', $id)) { antwort(400, ['fehler' => 'ungültige ID']); }
$liste = lesen($liste_datei);

if ($aktion === 'liste') {
    antwort(200, ['ok' => true, 'version' => 1, 'bilder' => array_map(fn($b) => ['id' => $b['id'], 'stand' => $b['stand'] ?? ''], $liste)]);
}
if ($aktion === 'hochladen' && $id !== '') {
    $f = $_FILES['bild'] ?? null;
    if (!is_array($f) || ($f['error'] ?? 1) !== UPLOAD_ERR_OK) { antwort(400, ['fehler' => 'kein Bild empfangen']); }
    if ($f['size'] > 4 * 1024 * 1024) { antwort(413, ['fehler' => 'Bild zu groß']); }
    $info = @getimagesize($f['tmp_name']);
    if (!$info || $info[2] !== IMAGETYPE_JPEG) { antwort(415, ['fehler' => 'nur JPEG']); }
    if (count(array_filter($liste, fn($b) => (string)$b['id'] !== $id)) >= 30) { antwort(409, ['fehler' => 'höchstens 30 Fotos']); }
    $stand = preg_replace('/[^0-9a-f]/', '', (string)($_POST['stand'] ?? '')) ?: (string)time();
    if (!move_uploaded_file($f['tmp_name'], "$ordner/$id.jpg")) { antwort(500, ['fehler' => 'Speichern fehlgeschlagen']); }
    @chmod("$ordner/$id.jpg", 0644);
    $liste = array_values(array_filter($liste, fn($b) => (string)$b['id'] !== $id));
    $liste[] = ['id' => $id, 'stand' => substr($stand, 0, 32), 'titel' => text('titel', 80), 'material' => text('material', 60),
                'pos' => (int)($_POST['pos'] ?? 0), 'breite' => $info[0], 'hoehe' => $info[1]];
    schreiben($liste_datei, $liste);
    antwort(200, ['ok' => true]);
}
if ($aktion === 'loeschen' && $id !== '') {
    @unlink("$ordner/$id.jpg");
    schreiben($liste_datei, array_values(array_filter($liste, fn($b) => (string)$b['id'] !== $id)));
    antwort(200, ['ok' => true]);
}
antwort(400, ['fehler' => 'unbekannte Aktion']);
