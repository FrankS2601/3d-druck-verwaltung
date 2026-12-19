<?php
/* Abholstelle für das Programm (3D-Druck-Verwaltung).
   Nur mit dem geheimen Schlüssel aus anfragen/konfig.php nutzbar; diese Datei erzeugt das Programm
   (Einstellungen → Anfragen von der Website → „Zugangsdatei herunterladen“). */
declare(strict_types=1);
date_default_timezone_set('Europe/Berlin');
header('Cache-Control: no-store');
header('X-Robots-Tag: noindex');

$ordner = __DIR__ . '/anfragen';
function antwort(int $code, array $daten): void {
    http_response_code($code);
    header('Content-Type: application/json; charset=utf-8');
    echo json_encode($daten, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES);
    exit;
}
if (($_SERVER['REQUEST_METHOD'] ?? '') !== 'POST') { antwort(405, ['fehler' => 'nur POST']); }
$k = is_file("$ordner/konfig.php") ? (include "$ordner/konfig.php") : null;
if (!is_array($k) || empty($k['token_hash'])) { antwort(503, ['fehler' => 'Zugangsdatei anfragen/konfig.php fehlt']); }
$token = is_string($_POST['token'] ?? null) ? $_POST['token'] : '';
if ($token === '' || !hash_equals((string)$k['token_hash'], hash('sha256', $token))) {
    sleep(2);
    antwort(403, ['fehler' => 'Schlüssel falsch']);
}
$aktion = (string)($_POST['aktion'] ?? 'liste');
$id = (string)($_POST['id'] ?? '');
if ($id !== '' && !preg_match('/^\d{8}-\d{6}-[0-9a-f]{8}$/', $id)) { antwort(400, ['fehler' => 'ungültige ID']); }

if ($aktion === 'liste') {
    $liste = [];
    foreach (glob("$ordner/*.json") ?: [] as $datei) {
        if (basename($datei) === 'limit.json') { continue; }
        $a = json_decode((string)file_get_contents($datei), true);
        if (is_array($a) && isset($a['id'])) { $liste[] = $a; }
    }
    usort($liste, fn($a, $b) => strcmp($a['id'], $b['id']));
    antwort(200, ['ok' => true, 'version' => 1, 'anfragen' => $liste]);
}
if ($aktion === 'datei' && $id !== '') {
    $p = "$ordner/$id.datei";
    if (!is_file($p)) { antwort(404, ['fehler' => 'keine Datei']); }
    header('Content-Type: application/octet-stream');
    header('Content-Length: ' . filesize($p));
    readfile($p);
    exit;
}
if ($aktion === 'quittung' && $id !== '') {
    @unlink("$ordner/$id.json");
    @unlink("$ordner/$id.datei");
    antwort(200, ['ok' => true]);
}
if ($aktion === 'test') { antwort(200, ['ok' => true, 'version' => 1, 'php' => PHP_VERSION]); }
antwort(400, ['fehler' => 'unbekannte Aktion']);
