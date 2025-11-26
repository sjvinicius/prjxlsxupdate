<?php
require 'vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;

function safe($v) { return htmlspecialchars($v ?? '', ENT_QUOTES, 'UTF-8'); }
function tmp_path($name) { return sys_get_temp_dir() . DIRECTORY_SEPARATOR . basename($name); }
function storage_path($name = '') { return __DIR__ . DIRECTORY_SEPARATOR . 'storage' . ($name ? DIRECTORY_SEPARATOR . $name : ''); }

function loadConfig() {
    $dir = storage_path();
    if (!is_dir($dir)) mkdir($dir, 0775, true);
    $file = storage_path('config.json');
    if (!file_exists($file)) return [];
    $json = file_get_contents($file);
    $decoded = json_decode($json, true);
    return is_array($decoded) ? $decoded : [];
}

function saveConfig($cfg) {
    $dir = storage_path();
    if (!is_dir($dir)) mkdir($dir, 0775, true);
    $file = storage_path('config.json');
    file_put_contents($file, json_encode($cfg, JSON_PRETTY_PRINT|JSON_UNESCAPED_UNICODE));
}

if (isset($_POST["aplicar"])) {

    $tmp = $_POST["tmp"] ?? "";
    if (!$tmp || !file_exists(tmp_path($tmp))) die("Arquivo temporário não encontrado.");

    $spreadsheet = IOFactory::load(tmp_path($tmp));

    $configNew = [];

    foreach ($_POST["colunas"] as $coluna => $dados) {
        if (!isset($dados["usar"])) continue;

        $aba = $dados["aba"] ?? '';
        $prefixo = trim($dados["prefixo"] ?? '');
        $posicao = $dados["posicao"] ?? 'depois';
        $replace_de = trim($dados["replace_de"] ?? '');
        $replace_para = trim($dados["replace_para"] ?? '');

        if ($aba === '') continue;

        if (!isset($configNew[$aba])) $configNew[$aba] = [];
        $configNew[$aba][$coluna] = [
            'prefixo' => $prefixo,
            'posicao' => $posicao,
            'replace_de' => $replace_de,
            'replace_para' => $replace_para,
        ];

        $sheet = $spreadsheet->getSheetByName($aba);
        if (!$sheet) continue;
        $highestRow = $sheet->getHighestRow();

        for ($r = 2; $r <= $highestRow; $r++) {
            $cell = $sheet->getCell($coluna . $r);
            $val = (string) $cell->getValue();

            if ($replace_de !== '') {
                $val = str_replace($replace_de, $replace_para, $val);
            }

            if ($prefixo !== '') {
                if ($posicao === 'antes') {
                    if ($val === '' || strpos($val, $prefixo) !== 0) {
                        $val = $prefixo . $val;
                    }
                } else { 
                    if ($val === '' || !str_ends_with($val, $prefixo)) {
                        $val = $val . $prefixo;
                    }
                }
            }

            $cell->setValue($val);
        }
    }

    if (!empty($configNew)) {
        $saved = loadConfig();
        foreach ($configNew as $aba => $cols) {
            if (!isset($saved[$aba])) $saved[$aba] = [];

            foreach ($cols as $col => $colcfg) {
                $saved[$aba][$col] = $colcfg;
            }
        }
        saveConfig($saved);
    }

    IOFactory::createWriter($spreadsheet, "Xlsx")->save(tmp_path($tmp));

    header("Location: index.php?tmp=" . urlencode($tmp));
    exit;
}

if (isset($_POST["processar"])) {

    $tmp = $_POST["tmp"] ?? "";
    if (!$tmp || !file_exists(tmp_path($tmp))) die("Arquivo temporário não encontrado.");

    $spreadsheet = IOFactory::load(tmp_path($tmp));

    header("Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    header('Content-Disposition: attachment; filename="arquivo_atualizado.xlsx"');

    IOFactory::createWriter($spreadsheet, "Xlsx")->save("php://output");

    @unlink(tmp_path($tmp)); 
    exit;
}

if (isset($_FILES["arquivo"])) {

    if (!isset($_FILES['arquivo']['error']) || $_FILES['arquivo']['error'] !== UPLOAD_ERR_OK) {
        die("Erro no upload.");
    }

    $uniq = "xlsx_" . uniqid() . ".xlsx";
    $dest = tmp_path($uniq);

    if (!move_uploaded_file($_FILES["arquivo"]["tmp_name"], $dest)) {
        die("Falha ao salvar arquivo temporário.");
    }

    $configSaved = loadConfig();
    if (!empty($configSaved)) {
        try {
            $spreadsheet = IOFactory::load($dest);
            foreach ($configSaved as $abaName => $colsCfg) {
                $sheet = $spreadsheet->getSheetByName($abaName);
                if (!$sheet) continue;
                $highestRow = $sheet->getHighestRow();
                foreach ($colsCfg as $col => $colcfg) {
                    $prefixo = $colcfg['prefixo'] ?? '';
                    $posicao = $colcfg['posicao'] ?? 'depois';
                    $replace_de = $colcfg['replace_de'] ?? '';
                    $replace_para = $colcfg['replace_para'] ?? '';

                    for ($r = 2; $r <= $highestRow; $r++) {
                        $cell = $sheet->getCell($col . $r);
                        $val = (string) $cell->getValue();
                        if ($replace_de !== '') {
                            $val = str_replace($replace_de, $replace_para, $val);
                        }
                        if ($prefixo !== '') {
                            if ($posicao === 'antes') {
                                if ($val === '' || strpos($val, $prefixo) !== 0) $val = $prefixo . $val;
                            } else {
                                if ($val === '' || !str_ends_with($val, $prefixo)) $val = $val . $prefixo;
                            }
                        }
                        $cell->setValue($val);
                    }
                }
            }

            IOFactory::createWriter($spreadsheet, "Xlsx")->save($dest);
        } catch (Exception $e) {

            error_log("Erro reaplicando config: " . $e->getMessage());
        }
    }

    header("Location: index.php?tmp=" . urlencode($uniq));
    exit;
}

$tmp = $_GET["tmp"] ?? $_POST["tmp"] ?? null;
$abas = [];
$preview = null;
$cols = [];
$configSaved = loadConfig();

if ($tmp && file_exists(tmp_path($tmp))) {

    $spreadsheet = IOFactory::load(tmp_path($tmp));

    foreach ($spreadsheet->getWorksheetIterator() as $s) {
        $abas[] = $s->getTitle();
    }

    $abaIndex = intval($_POST["aba"] ?? 0);
    if ($abaIndex < 0 || $abaIndex >= count($abas)) $abaIndex = 0;

    $sheet = $spreadsheet->getSheet($abaIndex);

    $highestRow = min($sheet->getHighestRow(), 20);
    $highestCol = $sheet->getHighestColumn();

    $preview = [];
    for ($r = 1; $r <= $highestRow; $r++) {
        $preview[] = $sheet->rangeToArray("A$r:$highestCol$r", null, true, true, false)[0];
    }

    $cols = [];
    $col = 'A';
    while (true) {
        $cols[] = $col;
        if ($col === $highestCol) break;
        $col++;
    }

    $headers = $sheet->rangeToArray("A1:{$highestCol}1", null, true, true, false)[0];
}
?>
<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>Editor Excel — Auto-aplica configs</title>
<script src="https://cdn.tailwindcss.com"></script>
</head>
<body class="bg-gray-100">
<div class="max-w-6xl mx-auto mt-10 bg-white shadow p-8 rounded-xl">
  <h1 class="text-3xl font-bold mb-6 text-gray-800">Editor de Excel — Reaplica configurações</h1>

  <form method="POST" enctype="multipart/form-data" class="space-y-3">
    <label class="font-semibold text-gray-700">Selecione um arquivo Excel:</label>
    <input type="file" name="arquivo" required class="border p-2 rounded w-full" onchange="this.form.submit()">
    <p class="text-sm text-gray-500 mt-1">Ao enviar, caso exista configuração salva, ela será reaplicada automaticamente ao arquivo.</p>
  </form>

  <?php if ($preview): ?>
    <hr class="my-8">
    <form method="POST" class="space-y-3">
      <input type="hidden" name="tmp" value="<?= safe($tmp) ?>">
      <label class="font-semibold text-gray-700">Selecione a aba:</label>
      <select name="aba" class="border p-2 rounded w-full" onchange="this.form.submit()">
        <?php foreach ($abas as $i => $a): ?>
          <option value="<?= $i ?>" <?= $i == $abaIndex ? "selected" : "" ?>><?= safe($a) ?></option>
        <?php endforeach; ?>
      </select>
    </form>

    <hr class="my-6">
    <h2 class="text-xl font-bold text-gray-700 mb-3">Preview: <?= safe($abas[$abaIndex]) ?></h2>
    <div class="border rounded overflow-auto max-h-96">
      <table class="w-full text-sm">
        <?php foreach ($preview as $linha): ?>
          <tr class="border-b">
            <?php foreach ($linha as $c): ?>
              <td class="border p-2"><?= safe($c) ?></td>
            <?php endforeach; ?>
          </tr>
        <?php endforeach; ?>
      </table>
    </div>

    <hr class="my-8">
    <h3 class="text-lg font-bold mb-3">Colunas / Regras (por coluna)</h3>

    <form method="POST" class="space-y-6">
      <input type="hidden" name="tmp" value="<?= safe($tmp) ?>">

      <div class="grid grid-cols-3 gap-4">
        <?php foreach ($cols as $col): 
        
            $savedRule = $configSaved[$abas[$abaIndex]][$col] ?? null;
            $savedPrefix = $savedRule['prefixo'] ?? '';
            $savedPos = $savedRule['posicao'] ?? 'depois';
            $savedReplaceDe = $savedRule['replace_de'] ?? '';
            $savedReplacePara = $savedRule['replace_para'] ?? '';
        ?>
          <div class="border p-4 rounded-lg shadow-sm">
            <label class="flex items-center gap-2">
              <input type="checkbox" name="colunas[<?= $col ?>][usar]" class="w-4 h-4" <?= $savedRule ? 'checked' : '' ?>>
              <span class="font-semibold"><?= $col ?> — <?= safe($headers[array_search($col, $cols)] ?? '') ?></span>
            </label>

            <input type="hidden" name="colunas[<?= $col ?>][aba]" value="<?= safe($abas[$abaIndex]) ?>">

            <label class="block text-gray-600 mt-2 text-sm font-semibold">Termo:</label>
            <input type="text" name="colunas[<?= $col ?>][prefixo]" placeholder="Ex: X-, OK-, FLAG_" value="<?= safe($savedPrefix) ?>" class="border p-2 rounded w-full text-sm">

            <div class="mt-2">
              <label class="text-gray-600 text-sm">Aplicar termo:</label>
              <select name="colunas[<?= $col ?>][posicao]" class="border p-1 rounded w-full text-sm">
                <option value="antes" <?= $savedPos === 'antes' ? 'selected' : '' ?>>Antes</option>
                <option value="depois" <?= $savedPos === 'depois' ? 'selected' : '' ?>>Depois</option>
              </select>
            </div>

            <div class="mt-3">
              <label class="text-gray-600 text-sm font-semibold">Substituir texto</label>
              <input type="text" name="colunas[<?= $col ?>][replace_de]" placeholder="Procurar…" value="<?= safe($savedReplaceDe) ?>" class="border p-2 rounded w-full text-sm mt-1">
              <input type="text" name="colunas[<?= $col ?>][replace_para]" placeholder="Substituir por…" value="<?= safe($savedReplacePara) ?>" class="border p-2 rounded w-full text-sm mt-1">
            </div>
          </div>
        <?php endforeach; ?>
      </div>

      <div class="flex gap-4">
        <button type="submit" name="aplicar" class="bg-blue-600 text-white px-6 py-3 rounded-lg hover:bg-blue-700">Aplicar alterações nesta aba (salvar configuração)</button>

        <button type="submit" name="processar" class="bg-green-600 text-white px-6 py-3 rounded-lg hover:bg-green-700">Processar & Baixar Excel Final</button>
      </div>
    </form>

  <?php endif; ?>

  <div class="mt-6 text-sm text-gray-500">
    Observações:
    <ul class="list-disc ml-6 mt-2">
      <li>As regras aplicadas são salvas em <code>storage/config.json</code> e reaplicadas automaticamente ao enviar um novo arquivo.</li>
      <li>O arquivo temporário é salvo no diretório temporário do sistema.</li>
    </ul>
  </div>

</div>
</body>
</html>
