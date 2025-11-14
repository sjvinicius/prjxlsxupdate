<?php
require 'vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;

function safe($v)
{
    return htmlspecialchars($v ?? '', ENT_QUOTES, 'UTF-8');
}
function tmp_path($name)
{
    return sys_get_temp_dir() . "/" . basename($name);
}

if (isset($_POST["processar"])) {

    $tmp = $_POST["tmp"] ?? "";
    if (!$tmp || !file_exists(tmp_path($tmp)))
        die("Arquivo temporário não encontrado.");

    $spreadsheet = IOFactory::load(tmp_path($tmp));

    foreach ($_POST["colunas"] as $coluna => $dados) {
        if (!isset($dados["usar"]))
            continue;

        $prefixo = trim($dados["prefixo"]);
        $aba = $dados["aba"];

        $sheet = $spreadsheet->getSheetByName($aba);
        if (!$sheet)
            continue;

        $highestRow = $sheet->getHighestRow();

        for ($r = 2; $r <= $highestRow; $r++) {
            $cell = $sheet->getCell($coluna . $r);
            $val = $cell->getValue();

            if ($val !== null && $val !== "" && strpos((string) $val, $prefixo) !== 0) {
                $cell->setValue((string) $val . $prefixo);
            }
        }
    }

    header("Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    header('Content-Disposition: attachment; filename="arquivo_atualizado.xlsx"');

    $_POST["tmp"] = null;
    IOFactory::createWriter($spreadsheet, "Xlsx")->save("php://output");
    header("Location: index.php");

    @unlink(tmp_path($tmp));
    exit;
}

if (isset($_FILES["arquivo"])) {

    $uniq = "xlsx_" . uniqid() . ".xlsx";
    $dest = tmp_path($uniq);

    move_uploaded_file($_FILES["arquivo"]["tmp_name"], $dest);

    header("Location: index.php?tmp=" . urlencode($uniq));
    exit;
}

$tmp = $_GET["tmp"] ?? $_POST["tmp"] ?? null;
$abas = [];
$preview = null;
$cols = [];

if ($tmp && file_exists(tmp_path($tmp))) {

    $spreadsheet = IOFactory::load(tmp_path($tmp));

    foreach ($spreadsheet->getWorksheetIterator() as $s) {
        $abas[] = $s->getTitle();
    }

    $abaIndex = intval($_POST["aba"] ?? 0);
    if ($abaIndex < 0 || $abaIndex >= count($abas))
        $abaIndex = 0;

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
        if ($col === $highestCol)
            break;
        $col++;
    }
    $headers = $sheet->rangeToArray("A1:{$highestCol}1", null, true, true, false)[0];

}
?>
<!DOCTYPE html>
<html lang="pt-BR">

<head>
    <meta charset="UTF-8">
    <script src="https://cdn.tailwindcss.com"></script>
    <title>Editor Excel</title>
</head>

<body class="bg-gray-100">

    <div class="max-w-5xl mx-auto mt-10 bg-white shadow p-8 rounded-xl">

        <h1 class="text-3xl font-bold mb-6 text-gray-800">Editor de Excel</h1>

        <form method="POST" enctype="multipart/form-data" class="space-y-3">
            <label class="font-semibold text-gray-700">Selecione um arquivo Excel:</label>
            <input type="file" name="arquivo" required class="border p-2 rounded w-full" onchange="this.form.submit()">
            <button class="bg-blue-600 text-white px-6 py-2 rounded hover:bg-blue-700">
                Carregar
            </button>
        </form>

        <?php if ($preview): ?>

            <hr class="my-8">

            <form method="POST" class="space-y-3">
                <input type="hidden" name="tmp" value="<?= safe($tmp) ?>">

                <label class="font-semibold text-gray-700">Selecione a aba:</label>
                <select name="aba" class="border p-2 rounded w-full" onchange="this.form.submit()">
                    <?php foreach ($abas as $i => $a): ?>
                        <option value="<?= $i ?>" <?= $i == $abaIndex ? "selected" : "" ?>>
                            <?= safe($a) ?>
                        </option>
                    <?php endforeach; ?>
                </select>
            </form>

            <hr class="my-8">

            <h2 class="text-xl font-bold text-gray-700 mb-3">Preview da aba</h2>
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

            <h2 class="text-xl font-bold text-gray-700 mb-4">Selecione colunas e prefixos</h2>

            <form method="POST" class="space-y-6">
                <input type="hidden" name="tmp" value="<?= safe($tmp) ?>">
                <input type="hidden" name="processar" value="1">

                <div class="grid grid-cols-3 gap-4">

                    <?php foreach ($cols as $col): ?>
                        <div class="border p-4 rounded-lg shadow-sm">
                            <label class="flex items-center gap-2">
                                <input type="checkbox" name="colunas[<?= $col ?>][usar]" class="w-4 h-4">
                                <span class="font-semibold">
                                    <?= $col ?> — <?= safe($headers[array_search($col, $cols)] ?? "") ?>
                                </span>
                            </label>

                            <input type="hidden" name="colunas[<?= $col ?>][aba]" value="<?= safe($abas[$abaIndex]) ?>">

                            <label class="block text-gray-600 mt-2 text-sm">Pósfixo para esta coluna:</label>
                            <input type="text" name="colunas[<?= $col ?>][prefixo]" placeholder="Ex: X-, OK-, FLAG_"
                                class="border p-2 rounded w-full text-sm">

                        </div>
                    <?php endforeach; ?>

                </div>

                <button class="bg-green-600 text-white px-6 py-3 rounded-lg hover:bg-green-700"
                    onclick="setTimeout(() => { history.replaceState(null, '', 'index.php');window.location.reload() }, 1000)">
                    Processar & Baixar Excel
                </button>

            </form>

        <?php endif; ?>

    </div>
</body>

</html>