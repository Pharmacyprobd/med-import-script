<?php

require 'vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;
use Dotenv\Dotenv;

// Load .env
$dotenv = Dotenv::createImmutable(__DIR__);
$dotenv->load();

// DB credentials from .env
$host = $_ENV['DB_HOST'];
$db   = $_ENV['DB_DATABASE'];
$user = $_ENV['DB_USERNAME'];
$pass = $_ENV['DB_PASSWORD'];
$charset = 'utf8mb4';

try {
    $pdo = new PDO("mysql:host=$host;dbname=$db;charset=utf8mb4", $user, $pass);
    $pdo->setAttribute(PDO::ATTR_ERRMODE, PDO::ERRMODE_EXCEPTION);
} catch (PDOException $e) {
    die("DB Connection failed: " . $e->getMessage());
}

// Load Excel
$excelFile = 'medicine_data.xlsx';
$spreadsheet = IOFactory::load($excelFile);
$sheet = $spreadsheet->getActiveSheet();
$rows = $sheet->toArray(null, true, true, true);

// Extract headers
$headers = array_map(
    fn($v) => strtolower(trim($v)), array_values($rows[1])
);
$columnIndexMap = array_flip(range('A', Coordinate::stringFromColumnIndex(count($headers))));

// Ensure 'id' column exists
if (!in_array('id', $headers)) {
    $headers[] = 'id';
    $sheet->setCellValueByColumnAndRow(count($headers), 1, 'id');
}
$idColumnIndex = array_search('id', $headers) + 1;

// Define mapping
$map = [
    'essentials' => ['indications', 'interaction', 'contraindications', 'side_effects'],
    'dosage_and_administration' => ['dosage', 'administration'],
    'description' => [
        'pregnancy_cat',
        'precautions',
        'overdose_effects',
        'drug_classes',
        'storage_conditions', 
        'composition', 
        'mode_of_action', 
        'reconstitution'
    ]
];

// Prepare SQL
$stmt = $pdo->prepare("
    INSERT INTO generics 
    (name, essentials, dosage_and_administration, description, created_at, updated_at)
    VALUES (:name, :essentials, :dosage, :description, NOW(), NOW())
");

// Process data rows
$rowNum = 2;
foreach ($rows as $rowIndex => $row) {
    if ($rowIndex === 1) continue;

    $rowData = array_values($row);
    $assoc = array_combine($headers, $rowData + array_fill(0, count($headers), null));
    $name = trim($assoc['generic'] ?? '');

    if ($name === '') continue;

    $essentials = buildHtmlSection($assoc, $map['essentials']);
    $dosage = buildHtmlSection($assoc, $map['dosage_and_administration']);
    $description = buildHtmlSection($assoc, $map['description']);

    $stmt->execute([
        ':name' => $name,
        ':essentials' => $essentials,
        ':dosage' => $dosage,
        ':description' => $description,
    ]);

    $insertedId = $pdo->lastInsertId();

    // Update Excel cell with ID
    $sheet->setCellValueByColumnAndRow($idColumnIndex, $rowNum, $insertedId);
    $rowNum++;
}

// Save updated Excel with IDs
$newFile = 'generics_with_ids.xlsx';
$writer = IOFactory::createWriter($spreadsheet, 'Xlsx');
$writer->save($newFile);

echo "✅ Import completed. Updated file saved as '{$newFile}'.\n";

// Helper
function buildHtmlSection(array $row, array $fields): string
{
    $html = "";
    foreach ($fields as $field) {
        if (!empty($row[$field])) {
            $title = ucwords(str_replace('_', ' ', $field));
            $content = nl2br(trim($row[$field]));
            $html .= "<h3>{$title}</h3>\n<p>{$content}</p>\n\n";
        }
    }
    return $html;
}