<?php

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

$dsn = "mysql:host=$host;dbname=$db;charset=$charset";

$options = [
    PDO::ATTR_ERRMODE            => PDO::ERRMODE_EXCEPTION,
    PDO::ATTR_DEFAULT_FETCH_MODE => PDO::FETCH_ASSOC,
];

try {
    $pdo = new PDO($dsn, $user, $pass, $options);
} catch (\PDOException $e) {
    die("Connection failed: " . $e->getMessage());
}

$inputFile = 'manufacturer.csv';
$outputFile = 'manufacturer_mapped.csv';

$rows = array_map('str_getcsv', file($inputFile));
$header = array_shift($rows);

$outputHandle = fopen($outputFile, 'w');
fputcsv($outputHandle, array_merge($header, ['inserted_id']));

foreach ($rows as $row) {
    $name = trim($row[1] ?? '');
    $slug = trim($row[2] ?? '');

    if ($name === '' || $slug === '') {
        continue;
    }

    $random = substr(str_shuffle('abcdefghijklmnopqrstuvwxyz0123456789'), 0, 2);
    $newSlug = $slug . '-' . $random;
    $metaTitle = str_replace(' ', '_', $name);

    $stmt = $pdo->prepare("INSERT INTO brands (name, slug, meta_title) VALUES (?, ?, ?)");
    $stmt->execute([$name, $newSlug, $metaTitle]);

    $insertedId = $pdo->lastInsertId();
    fputcsv($outputHandle, array_merge($row, [$insertedId]));
}

fclose($outputHandle);
echo "Brand import done using PDO.\n";