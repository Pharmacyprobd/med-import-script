<?php

require 'vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\IOFactory;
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
} catch (PDOException $e) {
    die("DB Connection failed: " . $e->getMessage());
}

// Load CSV into array
function loadCsvToArray($filename)
{
    $rows = [];
    if (($handle = fopen($filename, "r")) !== false) {
        $header = fgetcsv($handle);
        while (($data = fgetcsv($handle)) !== false) {
            $rows[] = array_combine($header, $data);
        }
        fclose($handle);
    }
    return $rows;
}

$generics = loadCsvToArray(__DIR__ . '/exported_generics.csv');
$brands   = loadCsvToArray(__DIR__ . '/exported_brands.csv');

// LIKE search in array
function findBestMatchId($input, $list)
{
    $input = strtolower(trim($input));
    $bestMatch = null;
    $longest = 0;

    foreach ($list as $item) {
        if (!isset($item['name'], $item['id'])) continue;

        $candidate = strtolower(trim($item['name']));

        if (strpos($input, $candidate) !== false && strlen($candidate) > $longest) {
            $bestMatch = $item['id'];
            $longest = strlen($candidate);
        }
    }

    return $bestMatch;
}

// Read Excel
$spreadsheet = IOFactory::load(__DIR__ . '/Medicine_List_Bappy.xlsx');
$sheet = $spreadsheet->getActiveSheet();
$rows = $sheet->toArray(null, true, true, true);

// Headers
$headers = array_map('trim', $rows[1]);
unset($rows[1]);

foreach ($rows as $row) {
    $data = array_combine($headers, $row);

    $name           = trim($data['name']);

    $strength       = trim($data['Strength']);
    $slug           = trim($data['slug']);
    $meta_title     = trim($data['meta_title']);
    $meta_desc      = trim($data['meta_description']);
    $discount       = trim($data['discount']) ?: 0;
    $discount_type  = trim($data['discount_type']);
    $min_qty        = trim($data['Min Purchase Qty']) ?: 1;
    $stock          = trim($data['current_stock']) ?: 0;
    $unit = ucfirst(trim($data['unit'] ?? ''));

    $unit_price_raw = trim($data['unit_price']);
    $unit_price = $unit_price_raw ? round(floatval(str_replace(',', '', $unit_price_raw)), 2) : 0.00;

    $generic_name           = trim($data['generic_id']);
    $brand_name           = trim($data['brand_id']);

    $generic_id     = findBestMatchId($generic_name, $generics);
    $brand_id       = findBestMatchId($brand_name, $brands);

    $category_id    = 1;
    $user_id        = 12;
    $thumbnail_image_id_default = $meta_image =  870;
    $choice_options = $attributes = $colors = '[]';
    $cash_on_delivery = true;
    $low_stock_quantity = 10;



    // Insert into products
    $stmt = $pdo->prepare("
        INSERT INTO products (
            name, 
            generic_id, 
            strength, 
            category_id,
            user_id, 
            brand_id,
            discount,
             discount_type,
             meta_img, 
             meta_title, 
             meta_description,
            min_qty,
            slug, 
            current_stock,
            unit,
            unit_price,
            thumbnail_img,
            photos
            choice_options,
            attributes,colors, 
            cash_on_delivery,
            low_stock_quantity
        ) VALUES (
            :name, :generic_id, :strength, :category_id, :user_id, :brand_id,
            :discount, :discount_type, :meta_img, :meta_title, :meta_description,
            :min_qty, :slug, :current_stock,:unit,:unit_price, :thumbnail_img, :photos,
            :choice_options, :attributes, :colors, :cash_on_delivery, :low_stock_quantity
        )
    ");

    $stmt->execute([
        'name'            => $name,
        'generic_id'      => $generic_id,
        'strength'        => $strength,
        'category_id'     => $category_id,
        'user_id'         => $user_id,
        'brand_id'        => $brand_id,
        'discount'        => $discount,
        'discount_type'   => $discount_type,
        'meta_img' => $meta_image,
        'meta_title'      => $meta_title,
        'meta_description' => $meta_desc,
        'min_qty'         => $min_qty,
        'slug'            => $slug,
        'current_stock'   => $stock,
        'unit' => $unit,
        'unit_price'   => $unit_price,
        'thumbnail_img' => $thumbnail_image_id_default,
        'photos' => $thumbnail_image_id_default,
        'choice_options' => $choice_options,
        'attributes' => $attributes,
        'colors' => $colors,
        'cash_on_delivery' => true,
        'low_stock_quantity' => $low_stock_quantity
    ]);

    $product_id = $pdo->lastInsertId();

    // Insert into product_categories
    $pdo->prepare("
        INSERT INTO product_categories (product_id, category_id)
        VALUES (:product_id, :category_id)
    ")->execute([
        'product_id'  => $product_id,
        'category_id' => $category_id,
    ]);

    echo "✅ Imported: {$name} (ID: {$product_id})\n";
}

echo "🎉 Import complete.\n";
