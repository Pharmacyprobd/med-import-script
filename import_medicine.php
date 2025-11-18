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
function makeSlug($text)
{
    // Transliterate and lower case
    $slug = iconv('UTF-8', 'ASCII//TRANSLIT', $text);
    $slug = strtolower($slug);

    // Replace non-alphanumeric characters with hyphens
    $slug = preg_replace('/[^a-z0-9]+/i', '-', $slug);

    // Trim extra hyphens
    return trim($slug, '-');
}

/**
 * Append a short, non-numeric, alphanumeric suffix for uniqueness
 */
function addSlugSuffix($slug)
{
    // Generate a short alphanumeric hash (3 chars)
    $hash = substr(base_convert(md5($slug . microtime(true)), 16, 36), 0, 3);

    return "{$slug}-{$hash}";
}
function fixEncoding($text)
{
    // If the string contains those "mojibake" patterns like Ã¢â‚¬
    if (preg_match('/Ã.|â./u', $text)) {
        // Decode once: treat current bytes as Windows-1252 and convert to UTF-8
        $text = mb_convert_encoding($text, 'Windows-1252', 'UTF-8');
        $text = mb_convert_encoding($text, 'UTF-8', 'Windows-1252');
    }

    // Cleanup any leftover corrupted symbols
    $map = [
        'â€™' => '’', 'â€˜' => '‘',
        'â€œ' => '“', 'â€�' => '”',
        'â€“' => '–', 'â€”' => '—',
        'Â'  => ''
    ];

    return strtr($text, $map);
}


// Read Excel
$spreadsheet = IOFactory::load(__DIR__ . '/Medicine_List_Bappy_Novemeber.xlsx');
$sheet = $spreadsheet->getActiveSheet();
$rows = $sheet->toArray(null, true, true, true);

// Headers
$headers = array_map('trim', $rows[1]);
unset($rows[1]);
$brand_missing_arr =  $generic_missing_arr = $newlyCreatedGenIDs =  [] ;
foreach ($rows as $key => $row) {
    $data = array_combine($headers, $row);
     $data['discount_type'] =  'amount';
     $data['discount'] = 0.00;
     $data['unit'] = 'pc';
     $data['unit_price'] = $data['price'];

     $data['meta_title'] = $data['meta_description'] = $name;

    $name           = trim($data['name']);

    $strength       = trim($data['strength']);
    $slug           = addSlugSuffix(makeSlug($name));
    $meta_title     = $data['meta_title'];
    $meta_desc      = $data['meta_description'];
    $discount       = trim($data['discount']) ?: 0;
    $discount_type  = trim($data['discount_type']);
    $min_qty        = trim($data['Min Purchase Qty']) ?: 1;
    $stock          = trim($data['current_stock']) ?: 0;
    $unit           = (trim($data['unit'] ?? ''));

    $unit_price_raw = trim($data['unit_price']);
    $unit_price = $unit_price_raw ? round(floatval(str_replace(',', '', $unit_price_raw)), 2) : 0.00;

    $generic_name          = fixEncoding(trim($data['generic_id']));
    $brand_name           = fixEncoding(trim($data['brand_id']));

    $generic_id     = findBestMatchId($generic_name, $generics);
    $brand_id       = findBestMatchId($brand_name, $brands);
    if(!isset($brand_id) || is_null($brand_id)){
      $brand_missing_arr[] = $brand_name;
    }
    
   if (!$generic_id && isset($genericCache[strtolower($generic_name)])) {
        $generic_id = $genericCache[strtolower($generic_name)];
    }

    // 3️⃣ If still not found → insert new generic and cache it
    if (!$generic_id) {
        $stmtGenInsert = $pdo->prepare("INSERT INTO generics (name) VALUES (:name)");
        $stmtGenInsert->execute([':name' => $generic_name]);
        $insertedGenericId = $pdo->lastInsertId();

        $generic_missing_arr[] = $generic_name;
        $newlyCreatedGenIDs[]  = $insertedGenericId;

        // 🧠 Store in cache for later reuse
        $genericCache[strtolower($generic_name)] = $insertedGenericId;
        $generic_id = $insertedGenericId;
    }
    

    $category_id    = 1;
    $user_id        = 12;
    $thumbnail_image_id_default = $meta_image =  870;
    $choice_options = $attributes = $colors = '[]';
    $cash_on_delivery = true;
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
            choice_options,
            attributes,colors, 
            cash_on_delivery
        ) VALUES (
            :name, :generic_id, :strength, :category_id, :user_id, :brand_id,
            :discount, :discount_type, :meta_img, :meta_title, :meta_description,
            :min_qty, :slug, :current_stock,:unit,:unit_price, :thumbnail_img,
            :choice_options, :attributes, :colors, :cash_on_delivery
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
        'choice_options' => $choice_options,
        'attributes' => $attributes,
        'colors' => $colors,
        'cash_on_delivery' => true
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

    echo $key.": ✅ Imported: {$name} (ID: {$product_id})\n";
}

$uniques_missing_generics = array_unique($generic_missing_arr);
$uniques_missing_brands = array_unique($brand_missing_arr);

echo 'missing brands are'.PHP_EOL;
echo json_encode($uniques_missing_brands, JSON_PRETTY_PRINT).PHP_EOL;


echo 'missing generics are'.PHP_EOL;
echo json_encode($uniques_missing_generics, JSON_PRETTY_PRINT).PHP_EOL;

echo 'newly created  generics are'.PHP_EOL;
echo json_encode($newlyCreatedGenIDs, JSON_PRETTY_PRINT).PHP_EOL;




echo 'Total Affecting Products For Missing brands are: '.count($brand_missing_arr).PHP_EOL;
echo 'Total Missing brands are: '.count($uniques_missing_brands).PHP_EOL;

echo 'Total Affecting Products For Missing  genreics are: '.count($generic_missing_arr).PHP_EOL;
echo 'Total Missing genreics are: '.count($uniques_missing_generics).PHP_EOL;



echo " 🎉 Import complete. : \n";
