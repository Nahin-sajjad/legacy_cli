<?php
// Show all errors while debugging
error_reporting(E_ALL);
ini_set("display_errors", 1);
ini_set("memory_limit", "512M");

// Root results folder
$root = realpath($_SERVER["DOCUMENT_ROOT"]) . "/results/";

// Require composer autoload for mPDF
require_once realpath($_SERVER["DOCUMENT_ROOT"]) . '/classes/mpdf/vendor/autoload.php';

use Mpdf\Mpdf;

// Optional helper (you had it originally)
function generateRandomString($length = 32) {
    $characters = '0123456789abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ';
    $charactersLength = strlen($characters);
    $randomString = '';
    for ($i = 0; $i < $length; $i++) {
        $randomString .= $characters[rand(0, $charactersLength - 1)];
    }
    return $randomString;
}

// ---------- INPUTS ----------

$ID         = isset($_GET["ID"]) ? htmlspecialchars($_GET["ID"]) : '';
$pdfToken   = isset($_GET["pdfToken"]) ? htmlspecialchars($_GET["pdfToken"]) : '';
$groupCode  = isset($_GET["gc"]) ? $_GET["gc"] : '';
$pdfJob     = isset($_GET["pdfJob"]) ? $_GET["pdfJob"] : '';
$lastName   = isset($_GET["lastName"]) ? $_GET["lastName"] : '';
$lblVersion = isset($_GET["lbl"]) ? $_GET["lbl"] : '';
$currentJob = isset($_GET["currentJob"]) ? $_GET["currentJob"] : '';
$batchTotal = isset($_GET["batchTotal"]) ? $_GET["batchTotal"] : '';

$routineRaw = $_GET["routineState"] ?? '0';

// Make sure routineState is numeric to avoid PHP 8 TypeError
if (!is_numeric($routineRaw)) {
    $routineRaw = '0';
}
$routineState = (float)$routineRaw;
$routineState += 0.66;   // SAFE now

$progressCookie = 'routineState' . $pdfToken;
$pdfTokenCookie = 'pdfToken' . $pdfToken;

// Default redirect URL (in case switch falls through)
$redirectUrl = "../tools/pdfManager4.asp?gc=" . urlencode($groupCode);
$redirectUrl .= "&routineState=" . urlencode($routineState);
$redirectUrl .= "&pdfToken=" . urlencode($pdfToken);

// ---------- MAIN LOGIC ----------

try {

    switch ($pdfJob) {

        case "single":
            // Ensure directory exists
            $pdfDir = $root . 'pdf/single/' . $pdfToken;
            if (!file_exists($pdfDir)) {
                if (!mkdir($pdfDir, 0777, true) && !is_dir($pdfDir)) {
                    throw new Exception("Failed to create directory: " . $pdfDir);
                }
            }

            $html_file = "../results/html/output_" . $ID . '_' . $pdfToken . ".html";

            if (!file_exists($html_file)) {
                throw new Exception("HTML file not found: " . $html_file);
            }

            $html = file_get_contents($html_file);

            // mPDF via Composer
            $mpdf = new Mpdf();
            $mpdf->debug = true;
            $mpdf->allow_output_buffering = true;
            $mpdf->showImageErrors = true;
            $mpdf->autoScriptToLang = true;
            $mpdf->autoLangToFont = true;

            $mpdf->WriteHTML($html);
            $mpdf->Output($pdfDir . '/' . $ID . '.pdf', 'F');

            setcookie($pdfTokenCookie, $pdfToken, time() + (86400 * 30), "/"); // 30 days

            $redirectUrl  = "../tools/pdfManager4.asp?gc=" . urlencode($groupCode);
            $redirectUrl .= "&routineState=" . urlencode($routineState);
            $redirectUrl .= "&pdfToken=" . urlencode($pdfToken);
            $redirectUrl .= "&pdfJob=singleDone";
            $redirectUrl .= "&ID=" . urlencode($ID);
            break;

        case "batch":
            $html_file = "../results/pdf/groups/" . $groupCode . '/' . $pdfToken . '/' . $ID . ".html";

            if (!file_exists($html_file)) {
                throw new Exception("HTML file not found: " . $html_file);
            }

            $html = file_get_contents($html_file);

            // Ensure group dir exists
            $pdfDir = $root . 'pdf/groups/' . $groupCode . '/' . $pdfToken;
            if (!file_exists($pdfDir)) {
                if (!mkdir($pdfDir, 0777, true) && !is_dir($pdfDir)) {
                    throw new Exception("Failed to create directory: " . $pdfDir);
                }
            }

            $mpdf = new Mpdf();
            $mpdf->debug = true;
            $mpdf->allow_output_buffering = true;
            $mpdf->showImageErrors = true;
            $mpdf->autoScriptToLang = true;
            $mpdf->autoLangToFont = true;

            $mpdf->WriteHTML($html);

            $pdfFileName = $lblVersion . '_' . $lastName . '_' . $ID . '.pdf';
            $mpdf->Output($pdfDir . '/' . $pdfFileName, 'F');

            // unlink($html_file); // if you want to delete HTML after generating

            $redirectUrl  = "../tools/pdfManager4.asp?gc=" . urlencode($groupCode);
            $redirectUrl .= "&pdfToken=" . urlencode($pdfToken);
            $redirectUrl .= "&routineState=" . urlencode($routineState);
            $redirectUrl .= "&pdfJob=" . urlencode($pdfJob);
            $redirectUrl .= "&currentJob=" . urlencode($currentJob);
            $redirectUrl .= "&batchTotal=" . urlencode($batchTotal);
            $redirectUrl .= "&ID=" . urlencode($ID);
            break;

        default:
            // No-op or you can throw an error if you expect only single/batch
            // throw new Exception("Unknown pdfJob: " . $pdfJob);
            break;
    }

    // Set progress cookie
    setcookie($progressCookie, $routineState, time() + (86400 * 30), "/");

} catch (Throwable $e) {
    // Log and show error (for debugging)
    error_log("generatePDF3.php ERROR: " . $e->getMessage());
    echo "Error in generatePDF3.php: " . htmlspecialchars($e->getMessage());
    exit;
}

// ---------- OUTPUT + REDIRECT ----------

echo "routineState: " . $routineState;
?>
<!DOCTYPE html>
<html>
<head>
    <title></title>
    <meta http-equiv="refresh" content="0;URL='<?= htmlspecialchars($redirectUrl, ENT_QUOTES) ?>'" />
</head>
<body>
</body>
</html>
