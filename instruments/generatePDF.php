<!DOCTYPE html>
<?php
//ini_set('max_execution_time', 20); //300 seconds = 5 minutes
$root = realpath($_SERVER["DOCUMENT_ROOT"]);
// Require composer autoload
require_once $root . '/classes/mpdf/vendor/autoload.php';

$ID =  htmlspecialchars($_GET["ID"]);
$uniqueKey =  htmlspecialchars($_GET["uniqueKey"]);

$html_file = $root."/classes/dompdf/output/output_" . $ID . "_" . $uniqueKey . ".html";


$html = file_get_contents($html_file);
//echo $html; die;
//$html = mb_convert_encoding($html, 'HTML-ENTITIES', 'UTF-8');
$mpdf = new mPDF();
$mpdf->setAutoTopMargin = 'stretch';

$mpdf->debug = true;
$mpdf->showImageErrors = true;
$mpdf->autoScriptToLang = true;
$mpdf->autoLangToFont = true;

$mpdf->SetHTMLHeader("<img src='https://assess.connectiveleadership.com/images/banner_asi.gif'>");
$mpdf->setFooter('{PAGENO}');
$mpdf->WriteHTML($html);


$mpdf->Output($root . '/classes/dompdf/output/' . $ID . '_' . $uniqueKey . '_assessmentResults.pdf','F');

$cookie_value = $uniqueKey . "_" . $ID;
setcookie('phpDone', $cookie_value, time() + (86400 * 30), "/"); // 86400 = 1 day
?>
<html>
<body>
</body>
</html>