<!DOCTYPE html>
<?php
//ini_set('max_execution_time', 20); //300 seconds = 5 minutes
$root = realpath($_SERVER["DOCUMENT_ROOT"]);
// Require composer autoload
require_once $root . '/classes/mpdf/vendor/autoload.php';

$lastName =  htmlspecialchars($_GET["lastName"]);
$ID =  htmlspecialchars($_GET["ID"]);
$emailPDF =  htmlspecialchars($_GET["emailPDF"]);
$uniqueKey =  htmlspecialchars($_GET["uniqueKey"]);

$html_file = $root."/classes/dompdf/output/output_" . $ID . "_" . $uniqueKey . ".html";

//allow time for the HTML file to be generated
sleep(0);

$x = 0;
while($x == 0) {
	//check if the HTML file exists yet
	if (file_exists($html_file)) {
	    // file exists
	    $x = 1;
	} else {
   	    // file does not exist, repeat loop until it does
	    $x = 0;
	}
}
//if ($x == 1) {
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
	$mpdf->WriteHTML($html);


	if ($emailPDF != "1"){	
		// Output a PDF file saving to user's computer
		$mpdf->Output($root . 	'/classes/dompdf/output/' . $lastName . '_' . $ID . '_assessmentResults.pdf','F');
		//$pdf_file = $root.		'/classes/dompdf/output/' . $lastName . "_" . $ID . "_assessmentResults.pdf";


	} else {
		$mpdf->Output($root . '/classes/dompdf/output/' . $lastName . '_' . $ID . '_' . $uniqueKey . '_assessmentResults.pdf','F');
	}
//}

$cookie_value = $uniqueKey . "_" . $ID;
setcookie('phpDone', $cookie_value, time() + (86400 * 30), "/"); // 86400 = 1 day
?>
<html>
<body>
</body>
</html>