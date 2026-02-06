<?php 
error_reporting( E_ALL ); 
$root = realpath($_SERVER["DOCUMENT_ROOT"])."/results/";
ini_set('error_log', $root . '../logs/errors_pdf.log');
ob_start();
?>
<?php
ini_set("memory_limit","512M");
//ini_set('max_execution_time', 20); //300 seconds = 5 minutes
// Require composer autoload
require_once realpath($_SERVER["DOCUMENT_ROOT"]) . '/classes/mpdf/vendor/autoload.php';

$connectionInfo = array("UID" => "clidbuser@cliassessdb", "pwd" => "{fasfDhfdFVcsdf&s&kijuhy}", "Database" => "instruments", "LoginTimeout" => 30, "Encrypt" => 1, "TrustServerCertificate" => 0, "CharacterSet" => "UTF-8");
$serverName = "tcp:cliassessdb.database.windows.net,1433";
$conn = sqlsrv_connect($serverName, $connectionInfo);

$sql = "SELECT TOP 1 * FROM instruments.userinfo where userinfo.pdfToken like 'queued_%'";
$result = sqlsrv_query($conn, $sql);
if ($result === false) {
    die(print_r(sqlsrv_errors(), true));
}
$ID = "";
while($row = sqlsrv_fetch_array($result, SQLSRV_FETCH_ASSOC)) {
	$ID = $row["ID"];
	$token = $row["pdfToken"];
}
function callback($buffer)
{
  // Save the output (to append or create file)
  $fh = fopen("out.txt", "a");
  fwrite($fh, $buffer);
  fclose($fh);

  // Return the output
  return $buffer;
}
if ($ID != "") {

	$token = substr($token,7);
	$pdfToken = trim($token);
	$html_file = $root."html/output_" . $ID . "_" . $token . ".html";
	$html = file_get_contents($html_file);
	$mpdf = new mPDF();
	//$mpdf->setAutoTopMargin = 'pad';

	$mpdf->debug = true;
	$mpdf->showImageErrors = true;
	$mpdf->autoScriptToLang = true;
	$mpdf->autoLangToFont = true;

	$mpdf->WriteHTML($html);

	if (!file_exists($root . 'pdf/single/' . $token)) { //check if directory exists
		mkdir($root . 'pdf/single/' . $token, 0777, true);
		$log_created_directory = 1;
	}
	$mpdf->Output($root . 'pdf/single/' . $token . '/' . $ID . '.pdf','F'); //save to PDF file

	if (!file_exists($root . 'pdf/single/' . $token . '/' . $ID . '.pdff')) { //check if PDF was actually created
		//PDF was not created for some reason
		$log_PDF_status = "file not found at " . $root . 'pdf/single/' . $token . '/' . $ID . '.pdf';
		$sql1  = "UPDATE instruments.userinfo SET pdfToken = NULL WHERE ID = " . $ID;
		$sql2  = "UPDATE instruments.userinfo SET pdfToken = 'error1_" . $pdfToken ."' WHERE ID = " . $ID;
		$res1 = sqlsrv_query($conn,$sql1);
		$res2 = sqlsrv_query($conn,$sql2);
	} else {
		$log_PDF_status = "file found at ". $root . 'pdf/single/' . $token . '/' . $ID . '.pdf';
		$sql1  = "UPDATE instruments.userinfo SET pdfToken = NULL WHERE ID = " . $ID;
		$sql2  = "UPDATE instruments.userinfo SET pdfToken = '" . $pdfToken ."' WHERE ID = " . $ID;
		$res1 = sqlsrv_query($conn,$sql1);
		$res2 = sqlsrv_query($conn,$sql2);
	}



	// unlink($html_file); //because we don't need it anymore
	$html_str = ob_get_contents();
	$log  = date("F j, Y, g:i a") . " | Had to create directory: " . ($log_created_directory=='1'?'Created directory':'Directory already exists') . " | Assessment ID: ".$ID. " | pdfToken: ".$pdfToken. " | log_PDF_status: " . $log_PDF_status . PHP_EOL;
	echo $log;
	//Save string to log, use FILE_APPEND to append.
	file_put_contents('../logs/pdf.log', $log, FILE_APPEND);
}
?>