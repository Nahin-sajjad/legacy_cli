<?php
//error_reporting(E_ALL);

Function languageGetText($pageID,$sectionCode,$languageSelect){
	$connectionInfo = array("UID" => "clidbuser@cliassessdb", "pwd" => "{fasfDhfdFVcsdf&s&kijuhy}", "Database" => "language", "LoginTimeout" => 30, "Encrypt" => 1, "TrustServerCertificate" => 0, "CharacterSet" => "UTF-8");
	$serverName = "tcp:cliassessdb.database.windows.net,1433";
	$conn = sqlsrv_connect($serverName, $connectionInfo);

	if ($languageSelect == "") {
		$languageSelect = "lang_usa";
	};
	$sql = "SELECT * FROM language.foreign_text WHERE section_code = '" . $sectionCode . "' AND page_id = " . $pageID . " ";
	$result = sqlsrv_query($conn, $sql);
	if ($result === false) {
	    die(print_r(sqlsrv_errors(), true));
	}
	
	while($row = sqlsrv_fetch_array($result, SQLSRV_FETCH_ASSOC)) {
		$languageGetText = $row[$languageSelect];
			if ( $languageGetText == "" OR is_Null($languageGetText)) {
				$languageGetText = $row["lang_usa"];
			}
		return $languageGetText;
	}
}

$lgt = languageGetText("23","results_heading12","lang_usa");
echo $lgt;
?>