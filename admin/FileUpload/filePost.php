<?php
echo '<br>_POST='.$_POST["submit"];
echo '<br>_FILES='.$_POST["fileToUpload"];
echo '<br>_FILES name='.$_POST["fileToUpload"]["name"];

//$target_dir = "/documents/";
//$target_dir = "C:/Inetpub/vhosts/connectiveleadership.com/documents/";
//$domainname = Application("domainName");
$tempname = 'assess.connectiveleadership.com';
$target_dir = 'C:\Inetpub\vhosts\connectiveleadership.com\\'.$tempname.'\documents\\';
define('WP_TEMP_DIR', $target_dir);
$target_file = $target_dir . basename($_FILES["fileToUpload"]["name"]);
echo '<br>target_dir='.$target_dir;
echo '<br>target_file='.$target_file;
$uploadOk = 1;
$imageFileType = pathinfo($target_file,PATHINFO_EXTENSION);
echo '<br>imageFileType='.$imageFileType;
if(isset($_POST["submit"])) {
	// Check if file already exists
	if (file_exists($target_file)) {
		echo "<br>File already exists.";
		$uploadOk = 0;
	}
	// Check if image file is an actual image or fake image
	if($imageFileType == "gif") {
		$check = getimagesize($_FILES["fileToUpload"]["tmp_name"]);
		if($check !== false) {
			echo "File is an image - " . $check["mime"] . ".";
			$uploadOk = 1;
		} else {
			echo "File is not an image.";
			$uploadOk = 0;
		}
	}
	// Check file size
	if ($_FILES["fileToUpload"]["size"] > 100000) {
		echo "<br>Sorry, your file is too large.";
		$uploadOk = 0;
	}
	// Allow specific file formats
	if($imageFileType != "txt" && $imageFileType != "doc" && $imageFileType != "docx" && $imageFileType != "xls" && $imageFileType != "xlsx" && $imageFileType != "gif" ) {
		echo "<br>Only .TXT, .DOC, .DOCX, .XLS, .XLSX & .GIF files are allowed.";
		$uploadOk = 0;
	}
	// Check if upload did not pass tests
	if ($uploadOk == 0) {
		echo "Your file was not uploaded.";
	} else { // if ok, upload file
		echo '<br>_FILES["fileToUpload"]["tmp_name"] = '.$_FILES["fileToUpload"]["tmp_name"];
		echo '<br>basename( _FILES["fileToUpload"]["name"]) = '.basename( $_FILES["fileToUpload"]["name"]);
		echo '<br>target_file = '.$target_file;
		if (move_uploaded_file($_FILES["fileToUpload"]["tmp_name"], $target_file)) {
			echo "The file ". basename( $_FILES["fileToUpload"]["name"]). " has been uploaded to ".$target_file;
		} else {
			echo "Sorry, there was an error uploading your file.";
		}
	}
}
?>

<html>
<head>
<title>php upload</title>
</head>
<body>
<form enctype="multipart/form-data" action="filePost.php" method="POST">
	Select file to upload:
	<input type="file" name="fileToUpload" id="fileToUpload">
	<input type="submit" value="Upload File" name="submit">
</form>
</body>
</html>