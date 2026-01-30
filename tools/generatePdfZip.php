<?php
$mtime = microtime();
$mtime = explode(" ",$mtime);
$mtime = $mtime[1] + $mtime[0];
$starttime = $mtime;

$root = realpath($_SERVER["DOCUMENT_ROOT"])."/results/";
$pdfToken =  $_GET["pdfToken"];
$groupCode =  $_GET["gc"];
$timeStamp = time();
//$progressCookie = 'routineState' . $pdfToken;
$timeStampCookie = 'timeStampPdfGroupZip' . $pdfToken;
//$routineState = "0.95";

$zip = new ZipArchive();
//$dt = date('Y-m-d H:i:s', $token);
//$dt = str_replace(":","_",$dt);
//$filename = $root . "zip/" . $groupCode . "/Group " . $groupCode . " feedback reports " . $dt . ".zip";
$filename = $root . "zip/" . $groupCode . "/" . $pdfToken . "/" . $timeStamp . ".zip";
//echo $filename . "<br><br>";

$dir1 = $root . "/zip/" . $groupCode . "/";

function rrmdir($dir) { 
 if (is_dir($dir)) { 
   $objects = scandir($dir); 
   foreach ($objects as $object) { 
     if ($object != "." && $object != "..") { 
       if (is_dir($dir."/".$object))
         rrmdir($dir."/".$object);
       else
         unlink($dir."/".$object); 
     } 
   }
   rmdir($dir); 
 } 
}


if (is_dir($dir1)) // is_dir - tells whether the filename is a directory
{
  // It exists, so let's open the directory and read its contents
  if (is_dir($dir1)){
    if ($dh = opendir($dir1)){
      while (($file = readdir($dh)) !== false){
      if ($file != "." && $file != "..")
        {
          // Let's remove all folders and files recursively in this directory
          // as we don't need to keep old zip files
          rrmdir($dir1 . $file);
        }
      }
      closedir($dh);
    }
  }
} else {
  echo "does not exist";
  mkdir($root . "zip/" . $groupCode);
  echo $root . "zip/" . $groupCode . "<br>directory created";
}

mkdir($root . "zip/" . $groupCode . "/" . $pdfToken);

if ($zip->open($filename, ZipArchive::CREATE)!==TRUE) {
    exit("cannot open <$filename>\n");
}



//$zip->addFromString("testfilephp.txt" . time(), "#1 This is a test string added as testfilephp.txt.\n");
//$zip->addFromString("testfilephp2.txt" . time(), "#2 This is a test string added as testfilephp2.txt.\n");

$dir2 = $root . "/pdf/groups/" . $groupCode . "/" . $pdfToken . "/";
// Open a directory, and read its contents
if (is_dir($dir2)){
  if ($dh = opendir($dir2)){
    while (($file = readdir($dh)) !== false){
		if ($file != "." && $file != ".." && strtolower(substr($file, strrpos($file, '.') + 1)) == 'pdf')
			{
    		echo "filename:" . $file . "<br>";
				$zip->addFile($dir2 . $file,$file); // add each pdf to the zip file
			}
    }
    closedir($dh);
  }
}

echo "<br>numfiles: " . $zip->numFiles . "\n";
echo "<br>status:" . $zip->status . "\n";
$zip->close();

$dir3 = $root . "/pdf/groups/" . $groupCode . "/";
// Remove PDF files using during zip creation
  if (is_dir($dir3)){
    if ($dh = opendir($dir3)){
      while (($file = readdir($dh)) !== false){
      if ($file != "." && $file != "..")
        {
          // Let's remove all folders and files recursively in this directory
          // as we don't need to keep old zip files
          rrmdir($dir3 . $file);
        }
      }
      closedir($dh);
    }
  }

$mtime = microtime();
$mtime = explode(" ",$mtime);
$mtime = $mtime[1] + $mtime[0];
$endtime = $mtime;
$totaltime = ($endtime - $starttime);
echo "Executed in ".$totaltime." seconds";

//setcookie($progressCookie, $routineState, time() + (86400 * 30), "/"); // 86400 = 1 day
setcookie($timeStampCookie, $timeStamp, time() + (86400 * 30), "/"); // 86400 = 1 day

$destinationURL = "pdfManager4.asp?pdfJob=batchZipped&gc=" . $groupCode . "&pdfToken=" . $pdfToken
//die();
?>

<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8">
  <%  if not ( destinationURL = "done" ) then %>
    <meta http-equiv="refresh" content="0;URL='<?=$destinationURL?>'" />
  <% end if %>
  <title></title>
</head>
<body>
<%=destinationURL%>
</body>
</html>