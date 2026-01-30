<?php

$timestamp = date('Y-m-d G:i:s');
echo $timestamp . "<br>";

$date = new DateTime();
$date = $date->getTimestamp();

echo $date;

phpinfo();
 
 
 ?>