<?php
$cookie_name = "McDonalds";
$cookie_value = "cheeseburger";
$timeStamp = time();
echo $timeStamp;
?>

<!DOCTYPE html>
<html>
<head>
	<title></title>
</head>
<body>
<script src="https://ajax.googleapis.com/ajax/libs/jquery/1.11.3/jquery.min.js"></script>
<script src="/Scripts/jQuery.Cookie/js.cookie.js"></script>

<script>
$(document).ready(function () {
	var cookie_name = "<?php echo $cookie_name ?>";
	var cookie_value = "<?php echo $cookie_value ?>";
	Cookies.set(cookie_name, cookie_value);
	alert(cookie_name);
  });
</script>
</body>
</html>