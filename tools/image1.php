<html>
<head>
<script type="text/javascript">
function showTxt(str) {
  if (str=="") {
    document.getElementById("txtarea").innerHTML="No data";
    return;
  } 
  if (window.XMLHttpRequest) {
    // code for IE7+, Firefox, Chrome, Opera, Safari
    xmlhttp=new XMLHttpRequest();
  } else { // code for IE6, IE5
    xmlhttp=new ActiveXObject("Microsoft.XMLHTTP");
  }
  xmlhttp.onreadystatechange=function() {
    if (xmlhttp.readyState==4 && xmlhttp.status==200) {
      document.getElementById("txtarea").innerHTML=xmlhttp.responseText;
    } else {
		//error has occurred
		document.getElementById("txtarea").innerHTML="Error has occured";
	}
  }
  xmlhttp.open("GET","imagetest.php?q="+str,true);
  xmlhttp.send();
}
</script>
</head>
<body>
<p>This is a test</p>
<p><input type="button" value="click here" onclick='showTxt("button clicked");'></p>
<div id="txtarea"></div>
</body>
</html>