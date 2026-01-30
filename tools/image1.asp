<html>
<head>
</head>
<body>
<p>This is a test</p>
<p><input type="button" value="click here" onclick='showTxt("button clicked");'></p>
<div id="txtarea"></div>
<div id="txtclock"></div>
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
      document.getElementById("txtarea").innerHTML=xmlhttp.responseText+' - readyState='+xmlhttp.readyState+', status='+xmlhttp.status+' - '+timeDate();
    } else if (xmlhttp.readyState==1 && xmlhttp.status==0) {
		//do nothing, wait for readyState = 4
    } else {
		//error has occurred
		document.getElementById("txtarea").innerHTML="Error has occured - readyState="+xmlhttp.readyState+', status='+xmlhttp.status;
	}
  }
  xmlhttp.open("GET","imagetest.php?q="+str,true);
  xmlhttp.send();
}

function timeDate() {
	var d = new Date(),
		seconds = d.getSeconds().toString().length == 1 ? '0'+d.getSeconds() : d.getSeconds(),
		minutes = d.getMinutes().toString().length == 1 ? '0'+d.getMinutes() : d.getMinutes(),
		hours = d.getHours().toString().length == 1 ? '0'+d.getHours() : d.getHours(),
		ampm = d.getHours() >= 12 ? 'pm' : 'am',
		months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'],
		days = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'];
	return days[d.getDay()]+' '+months[d.getMonth()]+' '+d.getDate()+' '+d.getFullYear()+' '+hours+':'+minutes+':'+seconds+' '+ampm;
}

function startTime() {
    var d = new Date();
	var d = new Date(),
		seconds = d.getSeconds().toString().length == 1 ? '0'+d.getSeconds() : d.getSeconds(),
		minutes = d.getMinutes().toString().length == 1 ? '0'+d.getMinutes() : d.getMinutes(),
		hours = d.getHours().toString().length == 1 ? '0'+d.getHours() : d.getHours(),
		ampm = d.getHours() >= 12 ? 'pm' : 'am',
		months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'],
		days = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'];
	//document.getElementById("txtclock").innerHTML="ok"; //days[d.getDay()]+' '+months[d.getMonth()]+' '+d.getDate()+' '+d.getFullYear()+' '+hours+':'+minutes+':'+seconds+' '+ampm;
	document.getElementById("txtclock").innerHTML=days[d.getDay()]+' '+months[d.getMonth()]+' '+d.getDate()+' '+d.getFullYear()+' '+hours+':'+minutes+':'+seconds+' '+ampm;
	t = setTimeout(function () {
		startTime()
	}, 500);
}
startTime();
</script>

</body>
</html>