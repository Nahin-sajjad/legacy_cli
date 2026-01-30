<%
Response.Buffer = true
%>

<!--#include virtual='/ssi/functions_formatting.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->
<%
if Request.ServerVariables("REQUEST_METHOD")= "POST" then
	message_peace_idea = checkNull(Request.Form("peace_idea"),5000)
end if
	
	 
%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<link rel="stylesheet" type="text/css" media="screen" href="/css/milk.css" />
<link rel="stylesheet" type="text/css" media="screen" href="/css/chili.css" />
<script src="/Scripts/jquery-validation/lib/jquery.js" type="text/javascript"></script>
<script src="/Scripts/jquery-validation/dist/jquery.validate.js" type="text/javascript"></script>
<title>Send a Message to CLI</title>
</head>

<body>
<div style="width:100%;">
<div style="margin:auto; width:400px; float:left;">

          <h2>Send a Message to CLI</h2>
    <form id="signupform" method="post" action="form.asp">
      <table border="0" cellspacing="0" cellpadding="3">
      <tr>
        <td colspan="2" class="label" align="left" style="text-align:left;">Message:<span style="color: #F00">*</span></td>        
        <td>&nbsp;</td>
      </tr>
      <tr>
        <td colspan="2" align="left" style="text-align:left">
          <textarea name="peace_idea" maxlength='5000' id="peace_idea" style="width:100%; height:150px;"><%=message_peace_idea%></textarea><div id='CharCountLabel1'></div>

<script type='text/javascript'>
CharacterCount = function(TextArea,FieldToCount){
	var myField = document.getElementById(TextArea);
	var myLabel = document.getElementById(FieldToCount); 
	if(!myField || !myLabel){return false}; // catches errors
	var MaxChars =  myField.maxLengh;
	if(!MaxChars){MaxChars =  myField.getAttribute('maxlength') ; }; 	if(!MaxChars){return false};
	var remainingChars =   MaxChars - myField.value.length
	myLabel.innerHTML = remainingChars+" Characters Remaining"
}

//SETUP!!
setInterval(function(){CharacterCount('peace_idea','CharCountLabel1')},55);
</script></td>
        <td align="left" style="text-align:left" class="status">&nbsp;</td>
        </tr>
      <tr>
        <td class="label">Name:<span style="color: #F00">*</span></td>
        <td class="field">&nbsp;</td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Email:<span style="color: #F00">*</span></td>
        <td class="field">&nbsp;</td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">&nbsp;</td>
        <td class="field"><input id="signupsubmit" name="signup" type="submit" value="Submit" /></td>
        <td>&nbsp;</td>
      </tr>
</table>
      </form>
        
        
    </div>

<div style="width:280px; float:right;">
<h2>CONTACT INFO</h2>
<p>Phone: +1-626-584-5800
<p>Email: tech@connectiveleadership.com<!-- changed from cli@ 02072020 -->
<p>CLI Office Hours<br />
Open Monday - Friday | 9am - 5pm
<br />Closed from 12pm - 1pm For Lunch
<br />Hours are Pacific Time
  </p>
</div>
    
</div>
</body>
</html>
