<%
'captcharesponse = "no validation occurred here"
if Request.ServerVariables("REQUEST_METHOD")= "POST" then
	captcharesponse = Request.Form("g-recaptcha-response")
	If (captcharesponse <> "") Then
		Response.Redirect "captcha_good.asp"
	End If
end if
response.Write(captcharesponse)
%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title>Untitled Document</title>
<script src='https://www.google.com/recaptcha/api.js'></script>
</head>

<body>
   <!-- Generating the form -->
   <form action="captcha.asp" method="post">
<div class="g-recaptcha" data-sitekey="6LcOgv8SAAAAAJ_OApaoqgDHlUYuD5lKP7eAzsPe"></div><input name="" type="submit" />   </form>
 </body>
 </html>
