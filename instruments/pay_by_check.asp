<html>

<head>
<title>Pay for the Achieving Styles inventory by check or money order</title>

<%
'	version 8.0 5/14/2004

Response.write ("<script language='javaScript'>" & chr(10))
Response.write ("<!--" & chr(10))
Response.write ("function setValues () {" & chr(10))

Response.write ("	document.forms[0].firstname.value = '" & Session ("invFirstName") & "'" & chr(10))
Response.write ("	document.forms[0].lastname.value = '" & Session ("invLastName") & "'" & chr(10))
Response.write ("	document.forms[0].email.value = '" & Session ("invEmail") & "'" & chr(10))
Response.write ("	document.forms[0].address1.value = '" & Session ("invAddress") & "'" & chr(10))
Response.write ("	document.forms[0].address2.value = '" & Session ("invAddress2") & "'" & chr(10))
Response.write ("	document.forms[0].work_phone.value = '" & Session ("invPhone") & "'" & chr(10))
Response.write ("	document.forms[0].city.value = '" & Session ("invCity") & "'" & chr(10))
Response.write ("	document.forms[0].state.value = '" & Session ("invState") & "'" & chr(10))
Response.write ("	document.forms[0].zip.value = '" & Session ("invZip") & "'" & chr(10))
Response.write ("	document.forms[0].country.value = '" & Session ("invCountry")& "'" & chr(10))
Response.write ("	}" & chr(10))

Response.write ("//-->" & chr(10))
Response.write ("</script>" & chr(10))
%>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif" onLoad="setValues()">

<!--#include virtual='/ssi/banner.asp'-->

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="680">
  <tr>
    <td align="middle" valign="top"><img src="../images/lbl_asi.gif" border="0" WIDTH="160" HEIGHT="110"><font face="Bookman Old Style,Arial" color="#0000ff"><br>
    </font></td>
    <td align="middle" valign="top"><img src="../images/lbl_oasi.gif" border="0" WIDTH="160" HEIGHT="110"></td>
  </tr>
</table>
</center></div>

<form name="shipping" method='post'>
  <div align="center"><center>
  <table class='tableStyle2m' border="0" cellpadding="0" cellspacing="0" width="680">
    <tr>
      <td align="middle" colspan="2" class='fontHeading'>Shipping information for results:<br>&nbsp;</td>
    </tr>
    <tr>
      <td width="230" height="20" align="right" class='formField'>First name:&nbsp;</td>
      <td width="370" height="20" align="left"><input name="firstname" size="30"></td>
    </tr>
    <tr>
      <td width="230" height="20" align="right" class='formField'>Last name:&nbsp;</td>
      <td width="370" height="20" align="left"><input name="lastname" size="30"></td>
    </tr>
    <tr>
      <td width="230" height="20" align="right" class='formField'>Street address:&nbsp;</td>
      <td width="370" height="20" align="left"><input name="address1" size="30"></td>
    </tr>
    <tr>
      <td width="230" height="20" align="right" class='formField'>Address 2:&nbsp;</td>
      <td width="370" height="20" align="left"><input name="address2" size="30"></td>
    </tr>
    <tr>
      <td width="230" height="20" align="right" class='formField'>City:&nbsp;</td>
      <td width="370" height="20" align="left"><input name="city" size="30"></td>
    </tr>
    <tr>
      <td width="230" height="20" align="right" class='formField'>State:&nbsp;</td>
      <td width="370" height="20" align="left"><input name="state" size="30"></td>
    </tr>
    <tr>
      <td width="230" height="20" align="right" class='formField'>Zip code:&nbsp;</td>
      <td width="370" height="20" align="left"><input name="zip" size="30"></td>
    </tr>
    <tr>
      <td width="230" height="20" align="right" class='formField'>Country:&nbsp;</td>
      <td width="370" height="20" align="left"><input name="country" size="30"></td>
    </tr>
    <tr>
      <td width="230" height="20" align="right" class='formField'>Phone #:&nbsp;</td>
      <td width="370" height="20" align="left"><input name="work_phone" size="30"></td>
    </tr>
    <tr>
      <td width="230" height="20" align="right" class='formField'>Email address:&nbsp;</td>
      <td width="370" height="20" align="left"><input name="email" size="30"></td>
    </tr>
  </table>
  </center></div>
</form>

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="680">
  <tr>
    <td align="center" class='fontLarge'><p>Please make sure the shipping information above 
            is correct, make changes if necessary, then print this page.&nbsp; 
            Send this form and a check or Money Order for $75.00, payable to the 
            Connective Leadership Institute, to:</p>
			<font color="#0000ff"><p>The Connective Leadership Institute<br>1520 E. California Blvd.<br>Pasadena, CA 91106</p>
			<p>The institute will score your inventory and mail you the results when we receive your payment.<br>Please allow 1 to 3 weeks for delivery.</p>
	</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>
