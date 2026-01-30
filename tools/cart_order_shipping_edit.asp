<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	menuName = "cart"
	
%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	frameName = "cart_order_shipping"
	extraWidth = 12
	tableWidth = 680 - extraWidth
	colSpan = 2
	
	pageTitle = "Order shipping information"
	checkOutStep = 3
		
	ID = session("memberID")
	if not isNumeric(ID) or ID = "" then Response.Redirect("account_login.asp")
	if ID = 0 then Response.Redirect("account_login.asp")
	
	Set rsDB = Server.CreateObject("ADODB.RecordSet")
		
	eCode = Request.QueryString("eCode")
	if eCode = "" then ' no validation error - first time to page - set fields from db
'		set defaults

'		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b><font class='fontMed'>Adding a new " & pageSingle & "</font></b>"
		pageInfo = "<b>Please select a shipping method, enter a purchase order if you have one, and enter comments including size and color preferences if you have any.</b><br>&nbsp;"
			
		else ' error - retrieve entered fields
			pageInfo = ""
'			eCodeInfo = Request.Form("eCodeInfo")
			eCodeInfo = Request.querystring("eCodeInfo")
			
'			Fields are session vars set in the _update page
'			No need to retreive
'			session("shipMethodID") = Request.Form("shipMethodID")' methodID
'			session("poNum") = Request.Form("poNum")
'			session("comments") = Request.Form("comments") ' order comments
			
'			Validation error codes
			dim msgText(2)
			msgText(1) = "The comments text you entered is " & eCodeInfo & " characters long.<br>Please limit it to 250 characters."
			msgText(2) = "Please select a shipping method from the drop down menu."
		
			select case (eCode)
				case 1
					onLoad = "document.editForm.comments.focus();"
				case 2
					onLoad = "document.editForm.shipMethodID.focus();"
			end select

		end if

	'	if poNum = "" then poNum = "none"
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="javascript">
<!--
	function send() {
		if (validate()) { document.editForm.submit(); }  // Submit form
	    return;
		}// send
	
	function validate() {
		form = document.editForm;
		
		// comments
		var comments = (form.comments.value)
		if ( comments.length > 250 ) {
			alert("The comments text you entered is " + comments.length + " characters long.  Please limit it to 250 characters.");
			form.comments.focus();
			form.comments.select();
			return (false);
			}
			
		return true;
		}// validate
//-->
</script>

<link rel="stylesheet" type="text/css" href="../styles.css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 180px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 180px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 280px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>">

<!--#include virtual='/ssi/banner_cprc.asp'-->

<div align="center"><center>
<table class="tableStyle1m" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td height='26'><%=pageTitle%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2m" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr>
	<td width="240"><img src='../images/spacer.gif' width="240" height="2"></td>
	<td width="<%=tableWidth-240%>"><img src='../images/spacer.gif' width="<%=tableWidth-240%>" height="2"></td>
  </tr>
  
  <form method='post' action='<%=frameName%>_update.asp' id='editForm' name='editForm'>

<%
 	call displayValidationMsg(eCode,true) ' ../ssi/functions_extras
%>
  <tr>
	<td colspan='<%=colSpan%>'><%=pageInfo%></td>
  </tr>
			
  <tr class='formField'>
	<td height='22'>&nbsp;Ship method:&nbsp;</td>
	<td><%Response.write(getShipMethodHtml("shipMethodID",session("shipMethodID"),true,false)) ' subcart,subShowAll ' functions_extras%></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Purchase order number:&nbsp;</td>
	<td><input class='editFormTextFormat' type="text" size="15" name="poNum" value="<%=session("poNum")%>" maxlength="15"></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>' align='center'>&nbsp;</td>
  </tr>
  <tr class='formField'>
	<td align="center" height="26" colspan='<%=colSpan%>' class='formField'><b>Enter any comments or information<br>you would like us to know about your order:</b><br>
	<textarea class='editFormTextAreaFormat' rows="4" name="comments" cols="50" wrap="virtual"><%=session("comments")%></textarea></td>
  </tr>
  <tr class='formField'>
    <td colspan='<%=colSpan%>' align='center'>&nbsp;<br><input type='button' class='submit' onClick='javascript:send();' value='Continue To Checkout' id='button1' name='button1'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<input type='button' class='submit' onClick="window.location.href='cart_order_review.asp'" value='Exit Without Saving' id='button2' name='button2'><br>&nbsp;</td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->

</table>
</center></div>

</form>

<!--#include virtual='/ssi/footer.asp'-->

<img src='../images/spacer.gif' width='1' height='400'>

</body>
</html>
