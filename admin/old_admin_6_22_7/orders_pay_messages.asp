<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true

%>

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "order"
	frameName = "orders"
	tableWidth = 280
	colSpan = 2
	pageTitle = "Payment Messages"

	select case Request.QueryString("mCode")
		case 0 ' orderID = null
			msgText = "A Null value for the orderID# is not valid.<br>&nbsp;<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		
		case 1 ' ID = null (account.ID) - first time to page
			msgText = "A Null value for the customer account ID# is not valid.<br>&nbsp;<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		
		case 2 ' invoiceTotal = null - first time to page
			msgText = "The invoice total<br>for the new order is not valid.<br>&nbsp;<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		
		case 3 ' ID = null (account.ID) - page re-submitted
			msgText = "A Null value for the customer account ID# not valid.<br>&nbsp;<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		
		case 4 ' invoiceTotal = null - page re-submitted
			msgText = "The invoice total<br>for the order is not valid.<br>&nbsp;<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		
		case 5 ' ID = null (account.ID) - first time to page - lookup by orderID
			msgText = "A Null value for the customer account ID# is not valid.<br>&nbsp;<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		
		case 6 ' invoiceTotal = null - first time to page - lookup by orderID
			msgText = "The invoice total<br>for the new order is not valid.<br>&nbsp;<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		
		case 7 ' no order for that orderID
			msgText = "The orderID# for that order is OK but the<br>database record could not be found.<br>&nbsp;<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		
		case 8 ' no account for that ID
			msgText = "The ID# for that customer account is OK but the<br>database record could not be found.<br>&nbsp;<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		
		case else
			msgText = "No valid message"
	end select
	
	if msgText <> "" then msgText = "(" & msgCode & ")&nbsp;" & msgText
		
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel='stylesheet' href='../styles.css' type='text/css'>

</head>

<body background='../images/background.gif' bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<p align="center"><img src='../images/spacer.gif' width="10" height="10"><br><a href="javascript:opener.window.focus();window.close();"><img src="../images/banner_logo.gif" border="0" WIDTH="250" HEIGHT="70"></a></p>

<div align="center"><center>
<table class="tableStyle2a" border="0" cellspacing="0" cellpadding="0" width="<%=tableWidth%>">
  <tr class="heading2">
	<td class="tableStyle2aDiv" width="70"><img src='../images/spacer.gif' width="70" height="1"></td><!-- Change -->
	<td class="tableStyle2aDiv" width="<%=tableWidth-70%>"><img src='../images/spacer.gif' width="<%=tableWidth-70%>" height="1"></td><!-- order# -->
  </tr>
  <tr class="tableHeading2">
	<td colspan="<%=colSpan%>" height="18"><%=pageTitle%></td>
  </tr>
<%
	if msgText <> "" then Response.Write("<tr><td colspan='" & colSpan & "'>&nbsp;</td></tr>" & chr(10))
  			  			
  	call displayMsg(msgText) ' ../ssi/functions_extras

%>

</table>
</center></div>

<p align="center"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="javaScript:opener.window.focus();window.close();" class="linkMed">Close this window</a>&nbsp;<img src='../images/nav_dot.gif' width="10" height="18"></p>

</body>
</html>
