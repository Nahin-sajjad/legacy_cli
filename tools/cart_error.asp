<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	menuName = "cart"
'	<!--#include virtual="/ssi/reset_sessions.asp"-->

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%	
'	+++++	Define page vars
	frameName = "orders"
	extraWidth = 12
	tableWidth = 680 - extraWidth
	colSpan = 2
	
	pageTitle = "Order processing error capture"
	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout")

	notSavedText = "<br>&nbsp;<br>The order was not saved or received by " & Application("companyName") & ".<br>Please try again or " & application("webmasterLink") & " if the problem continues."
	savedText = "<br>&nbsp;<br>The order was received by " & Application("companyName") & ".<br>Please contact us to make payment arrangements."

	headingText = "An error has occured processing the order."
	
	eCode = Request.QueryString("eCode")
	data = Request.QueryString("data")
	emailTheError = true
	
	select case eCode
		case "1"
			eText = "No ship method could be found in the database<br>SQL='SELECT * FROM shipping WHERE shipMethodID=" & data & "'<br>&nbsp;<br>(../ssi/functions_accounts.asp > getShippingInfo() )"
		case "2"
			eText = "The shipping system could not be determined.<br>application(""shippingSystem"")=" & data & "<br>(../ssi/functions_accounts > getShippingInfo() )"
		case "3"
			eText = "The variable session(""shipWeight"") is non-numeric.<br>session(""shipWeight"")=" & data & "<br>(../ssi/functions_accounts > getInvoiceTotals() )"
		case "4"
			eText = "An order could not be found using the orderID passed to the cart_pay_by_cc page.<br>orderID=" & data & ""
			eText = eText & savedText
		case "5" ' cart_order_save.asp
			eText = "The variable session(""ID"") is non-numeric and needed for the cart_order_save.asp page.<br>session(""ID"")=" & data
			eText = eText & notSavedText
		case "6" ' cart_order_save.asp
			eText = "The payment method (" & data & ") passed to the<br>cart_order_save.asp page is not valid."
			eText = eText & notSavedText
		case "7"
	'		Response.Redirect("../pages/missing.asp")
			emailTheError = false
			eText = "We can not find the item you requested in our product database.<br>&nbsp;<br>Please <a href='mailto:" & application("orderEmail") & "?subject=" & Application("domainName") & " web site could not find item ID number " & data & "' class='linkMed'>contact " & Application("companyName") & "</a> for information on similar products.<br>Item ID=" & data & "&nbsp;(" & application("cartFolder") & "/cart_item_review.asp)"
			headingText = "An error has occured locating an item."
		case "8"
	'		Response.Redirect("../pages/missing.asp")
			emailTheError = false
			eText = "We apologize for the inconvienience but the item you requested<br>is no longer available from our store.<br>&nbsp;<br>"
			eText2 = "Please <a href='mailto:" & application("orderEmail") & "?subject=" & Application("domainName") & " product ID #" & data & " no longer available' class='linkMed'>contact " & Application("companyName") & "</a> for information on similar products.<br>Item ID=" & data
			
			headingText = "This item is no longer available."
			
			Set rsDBfunction = Server.CreateObject("ADODB.Recordset")	

			if isNumeric(data) and data <> "" then
				SQL = "SELECT items.itemNum, items.itemName, items.description, manufacturers.manName FROM items LEFT JOIN manufacturers ON items.manID=manufacturers.manID"
				rsDBfunction.open SQL & " WHERE itemID=" & data,productsConn,0,1
				if not rsDBfunction.eof then
					itemNum = rsDBfunction("itemNum")
					itemName = rsDBfunction("itemName")
					description = rsDBfunction("description")
					manName = rsDBfunction("manName")
					
					eText = "We apologize for the inconvienience but the " & manName & "<br>" & itemName & " (" & itemNum & ") is no longer available from our store.<br>&nbsp;<br>"
				end if
				rsDBfunction.close
			end if
			
			Set rsDBfunction = nothing
			
			eText = eText & eText2
	
		case "9" ' cart_order_review.asp
			eText = "The variable account ID# is non-numeric and needed for the cart_order_review.asp page.<br>account ID# = " & data
			eText = eText & notSavedText
		case "10" ' cart_pay_by_check
			eText = "An order could not be found using the orderID passed to the cart_pay_by_check.asp page.<br>orderID=" & data
			eText = eText & savedText
		case "11" ' cart_pay_by_paypal
			eText = "The customer info and invoice total could not be found using the orderID passed back to the cart_pay_by_paypal.asp page.<br>orderID=" & data
			eText = eText & savedText
		case "12" ' cart_pay_by_paypal
			eText = "The order ID returned to the cart_pay_by_paypal.asp page is not valid.<br>orderID=" & data
			eText = eText & savedText
		case "13" ' cart_pay_by_cc
			eText = "An order could not be found using the orderID passed back to the cart_pay_by_cc.asp page.<br>orderID=" & data
			eText = eText & savedText
		case "14" ' cart_order_rfq
			eText = "An RFQ could not be found using the orderID passed to the cart_order_rfq.asp page.<br>orderID=" & data
			eText = eText & savedText
		case "15" ' cart_order_save
			eText = "The order has been saved but there seems to be some trouble in the payment process and the order was attempting to save again.  Please contact us."
			if isNumeric(data) and data <> "" then
				eText = eText & "<br>&nbsp;<br>The order was made by " & getAccountName(data) & ", account ID #" & data & "."
				else
					eText = eText & "<br>&nbsp;<br>The person who placed this order could not be determined."
			end if
			eText = eText & savedText
		case else
			eText = ""
	end select

	if emailTheError then eText = "eCode=" & eCode & " :<br>" & eText
	
	eText = "<p align='center' class='fontMed'>&nbsp;<br><img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>&nbsp;<font color='#990000'><b>" & headingText & "</b></font><br>&nbsp;</p><p class='fontMed'>" & eText & "</p>"
	
	vars = "<p class='fontMed'>Refferer page=" & Request.ServerVariables("HTTP_REFERER") & "</br>"
	vars = vars & "adminID = " & session("adminID") & "</br>"
	vars = vars & "adminFullName = " & session("adminFullName") & "</br>"
	vars = vars & "ID = " & session("memberID") & "</br>"
	vars = vars & "fullName = " & session("memberName") & "</br>"
	vars = vars & "orderID = " & session("orderID") & "</p>"
	if not session("passAccess") then vars = ""' only show variables to admins

	styleSheet = "<meta HTTP-EQUIV='Content-Style-Type' CONTENT='text/css'><style type='text/css'>.fontMed{COLOR: #666666; FONT-FAMILY: 'Arial','helvetica'; FONT-SIZE: 12px}.fontHeading{COLOR: #2020a8; FONT-FAMILY: 'Arial','helvetica'; FONT-SIZE: 20px; FONT-WEIGHT: 600;}</style>"
	mailHeader = "<p class='fontHeading'>" & Application("companyName") & " website error<br><img src='http://www." & Application("domainName") & "/images/spacer_h1.gif' width='" & tableWidth & "' height='2'></p>"
	mailSubject = Application("domainName") & " website error"
	mailBody = "<html><head>" & styleSheet & "</head><body>" & mailHeader & eText & vars & "</body></html>"
	
'	Send error email to webmaster
	if emailTheError then
		call sendEmail(Application("adminEmail"), Application("mainEmail2"),mailSubject,mailBody,0)' ../ssi/functions_formatting
'		call sendEmail(application("orderEmail"), Application("mainEmail2"),mailSubject,mailBody,0)' ../ssi/functions_formatting
	end if
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" type="text/css" href="../styles.css">

</head>

<body>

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
	<td width='<%=tableWidth%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='1'></td>
  </tr>
  <tr>
	<td class="fontMed"><%=eText%></td>
  </tr>
  <tr>
	<td class="fontMed"><%=vars%></td>
  </tr>
<%	if emailTheError then	%>
  <tr>
	<td class="fontMed" align='left'>&nbsp;<br>An email has been sent to the <%=application("domainName")%> webmaster.</td>
  </tr>
<%	end if	%>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

<img src='../images/spacer.gif' width='1' height='400'>

</body>
</html>
<%
	if emailTheError then ' major error - reset session vars
%>
		<!--#include virtual="/ssi/reset_sessions.asp"-->
<%
	end if
%>
