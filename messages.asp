<%
'	ver 7.0 6/30/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
'	menuName = "showMenu"
	
'	Response.Write("<br>session(memberAccess) = " & session("memberAccess"))
'	Response.Write("<br>session(memberID) = " & session("memberID"))
'	Response.Write("<br>session(memberName) = " & session("memberName"))
	
'	+++++	Define page vars
	tableWidth = 680
	colSpan = 2
	
	pageTitle = "Messages"
		
	if Request.QueryString("task") = "logout" then
		%><!--#include file="ssi/reset_sessions.asp"--> <%
	end if

	select case Request.QueryString("msgCode")
		case "1"
			pageTitle = "Seminar Request Submission"
			msgText = "<big>Thank you for requesting seminar information from the CLI."
			msgText = msgText & "<br>&nbsp;<br>Your request has been sent <font color='#009900'>successfully</font> and we will reply promptly.</big><br>"
	
		case "2" ' group_request.asp
			pageTitle = "Study Group Request Submission"
			msgText = "<big>Your request has been logged into our system <font color='#009900'>successfully</font>.<br><br>"
			msgText = msgText & "<b>Thank you for submitting a New Group Request from CLI.</b></big>"
			msgText = msgText & "<br>Your group request submission has been received and will be reviewed by the Institute. We will contact you via email to confirm the group has been approved. Further instructions and log-in information for your participants will also be sent at that time.<br>"
			lText = "&nbsp;<br><table class='tableStyle2m' width='" & tableWidth & "' cellspacing='0' cellpadding='0'>"
			
			if session("memberAccess") and session("accountType") = 2 then ' display additional info for customers and Certified Practitioners
				lText = lText & "<tr><td><b>You are currently logged into our system as "
				select case session("accountType")
					case 2 ' Certified Practitioners
						lText = lText & "group leader "
					case 8 ' group request lead
						lText = lText & "group request "					
					case else ' retail customers
						lText = lText & "customer "
				end select
				lText = lText & session("memberName") & ".</b></td></tr>" & chr(10)
'				lText = lText & "<tr><td><img src='images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & application("cartFolder") & "/account.asp' class='linkMed'>View your account settings</a></td></tr>" & chr(10)
				lText = lText & "<tr><td><img src='images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & application("cartFolder") & "/account_admin.asp' class='linkMed'>Return to the Resource Center</a></td></tr>" & chr(10)
				lText = lText & "<tr><td><img src='images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & application("cartFolder") & "/account_login.asp?task=logout' class='linkMed'>Log out</a><br>&nbsp;</td></tr>" & chr(10)
			
			end if
			
'			Disable pay for cart options 4/24/2008
'			if session("cartItem") > 0 then ' items in cart exist
'				lText = lText & "<tr><td><img src='images/icon_cart.gif' width='18' height='18'>&nbsp;<b>Your request has also been entered into our Shopping Cart system.</b></td></tr>" & chr(10)
'				lText = lText & "<tr><td><img src='images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & application("cartFolder") & "/cart_order_review.asp' class='linkMed'>Review and pay for this order online</a></td></tr>" & chr(10)
'				lText = lText & "<tr><td>&nbsp;<br><b>You do not need to pay for your group at this time but may do so if desired.</b></td></tr>" & chr(10)
'				lText = lText & "<tr><td>&nbsp;<br>If the number of actual participants differs from the number of expected participants when the group is closed the Institute will adjust the final invoice accordingly and issue you a refund or a credit.</td></tr>" & chr(10)
'				lText = lText & "<tr><td>&nbsp;<br><a href='" & application("cartFolder") & "/cart_order_review.asp'><img src='" & application("cartFolder") & "/images/cart/logo_creditcards_4.gif' align='right' border='0'></a>Payment methods accepted by the Institute include<br>online credit card using PayPal and check or money order.</td></tr>" & chr(10)
'				lText = lText & "<tr><td><img src='images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & application("cartFolder") & "/cart_display.asp' class='linkMed'>Display the items in your current shopping cart</a></td></tr>" & chr(10)
'			end if
			
			if session("accountType") = 1 then 
				
			end if
			
			lText = lText & "</table>"
				
'			msgText = msgText & lText
			
		case "3" ' i/results.asp, 
			pageTitle = "Results viewing not allowed"
			msgText = "<big>Access to view results for a record you selected is not allowed.</big>"
			msgText = msgText & "<br>&nbsp;<br>You have been logged out of all secure ASI areas."
			msgText = msgText & "<br>&nbsp;<br>If you feel you should be able to view a record we are denying you please <a href='asi/asiinfo.asp' class='linkMed'>contact us</a>.<br>"
		
		case "4" ' i/results.asp, composite text 
			pageTitle = "Composite graph and text results display error"
			msgText = "<big>Composite graph and text results display error.</big>"
			msgText = msgText & "<br>&nbsp;<br>.<br>"
	
		case "5" ' i/results.asp, composite text lbl issue
			pageTitle = "Composite graph and text results display error"
			msgText = "<big>Composite graph and text results display error.</big>"
			msgText = msgText & "<br>&nbsp;<br>The proper LBL version could not be determined.<br>"
	
		case "6" ' i/results.asp, only 1 record in composite
			pageTitle = "Composite graph and text results display error"
			msgText = "<big>Group composites can only be created when more than one record is used.</big>"
			msgText = msgText & "<br>&nbsp;<br>A group composite graph or group composite graph plus text results can only be created by using more than one record.  For example, if there is a group with 8 records in it and there is only one male in the group, a male group composite cannot be created.<br>"
	
	
		case else
			msgText = "No message available"
	end select
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<meta name="description" content="">
<meta name="keywords" content="">

<link rel="stylesheet" href="styles.css" type="text/css">

</head>

<body>

<!--#include file = "ssi/banner_root.asp"-->

<div align="center"><center>
<table border="0" class='tableStyle2a' cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
    <td align="center">&nbsp;<br><%=msgText%></td>
  </tr>
</table>
</center></div>

<%
	noBack = true
%>


<!--#include file = 'ssi/footer.asp'-->

<!--<img src='images/spacer.gif' width='2' height='400'>-->
</body>
</html>