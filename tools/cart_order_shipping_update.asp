<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	
%>

	<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	frameName = "cart_order_shipping"
	
	session("shipMethodID") = checkNull(Request.Form("shipMethodID"),"num")' methodID
	session("poNum") = checkNull(Request.Form("poNum"),15)
	session("comments") = checkNull(Request.Form("comments"),"memo") ' order comments - do not clip yet

'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = 0
	
	if len(comments) > 250 then
		eCode = 1 ' text too long
		eCodeInfo = len(comments)
	end if
	
	if isNull(session("shipMethodID")) or session("shipMethodID") = "" then eCode = 2
	
'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++

'	Save account info to the database
	if eCode = 0 then ' no errors
		Response.Redirect("cart_order_review.asp") ' proceed with checkout
	end if ' eCode
	
	Response.Redirect( frameName & "_edit.asp?eCode=" & eCode & "&eCodeInfo=" & eCodeInfo )
%>