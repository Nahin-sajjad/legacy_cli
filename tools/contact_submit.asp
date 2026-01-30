<%
	Set mail = Server.CreateObject("CDO.Message")
	mail.To = "cli@connectiveleadership.com"
	mail.From = Request.Form("Email")
	mail.Subject = "Message Sent by a CA From the Resource Center"
	message_total = "<table border='1' cellspacing='0' cellpadding='4'><tr><td colspan='2'><h3>Message from Resource Center</h3></td></tr><tr><td width='110'><strong>Message:</strong></td><td>" & message_peace_idea&"</td></tr><tr><td width='110'><strong>Name:</strong></td><td>" & message_name&"</td></tr><tr><tr><td><strong>Email:</strong></td><td>"&message_email&"</td></tr><tr><td><strong>Phone:</strong></td><td>"&message_phone&"</td></tr><tr><td>&nbsp;</td><td>&nbsp;</td></tr></table>"
	mail.HTMLBody = message_total
	mail.Send()
	Response.Redirect "contact_submit.asp"
	'Destroy the mail object!
	Set mail = nothing
%>