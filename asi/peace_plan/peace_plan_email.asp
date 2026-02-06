<%
Dim mail,message_peace_idea,message_name,message_email,message_phone,message_total,UserIPAddress

UserIPAddress = Request.ServerVariables("HTTP_X_FORWARDED_FOR")
If UserIPAddress = "" Then
  UserIPAddress = Request.ServerVariables("REMOTE_ADDR")
End If

message_peace_idea = Request.Form("peace_idea")
message_name = Request.Form("Name")
message_email = Request.Form("Email")
message_phone = Request.Form("Phone")

Set mail = Server.CreateObject("CDO.Message")
mail.To = "michael.chiarchiaro@gmail.com"
mail.From = Request.Form("Email")
mail.Subject = "Peace Plan - Web Submission"
message_total = "<table border='1' cellspacing='0' cellpadding='4'><tr><td colspan='2'><h3>Peace Plan Submission</h3></td></tr><tr><td width='110'><strong>Peace Plan Idea:</strong></td><td>" & message_peace_idea&"</td></tr><tr><td width='110'><strong>Name:</strong></td><td>" & message_name&"</td></tr><tr><tr><td><strong>Email:</strong></td><td>"&message_email&"</td></tr><tr><td><strong>Phone:</strong></td><td>"&message_phone&"</td></tr><tr><td>&nbsp;</td><td>&nbsp;</td></tr><tr><td><strong>IP Address:</strong></td><td>"&UserIPAddress&"</td></tr></table>"
mail.HTMLBody = message_total
mail.Send()
Response.Redirect "peace_plan_submitted.asp"
'Destroy the mail object!
Set mail = nothing
%>