<%
Dim mail,message_name,message_title,message_org,message_email,message_phone,message_ad1,message_ad2,message_total,UserIPAddress,seminar

UserIPAddress = Request.ServerVariables("HTTP_X_FORWARDED_FOR")
If UserIPAddress = "" Then
  UserIPAddress = Request.ServerVariables("REMOTE_ADDR")
End If

seminar = Session("cts_date_formatted")
message_name = Request.Form("Name")
message_title = Request.Form("Title")
message_org = Request.Form("Organization")
message_email = Request.Form("Email")
message_phone = Request.Form("Phone")
message_ad1 = Request.Form("Address1")
message_ad2 = Request.Form("Address2")

Set mail = Server.CreateObject("CDO.Message")
mail.To = "cli@connectiveleadership.com"
mail.From = Request.Form("Email")
mail.Subject = "CTS Enrollment Form - "&seminar&" - Web Submit"
message_total = "<table border='1' cellspacing='0' cellpadding='4'><tr><td colspan='2'><h3>CTS Enrollment Form</h3></td></tr><tr><td width='110'><strong>Name:</strong></td><td>" & message_name&"</td></tr><tr><td><strong>Organization:</strong></td><td>"&message_org&"</td></tr><tr><td><strong>Title/Position:</strong></td><td>"&message_title&"</td></tr><tr><td><strong>Email:</strong></td><td>"&message_email&"</td></tr><tr><td><strong>Phone:</strong></td><td>"&message_phone&"</td></tr><tr><td><strong>Address 1:</strong></td><td>"&message_ad1&"</td></tr><tr><td><strong>Address 2:</strong></td><td>"&message_ad2&"</td></tr><tr><td>&nbsp;</td><td>&nbsp;</td></tr><tr><td><strong>IP Address:</strong></td><td>"&UserIPAddress&"</td></tr></table>"
mail.HTMLBody = message_total
mail.Send()
Response.Redirect "cliseminars_enroll_cts_complete.asp"
'Destroy the mail object!
Set mail = nothing
%>