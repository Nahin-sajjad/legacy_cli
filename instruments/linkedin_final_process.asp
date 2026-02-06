<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_formatting.asp'-->
<%


	rowCounter = request.Form("rowCounter")
	userEmail = request.Form("userEmail")
	groupCode = request.Form("groupCode")
	response.Write(userEmail)
	response.Write(groupCode)

	set rsDB = Server.CreateObject("ADODB.Recordset")

	set rsDB1 = Server.CreateObject("ADODB.Recordset")
	SQL1 = "SELECT assetPosUserName,assetPosPassword FROM info WHERE groupCode = " & groupCode & ""
	rsDB1.Open SQL1, logConn, 0, 1
	assetPosUserName = rsDB1("assetPosUserName")
	assetPosPassword = rsDB1("assetPosPassword")
	rsDB1.Close

	emailBody = "<h1>Hello!  We would like to invite you to take our Assessment, the ASSET-P.</h1>"
	emailBody = emailBody & "<a href='https://assess.connectiveleadership.com/instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & assetPosUserName & "&accessCode=" & assetPosPassword & "&autoLogin=1'>Please click here to begin</a>"

	For i = 1 To rowCounter
	
		prospectiveEmail = request.Form("emailTo" & i)
		prospectiveJobTitle = request.Form("jobTitle" & i)

		rsDB.Open "submittedemployers", jobseekersConn, 1, 3
		rsDB.Addnew

		rsDB("userEmail") = userEmail
		rsDB("groupCode") = groupCode
		rsDB("prospectiveEmail") = prospectiveEmail
		rsDB("prospectiveJobTitle") = prospectiveJobTitle
		rsDB.Update
		rsDB.Close
		

		call sendEmail(prospectiveEmail,"cli@connectiveleadership","Please take this Assessment",emailBody,"1")

	Next
%>