	<!--#include virtual='/ssi/dbconn.asp'-->
<%

	if isNumeric(Request.QueryString("gc")) and Request.QueryString("gc") <> "" then
'		Get the ID# of the group being selected and compare it to the currently
'		logged in member.  If passAccess is set allow admin access and set new memberID from group
		session("memberGroupCode") = cInt(Request.QueryString("gc"))
		testGroupID = getMemberIDfromGroupCode(session("memberGroupCode")) ' functions_extras
		if testGroupID = session("memberID") or session("passAccess") or session("memberID") = 887 then ' admin or leader of group
			if session("memberID") = 887 then testGroupID = session("memberID")
			session("memberID") = testGroupID ' set if this is an admin coming in
			session("memberName") = getAccountName(session("memberID")) ' set if this is an admin coming in
			session("memberAccess") = true ' set if this is an admin coming in
			session("accountType") = 2 ' set if this is an admin coming in ' group leader by default
			else ' access denied, will catch a leader trying to view a group not in their network
				set rsDB = nothing
				Response.Redirect("account_login.asp?task=logout")
		end if
		if session("passAccess") and Request.QueryString("task") = "full" then Response.Redirect("account_admin.asp")
	end if
	
	Response.Buffer = true
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")
	
	dim groupCode,dateEnd
	groupCode = Request.QueryString("gc")

	
	autoCreate = false ' use true for testing
	select case task
		case "updateEndDate"
			dateEnd = Request.QueryString("dateEnd")
			dateEnd = Replace(dateEnd,"-","/")
			dateEnd = checkNull(dateEnd,"date")
			if dateEnd <> "" AND not isnull(dateEnd) then dateEndFormatted = FormatDateTime(dateEnd,vbShortDate)
			fieldToUpdate = "dateEnd"
			newValue = dateEndFormatted
			
		case "updateExpUsers" ' current report requested
			lbl = Request.QueryString("lbl")
			select case lbl
				case "13R"
					fieldToUpdate = "asiUsers"
				case "13O"
					fieldToUpdate = "oasiUsers"
				case "13AR"
					fieldToUpdate = "aspAsiUsers"
				case "13AO"
					fieldToUpdate = "aspOasiUsers"
				case "13A"
					fieldToUpdate = "assetUsers"
				case "13TA"
					fieldToUpdate = "assetTaskUsers"
				case "13PA"
					fieldToUpdate = "assetPosUsers"
				case "13EF"
					fieldToUpdate = "asi360Users"
				case "13EM"
					fieldToUpdate = "asi360Users"					
				case "13AEF"
					fieldToUpdate = "aspAsi360Users"
				case "13AEM"
					fieldToUpdate = "aspAsi360Users"
			end select
			newValue = checkNull(Request.QueryString("users"),"int")

		case "updateResultsAccess"
			fieldToUpdate = "resultsAccess"
			currentValue = Request.QueryString("resultsAccess")
			if (currentValue = 1 ) then newValue = 0 else newValue = 1

		case "updateAssessmentsAccess"

			currentValue = checkNull(Request.QueryString("currentAssessmentAccess"),"num")
			lbl = Request.QueryString("lbl")
			if (currentValue = 1 ) then newValue = 0 else newValue = 1

			select case lbl
				case "13R"
					fieldToUpdate = "asiAllowed"
				case "13O"
					fieldToUpdate = "oasiAllowed"
				case "13AR"
					fieldToUpdate = "aspAsiAllowed"
				case "13AO"
					fieldToUpdate = "aspOasiAllowed"
				case "13A"
					fieldToUpdate = "assetAllowed"
				case "13TA"
					fieldToUpdate = "assetTaskAllowed"
				case "13PA"
					fieldToUpdate = "assetPosAllowed"
				case "13EF"
					fieldToUpdate = "asi360Allowed"
				case "13EM"
					fieldToUpdate = "asi360Allowed"					
				case "13AEF"
					fieldToUpdate = "aspAsi360Allowed"
				case "13AEM"
					fieldToUpdate = "aspAsi360Allowed"
			end select


		case else ' verify admin logged in
		response.end
	end select

%>
	<!--#include virtual='/ssi/display_style_scores.asp'-->
	<!--#include virtual='/ssi/functions_extras.asp'-->
	<!--#include virtual='/ssi/asi_record_display.asp'-->
   	<!--#include virtual="/ssi/JSON_latest.asp" -->
   	<!--#include virtual="/ssi/JSON_UTIL_latest5.asp" -->
<%

	set rsDB = Server.CreateObject("ADODB.Recordset")
	set rsDBFocal = Server.CreateObject("ADODB.Recordset")

	if (task = "updateExpUsers") then
		SQL = "Select logID from log.info WHERE info.groupCode=" & groupCode
		response.write(SQL & "<br />")
		response.write("fieldToUpdate: " & fieldToUpdate & "<br />")
		response.write("newValue: " & newValue & "<br />")

		rsDB.Open SQL, logConn,0,1
		while not rsDB.EOF 'record found
			logID = rsDB("logID")
			response.write("logID: " & logID & "<br />")
		rsDB.MoveNext
		wend
		rsDB.Close
		rsDB.Open "UPDATE log.infoinfo SET " & fieldToUpdate & "='" & newValue & "' WHERE logID=" & logID, logConn, 0, 1
	else
		rsDB.Open "UPDATE log.info SET " & fieldToUpdate & "='" & newValue & "' WHERE groupCode=" & groupCode, logConn, 0, 1
	end if

%>