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

	
	set rsDB = Server.CreateObject("ADODB.Recordset")

	dim groupCode,groupstatus,dateClosed
	groupCode = Request.QueryString("gc")
	groupClosed = Request.QueryString("groupstatus")
	task = Request.form("task")

%>
	<!--#include virtual='/ssi/display_style_scores.asp'-->
	<!--#include virtual='/ssi/functions_extras.asp'-->
	<!--#include virtual='/ssi/asi_record_display.asp'-->
	<!--#include virtual='/ssi/userInvArchive.asp'-->
	<!--#include virtual='/admin/autoEmails.asp'-->

<%
if ( groupClosed = "0" OR groupClosed = "1" AND task <> "addAsmt") then

	Response.ContentType = "application/json"
	response.write("{")

	if groupClosed = "0" then 'group currently open, let's run close subroutines
		userInvArchiveSub groupCode 'remove user inventory tracking data from userInvTmp and userInvTmpDet tables
		dateClosed = date() 'set dateClosed date to current date, thereby rendering the group closed
		response.write( """openClosed"":""closed""," )
	else if groupClosed = "1" then
		userInvRestoreSub groupCode 'add user inventory tracking data from userInvTmp table
		dateClosed = NULL 'set dateClosed date to blank, thereby rendering group open
		response.write( """openClosed"":""open""," )
	end if
	end if


	SQL = "SELECT info.logID FROM log.info WHERE groupCode=" & groupCode
	rsDB.Open SQL, logConn,0,1
	if not rsDB.BOF and not rsDB.EOF then logID = rsDB("logID")
		'response.write("<br>logID: " & logID)
	rsDB.Close
	rsDB.Open "SELECT info.* FROM log.info WHERE info.logID = " & logID, logConn, 1, 3
	if not rsDB.BOF and not rsDB.EOF then
		rsDB("dateClosed") = dateClosed
		rsDB.Update
		'response.write("<br>dateClosed: " & dateClosed)		
	End if
	rsDB.Close

	session("getRCGroupList") = getRCGroupList(session("memberID"))
	asdf = getRCGroupList(session("memberID"))


	response.write( """newgrouplist"":""" & asdf & """" )
    response.write("}")



end if

if Request.form("task") = "addAsmt" then
	rsDB.cursorLocation = 3
	rsDB.Open "records.orderassessments",recordsConn ,1,3 ' to orderHistory table
	rsDB.Addnew
	rsDB("orderID") = request.form("orderID") ' account holder ID
	rsDB("invID") = request.form("invID") ' account holder ID
	rsDB("invCost") = request.form("invCost") ' account holder ID
	rsDB("lblversion") = Trim(request.form("lblversion")) ' account holder ID
	rsDB("itemID") = Trim(request.form("itemID")) ' account holder ID
	rsDB.update
	rsDB.close
end if

if Request.form("task") = "sendClosedEmail" then
	gc = request.form("gc") ' account holder ID
	leaderEmail = request.form("leaderEmail") ' account holder ID
	leaderName = request.form("leaderName") ' account holder ID
	call sendClosedEmail(gc,leaderEmail,leaderName)
end if

%>