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
	
	dim groupCode,subLblVersion
	groupCode = Request.QueryString("gc")
	subLblVersion = Request.QueryString("lbl")
	
	autoCreate = false ' use true for testing
	select case task
		case "auto"
			autoCreate = true
			
		case "closeGroup" ' current report requested
			autoCreate = true
			
		case "current" ' current report requested
			autoCreate = true
		'	check for email address
			
		case else ' verify admin logged in
			if not session("passAccess") then
				if not session("memberAccess") and not session("passAccess") then response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
				if session("memberAccess") and session("accountType") <> 2 then response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
			end if
	end select

	if groupCode = "" or not isNumeric(groupCode) then Response.Redirect("../" & application("cartFolder") & "/account.asp?msgCode=6&searchText=" & groupCode)
	
	session("menuGroupCode") = groupCode ' for admin nav menu
	if not autoCreate and session("passAccess") then onLoadMenu = "parent.nav.document.menuGroupCode.searchText.value='" & groupCode & "';"

%>



	<!--#include virtual='/ssi/display_style_scores.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->
	
	<!--#include virtual='/ssi/asi_record_display.asp'-->
    
   	<!--#include virtual="/ssi/JSON_latest.asp" -->

   	<!--#include virtual="/ssi/JSON_UTIL_latest4.asp" -->


<%
'	+++++	Define page vars
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	set rsDBFocal = Server.CreateObject("ADODB.Recordset")
	
'	+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	Get group log info : groupCode variable is always set
'	+++++	Same code on reports_group_summary.asp and groups_display.asp
	if isNumeric(checkNull(groupCode,"num")) then ' recalculate that groups log count entries
		rsDB.Open "SELECT info.*,infoinfo.* FROM log.info INNER JOIN log.infoinfo ON info.logID = infoinfo.logID WHERE groupCode='" & groupCode & "'", logConn,1,3
		if not rsDB.EOF then call setCount(groupCode,false) ' ../ssi/asi_record_display.asp
		rsDB.Close
	end if
		


	Response.ContentType = "application/json"
	response.write("{""data"": ")

if ( subLblVersion = "13R" OR subLblVersion = "13AR"  OR subLblVersion = "13O"  OR subLblVersion = "13AO"  OR subLblVersion = "13A"  OR subLblVersion = "13PA"  OR subLblVersion = "13TA") then 'non Eval and non Asp Eval

	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, userInfo.phoneNum "
	fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "

	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '" & subLblVersion & "' AND activeRecord=1"

	SQL = selectSQL & fromSQL & whereSQL & orderBy
	QueryToJSON(instConn,SQL).flush

end if

if ( subLblVersion = "13EM" OR subLblVersion = "13EF" ) then 'Eval

		selectSQL = "SELECT contact.lblVersion, contact.ID, contact.lblDate, contact.fpSupervisor, contact.fpPrevSupervisor, contact.fpPeer, contact.fpDirectRpt, contact.fpClient, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean  "

		fromSQL = "FROM instruments.contact INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "

		whereSQL = "WHERE contact.groupCode=" & groupCode & " AND (lblVersion = '13EM' OR lblVersion = '13EF') AND activeRecord=1"

		SQL = selectSQL & fromSQL & whereSQL & orderBy
		QueryToJsonEval(instConn,SQL).flush

end if

if ( subLblVersion = "13AEF"  OR subLblVersion = "13AEM" ) then 'Eval

		selectSQL = "SELECT contact.lblVersion, contact.ID, contact.lblDate, contact.fpSupervisor, contact.fpPrevSupervisor, contact.fpPeer, contact.fpDirectRpt, contact.fpClient, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean  "

		fromSQL = "FROM instruments.contact INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "

		whereSQL = "WHERE contact.groupCode=" & groupCode & " AND (lblVersion = '13AEF' OR lblVersion = '13AEM') AND activeRecord=1"

		SQL = selectSQL & fromSQL & whereSQL & orderBy
		QueryToJsonEval(instConn,SQL).flush

end if

	response.write("}")


	SQL = selectSQL & fromSQL & whereSQL & orderBy

	'response.write(QueryToJSON(instConn,SQL))

	'For i = 0 to UBound(myArr, 2) 
		'Response.Write("<TD>" & myArr(0,i) & "</TD>") 
	'Next 

%>