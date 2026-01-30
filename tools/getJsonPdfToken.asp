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
	
	dim ID
	ID = Request.QueryString("ID")
	

	session("menuGroupCode") = groupCode ' for admin nav menu
	if not autoCreate and session("passAccess") then onLoadMenu = "parent.nav.document.menuGroupCode.searchText.value='" & groupCode & "';"

%>



	<!--#include virtual='/ssi/display_style_scores.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->
	
	<!--#include virtual='/ssi/asi_record_display.asp'-->
    
   	<!--#include virtual="/ssi/JSON_latest.asp" -->
   	<!--#include virtual="/ssi/JSON_UTIL_latest_pdfToken.asp" -->


<%
'	+++++	Define page vars
	
	set rsDB = Server.CreateObject("ADODB.Recordset")


		selectSQL = "SELECT userinfo.pdfToken "
		fromSQL = "FROM instruments.userinfo "
		whereSQL = "WHERE userinfo.ID='" & ID & "'"
		SQL = selectSQL & fromSQL & whereSQL & orderBy
		rsDB.Open SQL, instConn, 0,1
			while not rsDB.eof
				pdfToken = rsDB("pdfToken")
				rsDB.MoveNext
			wend
		rsDB.Close

		response.write(pdfToken)
%>