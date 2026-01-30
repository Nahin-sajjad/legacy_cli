<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.0  8/24/2006

	Response.Buffer = true
	if not session("webMasterAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/userInvArchive.asp'-->
<!--#include virtual='/ssi/functions_formatting.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->
<!--#include virtual='/ssi/functions_record_display.asp'-->

<%
'	+++++	Define page vars
	dim frameName, tableWidth, colSpan, msg, sql, p_id, lblVer, userid, password
	dim pageTitle, pageIconHtml, groupCode, emailAddr, submitBtn, updmsg, lblVerOK
	dim rs, rs2, rs3, rs4
	
	frameName = "tools_fixuser"
	tableWidth = 670
	colSpan = 3
	msg = ""
	updmsg = ""

	pageTitle = "Rebuild User Inventories"
	basePageTitle = "<a href='tools.asp' class='linkHeading' title='Back to Tools Menu'>Tools:</a>&nbsp;"
	
	pageIconHtml = "<img src='../images/system/icon_system_tools.gif' width='18' height='18' border='0'>"
	
	'if isNull(Request.Form("groupCode")) or groupCode < 1 or cstr(groupCode) = "" then groupCode = 0 else groupCode = cint(Request.Form("groupCode"))
	'groupCode =  * 1
	groupCode = Request.Form("groupCode")
	if Not IsNumeric(groupCode) then groupCode = 0
	if groupCode < 1 then groupCode = 0
	emailAddr = Request.Form("emailAddr") & ""
	submitBtn = Request.Form("submitBtn") & ""

	set rs = server.CreateObject("ADODB.Recordset")
	if submitBtn <> "" then
		if groupCode = 0 then msg = "*** Group code > 0 is required ***" : submitBtn = ""
		if emailAddr = "" then msg = "*** Email is required ***" : submitBtn = ""
		if groupCode = 0 and emailAddr = "" then msg = "*** Group Code > 0 and Email are required ***" : submitBtn = ""
	end if
	if submitBtn <> "" then
		'copy from main tables to userinvtbl where items missing or different
		sql = "SELECT "
		sql = sql & " c.ID, c.lblDate, c.email, c.groupCode, c.lblVersion, c.dateAdded, c.dateUpdated, c.activeRecord, c.personalPrivacy, c.firstName, c.lastName, c.asiLanguage, c.lblDate, c.lblTime, c.lblLength, "
		sql = sql & " ui.address, ui.address2, ui.city, ui.state, ui.zip, ui.country, ui.phoneNum, ui.style1, ui.style2, ui.style3, ui.style4, ui.style5, ui.style6, ui.style7, ui.style8, ui.style9, ui.cMean, ui.whoEntered, ui.CARD1, ui.assetRank, ui.assetComposite, ui.UserIPAddress, ui.invDateTimeCompleted, browser, "
		sql = sql & " d.sex, d.age, d.citizenship, d.race, d.race1, d.race2, d.race3, d.race4, d.race5, d.race6, d.marital_status, d.MYRS, d.children, d.ORDER, d.SIBS, d.completed_education, d.highest_degree, d.other_degree, d.degree_field, d.degree_field_text, d.MAJOR2, d.student_status, d.work_history, d.part_time, d.full_time, d.employed_full_time, d.retired, d.employed_part_time, d.homemaker_part_time, d.unemployed, d.homemaker_full_time, d.volunteer, d.level_within_work, d.other_level, d.years_at_present, d.current_occupation, d.current_occupation_text, d.current_job_title, d.employer_type, d.other_employer, d.naicsCode, d.employers_field, d.employers_field_text, d.TENURE, d.currentCitizen, d.MAJOR2_text, d.citizenship_text, d.newrace, d.newrace1, d.newrace2, d.newrace3, d.newrace4, d.newrace5, d.newrace6, d.newrace7, d.newrace8, d.newrace9, d.newrace10, d.newrace11, d.newrace12, d.newrace13, d.newrace14, d.newrace15, d.newrace16, d.newrace17, d.newrace18, d.newrace19, d.newrace20, d.evalType, d.levelWithinUM, d.levelWithinMM, d.levelWithinFLS, d.levelWithinPNS, d.levelWithinSC, d.levelWithinOther "
		sql = sql & " FROM (contact c INNER JOIN demog d ON c.ID = d.ID) INNER JOIN userInfo ui ON c.ID = ui.ID "
		sql = sql & " WHERE c.groupCode=" & groupCode & " and c.email='" & emailAddr & "'"
		rs.Open sql,instConn,1,3
		if not rs.BOF and not rs.EOF then
			'onfile
			do while not rs.BOF and not rs.EOF
				set rs2 = server.CreateObject("ADODB.Recordset")
				set rs3 = server.CreateObject("ADODB.Recordset")
				set rs4 = server.CreateObject("ADODB.Recordset")
				sql = "select * from inventory_values where id=" & rs("ID")  & " LIMIT 1"
				rs2.Open sql,instConn,1,3
				lblVer = rs("lblVersion")
				sql = "select * from info i inner join infoinfo ii on i.logid=ii.logid where groupcode=" & groupCode  & " LIMIT 1"
				rs4.Open sql,logConn,1,3
				if not rs4.BOF and not rs4.EOF then
					lblVerOK = false
					if lblVer = "13R" then
						if isNull(rs4("fpUserName")) or rs4("fpUserName") = "" then
							userid = rs4("userName")
							password = rs4("password")
							lblVerOK = true
						else
							userid = rs4("fpUserName")
							password = rs4("fpPassword")
						end if
					elseif lblVer = "13O" then
						userid = rs4("userName")
						password = rs4("password")
						lblVerOK = true
					elseif lblVer = "13AR" then
						userid = rs4("aspasiuserName")
						password = rs4("aspasipassword")
						lblVerOK = true
					elseif lblVer = "13AO" then
						userid = rs4("aspasiuserName")
						password = rs4("aspasipassword")
						lblVerOK = true
					elseif lblVer = "13AEF" then
						userid = rs4("asiAsp360userName")
						userid = rs4("asiAsp360password")
					elseif lblVer = "13AEM" then
						userid = rs4("asiAsp360fpUserName")
						userid = rs4("asiAsp360fpPassword")
					elseif lblVer = "13TA" then
						userid = rs4("assetTaskUserName")
						userid = rs4("assetTaskPassword")
					elseif lblVer = "13PA" then
						userid = rs4("assetPosUserName")
						userid = rs4("assetPosPassword")
					end if
				else
					userid = "???"
					password = "???"
				end if
				p_id=rs("email") & "_" & rs("groupCode") & "_" & lblVer
				if lblVerOK and Not IsNull(userid) and userid <> "" and Not IsNull(password) and password <> "" then
					sql = "select uit.p_id, uit.p_userid, uit.p_password, uit.dateAdded, uit.dateUpdated, uit.asiID, uit.groupCode, uit.groupName, uit.lblStart, uit.focalPerson, uit.groupTypeID, uit.invAge, uit.section2index, uit.resultsAccess, uit.asiAllowed, uit.oasiAllowed, uit.assetAllowed, uit.webMasterAccess, uit.adminAccess, uit.section1OK, uit.section2OK, uit.orderSaved, uit.section2, uit.invFirstName, uit.invLastName, uit.focalPersonName, uit.invGender, uit.v_language, uit.lblVersion, uit.invAddress, uit.invAddress2, uit.invCity, uit.invstate, uit.invZip, uit.invCountry, uit.invPhone, uit.invEmail, uit.invTitle, uit.relToFocalPerson1, uit.relToFocalPerson2, uit.relToFocalPerson3, uit.relToFocalPerson4, uit.relToFocalPerson5, uit.asset1, uit.asset2, uit.asset3, uit.asset4, uit.asset5, uit.asset6, uit.section2batch1, uit.section2batch2, uit.section2batch3, uit.section2batch4, uit.section2batch5, uit.section2batch6, uit.section2batch7, uit.section2batch8, uit.section2batch9, uit.activeRecord, uit.lblDate, uit.lblTime, uit.lblLength, uit.sex, uit.age, uit.citizenship, uit.race, uit.race1, uit.race2, uit.race3, uit.race4, uit.race5, uit.race6, uit.marital_status, uit.MYRS, uit.children, uit.v_ORDER, uit.SIBS, uit.completed_education, uit.highest_degree, uit.other_degree, uit.degree_field, uit.degree_field_text, uit.MAJOR2, uit.student_status, uit.work_history, uit.part_time, uit.full_time, uit.employed_full_time, uit.retired, uit.employed_part_time, uit.homemaker_part_time, uit.unemployed, uit.homemaker_full_time, uit.volunteer, uit.level_within_work, uit.other_level, uit.years_at_present, uit.current_occupation, uit.current_occupation_text, uit.current_job_title, uit.employer_title, uit.employer_type, uit.other_employer, uit.naicsCode, uit.employers_field, uit.employers_field_text, uit.TENURE, uit.currentCitizen, uit.MAJOR2_text, uit.citizenship_text, uit.newrace, uit.newrace1, uit.newrace2, uit.newrace3, uit.newrace4, uit.newrace5, uit.newrace6, uit.newrace7, uit.newrace8, uit.newrace9, uit.newrace10, uit.newrace11, uit.newrace12, uit.newrace13, uit.newrace14, uit.newrace15, uit.newrace16, uit.newrace17, uit.newrace18, uit.newrace19, uit.newrace20, uit.evalType, uit.q1, uit.q2, uit.q3, uit.q4, uit.q5, uit.q6, uit.q7, uit.q8, uit.q9, uit.q10, uit.q11, uit.q12, uit.q13, uit.q14, uit.q15, uit.q16, uit.q17, uit.q18, uit.q19, uit.q20, uit.q21, uit.q22, uit.q23, uit.q24, uit.q25, uit.q26, uit.q27, uit.q28, uit.q29, uit.q30, uit.q31, uit.q32, uit.q33, uit.q34, uit.q35, uit.q36, uit.q37, uit.q38, uit.q39, uit.q40, uit.q41, uit.q42, uit.q43, uit.q44, uit.q45, uit.style1, uit.style2, uit.style3, uit.style4, uit.style5, uit.style6, uit.style7, uit.style8, uit.style9, uit.cMean, uit.whoEntered, uit.CARD1, uit.assetRank, uit.assetComposite, uit.UserIPAddress, uit.browser, uit.groupLeader, uit.aspAsiAllowed, uit.aspOasiAllowed, uit.aspAsi360Allowed, uit.asi360allowed, uit.assetTaskAllowed, uit.assetPosAllowed, uit.levelWithinUM, uit.levelWithinMM, uit.levelWithinFLS, uit.levelWithinPNS, uit.levelWithinSC, uit.levelWithinOther, uit.haloEffect from userinvtmp uit where uit.p_id = '" & p_id & "'"
					rs3.Open sql,instConn,1,3
					if not rs3.BOF and not rs3.EOF then
						'on file
					else	
						'not on file
						rs3.Close
						rs3.Open "userInvTmp",instConn,1,3
						rs3.AddNew
						fillDefaultValueTinyInt(rs3)
						rs3("p_id") = p_id
					end if
					'CONTACT table
					rs3("asiID") = rs("ID")
					rs3("p_userid") = userid
					rs3("p_password") = password
					rs3("invEmail") = rs("email")
					rs3("lblVersion") = rs("lblVersion")
					rs3("lblDate") = rs("lblDate")
					rs3("lblTime") = rs("lblTime")
					rs3("lblLength") = rs("lblLength")
					rs3("dateAdded") = rs("dateAdded")
					rs3("dateUpdated") = rs("dateUpdated")
					rs3("groupcode") = rs("groupcode")
					rs3("activeRecord") = BoolToInt(rs("activeRecord"))
					rs3("style9") = rs("style9")
					rs3("orderSaved") = BoolToInt(rs("personalPrivacy"))
					rs3("invFirstName") = rs("firstName")
					rs3("invLastName") = rs("lastName")
					rs3("v_Language") = rs("asiLanguage")
					if not rs2.BOF and not rs2.EOF then
						sect2 = ""
						for i = 1 to 9
							sectb = ""
							for j=1 to 5
								qele = "q" & (j)+(5*(i-1))
								if isNull(rs3(qele)) or rs3(qele) = "" then rs3(qele) = rs2(qele)
								sect2 = sect2 & rs2(qele)
								sectb = sectb & rs2(qele)
								if len(cstr(sectb)) = 5 then rs3("section2index")=i
							next
							if isNull(rs3("section2batch" & i)) or rs3("section2batch" & i) = "" then rs3("section2batch" & i) = sectb
						next
						if isNull(rs3("section2")) or rs3("section2")="" then rs3("section2") = sect2
						if rs3("section2index") >= 1 then rs3("section1OK") = true else rs3("section1OK") = false
						if rs3("section2index") = 9 then rs3("section2OK") = true else rs3("section2OK") = false
						rs2.Close
					end if
					set rs2 = Nothing
					'INFO table
					rs3("asiAllowed") = rs4("asiAllowed")
					rs3("oasiAllowed") = rs4("oasiAllowed")
					rs3("assetAllowed") = rs4("assetAllowed")
					rs3("aspAsiAllowed") = rs4("aspAsiAllowed")
					rs3("aspOasiAllowed") = rs4("aspOasiAllowed")
					rs3("aspAsi360Allowed") = rs4("aspAsi360Allowed")
					rs3("asi360Allowed") = rs4("asi360Allowed")
					rs3("assetTaskAllowed") = rs4("assetTaskAllowed")
					rs3("assetPosAllowed") = rs4("assetPosAllowed")
					rs3("groupName") = rs4("groupName")
					rs3("groupTypeID") = rs4("groupTypeID")
					rs3("haloEffect") = rs4("haloEffect")
					rs3("groupLeader") = getGroupLeaderName("",rs4("ID"))
					rs4.Close
					set rs4 = Nothing
					'DEMOG table
					rs3("sex") = rs("sex")
					rs3("age") = rs("age")
					rs3("citizenship") = rs("citizenship")
					rs3("race") = rs("race")
					for i = 1 to 6
						qele = "race" & i
						rs3(qele) = rs(qele)
					next
					rs3("marital_status") = rs("marital_status")
					rs3("MYRS") = rs("MYRS")
					rs3("children") = rs("children")
					'rs3("ORDER") = rs("ORDER")
					rs3("SIBS") = rs("SIBS")
					rs3("completed_education") = rs("completed_education")
					rs3("highest_degree") = rs("highest_degree")
					rs3("other_degree") = rs("other_degree")
					rs3("degree_field") = rs("degree_field")
					rs3("degree_field_text") = rs("degree_field_text")
					rs3("MAJOR2") = rs("MAJOR2")
					rs3("student_status") = rs("student_status")
					rs3("work_history") = rs("work_history")
					rs3("part_time") = rs("part_time")
					rs3("full_time") = rs("full_time")
					rs3("employed_full_time") = rs("employed_full_time")
					rs3("retired") = rs("retired")
					rs3("employed_part_time") = rs("employed_part_time")
					rs3("homemaker_part_time") = rs("homemaker_part_time")
					rs3("unemployed") = rs("unemployed")
					rs3("homemaker_full_time") = rs("homemaker_full_time")
					rs3("volunteer") = rs("volunteer")
					rs3("level_within_work") = rs("level_within_work")
					rs3("other_level") = rs("other_level")
					rs3("years_at_present") = rs("years_at_present")
					rs3("current_occupation") = rs("current_occupation")
					rs3("current_occupation_text") = rs("current_occupation_text")
					rs3("current_job_title") = rs("current_job_title")
					rs3("employer_type") = rs("employer_type")
					rs3("other_employer") = rs("other_employer")
					rs3("naicsCode") = rs("naicsCode")
					rs3("employers_field") = rs("employers_field")
					rs3("employers_field_text") = rs("employers_field_text")
					rs3("TENURE") = rs("TENURE")
					rs3("currentCitizen") = rs("currentCitizen")
					rs3("MAJOR2_text") = rs("MAJOR2_text")
					rs3("citizenship_text") = rs("citizenship_text")
					rs3("newrace") = rs("newrace")
					for i = 1 to 20
						qele = "newrace" & i
						rs3(qele) = rs(qele)
					next
					rs3("evalType") = rs("evalType")
					rs3("levelWithinUM") = rs("levelWithinUM")
					rs3("levelWithinMM") = rs("levelWithinMM")
					rs3("levelWithinFLS") = rs("levelWithinFLS")
					rs3("levelWithinPNS") = rs("levelWithinPNS")
					rs3("levelWithinSC") = rs("levelWithinSC")
					rs3("levelWithinOther") = rs("levelWithinOther")
					'USERINFO table				
					rs3("invaddress") = rs("address")
					rs3("invaddress2") = rs("address2")
					rs3("invcity") = rs("city")
					rs3("invstate") = rs("state")
					rs3("invzip") = rs("zip")
					rs3("invcountry") = rs("country")
					rs3("invphone") = rs("phoneNum")
					for i = 1 to 9
						qele = "style" & i
						rs3(qele) = rs(qele)
					next
					rs3("cMean") = rs("cMean")
					rs3("whoEntered") = rs("whoEntered")
					rs3("CARD1") = rs("CARD1")
					rs3("assetRank") = rs("assetRank")
					rs3("assetComposite") = rs("assetComposite")
					rs3("UserIPAddress") = rs("UserIPAddress")
					'rs3("invDateTimeCompleted") = rs("invDateTimeCompleted")
					rs3("browser") = rs("browser")
					'Update USWEINVTMP record
					rs3.Update 'create the new record
					rs3.Close
					set rs3 = Nothing
					updmsg = updmsg & "Record " & p_id & " updated<br>"
				else
					updmsg = updmsg & "Record " & p_id & " skipped<br>"
				end if //lblVerOK
				rs.MoveNext
			loop
			rs.Close
		else
			msg = "Unable to locate group code and/or email"
		end if
		if msg <> "" then msg = msg & "<br>" & updmsg else msg = updmsg : groupCode = "" : emailAddr = ""
	end if
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel='stylesheet' href='../styles.css' type='text/css'>
<link rel="stylesheet" type="text/css" href="../Scripts/msdropdown/css/dd.css" />
<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 600px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>
<script language="JavaScript">
<!--
    if (top != self){ top.location.href = "<%=frameName%>..asp"; } // check for frames
	
	<%if submitBtn = "" then%>
	var formSubmitted = false;
	<%else%>
	var formSubmitted = true;
	<%end if%>
	function setSubmit() {
		if (formSubmitted) {
			return false; //don't allow multple submits
		} else {
			formSubmitted = true; //set submit clicked
			return true;
		}
	}
	
	function clearSubmit() {
		formSubmitted = false; //clear submit clicked
	}
// -->
</script>
</head>

<body leftmargin='20' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<form method="post" action="<%=frameName%>.asp" id="fixuserinv" name="fixuserinv" onSubmit="return setSubmit()">
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="2" cellspacing="0">
  <tr class="heading1" colspan="<%=colSpan%>">
	<td><img src='../images/spacer.gif'" height="10"></td>
  </tr>
  <tr class="heading1" colspan="<%=colSpan%>">
    <td align="left" height='30'><%=basePageTitle%><%=pageTitle%>&nbsp;<%=pageIconHtml%></td>
  </tr>
  <tr id='havejs1'>
	<td align="right" height="26" class="fontLarge">Group Code:&nbsp;</td>
	<td align="left" height="26" class="fontLarge"><input type="text" class="editFormTextFormat" name="groupCode" value="<%=groupCode%>" size="50" id="groupCode" onChange="clearSubmit()" style="width:200px;height:36px;font-size:16;"></td>
	<td style="width:100px;">&nbsp;</td>
  </tr>
  <tr id='havejs2'>
	<td align="right" height="26" class="fontLarge">Email Address:&nbsp;</td>
	<td align="left" height="26" class="fontLarge"><input type="text" class="editFormTextFormat" name="emailAddr" size="50" id="emailAddr" value="<%=emailAddr%>" onChange="clearSubmit()" style="width:200px;height:36px;font-size:16;"></td>
	<td style="width:100px;">&nbsp;</td>
  </tr>
  <tr>
  	<td colspan="<%=colSpan%>">
		<p align="center">
		<br><input class='submit' type='submit' value='Rebuild' id='submitBtn' name='submitBtn'>
		</p>
	</td>
  </tr>
  <tr>
  	<td colspan="<%=colSpan%>">
		<p align="center" style="color:red;">
		<br><%=msg%>
		</p>
	</td>
  </tr>
</table>
</center></div>
</table>
</div>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
