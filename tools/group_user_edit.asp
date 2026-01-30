<%
'	Ver 3.0 9/20/2006, 3/10/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") and not session("memberAccess")then Response.Redirect("account_login.asp?task=logout")
%>

	<!--#include virtual='/ssi/dbconn.asp'-->
		
	<!--#include virtual='/ssi/display_style_scores.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

	<!--#include virtual='/ssi/graph.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "L-BL Inventory"
	frameName = "group_user_edit"
	extraWidth = 20
	tableWidth = 700 - extraWidth
	colSpan = 2
			
	pageTitle = "Group " & session("memberGroupCode") & " Participant Details"
	basePageTitle = "<a href='account.asp' class='linkHeading'>"&Application("companyInitials")&" Certified Practitioners' Resource Center:</a>&nbsp;"
	
	eCode = Request.QueryString("eCode")
	ID = Request.QueryString("ID")
	PGRAPH = Request.QueryString("PGRAPH") '99=From PHP -> createPolarGraph.PHP
	PGRAPH = 99 'JWTEMP
	lblV = Request.QueryString("lblV")
	
	if not(session("adminAccess")) then
		if lblV = "13A" then 'asset
			personalPrivacy = false
			ID = ID & "A"
		elseif lblV = "13TA" then 'Asset-T
			personalPrivacy = false
			ID = ID & "TA"
		elseif lblV = "13PA" then 'Asset-P
			personalPrivacy = false
			ID = ID & "PA"
		else
			if lcase(right(ID,1)) = "a" or lcase(right(ID,1)) = "c" then 'asset/composite
				personalPrivacy = false
			else
				set rsDB = Server.CreateObject("ADODB.Recordset")
				SQL = "select personalPrivacy from instruments.contact where id=" & ID
				rsDB.Open SQL, instConn, 0,1
				if not rsDB.EOF and not rsDB.BOF then
					personalPrivacy = CBool(rsDB("personalPrivacy"))
				else
					personalPrivacy = false
				end if
				set rsDB = Nothing
			end if
		end if
	else
		personalPrivacy = false
	end if
		
	
	if not personalPrivacy then
'if session("memberid")=847 then response.write "<br>id: " & id:response.end 'jwdel

	'	if lcase(right(ID,1)) = "c" then Response.Redirect("composites_db_edit.asp?compositeID=" & ID)
		if lcase(right(ID,1)) = "c" then Response.Redirect("../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID) ' display the graph, cannot edit
	'	if lcase(right(ID,1)) = "a" then Response.Redirect("asset_edit.asp?ID=" & ID)
		if lcase(right(ID,1)) = "a" then Response.Redirect("../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID) ' display the graph, cannot edit
		if ID = "" or not isNumeric(ID) then Response.Redirect("account.asp?msgCode=12")
		
		set rsDB = Server.CreateObject("ADODB.RecordSet")

	'	Always set fields that cannot be edited from db
	'	SQL = "SELECT contact.*, userInfo.*, demog.* FROM (demog INNER JOIN (contact INNER JOIN userInfo ON contact.ID = userInfo.ID) ON demog.ID = contact.ID) WHERE (contact.ID = " & ID & ")"
		SQL = "SELECT contact.*, userInfo.*, demog.sex, demog.age, demog.completed_education FROM (instruments.demog INNER JOIN (instruments.contact INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID) ON demog.ID = contact.ID) WHERE contact.ID = " & ID
		rsDB.Open SQL, instConn,0,1
		if rsDB.BOF and rsDB.EOF then ' no record found
			rsDB.Close ' determine error
			set rsDB = Nothing
			Response.Redirect("account.asp?msgCode=13")
		end if
			
	'	Contact table fields
		dateAdded = formatDateTime(rsDB("dateAdded"),vbShortDate)
		dateUpdated = rsDB("dateUpdated")
		activeRecord = CBool(rsDB("activeRecord"))
		personalPrivacy = CBool(rsDB("personalPrivacy"))
				
		lblDate = rsDB("lblDate")
		lblTime = formatDateTime(rsDB("lblTime"),vbLongTime)
		firstName = rsDB("firstName")
		lastName = rsDB("lastName")
		groupCode = rsDB("groupCode")
		lblVersion = rsDB("lblVersion")
		email = rsDB("email")
		asiLanguage = rsDB("asiLanguage") ' changed from text to code#
					
	'	userInfo table fields
		phoneNum = rsDB("phoneNum")
		address = rsDB("address")
		address2 = rsDB("address2")
		city = rsDB("city")
		state = rsDB("state")
		zip = rsDB("zip")
		country = rsDB("country") ' countryCode 840=usa
		ipaddr = rsDB("UserIPAddress")
				
		dateDeleted = rsDB("dateDeleted")
		deletedByAdminID = rsDB("deletedByAdminID")
				
		call getScores() '../ssi/display_style_scores.asp
		cMean = rsDB("cMean")

	'	demog table fields			
		sex = rsDB("sex")
		age = rsDB("age")
		edu = rsDB("completed_education")
					
		rsDB.close
			
		if personalPrivacy then ' group leader not allowed access to this page
			if not session("passAccess") then
				rsDB.Close ' determine error
				set rsDB = Nothing
				Response.Redirect("account.asp?msgCode=14")
			end if
		end if
			
	'	set later
	'	pageInfo = "<img src='../images/system/icon_system_asi_edit.gif' width='18' height='18'>&nbsp;<b>" & pageSingle & " #" & ID
			
		fullName = firstName & " " & lastName
		if fullName = " " then fullName = "No Name on File"
		if not activeRecord then fullName = "<strike>" & fullName & "</strike>"
			
		if ID = 0 then ' new record
			pageInfo = "<img src='../images/system/icon_system_asi_new.gif' width='18' height='18'>&nbsp;<b>Adding a new " & pageSingle & "</b>"
			if eCode = "" then ' set defaults
									
			end if ' eCode = ""
		end if ' ID = 0
		
		if not isDate(dateAdded) then dateAdded = "N/A"
			
		pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
		pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='account.asp' class='linkMed' target='main'>Exit Without Saving</a>"
		
	'	onLoad = "document.editForm.firstName.focus();"
		if eCode <> "" then ' error - retrieve entered fields
			eCodeInfo = Request.Form("eCodeInfo")

	'		personalPrivacy = Request.Form("personalPrivacy")

	'		firstName = Request.Form("firstName")
	'		lastName = Request.Form("lastName")
	'		address = Request.Form("address")
	'		address2 = Request.Form("address2")
	'		city = Request.Form("city")
	'		state = Request.Form("state")
	'		zip = Request.Form("zip")
	'		country = Request.Form("country") ' countryCode 840=usa
	'		phoneNum = Request.Form("phoneNum")
	'		email = Request.Form("email")
			
	'		Validation error codes
			dim msgText(9) ' multiple message system : max of 9 codes allowed
		'	msgText(1) = "The group code you entered is not acceptable.<br>Please enter a valid group code from 1 to 9999."
			msgText(4) = "Please enter a valid email address."
			
			select case (right(eCode,1))
		'		case 1
		'			onLoad = "document.editForm.groupCode.focus();"
				case 4
					onLoad = "document.editForm.email.focus();"
			end select

		end if
		
		sexHtml = "U"
		if sex = "1" then sexHtml = "M" ' 1=male
		if sex = "2" then sexHtml = "F" ' 2=Female
		'add nonbinary 01262020
		if sex = "3" then sexHtml = "N" ' 3=Nonbinary
		
		printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "' class='linkMed'><img src='../images/system/icon_print.gif' width='18' height='18' border='0'>&nbsp;View the polar graph and narrative text results for this profile</a>"

		select case lblVersion
				
			case "13EG","13EM","13EF" ' evaluator
				lblType = "Evaluator Inventory (13EM/13EF)"
				invImage = "../images/lbl_360.gif"
				lblVerField = lblVersion & " 360&deg; ASI"
				iconName = "13eg"
				graphColor = application("graphColor360")
'				printLink = "<img src='../images/system/icon_print.gif' width='18' height='18' border='0'>&nbsp;Polar graph and narrative text results are not available for evaluator inventories"
				
			case "13AEG","13AEM","13AEF" ' evaluator
				lblType = "Aspirational Evaluator Inventory (13AEM/13AEF)"
				invImage = "../images/lbl_A-ASI_360.png"
				lblVerField = lblVersion & " Aspirational 360&deg; ASI"
				iconName = "13eg"
				graphColor = application("graphColor360")
'				printLink = "<img src='../images/system/icon_print.gif' width='18' height='18' border='0'>&nbsp;Polar graph and narrative text results are not available for evaluator inventories"
				
			case "13O"
				lblType = "Organizational Inventory (13O)"
				invImage = "../images/lbl_oasi.gif"
				lblVerField = "13O : OASI"
				iconName = "13o_male"
				if sex = "2" then iconName = "13o_female"
				graphColor = application("graphColorDefault")
				if sex = "1" then graphColor = application("graphColorOasiM")
				if sex = "2" then graphColor = application("graphColorOasiF")
				
			case "13AO"
				lblType = "Aspirational Organizational Inventory (13AO)"
				invImage = "../images/lbl_A-OASI.png"
				lblVerField = "13AO : A-OASI"
				iconName = "13o_male"
				if sex = "2" then iconName = "13o_female"
				graphColor = application("graphColorDefault")
				if sex = "1" then graphColor = application("graphColorOasiM")
				if sex = "2" then graphColor = application("graphColorOasiF")
				
			case "13AR"
				lblType = "Aspirational Individual Inventory (13AR)"
				invImage = "../images/lbl_A-ASI.png"
				lblVerField = "13AR : A-ASI"
				iconName = "13r_male"
				if sex = "2" then iconName = "13r_female"
				graphColor = application("graphColorDefault")
				if sex = "1" then graphColor = application("graphColorAsiM")
				if sex = "2" then graphColor = application("graphColorAsiF")
				
			case else ' 13R
				lblVersion = "13R"
				lblType = "Individual Inventory (13R)"
				invImage = "../images/lbl_asi.gif"
				lblVerField = "13R : ASI"
				iconName = "13r_male"
				if sex = "2" then iconName = "13r_female"
				graphColor = application("graphColorDefault")
				if sex = "1" then graphColor = application("graphColorAsiM")
				if sex = "2" then graphColor = application("graphColorAsiF")
		end select

		If ID > 0 then
			fullName = firstName & " " & lastName
			if fullName = " " then fullName = "No Name on File"
			if not activeRecord then fullName = "<strike>" & fullName & "</strike>"
			
	'		pageInfo = "<img src='../images/system/icon_system_asi_edit.gif' width='18' height='18'>&nbsp;"
			pageInfo = "<b>" & fullName & ", " & sexHtml & age
			pageInfo = pageInfo & "<br>" & pageSingle & " #" & ID
		end if
			
		pageInfo = replace(pageInfo,pageSingle,lblType)
		
		emailLink = "Email"
		if not isNull(email) and email <> "" then emailLink = "<a href='mailto:" & email & "' class='formFieldLink'>Email</a>"

		pageIconHtml = "<img src='../images/system/icon_system_asi_edit.gif' width='18' height='18' border='0'>"
	else
		onLoad = ""
	end if
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="javascript">
<!--
	function send() {
		if (validate()) { document.editForm.submit(); }  // Submit form
	    return;
		}// send

	function validate() {
		form = document.editForm;
					
		return true;
		}// validate

//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">
<link rel="stylesheet" href="../resource_center.css" type="text/css">

<style>
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>">

<%
	if not personalPrivacy then
%>
<div align='center'><center>
<table class='tableStyle1i' width='<%=tableWidth+extraWidth%>' cellpadding='0' cellspacing='0'>
  <tr>
    <td align='left' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<form method="post" action="<%=frameName%>_update.asp?ID=<%=ID%>" ID="editForm" name="editForm">

<div align="center"><center>
<table class="tableStyle2i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr>
	<td width="<%=tableWidth%>"><img src='../images/spacer.gif' width="<%=tableWidth%>" height="1"></td>
  </tr>
<%
	call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
%>
  <tr>
	<td colspan='<%=colSpan%>'><%=pageInfo%><br>&nbsp;</td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>">
<%
	if ID > 0 then
		if asiLanguage <> "840" then
			Response.Write( "<font color='#996600'>Submitted in " & getCountryName(asiLanguage) & "</font><br>")
		end if
		
		Response.Write("This Assessment was added to the database on " & dateAdded & ", " & lblTime & ".")' and last updated " & dateUpdated & ".")

		if not activeRecord then
			dateDeletedText = dateDeleted
			if not isDate(dateDeleted) then dateDeletedText = "<i>Date Unknown</i>"
			
			deletedByAdminIDText = getAdminName(deletedByAdminID) ' ../functions_extras
			
			Response.Write("<br>This Inventory was <b>De-Activated</b> on " & dateDeletedText & " by " & deletedByAdminIDText )
		end if
	end if
%>
	</td>
  </tr><!--
  <tr>
	<td colspan='<%=colSpan%>'><a href='../instruments/results.asp?passLevel=results&view=true&ID=<%=ID%>&lastName=<%=lastName%>' class='linkMed'><img src='../images/system/icon_print.gif' width='18' height='18' border='0'>&nbsp;View the polar graph and narrative text results for this profile</a></td>
  </tr>-->
  <tr>
	<td colspan='<%=colSpan%>'><%=printLink%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href='../<%=application("graphFolder")%>/graph_setup.asp?ID=<%=ID%>&gc=<%=groupCode%>' class='linkMed'><img src='../images/system/icon_graph_<%=iconName%>.gif' width='18' height='18' border='0'>&nbsp;View the large polar graph for this profile</a></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><a href="reports_group_summary.asp?gc=<%=groupCode%>" class="linkMed"><img src="../images/system/icon_system_reports_group.gif" width="18" height="18" border='0'>&nbsp;View all group <%=groupCode%> participants</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="formField" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td width="<%=tableWidth-550%>"><img src='../images/spacer.gif' width="<%=tableWidth-550%>" height="1"></td>
    <td width="200"><img src='../images/spacer.gif' width="200" height="1"></td>
    <td width="350"><img src='../images/spacer.gif' width="350" height="1"></td>
  </tr>
  <tr>
	<td height="22">&nbsp;L-BL version:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><%=lblVerField%></td>
	<td rowspan="12" align="center" valign="top">
<%
	if ID > 0 then
		Response.Write("<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'>")

		if PGRAPH=99 then
			graphImgTag = createPolarGraphImgTag(graphColor,graphColor,brushStyle,"medium","t")
			ljust=""
'			for c=1 to 12
'				ljust = ljust & "&nbsp;"
'			next
			response.write ljust & graphImgTag
		else

			set Image = Server.CreateObject("AspImage.Image") ' Set Image here, not in function because the AspImage object can only be created once
			graphName = createGraph(graphColor,graphColor,brushStyle,"medium") ' ssi/graph.asp, draws and saves graph then returns the graph name
			set Image = nothing
				
			imageUrl = "../" ' local web
			if session("onWeb") then imageUrl = "http://www." & application("domainName") & "/"
			URLArray = Split(Request.ServerVariables("URL"), "/")
			if URLArray(1) = "_stage" then imageUrl = imageUrl & URLArray(1) & "/"
			newGraphUrl = imageUrl & "results/graphs/" & graphName
			Response.Write ("<img src='" & newGraphUrl & "' border='0'>")
		end if
		
	else ' New record, no graph
		Response.Write("<img src='../images/spacer.gif' width='10' height='60'><br><img src='" & invImage & "' border='0'>")  	
	end if ' ID <> 0	%></a>
	</td>
  </tr>
<%
	allowEdit = false
	if allowEdit then
%>
  <tr>
	<td height="22">&nbsp;First name:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="firstName" size="20" tabindex="1" value="<%=firstName%>"></td>
  </tr>
  <tr>
	<td height="22">&nbsp;Last name:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="lastName" size="20" tabindex="2" value="<%=lastName%>"></td>
  </tr>
  <tr>
	<td height="22">&nbsp;Address:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="address" size="20" tabindex="5" value="<%=address%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;Address2:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="address2" size="20" tabindex="6" value="<%=address2%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;City:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="city" size="20" tabindex="7" value="<%=city%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;State:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="state" size="20" tabindex="8" value="<%=state%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;Zip code:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="zip" size="20" tabindex="9" value="<%=zip%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;Country:&nbsp;</td>
	<td><%call showCountries("country",country)%></td>
  </tr>
  <tr>
	<td height="22">&nbsp;<%=emailLink%>:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="email" size="20" tabindex="11" value="<%=email%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;Phone #:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="phoneNum" size="20" tabindex="12" value="<%=phoneNum%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;Personal info:&nbsp;</td>
	<td><input type="checkbox" value='true' name="personalPrivacy" <%if personalPrivacy then Response.Write(" checked")%>>&nbsp;Yes, keep personal contact info hidden from Certified Practitioners</td>
  </tr>
</table>
</center></div>
  
<div align="center"><center>
<table class="formField" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' align='center'>&nbsp;</td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><font class='fontHeading'><%=pageInfoExitHtml%></font></td>
    <td align='right'><%=pageInfoSaveHtml%></td>
  </tr>
</table>
</center></div>

<%
		else ' display info only
%>
  <tr>
	<td height="22">&nbsp;First name:&nbsp;</td>
	<td><%=firstName%></td>
  </tr>
  <tr>
	<td height="22">&nbsp;Last name:&nbsp;</td>
	<td><%=lastName%></td>
  </tr>
  <tr>
	<td height="22">&nbsp;Address:&nbsp;</td>
	<td><%=address%></td>
  </tr>
  <tr>
	<td height="22">&nbsp;Address2:&nbsp;</td>
	<td><%=address2%></td>
  </tr>
  <tr>
	<td height="22">&nbsp;City:&nbsp;</td>
	<td><%=city%></td>
  </tr>
  <tr>
	<td height="22">&nbsp;State:&nbsp;</td>
	<td><%=state%></td>
  </tr>
  <tr>
	<td height="22">&nbsp;Zip code:&nbsp;</td>
	<td><%=zip%></td>
  </tr>
  <tr>
	<td height="22">&nbsp;Country:&nbsp;</td>
	<td><%=getCountryName(country)%></td>
  </tr>
  <tr>
	<td height="22">&nbsp;<%=emailLink%>:&nbsp;</td>
	<td><%=email%></td>
  </tr>
  <tr>
	<td height="22">&nbsp;Phone #:&nbsp;</td>
	<td><%=phoneNum%></td>
  </tr>
  <tr>
	<td height="22">&nbsp;Personal info:&nbsp;</td>
	<td><%if personalPrivacy then Response.Write("User requests contact info is kept from group leader") else Response.Write("Group leader may view personal contact info")%></td>
  </tr>
  <tr>
	<td height="22">&nbsp;IP Address:&nbsp;</td>
	<td><%=ipAddr%></td>
  </tr>
</table>
</center></div>
<%
	end if
%>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

</form>
<%
	else
%>
	<center>
		<br><p><b>Participant requested privacy</b></p>
	</center>
<%
	end if
%>
<!--#include virtual='/ssi/footer.asp'-->

<img src='../images/spacer.gif' width='1' height='400'>

</body>
</html>
