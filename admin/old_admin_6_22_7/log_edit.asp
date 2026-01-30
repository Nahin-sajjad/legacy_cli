<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com
	
	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("../login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "Group Log Entry"
	frameName = "log"
	tableWidth = 600
	colspan = 4

	pageTitle = "Group Log"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	eCode = Request.QueryString("eCode")
'	An logID or gc must be in the URL
	logID = Request.QueryString("logID")
	if logID = "" or not isNumeric(logID) then ' no logID, check for gc
		groupCode = Request.QueryString("gc")
		if groupCode = "" or not isNumeric(groupCode) then
			set rsDB = nothing
			Response.Redirect( frameName & ".asp?msgCode=9&search=hold")
		end if
		
		groupCode = cInt(groupCode)
		logID = -1
		SQL = "SELECT info.logID FROM info WHERE groupCode=" & groupCode
		rsDB.Open SQL, logConn,0,1
		if not rsDB.BOF and not rsDB.EOF then logID = rsDB("logID")
		rsDB.Close
		else ' logID passed in
			logID = cInt(logID)
			groupCode = -1 ' Set groupCode from DB
			SQL = "SELECT info.groupCode FROM info WHERE logID=" & logID
			rsDB.Open SQL, logConn,0,1
			if not rsDB.BOF and not rsDB.EOF then groupCode = rsDB("groupCode")
			rsDB.Close
			if logID = 0 then groupCode = 0 ' new record allowed
	end if

	if logID = -1 then
		set rsDB = nothing
		Response.Redirect( frameName & ".asp?msgCode=10&search=hold")
	end if

	if groupCode = -1 then
		set rsDB = nothing
		Response.Redirect( frameName & ".asp?msgCode=11&search=hold")
	end if
	
	if logID > 0 then ' existing record
		session("menuGroupCode") = groupCode
		onLoadMenu = "parent.nav.document.menuGroupCode.searchText.value='" & groupCode & "';"
		
		if eCode = "" then ' no error - first time to page - set fields from db
			SQL = "SELECT info.*, infoInfo.* FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE info.logID=" & logID
			rsDB.Open SQL, logConn,0,1
			if rsDB.BOF and rsDB.EOF then ' no record found
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect(frameName & ".asp?msgCode=0&search=hold")		
			end if	
			
			ID = rsDB("ID") ' group leader account.ID
			dateAdded = rsDB("dateAdded")
			activeRecord = rsDB("activeRecord")
			dateUpdated = rsDB("dateUpdated")
			
			dateCollected = rsDB("dateCollected")
			dateClosed = rsDB("dateClosed")
			dateEnd = rsDB("dateEnd") ' estimated close date
						
	'		logID = rsDB("logID")
	'		groupCode = rsDB("groupCode")	
			groupName = rsDB("groupName")
			
			userName = rsDB("userName")
			password = rsDB("password")
			
			notes = rsDB("notes")
			
			asiAllowed = rsDB("asiAllowed") ' a group username / password will allow inventory access
			oasiAllowed = rsDB("oasiAllowed") ' a group username / password will allow inventory access
			assetAllowed = rsDB("assetAllowed") ' a group username / password will allow inventory access
			resultsAccess = rsDB("resultsAccess") ' a user from this group can view and print their results
			userPrivacy = rsDB("userPrivacy") ' Participant personal data kept private from group leaders

			asiUsers = rsDB("asiUsers")
			oasiUsers = rsDB("oasiUsers")
			assetUsers = rsDB("assetUsers")
			
'			Counts display only - not editable - Calculated thru admin/tools_recalc.asp routine			
			asiCount = rsDB("asiCount")
			asiCountM = rsDB("asiCountM")
			asiCountF = rsDB("asiCountF")
			asiCountU = rsDB("asiCountU")
			oasiCount = rsDB("oasiCount")
			assetCount = rsDB("assetCount")
			
	'		coverSheet = rsDB("coverSheet")
	'		formUsed = rsDB("formUsed")
	'		extraDemog = rsDB("extraDemog") ' keep
	'		codeSheet = rsDB("codeSheet")
	'		printoutFile = rsDB("printoutFile")
			
			deletedByAdminID = rsDB("deletedByAdminID")
			dateDeleted = rsDB("dateDeleted")
			
			rsDB.close
		end if ' if eCode = ""
	
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<b>Editing " & pageSingle & " #" & groupCode
		if session("adminAccess") then pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		if not activeRecord then pageInfoDeleteHtml = ""
		
		fullName = groupName
		if fullName = "" or isNull(fullName) then fullName = "No Name on File"
		if not activeRecord then fullName = "<strike>" & fullName & "</strike>"
		pageInfo = pageInfo & ", " & fullName
		
		viewGroupHtml = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_log_display.gif' border='0' width='18' height='18'>&nbsp;View Group " & groupCode & " Details</a>"
		viewSummaryHtml = "&nbsp;&nbsp;&nbsp;&nbsp;<a href='../" & application("cartFolder") & "/reports_group_summary.asp?gc=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_reports_group.gif' width='18' height='18' border='0'>&nbsp;View the Group " & groupCode & " Summary Report</a>"
		recalcGroupHtml = "<a href=""javascript:recalcGroup('../admin/tools_recalc.asp?groupCode=" & groupCode & "');"" class='linkMed'><img src='../images/system/icon_system_tools.gif' border='0' width='18' height='18'>&nbsp;Recalculate Group " & groupCode & " Tool</a>"
		viewInvoicesHtml = "<br><a href='orders.asp?search=yes&searchField=groupCode&searchText=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_orders.gif' border='0' width='18' height='18'>&nbsp;View Group " & groupCode & " Orders and Invoices</a>"
		
		else ' logID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b>Adding a new " & pageSingle & "</b>"
			if eCode = "" then ' set defaults
				ID = Request.QueryString("ID") ' account.ID must be set
		'		if ID = "" or not isNumeric(ID) then Response.Redirect("log.asp?msgCode=12")
				if ID = "" or not isNumeric(ID) then Response.Redirect("leaders.asp?msgCode=7")
				
				SQL = "SELECT MAX(info.groupCode) AS highGroup FROM info WHERE groupCode < 900"
				rsDB.Open SQL,logConn,0,1 ' find next available code to suggest
				if not rsDB.BOF and not rsDB.EOF then groupCode = rsDB("highGroup") + 1
				rsDB.close
		
				dateAdded = date()
				activeRecord = true
				asiAllowed = true
				formUsed = "Web File"
				
				cID = Request.QueryString("cID")
				if cID <> "" and isNumeric(cID) then ' get info from group request lead
		'			accountNotes stored in their own table
					notes = getAccountNotes(cID) ' ssi/functions_extras
					rsDB.Open "SELECT groupInfo.* FROM groupInfo WHERE ID=" & cID, recordsConn, 0,1
					if not rsDB.bof and not rsDB.eof then
						groupName = rsDB("groupName")
				'		groupTypeID = rsDB("groupTypeID")
						resultsAccess = rsDB("resultsAccess")
				'		userPrivacy = rsDB("userPrivacy")
						
						asiUsers = rsDB("asiUsers") + rsDB("doubleUsers")
						oasiUsers = rsDB("oasiUsers") + rsDB("doubleUsers")
						assetUsers = rsDB("assetUsers")
						if asiUsers > 0 then asiAllowed = true
						if oasiUsers > 0 then oasiAllowed = true
						if assetUsers > 0 then assetAllowed = true
						
					'	starterKit = rsDB("starterKit")
						dateCollected = rsDB("dateStart")
						dateEnd = rsDB("dateEnd")
					end if
					rsDB.close
					
				end if
	
			end if ' if eCode = ""
	end if ' logID > 0
		
'	if not isDate(dateAdded) then dateAdded = date()
	if not isDate(dateAdded) then dateAdded = "N/A"
	
	onLoad = "document.editForm.groupName.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		eCodeInfo = Request.Form("eCodeInfo")
		dateAdded = Request.Form("dateAdded")
		activeRecord = Request.Form("activeRecord")
		dateUpdated = Request.Form("dateUpdated")
		
		dateCollected = Request.Form("dateCollected")
		dateClosed = Request.Form("dateClosed")
		dateEnd = Request.Form("dateEnd")
		
		ID = Request.Form("ID")
		cID = Request.Form("cID") ' if a request is being converted
		groupCode = Request.Form("groupCode")
		groupName = Request.Form("groupName")
		userName = Request.Form("userName")
		password = Request.Form("password")
		leaderName = Request.Form("leaderName")
		leaderEmail = Request.Form("leaderEmail")
		leaderPhone = Request.Form("leaderPhone")
		notes = Request.Form("notes")
			
		asiAllowed = Request.Form("asiAllowed")
		oasiAllowed = Request.Form("oasiAllowed") ' a group username / password will allow inventory access
		assetAllowed = Request.Form("assetAllowed") ' a group username / password will allow inventory access
		resultsAccess = Request.Form("resultsAccess")
		userPrivacy = Request.Form("userPrivacy")

		asiUsers = Request.Form("asiUsers")
		oasiUsers = Request.Form("oasiUsers")
		assetUsers = Request.Form("assetUsers")
		
'		Counts display only - not editable - Calculated thru admin/tools_recalc.asp routine			
		asiCount = Request.Form("asiCount")
		asiCountM = Request.Form("asiCountM")
		asiCountF = Request.Form("asiCountF")
		asiCountU = Request.Form("asiCountU")
		oasiCount = Request.Form("oasiCount")
		assetCount = Request.Form("assetCount")
	
	'	coverSheet = Request.Form("coverSheet")
	'	formUsed = Request.Form("formUsed")
	'	extraDemog = Request.Form("extraDemog")
	'	codeSheet = Request.Form("codeSheet")
	'	printoutFile = Request.Form("printoutFile")
			
		deletedByAdminID = Request.Form("deletedByAdminID")
		dateDeleted = Request.Form("dateDeleted")

'		Validation error codes
		dim msgText(7) ' multiple message system : max of 9 codes allowed
		msgText(1) = "The group code you entered is not acceptable.<br>Please enter a valid group code from 1 to 9999."
		msgText(2) = "The group name must be at least five characters long."
		msgText(3) = "The group code you selected has been assigned already.<br>Please choose another group number or <a href='log_edit.asp?gc=" & eCodeInfo & "' class='linkMed'>edit the group " & eCodeInfo & " log entry</a>."
		msgText(4) = "The password you chose is not acceptable,<br>please choose another."
		msgText(5) = "Please enter a valid date when this group was started."
		msgText(6) = "A username and password is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the username."
		msgText(7) = "A username and password is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the password."

		select case (right(eCode,1))
			case 1,3
				onLoad = "document.editForm.groupCode.focus();"
			case 2
				onLoad = "document.editForm.groupName.focus();"
			case 4,7
				onLoad = "document.editForm.password.focus();"
			case 5
				onLoad = "document.editForm.dateCollected.focus();"
			case 6
				onLoad = "document.editForm.userName.focus();"
		end select
	end if
	
			
	leaderName = getGroupLeaderName("",ID) ' functions_record_display
	if isNull(leaderName) or leaderName = "" then leaderName = "No leader name on file"
	leaderEmail = getGroupLeaderEmail(ID) ' functions_record_display
	leaderPhone = getGroupLeaderPhone(ID) ' functions_record_display
		
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"
	if isNumeric(groupCode) and groupCode > "0" then pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>Exit Without Saving</a>"
	
'	emailLinkIcon = "<a href='mailto:" & leaderEmail & "'><img src='../images/system/icon_envelope.gif' border='0' alt='Email " & leaderEmail & "'></a>"
	emailLink = "<a href='mailto:" & leaderEmail & "' class='linkMed'>Leaders email</a>"
	if isNull(leaderEmail) or leaderEmail = "" then emailLink = ""
	
	emailAddressLink = "<a href='mailto:" & leaderEmail & "' class='linkMed'>" & leaderEmail & "</a>"
	if isNull(leaderEmail) or leaderEmail = "" then emailAddressLink = ""
	
'	If this is not an admin logged in, restrict group leaders to one group
	if not session("adminAccess") and session("groupCode") <> groupCode then Response.Redirect("menu_group_leader.asp?msgCode=1")
		
	leaderNameLink = ""
'	if ID > "0" then leaderNameLink = "<a href='leaders_edit.asp?ID=" & ID  & "' class='formFieldLink'><img src='../images/system/icon_system_leaders_edit.gif' width='18' height='18' border='0'>&nbsp;" & leaderName  & "</a>"
	if ID > "0" then leaderNameLink = "<a href='leaders_edit.asp?ID=" & ID  & "' class='formFieldLink'>Group leader</a>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
	function send() {
		document.editForm.userName.value = document.editForm.userName.value.toLowerCase();
		document.editForm.password.value = document.editForm.password.value.toLowerCase();
		if (validate()) { document.editForm.submit(); }  // Submit form
		return;
		}// send

	function validate() {
		form = document.editForm;
		// groupName
		if ( form.groupName.value.length < 5 ) {
			alert ("The group name must be at least five characters long.");
			form.groupName.focus();
			form.groupName.select();
			return false;
			}
		// groupCode
		if ( form.groupCode.value < 1 || form.groupCode.value > 9999 ) {
			alert ("Please enter a valid group code from 1 to 9999.");
			form.groupCode.focus();
			form.groupCode.select();
			return false;
			}

		return true;
		}// validate

	function deleteRecord() {
		if (confirm("You are about to delete this <%=pageSingle%> and the action is permanent. Do you wish to proceed?")) {
			document.deleteForm.submit();
			}
		}// deleteRecord()
	
	function recalcGroup(subURL) {
		if (confirm("You are about to recalculate the record count totals for this group and any changes made on this page will not be saved. (The entire group log is automatically recalculated nightly.) Do you wish to proceed?")) {
			location.href = subURL;
			}
		}// recalcLog()
		
	function setTodaysDate(fieldName) {
		document.editForm [fieldName].value = '<%=date()%>';
		} // setTodaysDate
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 70px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 460px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 80px; width: 460px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad & onLoadMenu%>" background="../images/background.gif" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->
  
<form method="post" action="<%=frameName%>_update.asp?logID=<%=logID%>" id="editForm" name="editForm">
<input type="hidden" name="dateAdded" value="<%=dateAdded%>">
<input type="hidden" name="dateUpdated" value="<%=dateUpdated%>">
<input type="hidden" name="activeRecord" value="<%=activeRecord%>">
<input type="hidden" name="cID" value="<%=cID%>">

<div align="center"><center>
<table class="tableStyle2a" border="0" cellspacing="0" cellpadding="0" width="<%=tableWidth%>">
  <tr class="heading1">
	<td width="120"><img src="../images/spacer.gif" width="120" height="1"></td>
	<td width="160"><img src="../images/spacer.gif" width="160" height="1"></td>
	<td width="<%=tableWidth-400%>"><img src="../images/spacer.gif" width="<%=tableWidth-400%>" height="1"></td>
	<td width="120"><img src="../images/spacer.gif" width="120" height="1"></td>
  </tr>
  <tr class="heading1">
    <td class="tableStyle2aDiv" colspan="<%=colSpan-2%>" height="26"><%=basePageTitle%><%=pageTitle%></td>
    <td class="tableStyle2aDiv" colspan="2" align="right"><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="<%=tableWidth%>" height="2"><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><br><%=viewGroupHtml%><%=viewSummaryHtml%><%=viewInvoicesHtml%>&nbsp;</td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>">
<%
	if logID > 0 then
		
		Response.Write("This Group was added to the database on " & dateAdded & " and was last updated on " & dateUpdated & ".")

		if not activeRecord then
			dateDeletedText = dateDeleted
			if not isDate(dateDeleted) then dateDeletedText = "<i>Date Unknown</i>"
			
			deletedByAdminIDText = getAdminName(deletedByAdminID) ' ../functions_extras
			
			Response.Write("<br>This Group Log Entry was <b>De-Activated</b> on " & dateDeletedText & " by " & deletedByAdminIDText )
			Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:document.editForm.activeRecord.value='true';document.editForm.submit();"" class='linkMed'>Re-Activate</a>" )
	'		else
	'			Response.Write("<input type='hidden' name='activeRecord' value='true'>" & chr(10))
		end if
	end if
%>
	</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  
<%
	call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
%>
  <tr class="formField">
	<td height="22">Date collected:&nbsp;<font class="formFieldReq">*</font></td>
	<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatShort" name="dateCollected" size="4" value="<%=dateCollected%>"><%if isNull(dateCollected) or dateCollected = "" then Response.Write("&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:setTodaysDate('dateCollected');"" class='linkMed'>Enter todays date</a>")%>&nbsp;&nbsp;<font class="formFieldReq">* Required fields</font></td>
  </tr>
  <tr class="formField">
	<td height="22">Ending date:&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatShort" name="dateEnd" size="4" value="<%=dateEnd%>">&nbsp;&nbsp;<font class="fontSmall">(Approximate date the group should be closed)</font></td>
  </tr>
  <tr class="formField">
	<td height="22">Date closed:&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatShort" name="dateClosed" size="4" value="<%=dateClosed%>">&nbsp;&nbsp;<font class="fontSmall">(Actual date the group has closed)</font>&nbsp;&nbsp;<%if isNull(dateClosed) or dateClosed = "" then Response.Write("&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:setTodaysDate('dateClosed');"" class='linkMed'>Enter todays date</a>")%></td>
  </tr>
  <tr class="formField">
	<td height="22">Group name:&nbsp;<font class="formFieldReq">*</font></td>
	<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatLong" name="groupName" size="45" maxlength="100" value="<%=groupName%>"></td>
  </tr>
  <tr class="formField">
	<td height="22">Group code:&nbsp;<font class="formFieldReq">*</font></td>
	<td colspan='<%=colSpan-1%>'>
<%	if logID = 0 then ' new log entry, allow group code to be edited	%>	  
		<input type="text" class="editFormTextFormatShort" name="groupCode" size="4" value="<%=groupCode%>" onFocus="document.editForm.groupCode.select();">&nbsp;&nbsp;<font class="fontSmall">(Suggested group code)</font>
<%		else ' existing log entry, display group code only		%>
			<%=groupCode%>&nbsp;<img src="../images/spacer.gif" width="20" height="18"><%=viewGroupHtml%>
			<input type="hidden" name="groupCode" value="<%=groupCode%>">
<%	end if			%></td>
  </tr>
  <tr class="formField">
	<td height="22">Username:&nbsp;<font class="formFieldReq"></font></td>
	<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="userName" size="15" maxlength="15" value="<%=userName%>">&nbsp;&nbsp;<font class="fontSmall">(Required for participants to use an Inventory online)</font></td>
  </tr>
  <tr class="formField">
	<td height="22">Password:&nbsp;<font class="formFieldReq"></font></td>
	<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="password" size="15" maxlength="15" value="<%=password%>">&nbsp;&nbsp;<font class="fontSmall">(Required for participants to use an Inventory online)</font></td>
  </tr>
  
  <input type="hidden" name="leaderName" value="<%=leaderName%>">
  
  <tr class="formField">
	<td height="22"><%=leaderNameLink%>:&nbsp;</td>
	<td colspan="<%=colSpan-1%>">
<%
'	display group leader select drop down menu
	response.write("<select class='editFormSelectFieldFormat' name='ID'>" & chr(10))
	Response.Write("<option value=''>- Select a Group Leader</option>" & chr(10))
'	Use special SQL to display a leader in the menu if they are in-active
	SQL = "SELECT account.ID, account.firstName, account.lastName FROM account WHERE accountType=2 AND (activeRecord=true OR ID=" & ID & ") ORDER BY firstName"
	rsDB.open SQL, recordsConn, 0, 1
	while not rsDB.eof
		Response.Write("<option value='" & rsDB("ID") & "'")
		if cStr(ID) = cStr(rsDB("ID")) then Response.Write(" selected")
		Response.Write(">" & rsDB("firstName") & " " & rsDB("lastName") & "</option>" & chr(10))
		rsDB.movenext
	wend
	rsDB.close
	Response.Write("</select>" & chr(10))
	
	set rsDB = Nothing
%>
	</td>
  </tr>
  <tr class="formField">
	<td height="22"><%=emailLink%>:&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><input type="hidden" name="leaderEmail" value="<%=leaderEmail%>"><%=emailAddressLink%></td>
  </tr>
  <tr class="formField">
	<td height="22">Leaders phone#:&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><input type="hidden" name="leaderPhone" value="<%=leaderPhone%>"><%=leaderPhone%></td>
  </tr>   
  <tr class="formField">
	<td height="22">Notes:&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><textarea rows="6" class="editFormTextAreaFormat" name="notes" cols="45"><%=notes%></textarea></td>
  </tr>
  <tr class="formField">
	<td height="22">ASI Access:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type="checkbox" name="asiAllowed" value="true" <%if asiAllowed then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows use of the ASI Inventory with the assigned username and password)</small></td>
  </tr>
  <tr class="formField">
	<td height="22">OASI Access:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type="checkbox" name="oasiAllowed" value="true" <%if oasiAllowed then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows use of the OASI Inventory with the assigned username and password)</small></td>
  </tr>
  <tr class="formField">
	<td height="22">ASSET Access:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type="checkbox" name="assetAllowed" value="true" <%if assetAllowed then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows use of the ASSET Inventory with the assigned username and password)</small></td>
  </tr>
  <tr class="formField">
	<td height="22">Results access:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type="checkbox" name="resultsAccess" value="true" <%if resultsAccess then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows a person part of this group to view results online for free)</small></td>
  </tr>
  <tr>
	<td height='22'>User privacy:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><input type='checkbox' name='userPrivacy' value='true' <%if userPrivacy then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Personal data for participants is ALWAYS kept private from the group leader)</td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <tr>
    <td class="tableStyle2aDiv" colspan="<%=colSpan%>" align="center">&nbsp;</td>
  </tr>
  <tr class="heading1">
    <td colspan="<%=colSpan-2%>" ><font class="fontHeading"><%=pageInfoExitHtml%></font></td>
    <td colspan="2" align="right"><%=pageInfoSaveHtml%></td>
  </tr><!--
  <tr>
	<td colspan="<%=colSpan%>">	<img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>-->
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>

<input type="hidden" name="asiCountM" value="<%=asiCountM%>">
<input type="hidden" name="asiCountF" value="<%=asiCountF%>">
<input type="hidden" name="asiCountU" value="<%=asiCountU%>">
<input type="hidden" name="asiCount" value="<%=asiCount%>">
<input type="hidden" name="oasiCount" value="<%=oasiCount%>">
<input type="hidden" name="assetCount" value="<%=assetCount%>">

  <tr class="formField">
	<td align="left" colspan="<%=colSpan%>"><b>Users in this group:</b></td>
  </tr>
  <tr class="formField">
	<td colspan="2" height="22"><u>Expected participants</u></td>
	<td colspan="2"><u>Actual Submissions</u></td>
  </tr>
  <tr class="formField">
	<td height="22">ASI's:&nbsp;</td>
	<td><input type="text" class="editFormTextFormatShort" name="asiUsers" size="4" value="<%=asiUsers%>"></td>
	<td>ASI's:&nbsp;</td>
	<td><%=asiCount%>&nbsp;&nbsp;(M<%=asiCountM%>|F<%=asiCountF%>|U<%=asiCountU%>)</td>
  </tr>
  <tr class="formField">
	<td height="22">OASI's:&nbsp;</td>
	<td><input type="text" class="editFormTextFormatShort" name="oasiUsers" size="4" value="<%=oasiUsers%>"></td>
	<td>OASI's:&nbsp;</td>
	<td><%=oasiCount%></td>
  </tr>
  <tr class="formField">
	<td height="22">ASSET's:&nbsp;</td>
	<td><input type="text" class="editFormTextFormatShort" name="assetUsers" size="4" value="<%=assetUsers%>"></td>
	<td>ASSET's:&nbsp;</td>
	<td><%=assetCount%></td>
  </tr>
  <tr class="formField">
	<td colspan='2'><%=recalcGroupHtml%></td>
	<td></td>
	<td></td>
  </tr>
  <tr>
    <td class="tableStyle2aDiv" colspan="<%=colSpan%>" align="center">&nbsp;</td>
  </tr>
  <tr class="heading1">
    <td colspan="<%=colSpan-2%>" ><font class="fontHeading"><%=pageInfoExitHtml%></font></td>
    <td colspan="2" align="right"><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr><!--
  <tr class="formField">
	<td height="22" colspan='2'></td>
	<td>Form used:&nbsp;</td>
	<td class="formField"><input type="text" class="editFormTextFormatShort" name="formUsed" size="10" value="<%=formUsed%>"></td>
  </tr>
  <tr class="formField">
	<td height="22" colspan='2'></td>
	<td>Cover sheet:&nbsp;</td>
	<td class="formField"><input type="checkbox" name="coverSheet" value="true" <%if coverSheet then Response.Write(" checked")%>>Yes</td>
  </tr>
  <tr class="formField">
	<td height="22" colspan='2'></td>
	<td>Extra demographics:&nbsp;</td>
	<td class="formField"><input type="checkbox" name="extraDemog" value="true" <%if extraDemog then Response.Write(" checked")%>>Yes</td>
  </tr>
  <tr class="formField">
	<td height="22" colspan='2'></td>
	<td>Code sheet:&nbsp;</td>
	<td class="formField"><input type="checkbox" name="codeSheet" value="true" <%if codeSheet then Response.Write(" checked")%>>Yes</td>
  </tr>
  <tr class="formField">
	<td height="22" colspan='2'></td>
	<td>Printout on file:&nbsp;</td>
	<td class="formField"><input type="checkbox" name="printoutFile" value="true" <%if printoutFile then Response.Write(" checked")%>>Yes</td>
  </tr>
  <tr>
    <td class="tableStyle2aDiv" colspan="<%=colSpan%>" align="center">&nbsp;</td>
  </tr>
  <tr class="heading1">
    <td colspan="<%=colSpan-2%>" ><font class="fontHeading"><%=pageInfoExitHtml%></font></td>
    <td colspan="2" align="right"><%=pageInfoSaveHtml%></td>
  </tr>-->
</table>
</center></div>

</form>

<form method="post" action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type="hidden" name="box1" value="<%=groupCode%>">
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
