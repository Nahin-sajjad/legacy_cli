<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com
	
	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("../login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "Group Log Entry"
	frameName = "log"
	tableWidth = 600
	colspan = 4

	pageTitle = "Group Log:"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	eCode = Request.QueryString("eCode")
'	An ID or gc must be in the URL
	ID = Request.QueryString("ID")
	if ID = "" or not isNumeric(ID) then ' no ID, check for gc
		groupCode = Request.QueryString("gc")
		if groupCode = "" or not isNumeric(groupCode) then
			set rsDB = nothing
			Response.Redirect( frameName & ".asp?msgCode=9&search=hold")
		end if
		
		groupCode = cInt(groupCode)
		ID = -1
		SQL = "SELECT info.ID FROM info WHERE groupCode=" & groupCode
		rsDB.Open SQL, logConn,0,1
		if not rsDB.BOF and not rsDB.EOF then ID = rsDB("ID")
		rsDB.Close
		else ' id passed in
			ID = cInt(ID)
			groupCode = -1 ' Set groupCode from DB
			SQL = "SELECT info.groupCode FROM info WHERE ID=" & ID
			rsDB.Open SQL, logConn,0,1
			if not rsDB.BOF and not rsDB.EOF then groupCode = rsDB("groupCode")
			rsDB.Close
			if ID = 0 then groupCode = 0
	end if

	if ID = -1 then
		set rsDB = nothing
		Response.Redirect( frameName & ".asp?msgCode=10&search=hold")
	end if

	if groupCode = -1 then
		set rsDB = nothing
		Response.Redirect( frameName & ".asp?msgCode=11&search=hold")
	end if
	
	if ID > 0 then ' existing record
		session("menuGroupCode") = groupCode
		onLoadMenu = "parent.nav.document.menuGroupCode.searchText.value='" & groupCode & "';"
		
		if eCode = "" then ' no error - first time to page - set fields from db
			SQL = "SELECT info.* FROM info WHERE ID=" & ID
			rsDB.Open SQL, logConn,0,1
			if rsDB.BOF and rsDB.EOF then ' no record found
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect(frameName & ".asp?msgCode=0&search=hold")		
			end if	
			
			dateAdded = rsDB("dateAdded")
			activeRecord = rsDB("activeRecord")
			dateUpdated = rsDB("dateUpdated")
			
			dateCollected = rsDB("dateCollected")
			dateClosed = rsDB("dateClosed")
						
	'		ID = rsDB("ID")
	'		groupCode = rsDB("groupCode")	
			groupName = rsDB("groupName")
			
			userName = rsDB("userName")
			password = rsDB("password")
			leaderName = rsDB("leaderName")
			leaderEmail = rsDB("leaderEmail")
			leaderPhone = rsDB("leaderPhone")
			notes = rsDB("notes")
			
			inventoryAccess = rsDB("inventoryAccess") ' a group username / password will allow inventory access
			resultsAccess = rsDB("resultsAccess") ' a user from this group can view and print their results
			
			allUsers = rsDB("allUsers")
			maleUsers = rsDB("maleUsers")
			femaleUsers = rsDB("femaleUsers")
			undefUsers = rsDB("undefUsers")
			OASI = rsDB("OASI")
			coverSheet = rsDB("coverSheet")
			formUsed = rsDB("formUsed")
			if isNull(formUsed) then formUsed = "Unknown"
			extraDemog = rsDB("extraDemog")
			codeSheet = rsDB("codeSheet")
			polarGraph = rsDB("polarGraph")
			printoutFile = rsDB("printoutFile")
			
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
		
		else ' ID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b>Adding a new " & pageSingle & "</b>"
			if eCode = "" then ' set defaults
				SQL = "SELECT MAX(info.groupCode) AS highGroup FROM info WHERE groupCode < 900"
				rsDB.Open SQL,logConn,0,1 ' find next available code to suggest
				if not rsDB.BOF and not rsDB.EOF then groupCode = rsDB("highGroup") + 1
				rsDB.close
		
				dateAdded = date()
				activeRecord = true
				inventoryAccess = true
				formUsed = "Web File"
			end if ' if eCode = ""
	end if ' ID > 0
		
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
		
		groupCode = Request.Form("groupCode")
		groupName = Request.Form("groupName")
		userName = Request.Form("userName")
		password = Request.Form("password")
		leaderName = Request.Form("leaderName")
		leaderEmail = Request.Form("leaderEmail")
		leaderPhone = Request.Form("leaderPhone")
		notes = Request.Form("notes")
			
		inventoryAccess = Request.Form("inventoryAccess")
		resultsAccess = Request.Form("resultsAccess")

		allUsers = Request.Form("allUsers")
		maleUsers = Request.Form("maleUsers")
		femaleUsers = Request.Form("femaleUsers")
		undefUsers = Request.Form("undefUsers")
		OASI = Request.Form("OASI")
		coverSheet = Request.Form("coverSheet")
		formUsed = Request.Form("formUsed")
		extraDemog = Request.Form("extraDemog")
		codeSheet = Request.Form("codeSheet")
		polarGraph = Request.Form("polarGraph")
		printoutFile = Request.Form("printoutFile")
			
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
	
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"
	if isNumeric(groupCode) and groupCode > "0" then pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>Exit Without Saving</a>"
	
	
	emailLink = "<a href='mailto:" & leaderEmail & "'><img src='../images/system/icon_envelope.gif' border='0' alt='Email " & leaderEmail & "'></a>"
	if isNull(leaderEmail) or leaderEmail = "" then emailLink = ""
	
'	If this is not an admin logged in, restrict group leaders to one group
	if not session("adminAccess") and session("groupCode") <> groupCode then Response.Redirect("menu_group_leader.asp?msgCode=1")
	
	set rsDB = Nothing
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
	
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 60px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 460px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 80px; width: 460px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad & onLoadMenu%>" background="../images/background.gif" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->
  
<form method="post" action="<%=frameName%>_update.asp?ID=<%=ID%>" id="editForm" name="editForm">
<input type="hidden" name="dateAdded" value="<%=dateAdded%>">
<input type="hidden" name="dateUpdated" value="<%=dateUpdated%>">
<input type="hidden" name="activeRecord" value="<%=activeRecord%>">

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
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="<%=tableWidth%>" height="2"><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><br>&nbsp;</td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>">
<%
	if ID > 0 then
		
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
	<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatShort" name="dateCollected" size="4" value="<%=dateCollected%>">&nbsp;&nbsp;<font class="formFieldReq">* Required fields</font></td>
  </tr>
  <tr class="formField">
	<td height="22">Date closed:&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatShort" name="dateClosed" size="4" value="<%=dateClosed%>"></td>
  </tr>
  <tr class="formField">
	<td height="22">Group name:&nbsp;<font class="formFieldReq">*</font></td>
	<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatLong" name="groupName" size="45" maxlength="100" value="<%=groupName%>"></td>
  </tr>
	<tr class="formField">
	  <td height="22">Group code:&nbsp;<font class="formFieldReq">*</font></td>
	  <td colspan="<%=colSpan-1%>" class="formField">
<%		if ID = 0 then	%>	  
			<input type="text" class="editFormTextFormatShort" name="groupCode" size="4" value="<%=groupCode%>" onFocus="document.editForm.groupCode.select();">&nbsp;&nbsp;<font class="fontSmall">(Suggested group code)</font>
<%			else		%>
				<%=groupCode%>&nbsp;<img src="../images/spacer.gif" width="20" height="18"><a href="groups_display.asp?groupCode=<%=groupCode%>" class="linkMed"><img src="../images/system/icon_system_log_display.gif" border="0" WIDTH="18" HEIGHT="18">&nbsp;View Group <%=groupCode%> Details</a>
				<input type="hidden" name="groupCode" value="<%=groupCode%>">
<%		end if			%></td>
	</tr>
    <tr class="formField">
      <td height="22">Username:&nbsp;<font class="formFieldReq"></font></td>
      <td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="userName" size="15" maxlength="15" value="<%=userName%>">&nbsp;&nbsp;<font class="fontSmall">(Required for Users to use an Inventory online)</font></td>
    </tr>
    <tr class="formField">
      <td height="22">Password:&nbsp;<font class="formFieldReq"></font></td>
      <td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="password" size="15" maxlength="15" value="<%=password%>">&nbsp;&nbsp;<font class="fontSmall">(Required for Users to use an Inventory online)</font></td>
    </tr>
    <tr class="formField">
      <td height="22">Conducted by:&nbsp;</td>
      <td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatLong" name="leaderName" size="30" maxlength="40" value="<%=leaderName%>"></td>
    </tr>
    <tr class="formField">
      <td height="22">Leaders email:&nbsp;</td>
      <td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatLong" name="leaderEmail" size="30" maxlength="50" value="<%=leaderEmail%>">&nbsp;<%=emailLink%></td>
    </tr>
    <tr class="formField">
      <td height="22">Leaders phone#:&nbsp;</td>
      <td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="leaderPhone" size="30" maxlength="30" value="<%=leaderPhone%>"></td>
    </tr>   
	<tr class="formField">
      <td height="22">Notes:&nbsp;</td>
      <td colspan="<%=colSpan-1%>"><textarea rows="6" class="editFormTextAreaFormat" name="notes" cols="45"><%=notes%></textarea></td>
    </tr>
    <tr class="formField">
      <td height="22">Active group:&nbsp;</td>
      <td colspan="<%=colSpan-1%>" class="formField"><input type="checkbox" name="inventoryAccess" value="true" <%if inventoryAccess then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows use of the inventories with the assigned username and password)</small></td>
    </tr>
	<tr class="formField">
      <td height="22">Results access:&nbsp;</td>
      <td colspan="<%=colSpan-1%>" class="formField"><input type="checkbox" name="resultsAccess" value="true" <%if resultsAccess then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows a person part of this group to view results online for free)</small></td>
    </tr>
	<tr>
      <td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"><br>
      <img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2">
      <br><img src="../images/spacer.gif" width="10" height="10"></td>
	</tr>
    <tr class="formField">
      <td align="left" colspan="2"><b>Users in this group:</b></td>
      <td height="22">OASI's in group:&nbsp;</td>
      <td class="formField"><input type="checkbox" name="OASI" value="true" <%if OASI then Response.Write(" checked")%>>Yes</td>
    </tr>
    <tr class="formField">
      <td height="22">Males:&nbsp;</td>
      <td><input type="text" class="editFormTextFormatShort" name="maleUsers" size="3" value="<%=maleUsers%>"></td>
      <td height="22">Cover sheet:&nbsp;</td>
      <td class="formField"><input type="checkbox" name="coverSheet" value="true" <%if coverSheet then Response.Write(" checked")%>>Yes</td>
    </tr>
    <tr class="formField">
      <td height="22">Females:&nbsp;</td>
      <td><input type="text" class="editFormTextFormatShort" name="femaleUsers" size="3" value="<%=femaleUsers%>"></td>
      <td height="22">Extra demographics:&nbsp;</td>
      <td class="formField"><input type="checkbox" name="extraDemog" value="true" <%if extraDemog then Response.Write(" checked")%>>Yes</td>
    </tr>
    <tr class="formField">
      <td height="22">Undefined:&nbsp;</td>
      <td><input type="text" class="editFormTextFormatShort" name="undefUsers" size="3" value="<%=undefUsers%>"></td>
      <td height="22">Code sheet:&nbsp;</td>
      <td class="formField"><input type="checkbox" name="codeSheet" value="true" <%if codeSheet then Response.Write(" checked")%>>Yes</td>
    </tr>
    <tr class="formField">
      <td height="22">Total:&nbsp;</td>
      <td><input type="text" class="editFormTextFormatShort" name="allUsers" size="3" value="<%=allUsers%>"></td>
      <td height="22">Polar graph on file:&nbsp;</td>
      <td class="formField"><input type="checkbox" name="polarGraph" value="true" <%if polarGraph then Response.Write(" checked")%>>Yes</td>
    </tr>
    <tr class="formField">
      <td height="22">Form used:&nbsp;</strong></td>
      <td><%=formUsed%>&nbsp;</td>
      <td height="22">Printout on file:&nbsp;</td>
      <td class="formField"><input type="checkbox" name="printoutFile" value="true" <%if printoutFile then Response.Write(" checked")%>>Yes</td>
    </tr>
    <input type="hidden" name="formUsed" value="<%=formUsed%>">

  <tr>
    <td class="tableStyle2aDiv" colspan="<%=colSpan%>" align="center">&nbsp;</td>
  </tr>
  <tr class="heading1">
    <td colspan="<%=colSpan-2%>" ><font class="fontHeading"><%=pageInfoExitHtml%></font></td>
    <td colspan="2" align="right"><%=pageInfoSaveHtml%></td>
  </tr>
</table>
</center></div>

</form>

<form method="post" action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type="hidden" name="box1" value="<%=groupCode%>">
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
