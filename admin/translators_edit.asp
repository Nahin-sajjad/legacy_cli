<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.4 8/6/2007

	Response.Buffer = true
'	if not session("webMasterAccess") then Response.Redirect("login.asp?task=logout")
'	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	if not session("adminAccess") then Response.Redirect("login.asp")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "translator"
	frameName = "translators"
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Translator Management"
	basePageTitle = "<a href='settings.asp' class='linkHeading'>Settings:</a>&nbsp;"
	
	eCode = Request.QueryString("eCode")
	ID = Request.QueryString("ID")
	if ID = "" or not isNumeric(ID) then Response.Redirect( frameName & ".asp?msgCode=1&search=hold")
	ID = cLng(ID)
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	if ID > 0 then
'		Always access database so orginalAdminAccess can be set
'		if eCode = "" then ' no error - first time to page - set fields from db
			SQL = "SELECT users.ID, users.activeRecord, users.dateAdded, users.userName, users.passWord, users.firstName, users.lastName, users.email, users.adminAccess, users.webMasterAccess, users.translatorLanguage FROM admin.users WHERE ID = " & ID & " and translatorAccess = 1"
			rsDB.Open SQL, adminConn, 0, 1
			if rsDB.BOF and rsDB.EOF then ' no record found	
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect(frameName & ".asp?msgCode=0&search=hold")		
			end if	

			dateAdded = rsDB("dateAdded")
			if not isDate(dateAdded) then dateAdded = date()
			activeRecord = CBool(rsDB("activeRecord"))
			
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			translatorLanguage = rsDB("translatorLanguage")
			userName = rsDB("userName")
			password = rsDB("password")
			email = rsDB("email")
			adminAccess = rsDB("adminAccess")
			webMasterAccess = rsDB("webMasterAccess")

			orginalAdminAccess = adminAcess ' set this so a high level can change a low level to a high level
			
			rsDB.close
			
'		end if ' if eCode = ""
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<font class='fontMed'><b>Editing " & pageSingle & " #" & ID & "</font></b>"
		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		
		else ' ID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<font class='fontMed'><b>Adding a new " & pageSingle & "</font></b>"
			if eCode = "" then ' set defaults
				dateAdded = date()
				activeRecord = true
			end if
	end if ' ID > 0
	
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"

	onLoad = "document.editForm.firstName.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		activeRecord = Request.Form("activeRecord")	
		firstName = Request.Form("firstName")	
		lastName = Request.Form("lastName")
		translatorLanguage =  Request.Form("translatorLanguage")
		userName = Request.Form("userName")
		password = Request.Form("password")
		email = Request.Form("email")
		adminAccess = request.form("adminAccess")
		if not adminAccess then adminAccess = false
		webMasterAccess = request.form("webMasterAccess")
		if not webMasterAccess then webMasterAccess = false
		
'		orginalAdminAccess = request.form("orginalAdminAccess")
'		if not orginalAdminAccess then orginalAdminAccess = false
		
	'	Validation error codes
		dim msgText(5) ' multi-field validation system: max of 9 codes allowed
		msgText(1) = "Please enter a first name for this account"
		msgText(2) = "Please enter a six character user name"
		msgText(3) = "Please enter a six character password"
		msgText(4) = "The password you chose is not acceptable,<br>please choose another"
		msgText(5) = "Please enter a numeric customer account ID to link to"
		
		select case (right(eCode,1))
			case 1
				onLoad = "document.editForm.firstName.focus();"
			case 2
				onLoad = "document.editForm.userName.focus();"
			case 3,4
				onLoad = "document.editForm.password.focus();"
		end select	
	end if
	
	allowEdit = false
	if session("adminID") = ID then allowEdit = true ' edit own account always
	if session("adminAccess") and not adminAccess then allowEdit = true ' allow an admin to edit all non-admin
	if session("adminAccess") and adminAccess and ID=0 then allowEdit = true ' allow an admin to add a new admin
	if session("adminAccess") and not orginalAdminAccess and ID > 0 then allowEdit = true ' allow an admin to change low to high level
	if session("webMasterAccess") then allowEdit = true ' web Master can edit all
	if not allowEdit then Response.Redirect("login.asp?task=logout")
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
	function send() {
		if (validate(document.editForm)) {
				document.editForm.submit();  // Submit form
				}
		return;
		}

	function validate(form) {

	// firstName
		if (form.firstName.value.length < 1 ) {
			alert("Please enter a first name for this translator.");
			form.firstName.focus();
			form.firstName.select();
			return (false);
			}

	// lastName
		if (form.lastName.value.length < 1 ) {
			alert("Please enter a last name for this translator.");
			form.lastName.focus();
			form.lastName.select();
			return (false);
			}

	// translatorLanguage
		if (form.translatorLanguage.value.length < 1 ) {
			alert("Please select a language for this translator.");
			form.translatorLanguage.focus();
			return (false);
			}

<%	if not session("adminAccess") then %>
	// userName
		if (form.userName.value.length < 6 ) {
			alert("Please enter a six character username.");
			form.userName.focus();
			form.userName.select();
			return (false);
			}
			
	// password
		if (form.password.value.length < 6 ) {
			alert("Please enter a six character password.");
			form.password.focus();
			form.password.select();
			return (false);
			}
<%	end if	%>

		return true;
		}// validate

	function deleteRecord() {
		if (confirm("You are about to delete this <%=pageSingle%> and the action is permanent. Do you wish to proceed?")) {
			document.deleteForm.submit();
			}
		}// deleteRecord()
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 120px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 220px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='<%=tableWidth-240-195%>'><img src='../images/spacer.gif' width='<%=tableWidth-240-195%>' height='1'></td>
	<td width='240'><img src='../images/spacer.gif' width='240' height='1'></td>
	<td width='195'><img src='../images/spacer.gif' width='195' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><br>&nbsp;</td>
  </tr>
  
<form method='post' action='<%=frameName%>_update.asp?ID=<%=ID%>' id='editForm' name='editForm'>

<%
	call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
%>
  <tr class='formField'>
	<td height='22'>&nbsp;First name:&nbsp;<font class='formFieldReq'>*</font></td>
	<td colspan='<%=colSpan-1%>'><input class='editFormTextFormat' type='text' name='firstName' size='20' value="<%=firstName%>" maxlength='30'>&nbsp;&nbsp;<font class='formFieldReq'>* Required fields</font></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Last name:&nbsp;<font class='formFieldReq'>*</font></td>
	<td colspan='<%=colSpan-1%>'><input class='editFormTextFormat' type='text' name="lastName" size='20' value="<%=lastName%>" maxlength='30'></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Language:&nbsp;<font class='formFieldReq'>*</font></td>
	<td colspan='<%=colSpan-1%>'>
    <select class='editFormSelectFieldFormat' name="translatorLanguage" size="1">
	<option value="">- select a language</option>
<%
	    SQL = "SELECT languages.lang_id, languages.description FROM language.languages ORDER BY description"
		rsDB.Open SQL, languageConn, 0,1
	    while not rsDB.EOF
			Response.Write("<option value='" & rsDB("lang_id") & "'" )
			If translatorLanguage = cStr(rsDB("lang_id")) then Response.Write(" selected") end if
			Response.Write(">" & rsDB("description") & "</option>" & chr(10))
			rsDB.MoveNext
		wend
		rsDB.Close
		
%>
	</select></td>
  </tr>
<%
	if not activeRecord and session("webMasterAccess") then
%>
		<tr class='formField'>
		  <td height='22'>&nbsp;<font color='#990000'>In-active <%=pageSingle%>:</font>&nbsp;</td>
		  <td colspan='<%=colSpan-1%>'><input type='checkbox' name='activeRecord' value='true' <%if activeRecord then Response.Write(" checked")%>> Yes, re-activate this <%=pageSingle%></td>
		</tr>
<%
		else
			Response.Write("<input type='hidden' name='activeRecord' value='" & activeRecord & "'>" & chr(10))
	end if
%>
  <tr class='formField'>
	<td height='22'>&nbsp;Username:&nbsp;<font class='formFieldReq'>*</font></td>
	<td colspan='<%=colSpan-1%>'><input class='editFormTextFormat' type='text' name="userName" size='20' value="<%=userName%>" maxlength="15">&nbsp;&nbsp;<small>(6 characters min.)</small></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Password:&nbsp;<font class='formFieldReq'>*</font></td>
	<td colspan='<%=colSpan-1%>'><input class='editFormTextFormat' type='text' name="password" size='20' value="<%=password%>" maxlength="15">&nbsp;&nbsp;<small>(6 characters min.)</small></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Email address:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input class='editFormTextFormatLong' type='text' name="email" size='30' value="<%=email%>" maxlength='50'></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Date added:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type='hidden' name="dateAdded" value="<%=dateAdded%>"><%=dateAdded%></td>
  </tr>
  <tr>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width="10" height="10"></td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><font class='fontHeading'><%=pageInfoExitHtml%></font></td>
    <td align='right'><%=pageInfoSaveHtml%></td>
  </tr>
</table>
</center></div>

<noscript>
  <p><div align='center'><center><input type='submit' class='submit' value='Save Information' id='submit1' name='submit1'></center></div></p>
</noscript>

  <input type="hidden" name="adminAccess" value="">
  <input type="hidden" name="webMasterAccess" value="">
</form>

<form method='post' action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type='hidden' name='box1' value='<%=ID%>'>
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
