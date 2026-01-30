<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com
'	Component version 2.0 5/10/2006

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%	
	tableName = Request.QueryString("tableName") ' passed in by jScript link
	
	catID = Request.QueryString("catID")
	if catID = "" or not isNumeric(catID) then catID=0 else catID = cInt(catID)
	
'	+++++ popup_table_info vars	to be set
'	dbConn = "" ' db connection string
'	idField = "" ' autonumber field in table
'	pageSingle = ""
'	pageMultiple = ""
'	fieldInfo(1,0) = "" ' field name
'	fieldInfo(1,1) = 0 ' table cell width
'	fieldInfo(1,2) = "" ' field value
'	fieldInfo(1,3) = "" ' _edit.asp field title
'	fieldInfo(1,4) = 0 '	maxLength of field
'	fieldInfo(1,5) = 0 '	characters required for field
'	fieldCount = 0
'	SQL = ""
'	tableWidth = 0
'	noTable = false
'	categoryName = ""
%>	
<!--#include virtual='/ssi/popup_table_info.asp'-->
<%

'	+++++	Define page vars
	rCountText = "<!-!> on file."'	<!-!> is replaced on display
	frameName = "popup_table"
'	frameNameIcon set in popup_table_info
	
	tableWidth = 256
	colSpan = 3
	
	pageTitle = pageMultiple ' pageMultiple set by popup_table_info
	
	set rsDB = Server.CreateObject("ADODB.Recordset")	
	
	ID = Request.QueryString("ID") ' popup_table_display
	if ID = "" then Response.Redirect("popup_table_display.asp?tableName=" & tableName & "&catID=" & catID & "&msgCode=1&search=hold")
	if isNumeric(ID) then ID = cInt(ID)

	eCode = Request.QueryString("eCode")
	dim eText()
	reDim eText(fieldCount,1)
	for c = 1 to fieldCount
		eText(c,0) = "Please enter at least " & fieldInfo(c,5) & " characters for the " & lCase(windowName) & chr(32) & lCase(pageSingle) & " field."
		eText(c,1) = fieldInfo(c,0)
	next

	onLoad = "document.forms[0]." & fieldInfo(1,0) & ".focus();document.forms[0]." & fieldInfo(1,0) & ".select();"
	if eCode <> 0 then onLoad = "document.forms[0]." & eText(eCode,1) & ".focus();document.forms[0]." & eText(eCode,1) & ".select()"
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--

	function send() {
		if (validate(document.forms[0])) {
				document.forms[0].submit();  // Submit form
				}
		return;
		}

	function validate(form) {

<%
'	for c = 1 to fieldCount
'		if fieldInfo(c,5) > 0 then
'			response.write("	//" & windowName & chr(10))
'			response.write("	if (form." & fieldInfo(1,0) & ".value.length < " & fieldInfo(c,5) & " ) {" & chr(10))
'			response.write("	alert('Please enter at least " & fieldInfo(c,5) & " characters for the " & lCase(windowName) & chr(32) & lCase(pageSingle) & " field.');" & chr(10))
'			response.write("	form." & fieldInfo(c,0) & ".focus();" & chr(10))
'			response.write("	form." & fieldInfo(c,0) & ".select();" & chr(10))
'			response.write("	return (false);" & chr(10))
'			response.write("	}" & chr(10))
'		end if
'	next
%>	
		return true;
		}// validate

	function deleteRecord() {
		if (confirm("You are about to delete this <%=pageSingle%> and the action is permanent. Do you wish to proceed?")) {
			document.deleteForm.submit();
			}
		}// deleteSelected()
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: <%=tableWidth-100%>px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" bgcolor="#ffffff" background="../images/background.gif" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<img src="../images/spacer.gif" width="10" height="10"><br>
<div align="center"><a href="javascript:opener.window.focus();window.close();" name="pageTop"><img src="../images/banner_logo.gif" border="0" WIDTH="90" HEIGHT="70"></a></div>
<img src="../images/spacer.gif" width="10" height="10">

<div align="center"><center>
<table class="tableStyle2a" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr class="heading1">
	<td width="80"><img src="../images/spacer.gif" width="80" height="1"></td>
    <td width="<%=tableWidth-100%>"><img src="../images/spacer.gif" width="<%=tableWidth-100%>" height="1"></td><!-- name  -->
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
  </tr>
<%
	if noTable then ' error reported from popup_table_info
		msgText = "&nbsp;<br><font color='#990000'>An error occured<br>determining the table to edit.</font><br>&nbsp;<br>Please " & application("webmasterLink") & "<br>and report the problem.</font>"
		pageInfo = "&nbsp;"
		pageInfoDeleteHtml = "&nbsp;"
		pageInfoSaveHtml = "&nbsp;"
		pageInfoExitHtml = "&nbsp;"
		pageIconHtml = "&nbsp;"

		else
			if ID > 0 then
				if eCode = "" then ' no error - first time to page - set fields from db
					SQL = "SELECT " & tableName & ".* FROM " & tableName & " WHERE " & idField & "=" & ID
	'				Response.write("SQL=" & SQL )
					rsDB.Open SQL, dbConn, 0,1
					if rsDB.BOF and rsDB.EOF then' no record
						rsDB.Close
						set rsDB = Nothing
						Response.Redirect("popup_table_display.asp?tableName=" & tableName & "&catID=" & catID & "&msgCode=1&search=hold")		
					end if	
					
					for c = 1 to fieldCount
						fieldInfo(c,2) = rsDB( fieldInfo(c,0) )
					next
					
					activeRecord = CBool(rsDB("activeRecord"))
					
					rsDB.close
				end if ' if eCode = ""
				
				pageInfo = "<img src='../images/system/icon_system_" & frameNameIcon & "_edit.gif' width='18' height='18'>&nbsp;<b><font class='fontMed'>Editing " & pageSingle & " #" & ID & "</font></b>"
				pageInfoDeleteHtml = "<br><img src='../images/system/icon_system_" & frameNameIcon & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>De-activate this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
				pageIconHtml = "<img src='../images/system/icon_system_" & frameNameIcon & "_edit.gif' width='18' height='18' border='0'>"
	
				else ' ID = 0 : new record
					pageInfo = "<img src='../images/system/icon_system_" & frameNameIcon & "_new.gif' width='18' height='18'>&nbsp;<b><font class='fontMed'>Adding a new " & pageSingle & "</font></b>"
					pageIconHtml = "<img src='../images/system/icon_system_" & frameNameIcon & "_new.gif' width='18' height='18' border='0'>"
					if eCode = "" then ' set defaults
						dateAdded = date()
						activeRecord = true
					end if
			end if ' ID > 0
	
			pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
			pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"

			onLoad = "document.editForm.shipMethod.focus();"
			if eCode <> "" then ' error - retrieve entered fields
				for c = 1 to fieldCount' Retrieve fields from _update.asp validation form
					fieldInfo(c,2) = Request.Form( fieldInfo(c,0) )
				next
				
				activeRecord = Request.Form("activeRecord")
				
			end if

'			+++++	Display table
			if eCode > 0 then msgText = "<font color='#cc0000'>" & eText(eCode,0) & "</font><br>&nbsp;"
%>
			  <tr class="heading1">
			    <td class="tableStyle2aDiv" colspan="<%=colSpan-1%>" height="26"><%=pageTitle%></td>
			    <td class="tableStyle2aDiv" align="right"><%=pageIconHtml%></td>
			  </tr>
			  <tr>
			    <td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="<%=tableWidth%>" height="2"><br><%=pageInfo%><%=pageInfoDeleteHtml%><br>&nbsp;</td>
			  </tr>
			  
			<form method="post" action="popup_table_update.asp?tableName=<%=tableName%>&amp;catID=<%=catID%>&amp;ID=<%=ID%>" id="editForm" name="editForm">
<%
			call displayMsg(msgText)' ../ssi/functions_record_display
			
			for c = 1 to fieldCount
				Response.Write("<tr class='formField'>" & chr(10))' set up table
				Response.Write("<td align='right'>" & pageSingle & ":&nbsp;</td>" & chr(10))
				Response.Write("<td colspan='" & colspan-1 & "'><input type='text' class='editFormTextFormat' size='20' name='" & fieldInfo(c,0) & "' value='" & fieldInfo(c,2) & "' maxLength='" & fieldInfo(c,4) & "'></td>" & chr(10))
				Response.Write("</tr>" & chr(10))
			next
%>
		  <tr class="formField">
			<td align="right" height="22">Active:&nbsp;</td>
			<td colspan="<%=colSpan-1%>"><input type="checkbox" name="activeRecord" value="true" <%if activeRecord then Response.Write(" checked")%>>Yes, display this record<%'=lcase(pageSingle)%></td>
		  </tr>
		  <tr>
		    <td colspan="<%=colSpan%>" align="center">&nbsp;<br><input type="button" class="submit" onClick="javascript:send();" value="Save Information" id="button1" name="button1"><br>&nbsp;<br><input type="button" class="submit" onClick="window.location.href='popup_table_display.asp?tableName=<%=tableName%>&amp;catID=<%=catID%>'" value="Exit Without Saving" id="button2" name="button2"></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>">&nbsp;</td>
		  </tr>
		  
		<noscript>
		  <p><div align="center"><center><input type="submit" value="Save Information" id="submit1" name="submit1"></center></div></p>
		</noscript>

		</form>

		<form method="post" action="<%=frameName%>_update.asp?task=remove&amp;tableName=<%=tableName%>&amp;catID=<%=catID%>&amp;ID=<%=ID%>" id="deleteForm" name="deleteForm">
			<input type="hidden" name="box1" value="<%=ID%>">
		</form>

<%
	end if ' noTable
%>
</table>
</center></div>

<div align="center"><img src="../images/system/icon_close.gif" width="18" height="18">&nbsp;<a href="javascript:opener.window.focus();window.close()" class="linkMed">Close This Window</a>&nbsp;<img src="../images/system/icon_close.gif" width="18" height="18"></div>

</body>
</html>