<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("../login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "upgrade history entry"
	frameName = "history"
	tableWidth = 600
	colSpan = 3
		
	pageTitle = "Upgrade History"
	basePageTitle = "<a href='menu_kb.asp' class='linkHeading'>Knowledge Base:</a>&nbsp;"
	
	eCode = Request.QueryString("eCode")
	ID = Request.QueryString("ID")
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	
	function parseBR(textBody)
		if not isNull(textBody) then
			parseBR = replace(textBody,"<br>",chr(10) & chr(13))
		end if
	end function
	
	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	if ID > 0 then ' existing record
		if eCode = "" then ' no error - first time to page - set fields from db
			SQL = "SELECT history.* FROM log.history WHERE ID = " & ID
			rsDB.Open SQL, logConn,0,1
			if rsDB.BOF and rsDB.EOF then' no record
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect( frameName & ".asp?msgCode=0&search=hold")
			end if
		
			dateAdded = rsDB("dateAdded")
			activeRecord = CBool(rsDB("activeRecord"))
			
			author = rsDB("author")
			title = replace(rsDB("title"),chr(34),"'")
	'		abstract = rsDB("abstract")
			body = replace(parseBR(rsDB("body")),chr(34),"'")
	'		footer = rsDB("footer")

			rsDB.Close
		end if ' if eCode = ""
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<b>Editing " & pageSingle & " #" & ID
		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		if not activeRecord then pageInfoDeleteHtml = ""
		
		else ' ID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b>Adding a new " & pageSingle & "</b>"
			if eCode = "" then ' set defaults
				dateAdded = date()
				activeRecord = true
				author = session("groupName")
			end if ' if eCode = ""
	end if ' ID > 0

'	if not isDate(dateAdded) then dateAdded = date()
	if not isDate(dateAdded) then dateAdded = "N/A"
	
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"
	
	onLoad = "document.editForm.docName.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		eCodeInfo = Request.Form("eCodeInfo")
		dateAdded = Request.Form("dateAdded")
		activeRecord = Request.Form("activeRecord")
		
		author = Request.Form("author")
		title = Request.Form("title")
		abstract = Request.Form("abstract")
		body = Request.Form("body")
		footer = request.Form("footer")
	
'		Validation error codes
		dim msgText(9) ' multiple message system : max of 9 codes allowed
		msgText(1) = "Please enter the name of the author of this entry." ' jScript validation
		msgText(2) = "Please enter a title for this entry." ' jScript validation
		msgText(3) = "Please enter some text for the body of this entry." ' jScript validation
	'	msgText(4) = "The detailed description text you entered is " & eCodeInfo & " characters long.<br>Please limit it to 250 characters."
			
		select case (right(eCode,1))
			case 1
				onLoad = "document.editForm.author.focus();"
			case 2
				onLoad = "document.editForm.title.focus();"
			case 3,4
				onLoad = "document.editForm.body.focus();"
		end select

	end if

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--

	function send() {
		if (validate()) {
			document.editForm.submit();  // Submit form
			}
			return;
		}// send

	function deleteRecord() {
		if (validate()) {
			document.deleteForm.submit();  // Submit form
			}
			return;
		}// deleteRecord

	function validate() {
		var form = document.editForm;
		
		if (form.author.value.length < 1) {
			alert("Please enter an author for this entry");
			form.author.focus();
			return (false);
			}

		if (form.title.value.length < 1) {
			alert("Please enter a title for this entry");
			form.title.focus();
			return (false);
			}

		if (form.body.value.length < 5) {
			alert("Please enter some text for the body of this entry");
			form.body.focus();
			return (false);
			}

			return true;
		}// validate
	
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 120px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: <%=tableWidth-10%>px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 400px; width: <%=tableWidth-10%>px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual="/ssi/banner_admin.asp"-->

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='160'><img src='../images/spacer.gif' width='160' height='1'></td>
	<td width='<%=tableWidth-160-235%>'><img src='../images/spacer.gif' width='<%=tableWidth-160-235%>' height='1'></td>
	<td width='235'><img src='../images/spacer.gif' width='235' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><br>&nbsp;</td>
  </tr>

<form method="post" action="<%=frameName%>_update.asp?ID=<%=ID%>" id="editForm" name="editForm">
<input type='hidden' name='dateAdded' value='<%=dateAdded%>'>
<input type='hidden' name='activeRecord' value='<%=activeRecord%>'>
<%
	call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
%>
  <tr class='formField'>
    <td colspan="<%=colSpan%>" height='22'>Date added:&nbsp;<%=dateAdded%><br>&nbsp;</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan-1%>">Author:&nbsp;<font class="formFieldReq">*</font></td>
	<td><font class="formFieldReq">* Required fields</font></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><input type="text" name="author" class='editFormTextFormatLong' size="50" tabindex="2" value="<%=author%>" maxlength="50"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;<br>Title:&nbsp;<font class="formFieldReq">*</font></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><input type="text" name="title" class='editFormTextFormatLong' size="60" tabindex="3" value="<%=title%>" maxlength="150"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;<br>Body:&nbsp;<font class="formFieldReq">*</font></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><textarea rows="16" name="body" class='editFormTextAreaFormat' cols="70" tabindex="4" wrap="virtual"><%=body%></textarea></td>
  </tr>
  <tr>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' align='center'>&nbsp;</td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><font class='fontHeading'><%=pageInfoExitHtml%></font></td>
    <td align='right'><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" class="formField">&nbsp;<br><font color="#330099">*HTML tags can add formatting to the entry on the web page people see.<br>The following text:<br>&nbsp;This text uses &lt;b&gt;bold&lt;/b&gt;, &lt;i&gt;italic&lt;/i&gt; and &lt;u&gt;underlined&lt;/u&gt; formatting tags.<br>Will display as:<br>&nbsp;This text uses <b>bold</b>, <i>italic</i> and <u>underlined</u> formatting tags.<br>&nbsp; 
	&nbsp;<br>To add a graphic with a frame copy and paste this text into the 'body' window, then change 'yourimage.gif' to the appropriate image name.<br>&nbsp;<br>&lt;div align='center'&gt;&lt;center&gt;&lt;table border='2' cellpadding='0' cellspacing='0'&gt;&lt;tr&gt;&lt;td align='center'&gt;&lt;img src='../images/yourimage.gif'&gt;&lt;/td&gt;&lt;/tr&gt;&lt;/table&gt;&lt;/center&gt;&lt;/div&gt;</td>
  </tr>
</table>
</center></div>

</form>

<form method='post' action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type='hidden' name='box1' value='<%=ID%>'>
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>