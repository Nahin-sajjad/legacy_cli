<%
'	Version 1.1 (Revised for SQL Server keywords.*)
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("webmasterAccess") then Response.Redirect("keywords.asp")
'	if not session("adminAccess") then Response.Redirect("../admin/login.asp?task=logout")
'	if not session("passAccess") then Response.Redirect("../admin/login.asp?task=logout")

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "keyword phrase"
	pageMultiple = "keyword phrases"
	frameName = "keywords"
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Targeted Keyword Phrases"

	eCode = Request.QueryString("eCode")
	ID = Request.QueryString("ID")
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")

	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	engineID = 1 ' default Google
	engineName = null
	engineSearchUrl = null
	
	if isNumeric(Request.QueryString("e")) and Request.QueryString("e") <> "" then engineID = Request.QueryString("e")
	rsDB.Open "SELECT engineName, engineSearchUrl FROM keywords.engines WHERE engineID=" & engineID, keywordsConn,0,1
	if not rsDB.BOF and not rsDB.EOF then
		engineName = rsDB("engineName")
		engineSearchUrl = rsDB("engineSearchUrl")
	end if
	rsDB.Close
	
	if isNull(engineName) then engineName = "Google"
	if isNull(engineSearchUrl) then engineSearchUrl = "http://www.google.com/search?q="
	
	if CLng(ID) > 0 then ' existing record
		if eCode = "" then ' no validation error - first time to page - set fields from db
			SQL = "SELECT activeRecord, dateAdded, dateUpdated, keyword, targetPage FROM keywords.keywords WHERE keywordID=" & ID
			rsDB.Open SQL,keywordsConn,0,1
			if not rsDB.BOF and not rsDB.EOF then ' record found
				dateAdded = rsDB("dateAdded")
				dateUpdated = rsDB("dateUpdated")
				activeRecord = CBool(rsDB("activeRecord"))
				keyword = rsDB("keyword")
				targetPage = rsDB("targetPage")
			end if
			rsDB.close

'			Find the last recorded results for a keyword
			keywordResults = 0
			keywordRank = 0
			SQL = "SELECT TOP 1 [results], [rank] FROM keywords.keywordStats WHERE engineID=" & engineID & " AND keywordID=" & ID & " ORDER BY dateUpdated DESC"
			rsDB.Open SQL, keywordsConn,0,1
			if not rsDB.bof and not rsDB.eof then
				keywordResults = rsDB("results")
				keywordRank = rsDB("rank")
			end if
			rsDB.Close
		
		end if ' if eCode = ""
		if eCode <> "" then keyword = Request.Form("keyword")
		
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<b>Editing " & pageSingle & " #" & ID & ", " & keyword
		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		pageInfoSearchHtml = "<br><img src='../images/system/icon_system_" & frameName & "_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('" & engineSearchUrl & replace(keyword," ","+") & "',600,800);"" class='linkMed'>" & engineName & " '" & keyword & "'</a>&nbsp;&nbsp;&nbsp;"
		
		else ' ID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b>Adding a new " & pageSingle & "</b>"
			if eCode = "" then ' set defaults
				dateAdded = date()
				dateUpdated = date()
				activeRecord = true
			end if ' if eCode = ""
	end if ' ID > 0
	
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"
		
	onLoad = "document.editForm.keyword.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		activeRecord = Request.Form("activeRecord")
		dateAdded = Request.Form("dateAdded")
		dateUpdated = Request.Form("dateUpdated")
		keyword = Request.Form("keyword")
		targetPage = Request.Form("targetPage")
		
		keywordResults = Request.Form("keywordResults")
		keywordRank = Request.Form("keywordRank")
		
'		validation error codes
		dim msgText(4) ' multiple message system : max of 9 codes allowed
		msgText(1) = "Please enter a name for this keyword phrase."
		msgText(2) = "Please enter the recent results for this keyword phrase."
		msgText(3) = "Please enter the recent rank for this keyword phrase."
		msgText(4) = "That keyword phrase is already in the system.<br>Edit the existing entry as needed."
		
		select case (right(eCode,1))
			case 1,4
				onLoad = "document.editForm.keyword.focus();"
			case 2
				onLoad = "document.editForm.keywordResults.focus();"
			case 3
				onLoad = "document.editForm.keywordRank.focus();"
		end select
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
	}

	function validate() {
		var form = document.editForm;
		return true;
	}

	function deleteRecord() {
		if (confirm("You are about to delete this <%=pageSingle%> and the action is permanent. Do you wish to proceed?")) {
			document.deleteForm.submit();
		}
	}
	
	function searchKeyword(subUrl) {
		openPopupWindow(subUrl + document.editForm.keyword.value,600,800);
	}
		
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 240px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 100px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShorter { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 30px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='150'><img src='../images/spacer.gif' width='150' height='1'></td>
	<td width='<%=tableWidth-150-235%>'><img src='../images/spacer.gif' width='<%=tableWidth-150-235%>' height='1'></td>
	<td width='235'><img src='../images/spacer.gif' width='235' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><br>&nbsp;</td>
  </tr>

<form method='post' action='<%=frameName%>_update.asp?ID=<%=ID%>&e=<%=engineID%>' id='editForm' name='editForm'>
<input type='hidden' name='dateAdded' value="<%=dateAdded%>">
<input type='hidden' name='dateUpdated' value="<%=dateUpdated%>">
<input type='hidden' name='addNewKeyword' value="false">
<input type='hidden' name='goToNext' value="false">
<%
	call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
%>
  <tr class='formField'>
    <td height='22'>&nbsp;Keyword phrase:&nbsp;<font class='formFieldReq'>*</font></td>
    <td colspan='<%=colSpan-1%>'>
<%
	if CLng(ID) = 0 then
%>		<input class='editFormTextFormat' type="text" size="50" name="keyword" value="<%=keyword%>" maxlength="40">
<%
		else
%>			<%=keyword%><input type="hidden" name="keyword" value="<%=keyword%>">
<%
	end if
%>&nbsp;&nbsp;&nbsp;&nbsp;<a href="javascript:searchKeyword('<%=engineSearchUrl%>');document.editForm.keywordResults.focus();document.editForm.keywordResults.select();" class='linkMed'><img src='../images/system/icon_system_keywords_display.gif' width='18' height='18' border='0'>&nbsp;<%=engineName%></a></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Recent results:&nbsp;<font class='formFieldReq'>*</font></td>
    <td colspan='<%=colSpan-1%>'><input class='editFormTextFormatShort' type="text" size="20" name="keywordResults" value="<%=keywordResults%>" maxlength="20">&nbsp;&nbsp;<font class='fontSmall'>(k=1,000 and m=1,000,000)</font></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Recent rank:&nbsp;<font class='formFieldReq'>*</font></td>
    <td colspan='<%=colSpan-1%>'><input class='editFormTextFormatShorter' type="text" size="4" name="keywordRank" value="<%=keywordRank%>" maxlength="3">&nbsp;&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save</a>&nbsp;&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_keywords_new.gif' width='18' height='18'>&nbsp;<a href="javascript:document.editForm.addNewKeyword.value='true';send();" class='linkMed'>Save and add new</a>&nbsp;&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_keywords_edit.gif' width='18' height='18'>&nbsp;<a href="javascript:document.editForm.goToNext.value='true';send();" class='linkMed'>Save and go to next</a></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Indexed page:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><input class='editFormTextFormat' type="text" size="40" name="targetPage" value="<%=targetPage%>" maxlength="40"></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Search Engine:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><%=engineName%></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Date added:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><%=dateAdded%></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Date updated:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><%=dateUpdated%></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Active keyword:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type='checkbox' name='activeRecord' value='true' <%if activeRecord then Response.Write(" checked")%>>&nbsp;Yes, this keyword is displayed</td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>' class='tableStyle2aDiv' align='center'>&nbsp;</td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><%=pageInfoExitHtml%></td>
    <td align='right'><%=pageInfoSaveHtml%></td>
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
