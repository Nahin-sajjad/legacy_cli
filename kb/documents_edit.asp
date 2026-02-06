<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 3.1  8/8/2007

	Response.Buffer = true
	if not session("adminAccess") then Response.Redirect("../admin/login.asp?task=logout")
'	if not session("passAccess") then Response.Redirect("../admin/login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "ASI document"
	frameName = "documents"
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Documents"
	basePageTitle = "<a href='menu_kb.asp' class='linkHeading'>Knowledge Base:</a>&nbsp;"
	
'	Update the acceptTypes variable here to affect all documents system pages
'	A new .gif 20x20 icon should be created when a new file type is added. sample: icon_docs_gif.gif
	acceptTypes = ".asp, .rtf, .pdf, .doc, .txt, .mdb, .gif, .jpg or .xls"' edit this list only - use 'all' to accept all

'	Create an array from the docTypes db table info	
	Set cnDB = Server.CreateObject("ADODB.Connection")
	cnDB.Open recordsConn
	Set rstGetRows = cnDB.Execute("SELECT docTypes.docTypeID, docTypes.docTypeName, docTypes.colorCode FROM records.docTypes ORDER BY docTypeID ASC")
	if not rstGetRows.bof and not rstGetRows.eof then
		docTypes = rstGetRows.GetRows() ' make array (2,x) 0=ID, 1=Name, 2=Color
		rstGetRows.Close
		else
			dim docTypes(2,0)
	end if
	Set rstGetRows = Nothing
	cnDB.Close
	Set cnDB = Nothing
	docTypeCount = UBound(docTypes, 2) + 1 ' add 1 to compensate for starting at 0
	
	eCode = Request.QueryString("eCode")
	ID = Request.QueryString("ID")
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	
	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	if ID > 0 then ' existing record
		if eCode = "" then ' no error - first time to page - set fields from db
			SQL = "SELECT documents.* FROM records.documents WHERE ID = " & ID
			rsDB.Open SQL,recordsConn,0,1
			if rsDB.BOF and rsDB.EOF then ' no record found
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect(frameName & ".asp?msgCode=0&search=hold")
			end if
		
			dateAdded = setDateV2(rsDB("dateAdded"))
			activeRecord = CBool(rsDB("activeRecord"))
			
			docTypeID = rsDB("docTypeID")
			docName = rsDB("docName")
			docDesc = rsDB("docDesc")
			docFileName = rsDB("docFileName")
			featuredRecord = rsDB("featuredRecord")
			
			rsDB.close
		end if ' if eCode = ""
		
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<b>Editing " & pageSingle & " #" & ID
		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		if not activeRecord then pageInfoDeleteHtml = ""
		
		else ' ID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b>Adding a new " & pageSingle & "</b>"
			if eCode = "" then ' set defaults
				dateAdded = date()
				activeRecord = true
				docTypeID = Request.QueryString("docTypeID")
				if not isNumeric(docTypeID) or docTypeID = "" then docTypeID = 1
				docName = ""
				docDesc = ""
				docFileName = ""
				featuredRecord = false
			end if ' if eCode = ""
	end if ' ID > 0

	if not isDate(dateAdded) then dateAdded = "N/A"
	
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"
	
	onLoad = "document.editForm.docName.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		eCodeInfo = Request.Form("eCodeInfo")
		dateAdded = Request.Form("dateAdded")
		activeRecord = Request.Form("activeRecord")
		docTypeID = Request.Form("docTypeID")
		docName = Request.Form("docName")
		docDesc = Request.Form("docDesc")
		password = Request.Form("password")
		docFileName = request.Form("docFileName")
		featuredRecord = request.Form("featuredRecord")
	
'		Validation error codes
		dim msgText(9) ' multiple message system : max of 9 codes allowed
		msgText(1) = "Please select a document of type " & acceptTypes & "."
		msgText(2) = "<font color='#990000'>The document you are trying to upload is too big.</font><br>Please reduce the size to under 100,000 bytes."
		msgText(3) = "<font color='#990000'>The document you tried to upload was empty.</font><br>The filename field was probably blank. Please try again."
		msgText(4) = "<font color='#990000'>Your upload did not succeed.</font><br>The error is most likely caused because your browser does not support upload via the RFC 1867 FTP method.<br>&nbsp;<br><a href='www.netscape.com' target='_blank'>Netscape Navigator</a> versions 3.0+ and Internet Explorer versions 3.02+ internet browsers support this standard."
		msgText(5) = "<font color='#990000'>An error occurred when saving the document to the server.</font><br>The error is most likely caused because file permissions for the destination folder on the web server.  File permissions should be set to read/write/delete.<br>Contact the <a href='mailto:" & Application("adminEmail") & "' class='linkMed'>webmaster</a> if the problem persists."
		msgText(6) = "<font color='#990000'>A document that has the same file name as the one you<br>tried to upload already exists on the web server.</font><br>Either look for that document listing or change the name of the<br>file you are trying to upload and try again."
		msgText(7) = "The detailed description text you entered is " & eCodeInfo & " characters long.<br>Please limit it to 250 characters."
			
		select case (right(eCode,1))
			case 7
				onLoad = "document.editForm.docDesc.focus();"
			
		end select

	end if
	
	if isNull(docFileName) then docFileName = ""
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="javascript">
<!--
	function send() {
		if (validate()) { document.editForm.submit(); }  // Submit form
	    return;
		} // send
			
	function setFileName(subString) {
		fileName = '';
		var lastHash = subString.lastIndexOf(String.fromCharCode(92)) // 92 = \
		if (lastHash !=-1 && subString.length > 2) { // '\' exists
			fileName = subString.substring(lastHash+1,subString.length);
			}
		} // setFileName
		
	var fileName // define global variable
	function validate() {
		form = document.editForm;
		// docName
		var docName = form.docName.value;
		if ( docName.length < 3 || docName.length > 80 ) {
			alert("Please enter a name for this document that is at least 3 but not more than 50 characters long.");
			form.docName.focus();
			form.docName.select();
			return (false);
			}// docName

		setFileName(form.fullPathNameField.value);
//		alert('fileName=' + fileName);
		
		var docID = <%=ID%>;
		if ( fileName.length < 6 && docID == 0) {
			alert("The file name of the document on your computer you are trying to upload is too short.  Please rename the document so it is more than 6 characters long.");
			form.fullPathNameField.focus();
			form.fullPathNameField.select();
			return (false);
			}// fileName
			
		if ( fileName.length > 80 ) {
			alert("The file name of the document on your computer you are trying to upload contains " + fileName.length + " characters. Please rename the document so it is less than 50 characters long.");
			form.fullPathNameField.focus();
			form.fullPathNameField.select();
			return (false);
			}// fileName
			
		// docDesc
		var docDesc = (form.docDesc.value)
		if ( docDesc.length > 250 ) {
			alert("The docDesc text you entered is " + docDesc.length + " characters long.  Please limit it to 250 characters.");
			form.docDesc.focus();
			form.docDesc.select();
			return (false);
			}
			
		return true;
		} // validate
		
	function deleteRecord() {
		if (confirm("You are about to delete this <%=pageSingle%> and the action is permanent. Do you wish to proceed?")) {
			document.deleteForm.submit();
			}
		} // deleteRecord()		
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 300px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 80px; width: 360px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" background='../images/background.gif' bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual="/ssi/banner_admin.asp"-->

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='<%=tableWidth-180-235%>'><img src='../images/spacer.gif' width='<%=tableWidth-180-235%>' height='1'></td>
	<td width='180'><img src='../images/spacer.gif' width='180' height='1'></td>
	<td width='235'><img src='../images/spacer.gif' width='235' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><br>&nbsp;</td>
  </tr>
  
<form method="post" enctype="multipart/form-data" action="<%=frameName%>_update.asp?ID=<%=ID%>" id="editForm" name="editForm">
<input type='hidden' name='dateAdded' value='<%=dateAdded%>'>
<input type='hidden' name='docFileName' value='<%=docFileName%>'>
<input type='hidden' name='acceptTypes' value='<%=acceptTypes%>'>
<%
	call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
%>
  <tr class='formField'>
    <td height='22'>&nbsp;Date added:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><%=dateAdded%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<font class="formFieldReq">* Required fields</font></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Document type:&nbsp;<font class='formFieldReq'>*</font></td>
    <td colspan='<%=colSpan-1%>'>
      <select class='editFormSelectFieldFormat' name='docTypeID'>
<%
		for c = 0 to docTypeCount-1
			Response.Write("<option value='" & c+1 & "'")
			if cStr(docTypeID) = cStr(c+1) then Response.Write(" selected")
			Response.Write(">" & docTypes(1,c) & "</option>" & chr(10))
		next
%>
	  </select>&nbsp;<a class="linkMed" href="javascript:openPopupWindow('../admin/popup_table_display.asp?tableName=docTypes',500,300);"><img src="../images/system/icon_system_docTypes_edit.gif" width="18" height="18" border="0" alt="Modify document types">&nbsp;Modify document types</a>
	</td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Document name:&nbsp;<font class='formFieldReq'>*</font></td>
    <td colspan='<%=colSpan-1%>'><input class='editFormTextFormat' type="text" size="50" maxlength='50' name="docName" value="<%=docName%>"></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Document:&nbsp;<font class='formFieldReq'>*</font></td>
	<td colspan='<%=colSpan-1%>'><%
    if not Isnull(docFileName) and len(docFileName) > 4 then%>
		<a href='../<%=application("documentsFolder")%>/<%=docFileName%>' class='linkMed'><%=docFileName%></a></td>
	  </tr>
	  <tr class='formField'>
		<td height='22'>&nbsp;Replacement document:&nbsp;</td>
		<td colspan='<%=colSpan-1%>'><%end if%><input type="file" name="fullPathNameField" size="40"></td>
  </tr>
  
  <tr class='formField'>
    <td height='22'>&nbsp;Document description:&nbsp;</td><!-- text : 250 -->
    <td colspan='<%=colSpan-1%>'><textarea class='editFormTextAreaFormat' rows="3" name="docDesc" cols="42" wrap="virtual"><%=docDesc%></textarea></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Active <%=pageSingle%>:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><input type="checkbox" name="activeRecord" value="true" <%if activeRecord then Response.Write(" checked")%>> Yes, display this <%=pageSingle%></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Featured <%=pageSingle%>:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><input type="checkbox" name="featuredRecord" value="true" <%if featuredRecord then Response.Write(" checked")%>> Yes, this is a featured <%=pageSingle%>.</td>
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

</form>

<form method='post' action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type='hidden' name='box1' value='<%=ID%>'>
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
