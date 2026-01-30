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

<!--#include virtual='/ssi/functions_record_display.asp'-->

<%
	tableName = Request.QueryString("tableName") ' passed in by jScript link
	
	catID = Request.QueryString("catID")
	if catID = "" or not isNumeric(catID) then catID=0 else catID = cInt(catID)
	
	ID = Request.QueryString("ID")' comes from _update page only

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
	colSpan = 2
	
	pageTitle = pageMultiple' & " management" ' pageSingle set by popup_table_info
	
'	+++++	Set up record count text
'	if lcase(session("shippingYear")) <> "all" then
'		yearFilter = " AND (dateAdded >= #1/1/" & session("shippingYear") & "# AND dateAdded <= #12/31/" & session("shippingYear") & "#)"
'		yearFilterText = " from the year " & session("shippingYear")
'		else
			yearFilterText = " from all years"
'	end if

	allRecords = true
			
'	+++++	Prepare status message if needed
	select case Request.QueryString("msgCode")
		case "0"			
			msgText = "The ID# for that " & lCase(pageSingle) & " is OK but the database record could not be found.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "1"
			msgText = "The ID# for that " & lCase(pageSingle) & " could not be determined.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "2"
			msgText = "The " & lCase(pageSingle) & " has been updated <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "3"
			msgText = "<font color='#009900'>The " & lCase(fieldInfo(1,3)) & " has been added to the " & lCase(windowName) & " table.<br>&nbsp;<br><a href='javascript:window.updateDropDown();' class='linkMed'>Use this new " & lCase(fieldInfo(1,3)) & " for your product.</a><br>&nbsp;" & refreshText & "<br>&nbsp;</font>"
			msgText = "The new " & lCase(pageSingle) & " has been added to the database <font color='#009900'>successfully</font>.<br>&nbsp;<br><a href='javascript:window.updateDropDown();' class='linkMed'>Use this new " & lCase(pageSingle) & " on the form.</a><br>&nbsp;"
		case "4"
			delText = Request.QueryString("delCount") & " " & lCase(pageMultiple) & " have"
			if Request.QueryString("delCount") = "1" then delText = "1 " & lCase(pageSingle) & " has"
			msgText = delText & " been de-activated <font color='#009900'>successfully</font>.<br>&nbsp;"
		case else
			msgText = ""
	end select
	

'	++++++	Items per page system
	if isNumeric(Request.QueryString("pageNum")) and Request.QueryString("pageNum") <> "" then
		pageNum = cInt(Request.QueryString("pageNum"))
			else
			pageNum = 1
	end if
	
	set rsDB = Server.CreateObject("ADODB.Recordset")	
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameNameIcon & ".gif' width='18' height='18' border='0'>"
	pageInfoNewHtml = "<a href='" & frameName & "_edit.asp?ID=0&tableName=" & tableName & "&catID=" & catID & "'><img src='../images/system/icon_system_" & frameNameIcon & "_new.gif' width='18' height='18' border='0'></a>&nbsp;<a href='" & frameName & "_edit.asp?ID=0&tableName=" & tableName & "&catID=" & catID & "' class='linkMed'>Add a new " & pageSingle & "</a>"
	pageInfoExitHtml = "<br>&nbsp;<img src='../images/system/icon_close.gif' width='18' height='18'>&nbsp;&nbsp;<a href='javascript:opener.window.focus();window.close();' class='linkMed'>Close This Window</a>"

'	pageIconHtml = "<img src='../images/spacer.gif' width='18' height='18' border='0'>"
	pageIconHtml = "<img src='../images/system/icon_system_" & frameNameIcon & ".gif' width='18' height='18' border='0'>"
	
	if noTable then
		pageInfoNewHtml = "&nbsp;"
	end if
	
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
	function updateDropDown() {// updates the drop down menu in the form. the first <select> option must be 0:Add a new ...
		var form = opener.document.editForm
		form.<%=idField%>.options[0].text = 'Use the new <%=lCase(pageSingle)%>';
		form.<%=idField%>.options[0].value = '<%=ID%>';
		form.<%=idField%>.options[0].selected = true;
		opener.window.focus();
		window.close();
		}
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body bgcolor="#ffffff" background="../images/background.gif" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<img src="../images/spacer.gif" width="10" height="10"><br>
<div align="center"><a href="javascript:opener.window.focus();window.close();" name="pageTop"><img src="../images/banner_logo.gif" border="0" WIDTH="90" HEIGHT="70"></a></div>
<img src="../images/spacer.gif" width="10" height="10">

<div align="center"><center>
<table class="tableStyle1a" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr class="heading1">
    <td width="<%=tableWidth-20%>"><img src="../images/spacer.gif" width="<%=tableWidth-20%>" height="1"></td><!-- name  -->
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
  </tr>
  <tr class="heading1">
	<td class="tableStyle2aDiv" colspan="<%=colSpan-1%>" height="26"><%=pageTitle%></td>
	<td class="tableStyle2aDiv" align="right"><%=pageIconHtml%></td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="<%=tableWidth%>" height="2"><br><%=pageInfoNewHtml%><%=pageInfoExitHtml%><br>&nbsp;</td>
  </tr>
  
<form method="post" action="popup_table_update.asp?tableName=<%=tableName%>&amp;catID=<%=catID%>&amp;task=remove" id="deleteForm" name="deleteForm">

<%

	if noTable then ' error reported from popup_table_info

		msgText = "&nbsp;<br><font color='#990000'>An error occured<br>determining the table to edit.</font><br>&nbsp;<br>Please " & application("webmasterLink") & "<br>and report the problem.</font>"
		call displayMsg(msgText) ' ../ssi/functions_record_display.asp
		
		else
			call displayMsg(msgText)' ../ssi/functions_record_display
	
'			Response.Write("SQL=" & SQL )
			rCount = 0
			rsDB.CursorLocation = 3
			rsDB.Open SQL, dbConn, 1,1
			if not rsDB.BOF AND not rsDB.EOF then ' record(s) found
				rCount = rsDB.recordcount
'				++++++	Items per page display
				if rCount > session("recordsPerPage") then rsDB.Move(((pageNum-1) * session("recordsPerPage")))' position cursor
%>
				<tr class="tableHeading2">
				  <td valign="bottom" height="18">&nbsp;<%=pageSingle%> name</td>
				  <td>&nbsp;<!--helpIcon--></td>
				</tr>
<%
				call hr()' ../ssi/functions_record_display.asp
				
				rowFormat = "tableFont"
				Do While Not rsDB.EOF
					IDnum = rsDB( idField )
					editLink = "<a href='" & frameName & "_edit.asp?ID=" & IDnum & "&catID=" & catID & "&tableName=" & tableName & "' class='tableLink'>"
					
					theField = rsDB( fieldInfo(1,0) )
					if isNull(theField) or theField = "" then theField = "No name on file"
					if not CBool(rsDB("activeRecord")) then theField = "<strike>" & theField & "</strike>"
					theFieldLink = "&nbsp;<a href='" & frameName & "_edit.asp?ID=" & IDnum & "&catID=" & catID & "&tableName=" & tableName & "' class='tableLink'>" & theField & "</a>"
			
					delLink = "<a href='javascript:addDel(" & IDnum & ")' onMouseOver='delHov(" & IDnum & ")' onMouseOut='delOut(" & IDnum & ")'><img src='../images/system/icon_delete.gif' name='del" & IDnum & "' width='20' height='20' border='0' alt='Select this " & pageSingle & " to be deleted'></a>"
					if not session("adminAccess") then delLink = "&nbsp;"
					if not CBool(rsDB("activeRecord")) then delLink = "&nbsp;"
			
			
					Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
			'		Response.Write("<td height='22'>" & editLink & "</a></td>" & chr(10))
					Response.Write("<td height='22'>" & theFieldLink & "</a></td>" & chr(10))
			'		Response.Write("<td>") ' right side delete rollover
					Response.Write("<td><input type='hidden' name='box" & IDnum & "' value='false'>" & delLink & "</td>" & chr(10))
					Response.Write("</tr>" & chr(10))
			
				'	Response.Write("<input type='hidden' name='box" & IDnum & "' value='false'>")
			'		Response.Write("<a href='javascript:addDel(" & IDnum & ")' onMouseOver='delHov(" & IDnum & ")' onMouseOut='delOut(" & IDnum & ")'><img src='../images/system/icon_delete.gif' name='del" & IDnum & "' width='20' height='20' border='0' alt='Select this record to be deleted'></a></td>" & chr(10))
				'	Response.Write("</tr>" & chr(10))

					if rowFormat = "tableFont" then
						rowFormat = "tableFont2"
						else
							rowFormat = "tableFont"
					end if

					rsDB.MoveNext
					itemCount = itemCount + 1
		'			if itemCount => session("recordsPerPage") then exit do
  				Loop
			end if
			rsDB.Close
			set rsDB = Nothing
	end if ' noTable
%>

</table>
</center></div>

<div align="center"><center>
<table class="fontMed" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
<%
	colSpan = 1	
	call showRecordCount(rCount,lCase(pageSingle),lCase(pageMultiple),rCountText,allRecords,frameName) ' ../ssi/functions_record_display.asp  6/11/2002
	
'	++++++	Items per page display
	if rCount > session("recordsPerPage") then
'		call showPages(rCount,session("recordsPerPage"),pageNum,frameName)  ' ../ssi/functions_record_display.asp
	end if
%>
  <tr>
	<td align="right">&nbsp;<a href="javascript:deleteSelected();" onMouseOver="sendHov();" onMouseOut="sendOut();"><img src="../images/spacer.gif" name="delSelected" width="100" height="22" border="0"></a></td>
  </tr>
		
  </form>
  <!--  <tr>	<td colspan="<%=colSpan%>" align="center"><img src='../images/system/icon_close.gif' width='18' height='18'>&nbsp;<a href="javascript:opener.window.focus();window.close()" class="linkMed">Close This Window</a>&nbsp;<img src='../images/system/icon_close.gif' width='18' height='18'></td>  </tr>  <tr>	<td colspan="<%=colSpan%>">&nbsp;</td>  </tr>-->
</table>
</center></div>

<!--#include virtual="/ssi/footer_popup.asp"-->

</body>
</html>