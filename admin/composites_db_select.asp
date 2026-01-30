<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	if not session("adminAccess") then Response.Redirect("groups_display.asp?groupCode=" & session("groupCode"))
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->
<!-- getGroupLeaderName -->

<%
	function setDate(theDate)' 10/10/2001
		if isDate(theDate) then ' turn 7/26/2001 into 7/26/01
			setDate = month(theDate) & "/" & day(theDate) & "/" & right(theDate,2)
			else
				setDate = "&nbsp;"
		end if
	end function
	
'	+++++	Define page vars
	frameName = "composites_db"
	tableWidth = 600
	colSpan = 3
	
	innerTableWidth = tableWidth-20
	innerColSpan = 8
	listCount = 10
	
	pageTitle = "Sub-Group Record Select"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	groupCode = Request.QueryString("groupCode")
	if groupCode = "" or not isNumeric(groupCode) then groupCode = ""
'	groupCode = ""
	rangeInventoryList = Request.QueryString("l") ' comma separated list
	buildLblVersion = Request.QueryString("lbl") ' records type being used for composite
	
	select case buildLblVersion
		case "13R" ' display ASI's
			lblType = "ASI"
			lblType_t = "ASI"
			lblColor = "#9999cc"
		case "13AR" ' display A-ASI's
			lblType = "A-ASI"
			lblType_t = "ASP_ASI"
			lblColor = "#9999cc"
		case "13O" ' Oasi's
			lblType = "OASI"
			lblType_t = "OASI"
			lblColor = "#99ff99"		
		case "13AO" ' A-Oasi's
			lblType = "A-OASI"
			lblType_t = "ASP_OASI"
			lblColor = "#99ff99"		
		case else
			buildLblVersion = "13X"
			lblType = "KB"
			lblType_t = "KB"
			lblColor = "#990000"
	end select
	
	newSearchHtml = "&nbsp;<a href='?lbl=" & buildLblVersion & "' class='linkMed'><img src='../images/system/icon_system_log_display.gif' width='18' height='18' border='0'>Search for a new Group</a>"
	createGroupHtml = "&nbsp;<a href='javascript:enterSelection();' class='linkMed'><img src='../images/system/icon_system_composites_db_new.gif' width='18' height='18' border='0'>Select this Sub-Group</a>"
	
	if groupCode = "" then newSearchHtml = ""
	if groupCode = "" then createGroupHtml = ""
	
'	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	pageIconHtml = "<img src='../images/system/icon_system_tools.gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<script language="javascript">
<!--
	var fieldName = "";
	var directoryID = 0;
	
	function enterSelection() {		
		if (validateCheckboxes()) {
			var idList = "";//	assemble list
			for ( var i = 1; i < document.itemListForm.elements.length; i++ ) { // ignore hidden field elements[0]
				fieldName = document.itemListForm.elements[i].name;
				fieldValue = document.itemListForm.elements[i].value;
				if ( fieldValue != 'false') { // true, add to list
					idList = idList + fieldValue + ",";
					} // if fieldValue
				} // for i
				
			opener.document.editForm.rangeGroupSingle.value = document.itemListForm.groupCode.value;
			opener.document.editForm.rangeInventoryList.value = idList;
			opener.window.focus();
			window.close();
			} else {
			//	if ( confirm("Please select at least one record you would like to use in the composite. Press Cancel to try again or click OK to view more detailed instructions on creating Sub-Group Composites.") ) { location.href='../<%=application("mainFolder")%>/franchise_index_help.asp'; }
				alert("Please select at least one record you would like to use in the composite.");
				}
		} // enterSelection()
		
	function checkAll() {
		for ( var i = 1; i < document.itemListForm.elements.length; i++ ) { // ignore hidden field elements[0]
			fieldName = document.itemListForm.elements[i].name;
				if (fieldName.length == 12 ) { // characters in the field name 'recordSelect'
				directoryID = fieldName.charAt(12);
				} else	{
					directoryID = fieldName.substring(12,fieldName.length);
					}
			document.itemListForm.elements[i].value = directoryID;
			document ["listItem" + directoryID].src = checkboxes_dir_select.src;
			} // for i
		} // checkAll()
		
	function unCheckAll() {
		for ( var i = 1; i < document.itemListForm.elements.length; i++ ) { // ignore hidded field elements[0]
			fieldName = document.itemListForm.elements[i].name;
			if (fieldName.length == 12 ) {
				directoryID = fieldName.charAt(12);
				} else	{
					directoryID = fieldName.substring(12,fieldName.length);
					}
			document.itemListForm.elements[i].value = "false";
			document ["listItem" + directoryID].src = checkbox_normal.src;
				
			} // for i
		} // unCheckAll()
			
	function validateCheckboxes() {
		var form = document.itemListForm;
		var checkBoxChecked = false;
		for ( var i = 1; i < form.elements.length; i++ ) { // ignore hidded field elements[0]
	//		if ( form.elements[i].checked == true ) { checkBoxChecked = true }
			if ( form.elements[i].value != "false" ) { checkBoxChecked = true }
	//		if ( form.elements[i].value == "true" ) { checkBoxChecked = true }
			} // for i
		if (checkBoxChecked) { return true }
		return false;
		}
		
			
//	+++++	Form field graphical checkbox with hover ver 2.0	
	var checkbox_normal = new Image(12,12); checkbox_normal.src = '../images/checkboxes_dir.gif';
	var checkboxes_dir_hov = new Image(12,12); checkboxes_dir_hov.src = '../images/checkboxes_dir_hov.gif';
	var checkboxes_dir_select = new Image(12,12); checkboxes_dir_select.src = '../images/checkboxes_dir_select.gif';
	var checkedBoxCount = 0

	function addItem(recordNum) {// if menu field is not already checked, check it
		if (document.itemListForm ["recordSelect" + recordNum].value == "false") {
			document ["listItem" + recordNum].src = checkboxes_dir_select.src;
			document.itemListForm ["recordSelect" + recordNum].value = recordNum;
			checkedBoxCount += 1
			} else {// uncheck the delete field
				document ["listItem" + recordNum].src = checkbox_normal.src;
				document.itemListForm ["recordSelect" + recordNum].value = "false";
				checkedBoxCount -= 1
				}
		}// addItem
	
	function delItem(recordNum) {
		if (document.itemListForm ["recordSelect" + recordNum].value == "false") {
			document ["listItem" + recordNum].src = checkboxes_dir_hov.src;
			}
		}// delItem
		
	function boxOut(recordNum) {
		if (document.itemListForm ["recordSelect" + recordNum].value == "false") {
			document ["listItem" + recordNum].src = checkbox_normal.src;
			}
		}// boxOut
//	+++++	End form field graphical checkbox with hover

// -->
</script>
</head>

<body background="../images/background.gif" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_popup.asp'-->

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr>
	<td width="<%=tableWidth-20%>"><img src="../images/spacer.gif" width="<%=tableWidth-20%>" height="1"></td>
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
  </tr>
  <tr class="heading1">
    <td class='tableStyle2aDiv' align="left" height='26'><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align="right" valign="bottom"><%=pageIconHtml%></td>
  </tr>
  <tr>
	<td colspan="2"><%=newSearchHtml%></td>
  </tr>
  <tr>
	<td colspan="2"><%=createGroupHtml%></td>
  </tr>
</table>
</center></div>

<img src="../images/spacer.gif" width="10" height="10"><br>
<%
	if groupCode <> "" then ' show inventories
%>
<!-- ASI Inventories -->
<div align="center"><center>
<table class="fontMed" border="0" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr>
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
	<td width="<%=tableWidth-200%>"><img src="../images/spacer.gif" width="<%=tableWidth-200%>" height="1"></td>
	<td width="180"><img src="../images/spacer.gif" width="180" height="1"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan-1%>" height='22' class='linkHeading'>L-BL <%=lblType%> (<%=buildLblVersion%>) Inventories in Group <%=groupCode%></a></td>
	<td align='right'><img src='../images/system/icon_system_<%=lCase(lblType)%>.gif' width='18' height='18' border='0'></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td bgColor="<%=lblColor%>" align="center" valign="middle"><img src="../images/text_<%=lCase(lblType_t)%>.gif" border="0" WIDTH="18" HEIGHT="80"></td><!-- Vertical Name column -->
	<td colspan="<%=colSpan-1%>"><!-- info -->
	<table class="fontMed" width="100%" cellpadding="0" cellspacing="0">
<%
		Response.Write("<tr>")
		Response.Write("	<td width='30'><img src='../images/spacer.gif' width='30' height='1'></td>" & chr(10))
		Response.Write("	<td width='60'><img src='../images/spacer.gif' width='60' height='1'></td>" & chr(10))
		Response.Write("	<td width='" & innerTableWidth-300 & "'><img src='../images/spacer.gif' width='" & innerTableWidth-300 & "' height='1'></td>" & chr(10))
		Response.Write("	<td width='60'><img src='../images/spacer.gif' width='60' height='1'></td>" & chr(10))
		Response.Write("	<td width='50'><img src='../images/spacer.gif' width='50' height='1'></td>" & chr(10))
		Response.Write("	<td width='60'><img src='../images/spacer.gif' width='60' height='1'></td>" & chr(10))
		Response.Write("	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>" & chr(10))
		Response.Write("	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>" & chr(10))
		Response.Write("</tr>" & chr(10))
%>
	  <tr class='tableHeading'>
		<td align='center' valign='bottom'>Add</td>
		<td align='center' valign='bottom'>ID<br>Number</td>
		<td align='left' valign='bottom'>&nbsp;User Name</td>
		<td align='center' valign='bottom'>L-BL<br>Date</td>
		<td align='center' valign='bottom'>L-BL<br>Version</td>
		<td align='center' valign='bottom'>Group<br>Code</td>
		<td align='center' valign='bottom'>&nbsp;</td>
		<td align='center' valign='bottom'>&nbsp;</td>
	  </tr>
	  <tr>
		<td colspan="<%=innerColSpan%>"><img src="../images/spacer_h1.gif" width="<%=innerTableWidth%>" height="2"></td>
	  </tr>
	  
	  <form method='post' action='javascript:enterSelection();' name='itemListForm'>
	  <input type='hidden' name='groupCode' value='<%=groupCode%>'>
<%
		SQL = "SELECT contact.* FROM contact WHERE activeRecord=true AND groupCode=" & groupCode & " AND lblVersion='" & buildLblVersion & "' ORDER BY firstName ASC"
		rsDB.Open SQL, instConn, 1,3
		
		rowFormat = "tableFont"
		itemCount = 0
		
		Do While Not rsDB.EOF
			ID = rsDB("ID")
			lblVersion = rsDB("lblVersion") ' 13R (ASI), 13O (OASI), 13A ASSET, 13F,13M,13G, 13FO, 13MO, 13GO
			
			lblDate = setDate(rsDB("lblDate"))
			
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			if isNull(firstName) and isNull(lastName) then firstName = "No name on file"
						
			fullName = firstName & "&nbsp;" & lastName
			if sortBy = "lastName" then
				fullName = lastName & ", " & firstName
			end if
			
			if len(fullName) > 38 then fullName = left(fullName,37) & ".."
			if not(CBool(rsDB("activeRecord"))) then fullName = "<strike>" & fullName & "</strike>"
			fullNameLink = "<a href='" & frameName & "_edit.asp?compositeID=" & ID & "' class='tableLink'>" & fullName & "</a>"

			recDisplay = "javascript:addItem(" & ID & ")"
	
'			+++++	Form field graphical checkbox with hover ver 2.0	
			checkBoxImageName = "checkboxes_dir"
			checkBoxValue = "false"
			if inStr(rangeInventoryList,"," & ID & ",") > 0 then
				checkBoxImageName = "checkboxes_dir_select"
				checkBoxValue = ID
			end if
			checkBoxLink = "<a href='javascript:addItem(" & ID & ")' onMouseOver='delItem(" & ID & ")' onMouseOut='boxOut(" & ID & ")'><img src='../images/" & checkBoxImageName & ".gif' name='listItem" & ID & "' width='12' height='12' border='0' alt=''></a>"
'			+++++	End form field graphical checkbox with hover
	
			Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
			Response.Write("	<td align='center'><input type='hidden' name='recordSelect" & ID & "' value='" & checkBoxValue & "'>" & checkBoxLink & "</td>" & chr(10))
			Response.Write("	<td align='right' height='20'><a href='" & recDisplay & "' class='tableLinkColored'>" & ID & "</a>&nbsp;&nbsp;</td>" & chr(10))
			Response.Write("	<td>&nbsp;<a href='" & recDisplay & "' class='tableLinkColored'>" & fullName & "</a></td>" & chr(10))
			Response.Write("	<td align='right'>" & lblDate & "&nbsp;</td>" & chr(10))
			Response.Write("	<td align='center'>" & lblVersion & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & groupCode & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & graphLink & "</td>" & chr(10))' graph
			Response.Write("	<td align='center'>" & printLink & "</td>" & chr(10))' print
			Response.Write("</tr>" & chr(10))
			
			if rowFormat = "tableFont" then
				rowFormat = "tableFont2"
				else
					rowFormat = "tableFont"
			end if
			
			rsDB.MoveNext
			itemCount = itemCount + 1
		'	if itemCount => session("recordsPerPage") then exit do
		loop
		rsDB.Close
		
		if itemCount = 0 then Response.Write("<tr><td colspan='" & innerColSpan & "' align='center'>&nbsp;<br>There are no " & buildLblVersion & " records available</td></tr>" & chr(10))
		
	'	call hr() ' ../ssi/functions_record_display.asp
%>
	</form>
	</table>
	</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan-1%>"><%=createGroupHtml%></td>
	<td colspan="1"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href='javascript:checkAll();' class='linkMed'>Select All Records</a>
	<br><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href='javascript:unCheckAll();' class='linkMed'>Un-Select All Records</a></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
</table>
</center></div>
<%
	end if

	if groupCode = "" then ' show group search
		colSpan = 4
%>
<!-- Groups -->
<div align="center"><center>
<table class="fontMed" border="0" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
<%
	Response.Write("<tr><td width='60'><img src='../images/spacer.gif' width='60' height='1'></td>" & chr(10))
	Response.Write("	<td width='140'><img src='../images/spacer.gif' width='140' height='1'></td>" & chr(10))
	Response.Write("	<td width='140'><img src='../images/spacer.gif' width='140' height='1'></td>" & chr(10))
	Response.Write("	<td width='" & tableWidth-340 & "'><img src='../images/spacer.gif' width='" & tableWidth-340 & "' height='1'></td>" & chr(10))
	Response.Write("</tr>" & chr(10))
%>
  <tr>
	<td colspan="<%=colSpan-1%>" height='22' class='linkHeading'>Groups</a></td>
	<td align='right'><img src='../images/system/icon_system_log.gif' width='18' height='18' border='0'></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>
  <tr class='tableHeading'>
	<td align='center' valign='bottom'>Group<br>Code</td>
	<td align='left' valign='bottom'>&nbsp;Group Leader</td>
	<td align='left' valign='bottom'>&nbsp;Counts</td>
	<td align='left' valign='bottom'>&nbsp;Group Name</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>
<%
	SQL = "SELECT info.groupCode, info.groupName, infoInfo.asiCount, infoInfo.oasiCount, infoInfo.assetCount FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE activeRecord=true AND groupCode>0 ORDER BY groupCode ASC"
	rsDB.Open SQL, logConn, 1,1
		
	rowFormat = "tableFont"
	itemCount = 0
		
	Do While Not rsDB.EOF
		groupCode = rsDB("groupCode")
		if isNull(groupCode) then groupCode = "0"
'		if not(rsDB("activeRecord")) then groupCode = "<strike>" & groupCode & "</strike>"
		groupCodeLink = "<a href='" & frameName & "_select.asp?groupCode=" & groupCode & "&lbl=" & buildLblVersion & "' class='tableLink'>" & groupCode & "</a>"
			
		if isNull(fullName) then fullName = "No leader name on file"		
		if len(fullName) > 38 then fullName = left(fullName,37) & ".."
'		if not(rsDB("activeRecord")) then fullName = "<strike>" & fullName & "</strike>"
		fullNameLink = "<a href='" & frameName & "_select.asp?groupCode=" & groupCode & "&lbl=" & buildLblVersion & "' class='tableLink'>" & fullName & "</a>"
		
		countHtml = "13R:" & rsDB("asiCount") & " 13O:" & rsDB("oasiCount") & " 13A:" & rsDB("assetCount")
		countHtmlLink = "<a href='" & frameName & "_select.asp?groupCode=" & groupCode & "&lbl=" & buildLblVersion & "' class='tableLink'>" & countHtml & "</a>"
		
		groupName = rsDB("groupName")		
		if isNull(groupName) then groupName = "No group name"		
		if len(groupName) > 38 then groupName = left(groupName,37) & ".."
'		if not(rsDB("activeRecord")) then groupName = "<strike>" & groupName & "</strike>"
		groupNameLink = "<a href='" & frameName & "_select.asp?groupCode=" & groupCode & "&lbl=" & buildLblVersion & "' class='tableLink'>" & groupName & "</a>"
		
		fullName = getGroupLeaderName("gc",groupCode) ' functions_record_display
		
		Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
		Response.Write("	<td align='right' height='20'>" & groupCodeLink & "&nbsp;</td>" & chr(10))
		Response.Write("	<td align='left'>&nbsp;" & fullNameLink & "</td>" & chr(10))
		Response.Write("	<td>" & countHtmlLink & "</td>" & chr(10))
		Response.Write("	<td align='left'>&nbsp;" & groupNameLink & "</td>" & chr(10))
		Response.Write("</tr>" & chr(10))
			
		if rowFormat = "tableFont" then
			rowFormat = "tableFont2"
			else
				rowFormat = "tableFont"
		end if
			
		rsDB.MoveNext
		itemCount = itemCount + 1
	'	if itemCount => session("recordsPerPage") then exit do
	loop
	rsDB.Close
		
	if itemCount = 0 then Response.Write("<tr><td colspan='" & colSpan & "' align='center'>&nbsp;<br>There are no " & buildLblVersion & " records available</td></tr>" & chr(10))
		
'	call hr() ' ../ssi/functions_record_display.asp
%>
	</table>
	</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
</table>
</center></div>
<%
	end if
%>

<!--#include virtual='/ssi/footer_popup.asp'-->

</body>
</html>
