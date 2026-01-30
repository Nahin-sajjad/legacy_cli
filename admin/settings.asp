<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.0  5/10/2006

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	msgCode = Request.QueryString("msgCode")
	
'	+++++	Define page vars
	frameName = "settings"
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Administrative Area Settings"
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
		
	set rsDB = Server.CreateObject("ADODB.Recordset")	

	filterCount = 5
	dim yearFilter()
	reDim yearFilter (filterCount,5) '	0=var name, 1=tableName, 2=fieldName, 3=dbConnection, 5=database name
	
	yearFilter(1,0) = "administratorYear"
	yearFilter(1,1) = "users"
	yearFilter(1,2) = "dateAdded"
	yearFilter(1,3) = adminConn
	yearFilter(1,4) = "administrators" ' must match admin system page names for link
	yearFilter(1,5) = "admin"
	
	yearFilter(5,0) = "translatorYear"
	yearFilter(5,1) = "users"
	yearFilter(5,2) = "dateAdded"
	yearFilter(5,3) = adminConn
	yearFilter(5,4) = "translators" ' must match admin system page names for link
	yearFilter(5,5) = "admin"
	
	yearFilter(2,0) = "instrumentYear"
	yearFilter(2,1) = "contact"
	yearFilter(2,2) = "dateAdded"
	yearFilter(2,3) = instConn
	yearFilter(2,4) = "inventory" ' must match admin system page names for link
	yearFilter(2,5) = "instruments"
	
	yearFilter(3,0) = "logYear"
	yearFilter(3,1) = "info"
	yearFilter(3,2) = "dateAdded"
	yearFilter(3,3) = logConn
	yearFilter(3,4) = "log" ' must match admin system page names for link
	yearFilter(3,5) = "log"
	
	yearFilter(4,0) = "documentYear"
	yearFilter(4,1) = "documents"
	yearFilter(4,2) = "dateAdded"
	yearFilter(4,3) = recordsConn
	yearFilter(4,4) = "../kb/documents" ' must match admin system page names for link
	yearFilter(4,5) = "records"
	
'	yearFilter(5,0) = "linkYear"
'	yearFilter(5,1) = "account"
'	yearFilter(5,2) = "dateAdded"
'	yearFilter(5,3) = recordsConn
'	yearFilter(5,4) = "links" ' must match admin system page names for link
					
	function theStartYear(tableName,fieldName,dbConn,dbName)
		SQL = "SELECT TOP 1 " & tableName & "." & fieldName & " FROM " & dbName & "." & tableName & " ORDER BY " & fieldName
		response.write(SQL)
'		Response.Write("<br>SQL=" & SQL )
		rsDB.Open SQL, dbConn, 0,1 ' get date of first record added to db
		if not rsDB.EOF then
			startDate = rsDB( fieldName )
			if isDate(startDate) then theStartYear = year(startDate)
		end if
		rsDB.Close
		if not isDate(startDate) then theStartYear = year(date())
	end function
	
	function theEndYear(tableName,fieldName,dbConn,dbName)
		SQL = "SELECT TOP 1 " & tableName & "." & fieldName & " FROM  " & dbName & "." & tableName & " ORDER BY " & fieldName & " DESC"
		rsDB.Open SQL, dbConn, 0,1 ' get date of first record added to db
		if not rsDB.EOF then
			endDate = rsDB( fieldName )
			if isDate(endDate) then theEndYear = year(endDate)
		end if
		rsDB.Close
		if not isDate(endDate) then theEndYear = year(date())
	end function

	if Request.QueryString("task") = "apply" then
'		Get admin user settings
		for c = 1 to filterCount
			session( yearFilter(c,0) ) = Request.Form( yearFilter(c,0) )
		next

		recordsPerPage = Request.Form("recordsPerPage")
		if not isNumeric(recordsPerPage) then recordsPerPage = 30
		session("recordsPerPage") = cInt(recordsPerPage)	

'		ASI specific
		lowGroup = checkNull(Request.Form("lowGroup"),"int")
		if isNull(lowGroup) then highGroup = 1
		highGroup = checkNull(Request.Form("highGroup"),"int")
		if isNull(highGroup) then highGroup = 9998
		show9999 = checkNull(Request.Form("show9999"),"t/f")
		deleteActive = checkNull(Request.Form("deleteActive"),"t/f")
		
		showUnused = checkNull(Request.Form("showUnused"),"t/f")
		
'		extra polar graph color control added 4/27/2005		
		graphColor = checkNull(Request.Form("graphColor"),6)
		if isNull(graphColor) or graphColor = "" then graphColor = null '"0099FF" ' lighter blue
		graphOverlayColor = checkNull(Request.Form("graphOverlayColor"),6)
		if isNull(graphOverlayColor) or graphOverlayColor = "" then graphOverlayColor = null '"CCCCCC" ' 80% grey
		showName = checkNull(Request.Form("showName"),"t/f")
		
'		Update admin user settings	
		SQL = "SELECT settings.* FROM admin.settings WHERE ID=" & session("adminID")
		rsDB.Open SQL, adminConn, 1,3
		if rsDB.BOF and rsDB.EOF then ' no record in settings table > add it
			rsDB.Close
			rsDB.Open "settings", adminConn, 1, 3
			rsDB.AddNew
			fillDefaultValueTinyInt(rsDB)
		
			rsDB("ID") = session("adminID")
			rsDB.update
		end if
		rsDB.Close
		
		rsDB.Open SQL, adminConn, 1,3
		if not rsDB.EOF then ' record exists, update
			for c = 1 to filterCount
				rsDB( yearFilter(c,0) ) = session( yearFilter(c,0) )
			next
			
			rsDB("recordsPerPage") = session("recordsPerPage")
			
			rsDB("lowGroup") = lowGroup
			rsDB("highGroup") = highGroup
		
			rsDB("show9999") = BoolToInt(show9999)
			rsDB("deleteActive") = BoolToInt(deleteActive)
			rsDB("showUnused") = BoolToInt(showUnused)
					
			rsDB("graphColor") = graphColor
			rsDB("graphOverlayColor") = graphOverlayColor
			rsDB("showName") = BoolToInt(showName)
			
			rsDB.update
		end if
		rsDB.Close
		
'		+++++	Get website settings info if needed
'		itemsPerPage = Request.Form("itemsPerPage")
'		if not isNumeric(itemsPerPage) then itemsPerPage = 30
'		application("itemsPerPage") = cInt(itemsPerPage)
		
'		Update website settings table
'		SQL = "UPDATE website SET itemsPerPage=" & application("itemsPerPage") & " WHERE ID=1;"
'		rsDB.Open SQL, adminConn, 1,3

		msgCode = "1" ' succesful

	end if ' task = apply
	
	dim msgText(4)
	msgText(1) = "The settings have been updated <font color='#009900'>successfully</font>."
'	msgText(2) = "This administrative account has been linked to the customer account <font color='#009900'>successfully</font>."
'	msgText(3) = "A new customer account has been created and linked<br>to this administrative account <font color='#009900'>successfully</font>."
'	msgText(3) = "A new customer account has been created <font color='#009900'>successfully</font>."

	SQL = "SELECT settings.* FROM admin.settings WHERE ID = " & session("adminID")
	rsDB.Open SQL, adminConn,0,1
	if rsDB.BOF and rsDB.EOF then ' no records
		lowGroup = 0001
		highGroup = 9998
		show9999 = " checked"
		deleteActive = false
		showUnused = ""
		graphColor = "002060" ' lighter blue
		graphOverlayColor = "CCCCCC" ' 80% grey
		showName = true
		
		else
			lowGroup = rsDB("lowGroup")
			highGroup = rsDB("highGroup")
			if rsDB("show9999") then show9999 = " checked"
			deleteActive = rsDB("deleteActive")
			if rsDB("showUnused") then showUnused = " checked"
			
			graphColor = rsDB("graphColor")
			graphOverlayColor= rsDB("graphOverlayColor")
			showName = rsDB("showName")
	end if
	rsDB.Close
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
	}

function validate() {
	var form = document.editForm
// lowGroup
	if (form.lowGroup.value < 1 || form.lowGroup.value > 9998 ) {
			alert("Please enter a search start group number between 1 and 9998.");
			form.lowGroup.focus();
			form.lowGroup.select();
			return (false);
			}				

// highGroup
	if (form.highGroup.value < 1 || form.highGroup.value > 9998 ) {
			alert("Please enter a search end group number between 1 and 9998.");
			form.highGroup.focus();
			form.highGroup.select();
			return (false);
			}
		
	if (form.highGroup.value <= form.lowGroup.value ) {
			alert("Please enter a search end group number higher than the start number.");
			form.highGroup.focus();
			form.highGroup.select();
			return (false);
			}

	return true;
	}// validate

//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 60px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 40px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 100px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background="../images/background.gif" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr class="heading1">
	<td width="<%=tableWidth-20%>"><img src="../images/spacer.gif" width="<%=tableWidth-20%>" height="1"></td>
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
  </tr>
  <tr class="heading1">
    <td align="left" height="26"><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" border="0" cellpadding="0" cellspacing="0">
  <tr class="heading2">
	<td width="<%=tableWidth-280%>"><img src="../images/spacer.gif" width="<%=tableWidth-280%>" height="1"></td>
	<td width="120"><img src="../images/spacer.gif" width="120" height="1"></td>
	<td width="160"><img src="../images/spacer.gif" width="160" height="1"></td>
  </tr>
  <tr class="heading2">
	<td colspan="<%=colSpan%>" height="22">Personal display settings for administrator <%=session("adminFullName")%></td>
  </tr>  

<form method="post" action="settings.asp?task=apply" name="editForm" id="editForm">

<%	call displayMsg(msgText(msgCode))	%>

  <tr>
	<td colspan="<%=colSpan-1%>">&nbsp;</td>
	<td rowspan="<%=filterCount+7%>" valign="top" align="center">&nbsp;<br><b><u>Other options</u></b><br><%
		if session("adminAccess") then %>
			<a class="linkMed" href="administrators.asp"><img src="../images/system/icon_system_administrators.gif" width="18" height="18" border="0" alt="Administrators">&nbsp;Administrators</a>&nbsp;<a class="nav" href="administrators_edit.asp?ID=0"><img src="../images/system/icon_system_administrators_new.gif" width="18" height="18" border="0" alt="Add a new administrator"></a>
			<br><a class="linkMed" href="translators.asp"><img src="../images/system/icon_system_administrators.gif" width="18" height="18" border="0" alt="Translators">&nbsp;Translators</a>&nbsp;<a class="nav" href="translators_edit.asp?ID=0"><img src="../images/system/icon_system_administrators_new.gif" width="18" height="18" border="0" alt="Add a new translator"></a>
<%		end if	%><%
		if session("adminAccess") then %>
			<br><a class="linkMed" href="links.asp"><img src="../images/system/icon_system_links.gif" width="18" height="18" border="0" alt="Link exchange">&nbsp;Link Exchange</a>&nbsp;<a href="links_edit.asp?ID=0"><img src="../images/system/icon_system_links_new.gif" width="18" height="18" border="0" alt="Add a new link"></a>
<%		end if	%><%
		if session("adminAccess") then %>
			<br><a class="linkMed" href="javascript:openPopupWindow('popup_table_display.asp?tableName=docTypes',500,300);"><img src="../images/system/icon_system_documents.gif" width="18" height="18" border="0" alt="Modify document types">&nbsp;Modify Document Types</a>
			<br><a class="linkMed" href="category.asp"><img src="../images/system/icon_system_category.gif" width="18" height="18" border="0" alt="Product categories">&nbsp;Product Categories</a>
			<br><a class="linkMed" href="shipping.asp"><img src="../images/system/icon_system_shipping.gif" width="18" height="18" border="0" alt="Ship methods">&nbsp;Ship Methods</a>&nbsp;<a href="shipping_edit.asp?ID=0"><img src="../images/system/icon_system_shipping_new.gif" width="18" height="18" border="0" alt="Add a new shipping method"></a><!--			<br><a class="linkMed" href="javascript:openPopupWindow('popup_table_display.asp?tableName=category',500,300);"><img src="../images/system/icon_system_category.gif" width="18" height="18" border="0" alt="Modify product categories">&nbsp;Modify Product Categories</a>			<br><a class="linkMed" href="discounts.asp"><img src="../images/system/icon_system_discounts.gif" width="18" height="18" border="0" alt="Site-wide sales">&nbsp;Site-wide Sales</a>&nbsp;<a href="discounts_edit.asp?ID=0"><img src="../images/system/icon_system_discounts_new.gif" width="18" height="18" border="0" alt="Add a new site-wide sale"></a>			<br><a class="linkMed" href="discounts_shipping_edit.asp"><img src="../images/system/icon_system_discounts_shipping.gif" width="18" height="18" border="0" alt="Shipping discounts">&nbsp;Shipping discounts</a>&nbsp;<img src="../images/system/icon_system_discounts_shipping.gif" width="18" height="18" border="0">-->
<%		end if	%>
	</td>
  </tr>
<%
	for c = 1 to filterCount
		Response.Write("<tr><td height='22'>Display <a href='" & yearFilter(c,4) & ".asp' class='linkMed'>" & yearFilter(c,4) & "</a> records from the year:&nbsp;</font></td>" & chr(10))
		Response.Write("	<td><select name='" & yearFilter(c,0) & "' class='editFormSelectFieldFormat'>" & chr(10))
		Response.Write("	<option value='All'>All years</option>" & chr(10))

		for y = theStartYear(yearFilter(c,1),yearFilter(c,2),yearFilter(c,3),yearFilter(c,5)) to theEndYear(yearFilter(c,1),yearFilter(c,2),yearFilter(c,3),yearFilter(c,5))
			theYear = session(yearFilter(c,0))
			if isNumeric(theYear) then theYear = int(theYear)
			
			Response.Write("	<option value='" & y & "'")
			if y = theYear then Response.Write(" selected")
			Response.Write(">" & y & "</option>" & chr(10))
		next
		
		Response.Write("	</select></td></tr>" & chr(10))
	next
%>
  <tr>
	<td height="22">Records to display per admin page:&nbsp;</td>
	<td><input type="text" class="editFormTextFormat" name="recordsPerPage" value="<%=session("recordsPerPage")%>" size="3"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan-1%>" align="center"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:document.editForm.submit();" class="linkMed">Apply These Settings</a>&nbsp;<img src="../images/nav_dot.gif" width="10" height="18"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan-1%>">
<%
	if session("adminAccess") then
%>		&nbsp;<br><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;Work with groups&nbsp;<input type="text" class="editFormTextFormat" name="lowGroup" size="4" value="<%=lowGroup%>" onFocus="document.editForm.lowGroup.select();"> through <input type="text" class="editFormTextFormat" name="highGroup" size="4" value="<%=highGroup%>" onFocus="document.editForm.highGroup.select();">
		<br>&nbsp;<br><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;Display web group 9999:&nbsp;<input type="checkbox" name="show9999" <%=show9999%> value="true">Yes
		<!--		<br>&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;Display delete checkboxes:&nbsp;		
		<%		if session("webMasterAccess") then Response.Write("<input type='checkbox' name='deleteActive'")
				if deleteActive then
					Response.Write(" checked")
					Response.Write(" value='true'>Yes" & chr(10))
					else
						Response.Write("<input type='hidden' name='deleteActive' value='")
						if deleteActive then
							Response.Write("true'>" & chr(10))
							Response.Write("Yes")
							else
								Response.Write("false'>" & chr(10))
								Response.Write("No")
						end if
				end if	%>-->
		<input type="hidden" name="deleteActive" value="true"><!-- allow all admins de-activate capability-->
		<br>&nbsp;<br><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;Display 'Unused number' records:&nbsp;<input type="checkbox" name="showUnused" <%=showUnused%> value="true">Yes
<%
		else ' Certified Practitioners don't need the above settings options
			Response.Write("<input type='hidden' name='lowGroup' value='1'>" & chr(10))
			Response.Write("<input type='hidden' name='highGroup' value='9998'>" & chr(10))
			Response.Write("<input type='hidden' name='show9999' value='false'>" & chr(10))
			Response.Write("<input type='hidden' name='deleteActive' value='true'>" & chr(10))
			Response.Write("<input type='hidden' name='showUnused' value='false'>" & chr(10))
	end if
	'color changed in select options below from "99cc33" to "289606"
%>
  <br>&nbsp;<br><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;Custom polar graph fill color:&nbsp;
	<select name="graphColor" class="editFormSelectFieldFormat" style="width: 125px;">
		<option value <%if isNull(graphColor) then Response.Write(" selected")%>>Use ASI defaults</option>
		<option value="0099FF" <%if graphColor = "0099FF" then Response.Write(" selected")%>>Light Blue *</option>
		<option value="00FFFF" <%if graphColor = "00FFFF" then Response.Write(" selected")%>>Aqua</option>
		<option value="008080" <%if graphColor = "008080" then Response.Write(" selected")%>>Teal</option>
		<option value="0000FF" <%if graphColor = "0000FF" then Response.Write(" selected")%>>Blue</option>
		<option value="000080" <%if graphColor = "000080" then Response.Write(" selected")%>>Navy</option>
		<option value="000099" <%if graphColor = "000099" then Response.Write(" selected")%>>Dark BLue</option>
		<option value="800080" <%if graphColor = "800080" then Response.Write(" selected")%>>Purple</option>
		<option value="FFFF00" <%if graphColor = "FFFF00" then Response.Write(" selected")%>>Yellow</option>
		<option value="FF9900" <%if graphColor = "FF9900" then Response.Write(" selected")%>>Orange</option>
		<option value="00FF00" <%if graphColor = "00FF00" then Response.Write(" selected")%>>Lime</option>
		<option value="008000" <%if graphColor = "008000" then Response.Write(" selected")%>>Green</option>
		<option value="808000" <%if graphColor = "808000" then Response.Write(" selected")%>>Olive</option>
		<option value="289606" <%if graphColor = "289606" then Response.Write(" selected")%>>Dark Green</option>
		<option value="FFFFFF" <%if graphColor = "FFFFFF" then Response.Write(" selected")%>>White</option>
		<option value="C0C0C0" <%if graphColor = "C0C0C0" then Response.Write(" selected")%>>Silver</option>
		<option value="CCCCCC" <%if graphColor = "CCCCCC" then Response.Write(" selected")%>>Light Gray</option>
		<option value="787878" <%if graphColor = "787878" then Response.Write(" selected")%>>Medium Gray</option>
		<option value="333333" <%if graphColor = "333333" then Response.Write(" selected")%>>Dark Gray</option>
		<option value="000000" <%if graphColor = "000000" then Response.Write(" selected")%>>Black</option>
		<option value="FF0000" <%if graphColor = "FF0000" then Response.Write(" selected")%>>Red</option>
		<option value="FF00FF" <%if graphColor = "FF00FF" then Response.Write(" selected")%>>Fuchsia</option>
	</select>
  <br>&nbsp;<br><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;Custom polar graph overlay fill color:&nbsp;
	<select name="graphOverlayColor" class="editFormSelectFieldFormat" style="width: 125px;">
		<option value <%if isNull(graphOverlayColor) then Response.Write(" selected")%>>Use ASI defaults</option>  
		<option value="0099FF" <%if graphOverlayColor = "0099FF" then Response.Write(" selected")%>>Light Blue *</option>
		<option value="00FFFF" <%if graphOverlayColor = "00FFFF" then Response.Write(" selected")%>>Aqua</option>
		<option value="008080" <%if graphOverlayColor = "008080" then Response.Write(" selected")%>>Teal</option>
		<option value="0000FF" <%if graphOverlayColor = "0000FF" then Response.Write(" selected")%>>Blue</option>
		<option value="000080" <%if graphOverlayColor = "000080" then Response.Write(" selected")%>>Navy</option>
		<option value="000099" <%if graphOverlayColor = "000099" then Response.Write(" selected")%>>Dark BLue</option>
		<option value="800080" <%if graphOverlayColor = "800080" then Response.Write(" selected")%>>Purple</option>
		<option value="FFFF00" <%if graphOverlayColor = "FFFF00" then Response.Write(" selected")%>>Yellow</option>
		<option value="FF9900" <%if graphOverlayColor = "FF9900" then Response.Write(" selected")%>>Orange</option>
		<option value="00FF00" <%if graphOverlayColor = "00FF00" then Response.Write(" selected")%>>Lime</option>
		<option value="008000" <%if graphOverlayColor = "008000" then Response.Write(" selected")%>>Green</option>
		<option value="808000" <%if graphOverlayColor = "808000" then Response.Write(" selected")%>>Olive</option>
		<option value="289606" <%if graphOverlayColor = "289606" then Response.Write(" selected")%>>Dark Green</option>
		<option value="FFFFFF" <%if graphOverlayColor = "FFFFFF" then Response.Write(" selected")%>>White</option>
		<option value="C0C0C0" <%if graphOverlayColor = "C0C0C0" then Response.Write(" selected")%>>Silver</option>
		<option value="CCCCCC" <%if graphOverlayColor = "CCCCCC" then Response.Write(" selected")%>>Light Gray *</option>
		<option value="787878" <%if graphOverlayColor = "787878" then Response.Write(" selected")%>>Medium Gray</option>
		<option value="333333" <%if graphOverlayColor = "333333" then Response.Write(" selected")%>>Dark Gray</option>
		<option value="000000" <%if graphOverlayColor = "000000" then Response.Write(" selected")%>>Black</option>
		<option value="FF0000" <%if graphOverlayColor = "FF0000" then Response.Write(" selected")%>>Red</option>
		<option value="FF00FF" <%if graphOverlayColor = "FF00FF" then Response.Write(" selected")%>>Fuchsia</option>
	</select>
	
	<br>&nbsp;<br><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;Show Name/Anonymous&nbsp;<input type="checkbox" name="showName" <%if showName then Response.Write(" checked")%> value="true">Yes, Display users name on graphs</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan-1%>" align="center"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:document.editForm.submit();" class="linkMed">Apply These Settings</a>&nbsp;<img src="../images/nav_dot.gif" width="10" height="18"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan-1%>">&nbsp;<br><img src="../images/spacer_h1.gif" width="<%=tableWidth-160%>" height="2"><br>&nbsp;</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan-1%>"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<%
	if session("adminAccess") then
		if session("groupCode") = "0" or session("groupCode") = "" or not isNumeric(session("groupCode")) then ' admin account not linked to a group log entry
			%>This administrative account is <font color="#990000">not linked</font> to a group log entry
			<br><img src="../images/spacer.gif" width="10" height="18">&nbsp;<a href="administrators_edit.asp?ID=<%=session("adminID")%>" class='linkMed'>Click here to link to a group</a>
<%			else	
				%>This administrative account is linked to <a href="log_edit.asp?gc=<%=session("groupCode")%>" class="linkMed">group #<%=session("groupCode")%></a>
				<br><img src="../images/spacer.gif" width="10" height="18">&nbsp;<a href="administrators_edit.asp?ID=<%=session("adminID")%>" class='linkMed'>Click here to link to a different group</a>
<%		end if
	end if
%>
	<br><img src="../images/spacer.gif" width="10" height="18">&nbsp;Linking to a group is not required.&nbsp;&nbsp;&nbsp;(<a href="javascript:openPopupWindow('../kb/glossary.asp?term=adminLink',600,700);" class='linkSmall'>Click here for more info on linking</a>)
	</td>
  </tr>
</table>
</center></div>

</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
