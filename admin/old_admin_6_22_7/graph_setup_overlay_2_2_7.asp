<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<!--#include virtual='/ssi/display_style_scores.asp'-->
	
<%		
'	+++++	Define page vars
	tableWidth = 620
	colspan = 2
	
	pageTitle = "Graph:"
	
	ID = Request.QueryString("ID") ' individuals record
	comID = Request.QueryString("comID") ' record to compare against

	if Request.QueryString("navForm") = "yes" then ' came from navigation instant compare
		ID = uCase(Request.Form("overlayRecord1"))
		comID = uCase(Request.Form("overlayRecord2"))
		
		session("overlayRecord1") = ID 'overlayRecord1
		session("overlayRecord2") = comID 'overlayRecord2
	end if	
	
'	if ID = "" or not isNumeric(ID) then Response.Redirect("inventory.asp?msgCode=8&search=hold&searchText=ID" & ID & ":comID" & comID)
'	if comID = "" or not isNumeric(comID) then Response.Redirect("inventory.asp?msgCode=8&search=hold&searchText=ID" & ID & ":comID" & comID)
	if ID = "" then Response.Redirect("inventory.asp?msgCode=8&search=hold&searchText=ID=" & ID & ":comID=" & comID)
	if comID = "" then Response.Redirect("inventory.asp?msgCode=8&search=hold&searchText=ID=" & ID & ":comID=" & comID)

	if ID <> "" then
		session("menuIdNum") = ID
		onLoadMenu = "parent.nav.document.menuIdNum.searchText.value='" & ID & "';"
	end if
	
	if lCase(left(ID,1)) = "c" then ID = mid(ID,2) & "c"' c123 or 123c will work
	if lCase(left(comID,1)) = "c" then comID = mid(comID,2) & "c"
	
	if lCase(left(ID,1)) = "a" then ID = mid(ID,2) & "a"' a123 or 123a will work
	if lCase(left(comID,1)) = "a" then comID = mid(comID,2) & "a"
	
	sub noRecords(idNum)
		set rsDB = nothing
		Response.Redirect("../kb/menu_inventory.asp?msgCode=2&idNum=" & idNum)
	end sub
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")
	Set rsDB2 = Server.CreateObject("ADODB.Recordset")

'	+++++++++++ get overlayRecord1 data ++++++++++
	select case lCase(right(ID,1))
		case "c" ' custom composite
			IDcustom = true
			compositeID = left(ID,(len(ID)-1))
			if not isNumeric(compositeID) then call noRecords(compositeID)
			
			SQL = "SELECT composites.*, stanDev.sdAge, stanDev.sdEdu FROM composites LEFT JOIN stanDev ON composites.compositeID = stanDev.compositeID WHERE composites.compositeID = " & compositeID
'			Response.Write("<br>SQL=" & SQL )
			rsDB.Open SQL, comConn, 0,1
			if rsDB.BOF and rsDB.EOF then ' no record found
				rsDB.Close
				call noRecords(compositeID & "C")
			end if

			lblVersion = rsDB("lblVersion")
			groupCode = rsDB("groupCode")
			rCount = rsDB("comCount")
			title = rsDB("title")
			buildText = rsDB("buildText")
					
			call getScores()'../ssi/display_style_scores.asp
			scores(1,0) = formatNumber(scores(1,0),2)

			avgAge = rsDB("avgAge")
			if isNull(avgAge) or avgAge = "0" then avgAge = "N/A"
			avgAge = addZero(avgAge)
			sdAge = rsDB("sdAge")
			if isNull(sdAge) or sdAge = "0" then sdAge = "N/A"
			sdAge = addZero(sdAge)
					
			avgEdu = rsDB("avgEdu")
			if isNull(avgEdu) or avgEdu = "0" then avgEdu = "N/A"
			avgEdu = addZero(avgEdu)
			sdEdu = rsDB("sdEdu")
			if isNull(sdEdu) or sdEdu = "0" then sdEdu = "N/A"
			sdEdu = addZero(sdEdu)
			rsDB.Close
			
		case "a" ' ASSET
			IDasset = true
			assetID = left(ID,(len(ID)-1))
			if not isNumeric(assetID) then call noRecords(assetID)
			
			SQL = "SELECT contact.*, style1, style2, style3, style4, style5, style6, style7, style8, style9, cMean, zip, city, state FROM contact LEFT JOIN userInfo ON contact.ID = userInfo.ID WHERE (contact.ID = " & assetID & ")"
			if not session("adminAccess") then SQL = SQL & " AND groupCode=" & session("groupCode")
'			Response.Write("<br>SQL=" & SQL )
			rsDB.Open SQL, assetConn, 0,1
			if rsDB.BOF and rsDB.EOF then ' no record found
				rsDB.Close
				call noRecords(assetID & "A")
			end if
	
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			groupCode = rsDB("groupCode")
			lblVersion = rsDB("lblVersion")

			full_name = firstName & " " & lastName
			if full_name = " " then full_name = "Name unknown"
			
			call getScores()'../ssi/display_style_scores.asp
			scores(1,0) = formatNumber(scores(1,0),2)
			rsDB.Close
			
		case else ' 13R,13O
			if not isNumeric(ID) then call noRecords(ID)
			
			SQL = "SELECT contact.*, style1, style2, style3, style4, style5, style6, style7, style8, style9, cMean, zip, city, state FROM contact LEFT JOIN userInfo ON contact.ID = userInfo.ID WHERE (contact.ID = " & ID & ")"
			if not session("adminAccess") then SQL = SQL & " AND groupCode=" & session("groupCode")
'			Response.Write("<br>SQL=" & SQL )
			rsDB.Open SQL, instConn, 0,1
			if rsDB.BOF and rsDB.EOF then ' no record found
				rsDB.Close
				call noRecords(ID)
			end if
	
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			groupCode = rsDB("groupCode")
			lblVersion = rsDB("lblVersion")

			full_name = firstName & " " & lastName
			if full_name = " " then full_name = "Name unknown"
			
			call getScores()'../ssi/display_style_scores.asp
			scores(1,0) = formatNumber(scores(1,0),2)

			rsDB.Close
	end select ' IDcustom = true
	
'	+++++++++++ get overlayRecord2 (overlay) data ++++++++++
	select case lCase(right(comID,1))
		case "c" ' custom composite
			comIDcustom = true
			comCompositeID = left(comID,(len(comID)-1))
			if not isNumeric(comCompositeID) then call noRecords(comCompositeID)
		
			comConn2 = comConn
			SQL = "SELECT composites.*, stanDev.sdAge, stanDev.sdEdu FROM composites LEFT JOIN stanDev ON composites.compositeID = stanDev.compositeID WHERE composites.compositeID = " & comCompositeID
			rsDB2.Open SQL, comConn2, 0,1
			if rsDB2.BOF and rsDB2.EOF then ' no record found
				rsDB2.Close
				call noRecords(comCompositeID & "C")
			end if
									
			comlblCode = rsDB2("lblVersion")
			comgroupCode = rsDB2("groupCode")
			comrCount = rsDB2("comCount")
			comTitle = rsDB2("title")
			comBuildText = rsDB2("buildText")
		
			for c = 1 to 9
				scores(2,c) = addZero(rsDB2("style" & c))
			next
			scores(2,0) = formatNumber(rsDB2("cMean"),2)
		
			comAvgAge = rsDB2("avgAge")
			if isNull(comAvgAge) or comAvgAge = "0" then comAvgAge = "N/A"
			comAvgAge = addZero(comAvgAge)
			comsdAge = rsDB2("sdAge")
			if isNull(comsdAge) or comsdAge = "0" then comsdAge = "N/A"
			comsdAge = addZero(comsdAge)
		
			comAvgEdu = rsDB2("avgEdu")
			if isNull(comAvgEdu) or comAvgEdu = "0" then comAvgEdu = "N/A"
			comAvgEdu = addZero(comAvgEdu)
			comsdEdu = rsDB2("sdEdu")
			if isNull(comsdEdu) or comsdEdu = "0" then comsdEdu = "N/A"
			comsdEdu = addZero(comsdEdu)
											
			rsDB2.Close
			
		case "a" ' ASSET
			comIDasset = true
			comAssetID = left(comID,(len(comID)-1))
			if not isNumeric(comAssetID) then call noRecords(comAssetID)

			assetConn2 = assetConn
			SQL = "SELECT contact.*, style1, style2, style3, style4, style5, style6, style7, style8, style9, cMean, zip, city, state FROM contact LEFT JOIN userInfo ON contact.ID = userInfo.ID WHERE (contact.ID = " & comAssetID & ")"
			if not session("adminAccess") then SQL = SQL & " AND groupCode=" & session("groupCode")

'			Response.Write("<br>SQL=" & SQL )
			rsDB2.Open SQL, assetConn2, 0,1
			if rsDB2.BOF and rsDB2.EOF then ' no record found
				rsDB2.Close
				call noRecords(comAssetID & "A")
			end if
			
			comfirstName = rsDB2("firstName")
			comlastName = rsDB2("lastName")
			comgroupCode = rsDB2("groupCode")
			comlblCode = rsDB2("lblVersion")

			comFull_name = comfirstName & " " & comlastName
			if comFull_name = " " then comFull_name = "Name unknown"
			
			for c = 1 to 9
				scores(2,c) = addZero(rsDB2("style" & c))
			next
			scores(2,0) = formatNumber(rsDB2("cMean"),2)
	
			rsDB2.Close
			
		case else' 13R,13O
			if not isNumeric(comID) then call noRecords(comID)
			
			SQL = "SELECT contact.*, style1, style2, style3, style4, style5, style6, style7, style8, style9, cMean, zip, city, state FROM contact LEFT JOIN userInfo ON contact.ID = userInfo.ID WHERE (contact.ID = " & comID & ")"
			if not session("adminAccess") then SQL = SQL & " AND groupCode=" & session("groupCode")
'			Response.Write("<br>SQL=" & SQL )
			rsDB2.Open SQL, instConn, 0,1
			if rsDB2.BOF and rsDB2.EOF then ' no record found
				rsDB2.Close
				call noRecords(comID)
			end if
	
			comfirstName = rsDB2("firstName")
			comlastName = rsDB2("lastName")
			comgroupCode = rsDB2("groupCode")
			comlblCode = rsDB2("lblVersion")

			comFull_name = comfirstName & " " & comlastName
			if comFull_name = " " then comFull_name = "Name unknown"
			
			for c = 1 to 9
				scores(2,c) = addZero(rsDB2("style" & c))
			next
			scores(2,0) = formatNumber(rsDB2("cMean"),2)
		
			rsDB2.Close
	end select' comIDcustom = true

'	Get graph colors and showName	
	graphColor = "0066FF"
	graphOverlayColor = "CCCCCC"
	showName = true
	
	SQL = "SELECT settings.graphColor, settings.graphOverlayColor, settings.showName FROM settings WHERE ID = " & session("adminID")
	rsDB.Open SQL, adminConn,0,1
	if not rsDB.BOF and not rsDB.EOF then ' record found
		graphColor = rsDB("graphColor")
		graphOverlayColor= rsDB("graphOverlayColor")
		showName = rsDB("showName")
	end if
	rsDB.Close
	
	set rsDB = nothing
	set rsDB2 = nothing
	
	Select case lblVersion' <title> info for overlayRecord1
		case "13R"
			graphVersion = "Individual Inventory (ASI)"
			if showName then graphVersion = full_name & ": " & graphVersion
		case "13O"
			graphVersion = "Organizational Inventory (OASI)"
			if showName then graphVersion = full_name & ": " & graphVersion
		case "13G"
			graphVersion = "Composite graph (ASI)"
		case "13M"
			graphVersion = "Male Composite graph (ASI)"
		case "13F"
			graphVersion = "Female Composite graph (ASI)"
		case "13GO"
			graphVersion = "Composite graph (OASI)"
		case "13MO"
			graphVersion = "Male Composite graph (OASI)"
		case "13FO"
			graphVersion = "Female Composite graph (OASI)"
		case "13C"
			graphVersion = "Database Composite ID# " & ID & " : " & title
		case "13A"
			graphVersion = "Situational Inventory (ASSET)"
			if showName then graphVersion = full_name & ": " & graphVersion
	end select
	
	graphTitle = graphVersion
	
	Select case lblVersion
		case "13R","13O","13A"
			graphTitle = graphVersion & " : Group " & groupCode & " : ID# " & ID
		case "13G","13M","13F","13GO","13MO","13FO"
			graphTitle = "Group " & groupCode & " " & graphVersion & " : ID# " & ID
	end select
	
	Select case comlblCode' <title> info for overlay record
		case "13R"
			comGraphVersion = "Individual Inventory (ASI)"
			if showName then comGraphVersion = comfull_name & ": " & comGraphVersion
		case "13O"
			comGraphVersion = "Organizational Inventory (OASI)"
			if showName then comGraphVersion = comfull_name & ": " & comGraphVersion
		case "13G"
			comGraphVersion = "Composite graph (ASI)"
		case "13M"
			comGraphVersion = "Male Composite graph (ASI)"
		case "13F"
			comGraphVersion = "Female Composite graph (ASI)"
		case "13GO"
			comGraphVersion = "Composite graph (OASI)"
		case "13MO"
			comGraphVersion = "Male Composite graph (OASI)"
		case "13FO"
			comGraphVersion = "Female Composite graph (OASI)"
		case "13C"
			comGraphVersion = "Database Composite ID# " & comID & " : " & comtitle				
		case "13A"
			comGraphVersion = "Situational Inventory (ASSET)"
			if showName then comGraphVersion = comfull_name & ": " & comGraphVersion
	end select
	
	comGraphTitle = comGraphVersion
	
	Select case comlblCode
		case "13R","13O","13A"
			comGraphTitle = comGraphVersion & " : Group " & comgroupCode & " : ID# " & comID
		case "13G","13M","13F","13GO","13MO","13FO"
			comGraphTitle = "Group " & comgroupCode & " " & comGraphVersion & " : ID# " & comID
	end select
	
	pageTitle = graphTitle & " / " & comGraphTitle
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body onLoad="<%=onLoadMenu%>" background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table border="0" class='fontMed' cellpadding="0" cellspacing="0" width="640">
  <tr>
	<td colspan='<%=colSpan%>' align="center">&nbsp<br><%
	
		if session("onWeb") then
%>
			<!--#include virtual='/ssi/graph_compare.asp'-->
<%
  			else
				Response.Write("<img src='images/graph_compare.gif' width='594' height='484'>" & chr(10))
		end if	%>

    </td>
  </tr>
</table>
</center></div>
<%	
'	Adjust text for light grey, graph already drawn using colors
	if graphColor = "CCCCCC" then graphColor = "666666"
	if graphOverlayColor = "CCCCCC" then graphOverlayColor = "666666"
		
	call sortScores()'../ssi/display_style_scores.asp

	for c = 0 to 9
		scores(1,c) = "<font color='#" & graphColor & "'>" & scores(1,c) & "</font>"' set first scores to display in blue
		scores(2,c) = " / <font color='#" & graphOverlayColor & "'>" & scores(2,c) & "</font>"' set comparison scores to display in grey
	next

	call displayScores()'../ssi/display_style_scores.asp
	
	function recordInfo(lblVersion)
		select case lblVersion
			case "13R", "13O"
				recordInfo = graphVersion
				if showName then recordInfo = recordInfo & ":&nbsp;<a href='inventory_display.asp?ID=" & ID & "' class='linkMed'>ID# " & ID & "</a>&nbsp;:&nbsp;<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>Group " & groupCode & "</a> :&nbsp;<a href='graph_setup.asp?ID=" & ID & "' class='linkMed'>View graph</a>"
			case "13A"
				recordInfo = graphVersion
				if showName then recordInfo = recordInfo & ":&nbsp;<a href='asset_edit.asp?ID=" & ID & "' class='linkMed'>ID# " & ID & "</a>&nbsp;:&nbsp;<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>Group " & groupCode & "</a> :&nbsp;<a href='graph_setup.asp?ID=" & ID & "' class='linkMed'>View graph</a>"
			case "13C"' custom composite
				recordInfo = "Database Composite"
				if showName then recordInfo = recordInfo & " <a href='composites_db_edit.asp?compositeID=" & ID & "' class='linkMed'>ID# " & ID & "</a>&nbsp;:&nbsp;<a href='graph_setup.asp?ID=" & ID & "' class='linkMed'>View graph</a>"
				recordInfo = recordInfo & "<br>" & rCount & " records are in this composite."
				recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font><br>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font>"
				recordInfo = recordInfo & "<br>" & buildText
			case else ' 13G, 13GO, 13F, 13FO, 13M, 13MO
				recordInfo = graphVersion
				if showName then recordInfo = recordInfo & ": <a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>Group " & groupCode & "</a>:&nbsp;<a href='inventory_display.asp?ID=" & ID & "' class='linkMed'>ID# " & ID & "</a>&nbsp;:&nbsp;<a href='graph_setup.asp?ID=" & ID & "' class='linkMed'>View graph</a>"
				recordInfo = recordInfo & "<br>" & rCount & " records are in this composite."
				recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "<br>Average Education:&nbsp;" & avgEdu
		end select
	end function
	
	function comRecordInfo(comlblCode)
		select case comlblCode
			case "13R", "13O"
				comRecordInfo = comGraphVersion
				if showName then comRecordInfo = comRecordInfo & ":&nbsp;<a href='inventory_display.asp?ID=" & comID & "' class='linkMed'>ID# " & comID & "</a> :&nbsp;<a href='groups_display.asp?groupCode=" & comgroupCode & "' class='linkMed'>Group " & comgroupCode & "</a>&nbsp;:&nbsp;<a href='graph_setup.asp?ID=" & comID & "' class='linkMed'>View graph</a>"
			case "13A"
				comRecordInfo = comGraphVersion
				if showName then comRecordInfo = comRecordInfo & ":&nbsp;<a href='asset_edit.asp?ID=" & comID & "' class='linkMed'>ID# " & comID & "</a> :&nbsp;<a href='groups_display.asp?groupCode=" & comgroupCode & "' class='linkMed'>Group " & comgroupCode & "</a>&nbsp;:&nbsp;<a href='graph_setup.asp?ID=" & comID & "' class='linkMed'>View graph</a>"
			case "13C"' custom composite
				comRecordInfo = "Database Composite"
				if showName then comRecordInfo = comRecordInfo & " <a href='composites_db_edit.asp?compositeID=" & comID & "' class='linkMed'>ID# " & comID & "</a> :&nbsp;<a href='graph_setup.asp?ID=" & comID & "' class='linkMed'>View graph</a>&nbsp;"
				comRecordInfo = comRecordInfo & "<br>" & comrCount & " records are in this composite."
				comRecordInfo = comRecordInfo & "<br>Average Age:&nbsp;" & comavgAge & "&nbsp;<font color='#996600'>(" & comsdAge & ")</font><br>Average Education:&nbsp;" & comavgEdu & "&nbsp;<font color='#996600'>(" & comsdEdu & ")</font>"
				comRecordInfo = comRecordInfo & "<br>" & comBuildText
			case else' 13G, 13GO, 13F, 13FO, 13M, 13MO
				comRecordInfo = comGraphVersion
				if showName then comRecordInfo = comRecordInfo & ": <a href='groups_display.asp?groupCode=" & comgroupCode & "' class='linkMed'>Group " & comgroupCode & "</a>:&nbsp;<a href='inventory_display.asp?ID=" & comID & "' class='linkMed'>ID# " & comID & "</a>&nbsp;:&nbsp;<a href='graph_setup.asp?ID=" & comID & "' class='linkMed'>View graph</a>"
				comRecordInfo = comRecordInfo & "<br>" & comrCount & " records are in this composite."
				comRecordInfo = comRecordInfo & "<br>Average Age:&nbsp;" & comavgAge & "<br>Average Education:&nbsp;" & comavgEdu
		end select
	end function
	

%>
<div align="center"><center>
<table border="0" class='fontMed' cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td width="70"><img src='../images/spacer.gif' width="70" height="1"></td>
	<td width="<%=tableWidth-70%>"><img src='../images/spacer.gif' width="<%=tableWidth-70%>" height="1"></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'><b>Legend:</b><br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'></td>
  </tr>
  <tr>
	<td align='right' valign='top'><font color="#<%=graphColor%>">Record 1:&nbsp;</font></td>
	<td><font color="#<%=graphColor%>"><%=recordInfo(lblVersion)%></font></td>
  </tr>
  <tr>
    <td align='right' valign='top'><font color='#<%=graphOverlayColor%>'>Record 2:&nbsp;</td>
    <td><font color='#<%=graphOverlayColor%>'><%=comRecordInfo(comlblCode)%></font></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
