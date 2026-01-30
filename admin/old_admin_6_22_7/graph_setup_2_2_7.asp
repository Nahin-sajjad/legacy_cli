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
	colspan = 1
	
	pageTitle = "Graph"

	ID = Request.QueryString("ID")
'	if ID = "" or not isNumeric(ID) then Response.Redirect("inventory.asp?msgCode=1&search=hold")

	if ID <> "" then
		session("menuIdNum") = ID
		onLoadMenu = "parent.nav.document.menuIdNum.searchText.value='" & ID & "';"
	end if
	
	sub noRecords(idNum)
'		Response.Redirect("../kb/menu_inventory.asp?msgCode=1&idNum=" & idNum)
		Response.Redirect("inventory.asp?msgCode=1&search=hold")
	end sub
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")
	
	select case lCase(right(ID,1))
		case "c" ' database or group composite
			IDcustom = true
			compositeID = left(ID,(len(ID)-1))
			if not isNumeric(compositeID) then call noRecords(ID)
		
			SQL = "SELECT composites.*, stanDev.* FROM composites INNER JOIN stanDev ON stanDev.compositeID = composites.compositeID WHERE composites.compositeID=" & compositeID
			rsDB.Open SQL,comConn,0,1
			if rsDB.BOF and rsDB.EOF then ' no record found
				rsDB.Close
				call noRecords(ID & "C")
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
				
			showSD = true
			for c = 1 to 9 ' set 2nd number display to standard deviation scores
				scores(2,c) = "<font color='#996600'>(" & addZero(rsDB("sdStyle" & c)) & ")"
			next
			scores(2,0) = "<font color='#996600'>(" & rsDB("sdcMean") & ")"

			rsDB.Close
		
		case "a"
			IDasset = true
			assetID = left(ID,(len(ID)-1))
			if not isNumeric(assetID) then call noRecords(ID)
		
			SQL = "SELECT contact.*, userInfo.style1, style2, style3, style4, style5, style6, style7, style8, style9, cMean, zip, city, state FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID WHERE (contact.ID = " & assetID & ")"
			if not session("adminAccess") then SQL = SQL & " AND groupCode=" & session("groupCode")
			rsDB.Open SQL,assetConn,0,1
			if rsDB.BOF and rsDB.EOF then ' no record found
				rsDB.Close
				call noRecords(ID & "A")
			end if

			lblVersion = "13A"
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			groupCode = rsDB("groupCode")
			lblVersion = rsDB("lblVersion")
			
			full_name = firstName & " " & lastName
			if full_name = " " then full_name = "Name unknown"
		
			call getScores()'../ssi/display_style_scores.asp	
			scores(1,0) = formatNumber(scores(1,0),2)
					
			showSD = false
			rsDB.Close		
		
		case else ' 13R,13O
			if not isNumeric(ID) then call noRecords(ID)
			
			SQL = "SELECT contact.*, style1, style2, style3, style4, style5, style6, style7, style8, style9, cMean, zip, city, state FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID WHERE (contact.ID = " & ID & ")"
			if not session("adminAccess") then SQL = SQL & " AND groupCode=" & session("groupCode")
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
			
		'	if lblVersion = "13R" or lblVersion = "13O" then
		'	end if
			rsDB.Close
			
		'	SQL = "SELECT stanDev.* FROM stanDev WHERE ID=" & ID
		'	rsDB.Open SQL, instConn, 0,1
		'	if not rsDB.BOF and not rsDB.EOF then ' record found
		'		sdAge = rsDB("sdAge")
		'		sdEdu = rsDB("sdEdu")
		'		for c = 1 to 9' set 2nd number display to standard deviation scores
		'			scores(2,c) = "<font color='#996600'>(" & addZero(rsDB("sdStyle" & c)) & ")"
		'		next
		'		scores(2,0) = "<font color='#996600'>(" & rsDB("sdcMean") & ")"
		'		showSD = true
		'	end if
		'	rsDB.Close
			
	end select '	right(ID,1) = "C"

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

	Select case lblVersion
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
			graphVersion = "Database Composite"
			if showName then graphVersion = "Database Composite ID# " & ID & " : " & title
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
	
	pageTitle = graphVersion
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body onLoad="<%=onLoadMenu%>" background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table border="0" class='fontMed' cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td width="<%=tableWidth%>"><img src='../images/spacer.gif' width="<%=tableWidth%>" height="1"></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>' align="center">&nbsp;<br><%
		if session("onWeb") then
%>
			<!--#include virtual='/ssi/graph.asp'-->
<%
  			else
				Response.Write("<img src='images/graph_single.gif' width='590' height='480'>" & chr(10))
		end if	%>
  	</td>
  </tr>
</table>
</center></div>
<%
	call sortScores()'../instruments/ssi/display_style_scores.asp

	call displayScores()'../instruments/ssi/display_style_scores.asp
	
	function recordInfo(lblVersion)
		select case lblVersion
			case "13R", "13O"
				recordInfo = graphVersion
				if showName then recordInfo = recordInfo & " :&nbsp;ID# <a href='inventory_display.asp?ID=" & ID & "' class='linkMed'>" & ID & "</a> :&nbsp;Group <a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>" & groupCode & "</a>"
			case "13A"
				recordInfo = graphVersion & " :&nbsp;ID# <a href='asset_record_display.asp?ID=" & ID & "' class='linkMed'>" & ID & "</a> :&nbsp;Group <a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>" & groupCode & "</a>"
			case "13C"' custom composite
				recordInfo = "Database Composite ID# <a href='composites_db_edit.asp?compositeID=" & ID & "' class='linkMed'>" & ID & "</a>"
				recordInfo = recordInfo & "<br>" & rCount & " records are in this composite."
				recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font><br>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font>"
				recordInfo = recordInfo & "<br>" & buildText
			case else' 13G, 13GO, 13F, 13FO, 13M, 13MO
				recordInfo = "Group <a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>" & groupCode & "</a> " & graphVersion & "  :&nbsp;ID# <a href='inventory_display.asp?ID=" & ID & "' class='linkMed'>" & ID & "</a>"
				recordInfo = recordInfo & "<br>" & rCount & " records are in this composite."
		'		recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "<br>Average Education:&nbsp;" & avgEdu
				recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font><br>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font>"
		end select
	end function
		
%>
<div align="center"><center>
<table border="0" class='fontMed' cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td width="<%=tableWidth%>"><img src='../images/spacer.gif' width="<%=tableWidth%>" height="1"></td>
  </tr>
  <tr><!-- recordInfo -->
    <td colspan='<%=colSpan%>'>&nbsp;<br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'><br><%=recordInfo(lblVersion)%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>' align='center'>
<%
		if showSD then Response.Write("<small><font color='#996600'>* Numbers in parenthesis are the Standard Deviation</font></small><br>")
%>
	</td>
  </tr>	
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
