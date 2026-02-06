<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	if not session("passAccess") then Response.Redirect("../login.asp?task=logout")
	if not session("passAccess") and not session("memberAccess") then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")

%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/graph.asp'-->
	
<%
'	+++++	Define page vars
	frameName = "kb"
	extraWidth = 10
	tableWidth = 600 - extraWidth
	colSpan = 2
	
	pageTitle = "ASI Conventions and Codes"
	linkedPageTitle = "<a href='codes_menu.asp' class='linkHeading'>" & pageTitle & "</a>&nbsp;"
	
	basePageTitle = "<a href='menu_kb.asp' class='linkHeading'>Knowledge Base:</a>&nbsp;"
	if not session("passAccess") then basePageTitle = "Knowledge Base:&nbsp;"
	
	task = Request.QueryString("task")
	PGRAPH = Request.QueryString("PGRAPH") '99=From PHP -> createPolarGraph.PHP
	PGRAPH=99 'JWTEMP	
			
'	+++++	formatS will display a value and the singular or plural text supplied	
	function formatS(subValue,subSingular,subPlural) ' "month","months") ' v2 6/29/5
		if subValue = "" or isNull(subValue) or not isNumeric(subValue) then subValue = 0
		if subValue = 1 then
			
			formatS = formatNumber(subValue,0,-1,0,-1) & " " & subSingular ' v2 6/29/5
			else
				formatS = formatNumber(subValue,0,-1,0,-1) & " " & subPlural ' v2 6/29/5
		end if
	end function
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	if task = "spss" or task = "codebook" or task = "oldcodebook" then pageIconHtml = "<img src='../images/icon_spss.gif' width='18' height='18'>" & pageIconHtml
	
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner_cprc.asp'-->

<div align='center'><center>
<table class='tableStyle1m' width='<%=tableWidth+extraWidth%>' cellpadding='0' cellspacing='0'>
  <tr>
    <td align='left' height='26'><%=basePageTitle%><%=linkedPageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2m" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td colspan='<%=colspan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <tr>
	<td>
	<table class='fontMed' cellpadding='0' cellspacing='0' width='100%'>
<%
	function threeDigit(theCode)
		select case len(theCode)
			case 1
				threeDigit = "&nbsp;&nbsp;&nbsp;&nbsp;" & theCode
			case 2
				threeDigit = "&nbsp;&nbsp;" & theCode
			case 3
				threeDigit = theCode
			case else
				threeDigit = "&nbsp;"
		end select	
	end function
	
	if task = "graphColors" then ' display current colors used for different graphs
		set Image = Server.CreateObject("AspImage.Image")
		dim scores(3,10) ' default values to create graph and legend
		for c = 1 to 9
			scores(1,c) = 1
			scores(3,c) = c
		next
		
		Response.write("<tr><td colspan='2'><font class='fontLarge'>Polar Graph Colors:</font><br>&nbsp;</td></tr>")
		Response.write("<tr><td colspan='2'>These colors represent the <em>ASI Defaults</em> setting for polar graphs.<br>&nbsp;</td></tr>")
		call showLegend(application("graphColorAsiM"),"",0,"Individual Inventory Male ASI (13R)")
		call showLegend(application("graphColorAsiF"),"",0,"Individual Inventory Female ASI (13R)")
		call showLegend(application("graphColorAsiComp"),"",0,"Individual Inventory Group Composite ASI's (13G)")
		call showLegend(application("graphColorAsiComp"),application("graphColorAsiM"),4,"Individual Inventory Male Composite ASI's (13M)")
		call showLegend(application("graphColorAsiComp"),application("graphColorAsiF"),4,"Individual Inventory Female Composite ASI's (13F)")
		
		Response.write("<tr><td colspan='2'>&nbsp;</td></tr>")
		call showLegend(application("graphColor360"),"",0,"360 Evaluator Inventory (13EG)")
		call showLegend(application("graphColor360M"),"",0,"Male 360 Evaluator Inventory (13EM)")
		call showLegend(application("graphColor360F"),"",0,"Female 360 Evaluator Inventory (13EF)")
		
		Response.write("<tr><td colspan='2'>&nbsp;</td></tr>")
		call showLegend(application("graphColorOasiM"),"",0,"Organizational Inventory Male OASI (13O)")
		call showLegend(application("graphColorOasiF"),"",0,"Organizational Inventory Female OASI (13O)")
		call showLegend(application("graphColorOasiComp"),"",0,"Organizational Inventory Group Composite OASI's (13GO)")
		call showLegend(application("graphColorOasiComp"),application("graphColorOasiM"),4,"Organizational Inventory Male Composite OASI's (13MO)")
		call showLegend(application("graphColorOasiComp"),application("graphColorOasiF"),4,"Organizational Inventory Female Composite OASI's (13FO)")
		
		Response.write("<tr><td colspan='2'>&nbsp;</td></tr>")
		call showLegend(application("graphColorComposite"),application("graphColorComposite"),0,"Custom Database Composite ASI's (13C)")
		call showLegend(application("graphColorAsset"),application("graphColorAsset"),0,"Situational Evaluation Technique ASSET's (13A)")
		call showLegend(application("graphColorDefault"),application("graphColorDefault"),0,"Default Graph Color")
		
		set Image = nothing		
	end if ' graphColors

	sub showLegend(subColor,subColor2,subBrushStyle,subText)
		if PGRAPH=99 then
			legendImageUrl = "http://assess.connectiveleadership.com/tools/createPolarGraph.php?type=legend&color=" & subColor & """"
			Response.Write("<tr>")
			Response.Write("  <td width='70'><img src='" & legendImageURL & "' border='0' class='imageStyle1'>&nbsp;</td>")
		else
			graphName = createGraph(subColor,subColor2,subBrushStyle,"legend") ' ssi/graph.asp, draws and saves graph and legend then returns the graph name	
			Response.Write("<tr>")
			Response.Write("  <td width='70'><img src='../results/graphs/legend_" & graphName & "' border='0' class='imageStyle1'>&nbsp;</td>")
		end if
		Response.Write("  <td valign='top'>" & subText & "</td>")
		Response.Write("</tr>")
	end sub
	
	if task = "spss" or task = "codebook" or task = "oldcodebook" then
		set rsDB = Server.CreateObject("ADODB.Recordset")
		
'		Create an array from the spss db table info	for the OLD SPSS fields to output
		Set cnDB = Server.CreateObject("ADODB.Connection")
		cnDB.Open codesConn
		SQL = "SELECT spss.oldSpssOrder, spss.columnName, spss.spssColumnName, spss.validationCode, spss.oldSpssColumnPos, spss.oldSpssColumnWidth, spss.notes FROM codes.spss WHERE oldSpssInclude=1 ORDER BY oldSpssOrder ASC"
		if task = "spss" then SQL = "SELECT spss.oldSpssOrder, spss.columnName, spss.spssColumnName, spss.validationCode, spss.oldSpssColumnPos, spss.oldSpssColumnWidth FROM codes.spss WHERE oldSpssInclude=1 ORDER BY oldSpssOrder ASC"
		Set rstGetRows = cnDB.Execute(SQL)
		if not rstGetRows.bof and not rstGetRows.eof then
			demogOld = rstGetRows.GetRows() ' make array (6,x) 0=order, 1=cName, 2=spssCname, 3=valCode, 4=colPos, 5=colWidth, 6=notes
			rstGetRows.Close
			else
				dim demogOld(6,0)
		end if
		Set rstGetRows = Nothing
		cnDB.Close
		Set cnDB = Nothing
		demogOldCount = UBound(demogOld, 2) + 1 ' add 1 to compensate for starting at 0
	
	'	Create an array from the spss db table info	for the SPSS fields to output
		Set cnDB = Server.CreateObject("ADODB.Connection")
		cnDB.Open codesConn
		SQL = "SELECT spss.spssOrder, spss.columnName, spss.spssColumnName, spss.validationCode, spss.spssColumnPos, spss.spssColumnWidth, spss.notes FROM codes.spss WHERE spssInclude=1 ORDER BY spssOrder ASC"
		if task = "spss" then SQL = "SELECT spss.spssOrder, spss.columnName, spss.spssColumnName, spss.validationCode, spss.spssColumnPos, spss.spssColumnWidth FROM codes.spss WHERE spssInclude=1 ORDER BY spssOrder ASC"
		Set rstGetRows = cnDB.Execute(SQL)
		if not rstGetRows.bof and not rstGetRows.eof then
			demog = rstGetRows.GetRows() ' make array (6,x) 0=order, 1=cName, 2=spssCname, 3=valCode, 4=colPos, 5=colWidth, 6=notes
			rstGetRows.Close
			else
				dim demog(6,0)
		end if
		Set rstGetRows = Nothing
		cnDB.Close
		Set cnDB = Nothing
		demogCount = UBound(demog, 2) + 1 ' add 1 to compensate for starting at 0
		
	end if

	if task = "oldcodebook" then
		columns = 2
	
		colWidthCount = 0
		colCount = 0
	
		Response.write("<tr><td><font class='fontLarge'>Old Data file code book</font></td></tr>")
		Response.Write("<tr><td><div align='center'><center><table class='fontMed' border='0' cellpadding='1' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
		Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
		Response.Write("<tr><td width='120'><b>Record 1</b></td><td></td></tr>" & chr(10))
		Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
		
		for c = 0 to 31 ' column 32 = part time homemaker (Use 32-1 for the array)
			colWidthCount = colWidthCount + demogOld(5,c)
			colCount = colCount + 1
			
			colText = "Column " & demogOld(4,c)
			if demogOld(5,c) > 1 then colText = "Columns " & demogOld(4,c) & "-" & (demogOld(4,c) + (demogOld(5,c)-1))
			
			Response.Write("<tr>")
			Response.Write("<td valign='top'>" & colText & chr(10))
			Response.Write("<br>Characters " & demogOld(5,c) & chr(10))
			Response.Write("<br>" & demogOld(2,c) & "</td>" & chr(10))
			Response.Write("  <td valign='top'>" & demogOld(6,c) & "</td>" & chr(10))
			Response.Write("</tr>" & chr(10))
			Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer.gif' width='10' height='12'></td></tr>" & chr(10))
		next

'		Column 56-100, 45 questions	
		Response.Write("<tr>")
		Response.Write("<td valign='top'>Columns 56-100<br>Characters 45<br>q1 to q45</td>" & chr(10))
		Response.Write("  <td valign='top'>" & demogOld(6,32) & "</td>" & chr(10))
		Response.Write("</tr>" & chr(10))
		Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer.gif' width='10' height='12'></td></tr>" & chr(10))
	
		for c = 33 to demogOldCount-1 ' subtract 1 because the array starts at zero
			colWidthCount = colWidthCount + demogOld(5,c)
			colCount = colCount + 1

			colText = "Column " & demogOld(4,c)
			if demogOld(5,c) > 1 then colText = "Columns " & demogOld(4,c) & "-" & (demogOld(4,c) + (demogOld(5,c)-1))
			
			Response.Write("<tr>")
			Response.Write("<td valign='top'>" & colText & chr(10))
			Response.Write("<br>Characters " & demogOld(5,c) & chr(10))
			Response.Write("<br>" & demogOld(2,c) & "</td>" & chr(10))
			Response.Write("  <td valign='top'>" & demogOld(6,c) & "</td>" & chr(10))
			Response.Write("</tr>" & chr(10))
			Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer.gif' width='10' height='12'></td></tr>" & chr(10))
		next
		set rsDB = nothing
	end if

	if task = "codebook" then
		columns = 2
	
		colWidthCount = 0
		colCount = 0
	
		Response.write("<tr><td><font class='fontLarge'>Data file code book 1/31/2007</font></td></tr>")
		Response.Write("<tr><td><div align='center'><center><table class='fontMed' border='0' cellpadding='1' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
		Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
		Response.Write("<tr><td width='120'><b>Record 1</b></td><td></td></tr>" & chr(10))
		Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
		
		for c = 0 to demogCount-1'-1 ' subtract 1 because the array starts at zero, and 1 to ignore the 45 questions in the last field
			colWidthCount = colWidthCount + demog(5,c)
			colCount = colCount + 1
			
			colText = "Column " & demog(4,c)
			if demog(5,c) > 1 then colText = "Columns " & demog(4,c) & "-" & (demog(4,c) + (demog(5,c)-1))
			
			Response.Write("<tr>")
			Response.Write("<td valign='top'>" & colText & chr(10))
			Response.Write("<br>Characters " & demog(5,c) & chr(10))
			Response.Write("<br>" & demog(2,c) & "</td>" & chr(10))
			Response.Write("  <td valign='top'>" & demog(6,c) & "</td>" & chr(10))
			Response.Write("</tr>" & chr(10))
			Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer.gif' width='10' height='12'></td></tr>" & chr(10))
		next

'		Column ??-???, 45 questions	
	'	Response.Write("<tr>")
	'	Response.Write("<td valign='top'>Columns 708-752<br>Characters 45<br>q1 to q45</td>" & chr(10))
	'	Response.Write("  <td valign='top'>" & demog(6,demogCount-1) & "</td>" & chr(10))
	'	Response.Write("</tr>" & chr(10))
		Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer.gif' width='10' height='12'></td></tr>" & chr(10))
	
		set rsDB = nothing
	end if
	
	if task = "spss" then
		columns = 6
	
		if Request.QueryString("ver") = "o" then ' remove when old spss is obsolete
'			+++++	Disply the spss db table info for the OLD SPSS fields
			colWidthCount = 0
			colCount = 0
			
			Response.write("<tr><td>&nbsp;<br><font class='fontLarge'>Old data file column and code chart</font></td></tr>")
			Response.Write("<tr><td><div align='center'><center><table class='fontMed' border='0' cellpadding='1' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
			Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
			Response.Write("<tr><td>Order</td><td>Database Column Name</td><td>SPSS<br>Column Name</td><td>Column<br>Position</td><td>Column<br>Width</td><td>Character<br>Count</td></tr>" & chr(10))
			Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
			for c = 0 to 31 ' column 32 = part time homemaker (Use 32-1 for the array)
				colWidthCount = colWidthCount + demogOld(5,c)
				colCount = colCount + 1
				Response.Write("<tr><td>" & demogOld(0,c) & "</td>" & chr(10))
				Response.Write("  <td>" & demogOld(1,c) & "</td>" & chr(10))
				Response.Write("  <td>" & demogOld(2,c) & "</td>" & chr(10))
				Response.Write("  <td>" & demogOld(4,c) & "</td>" & chr(10))
				Response.Write("  <td>" & demogOld(5,c) & "</td>" & chr(10))
				Response.Write("  <td>" & colWidthCount & "</td>" & chr(10))
				Response.Write("</tr>" & chr(10))
			next
	'		Add 45 questions
			for c = 1 to 45
				colWidthCount = colWidthCount + 1
				colCount = colCount + 1
				Response.Write("<tr><td>" & demogOld(0,33-1)-1+c & "</td>" & chr(10))
				Response.Write("  <td>q" & c & "</td>" & chr(10))
				Response.Write("  <td>Q" & c & "</td>" & chr(10))
				Response.Write("  <td>" & demogOld(4,33-1)-1+c & "</td>" & chr(10))
				Response.Write("  <td>1</td>" & chr(10))
				Response.Write("  <td>" & colWidthCount & "</td>" & chr(10))
				Response.Write("</tr>" & chr(10))
			next
	'		Add the rest of the fields
			for c = 33 to demogOldCount-1 ' subtract 1 because the array starts at zero
				colWidthCount = colWidthCount + demogOld(5,c)
				colCount = colCount + 1
				Response.Write("<tr><td>" & demogOld(0,c) & "</td>" & chr(10))
				Response.Write("  <td>" & demogOld(1,c) & "</td>" & chr(10))
				Response.Write("  <td>" & demogOld(2,c) & "</td>" & chr(10))
				Response.Write("  <td>" & demogOld(4,c) & "</td>" & chr(10))
				Response.Write("  <td>" & demogOld(5,c) & "</td>" & chr(10))
				Response.Write("  <td>" & colWidthCount & "</td>" & chr(10))
				Response.Write("</tr>" & chr(10))
			next
			c = demogOldCount-1
			Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
			Response.Write("<tr><td colspan='2'>" & colCount & " columns in this datafile</td>")
			Response.Write("<td align='right'>Total characters:</td><td>" & demogOld(4,c) + demogOld(5,c) - 1 & "</td><td>" & colWidthCount & "</td></tr>" & chr(10))
			Response.Write("</table></center></div></td></tr>" & chr(10))
		
		else ' remove when old spss is obsolete
'		+++++	Disply the spss db table info for the SPSS fields
		colWidthCount = 0
		colCount = 0
		
		Response.write("<tr><td>&nbsp;<br><font class='fontLarge'>New data file column and code chart</font></td></tr>")
		Response.Write("<tr><td><div align='center'><center><table class='fontMed' border='0' cellpadding='1' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
		Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
		Response.Write("<tr><td>Order</td><td>Database Column Name</td><td>SPSS<br>Column Name</td><td>Column<br>Position</td><td>Column<br>Width</td><td>Character<br>Count</td></tr>" & chr(10))
		Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
		for c = 0 to demogCount-1'-1 ' subtract 1 because the array starts at zero, and 1 to ignore the 45 questions in the last field
'		for c = 0 to 31 ' column 32 = part time homemaker (Use 32-1 for the array)
			colWidthCount = colWidthCount + demog(5,c)
			colCount = colCount + 1
			Response.Write("<tr><td>" & demog(0,c) & "</td>" & chr(10))
			Response.Write("  <td>" & demog(1,c) & "</td>" & chr(10))
			Response.Write("  <td>" & demog(2,c) & "</td>" & chr(10))
			Response.Write("  <td>" & demog(4,c) & "</td>" & chr(10))
			Response.Write("  <td>" & demog(5,c) & "</td>" & chr(10))
			Response.Write("  <td>" & colWidthCount & "</td>" & chr(10))
			Response.Write("</tr>" & chr(10))
		next
'		Add 45 questions
	'	for c = 1 to 45
	'		colWidthCount = colWidthCount + 1
	'		colCount = colCount + 1
	'		Response.Write("<tr><td>" & demog(0,demogCount-1)-1+c & "</td>" & chr(10))
	'		Response.Write("  <td>q" & c & "</td>" & chr(10))
	'		Response.Write("  <td>Q" & c & "</td>" & chr(10))
	'		Response.Write("  <td>" & demog(4,demogCount-1)-1+c & "</td>" & chr(10))
	'		Response.Write("  <td>1</td>" & chr(10))
	'		Response.Write("  <td>" & colWidthCount & "</td>" & chr(10))
	'		Response.Write("</tr>" & chr(10))
	'	next
		
		c = demogCount-1
		Response.Write("<tr><td colspan='" & columns & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
		Response.Write("<tr><td colspan='2'>" & colCount & " columns in this datafile</td>")
		Response.Write("<td align='right'>Total characters:</td><td>" & demog(4,c) + demog(5,c) - 1 & "</td><td>" & colWidthCount & "</td></tr>" & chr(10))
		Response.Write("</table></center></div></td></tr>" & chr(10))
		
	end if ' remove when old spss is obsolete
	
		set rsDB = nothing
	end if
	
	if task = "cm" then
		columns = 3
		theCounter = 1
		Set rsDB = server.CreateObject("ADODB.Recordset")
		SQL = "SELECT degree_field.fieldCode, degree_field.field FROM codes.degree_field ORDER BY fieldCode ASC"	
		rsDB.CursorLocation = 3
		rsDB.Open SQL, codesConn,1,1
		rCount = rsDB.RecordCount
		oneColCount = cInt(rCount / columns) + 1
		
		Response.write("<tr><td><font class='fontLarge'>College Major / Field codes</font><br>&nbsp;</td></tr>")
		
		Response.Write("<tr><td><div align='center'><center><table border='0' cellpadding='1' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
		Response.Write("<tr><td valign='top' class='fontSmall'>" & chr(10))
		while not rsDB.EOF
			Response.Write( threeDigit(rsDB("fieldCode")) & " " & rsDB("field") & "<br>" )
			theCounter = theCounter + 1
			if theCounter => oneColCount then
				Response.Write("</td><td valign='top' class='fontSmall'>" & chr(10))
				theCounter = 1
			end if
			rsDB.MoveNext
		wend
	
		rsDB.Close
		set rsDB = nothing
		Response.Write("</td></tr></table></center></div></td></tr>" & chr(10))
	end if
	
	if task = "cc" then
		columns = 2
		theCounter = 1
		Set rsDB = server.CreateObject("ADODB.Recordset")
		SQL = "SELECT countries.countryCode, countries.oldCode, countries.country FROM codes.countries ORDER BY country ASC"
		rsDB.CursorLocation = 3
		rsDB.Open SQL, codesConn,1,1
		rCount = rsDB.RecordCount
		oneColCount = cInt(rCount / columns) + 2
	
		Response.write("<tr><td><font class='fontLarge'>Citizenship / Country codes</font>&nbsp;<font class='fontSmall'>(Old codes used until 9/30/2004 are in parenthesis)</font><br>&nbsp;</td></tr>")
		
		Response.Write("<div align='center'><center><table border='0' cellpadding='1' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
		Response.Write("<tr><td valign='top' class='fontSmall' width='%50'>" & chr(10))
		while not rsDB.EOF
			oldCode = rsDB("oldCode")
			if isNull(oldCode) then oldCode = "N/A"
			Response.Write( threeDigit(rsDB("countryCode")) & " " & rsDB("country") & " (" & oldCode & ")<br>" )
			theCounter = theCounter + 1
			if theCounter => oneColCount then
				Response.Write("</td><td valign='top' class='fontSmall' width='%50'>" & chr(10))
				theCounter = 1
			end if
			rsDB.MoveNext
		wend
	
		rsDB.Close
		set rsDB = nothing
		Response.Write("</td></tr></table></center></div></td></tr>" & chr(10))
	end if
	
	if task = "soc" then
		columns = 2
		theCounter = 1
		Set rsDB = server.CreateObject("ADODB.Recordset")
		SQL = "SELECT soc.socCode, occupation, socExtra.extraText, socSeeAlso.seeAlso FROM ((codes.soc LEFT JOIN codes.socExtra ON soc.socCode=socExtra.socCode) LEFT JOIN codes.socSeeAlso ON soc.socCode=socSeeAlso.socCode) ORDER BY soc.socCode ASC"	
		rsDB.CursorLocation = 3
		rsDB.Open SQL, codesConn,1,1
		rCount = rsDB.RecordCount
		oneColCount = cInt(rCount / columns) + 2 + 47
	
		Response.write("<tr><td><font class='fontLarge'>Standard Occupational Classification (SOC) codes</font><br>&nbsp;</td></tr>")
		
		Response.Write("<div align='center'><center><table border='0' cellpadding='1' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
		Response.Write("<tr><td valign='top' class='fontSmall' width='%50'>" & chr(10))
		while not rsDB.EOF
			Response.Write( rsDB("socCode") & " " & rsDB("occupation") & rsDB("extraText"))
			if rsDB("seeAlso") <> "" then Response.Write("&nbsp;;&nbsp;" & rsDB("seeAlso"))
			Response.Write("<br>")
			theCounter = theCounter + 1
			if theCounter => oneColCount then
				Response.Write("</td><td valign='top' class='fontSmall' width='%50'>" & chr(10))
				theCounter = 1
			end if
			rsDB.MoveNext
		wend
	
		rsDB.Close
		set rsDB = nothing
		Response.Write("</td></tr></table></center></div></td></tr>" & chr(10))
	end if
	
	if task = "naics" then
		columns = 2
		theCounter = 1
		Set rsDB = server.CreateObject("ADODB.Recordset")
		SQL = "SELECT naicsCode, title FROM codes.naics ORDER BY naicsCode ASC"
		rsDB.CursorLocation = 3
		rsDB.Open SQL, codesConn,1,1
		rCount = rsDB.RecordCount
		oneColCount = cInt(rCount / columns) + 2
	
		Response.write("<tr><td><font class='fontLarge'>North American Industry Classification System (NAICS) codes</font><br>&nbsp;</td></tr>")
		
		Response.Write("<div align='center'><center><table border='0' cellpadding='1' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
		Response.Write("<tr><td valign='top' class='fontSmall' width='%50'>" & chr(10))
		while not rsDB.EOF
			Response.Write( rsDB("naicsCode") & " " & rsDB("title") & "<br>" )
			theCounter = theCounter + 1
			if theCounter => oneColCount then
				Response.Write("</td><td valign='top' class='fontSmall' width='%50'>" & chr(10))
				theCounter = 1
			end if
			rsDB.MoveNext
		wend
	
		rsDB.Close
		set rsDB = nothing
		Response.Write("</td></tr></table></center></div></td></tr>" & chr(10))
	end if
%>
	</table>
	</td>
  </tr>
</table>
</center></div>

<p>&nbsp;</p>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>