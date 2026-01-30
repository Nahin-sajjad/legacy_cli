<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	+++++++++++++++++++++++++++++++++++++
'	+++++	Stats tracker component	+++++
'	+++++	ver 4.0 : 3/6/2006 : Visitor & two other records tracking + past year display
'	+++++	ver 4.1 : 3/12/2007 : Yearly totals displayed in addition to lifetime totals

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "web site statistic"
	pageMultiple = "web site statistics"
	frameName = "stats"
	tableWidth = 600
	colSpan = 4
	
	pageTitle = "Visitor and Request Statistics"
	basePageTitle = "<a href='reports.asp' class='linkHeading'>Reports:</a>&nbsp;"
	
	htmlBorderWidth = 2 ' border for main stats table
	htmlBorderColor = "#0000cc"  ' border color for main stats table

	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	extraFactor = 50 ' multiply data by this when drawing graph
		
	' Use schema-qualified table name: stats.stats
	SQL = "SELECT s.* FROM stats.stats AS s WHERE s.ID = 1"
	rsDB.Open SQL,statsConn,0,1
	if not rsDB.BOF and not rsDB.EOF then
		startDate = rsDB("startDate")
		totalVisits = rsDB("totalVisits")
		totalRecord1 = rsDB("totalRecord1")
		totalRecord2 = rsDB("totalRecord2")
		if not isNumeric(totalVisits) then totalVisits = 0
		if not isNumeric(totalRecord1) then totalRecord1 = 0
		if not isNumeric(totalRecord2) then totalRecord2 = 0
	end if
	rsDB.Close
	
	theYear = year(date())
	if Request.QueryString("task") = "year" then
		theYear = Request.form("theYear")
		if isNull(theYear) or theYear = "" then theYear = year(date())
		theYear = cInt(theYear)
	end if
		
	date1 = cDate("1/1/" & theYear)
	date2 = cDate("1/1/" & theYear+1) - 1
	
	dim stats(12,6)' 0=month, 1=visits, 2=record1, 3=record2, 4=visitsY, 5=reqY, 6=repY
	for c = 1 to 12
		stats(c,0) = c
		stats(c,1) = 0
		stats(c,2) = 0
		stats(c,3) = 0
		stats(c,4) = 0
		stats(c,5) = 0
		stats(c,6) = 0
	next
	
	' Use schema-qualified table name: stats.monthlyData
	SQL = "SELECT m.* FROM stats.monthlyData AS m " & _
	      "WHERE m.statDate BETWEEN '" & formatDate(date1) & "' AND '" & formatDate(date2) & "' " & _
	      "ORDER BY m.statDate"
'	Response.Write("<br>SQL=" & SQL )

	rsDB.Open SQL,statsConn,1,3
	if not rsDB.BOF and not rsDB.EOF then
		statCount = month(rsDB("statDate"))-1
		startYear = year(rsDB("statDate"))
		do while not rsDB.EOF
			statCount = statCount + 1

			stats(statCount,0) = month(rsDB("statDate"))' set month
			
			visits = rsDB("visits")
			if isNull(visits) or visits = "" then visits = 0
			if visits > highVisits then highVisits = visits
			stats(statCount,1) = visits ' set visits
			
			record1 = rsDB("record1")
			if isNull(record1) or record1 = "" then record1 = 0
			if record1 > highRecord1 then highRecord1 = record1
			stats(statCount,2) = record1 ' set record1
			
			record2 = rsDB("record2")
			if isNull(record2) or record2 = "" then record2 = 0
			if record2 > highRecord2 then highRecord2 = record2
			stats(statCount,3) = record2 ' set record2
			
			rsDB.moveNext
			if statCount > 12 then exit do
		loop
	end if
	rsDB.Close
	Set rsDB = Nothing

'	++++++++  Create pixel height of bars
	if statCount > 0 then
		maxY = 100' Maximum height of graph bar
		if highRecord1 > highVisits then highVisits = highRecord1
		if highRecord2 > highVisits then highVisits = highRecord2

		adjuster1 = maxY / highVisits
'		adjuster2 = maxY / highRecord1
	
		for c = 1 to statCount
			stats(c,4) = stats(c,1) * adjuster1 ' convert to pixels - set visitsY
			if stats(c,4) > 0 AND stats(c,4) < 1 then stats(c,4) = 1 else stats(c,4) = int(stats(c,4))
'			stats(c,5) = stats(c,2) * adjuster1 ' convert to pixels - set reqY
			stats(c,5) = ((stats(c,2) * adjuster1) * extraFactor)' convert to pixels - set reqY
			if stats(c,5) > 0 AND stats(c,5) < 1 then stats(c,5) = 1 else stats(c,5) = int(stats(c,5))
'			stats(c,6) = stats(c,3) * adjuster1 ' convert to pixels - set reqY
			stats(c,6) = ((stats(c,3) * adjuster1) * extraFactor)' convert to pixels - set reqY
			if stats(c,6) > 0 AND stats(c,6) < 1 then stats(c,6) = 1 else stats(c,6) = int(stats(c,6))
		next
	end if
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 80px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr class='heading1'>
    <td width='10'><img src='../images/spacer.gif' width='10' height='1'></td><!--  -->
    <td width='<%=tableWidth-20-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20-20%>' height='1'></td><!--  -->
    <td width='20'><img src='../images/spacer.gif' width='20' height='1'></td><!--  -->
    <td width='10'><img src='../images/spacer.gif' width='10' height='1'></td><!--  -->
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-2%>' height='26'><font class='fontHeading'><%=basePageTitle%><%=pageTitle%></font></td>
    <td class='tableStyle2aDiv' colspan='2' align='right'><%=pageIconHtml%></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'>&nbsp;<%=formatDateTime(date(),1)%><br>&nbsp;</td>
  </tr>
  <tr>
	<td>&nbsp;</td>
    <td colspan='<%=colSpan-2%>'>
	  <div align="center"><center>
	  <table style='border: <%=htmlBorderColor%>; border-style: solid; border-top-width: <%=htmlBorderWidth%>px; border-right-width: <%=htmlBorderWidth%>px; border-bottom-width: <%=htmlBorderWidth%>px; border-left-width: <%=htmlBorderWidth%>px;' cellpadding="0" cellspacing="0" width="100%">
	  <tr>
		<td align="center" bgColor='#ffffff'><%=startYear%><br>
		  <table class='fontSmall' width='100%' border="0" cellpadding="0" cellspacing="0">
			<tr>
			  <td rowspan="3"><img src='../images/spacer.gif' width="6" height="1"></td>
			  <td rowspan="3" valign="bottom"><img src="images/stats_bar.gif" width="4" height="101"></td>
			  <%
				for c = 1 to 12 ' statCount
					Response.Write("		<td><img src='../images/spacer.gif' width='" & (tableWidth-40)/12 & "' height='1'></td>" & chr(10))
				next

				Response.Write("<td rowspan='3'><img src='../images/spacer.gif' width='10' height='101'></td></tr>" & chr(10))
				
				Response.Write("<tr>" & chr(10))
				for c = 1 to 12 ' statCount
					Response.Write("		<td valign='bottom'><img src='../images/spacer.gif' width='2' height='1'>")
					if c <= statCount then
						if stats(c,4) > 0 then Response.Write("<img src='images/stats_spacer_1.gif' width='10' height='" & stats(c,4) & "'>") else Response.Write("<img src='../images/spacer.gif' width='10' height='1'>")
						if stats(c,5) > 0 then Response.Write("<img src='images/stats_spacer_2.gif' width='10' height='" & stats(c,5) & "'>") else Response.Write("<img src='../images/spacer.gif' width='10' height='1'>")
						if stats(c,6) > 0 then Response.Write("<img src='images/stats_spacer_3.gif' width='10' height='" & stats(c,6) & "'>") else Response.Write("<img src='../images/spacer.gif' width='10' height='1'>")
					end if
					Response.Write("</td>" & chr(10))
				next

				Response.Write("	</tr>" & chr(10))
				Response.Write("    <tr><td colspan='12'><img src='images/stats_spacer_black.gif' width='" & (tableWidth-40) & "' height='1'></td>" & chr(10))
				Response.Write("	</tr>" & chr(10))
				
				Response.Write("    <tr><td></td><td></td>" & chr(10))

				for c = 1 to 12 ' statCount
					if c <= statCount then
						yearlyVisits = yearlyVisits + stats(c,1)
						yearlyField1 = yearlyField1 + stats(c,2)
						yearlyField2 = yearlyField2 + stats(c,3)
						
						Response.Write("  <td align='center' valign='top'>" & monthName(stats(c,0),3) & "<br><font color='#0000cc'>" & formatNumber(stats(c,1),0) & "</font><br><font color='#cc0000'>" & stats(c,2) & "</font> | <font color='#009900'>" & stats(c,3) & "</font>")

'						Display ratio
'						if stats(c,2) > 0 then ' field #1 totalMonthlyOrders
'							Response.Write("<br>" & formatNumber(stats(c,1) / stats(c,2),0) & ":1" & chr(10))
'						end if
						
						if stats(c,3) > 0 then ' field #2 Inventory submissions
							Response.Write("<br>" & formatNumber(stats(c,1) / stats(c,3),0) & ":1" & chr(10))
						end if						
						
						Response.Write("  </td>" & chr(10))
						else
							Response.Write("  <td align='center' valign='top'>" & monthName(c,3) & "</td>" & chr(10))
					end if
				next
			  %>
			  <td></td>
			</tr>
		  </table>
		</td>
	  </tr>
	  </table>
	  </div></center>
	</td>
	<td>&nbsp;</td>
  </tr>
  
  <form method='post' action='stats.asp?task=year' name='editForm'>
  
  <tr>
    <td colspan='<%=colSpan%>' align='center'>
    <table class='fontMed' width='100%' border="0" cellpadding="0" cellspacing="0">
	  <tr>
		<td valign='top'>&nbsp;<br><img src='images/stats_legend.gif' style='border: 1px solid #000000; margin-right:10px;' width='90' height='100'></td>
		<td valign='top'>&nbsp;<br>Unique visitors (sessions) in <%=theYear%>:&nbsp;<%=formatNumber(yearlyVisits,0,-1,0,-1)%><br>
		<%=Application("companyName")%> orders in <%=theYear%>:&nbsp;<%=formatNumber(yearlyField1,0,-1,0,-1)%><br>
		ASI/OASI/ASSET/360 inventory submissions in <%=theYear%>:&nbsp;<%=formatNumber(yearlyField2,0,-1,0,-1)%>		
		<br>&nbsp;<br>Lifetime unique visitors (sessions) since <%=startDate%>:&nbsp;<%=formatNumber(totalVisits,0,-1,0,-1)%><br>
		Lifetime <%=Application("companyName")%> orders since 3/1/2007:&nbsp;<%=formatNumber(totalRecord1,0,-1,0,-1)%><br>
		Lifetime ASI/OASI/ASSET/360 inventory submissions since 3/12/2007:&nbsp;<%=formatNumber(totalRecord2,0,-1,0,-1)%>
		&nbsp;<br><select name='theYear' class='editFormSelectFieldFormat' onChange='this.form.submit();'>
				<!--	<option value='All'>All years</option>-->
	<%
					for y = year(startDate) to year(date())
						Response.Write("	<option value='" & y & "'")
						if y = theYear then Response.Write(" selected")
						Response.Write(">" & y & "</option>" & chr(10))
					next
	%>
				</select>
		</td>
	  </tr>
	</table>
	</td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>' align='left'>&nbsp;<br><small>*&nbsp;&nbsp;Orders entered into the ASI online invoicing system and<br>&nbsp;&nbsp;&nbsp;Inventories submitted by participants or entered by administrators are counted.<br>&nbsp;&nbsp;&nbsp;Cancelled orders and deleted inventories do not effect these statistics.</small></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>' align='left'>&nbsp;<br><small>**&nbsp;If a number in black appears on the bottom line for a month in the chart,<br>&nbsp;&nbsp;&nbsp;this displays the website visitor to inventory submission ratio.</small></td>
  </tr>
</table>

</form>

<!--#include virtual="/ssi/footer_admin.asp"-->

</body>
</html>
