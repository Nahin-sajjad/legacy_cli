<%
'	Ver 3.0 9/20/2006, 3.1 10/17/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com
	
	Response.Buffer = true
	
'	+++++	Define page vars
	frameName = "kb"
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Glossary"
	basePageTitle = "<a href='menu_kb.asp' class='linkHeading'>Knowledge Base:</a>&nbsp;"
	
'	Set termGlossary() array
%>
	<!--#include virtual='/ssi/data_kb.asp'-->
<%

'	sort the term array and put the highest term first
	for counter1 = 1 to termCountGlossary
		if termGlossary(counter1,1) = "" then
			high = 64
			else
				high = asc(termGlossary(counter1,1))
		end if
		doSwitch = false
			
		for counter2 = counter1+1 to termCountGlossary
'			Response.Write("<br>termGlossary(counter2,1)=" & termGlossary(counter2,1)) 
				
			if termGlossary(counter2,1) <> "" then
				if asc(termGlossary(counter2,1)) > high then
					high = asc(termGlossary(counter2,1))
					highplace = counter2
					doSwitch = true ' only switch term if higher value found
				end if
			end if
		next
			
		if doSwitch then
			tempID =  termGlossary(counter1,0)
			tempname =   termGlossary(counter1,1)
			tempDef =	termGlossary(counter1,2)
				
			termGlossary(counter1,0) = termGlossary(highplace,0)
			termGlossary(counter1,1) = termGlossary(highplace,1)
			termGlossary(counter1,2) = termGlossary(highplace,2)
				
			termGlossary(highplace,0) = tempID
			termGlossary(highplace,1) = tempname
			termGlossary(highplace,2) = tempDef
				
			doSwitch = false
		end if
	next
		
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">
	
</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle1a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
	<td width="<%=tableWidth-40%>"><img src="../images/spacer.gif" width="<%=tableWidth-40%>" height="1"></td>
    <td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageIconHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colspan%>'><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
<%

'	see if a term is requested
	lookupTerm = Request.QueryString("term")
	if lookupTerm <> "" then
		for c = 1 to termCountGlossary
			if lookupTerm = cStr(termGlossary(c,0)) then
				Response.Write("<tr><td align='right' valign='top'><img src='../images/system/icon_check.gif' width='18' height='18'>&nbsp;</td>" & chr(10))
				Response.Write("<td colspan='" & colSpan-1 & "'><a name='lookupTerm' class='linkMed'>" & termGlossary(c,1) & "</a><br>" & termGlossary(c,2) )
				Response.Write("<br>&nbsp;</td></tr>" & chr(10))
			end if
		next
	end if
	
'	list all terms
	Response.Write("<tr><td colspan='" & colSpan & "' class='fontLarge'>Terms:<br><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
	Response.Write("<tr><td class='fontSmall' colspan='" & colSpan & "' valign='top'>")
	for c = termCountGlossary to 1 step -1
		if termGlossary(c,0) <> "" then
			Response.Write("<a href='#" & termGlossary(c,0) & "' class='linkSmall'>" & termGlossary(c,1) & "</a>")
			if c > 1 then Response.Write(" | ")
		end if
	next
	Response.Write("<br>&nbsp;</td></tr>" & chr(10))
			
'	list term and definitions
	Response.Write("<tr><td colspan='" & colSpan & "' class='fontLarge'>Definitions:<br><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
	for c = termCountGlossary to 1 step -1
		if termGlossary(c,0) <> "" then 
			Response.Write("<tr><td align='right' valign='top'><img src='../images/nav_dot_td.gif' width='10' height='18'>&nbsp;</td>" & chr(10))
			Response.Write("<td colspan='" & colSpan-1 & "'>")
			Response.Write("<a name='" & termGlossary(c,0) & "' class='linkMed'>" & termGlossary(c,1) & "</a><br>" & termGlossary(c,2) )
			Response.Write("<br>&nbsp;</td></tr>" & chr(10))
		end if
	next
%>
  
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>

