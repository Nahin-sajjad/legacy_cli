<%
'	Ver 3.0 9/20/2006, 3.1 10/17/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true

'	+++++	Define page vars
	frameName = "kb"
	tableWidth = 600
	colSpan = 2
	
	pageTitle = "Frequently Asked Questions"
	basePageTitle = "<a href='menu_kb.asp' class='linkHeading'>Knowledge Base:</a>&nbsp;"

'	Set termFaq() array
%>
	<!--#include virtual='/ssi/data_kb.asp'-->
<%

'	sort the term array and put the highest term first
	for counter1 = 1 to termCountFaq
		if termFaq(counter1,1) = "" then
			high = 64
			else
				high = asc(termFaq(counter1,1))
		end if
		doSwitch = false
			
		for counter2 = counter1+1 to termCountFaq
'				Response.Write("<br>termFaq(counter2,1)=" & termFaq(counter2,1)) 
				
			if termFaq(counter2,1) <> "" then
				if asc(termFaq(counter2,1)) > high then
					high = asc(termFaq(counter2,1))
					highplace = counter2
					doSwitch = true ' only switch term if higher value found
				end if
			end if
		next
			
		if doSwitch then
			tempID =  termFaq(counter1,0)
			tempname =   termFaq(counter1,1)
			tempDef =	termFaq(counter1,2)
				
			termFaq(counter1,0) = termFaq(highplace,0)
			termFaq(counter1,1) = termFaq(highplace,1)
			termFaq(counter1,2) = termFaq(highplace,2)
				
			termFaq(highplace,0) = tempID
			termFaq(highplace,1) = tempname
			termFaq(highplace,2) = tempDef
				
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
    <td width="<%=tableWidth-20%>"><img src="../images/spacer.gif" width="<%=tableWidth-20%>" height="1"></td>
    <td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageIconHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colspan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
<%
'	See if an FAQ is requested
	lookupTopic = Request.QueryString("topic")
	if lookupTopic <> "" then
		for c = 1 to termCountFaq
			if lookupTopic = cStr(termFaq(c,0)) then
				Response.Write("<tr><td colspan='" & colspan & "' class='fontLarge'>" & termFaq(c,1) & "<br><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
				Response.Write("<tr><td colspan='" & colspan & "'>" & termFaq(c,2) & "</td></tr>" & chr(10))
				
				Response.Write("<tr><td colspan='" & colspan & "'><img src='../images/spacer.gif' width='10' height='10'></td></tr>" & chr(10))
			end if
		next
	end if
%>
  <tr>
	<td colspan='<%=colspan%>' valign="bottom"><font class="fontLarge"><a name="contents">Table of Contents</a></font><br><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>
  <tr>
    <td colspan='<%=colspan%>'>
      <ul>
<%
		for c = termCountFaq to 1 step -1 ' display list of FAQ's
			if termFaq(c,0) <> "" then 
				Response.Write("<li><a href='faq.asp?topic=" & termFaq(c,0) & "' class='linkMed'>" & termFaq(c,1) & "</a></li>" & chr(10))
			end if
		next
%>
	  </ul>
	</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
