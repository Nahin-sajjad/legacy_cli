<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	+++++	Define page vars
	frameName = "inventory"
	tableWidth = 640
	colSpan = 2
	
	ID = Request.QueryString("ID")
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	
%>
	
<!--#include virtual='/ssi/dbconn.asp'-->
	
<html>
<head>
<title><%=application("baseTitle")%></title>

<script language="JavaScript">
<!--
	function results() {
		document.invForm.submit()
		}// results()
	
	function sendCodes(theID) {
		if (confirm("You are about to email the login codes to this user so they can view the inventory results. Do you wish to proceed?")) {
			parent.window.location.href = 'inventory_update.asp?task=sendCodes&ID=' + theID;
			}
		}// sendCodes()	

//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<%

	Set rsDB = Server.CreateObject("ADODB.Recordset")
	SQL = "SELECT contact.groupCode, contact.lastName FROM contact WHERE (contact.ID = " & ID & ")"
	rsDB.Open SQL, instConn
	if rsDB.BOF and rsDB.EOF then' no record
		Response.Write("<p align='center'>&nbsp;<br>&nbsp;<br>There has been an error</p>")
		Response.Write("</body></html>")
		Response.End
	end if
'	record found
	groupCode = rsDB("groupCode")
	lastName = rsDB("lastName")
	if not isNull(lastName) then lastName = replace(lastName," ","_")
	if isNull(lastName) then lastName = ""
	rsDB.Close
%>

<form method="post" action="../instruments/results.asp?view=true&ID=<%=ID%>&lastName=<%=server.URLEncode(lastName)%>" id="invForm" name="invForm" target="_parent">

<div align="center"><center>
<table width="<%=tableWidth%>" cellspacing="0" cellpadding="0" border="0">
  <tr>
	<td colspan="<%=colSpan%>"><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'></td>
  </tr>
  <tr>
	<td width="280" valign="top">
	  <div align="center"><center>
	  <table width="280" cellspacing="0" cellpadding="0" border="0">
		<tr>
		  <td class="fontLarge">Inventory Options:</td>
	    </tr>
		<tr>
  		  <td><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:results();" class="linkMed">Generate the narrative text and graph</a></td>
  		</tr>
  		<tr>
  		  <td><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="groups_display.asp?groupCode=<%=groupCode%>" target="_parent" class="linkMed">View group <%=groupCode%> records</a></td>
  		</tr>
  		<tr>
  		  <td><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:sendCodes('<%=ID%>');" class="linkMed">Email user his/her results viewing info.</a></td>
  		</tr>
	  </table>
	  </center></div>
	</td>
	<td width="<%=tableWidth-280%>" valign="top">
	  <div align="center"><center>
	  <table width="360" cellspacing="0" cellpadding="0" border="0">
		<tr>
		  <td width="10"><img src='../images/spacer.gif' width="10" height="1"></td>
		  <td width="165"><img src='../images/spacer.gif' width="165" height="1"></td>
		  <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
		  <td width="165"><img src='../images/spacer.gif' width="165" height="1"></td>
		</tr>
  <%
	
 ' 	SQL = "SELECT contact.ID, contact.lblVersion FROM contact WHERE ((contact.groupCode=" & groupCode & ") AND (contact.lblVersion='13G' Or contact.lblVersion='13F' Or contact.lblVersion='13M' OR contact.lblVersion='13GO' Or contact.lblVersion='13FO' Or contact.lblVersion='13MO'))"
'	rsDB.Open SQL, instConn
	SQL = "SELECT composites.compositeID, composites.lblVersion FROM composites WHERE ((composites.groupCode=" & groupCode & ") AND (composites.lblVersion='13G' Or composites.lblVersion='13F' Or composites.lblVersion='13M' OR composites.lblVersion='13GO' Or composites.lblVersion='13FO' Or composites.lblVersion='13MO'))"
	rsDB.Open SQL, comConn
	if rsDB.BOF and rsDB.EOF then' no record
		rsDB.Close
		else' display compare to composite links
			rsDB.Close
			Response.Write("<tr><td colspan='4' align='center' class='fontLarge'>Overlay this record with the:</td></tr>")
			Response.Write("<tr><td></td><td valign='top'>")
			call comLink("13G")
			Response.Write("</td><td></td><td valign='top'>")
			call comLink("13GO")
			Response.Write("</td></tr><tr><td></td><td valign='top'>")
			call comLink("13M")
			Response.Write("</td><td></td><td valign='top'>")
			call comLink("13MO")
			Response.Write("</td></tr><tr><td></td><td valign='top'>")
			call comLink("13F")
			Response.Write("</td><td></td><td valign='top'>")
			call comLink("13FO")
			Response.Write("</td></tr><tr><td colspan='4'>&nbsp;</td></tr>")
	end if
	
	sub comLink(subLblVersion)
	 ' 	SQL = "SELECT contact.ID FROM contact WHERE (contact.groupCode=" & groupCode & ") AND (contact.lblVersion='" & subLblVersion & "')"
	  '	rsDB.Open SQL, instConn
		SQL = "SELECT composites.compositeID FROM composites WHERE (composites.groupCode=" & groupCode & ") AND (composites.lblVersion='" & subLblVersion & "')"
	  	rsDB.Open SQL, comConn
		if not rsDB.BOF and not rsDB.EOF then' no record
			select case subLblVersion
				case "13G"
					comText="ASI Group composite"
				case "13GO"
					comText="OASI Group composite"
				case "13M"
					comText="ASI Male composite"
				case "13MO"
					comText="OASI Male composite"
				case "13F"
					comText="ASI Female composite"
				case "13FO"
					comText="OASI Female composite"
			end select
			if comText <> "" then Response.Write("<img src='../images/nav_dot.gif'>&nbsp;<a href='../" & application("graphFolder") & "/graph_setup_overlay.asp?ID=" & ID & "&comID=" & rsDB("compositeID") & "C&lblVersion=" & subLblVersion & "' target='_parent' class='linkMed'>" & comText & "</a>" & chr(10))
		end if
		rsDB.Close	 
	end sub

	Set rsDB = Nothing

%>
	  </table>
	  </center></div>
	</td>
  </tr>
</table>
</center></div>

</form>
	  
</body>
</html>