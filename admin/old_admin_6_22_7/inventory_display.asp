<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<%
	
	ID = Request.QueryString("ID")
'	Response.Write("<br>id=" & ID)
	if lcase(right(ID,1)) = "c" then Response.Redirect("composites_db_edit.asp?compositeID=" & ID)
	if lcase(right(ID,1)) = "a" then Response.Redirect("asset_edit.asp?ID=" & ID)
'	Response.Write("<br>1id=" & right(ID,1))
	if ID = "" or not isNumeric(ID) then Response.Redirect("inventory.asp?msgCode=1&search=hold")
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")
	SQL = "SELECT contact.lblVersion, contact.groupCode FROM contact WHERE contact.ID = " & ID
	rsDB.Open SQL, instConn,0,1
	if not rsDB.BOF and not rsDB.EOF then
		lblVersion = rsDB("lblVersion")
		groupCode = rsDB("groupCode")
	end if
	rsDB.Close
	Set rsDB = Nothing

	if lblVersion = "13R" or lblVersion = "13O" then
		pageTitle = "Inventories"
		else
			Response.Redirect("../" & application("graphFolder") & "/graph_setup.asp?lbl=" & lblVersion & "&ng=" & groupCode )
	end if

	if ID > 0 then
		session("menuIdNum") = ID
		onLoadMenu = "parent.nav.document.menuIdNum.searchText.value='" & ID & "';"
	end if
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<frameset framespacing="0" border="false" rows="*,110" frameborder="0" onLoad="<%=onLoadMenu%>">
  <frame name="content" src="inventory_edit.asp?ID=<%=ID%>" scrolling="auto" marginwidth="0" marginheight="0" noresize>
  <frame name="footer" src="inventory_nav.asp?ID=<%=ID%>" scrolling="no" target="content" marginwidth="0" marginheight="0" noresize>
</frameset>
</html>
