<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<%
'	+++++	Define page vars
	frameName = "tools_transfer"
	tableWidth = 600
	colSpan = 2

	pageTitle = "Data Transfer Tools"
	basePageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"
		
	set rsDB = Server.CreateObject("ADODB.Recordset")

	msgText = ""
	task = Request.QueryString("task")
	
	function transferDB(subServerTransferPath,subDbName,subFileNameExtra)
		transferDB = false ' default		
		subServerDbPath = server.MapPath("\_private\" & subDbName & ".mdb")
'		Response.Write("<br>subServerDbPath=" & subServerDbPath)
		subTransferDbPath = subServerTransferPath & "\" & subDbName & subFileNameExtra & ".mdb"
'		Response.Write("<br>subTransferDbPath=" & subTransferDbPath)
		if fs.FileExists(subServerDbPath) then
			fs.CopyFile subServerDbPath, subTransferDbPath
			if fs.FileExists(subTransferDbPath) then transferDB = true
		end if
	end function
	
	dbCount = 8
	dim dbNames()
	reDim dbNames(dbCount,1)
	dbNames(1,0) = "asset"
	dbNames(2,0) = "composites"
	dbNames(3,0) = "instruments"
	dbNames(4,0) = "log"
	dbNames(5,0) = "admin"
	dbNames(6,0) = "codes"
	dbNames(7,0) = "stats"
	dbNames(8,0) = "records"
	for c = 1 to dbCount
		dbNames(c,1) = false
	next
	
	pageIconHtml = "<img src='../images/system/icon_system_tools.gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<script language="JavaScript">
<!--
	function sendTransfer() {
		document.transfer.task.value = 'transfer';
		document.transfer.submit();
		} // sendTransfer
		
	function sendComplete() {
		document.transfer.task.value = 'complete';
		document.transfer.submit();
		} // sendComplete
//-->
</script>

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>
  
<form method="post" action="<%=frameName%>.asp" name="transfer" id="transfer">
<input type="hidden" name="task" value="">

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr class="heading1">
	<td><img src='../images/spacer.gif' width="<%=tableWidth-250%>" height="1"></td>
	<td><img src='../images/spacer.gif' width="250" height="1"></td>
  </tr>
  <tr class="heading1">
    <td align="left" height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class="heading2">
	<td><img src='../images/spacer.gif' width="<%=tableWidth-250%>" height="1"></td>
	<td><img src='../images/spacer.gif' width="250" height="1"></td>
  </tr>
<%
	if task = "enter" then ' first time to page
%>  
		<tr>
			<td colspan="<%=colSpan%>">&nbsp;<br><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:sendTransfer();" class="linkMed">Transfer the data logs</a><br>&nbsp;</td>
		</tr>
	
<%
		else
			task = Request.Form("task")
			select case task
				case "transfer" ' make a temporary copy of the databases
					extraFileName = "_" & month(date()) & "_" & day(date()) & "_" & right(year(date()),2)
					set fs = CreateObject("Scripting.FileSystemObject")
					
					serverTransferPath = server.MapPath("\results\graphs")
'					Response.Write("<br>serverTransferPath=" & serverTransferPath)
'					Look for folder structure on server
					if fs.FolderExists(serverTransferPath) then ' transfer db's into folder
						for c = 1 to dbCount
							if transferDB(serverTransferPath,dbNames(c,0),extraFileName) then
								dbNames(c,1) = true ' db transfered
								else
									dbNames(c,1) = false ' db could not transfer
							end if
						next
						
						else 
							msgText = "The folder needed for the transfer could not be found."
					end if
					set fs = nothing
%>
					<tr>
						<td colspan="<%=colSpan%>">&nbsp;<br><%
						if msgText = "" then
							Response.Write("<img src='../images/system/icon_check.gif'>&nbsp;" & dbCount & " databases have been transfered <font color='#009900'>successfully</font>.")
							Response.Write("<br>&nbsp;<br>Right click on each database name, select 'Save link as',<br>then choose a location to save a backup copy of each database.")
							else
								Response.Write("<img src='../images/system/icon_ex.gif'>&nbsp;" & msgText)				
						end if
						%><br>&nbsp;</td>
					</tr>
<%
					for c = 1 to dbCount
						Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;")
						if dbNames(c,1) then ' transferred - display link to download
							dbUrl = serverTransferPath & "\" & dbNames(c,0) & extraFileName & ".mdb"
							Response.Write("<a href='../results/graphs/" & dbNames(c,0) & extraFileName & ".mdb' class='linkMed'>" & dbNames(c,0) & "</a><br><font class='fontSmall'>" & dbUrl & "<br>&nbsp;</font>")
							
							else ' not transferred
								Response.Write(dbNames(c,0) & " not transferred properly.")
						end if
						
						Response.Write("</td></tr>" & chr(10))
					next
%>
					<tr>
						<td colspan="<%=colSpan%>"><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'><br>&nbsp;</td>
					</tr>
					<tr>
						<td colspan="<%=colSpan%>"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:sendComplete();" class="linkMed">&nbsp;Complete the transfer</a><br>&nbsp;</td>
					</tr>
<%				
'		+++++	Clean out results/graphs folder of temporary copies
				case "complete"
					set fs = CreateObject("Scripting.FileSystemObject")
					if fs.FolderExists(server.MapPath("\results\graphs")) then
						set folderObj = fs.GetFolder(server.MapPath("\results\graphs"))
						set folderContents = folderObj.files
						for each fileItem In folderContents
							fileName = fileItem.Name
							if fs.FileExists(server.MapPath("\results\graphs") & "\" & fileName) then fs.DeleteFile (server.MapPath("\results\graphs") & "\" & fileName)
						next
						set fs = nothing
					end if ' folder exists
%>
					<tr>
						<td colspan="<%=colSpan%>">&nbsp;<br><img src='../images/system/icon_check.gif' width="18" height="18">&nbsp;The process is <font color="#009900">complete</font>.<br>&nbsp;</td>
					</tr>
<%				
				case else
					Response.Redirect("login.asp?task=logout") ' log out user if url not a valid function
			end select
	end if
%>
  
  <tr>
	<td colspan="<%=colSpan%>"></td>
  </tr>
  
  </form>
  
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>