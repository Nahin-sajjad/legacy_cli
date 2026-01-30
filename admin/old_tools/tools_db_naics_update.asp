<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

	<!--#include file="ssi/dbconn.asp"-->
	
<%
'	page vars
	tableWidth = 600
	colSpan = 1

	task = Request.QueryString("task")
	
	codeNumber = makeSix(Request.Form("codeNumber"))
	if not isNumeric(codeNumber) then codeNumber = ""
	
	newCodeNumber = makeSix(Request.Form("newCodeNumber"))
	if not isNumeric(newCodeNumber) then newCodeNumber = ""
	if len(newCodeNumber) <> 6 then newCodeNumber = ""
	
	Server.ScriptTimeOut = 7200
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")	
	Set rsDB2 = Server.CreateObject("ADODB.Recordset")

	badCode = false
	noCode = false
	toUpdate = 0
	deletedCode = false
	
	if task="delete" then
		rsDB.Open "DELETE FROM naics WHERE naicsCode=" & codeNumber &";", codesConn,1,3
		codeNumber = ""
		newCodeNumber = ""
		deletedCode = true
	end if
	
	if task="update" then
		if newCodeNumber = "" then
			badCode = true
			else
				SQL = "SELECT naics.ID, naics.naicsCode, naics.title FROM naics WHERE naicsCode=" & newCodeNumber
'				Response.Write("SQL=" & SQL )
				rsDB.Open SQL, codesConn, 0,1' check for existing code
				if rsDB.BOF and rsDB.EOF then ' code does not exist - do not re-assign records
					noCode = true
					rsDB.Close
					else ' re-assign records
						rsDB.Close
						rsDB.Open "SELECT COUNT(*) AS toUpdate FROM demog WHERE naicsCode=" & codeNumber & ";", instConn,1,1
						toUpdate = rsDB("toUpdate")
						rsDB.Close
						
						SQL = "UPDATE demog SET naicsCode=" & newCodeNumber & " WHERE naicsCode=" & codeNumber & ";"
						rsDB.Open SQL, instConn,1,3

						rsDB.Open "DELETE FROM naics WHERE naicsCode=" & codeNumber &";", codesConn,1,3
						
						codeNumber = ""
						newCodeNumber = ""
				end if
		end if ' newCodeNumber = ""
	end if ' task="update"
	
%>

<html>

<head>
<title>ASI: NAICS code update utility</title>

<link rel="stylesheet" href="../../styles.css" type="text/css">

</head>

<body background="../images/background.gif" onLoad="document.forms[0].codeNumber.focus();document.forms[0].codeNumber.select();">

<!--#include file = "ssi/banner.asp"-->

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
    <td width="<%=tableWidth%>"><img src="../images/spacer.gif" width="<%=tableWidth%>" height="1"></td>
  </tr>
  <tr>
	<td class="fontMed" colspan="<%=colSpan%>" align="left" valign="bottom"><font class="fontHeading">Tools: NAICS code update utility:</font><br><img src="../images/div_grey.gif" width="<%=tableWidth%>" height="1"><br>&nbsp;</td>
  </tr>

<%
	if badCode then Response.Write("<tr><td class='fontMed'><font color='#990000'>&nbsp;<br>The new code you entered (" & makeSix(Request.Form("newCodeNumber")) & ") is not a valid six digit code.<br>&nbsp;<br></td></tr>")
	if noCode then Response.Write("<tr><td class='fontMed'><font color='#990000'>&nbsp;<br>The new code you entered (" & makeSix(Request.Form("newCodeNumber")) & ") does not exist and cannot be assigned.<br>&nbsp;<br></td></tr>")
	if toUpdate <> 0 then Response.Write("<tr><td class='fontMed'><font color='#009900'>&nbsp;<br>NAICS code " & makeSix(Request.Form("codeNumber")) & " has been deleted and " & toUpdate & " records have been updated to use the new code " & makeSix(Request.Form("newCodeNumber")) & ".<br>&nbsp;<br></td></tr>")
	if deletedCode then Response.Write("<tr><td class='fontMed'><font color='#009900'>&nbsp;<br>NAICS code " & makeSix(Request.Form("codeNumber")) & " has been deleted.<br>&nbsp;<br></td></tr>")

%>
  
  <form method="post" name="codeForm" action="tools_db_naics_update.asp">
  <tr>
	<td class="fontMed">Enter an NAICS code number to work on: <input type="text" size="6" maxlength="6" name="codeNumber" value="<%=codeNumber%>"><br><font class="fontSmall">(Enter a six digit code. Ex: 11 = 110000, 1113 = 111300)</td>
  </tr>
  </form>

<%
	codeUsedCount = 0
	if codeNumber <> "" then '	get code info
		SQL = "SELECT naics.ID, naics.naicsCode, naics.title FROM naics WHERE naicsCode=" & codeNumber
		rsDB.Open SQL, codesConn, 1,3
		if rsDB.BOF and rsDB.EOF then ' no code found
			rsDB.Close
			Response.Write("<tr><td class='fontMed'><img src='images/div_grey.gif' width='" & tableWidth & "' height='1'><br>&nbsp;<br>There is no record of NAICS code #" & codeNumber & ".<br>&nbsp;<br></td></tr>")
				
			else ' code found
				codeID = rsDB("ID")
				title = rsDB("title")
				rsDB.Close
				
				Response.Write("<tr><td class='fontMed'><img src='images/div_grey.gif' width='" & tableWidth & "' height='1'><br>NAICS code #" & codeNumber & ": " & title & "<br>&nbsp;<br></td></tr>")
				
				SQL = "SELECT contact.ID, contact.lblVersion, contact.groupCode, contact.firstName, contact.lastName FROM (contact LEFT JOIN demog ON contact.ID = demog.ID) WHERE naicsCode=" & codeNumber & ";"'  AND (lblVersion='13R' OR lblVersion='13O')
				rsDB.Open SQL, instConn, 1,3
				if rsDB.BOF and rsDB.EOF then ' no records using code
					Response.Write("<tr><td class='fontMed'>There are no inventories using this NAICS code.<br>&nbsp;<br></td></tr>")
					Response.Write("<tr><td class='fontMed'>")
					Response.Write("<form method='post' name='setCodeForm' action='tools_db_naics_update.asp?task=delete'>")
					Response.Write("Delete NAICS code #" & codeNumber & "&nbsp;&nbsp;")
					Response.Write("<input type='submit' value='Delete code' id='submit2' name='submit2'>")
					Response.Write("<input type='hidden' name='codeNumber' value='" & codeNumber & "'>")
					Response.Write("</form><br></td></tr>")
					else
						Response.Write("<tr><td class='fontMed'>")
						Response.Write("<form method='post' name='setCodeForm' action='tools_db_naics_update.asp?task=update'>")
						Response.Write("Change records with code #" & codeNumber & " to <input type='text' size='6' maxlength='6' name='newCodeNumber'>&nbsp;&nbsp;")
						Response.Write("<input type='submit' value='Set new code' id='submit3' name='submit3'><br>(This will also delete NAICS code #" & codeNumber & ")")
						Response.Write("<input type='hidden' name='codeNumber' value='" & codeNumber & "'>")
						Response.Write("</form><br></td></tr>")
						Response.Write("<tr><td class='fontMed'>This code is used on the following records:<br>&nbsp;<br></td></tr></table></center></div>")
						Response.Write("<tr><td class='fontMed'><div align='center'><center><table border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>")
						Response.Write("<tr><td class='fontMed' align='center' valign='bottom'></td>")
						Response.Write("<td class='fontMed' align='center' valign='bottom'><u>ASI ID#</u></td>")
						Response.Write("<td class='fontMed' align='center' valign='bottom'>LBL<br><u>version</u></td>")
						Response.Write("<td class='fontMed' align='center' valign='bottom'>Group<br><u>code</u></td>")
						Response.Write("<td class='fontMed' align='left' valign='bottom'><u>Name</u></td></tr>")
						while not rsDB.EOF
							codeUsedCount = codeUsedCount + 1
							contactID = rsDB("ID")
							lblVersion = rsDB("lblVersion")
							groupCode = rsDB("groupCode")
							firstName = rsDB("firstName")
							lastName = rsDB("lastName")
							Response.Write("<tr><td class='fontMed'>" & codeUsedCount & ") </td>")
							Response.Write("<td class='fontMed'>" & contactID & "</td>")
							Response.Write("<td class='fontMed'>" & lblVersion & "</td>")
							Response.Write("<td class='fontMed'>" & groupCode & "</td>")
							Response.Write("<td class='fontMed'>" & firstName & " " & lastName & "</td></tr>")
							rsDB.moveNext
						wend
						Response.Write("</table></center></div><div align='center'><center><table border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>")
				end if
				rsDB.Close
		end if	
	end if ' codeNumber <> ""
	
	function makeSix(value)
		if isNull(value) then value="      "
		value = right(cstr(value),6)	
		addZero = 6 - len(value)
		for c = 1 to addZero
			value = value & "0"
		next
		makeSix = int(value)
	end function
	

%>
	<tr>
	  <td class="fontMed"><img src="../images/div_grey.gif" width="<%=tableWidth%>" height="1"><br></td>
	</tr>

</table>
</center></div>

<!--#include file="ssi/footer.asp"-->

</body>
</html>