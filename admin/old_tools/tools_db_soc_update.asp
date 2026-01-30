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
	
	codeNumber = Request.Form("codeNumber")
	if not isNumeric(codeNumber) then codeNumber = ""
	
	newCodeNumber = Request.Form("newCodeNumber")
	if not isNumeric(newCodeNumber) then newCodeNumber = ""
	if len(newCodeNumber) <> 4 then newCodeNumber = ""
	
	Server.ScriptTimeOut = 7200
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")	
	Set rsDB2 = Server.CreateObject("ADODB.Recordset")	

	badCode = false
	noCode = false
	toUpdate = 0
	deletedCode = false
	
	if task="delete" then
		rsDB.Open "DELETE FROM soc WHERE socCode=" & codeNumber &";", codesConn,1,3
		rsDB.Open "DELETE FROM socExtra WHERE socCode=" & codeNumber &";", codesConn,1,3
		rsDB.Open "DELETE FROM socSeeAlso WHERE socCode=" & codeNumber &";", codesConn,1,3
		codeNumber = ""
		newCodeNumber = ""
		deletedCode = true
	end if
	
	if task="update" then
		if newCodeNumber = "" then
			badCode = true
			else
				SQL = "SELECT soc.ID, soc.socCode, soc.occupation FROM soc WHERE socCode=" & newCodeNumber
'				Response.Write("SQL=" & SQL )
				rsDB.Open SQL, codesConn, 0,1' check for existing code
				if rsDB.BOF and rsDB.EOF then ' code does not exist - do not re-assign records
					noCode = true
					rsDB.Close
					else ' re-assign records
						rsDB.Close
						rsDB.Open "SELECT COUNT(*) AS toUpdate FROM demog WHERE current_occupation=" & codeNumber & ";", instConn,1,1
						toUpdate = rsDB("toUpdate")
						rsDB.Close
						
						SQL = "UPDATE demog SET current_occupation=" & newCodeNumber & " WHERE current_occupation=" & codeNumber & ";"
						rsDB.Open SQL, instConn,1,3

						rsDB.Open "DELETE FROM soc WHERE socCode=" & codeNumber &";", codesConn,1,3
						rsDB.Open "DELETE FROM socExtra WHERE socCode=" & codeNumber &";", codesConn,1,3
						rsDB.Open "DELETE FROM socSeeAlso WHERE socCode=" & codeNumber &";", codesConn,1,3
		
						codeNumber = ""
						newCodeNumber = ""
				end if
		end if ' newCodeNumber = ""
	end if ' task="update"
	
	if task = "setSome" then
		if newCodeNumber = "" then
			badCode = true
			else
				SQL = "SELECT soc.ID, soc.socCode, soc.occupation FROM soc WHERE socCode=" & newCodeNumber
'				Response.Write("SQL=" & SQL )
				rsDB.Open SQL, codesConn, 0,1' check for existing code
				if rsDB.BOF and rsDB.EOF then ' code does not exist - do not re-assign records
					noCode = true
					rsDB.Close
					else ' re-assign records			
						rsDB.Close
			'			rsDB.Open "SELECT COUNT(*) AS toUpdate FROM demog WHERE current_occupation=" & codeNumber & ";", instConn,1,1
			'			toUpdate = rsDB("toUpdate")
			'			rsDB.Close
						toUpdate = (Request.Form.Count) - 3	
						for c = 1 to toUpdate'  Search form for invoices to create
							ID = Request.Form.Item(c)
							if isNumeric(ID) then
								Response.Write("formfield " & c & "=" & ID & "<br>")
								SQL = "UPDATE demog SET current_occupation=" & newCodeNumber & " WHERE ID=" & ID & ";"
								rsDB.Open SQL, instConn,1,3
							end if
						next		
'						codeNumber = ""
						newCodeNumber = ""
				end if
		end if ' newCodeNumber = ""
	end if
	
%>

<html>

<head>
<title>ASI: SOC code update utility</title>

<link rel="stylesheet" href="../../styles.css" type="text/css">

</head>

<body background="../images/background.gif" onLoad="document.forms[0].codeNumber.focus();document.forms[0].codeNumber.select();">

<!--#include file = "ssi/banner.asp"-->

<div align="center"><center><table border="0" cellpadding="0" cellspacing="0" width="640">
  <tr>
	<td class="fontHeading">SOC code update utility:&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="../admin.asp" class="linkMed">ASI admin area</a><br><img src="../images/div_grey.gif" width="<%=tableWidth%>" height="1"><br></td>
  </tr>
<%
	if badCode then Response.Write("<tr><td class='fontMed'><font color='#990000'>&nbsp;<br>The new code you entered (" & Request.Form("newCodeNumber") & ") is not a valid four digit code.<br>&nbsp;<br></td></tr>")
	if noCode then Response.Write("<tr><td class='fontMed'><font color='#990000'>&nbsp;<br>The new code you entered (" & Request.Form("newCodeNumber") & ") does not exist and cannot be assigned.<br>&nbsp;<br></td></tr>")
	if toUpdate <> 0 then
		if task = "setSome" then
			Response.Write("<tr><td class='fontMed'><font color='#009900'>&nbsp;<br>" & toUpdate & " records have been updated to use the new code " & Request.Form("newCodeNumber") & ".<br>&nbsp;<br></td></tr>")
			else
				Response.Write("<tr><td class='fontMed'><font color='#009900'>&nbsp;<br>SOC code " & Request.Form("codeNumber") & " has been deleted and " & toUpdate & " records have been updated to use the new code " & Request.Form("newCodeNumber") & ".<br>&nbsp;<br></td></tr>")
		end if
	end if
	if deletedCode then Response.Write("<tr><td class='fontMed'><font color='#009900'>&nbsp;<br>SOC code " & Request.Form("codeNumber") & " has been deleted.<br>&nbsp;<br></td></tr>")

%>
  
  <form method="post" name="codeForm" action="tools_db_soc_update.asp">
  <tr>
	<td class="fontMed">Enter an SOC code number to work on: <input type="text" size="4" maxlength="4" name="codeNumber" value="<%=codeNumber%>">&nbsp;&nbsp;<input type="submit" value="Lookup" id="submit4" name="submit4"><br><font class="fontSmall">(Enter a four digit code.)</td>
  </tr>
  </form>

<%
	codeUsedCount = 0
	if codeNumber <> "" then '	get code info
		SQL = "SELECT soc.ID, soc.socCode, soc.occupation FROM soc WHERE socCode=" & codeNumber
		rsDB.Open SQL, codesConn, 1,3
		if rsDB.BOF and rsDB.EOF then ' no code found
			rsDB.Close
			Response.Write("<tr><td class='fontMed'><img src='images/div_grey.gif' width='" & tableWidth & "' height='1'><br>&nbsp;<br>There is no record of SOC code #" & codeNumber & ".<br>&nbsp;<br></td></tr>")
				
			else ' code found
				codeID = rsDB("ID")
				occupation = rsDB("occupation")
				rsDB.Close
				
				Response.Write("<tr><td class='fontMed'><img src='images/div_grey.gif' width='" & tableWidth & "' height='1'><br><b>SOC code #" & codeNumber & ": " & occupation & "</b><br>&nbsp;<br></td></tr>")
				
				SQL = "SELECT contact.ID, contact.lblVersion, contact.groupCode, contact.firstName, contact.lastName, demog.current_occupation_text, demog.naicsCode, demog.employers_field_text FROM (contact LEFT JOIN demog ON contact.ID = demog.ID) WHERE current_occupation=" & codeNumber & ";"'  AND (lblVersion='13R' OR lblVersion='13O')
				rsDB.Open SQL, instConn, 1,3
				if rsDB.BOF and rsDB.EOF then ' no records using code
					Response.Write("<tr><td class='fontMed'>There are no inventories using this SOC code.<br>&nbsp;<br></td></tr>")
					Response.Write("<tr><td class='fontMed'>")
					Response.Write("<form method='post' name='setCodeForm' action='tools_db_soc_update.asp?task=delete'>")
					Response.Write("Delete SOC code #" & codeNumber & "&nbsp;&nbsp;")
					Response.Write("<input type='submit' value='Delete code' id='submit2' name='submit2'>")
					Response.Write("<input type='hidden' name='codeNumber' value='" & codeNumber & "'>")
					Response.Write("</form><br></td></tr>")
					else
						Response.Write("<tr><td class='fontMed'>")
						Response.Write("<form method='post' name='setCodeForm' action='tools_db_soc_update.asp?task=update'>")
						Response.Write("Change <b>all</b> records with code #" & codeNumber & " to <input type='text' size='4' maxlength='4' name='newCodeNumber'>&nbsp;&nbsp;")
						Response.Write("<input type='submit' value='Set new code' id='submit3' name='submit3'><br>(This will also delete SOC code #" & codeNumber & ")")
						Response.Write("<input type='hidden' name='codeNumber' value='" & codeNumber & "'>")
						Response.Write("</form><br></td></tr>")
						Response.Write("<tr><td class='fontMed'>This code is used on the following records:<br>&nbsp;<br></td></tr></table></center></div>")
						
						Response.Write("<form method='post' name='setSomeForm' action='tools_db_soc_update.asp?task=setSome'>")
						Response.Write("<div align='center'><center><table border='0' cellpadding='0' cellspacing='0' width='960'>")
						Response.Write("<tr><td><img src='images/spacer.gif' width='25' height='1'></td>")
						Response.Write("<td><img src='images/spacer.gif' width='20' height='1'></td>")
						Response.Write("<td><img src='images/spacer.gif' width='50' height='1'></td>")
						Response.Write("<td><img src='images/spacer.gif' width='25' height='1'></td>")
						Response.Write("<td><img src='images/spacer.gif' width='45' height='1'></td>")
						Response.Write("<td><img src='images/spacer.gif' width='270' height='1'></td>")
						Response.Write("<td><img src='images/spacer.gif' width='255' height='1'></td>")
						Response.Write("<td><img src='images/spacer.gif' width='270' height='1'></td></tr>")
						Response.Write("<tr><td class='fontMed' align='center' valign='bottom'></td>")
						Response.Write("<td class='fontMed' align='center' valign='bottom'><u></u></td>")
						Response.Write("<td class='fontMed' align='center' valign='bottom'><u>ID#</u></td>")
						Response.Write("<td class='fontMed' align='center' valign='bottom'><u>LBL</u></td>")
						Response.Write("<td class='fontMed' align='center' valign='bottom'><br><u>Group</u></td>")
						Response.Write("<td class='fontMed' align='center' valign='bottom'><u>Current_occupation_text (SOC)</u></td>")
						Response.Write("<td class='fontMed' align='left' valign='bottom'><u>NAICS desc.</u></td>")
						Response.Write("<td class='fontMed' align='center' valign='bottom'><u>Employers_field_text (NAICS)</u></td></tr>")
						while not rsDB.EOF
							codeUsedCount = codeUsedCount + 1
							contactID = rsDB("ID")
							lblVersion = rsDB("lblVersion")
							groupCode = rsDB("groupCode")
							firstName = rsDB("firstName")
							lastName = rsDB("lastName")
							naicsCode = rsDB("naicsCode")
							addRecord = "<input type='checkbox' name='add" & contactID & "' value='" & contactID & "'>"
				
							naicsTitle = ""
							rsDB2.Open "SELECT title FROM naics WHERE naicsCode=" & naicsCode,codesConn,0,1
							if not rsDB2.BOF and not rsDB2.EOF then naicsTitle = rsDB2("title")
							rsDB2.Close
							
							Response.Write("<tr><td class='fontMed' align='right'>" & codeUsedCount & ") </td>")
							Response.Write("<td class='fontMed' align='center'>" & addRecord & "</td>")
							Response.Write("<td class='fontMed' align='right'><a href='record_display.asp?ID=" & contactID & "' class='linkMed' target='_blank'>" & contactID & "</a>&nbsp;</td>")
							Response.Write("<td class='fontMed' align='right'>" & lblVersion & "</td>")
							Response.Write("<td class='fontMed' align='right'>" & groupCode & "&nbsp;</td>")
							Response.Write("<td class='fontMed'>" & rsDB("current_occupation_text") & "</td>")
							Response.Write("<td class='fontMed'>" & naicsTitle & "</td>")
							Response.Write("<td class='fontMed'>" & rsDB("employers_field_text") & "</td></tr>")
							rsDB.moveNext
							Response.Write("<td colspan='8'><img src='images/div_grey.gif' width='900' height='1'></td></tr>" & chr(10))
						wend
						Response.Write("</table></center></div><div align='center'><center><table border='0' cellpadding='0' cellspacing='0' width='760'>")
						Response.Write("<tr><td class='fontMed'>Change <b>selected</b> records with code #" & codeNumber & " to <input type='text' size='4' maxlength='4' name='newCodeNumber'>&nbsp;&nbsp;")
						Response.Write("<input type='submit' value='Set new code for selected records' id='submit5' name='submit5'><br>(This will not delete SOC code #" & codeNumber & ")")
						Response.Write("<input type='hidden' name='codeNumber' value='" & codeNumber & "'></form>")
						
				end if
				rsDB.Close
		end if	
	end if ' codeNumber <> ""

%>
	<tr>
	  <td class="fontMed"><img src="../images/div_grey.gif" width="<%=tableWidth%>" height="1"><br></td>
	</tr>

</table>
</center></div>

<!--#include file="ssi/footer.asp"-->

</body>
</html>