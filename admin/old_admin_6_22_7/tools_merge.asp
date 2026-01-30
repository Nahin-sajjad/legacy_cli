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
	tableWidth = 600
	colSpan = 1

	pageTitle = "Mailing label MS Word mail merge"
	basePageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"
	
'	This utility creates a .txt file with name and address information
'	which can be imported into MS word and used to print mailing labels

'	The file is saved as a .zip file and must be renamed as a .txt file

	pageIconHtml = "<img src='../images/system/icon_system_tools.gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body onLoad='document.mg.groupCodes.focus();' background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr class="heading2">
	<td><img src='../images/spacer.gif' width="<%=tableWidth-50%>" height="1"></td>
	<td><img src='../images/spacer.gif' width="50" height="1"></td>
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
	<td><img src='../images/spacer.gif' width="<%=tableWidth-50%>" height="1"></td>
	<td><img src='../images/spacer.gif' width="50" height="1"></td>
  </tr>
  
  <form method="post" action="tools_merge.asp?task=create" id='mg' name='mg'>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;<br>Enter group code(s) to make labels for.<br><input type='text' name='groupCodes' size='40'><br><font color='#0000cc' size='2'>(Use commas and no spaces to enter multiple groups. Ex: 312,333,314,315)</font><br>&nbsp;</td>
  </tr>
  <tr>
	<td><input type='submit' class='submit' value='Create address label file using specific groups' id='submit2' name='submit2'></td>
  </tr>
  </form>

<%

	set rsDB = Server.CreateObject("ADODB.Recordset")

	task = Request.QueryString("task")
	if task <> "" then
		Response.Write("<tr><td align='center' colspan='2' class='fontHeading'><hr><br>Processing....</td></tr>")
		Response.Flush
	end if

	if task = "create" then
		mergeName = "mail_labels_groups"
		
		groupCodes = Request.Form("groupCodes")
				
		gCount = 0
		for c = 1 to len(groupCodes)
			if mid(groupCodes,c,1) = "," then gCount = gCount + 1
		next
		gCount = gCount + 1
		
		if gCount = 1 and isNumeric(groupCodes) then
			theGroups = "(contact.groupCode=" & int(groupCodes) & ")"
			mergeName = "mail_labels_group_" & groupCodes & ".zip"
			fromGroups = "from group " & groupCodes & "."
			else ' more than one group
				fromGroups = "from groups "
				comma = 1
				gLen = 0
				for c = 1 to len(groupCodes)
					gLen = gLen + 1
					if mid(groupCodes,c,1) = "," then
						gCode = mid(groupCodes,comma,gLen-1)
						gLen = 0
						comma = c + 1
						if isNumeric(gCode) then
							theGroups = theGroups & "(contact.groupCode=" & int(gCode) & ") OR "
							fromGroups = fromGroups & gCode & ", "
							mergeName = mergeName & "," & gCode
						end if
					end if
				next
				mergeName = mergeName & ".zip"
				
		'		Response.Write("theGroups=" & theGroups)
				if theGroups <> "" then
					gCode = right(groupCodes,len(groupCodes)-comma+1)
					if isNumeric(gCode) then
						theGroups = theGroups & "(contact.groupCode=" & int(gCode) & ")"
						fromGroups = fromGroups & " and " & gCode & "."
						else
							theGroups = left(theGroups,len(theGroups)-4)
							fromGroups = left(fromGroups,len(fromGroups)-2)
					end if
				end if
		end if
		
		if theGroups <> "" then 
			SQL = "SELECT contact.*, userInfo.* FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID WHERE (" & theGroups & ") AND (lblVersion='13R' OR lblVersion='13O') ORDER BY contact.ID"
			call makeMerge ()
		end if	
	end if ' task = groups

%>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
<%

	sub makeMerge()
'		Response.Write("SQL=" & SQL)
		rsDB.Open SQL, instConn, 1,3
		if not rsDB.EOF and not rsDB.BOF then ' records found
			rsDB.MoveFirst
			rCount = 0
			mergeFile = Server.MapPath("/results") & "\labels\" & mergeName
		
			Set fs = Server.CreateObject("Scripting.FileSystemObject")
			fs.CreateTextFile mergeFile
			set f = fs.GetFile(mergeFile)
			set ts = f.OpenAsTextStream(2,-2)' if a file exists, overwrite it

			while not rsDB.EOF' create a label line
				string1 = noComma(rsDB("firstName")) & "," & noComma(rsDB("lastName")) & "," & noComma(rsDB("address")) & "," & noComma(rsDB("city")) & "," & noComma(rsDB("state")) & "," & noComma(rsDB("zip")) & "," & noComma(rsDB("email"))
				newString = rsDB("contact.ID") & "," & rsDB("groupCode") & "," & string1
				
				ts.WriteLine(newString)
				rsDB.MoveNext
				rCount = rCount + 1
			wend
			rsDB.Close
			Set rsDB = Nothing
	
			ts.close
			Set	fs = nothing
			Set f = nothing
			Set ts = nothing	
		
			Response.Write("<tr><td colspan='2'>Status:<ul><li>The file '<a href='http://assess.connectiveleadership.com/results/labels/" & mergeName & "' class='linkMed'>" & mergeName & "</a>' <font color='#009900'>has been created successfully</font>.</li>" & chr(10))
			Response.Write("<li>" & rCount & " records are in the file " & fromGroups & "</li>" & chr(10))
			Response.Write("<li>The file is saved in the 'results/labels/' folder on the web server.</li></td></tr>" & chr(10))

			else' no records
				Response.Write("<tr><td colspan='2' align='center'><font color='#CC0000'>No records for this group could be found.</font>" & chr(10))
				Response.Write("<br>&nbsp;</td></tr>" & chr(10))

		end if'	not rsDB.EOF and not rsDB.BOF
	end sub
	
	function noComma(textString)
		if isNull(textString) then
			textString = ""
			else
				textString = replace(textString,",","_")
		end if
		noComma = textString
	end function
%>
