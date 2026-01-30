<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	Component version 2.0  8/24/2006

	Response.Buffer = true
	if not session("webMasterAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	frameName = "tools_sqledit"
	tableWidth = 600
	colSpan = 2

	pageTitle = "SQL Editor"
	basePageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"
	
'	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	pageIconHtml = "<img src='../images/system/icon_system_tools.gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 600px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->
<!--#include virtual='/ssi/dbconn.asp'-->

<div align="center"><center>
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr class="heading1">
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
<table class='tableStyle2a' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='heading2'>
	<td width='<%=tableWidth-50%>'><img src='../images/spacer.gif' width='<%=tableWidth-50%>' height='1'></td>
	<td><img src='../images/spacer.gif' width='50' height='1'></td>
  </tr>
  
<%
	if Request.Form("task") = "execute" then

		sqlstring = Request.Form("sqlstring")
		dbName = checkNull(Request.Form("dbName"),15)
		
		if isNull(dbName) then ' no db selected
			Response.Write("  <tr><td colspan='" & colspan & "'>Please select a database to use.</td></tr>" & chr(10))	
			else ' ok, do SQL
			
				Response.Write("  <tr><td colspan='" & colspan & "' class='fontHeading'>SQL statement executed</font><br><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
				
				dim conTemp 'as adodb.connection
				dim sqlString 'as string
				dim numRecords 'as number

			'	if isNull(dbName) then dbName = ""
				
				dbPath = Server.MapPath("/_private/" & dbName & ".mdb")
		'		dbConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & dbPath & ";"
				dbConn = "Driver=" & sDriver & ";Server=" & sServer & ";Database=" & dbName & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"
			
				set conTemp = server.CreateObject("ADODB.Connection")
				conTemp.Open dbConn
				
			'	conTemp.Open instConn
			'	conTemp.Open logConn
			'	conTemp.Open assetConn
			'	conTemp.Open codesConn
				if ucase(left(sqlstring,3)) = "SEL" then ' This is a SELECT statement
					dim rsTemp 'as adodb.recordset
					
					set rsTemp = server.CreateObject("ADODB.Recordset")
					rsTemp.Open sqlstring,conTemp
					
					
		'			Create table to display data
					Response.Write("<tr><td colspan='" & colspan & "'>")
					Response.Write("<div align='center'><center><table class='fontMed' border='1' cellpadding='2' cellspacing='0'><tr>")
					
		'			First row column headings
					For each thing in rsTemp.Fields
						Response.Write("<td align='center'>" & thing.name & "<br><small>(" & thing.type & ")</td>")
					next
					
					Response.Write("</tr>")
					
		'			Display the data
					rCount = 0
					while not rsTemp.EOF
						rCount = rCount + 1
						Response.Write("<tr>")
						For each thing in rsTemp.Fields
							Response.Write("<td>" & thing & "</td>")
						next
						Response.Write("</tr>" & chr(10))
						rsTemp.MoveNext
					wend
					
					Response.Write("</table></center></div></td></tr>" & chr(10))
					Response.Write("<tr><td colspan='" & colspan & "'>" & rCount & " records</td></tr>" & chr(10))
					
					else
						Response.Write("<tr><td colspan='" & colspan & "'>")
						if sqlString = "" then
							Response.Write("<br>Waiting for query . . .")
							else
								conTemp.Execute sqlstring,numRecords
								Response.Write("<br>Waiting for query . . .")
								Response.Write("<br><font color='#009900'>Success on statement:</font>&nbsp;" & request.form("sqlstring") & "<BR>" & numRecords & " rows were affected.")
						end if
						Response.Write("</td></tr>" & chr(10))
						
				end if ' ucase(left(sqlstring,3)) = "SEL"

				set conTemp = nothing
			
		end if ' isNull(dbName)
		
		Response.Write("  <tr><td colspan='" & colspan & "'>&nbsp;<br>&nbsp;</td></tr>" & chr(10))
		
	end if '	task = execute
	
%>

	<form action="<%=frameName%>.asp" method="post" id="form1" name="form1">
	<input type='hidden' name='task' value='execute'>
	
	  <tr>
		<td colspan="<%=colSpan%>">Enter an SQL statement below:<br>
		<textarea class='editFormTextAreaFormat' name="sqlstring" cols="70" rows="5"><%=sqlstring%></textarea><br>
		<select name='dbName' class='editFormSelectFieldFormat'>
			<option value=''>- Select a database</option>
			<option value='records' <%if dbName="records" then Response.Write(" selected")%>>Records</option>
			<option value='instruments' <%if dbName="instruments" then Response.Write(" selected")%>>Instruments</option>
			<option value='log' <%if dbName="log" then Response.Write(" selected")%>>Log</option>
			<option value='asset' <%if dbName="asset" then Response.Write(" selected")%>>Asset</option>
			<option value='codes' <%if dbName="codes" then Response.Write(" selected")%>>Codes</option>
			<option value='composites' <%if dbName="composites" then Response.Write(" selected")%>>Composites</option>
		
		</select>&nbsp;&nbsp;<input type="submit" class='submit' value="Submit SQL" name="B1"></td>
	  </tr>

    </form>

	  <tr>
		<td colspan="<%=colSpan%>">&nbsp;<br>ALTER TABLE table_name ADD column_name datatype<br>
		ALTER TABLE table_name DROP column_name<br>
		ALTER TABLE Sales ADD COLUMN UnitPrice CURRENCY;<br>
		ALTER TABLE Sales ADD COLUMN UnitPrice CURRENCY NOT NULL;<br>
		ALTER TABLE Sales DROP COLUMN UnitPrice;<br>
		ALTER TABLE Sales ADD COLUMN City varchar(30);<br>
		CREATE TABLE table_name ( ID counter constraint IDindex UNIQUE, q46 byte )<br>
		DELETE TABLE table_name (delete info in table not table)<br>
		DROP TABLE table_name (delete table)<br>
		INSERT INTO Brands ( brand_name ) VALUES ( 'None' )<br>
		ALTER TABLE Sales ADD COLUMN Item TEXT CONSTRAINT UniqueConstraint UNIQUE;<br>
		ALTER TABLE Names DROP CONSTRAINT UniqueValues;<br>
		Data types:&nbsp;<br>
		- byte: byte<br>
		- long: long integer<br>
		- short: integer<br>
		- single:<br>
		- double:<br>
		- numeric(size,d): size = Max. number of digits, d = digits to the right of the decimal<br>
		- text(size): The maximum size is specified in parenthesis. 255 default<br>
		- date: Holds a date<br>
		- GUID: AutoNumber Replication ID<br>
		- COUNTER: AutoNumber Long int field<br>
		- Logical: Yes / No field
		</td>
     </tr> 
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
