<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.0  8/24/2006

	Response.Buffer = true
	if not session("webMasterAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/userInvArchive.asp'-->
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

<body leftmargin='20' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->
<!--#include virtual='/ssi/dbconn.asp'-->

<div align="center"><center>
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="2" cellspacing="0">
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

<!-- sql table output -->
<div align='left'>
<table class='tableStyle2a' border='0' cellpadding='2' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='heading2'>
	<td width='<%=tableWidth-50%>'><img src='../images/spacer.gif' width='<%=tableWidth-50%>' height='1'></td>
	<td><img src='../images/spacer.gif' width='50' height='1'></td>
  </tr>
  
<%
	if Request.QueryString("task")&"" = "changeID" then
		idLog=cstr(Request.QueryString("idLog"))
		nrCount = changeArchiveName(idLog) 'temporary sub to change old IDs to new IDs in user archive tables
		if idLog=1 then
			logTitle = " Instrument Archive IDs updated"
		else
			logTitle = " UserInv Archive IDs updated"
		end if
		sqlHdr="<tr><td colspan='" & colspan & "' class='fontHeading'>" & nrCount & " Archive IDs updated"
		if sqlctr <> "" then sqlHDR=sqlHdr & " (" & sqlctr & ")"
		sqlHdr=sqlHdr & ":</td></tr>" & chr(10)
		Response.Write sqlHdr
	elseif Request.Form("task")&"" = "execute" then
		dim sqlstring, dbName
		sqlstring = Request.Form("sqlstring")
		dbName = checkNull(Request.Form("dbName"),25)
		if dbName="" then sqlstring=""
		
		'first sql output
		if isNull(dbName) or isNull(sqlstring) then ' no db selected
			Response.Write("<tr><td colspan='" & colspan & "'>Select a database or SQL statement to use.</td></tr>" & chr(10))	
		else ' ok, do SQL
			outputRS sqlstring, dbName, ""
		end if ' isNull(dbName)
		Response.Write("<tr><td colspan='" & colspan & "'>&nbsp;</td></tr>" & chr(10))
		
		'second sql output
		dim sqlstring2, dbName2, sqlstring3, dbName3
		sqlstring2 = Request.Form("sqlstring2")
		dbName2 = checkNull(Request.Form("dbName2"),25)
		if dbName2="" then sqlstring2=""
		sqlstring3 = Request.Form("sqlstring3")
		dbName3 = checkNull(Request.Form("dbName3"),25)
		if dbName3="" then sqlstring3=""
		
		if isNull(dbName2) or isNull(sqlstring2) or session("adminID") <> 21 then
			'do nothing
		else ' ok, do SQL	
			outputRS sqlstring2, dbName2, "2"
		end if ' isNull(dbName2)
		
		if isNull(dbName3) or isNull(sqlstring3) or session("adminID") <> 21 then
			'do nothing
		else ' ok, do SQL	
			outputRS sqlstring3, dbName3, "3"
		end if ' isNull(dbName3)
		
	end if '	task = execute
	
	function outputRS(sql, db, sqlctr)
		dim sqlHdr, numRecords 'as number
		dim dbPath, dbConn
		dim conTemp

		sqlHdr="<tr><td colspan='" & colspan & "' class='fontHeading'>SQL statement executed"
		if sqlctr <> "" then sqlHDR=sqlHdr & " (" & sqlctr & ")"
		sqlHdr=sqlHdr & ":</td></tr>" & chr(10)
		Response.Write sqlHdr
		response.write("<tr><td colspan='" & colspan & "'>" & sql & "&nbsp;<==&nbsp;db:&nbsp;" & db)
		response.write("<br><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;<br></td></tr>" & chr(10))
		
'		dbPath = Server.MapPath("/_private/" & db & ".mdb")
'		dbConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & dbPath & ";"
		dbConn = "Driver=" & sDriver & ";Server=" & sServer & ";Database=" & db & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"
		set conTemp = server.CreateObject("ADODB.Connection")
		conTemp.Open dbConn
		
		if ucase(left(trim(sql),3)) = "SEL" then ' This is a SELECT statement	
			dim rsTemp
			set rsTemp = server.CreateObject("ADODB.Recordset")
			
			on error resume next
			rsTemp.Open sql,conTemp
			if err.number <> 0 then
				Response.Write ("<tr><td><font color=""red""><b>" & Err.Description & "</b></font></td></tr>")
			else
	'			Create table to display data
				Response.Write("<tr><td colspan='" & (colspan & "") & "'>")
				Response.Write("<div>" & chr(10) & "<table class='fontMed' border='1' cellpadding='2' cellspacing='0' style='font-size:12px;'>" & chr(10) & "<tr>")
				
	'			First row column headings
				For each thing in rsTemp.Fields
					Response.Write("<td align='center'><b>" & (thing.name & "") & "</b><br><i><font size='-1'>(" & getTypeDesc(thing.type) & ")</font></i></td>" & chr(10))
				next
				Response.Write("</tr>" & chr(10))
				
	'			Display the data
				rCount = 0
				while not rsTemp.EOF
					rCount = rCount + 1
					Response.Write("<tr>")
					For each thing in rsTemp.Fields
'						if isNull(thing) then thing="&nbsp;"
'						Response.Write("<td>" & (thing & "") & "</td>" & chr(10))
						colval = rsTemp(thing.Name) & ""
						if isNull(colval) or colval = "" then colval = "&nbsp;"
						Response.Write("<td>" & colval & "</td>" & chr(10))
					next
					Response.Write("</tr>" & chr(10))
					rsTemp.MoveNext
				wend
				Response.Write("</table></div></td></tr>" & chr(10))
				Response.Write("<tr><td colspan='" & colspan & "'>" & (rCount & "") & " records</td></tr>" & chr(10))
			end if
		else
			Response.Write("<tr><td colspan='" & (colspan & "") & "'>")
			if sql = "" then
				Response.Write("<br>Waiting for query . . .")
			else
				'requires permissions setup: if ucase(trim(sql)) = "ALL" then sql="select name from msysobjects where type=1 and flags=0 order by name"
				on error resume next
				conTemp.Execute sql,numRecords
				if err.number <> 0 then
					Response.Write ("<tr><td><font color=""red""><b>SQL: " & sql & Err.Description & "</b></font></td></tr>")
				else
					Response.Write("<br>Waiting for query . . .")
					Response.Write("<br><font color='#009900'>Success on statement:</font>&nbsp;" & sql & "<BR>" & numRecords & " rows were affected.")
				end if
			end if
			Response.Write("</td></tr>" & chr(10))
		end if ' ucase(left(sql,3)) = "SEL"
		response.write("<tr><td><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;<br></td></tr>" & chr(10))
		on error goto 0 'clear on error
		set conTemp = nothing
	end function
	
	function getTypeDesc(t)
		typ=cint(t)
		select case (typ)
			case 2, 3, 16, 17, 18, 19, 20, 21
				getTypeDesc="Integer"
			case 4
				getTypeDesc="Single"
			case 5
				getTypeDesc="Double"
			case 6
				getTypeDesc="Currency"
			case 7, 133
				getTypeDesc="Date"
			case 8
				getTypeDesc="bStr"
			case 9
				getTypeDesc="Dispatch"
			case 10
				getTypeDesc="Error"
			case 11
				getTypeDesc="Boolean"
			case 12
				getTypeDesc="Variant"
			case 13
				getTypeDesc="Unknown"
			case 14
				getTypeDesc="Decimal"
			case 15
				getTypeDesc="GUID"
			case 72
				getTypeDesc="GUID"
			case 128, 204, 205
				getTypeDesc="Binary"
			case 129
				getTypeDesc="Char"
			case 130, 202
				getTypeDesc="Text"
			case 131
				getTypeDesc="Numeric"
			case 132
				getTypeDesc="User Def"
			case 134
				getTypeDesc="Time"
			case 135
				getTypeDesc="Time Stamp"
			case 136
				getTypeDesc="Chapter"
			case 200, 201
				getTypeDesc="Varchar"
			case 203
				getTypeDesc="Memo"
			case else
				getTypeDesc=t
		end select
		'getTypeDesc = getTypeDesc & " [" & t & "]"
	end function
%>
</table>
</div>
<!-- end sql output -->
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="5" cellspacing="2">

	<form action="<%=frameName%>.asp" method="post" id="form2" name="form2">
	<input type='hidden' name='task' value='execute'>
	  <tr>
		<td colspan="<%=colSpan%>">Enter a SQL statement below (prod):<br>
		<textarea class='editFormTextAreaFormat' name="sqlstring" cols="120" rows="6"><%=sqlstring%></textarea><br>
		<select name='dbName' class='editFormSelectFieldFormat'>
			<option value=''>- Select database</option>
			<option value='admin' <%if dbName="admin" then Response.Write(" selected")%>>Admin</option>
			<option value='asset' <%if dbName="asset" then Response.Write(" selected")%>>Asset</option>
			<option value='codes' <%if dbName="codes" then Response.Write(" selected")%>>Codes</option>
			<option value='composites' <%if dbName="composites" then Response.Write(" selected")%>>Composites</option>
			<option value='instruments' <%if dbName="instruments" then Response.Write(" selected")%>>Instruments</option>
			<option value='language' <%if dbName="language" then Response.Write(" selected")%>>Language</option>
			<option value='log' <%if dbName="log" then Response.Write(" selected")%>>Log</option>
			<option value='records' <%if dbName="records" then Response.Write(" selected")%>>Records</option>
			<option value='stats' <%if dbName="stats" then Response.Write(" selected")%>>Stats</option>
			<option value='userInv' <%if dbName="userInv" then Response.Write(" selected")%>>UserInv</option>
			<%if session("adminID")=21 then%>
			<option value=''>---------------------</option>
			<option value='admin' <%if dbName="admin" then Response.Write(" selected")%>>Admin</option>
			<option value='keywords' <%if dbName="keywords" then Response.Write(" selected")%>>Keywords</option>
			<option value='language' <%if dbName="language" then Response.Write(" selected")%>>Language</option>
			<option value='products' <%if dbName="products" then Response.Write(" selected")%>>Products</option>
			<option value='linkedin' <%if dbName="linkedin" then Response.Write(" selected")%>>Linkedin</option>
			<%end if%>
		
		</select>&nbsp;&nbsp;<input type="submit" class='submit' value="Submit SQL" name="B1"></td>
	  </tr>

	  <%if session("adminID")=21 then%>
	  <tr>
		<td colspan="<%=colSpan%>"><br>&nbsp;<br>Enter a SQL statement below (2) (prod):<br>
		<textarea class='editFormTextAreaFormat' name="sqlstring2" cols="120" rows="6"><%=sqlstring2%></textarea><br>
		<select name='dbName2' class='editFormSelectFieldFormat'>
			<option value=''>- Select database2</option>
			<option value='asset' <%if dbName2="asset" then Response.Write(" selected")%>>Asset</option>
			<option value='codes' <%if dbName2="codes" then Response.Write(" selected")%>>Codes</option>
			<option value='composites' <%if dbName2="composites" then Response.Write(" selected")%>>Composites</option>
			<option value='instruments' <%if dbName2="instruments" then Response.Write(" selected")%>>Instruments</option>
			<option value='log' <%if dbName2="log" then Response.Write(" selected")%>>Log</option>
			<option value='records' <%if dbName2="records" then Response.Write(" selected")%>>Records</option>
			<option value='stats' <%if dbName2="stats" then Response.Write(" selected")%>>Stats</option>
			<option value='userInv' <%if dbName2="userInv" then Response.Write(" selected")%>>UserInv</option>
			<%if session("adminID")=21 then%>
			<option value=''>---------------------</option>
			<option value='admin' <%if dbName2="admin" then Response.Write(" selected")%>>Admin</option>
			<option value='keywords' <%if dbName2="keywords" then Response.Write(" selected")%>>Keywords</option>
			<option value='language' <%if dbName2="language" then Response.Write(" selected")%>>Language</option>
			<option value='products' <%if dbName2="products" then Response.Write(" selected")%>>Products</option>
			<option value='linkedin' <%if dbName2="linkedin" then Response.Write(" selected")%>>Linkedin</option>
			<%end if%>
		
		</select>&nbsp;&nbsp;<input type="submit" class='submit' value="Submit SQL" name="B2"></td>
	  </tr>

	  <tr>
		<td colspan="<%=colSpan%>"><br>&nbsp;<br>Enter a SQL statement below (3) (prod):<br>
		<textarea class='editFormTextAreaFormat' name="sqlstring3" cols="120" rows="6"><%=sqlstring3%></textarea><br>
		<select name='dbName3' class='editFormSelectFieldFormat'>
			<option value=''>- Select database3</option>
			<option value='asset' <%if dbName3="asset" then Response.Write(" selected")%>>Asset</option>
			<option value='codes' <%if dbName3="codes" then Response.Write(" selected")%>>Codes</option>
			<option value='composites' <%if dbName3="composites" then Response.Write(" selected")%>>Composites</option>
			<option value='instruments' <%if dbName3="instruments" then Response.Write(" selected")%>>Instruments</option>
			<option value='log' <%if dbName3="log" then Response.Write(" selected")%>>Log</option>
			<option value='records' <%if dbName3="records" then Response.Write(" selected")%>>Records</option>
			<option value='stats' <%if dbName3="stats" then Response.Write(" selected")%>>Stats</option>
			<option value='userInv' <%if dbName3="userInv" then Response.Write(" selected")%>>UserInv</option>
			<%if session("adminID")=21 then%>
			<option value=''>---------------------</option>
			<option value='admin' <%if dbName3="admin" then Response.Write(" selected")%>>Admin</option>
			<option value='keywords' <%if dbName3="keywords" then Response.Write(" selected")%>>Keywords</option>
			<option value='language' <%if dbName3="language" then Response.Write(" selected")%>>Language</option>
			<option value='products' <%if dbName3="products" then Response.Write(" selected")%>>Products</option>
			<option value='linkedin' <%if dbName3="linkedin" then Response.Write(" selected")%>>Linkedin</option>
			<%end if%>
		
		</select>&nbsp;&nbsp;<input type="submit" class='submit' value="Submit SQL" name="B2"></td>
	  </tr>
	  <%end if%>
	  
    </form>

	  <tr>
		<td colspan="<%=colSpan%>">&nbsp;<br>ALTER TABLE table_name ADD column_name datatype<br>
		ALTER TABLE table_name DROP column_name<br>
		ALTER TABLE Sales ADD COLUMN UnitPrice CURRENCY;<br>
		ALTER TABLE Sales ADD COLUMN UnitPrice CURRENCY NOT NULL;<br>
		ALTER TABLE Employees ALTER COLUMN Salary CHAR(20);<br>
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
		- Logical: Yes / No field<br>
		<!--
		- <a href="tools_sqledit.asp?task=changeID&idLog=1">Convert Instrument Archive IDs</a><br>
		- <a href="tools_sqledit.asp?task=changeID&idLog=0">Convert UserInv Archive IDs</a>
		-->
		</td>
     </tr> 
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
