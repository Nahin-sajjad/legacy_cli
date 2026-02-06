<%
'	Ver 3.0 9/20/2006, 3.1 10/17/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	
%>

<!--#include virtual='/ssi/dbconn.asp'-->	

<%
'	+++++	Define page vars
	frameName = "kb"
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Search the Knowledge Base"
	basePageTitle = "<a href='menu_kb.asp' class='linkHeading'>Knowledge Base:</a>&nbsp;"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	set fs = CreateObject("Scripting.FileSystemObject")
	
	searchDocuments = Request.Form("searchDocuments")
	if searchDocuments <> "true" then searchDocuments = false
	
'	+++++	Determine search state
	select case Request.QueryString("search")
		case "yes"
			Session("searchField") = Request.Form("searchField") ' look for form fields first
			Session("searchText") = Request.Form("searchText") ' look for form fields first
			if Request.QueryString("searchField") <> "" then Session("searchField") = Request.QueryString("searchField")
			if Request.QueryString("searchText") <> "" then Session("searchText") = Request.QueryString("searchText")
			
			if session("searchText") = "" then Session("searchField") = "bad"
	
'			Set termFaq() array
'			Set termGlossary() array
%>			<!--#include virtual='/ssi/data_kb.asp'--><%

		case "hold"
			Session("searchField") = Session("searchField")
			Session("searchText") = Session("searchText")
		case else
			Session("searchField") = ""
			Session("searchText") = ""
	end select
	
	session("searchText") = trim(replace(Session("searchText"),chr(34),""))' remove " from SQL statement
	
'	if Session("searchText") <> "" and isNumeric(Session("searchText")) and Session("searchField") <> "year" then Session("searchField") = "ID"
	
'	+++++	Set up search criteria for SQL SELECT statement
	searchHtml = ""
	select case Session("searchField")
		case "all" ' search all kb types
			searchHtml = searchHtml & searchGroup("faq")
			searchHtml = searchHtml & searchGroup("glossary")
			searchHtml = searchHtml & searchGroup("docs")
'			if not searchDocuments then searchHtml = searchHtml & searchGroup("setup")
			searchHtml = searchHtml & searchGroup("setup")
'			searchHtml = searchHtml & searchGroup("codes")
			searchHtml = searchHtml & searchGroup("history")
			
		case "faq"
			searchHtml = searchGroup(Session("searchField"))
			
		case "glossary"
			searchHtml = searchGroup(Session("searchField"))
			
		case "docs"
			searchHtml = searchGroup(Session("searchField"))
				
		case "setup"
			searchHtml = searchGroup(Session("searchField"))
				
		case "codes"
			searchHtml = searchGroup(Session("searchField"))
				
		case "history"
			searchHtml = searchGroup(Session("searchField"))
	
		case "bad"
			searchHtml = "&nbsp;<br><img src='../images/system/icon_ex.gif' width='18' height='18'>&nbsp;<b>No valid search phrase entered, please try again.</b>"
			
		case else
			searchHtml = ""
			
	end select
		
'	lCaseSearchText = lCase(Session("searchText"))
			 
'	Response.Write("<br>lCaseSearchText=" & lCaseSearchText)
'	Response.Write("<br>Session(searchField)=" & Session("searchField"))
'	Response.Write("<br>Session(searchText)=" & Session("searchText"))

	function searchGroup(subKbGroup)
		subHtml = ""
	'	subHtml2 = "<tr><td colspan='2'>No matches were found in this section of the KB</td></tr>" & chr(10)
		
		select case subKbGroup
			case "faq"
				subTitle = "Frequently asked questions"
				for c = 1 to termCountFaq ' set in ssi/data_kb.asp
					if inStr(1,termFaq(c,1),Session("searchText"),1) > 0 then ' use '1=Performs a textual comparison.'
		'				Response.Write("<br>subTextLine=" & subTextLine)
						subTextLine = replace(parseOutHtml(termFaq(c,1)),Session("searchText"),"<font style='color:#990000;background-color:#999999;'>" & Session("searchText") & "</font>",1,-1,1) ' use '1=Performs a textual comparison.' replace to ignore capital letters
'						subTextLine = "...." & subTextLine & "...."
						subHtml = subHtml & "<tr class='fontSmall'><td valign='top'>-&nbsp;</td>" & chr(10)
						subHtml = subHtml & "<td colspan='1'>Found in an FAQ topic: " & subTextLine & "<br><a href='../kb/faq.asp?topic=" & termFaq(c,0) & "' class='linkSmall'><img src='../images/nav_dot.gif' width='8' height='14' border='0'>&nbsp;View the FAQ entry</a><br>&nbsp;</td></tr>" & chr(10)
					end if
				next
		
			case "glossary"
				subTitle = "Glossary of terms"
				for c = 1 to termCountGlossary ' set in ssi/data_kb.asp
					if inStr(1,termGlossary(c,2),Session("searchText"),1) > 0 then ' use '1=Performs a textual comparison.'
		'				Response.Write("<br>subTextLine=" & subTextLine)
						subTextLine = replace(termGlossary(c,2),Session("searchText"),"<font style='color:#990000;background-color:#999999;'>" & Session("searchText") & "</font>",1,-1,1) ' use '1=Performs a textual comparison.' replace to ignore capital letters
'						subTextLine = "...." & subTextLine & "...."
						subHtml = subHtml & "<tr class='fontSmall'><td valign='top'>-&nbsp;</td>" & chr(10)
						subHtml = subHtml & "<td colspan='1'>Found in the glossary term '" & termGlossary(c,1) & "':<br>" & subTextLine & "<br><a href='../kb/glossary.asp?term=" & termGlossary(c,0) & "' class='linkSmall'><img src='../images/nav_dot.gif' width='8' height='14' border='0'>&nbsp;View the glossary term entry</a><br>&nbsp;</td></tr>" & chr(10)
					end if
				next
				
			case "docs"
				subTitle = "ASI Documents"
'				javascript:openPopupWindow('../documents/documents_display_details.asp?searchText=53&msgCode=doc',420,560);

'				Search docName
				subHtml = subHtml & searchDbField(recordsConn,"documents","docName","ASI document name","../documents/documents_display_details.asp?msgCode=doc&searchText=") ' database, table, column, field title, url
				
'				Search docDesc
				subHtml = subHtml & searchDbField(recordsConn,"documents","docDesc","ASI document description","../documents/documents_display_details.asp?msgCode=doc&searchText=") ' database, table, column, field title, url
				
'				Search docFileName
				subHtml = subHtml & searchDbField(recordsConn,"documents","docFileName","ASI document file name","../documents/documents_display_details.asp?msgCode=doc&searchText=") ' database, table, column, field title, url
			
'				Search content of all documents in directory
				if searchDocuments then
					
					server.ScriptTimeout = 2400 ' 10 minutes
					serverDocumentPath = server.MapPath("/documents") & "/"
					subDocCount = 0
					if fs.FolderExists(serverDocumentPath) then
'						get file and folder info
						set fsFolder = fs.getFolder(serverDocumentPath)
						set fsFolderContents = fsFolder.Files

						for each fileObject in fsFolderContents
							subDocCount = subDocCount + 1
							if subDocCount = 5 then exit for
					
'							Search file
							subHtml = subHtml & searchFile("documents",fileObject.name,"ASI document file " & fileObject.name) ' folder, file, title
				
	'						fileExt = InStrRev( fileName, "." )
	'						if fileExt < 1 then fileExt = "" else fileExt = Mid(fileName,fileExt+1)
	'						fileType = fileObject.Type
	'						fileSize = fileObject.Size
	'						fileDateAdded = fileObject.DateCreated
	'						fileDateMod = fileObject.DateLastModified
	'						fileDateAccessed = fileObject.DateLastAccessed
						next
					
						set fsFolderContents = nothing
						set fsFolder = nothing
					end if ' fs.FolderExists
					server.ScriptTimeout = 120 ' 30 seconds
				end if ' searchDocuments
				
			case "setup"
				subTitle = "ASI website setup document"
			
'				Search the /documents/website_setup.asp file
				subHtml = subHtml & searchFile("documents","website_setup.asp","ASI website setup file") ' folder, file, title
			
			case "codes"
				subTitle = "ASI codes and conventions"
'				Codes pages are ASP generated pages????			
'				Search the / file
'				subHtml = subHtml & searchFile("documents","website_setup.asp","ASI website setup file") ' folder, file, title
			
			case "history"
				subTitle = "Update history"

'				Search author
				subHtml = subHtml & searchDbField(logConn,"history","author","history entry author field","../kb/history_display.asp?ID=") ' database, table, column, field title, url
				
'				Search title
				subHtml = subHtml & searchDbField(logConn,"history","title","history entry title","../kb/history_display.asp?ID=") ' database, table, column, field title, url
				
'				Search abstract
				subHtml = subHtml & searchDbField(logConn,"history","abstract","history entry abstract","../kb/history_display.asp?ID=") ' database, table, column, field title, url
				
'				Search body
				subHtml = subHtml & searchDbField(logConn,"history","body","history entry body","../kb/history_display.asp?ID=") ' database, table, column, field title, url
			
			case else
				subHtml = "<tr><td colspan='2'>No valid subKbGroup (" & subKbGroup & ") was available</td></tr>" & chr(10)
		
		end select

'		Add 'No matches were found' text if needed
		if subHtml = "" then subHtml = "<tr><td colspan='2' class='fontSmall'>No matches were found in this section of the KB</td></tr>" & chr(10)
		
'		+++++	Assemble final block of html in a <table>		
		searchGroup = "<div align='center'><center><table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='100%'>" & chr(10)
		searchGroup = searchGroup & "<tr><td colspan='2'><b>" & subTitle & ":</b></td></tr>" & chr(10)
		searchGroup = searchGroup & subHtml & chr(10)
		searchGroup = searchGroup & "<tr><td colspan='2'>&nbsp;</td></tr>" & chr(10)		
'		searchGroup = searchGroup & "<tr><td colspan='2'></td></tr>" & chr(10)
		searchGroup = searchGroup & "</table>" & chr(10)
		searchGroup = searchGroup & "</center></div>" & chr(10)
		
	end function
	
	function parseOutHtml(subDataLine)
'		for c = 1 to len(subDataLine) ' look for ASP tags
'			if mid(subDataLine,c,2) = "<%" then ' ASP found, find the end
'				for cc = c to len(subDataLine)
'					if mid(subDataLine,cc,2) = "%" & ">" then ' ASP end found?
'						if cc-c > 100 then exit for ' (cc loop) do not count the first < found
'						subDataLine = left(subDataLine,c-1) & string(cc-c,"~") & mid(subDataLine,cc+1)
'						exit for ' (cc loop)
'					end if
'				next
'			end if
'		next
		
		for c = 1 to len(subDataLine) ' look for html < > tags
			if mid(subDataLine,c,1) = "<" and mid(subDataLine,c,2) <> "<%" then ' html found, find the end
				for cc = c to len(subDataLine)
					if mid(subDataLine,cc,1) = ">" then ' html end found?
						if cc-c > 100 then exit for ' (cc loop) do not count the first < found
						subDataLine = left(subDataLine,c-1) & string(cc-c,"~") & mid(subDataLine,cc+1)
						exit for ' (cc loop)
					end if
				next
			end if
		next
'		Response.Write("<br>subDataLine=" & subDataLine)
		parseOutHtml = replace(subDataLine,"~","")
	end function
	
	function searchFile(subFolder,subFileName,subTitle) ' folder, file, title
		
		subServerFileName = server.MapPath("\" & subFolder) & "\" & subFileName
'		Response.Write("<br>subServerFileName=" & subServerFileName)
					
		subTextLine = ""
		subLineCount = 0
		if fs.FileExists(subServerFileName) then ' load file
			set f = fs.OpenTextFile( subServerFileName , 1 )' 1 = for reading	
			if not f.atEndOfStream then
				do while not f.atEndOfStream 
					subLineCount = subLineCount + 1
					subTextLine = parseOutHtml(f.readLine)
				'	Response.Write("<br>subLineCount=" & subLineCount)
				'	Response.Write("<br>subTextLine=" & subTextLine)
					if inStr(1,subTextLine,Session("searchText"),1) > 0 then ' use '1=Performs a textual comparison.'
		'				Response.Write("<br>subTextLine=" & subTextLine)
						subTextLine = replace(subTextLine,Session("searchText"),"<font style='color:#990000;background-color:#999999;'>" & Session("searchText") & "</font>",1,-1,1) ' use '1=Performs a textual comparison.' replace to ignore capital letters
						subTextLine = "...." & subTextLine & "...."
						searchFile = searchFile & "<tr class='fontSmall'><td valign='top'>-&nbsp;</td>" & chr(10)
						searchFile = searchFile & "<td colspan='1'>Found in the " & subTitle & ": " & subTextLine & "<br><a href='../" & subFolder & "/" & subFileName & "' class='linkSmall'><img src='../images/nav_dot.gif' width='8' height='14' border='0'>&nbsp;View " & subTitle & "</a><br>&nbsp;</td></tr>" & chr(10)
					end if
					
					if inStr(1,subFileName,Session("searchText"),1) > 0 then ' use '1=Performs a textual comparison.'
		'				Response.Write("<br>subTextLine=" & subTextLine)
						subTextLine = replace(subFileName,Session("searchText"),"<font style='color:#990000;background-color:#999999;'>" & Session("searchText") & "</font>",1,-1,1) ' use '1=Performs a textual comparison.' replace to ignore capital letters
						searchFile = searchFile & "<tr class='fontSmall'><td valign='top'>-&nbsp;</td>" & chr(10)
						searchFile = searchFile & "<td colspan='1'>Found in the " & subTitle & " filename: " & subTextLine & "<br><a href='../" & subFolder & "/" & subFileName & "' class='linkSmall'><img src='../images/nav_dot.gif' width='8' height='14' border='0'>&nbsp;View " & subTitle & "</a><br>&nbsp;</td></tr>" & chr(10)
					end if			
				loop
			end if
			set f = nothing			
		end if		
'		Response.Write("<br>subSQLsearch=" & subSQLsearch)		
	end function
	
	function searchDbField(subDbConn,subTableName,subColumnName,subFieldName,subUrl) ' database, table, column
		subRCount = 0
		subData = ""
		searchDbField = ""
		subDbText = ""
		subDbID = 0
'		subSQLsearch = "SELECT " & subTableName & ".ID, " & subTableName & "." & subColumnName & " FROM " & subTableName & " WHERE " & subTableName & "." & subColumnName & " LIKE ""%" & lCase(Session("searchText")) & "%"""
		subSQLsearch = "SELECT " & subTableName & ".ID, " & subTableName & "." & subColumnName & " FROM " & subTableName & " WHERE " & subTableName & "." & subColumnName & " LIKE ""%" & Session("searchText") & "%"""
'		Response.Write("<br>subSQLsearch=" & subSQLsearch)
		rsDB.open subSQLsearch,subDbConn,1,1
		if not rsDB.bof and not rsDB.eof then ' record found
			do while not rsDB.eof
				subRCount = subRCount + 1
				if subRCount = 20 then
					subData = subData & "<tr class='fontSmall'><td valign='top'>-&nbsp;</td><td colspan='1'>More " & subFieldName & " matches......<br>&nbsp;</td></tr>" & chr(10)
					exit do
				end if
				
'				subRCount = rsDB.recordcount
				subDbText = rsDB(subColumnName)
				
				if subDbText = "" or isNull(subDbText) then ' no subDbText
					subDbText = ""
					else
						if len(subDbText) > 1000 then subDbText = trimText(subDbText,Session("searchText"))
		
'						Response.Write("<br>Session(lCaseSearchText=" & lCase(Session("searchText")))
'						Response.Write("<br>subDbText=" & subDbText)
						Response.Flush
				
						
'						if rsDB("ID") = 0 or rsDB("ID") = "" or isNull(rsDB("ID")) then exit function
						
						subDbText = replace(subDbText,Session("searchText"),"<font style='color:#990000;background-color:#999999;'>" & Session("searchText") & "</font>",1,-1,1) ' use '1=Performs a textual comparison.' replace to ignore capital letters
						subData = subData & "<tr class='fontSmall'><td valign='top'>-&nbsp;</td>" & chr(10)
						subData = subData & "<td colspan='1'>Found in the " & subFieldName & ": " & subDbText & "<br><a href='" & subUrl & rsDB("ID") & "' class='linkSmall'><img src='../images/nav_dot.gif' width='8' height='14' border='0'>&nbsp;View entry #" & rsDB("ID") & "</a><br>&nbsp;</td></tr>" & chr(10)
			
					'	subDbTextPos = inStr(lCase(subDbText),lCase(Session("searchText")))
					'	Response.Write("<br>subDbTextPos=" & subDbTextPos)
					'	if subDbTextPos = 1 then subDbTextPos = 2 ' trick system if search phrase is the first item in the data field
					'	subDbText = left(subDbText,subDbTextPos-1) & "<font style='font-color:#999999;'>" & subFieldName & mid(subDbText,subDbTextPos + len(subFieldName))
					
				end if				
			rsDB.MoveNext
			loop			
		end if		
		rsDB.close		
		searchDbField = subData		
	end function
	
	function trimText(subTrimText,subSearchText)
		subPos1 = inStr(1,subTrimText,subSearchText,1) ' use '1=Performs a textual comparison.'
	'	subPos2 = inStrRev(subData,subSearchText,1) ' use '1=Performs a textual comparison.'
	'	if subPos1 = subPos2 then ' only one instance found
			if subPos1 < 100 then ' phrase at start of block
				trimText = left(subTrimText,1000)
				else ' phrase in middle of block
					trimText = mid(subTrimText,subPos1-100,1000)
			end if
			trimText = "...." & trimText & "...."
				
	'		else ' more than one instance
				
	'	end if
	end function
	

			
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 220px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 220px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

<script language="JavaScript">
<!--
	var button_go = new Image(); button_go.src = '../images/system/button_go.gif';
	var button_go_hover = new Image(); button_go_hover.src = '../images/system/button_go_hover.gif';			
//-->
</script>

</head>

<body onLoad='document.kbSearch.searchText.focus();' background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width="320"><img src="../images/spacer.gif" width="320" height="1"></td>
    <td width="<%=tableWidth-320-20%>"><img src="../images/spacer.gif" width="<%=tableWidth-320-20%>" height="1"></td>
    <td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageIconHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colspan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <!--
  <form method="post" action="../kb/menu_search.asp?search=yes" name="kbSearch" target="main">-->
  <form method="post" action="../kb/menu_search.asp?search=yes" name="kbSearch">
  <!--<input type="hidden" name="searchField" value="all">-->
  <tr>
	<td height='26' valign="bottom" align='right'><font class="fontLarge">Search the Knowledge Base for:</font>&nbsp;</td>
	<td colspan='<%=colspan-1%>' valign="bottom"><input type='text' class='editFormTextFormat' width='30' name='searchText' value='<%=Session("searchText")%>'>&nbsp;<a href='javascript:document.kbSearch.submit();' onMouseOut='goButton1.src=button_go.src' onMouseOver='goButton1.src=button_go_hover.src'><img name='goButton1' src='../images/system/button_go.gif' width='20' height='15' border='0'></a></td>
  </tr>
  <tr>
	<td height='26' valign="bottom" align='right'>Select a section of the knowledge base to search:&nbsp;</td>
	<td colspan='<%=colspan-1%>' valign="bottom">
	  <select name='searchField' class='editFormSelectFieldFormat'>
		<option value='all' <%if Session("searchField") = "all" then Response.Write(" selected")%>>- Search all sections of the KB</option>
		<option value='faq' <%if Session("searchField") = "faq" then Response.Write(" selected")%>>Frequently asked questions</option>
		<option value='glossary' <%if Session("searchField") = "glossary" then Response.Write(" selected")%>>Glossary of terms</option>
		<option value='docs' <%if Session("searchField") = "docs" then Response.Write(" selected")%>>ASI Documents</option>
		<option value='setup' <%if Session("searchField") = "setup" then Response.Write(" selected")%>>ASI website setup document</option>
	<!--<option value='codes' <%if Session("searchField") = "codes" then Response.Write(" selected")%>>ASI codes and conventions</option>-->
		<option value='history' <%if Session("searchField") = "history" then Response.Write(" selected")%>>Update history</option>
	  </select></td>
  </tr>
  <tr>
	<td height='26' valign="bottom" align='right'>Search the actual text of all documents:&nbsp;</td>
	<td colspan='<%=colspan-1%>' valign="bottom"><input type='checkbox' value='true' name='searchDocuments'<%if searchDocuments then Response.Write(" checked")%>>Yes.  This takes additional time</td>
  </tr>
  </form>
  
  <tr>
    <td colspan='<%=colspan%>'>
      <!--
      <br><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2">
      -->
<%
	if searchHtml <> "" then
		if Session("searchField") <> "bad" then Response.Write("&nbsp;<br><img src='../images/system/icon_check.gif' width='18' height='18'>&nbsp;<b>Here are the search results for '" & Session("searchText") & "':</b><br>&nbsp;<br>")
		
		Response.Write(searchHtml)
	end if
	
	set fs = nothing
	set rsDB = nothing
%>
	</td>
  </tr>
</table>
</center></div>
  
<div align='center'><center>
<table class='tableStyle2a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
    <td width="<%=tableWidth-20%>"><img src="../images/spacer.gif" width="<%=tableWidth-20%>" height="1"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;<br><b>Other Knowledge Base links:</b></td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../kb/faq.asp" class="linkMed">Frequently Asked Questions (FAQ's)</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../kb/glossary.asp" class="linkMed">Glossary</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../kb/codes_menu.asp" class="linkMed">ASI Conventions and Codes</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../kb/documents.asp" class="linkMed">ASI Documents</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../kb/history.asp" class="linkMed">Upgrade History</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../documents/website_setup.asp" class="linkMed">Website Setup and Critical Recovery</a></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
