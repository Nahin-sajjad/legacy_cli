<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

%>
	
<!--#include virtual='/ssi/dbconn.asp'-->
	
<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->
	
<!--#include virtual='/ssi/display_style_scores.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "Database Composite"
	pageMultiple = "Database Composites"
	frameName = "composites_db"
	tableWidth = 600
	colspan = 2

	pageTitle = "Database Composite"
	basePageTitle = "<a href='../kb/menu_composites.asp' class='linkHeading'>Composites:</a>&nbsp;"
	
	compositeID = Request.QueryString("compositeID")
'	if not isNumeric(compositeID) then Response.Redirect("composites_db_edit.asp")
'	compositeID = cInt(compositeID)
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	function parseVal(fieldVal)
		buildPart = ""
		if not isNull(fieldVal) then
			separate = Instr(fieldVal,"!") ' Sample fieldVal = "1!Males"
			if separate > 1 then
				parseVal = int(left(fieldVal,separate-1)) ' set value
				buildPart = right(fieldVal,(len(fieldVal)-separate))' text for build description
				else
					parseVal = 0
			end if
		end if
	end function
	
	dim demog(44,3) ' 0-field name : 1-field value : 3-field name for build text
	demog(1,0) = "sex" ' fields 1 - 21 all radio or drop down
	demog(2,0) = "citizenship"
	demog(3,0) = "race"
	demog(4,0) = "marital_status"
	demog(5,0) = "children"
	demog(6,0) = "completed_education"
	demog(7,0) = "highest_degree"
	demog(8,0) = "degree_field"
	demog(9,0) = "MAJOR2" ' added 8/13/1
	demog(10,0) = "student_status"
	demog(11,0) = "work_history"
	demog(12,0) = "employed_full_time"
	demog(13,0) = "retired"
	demog(14,0) = "employed_part_time"
	demog(15,0) = "homemaker_part_time"
	demog(16,0) = "unemployed"
	demog(17,0) = "homemaker_full_time"
	demog(18,0) = "volunteer"
	demog(19,0) = "level_within_work" '19 radio button replaced by multi select fields 39-44
	demog(20,0) = "employer_type"

	demog(22,0) = "age"' numeric fields
	demog(23,0) = "age2"
	demog(24,0) = "part_time"
	demog(25,0) = "full_time"
	demog(26,0) = "years_at_present"
	demog(27,0) = "current_occupation" '  soc code - added 3/23/1
	demog(28,0) = "naicsCode" '  sic code - added 3/23/1

	demog(24,3) = "worked part-time"' descriptions for numeric fields
	demog(25,3) = "worked full-time"
	demog(26,3) = "at present organizational level"
	
	demog(27,3) = "SOC# "
	demog(28,3) = "NAICS# "

	demog(33,0) = "race1" ' added 3/12/2003 : race category split to allow multi select
	demog(34,0) = "race2"
	demog(35,0) = "race3"
	demog(36,0) = "race4"
	demog(37,0) = "race5"
	demog(38,0) = "race6"
	
	demog(39,0) = "levelWithinUM" ' level-within category split to allow multi select
	demog(40,0) = "levelWithinMM"
	demog(41,0) = "levelWithinFLS"
	demog(42,0) = "levelWithinPNS"
	demog(43,0) = "levelWithinSC"
	demog(44,0) = "levelWithinOther"
	
'	+++++++++  Retreive form field values
	dateAdded = Request.Form("dateAdded")
	dateUpdated = Request.Form("dateUpdated")
	title = checkNull(Request.Form("title"),200)
	groupCode = checkNull(Request.Form("groupCode"),4)
	groupCode = checkNull(groupCode,"int")
'	lblVersion = Request.Form("lblVersion") ' Always 13C
			
	buildLblVersion = checkNull(Request.Form("buildLblVersion"),10)
	if isNull(buildLblVersion) then buildLblVersion = "13R" ' ASI's
	groupRange0 = checkNull(Request.Form("groupRange0"),"t/f")
	groupRange1 = checkNull(Request.Form("groupRange1"),"t/f")
	groupRange2 = checkNull(Request.Form("groupRange2"),"t/f")
	groupRange3 = checkNull(Request.Form("groupRange3"),"t/f")
	groupRange4 = checkNull(Request.Form("groupRange4"),"t/f")
	
	rangeGroupSingle = checkNull(Request.Form("rangeGroupSingle"),4)
	rangeGroupSingle = checkNull(rangeGroupSingle,"int")
	if not isNull(rangeGroupSingle) and rangeGroupSingle > 9999 then rangeGroupSingle = null
	if isNull(rangeGroupSingle) and not groupRange1 and not groupRange2 and not groupRange3 and not groupRange4 then
		groupRange1 = true
		groupRange2 = false
		groupRange3 = false
		groupRange4 = false
		groupRange0 = false
	end if

	rangeInventoryList = checkNull(Request.Form("rangeInventoryList"),"memo")
	if not isNull(rangeInventoryList) then inventoryArray = split(rangeInventoryList,",")
	
	rangeGroupList = checkNull(Request.Form("rangeGroupList"),"memo")
	if not isNull(rangeGroupList) then groupArray = split(rangeGroupList,",")
	
	for c = 1 to 20 ' drop down or radio form fields
		fieldValue = Request.Form(demog(c,0))
		if fieldValue = "" then fieldValue = null
		demog(c,1) = fieldValue
	next
	
	for c = 22 to 28 ' numeric fields
		fieldValue = Request.Form(demog(c,0))
		if fieldValue = "" or not isNumeric(fieldValue) then fieldValue = null
		if fieldValue = "0" then fieldValue = null
		if not isNull(fieldValue) then
			fieldValue = replace(fieldValue,",",";")' replace ,
			fieldValue = replace(fieldValue,chr(34),";")' replace "
			fieldValue = replace(fieldValue,chr(39),";")' replace '
		end if
		demog(c,1) = fieldValue
	next
	
	for c = 33 to 38 ' race
		fieldValue = Request.Form(demog(c,0))
		if fieldValue = "" then fieldValue = null
		demog(c,1) = fieldValue
	next
	
	for c = 39 to 44 ' level-within category split to allow multi select
		fieldValue = Request.Form(demog(c,0))
		if isNull(Request.Form(demog(c,0))) or fieldValue = "" or fieldValue < 1 or not isNumeric(Request.Form(demog(c,0))) then fieldValue = 0
		demog(c,1) = fieldValue
	next
	
	SOC_text = checkNull(Request.Form("codeTextF27"),50)
	NAICS_text = checkNull(Request.Form("codeTextF28"),50)
			
'	+++++++++  Create SQL statement used to select criteria
	buildText = ""
'	andSql = " AND lblVersion='13R' AND "
	andSql = " AND lblVersion='" & buildLblVersion & "' AND "
'	andSql = " AND "
	
'	Add inventory range to andSql
'	if not isNull(rangeGroupSingle) then ' Use a single group
	if groupRange0 then ' Use a single group
		rangeSQL = "groupCode=" & rangeGroupSingle & " AND "
		buildText = "Group " & rangeGroupSingle & " | "
		if not isNull(rangeInventoryList) then ' use selected records from the group
			recordListCount = uBound(inventoryArray)
'			Response.Write("<br>rangeInventoryList=" & rangeInventoryList)
'			Response.Write("<br>recordListCount=" & recordListCount)
			rangeSQL = "("
			for c = 0 to recordListCount
				if inventoryArray(c) <> "" and isNumeric(inventoryArray(c)) then
					rangeSQL = rangeSQL & "contact.ID=" & inventoryArray(c) & " OR "
				end if
			next
			rangeSQL = rangeSQL & "contact.ID=-1) AND "
			buildText = buildText & recordListCount & " records | "
			groupRange1 = false
			groupRange2 = false
			groupRange3 = false
			groupRange4 = false
			groupRange0 = true
		end if
	end if
	
'	Add group range to andSql
'	if not isNull(rangeGroupList) then ' Use  multiple groups
	if groupRange4 then ' Use multiple groups
		buildText = "Groups " & rangeGroupList & " | "
		if not isNull(rangeGroupList) then ' use selected records from the group
			recordListCount = uBound(groupArray)
'			Response.Write("<br>rangeGroupList=" & rangeGroupList)
'			Response.Write("<br>recordListCount=" & recordListCount)
			rangeSQL = "("
			for c = 0 to recordListCount
				if groupArray(c) <> "" and isNumeric(groupArray(c)) then
					rangeSQL = rangeSQL & "groupCode=" & groupArray(c) & " OR "
				end if
			next
			if right(rangeSQL,4) = " OR " then rangeSQL = left(rangeSQL,len(rangeSQL)-4) & ") AND " ' parse off extra " OR "
			buildText = buildText & recordListCount & " records | "
			groupRange1 = false
			groupRange2 = false
			groupRange3 = false
			groupRange4 = true
			groupRange0 = false
		end if
	end if
		
'	if isNull(rangeGroupSingle) and isNull(rangeGroupSingle) then
	if groupRange1 or groupRange2 or groupRange3 then
'		Look for a single range to be checked			
		if groupRange1 then
			rangeSQL = "(groupCode>0 AND groupCode<9000) AND "
			buildText = "Groups 1 to 8999"
		end if
		if groupRange2 then
			rangeSQL = "(groupCode>8999 AND groupCode<9999) AND "
			buildText = "Groups 9000 to 9998"
		end if
		if groupRange3 then
			rangeSQL = "(groupCode=9999) AND "
			buildText = "Group 9999"
		end if
'		Look for two ranges to be checked
		if groupRange1 and groupRange2 then
			rangeSQL = "(groupCode>0 AND groupCode<9999) AND "
			buildText = "Groups 1 to 9998"
		end if
		if groupRange2 and groupRange3 then
			rangeSQL = "(groupCode>8999 AND groupCode<10000) AND "
			buildText = "Groups 9000 to 9999"
		end if
		if groupRange1 and groupRange3 then
			rangeSQL = "((groupCode>0 AND groupCode<9000) OR groupCode=9999) AND "
			buildText = "Groups 1 to 8999 and group 9999"
		end if
'		Look for all ranges to be checked			
		if groupRange1 and groupRange2 and groupRange3 then
			rangeSQL = "(groupCode>0 AND groupCode<10000) AND "
			buildText = "Groups 1 to 9999"
		end if
			
	end if
	
	andSql = andSql & rangeSQL

	if buildLblVersion = "13O" then
		buildText = buildText & " (13O) | "
	elseif buildLblVersion = "13AO" then
		buildText = buildText & " (13AO) | "
	elseif buildLblVersion = "13AR" then
		buildText = buildText & " (13AR) | "
	else
		buildLblVersion = "13R"
		buildText = buildText & " (13R) | "
	end if
	
'	Add other criteria to andSql	
	buildPart = "" ' global var used in parseVal()
	
	if not isNull(demog(1,1)) then ' sex
		andSql = andSql & "(" & demog(1,0) & "=" & parseVal(demog(1,1)) & ") AND "
		buildText = buildText & buildPart & ", "
	end if
	
	if not isNull(demog(2,1)) then ' citizenship
		andSql = andSql & " (citizenship=" & parseVal(demog(2,1)) & ") AND "
		buildText = buildText & "Citizenship " & buildPart & ", "
	end if
	
	for c = 3 to 18 'was 3 to 20 but removing 19 for multi-select 39-44
		if not isNull(demog(c,1)) then
			andSql = andSql & "(" & demog(c,0) & "=" & parseVal(demog(c,1)) & ") AND "
			buildText = buildText & buildPart & ", "
		end if
	next
	
	for c = 20 to 20 'skipping 19 level-within-work
		if not isNull(demog(c,1)) then
			andSql = andSql & "(" & demog(c,0) & "=" & parseVal(demog(c,1)) & ") AND "
			buildText = buildText & buildPart & ", "
		end if
	next
	
	for c = 33 to 38 ' race
		if not isNull(demog(c,1)) then
			andSql = andSql & "(" & demog(c,0) & "=1 ) AND "
			buildText = buildText & demog(c,1) & ", "
		end if
	next
	
	lwSQL = ""
	buildTextLW = ""
	for c = 39 to 44 ' multi-select level-within
		if isNull(demog(c,1)) or demog(c,1)="" or demog(c,1) < 1 or not isNumeric(demog(c,1)) then fieldValue=0 else fieldValue=1
		if fieldValue=1 then
			lwSQL = lwSQL & "(" & demog(c,0) & "=1 ) OR "
			select case demog(c,1) 'level-within-work desc
				case 1: buildPart = "Upper Management"
				case 2: buildPart = "Middle Management"
				case 3: buildPart = "First-Line Supervisory"
				case 4: buildPart = "Professional Non-Supervisory"
				case 7: buildPart = "Secretarial / Clerical"
				case 8: buildPart = "Other Work Level"
			end select
			buildTextLW = buildTextLW & buildPart & " or "
		end if
	next
	if lwSQL <> "" then
		lwSQL = left(lwSQL,len(lwSQL)-4) 'remove trailing OR
		andSql = andSql & " (" & lwSQL & ") AND "
		
		buildTextLW = left(buildTextLW,len(buildTextLW)-4) 'remove trailing OR
		buildText = buildText & "(" & buildTextLW & ")" & ", "
	end if
	
	age1 = demog(22,1)
	age2 = demog(23,1)
	if not isNull(age1) then ' age entered
		if not isNull(age2) then ' age 2 entered
			if age2 < age1 then ' switch
				tempAge = age1
				age1 = age2
				age2 = tempAge
			end if
			andSql = andSql & " (age >=" & age1 & " AND age<=" & age2 & ") AND "
			buildText = buildText & "Ages " & age1 & " through " & age2 & ", "
			else' no age 2 entered
				andSql = andSql & " (age >=" & age1 & ") AND "
				buildText = buildText & "Age " & age1 & ", "
		end if
	end if
	
	for c = 24 to 28
		if not isNull(demog(c,1)) then
			andSql = andSql & "(" & demog(c,0) & "=" & demog(c,1) & ") AND "
			if c < 27 then
				buildText = buildText & demog(c,3) & " " & demog(c,1) & " years, "
				else
					buildText = buildText & demog(c,3) & " " & demog(c,1) & " (" & Request.Form("codeTextF" & c) & "), "
			end if
		end if
	next
	
	if right(buildText,2) = ", " then buildText = left(buildText,len(buildText)-2) ' parse off extra ,

'	Response.Write("<br>andSql=" & andSql)
'	Response.Flush
	
	if right(andSql,5) = " AND " then ' build criteria entered
		andSql = left(andSql,len(andSql)-5) ' parse off extra " AND "

		subSql = getCompositeSql(andSql,0) ' gc=0 for custom build. ' ssi/display_style_scores
'		Response.Write("<br>subSql=" & subSql) :response.end
'		Response.Flush
		
		rCount = 0
'		+++++++++  issue SQL statement and get records from db
		rsDB.Open subSql,instConn,1,3
		if not rsDB.BOF and not rsDB.EOF then ' record found
			rCount = rsDB("rCount") ' count(demog.ID) AS rCount
									
			call getScores()'../ssi/display_style_scores.asp
			scores(1,0) = formatNumber(scores(1,0),2) ' cMean
					
			avgAge = roundOne(rsDB("avgAge"))
			avgEdu = roundOne(rsDB("avgEdu"))
						
	'		SDev = square root of[ (sum of Xsquared -((sum of X)*(sum of X)/N))/ (N-1)) ]
			showSD = true
			sdAge = roundOne(rsDB("sdAge"))
			sdEdu = roundOne(rsDB("sdEdu"))
						
			for c = 1 to 9 ' set 2nd number display to standard deviation scores
				scores(2,c) = roundOne(rsDB("sdStyle" & c))
			next
			scores(2,0) = 0
			if isNumeric(rsDB("sdcMean")) then scores(2,0) = formatNumber(rsDB("sdcMean"),2) ' cMean
 
			rsDB.Close
			
			else
				rsDB.Close
		'		call noRecords(ID & "C")
		end if

'		++++++++++++  create new record if needed
     	if compositeID = 0 then
			rsDB.CursorLocation = 3
			rsDB.Open "composites.composites",comConn,1,3
			rsDB.AddNew
			rsDB("dateAdded") = date()
			rsDB("activeRecord") = BoolToInt(true)
			rsDB("lblVersion") = "13C"
			rsDB.Update
			compositeID = rsDB("compositeID")
			rsDB.Close
			
			rsDB.Open "composites.demog",comConn,1,3
			rsDB.AddNew
			fillDefaultValueTinyInt(rsDB)
			rsDB("compositeID") = compositeID
			rsDB.Update
			rsDB.Close
			
'			A stanDev table is still used for db composites
'			This is so the build SQL does not need to be re-created to access stanDev info
			rsDB.Open "composites.stanDev",comConn,1,3
			rsDB.AddNew
			rsDB("compositeID") = compositeID
			rsDB.Update
			rsDB.Close
		end if

'		+++++	Save data to db
		SQL = "SELECT composites.* FROM composites.composites WHERE composites.compositeID=" & compositeID
		rsDB.Open SQL,comConn,1,3
		if not rsDB.BOF and not rsDB.EOF then ' found			
			rsDB("dateUpdated") = date()
			rsDB("title") = title
			rsDB("groupCode") = groupCode		

			rsDB("comCount") = rCount' composites table
			rsDB("avgAge") = avgAge
			rsDB("avgEdu") = avgEdu
			if buildText = "" then buildText = null
			rsDB("buildText") = buildText
			for c = 1 to 9
				rsDB("style" & c) = scores(1,c)

			next
			rsDB("cMean") = scores(1,0) ' cMean


			
			rsDB.Update
		end if
		rsDB.Close

	SQL = "SELECT demog.* FROM composites.demog  WHERE demog.compositeID=" & compositeID
		rsDB.Open SQL,comConn,1,3
		if not rsDB.BOF and not rsDB.EOF then ' found			
			
			rsDB("buildLblVersion") = buildLblVersion
			rsDB("groupRange1") = BoolToInt(groupRange1)
			rsDB("groupRange2") = BoolToInt(groupRange2)
			rsDB("groupRange3") = BoolToInt(groupRange3)
			rsDB("rangeGroupSingle") = rangeGroupSingle
'			rangeInventoryList stored in its own table after rsDB.close
'			rangeGroupList stored in its own table after rsDB.close
                      	


			for c = 1 to 18 ' demog table - skipping level-within 19
'				Response.Write( c & ")" & demog(c,0) & " : " & demog(c,1) & "<br>")
				rsDB( demog(c,0) ) = parseVal(demog(c,1))
			next

			for c = 20 to 20 ' demog table - skipping level-within 19
'				Response.Write( c & ")" & demog(c,0) & " : " & demog(c,1) & "<br>")
				rsDB( demog(c,0) ) = parseVal(demog(c,1))
			next
			
			for c = 22 to 28
'				Response.Write( c & ")" & demog(c,0) & " : " & demog(c,1) & "<br>")
				rsDB( demog(c,0) ) = demog(c,1)
			next
			
			for c = 33 to 38 'race
'				Response.Write( c & ")" & demog(c,0) & " : " & demog(c,1) & "<br>")
				if not isNull(demog(c,1)) then
					rsDB( demog(c,0) ) = BoolToInt(true)
					else
						rsDB( demog(c,0) ) = BoolToInt(false)
				end if
			next
			
			for c = 39 to 44 'level-within
'				Response.Write( c & ")" & demog(c,0) & " : " & demog(c,1) & "<br>")
				if isNull(demog(c,1)) or demog(c,1)="" or demog(c,1) < 1 or not isNumeric(demog(c,1)) then fieldValue=0 else fieldValue=1
				if fieldValue=1 then
					rsDB( demog(c,0) ) = BoolToInt(true)
				else
					rsDB( demog(c,0) ) = BoolToInt(false)
				end if
			next
			
			if SOC_text = "" then SOC_text = null
			rsDB("SOC_text") = SOC_text
			if NAICS_text = "" then NAICS_text = null
			rsDB("NAICS_text") = NAICS_text
			
			rsDB.Update
		end if
		rsDB.Close

	SQL = "SELECT stanDev.* FROM composites.stanDev WHERE stanDev.compositeID=" & compositeID
		rsDB.Open SQL,comConn,1,3
		if not rsDB.BOF and not rsDB.EOF then ' found			
		

		
			rsDB("sdAge") = sdAge
			rsDB("sdEdu") = sdEdu
		
			for c = 1 to 9
			
				rsDB("sdStyle" & c) = scores(2,c)' standard dev
			next
		
			rsDB("sdcMean") = scores(2,0)' sdcMean

		
			rsDB.Update
		end if
		rsDB.Close

'		rangeInventoryList stored in their own table
		rangeInventoryList = checkNull(rangeInventoryList,"memo")
		if isNull(rangeInventoryList) then
			rsDB.Open "DELETE FROM composites.rangeInventoryListOnly WHERE compositeID=" & compositeID, comConn, 1, 3
			else
				rsDB.Open "SELECT rangeInventoryListOnly.compositeID FROM composites.composites.rangeInventoryListOnly WHERE compositeID=" & compositeID, comConn, 1, 1
				if rsDB.BOF and rsDB.EOF then ' no record yet
					rsDB.close
					rsDB.Open "rangeInventoryListOnly", comConn, 1, 3
					rsDB.addNew
					rsDB("compositeID") = compositeID
					rsDB.Update
				end if
				rsDB.close
				rsDB.Open "UPDATE composites.rangeInventoryListOnly SET rangeInventoryList='" & rangeInventoryList & "' WHERE compositeID=" & compositeID, comConn, 1, 3
		end if

'		rangeGroupList stored in their own table
		rangeGroupList = checkNull(rangeGroupList,"memo")
		if isNull(rangeGroupList) then
			rsDB.Open "DELETE FROM composites.rangeGroupListOnly WHERE compositeID=" & compositeID, comConn, 1, 3
			else
				rsDB.Open "SELECT rangeGroupListOnly.compositeID FROM composites.rangeGroupListOnly WHERE compositeID=" & compositeID, comConn, 1, 1
				if rsDB.BOF and rsDB.EOF then ' no record yet
					rsDB.close
					rsDB.Open "composites.rangeGroupListOnly", comConn, 1, 3
					rsDB.addNew
					rsDB("compositeID") = compositeID
					rsDB.Update
				end if
				rsDB.close
				rsDB.Open "UPDATE composites.rangeGroupListOnly SET rangeGroupList='" & rangeGroupList & "' WHERE compositeID=" & compositeID, comConn, 1, 3
		end if
	
		Set rsDB = Nothing	
		
		Response.Redirect(frameName & "_edit.asp?compositeID=" & compositeID)
	end if

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table border='0' class='fontMed' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr>
    <td width="60"><img src='../images/spacer.gif' width="60" height='1'></td><!--  -->
	<td width="<%=tableWidth-60%>"><img src='../images/spacer.gif' width="<%=tableWidth-60%>" height='1'></td><!--  -->
  </tr>
  <tr>
	<td colspan='<%=colSpan%>' valign='bottom'><font class='fontHeading'><%=pageTitle%> Build Error</font><br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'><br>&nbsp;</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>' align='center'>There has been an error in your criteria selection.<br>&nbsp;Use the <a href='javascript:history.back()' class='linkMed'>Back</a> button in your browser and review the criteria.</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
