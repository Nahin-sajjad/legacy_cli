<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<!--#include virtual='/ssi/display_style_scores.asp'-->
	
<!--#include virtual='/ssi/asi_record_display.asp'-->

<!--#include virtual='/ssi/graph.asp'-->

<%		
'	+++++	Define page vars
	pageSingle = "ASSET"
	frameName = "asset_comparison"
	tableWidth = 600
	colspan = 2
	
	pageTitle = "ASSET analysis and comparison ranking"

	ID = Request.QueryString("ID")' asset record ID
	if right(ID,2) = "PA" or right(ID,2) = "TA" or right(ID,1) = "A" then
		nID=ID
		if right(nID,2)="TA" then nID=left(nID,(len(nID)-2))
		if right(nID,2)="PA" then nID=left(nID,(len(nID)-2))
		if right(nID,1)="A" then nID=left(nID,(len(nID)-1))
	end if
	if not isNumeric(nID) or nID = "" then Response.Redirect("account_admin.asp")
	PGRAPH = Request.QueryString("PGRAPH") '99=From PHP -> createPolarGraph.PHP
	PGRAPH = 99 'JWTEMP
	
	compGroupCode = Request.QueryString("compGroupCode")
	if not isNumeric(compGroupCode) or compGroupCode = "" then compGroupCode = 0 ' new comparison
	if compGroupCode > 0 then listRanking = true
		
'	set up sort for SQL SELECT
	sortBy = Request.form("sortBy")' check to see if submited thru searchForm first
	if sortBy = "" then sortBy = Request.QueryString("sortBy")' check for a sort by re-direct

	lowHigh = Request.form("lowHigh")
	if lowHigh = "" then lowHigh = Request.QueryString("lowHigh")' check for a sort by re-direct
	if lowHigh = "" then lowHigh = "true"
	select case lowHigh
		case "true"
			sortOrder = "ASC"
		case "false"
			sortOrder = "DESC"
	end select
	
	select case sortBy
		case "ID"
			orderBy = " ORDER BY contact.ID " & sortOrder
		case "date"
			orderBy = " ORDER BY lblDate " & sortOrder
		case "sex"
			orderBy = " ORDER BY sex " & sortOrder & ", age DESC"
		case "age"
			orderBy = " ORDER BY age " & sortOrder
		case "edu"
			orderBy = " ORDER BY completed_education " & sortOrder
		case "lastName"
			orderBy = " ORDER BY lastName " & sortOrder
		case "cMean"
			orderBy = " ORDER BY cMean " & sortOrder
		case "intrinsic"
			orderBy = " ORDER BY style1 " & sortOrder
		case "competitive"
			orderBy = " ORDER BY style2 " & sortOrder
		case "power"
			orderBy = " ORDER BY style3 " & sortOrder
		case "personal"
			orderBy = " ORDER BY style4 " & sortOrder
		case "social"
			orderBy = " ORDER BY style5 " & sortOrder
		case "entrusting"
			orderBy = " ORDER BY style6 " & sortOrder
		case "collaborative"
			orderBy = " ORDER BY style7 " & sortOrder
		case "contributory"
			orderBy = " ORDER BY style8 " & sortOrder
		case "vicarious"
			orderBy = " ORDER BY style9 " & sortOrder
		case else
			orderBy = " ORDER BY assetRank"	
	end select
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")

'	++++++++  get asset info
	SQL = "SELECT contact.groupCode, contact.firstName, contact.lastName ,contact.lblDate ,contact.assetTitle, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean FROM (asset.contact LEFT JOIN asset.userInfo ON contact.ID=userInfo.ID) WHERE contact.ID = " & nID
	rsDB.Open SQL, assetConn,0,1
	if not rsDB.BOF and not rsDB.EOF then' record found - set fields
		groupCode = rsDB("groupCode")'	contact table
		lblDate = rsDB("lblDate")
		firstName = rsDB("firstName")
		lastName = rsDB("lastName")
		assetTitle = rsDB("assetTitle")		
			
		call getScores() ' userInfo table	'../ssi/display_style_scores.asp
			
		else ' no record found - error
			rsDB.Close
			Set rsDB = Nothing
			Response.Redirect("account_admin.asp")
	end if'	if not rsDB.BOF and not rsDB.EOF
	rsDB.Close

'	++++++++  set group code for comparison, and demand count
	if Request.QueryString("task") = "createComparison" or Request.QueryString("task") = "buildComposite" then
		listRanking = true
		
		compGroupCode = Request.Form("compGroupCode")
		if not isNumeric(compGroupCode) then Response.Redirect("asset_comparison.asp?ID=" & ID & "&errorCode=1")
		if compGroupCode < 1 or compGroupCode > 9999 then Response.Redirect("asset_comparison.asp?ID=" & ID & "&errorCode=1")
		
		compDemandCount = Request.Form("compDemandCount")' number of styles to use for comparison ranking
		if not isNumeric(compDemandCount) then Response.Redirect("asset_comparison.asp?ID=" & ID & "&errorCode=2")
		if compDemandCount < 1 or compDemandCount > 9 then Response.Redirect("asset_comparison.asp?ID=" & ID & "&errorCode=2")
		
		compLblVer = Request.Form("compLblVer")
'		if compLblVer = "13R" or compLblVer = "13O" or compLblVer = "13AR" or compLblVer = "13AO" then
		if compLblVer = "13R" or compLblVer = "13O" then
			'nothing
			else
				Response.Redirect("asset_comparison.asp?ID=" & ID & "&errorCode=3")
		end if
	
		else
			if compGroupCode = 0 then ' new comparison - set defaults
				compGroupCode = groupCode
				compDemandCount = 4
				else ' existing comparison - retrieve info
					SQL = "SELECT compLblVer, compDemandCount FROM assetInfo WHERE compGroupCode = " & compGroupCode
					rsDB.Open SQL,logConn,0,1
					if not rsDB.BOF and not rsDB.EOF then ' record found
						compLblVer = rsDB("compLblVer")
						compDemandCount = rsDB("compDemandCount")
						else ' no comparison record found - error
							rsDB.Close
							Set rsDB = Nothing
							Response.Redirect("account_admin.asp")
					end if
					rsDB.Close
			end if ' compGroupCode = 0
	end if

'	Response.Write("<br>compLblVer=" & compLblVer )
'	Response.Write("<br>compDemandCount=" & compDemandCount )
	
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
	
	var rebuildC_hover = new Image(); rebuildC_hover.src = '../admin/images/text_rebuild_hover.gif';
	
	function popupOverlay(comID,nID) {
		//window.open('../" & application("graphFolder") & "/graph_setup_overlay.asp?ID=' + comID + 'C&comID=' + ID + 'A','','scrollbars,resizable,height=640,width=680');
		window.open('../<%=application("graphFolder")%>/graph_setup_overlay.asp?ID=' + comID + 'C&comID=' + ID + 'A','','scrollbars,resizable,height=640,width=680');
		return;
		}
	
	function isPosInteger(inputVal) {// 9/21/2001
		var inputStr = inputVal.toString();
		if ( inputStr.length == 0 ) { return false }
		if ( isNaN(parseInt(inputStr)) ) { return false }
//		alert( 'parseInt(inputStr)=' + parseInt(inputStr) );
		return true
		}
		
	function send () { // comparison
		if (validate(document.forms[0])) {
			if ( confirm("This will find the closest matches from group " + document.forms[0].compGroupCode.value + " to the <%=assetTitle%> ASSET and may take a few minutes.  Do you want to proceed?") ) {
				document.forms[0].submit();  // Submit form
				}
			}
	    return;
	}// send

	function validate() {
		var form = document.forms[0];

	//	group code
		if ( form.compGroupCode.value < 1 || form.compGroupCode.value > 9999 || !isPosInteger(form.compGroupCode.value) ) {
			alert ("Please enter a valid group code (0001 - 9999)");
			form.compGroupCode.focus();
			form.compGroupCode.select();
			return false;
			}
		form.compGroupCode.value = parseInt(form.compGroupCode.value);

	//	Demand Count
		if ( form.compDemandCount.value < 1 || form.compDemandCount.value > 9 || !isPosInteger(form.compDemandCount.value) ) {
			alert ("Please enter a valid number of style scores to use in the comparison (1 - 9)");
			form.compDemandCount.focus();
			form.compDemandCount.select();
			return false;
			}
		form.compDemandCount.value = parseInt(form.compDemandCount.value);
		
	// compLblVer	
		if ( form.compLblVer[0].checked || form.compLblVer[1].checked ) {
			} else {
			alert ("Please choose ASI's or OASI's to run the comparison.");
			form.compLblVer[0].focus();
			return (false);
			}
			
		return true;
	}// validate

	function sortColumn( sortByField ) {
		if (document.searchForm.sortBy.value == sortByField ) {// sort by same column 
			if (document.searchForm.lowHigh.value == 'true' ) {
				document.searchForm.lowHigh.value = 'false'
				} else { document.searchForm.lowHigh.value = 'true'	}
			} else {// reset column sort to Ascending
				document.searchForm.lowHigh.value = 'true'
			}
		
		document.searchForm.sortBy.value = sortByField;
		document.searchForm.submit();
		}
		
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<form method="post" action="asset_comparison.asp?ID=<%=ID%>&task=createComparison" ID="comparisonForm" name="comparisonForm">

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td width="<%=tableWidth-350%>"><img src='../images/spacer.gif' width="<%=tableWidth-350%>" height="1"></td>
    <td width="350"><img src='../images/spacer.gif' width="350" height="1"></td>
  </tr>
  <tr>
	<%if session("adminAccess") then%>
		<td colspan="<%=colSpan%>"><font class="fontHeading">ASSET comparison analysis:&nbsp;</font><br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'><br><font><b><a href="asset_edit.asp?ID=<%=ID%>" class="linkMed">ASSET ID# <%=ID%></a>&nbsp;<a href="groups_display.asp?groupCode=<%=groupCode%>" class="linkMed">group code <%=groupCode%></a>&nbsp;:&nbsp;<%=lblDate%><br><%=assetTitle%> : <%=firstName & " " & lastName%><br></td>
	<%else%>
		<td colspan="<%=colSpan%>"><font class="fontHeading">ASSET comparison analysis:&nbsp;</font><br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'><br><font><b><a href="../tools/graph_setup.asp?ID=<%=ID%>" class="linkMed">ASSET ID# <%=ID%></a>&nbsp;<a href="../tools/group_menu.asp?gc=<%=groupCode%>" class="linkMed">group code <%=groupCode%></a>&nbsp;:&nbsp;<%=lblDate%><br><%=assetTitle%> : <%=firstName & " " & lastName%><br></td>
	<%end if%>
  </tr>
  <tr>
    <td  valign="top" class="fontLarge">&nbsp;<br>Demand scores:</td>
    <td rowspan="6" align="center" valign="top">
    <a href="../<%=application("graphFolder")%>/graph_setup.asp?ID=<%=ID%>"><%
  	if right(ID,2) = "PA" or right(ID,2) = "TA" or right(ID,1) = "A" then
  	'	if session("onWeb") then
		if PGRAPH=99 then
			graphImgTag = createPolarGraphImgTag(graphColor,graphColor,brushStyle,"medium","t")
			ljust=""
'			for c=1 to 12
'				ljust = ljust & "&nbsp;"
'			next
			response.write ljust & graphImgTag
		else
			set Image = Server.CreateObject("AspImage.Image") ' Set Image here, not in function because the AspImage object can only be created once
			graphName = createGraph(application("graphColorAsset"),application("graphColorAsset"),0,"medium") ' ssi/graph.asp, draws and saves graph then returns the graph name
			set Image = nothing
			
			imageUrl = "../" ' local web
			if session("onWeb") then imageUrl = "//" & application("domainName") & "/"
			newGraphUrl = imageUrl & "results/graphs/" & graphName
			Response.Write ("<img src='" & newGraphUrl & "' border='0'>")
		end if
			
  	'		else
  	'			Response.Write("<img src='../images/graph_mini.gif' width='344' height='280' border='0'>")
  	'	end if
  	end if' ID <> 0
  	call sortScores()'../ssi/display_style_scores.asp
		'	sort scores after drawing graph
	%></a>
	</td>   
  </tr>
  <tr>
	<td valign="top" class="formField"><ul>
	<%	for c = 1 to 9 ' show al 9 scores compDemandCount
			Response.Write("<li>" & scores(0,c) & " " & scores(1,c) & "</li>" & chr(10))
		next
	%></ul></td>

  </tr>
  <tr>
	<td  valign="top" class="formField">&nbsp;<br>Compare to group number:&nbsp;
<%		if session("adminAccess") then
			Response.Write("<input type='text' name='compGroupCode' size='4' tabindex='1' value='" & compGroupCode & "'></td>" & chr(10))
		else
		'	Response.Write("<input type='hidden' name='compGroupCode' value='" & compGroupCode & "'>" & session("groupCode") & "</td>" & chr(10))
			response.write("<select name=""compGroupCode"" class=""editFormSelectFieldFormat"">" & chr(10))
			response.write("<option value="""">- Select Group -</option>" & chr(10))
			'add nonbinary 01172020
			SQL = "SELECT info.logID, info.activeRecord, info.groupCode, info.groupName, info.dateClosed, infoInfo.asiUsers, infoInfo.oasiUsers, infoInfo.assetUsers, infoInfo.aspAsiUsers, infoInfo.aspOasiUsers, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountN, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.aspAsiCount, infoInfo.aspAsiCountM, infoInfo.aspAsiCountF, infoInfo.aspAsiCountU, infoInfo.aspOasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE ID=" & session("memberID") & " ORDER BY  groupCode DESC, dateClosed ASC"
			rsDB.Open SQL, logConn,1,1
			while not rsDB.BOF and not rsDB.EOF
				dbGroupCode = rsDB("groupCode")
				dbGroupName = rsDB("groupName")
				if dbGroupCode = groupCode then sel = " selected" else sel = ""
				response.write("<option value=""" & dbGroupCode & """" & sel & ">" & dbGroupCode & " - " & dbGroupName & "</option>")
				rsDB.MoveNext
			wend
			response.write("</select>" & chr(10))
			rsDB.Close
		end if		%>
  </tr>
  <tr>
	<td  valign="top" class="formField">Use top <input type="text" name="compDemandCount" value="<%=compDemandCount%>" size="1"> demand scores.</td>
  </tr>
  <tr>
	<!--<td  valign="top" class="formField">Compare to:&nbsp;<input type="radio" name="compLblVer" value="13R" <%if compLblVer = "13R" then Response.Write(" checked")%>>&nbsp;ASI's or <input type="radio" name="compLblVer" value="13O" <%if compLblVer = "13O" then Response.Write(" checked")%>>&nbsp;OASI's or <input type="radio" name="compLblVer" value="13O" <%if compLblVer = "13AR" then Response.Write(" checked")%>>&nbsp;A-ASI's or <input type="radio" name="compLblVer" value="13AO" <%if compLblVer = "13AO" then Response.Write(" checked")%>>&nbsp;A-OASI's</td>-->
	<td  valign="top" class="formField">Compare to:&nbsp;<input type="radio" name="compLblVer" value="13R" <%if compLblVer = "13R" then Response.Write(" checked")%>>&nbsp;ASI's or <input type="radio" name="compLblVer" value="13O" <%if compLblVer = "13O" then Response.Write(" checked")%>>&nbsp;OASI's</td>
  </tr>
  <tr>
	<td  align="right" class="formField"><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:send()" class="linkMed">Create comparison ranking</a>&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18"><img src='../images/spacer.gif' width="50" height="1"></td>
  </tr>
</table>
</center></div> 

</form>

<%
'	++++++++++++	 create comparison ranking
	if Request.QueryString("task") = "createComparison" then
		server.ScriptTimeout = 1200' 10 minutes

'		++++++++  reset asset ranking and assetComposite for a group
		'SQL = "SELECT userInfo.assetRank, userInfo.assetComposite FROM userInfo LEFT JOIN contact ON userInfo.ID = contact.ID WHERE lblVersion='" & compLblVer & "' AND groupCode=" & compGroupCode

		SQL = "SELECT userInfo.assetRank, userInfo.assetComposite, userInfo.ID FROM instruments.userInfo LEFT JOIN instruments.contact ON userInfo.ID = contact.ID WHERE lblVersion='" & compLblVer & "' AND groupCode=" & compGroupCode
'		response.write("SQL=" & SQL )
		rsDB.CursorLocation = 3
		rsDB.Open SQL,instConn,1,3
		if not rsDB.BOF and not rsDB.EOF then' records found
			rCount = rsDB.RecordCount
			while not rsDB.EOF
				rsDB("assetRank") = null
				rsDB("assetComposite") = false
				rsDB.Update
				rsDB.MoveNext
			wend
		end if ' rsDB.BOF and not rsDB.EOF
		rsDB.Close
		dbComCount = 5 ' number of records to include in composite default
		
'		++++++++  rank inventories
		if rCount > 0 then
			assetTolerance = .1
			assetRank = 1
			doLoop = true
			do while doLoop = true
				SQL = "SELECT userInfo.ID, userInfo.assetRank, userInfo.assetComposite FROM instruments.contact LEFT JOIN instruments.userInfo ON contact.ID = userInfo.ID WHERE lblVersion='" & compLblVer & "' AND groupCode=" & compGroupCode & " AND userInfo.assetRank IS NULL "
				for c = 1 to compDemandCount' compDemandCount = number of styles to compare
					lowTol = scores(1,c) - assetTolerance
					highTol = scores(1,c) + assetTolerance
					SQL = SQL & " AND (userInfo.style" & scores(3,c) & ">=" & lowTol & " AND userInfo.style" & scores(3,c) & "<=" & highTol & ")"
				next
'				response.write("SQL=" & SQL )
'				response.write("<br>rCount=" & rCount )
				rsDB.Open SQL,instConn,1,3
				if not rsDB.BOF and not rsDB.EOF then' records found
					while not rsDB.EOF ' set asset ranking
						rsDB("assetRank") = assetRank
						if assetRank =< dbComCount then rsDB("assetComposite") = BoolToInt(true) ' set to include in composite creation
						rsDB.Update
						rsDB.MoveNext
						assetRank = assetRank + 1
					wend
				end if ' rsDB.BOF and not rsDB.EOF
				rsDB.Close
				if assetRank > rCount then doLoop = false
				assetTolerance = assetTolerance + .1
			loop
			
'			+++++	Set rank history
'			Get logID of log record
			logID = 0
			rsDB.Open "SELECT info.logID FROM log.info WHERE groupCode=" & compGroupCode, logConn,1,1
			if not rsDB.BOF and not rsDB.EOF then logID = rsDB("logID")
			rsDB.Close
				
'			See if an assetInfo record exists, Create if needed
			rsDB.Open "SELECT assetInfo.logID FROM log.assetInfo WHERE logID=" & logID, logConn,1,3
			if rsDB.BOF and rsDB.EOF and logID > 0 then ' no record - create a new one
				rsDB.close
				rsDB.Open "assetInfo", logConn, 1, 3
				rsDB.addNew
				rsDB("logID") = logID
				rsDB.Update
			end if
			rsDB.Close

'			Save rank history
		'	SQL = "UPDATE info SET compLblVer='" & compLblVer & "', compGroupCode='" & compGroupCode & "', compAssetID='" & ID & "', compDemandCount='" & compDemandCount & "' WHERE groupCode=" & compGroupCode
			SQL = "UPDATE log.assetInfo SET compLblVer='" & compLblVer & "', compGroupCode='" & compGroupCode & "', compAssetID='" & nID & "', compDemandCount='" & compDemandCount & "' WHERE logID=" & logID
	'response.write SQL & "<br>"
			rsDB.Open SQL, logConn,1,3
			listRanking = true
			else ' no records found
				Response.Write("<p align='center'><font color='#cc0000'>The comparison could not be created.</font><br>No " & getLblText(compLblVer) & " were found for <a href='groups_display.asp?groupCode=" & compGroupCode & "' class='linkMed'>group# " & compGroupCode & "</a>.</p>") & chr(10)
		end if ' rCount > 0
		server.ScriptTimeout = 90' reset to default
	end if ' task = create comparison ranking

'	++++++++  get dbComCompositeID if exists from the log or create new
	SQL = "SELECT dbComCompositeID FROM log.assetInfo INNER JOIN log.info ON assetInfo.logID=info.logID WHERE info.groupCode = " & compGroupCode
	rsDB.Open SQL,logConn,0,1
'	Response.Write("SQL=" & SQL )
	if not rsDB.BOF and not rsDB.EOF then ' record found
		dbComCompositeID = rsDB("dbComCompositeID")
		if isNull(dbComCompositeID) or dbComCompositeID = "" then dbComCompositeID = 0
		else
			dbComCompositeID = 0' new composite
	end if
	rsDB.Close
'	Response.Write("dbComCompositeID=" & dbComCompositeID )

'	+++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++++  create db composite record
	if Request.QueryString("task") = "buildComposite" or Request.QueryString("task") = "createComparison" then

		if Request.QueryString("task") = "buildComposite" then' reset assetComparison if this is a rebuild
			SQL = "SELECT  userInfo.* FROM contact LEFT JOIN userInfo ON contact.ID = userInfo.ID WHERE lblVersion='" & compLblVer & "' AND groupCode=" & compGroupCode				
			rsDB.open SQL, instConn,1,3
			while not rsDB.EOF
				rsDB("assetComposite") = BoolToInt(false)' only checked records will be used
				rsDB.MoveNext
			wend
			rsDB.Close
		
			dbComCount = 0
			formLen = Request.Form.count
			for c = 1 to formLen-3' hidden compGroupCode, compDemandCount, compLblVer, and submit fields last fields in form
				newID = Request.Form.Item(c)
				if isNumeric(newID) then ' set assetComparison on selected ranked records
					rsDB.Open "UPDATE userInfo SET assetComposite=true WHERE ID=" & newID, instConn,1,3
					dbComCount = dbComCount + 1
				end if
			next
		end if
		
'		++++++++  calculate composite
	'	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.assetRank, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
	'	fromSQL = "FROM (instruments.contact LEFT JOIN instruments.demog ON contact.ID = demog.ID) LEFT JOIN instruments.userInfo ON contact.ID = userInfo.ID "
		
		andSql = " AND lblVersion='" & compLblVer & "' AND assetComposite=1"
	'	SQL = selectSQL & fromSQL & whereSQL
'		Response.Write("SQL=" & SQL )


		subSql = getCompositeSql(andSql,compGroupCode) ' gc=0 for custom build. ' ssi/display_style_scores
'		Response.Write("<br>subSql=" & subSql)
'		Response.Flush
		
		rCount = 0
'		+++++++++  issue SQL statement and get records from db
		rsDB.Open subSql,instConn,1,1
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
			sdcMean = rsDB("sdcMean")&""
			if sdcMean = "" then sdcMean = 0
			scores(2,0) = formatNumber(sdcMean,2) ' cMean

			rsDB.Close
			
			else
				rsDB.Close
		'		call noRecords(ID & "C")
		end if
		
		
		if CInt(rCount) = 0 then ' none found
			Response.Write("<p align='center'><font color='#cc0000'>The composite could not be created.</font><br>There were no " & getLblText(compLblVer) & " found in <a href='groups_display.asp?groupCode=" & compGroupCode & "' class='linkMed'>group " & compGroupCode & ".</a>" & chr(10))
			else
		'		rCount = rsDB.RecordCount
'				createComposite() global vars must be set
		'		dim style(11,2)' 9 scores : 0 = sums, 1 = sd squared
		'		comCount = 0
		'		ageCount = 0
		'		eduCount = 0
		'		cAge = 0
		'		sdAge = 0
		'		cEdu = 0
		'		sdEdu = 0
		'		cMean = 0
		'		sdcMean = 0

		'		call createComposite(0) ' ssi/display_style_scores.asp
		'		rsDB.Close
				
'				++++++++++++  create new composite record if needed in composites.mdb
     			if dbComCompositeID = 0 then
					rsDB.CursorLocation = 3
					rsDB.Open "composites",comConn,1,3
					rsDB.AddNew
					rsDB.Update
					dbComCompositeID = rsDB("compositeID")
					rsDB.Close
					
					rsDB.Open "demog",comConn,1,3
					rsDB.AddNew
					rsDB("compositeID") = dbComCompositeID
					rsDB.Update
					rsDB.Close
					
					rsDB.Open "stanDev",comConn,1,3
					rsDB.AddNew
					rsDB("compositeID") = dbComCompositeID
					rsDB.Update
					rsDB.Close
				end if
							
'				+++++	Save data in composites.mdb
				SQL = "SELECT composites.* FROM composites.composites WHERE composites.compositeID=" & dbComCompositeID
				rsDB.Open SQL,comConn,1,3
				if not rsDB.BOF and not rsDB.EOF then' found
					rsDB("comCount") = dbComCount' composites table
					rsDB("dateAdded") = date()
					rsDB("dateUpdated") = date()
					rsDB("title") = assetTitle & " : ASSET# " & ID
					rsDB("avgAge") = avgAge
					rsDB("avgEdu") = avgEdu
					rsDB("buildText") = "Composite created from top " & dbComCount & " group " & groupCode & " " & getLblText(compLblVer) & " ranked against ASSET ID# " & ID
					for c = 1 to 9
						rsDB("style" & c) = scores(1,c)
					next
					rsDB("cMean") = scores(1,0) ' cMean

					
					rsDB.Update
				end if
				rsDB.Close
				
'				+++++	Save composites data in log.mdb
'				Get logID of log record
				logID = 0
				rsDB.Open "SELECT info.logID FROM log.info WHERE groupCode=" & compGroupCode, logConn,1,1
				if not rsDB.BOF and not rsDB.EOF then logID = rsDB("logID")
				rsDB.Close
				
'				See if an assetInfo record exists, Create if needed
				rsDB.Open "SELECT assetInfo.* FROM log.assetInfo WHERE logID=" & logID, logConn,1,3
				if rsDB.BOF and rsDB.EOF and logID > 0 then ' no record - create a new one
					rsDB.close
					rsDB.Open "assetInfo", logConn, 1, 3
					rsDB.addNew
					rsDB("logID") = logID
					rsDB.Update
				end if
				rsDB.Close

'				Save rank history
			'	SQL = "SELECT dbComLblVer, dbComGroupCode, dbComCompositeID, dbComCount FROM assetInfo INNER JOIN info ON assetInfo.logID=info.logID WHERE info.groupCode = " & compGroupCode
				SQL = "SELECT logID, dbComLblVer, dbComGroupCode, dbComCompositeID, dbComCount FROM log.assetInfo WHERE logID=" & logID
				rsDB.Open SQL,logConn,1,3
				if not rsDB.BOF and not rsDB.EOF then ' record found
					rsDB("dbComLblVer") = compLblVer
					rsDB("dbComGroupCode") = compGroupCode
					rsDB("dbComCompositeID") = dbComCompositeID
					rsDB("dbComCount") = dbComCount ' actual number
					rsDB.update
				end if
				rsDB.Close
		end if ' rsDB.EOF and rsDB.BOF
		
	end if ' task = composite creation
	
'	++++++++++++  ASSET comparison ranking:
	if listRanking then

		call addStyleSortMap()' ../ssi/asi_record_display.asp
		
%>		
		<form method="post" action="<%=frameName%>.asp?search=yes&amp;ID=<%=ID%>&amp;compGroupCode=<%=compGroupCode%>#assetCompare" id="searchForm" name="searchForm">
		  <input type="hidden" name="sortBy" value="<%=sortBy%>">
		  <input type="hidden" name="lowHigh" value="<%=lowHigh%>">
		</form>

		<div align="center"><center>
		<table border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
		  <tr>
			<td width="<%=tableWidth-350%>"><img src='../images/spacer.gif' width="<%=tableWidth-350%>" height="1"></td>
		    <td width="350"><img src='../images/spacer.gif' width="350" height="1"></td>
		  </tr>
		  <tr>
			<%if session("adminAccess") then%>
		    <td colspan="<%=colSpan%>"><font class="fontHeading">ASSET comparison ranking:&nbsp;</font>&nbsp;<% if dbComCompositeID > 0 then %><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:popupOverlay('<%=dbComCompositeID & "','" & ID%>');" class="linkMed">Create an overlay graph <img src="../images/system/icon_system_asi.gif" width="18" height="18" border="0"></a><%end if%><br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'><br><font><b><a href="asset_edit.asp?ID=<%=ID%>" class="linkMed">ASSET ID# <%=ID%></a>&nbsp;<a href="groups_display.asp?groupCode=<%=groupCode%>" class="linkMed">group code <%=groupCode%></a>&nbsp;<a href="groups_display.asp?groupCode=<%=compGroupCode%>" class="linkMed">compared to group&nbsp;<%=compGroupCode%>&nbsp;<%=getLblText(compLblVer)%></a><br><%=assetTitle%> : <%=firstName & " " & lastName%><br>Top <%=compDemandCount%> demand scores used in comparison<br></td>
			<%else%>
		    <td colspan="<%=colSpan%>"><font class="fontHeading">ASSET comparison ranking:&nbsp;</font>&nbsp;<% if dbComCompositeID > 0 then %><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:popupOverlay('<%=dbComCompositeID & "','" & ID%>');" class="linkMed">Create an overlay graph <img src="../images/system/icon_system_asi.gif" width="18" height="18" border="0"></a><%end if%><br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'><br><font><b><a href="../tools/graph_setup.asp?ID=<%=ID%>" class="linkMed">ASSET ID# <%=ID%></a>&nbsp;<a href="../tools/group_menu.asp?gc=<%=groupCode%>" class="linkMed">group code <%=groupCode%></a></td>
			<%end if%>
		  </tr>
		</table>
		</center></div>
		
		<!--	composite creation form - check boxes on asset ranking list -->
		<form method="post" action="asset_comparison.asp?ID=<%=ID%>&task=buildComposite#assetCompare" ID="buildComposite" name="buildComposite">
		
<%
'		++++++++++++++++++++++++++++++++++++++++++
'		++++++++  display ranked records +++++++++
		tableWidth = 640
		colSpan = 18
	
		selectSQL = "SELECT contact.lblVersion, contact.ID, contact.firstName, contact.lastName, contact.lblDate, contact.email, contact.personalPrivacy, demog.sex, demog.age, demog.completed_education, userInfo.assetRank, userInfo.assetComposite, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
		fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
		whereSQL = "WHERE lblVersion='" & compLblVer & "' AND groupCode=" & compGroupCode & orderBy'" ORDER BY assetRank"
		SQL = selectSQL & fromSQL & whereSQL
		'Response.Write("SQL ASI=" & SQL ) 'jwdel
		rsDB.CursorLocation = 3
		rsDB.Open SQL, instConn, 1,1
		if rsDB.EOF and rsDB.BOF then ' none found
			Response.Write("<font color='#cc0000'>The comparison could not be created.</font><br>There were no " & getLblText(compLblVer) & " found in <a href='groups_display.asp?groupCode=" & compGroupCode & "' class='linkMed'>group " & compGroupCode & ".</a>" & chr(10))
			else
				rCount = rsDB.RecordCount
				Response.Write("<div align='center'><center>" & chr(10))
				Response.Write("<table border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
				Response.Write("<tr>" & chr(10))' table layout
				Response.Write("<td width='20'><img src='../images/spacer.gif' height='1' width='20'></td>" & chr(10))' add to composite checkbox
				Response.Write("<td width='40'><img src='../images/spacer.gif' height='1' width='40'></td>" & chr(10))' ID
				Response.Write("<td width='50'><img src='../images/spacer.gif' height='1' width='50'></td>" & chr(10))' date
				Response.Write("<td width='30'><img src='../images/spacer.gif' height='1' width='30'></td>" & chr(10))' sex / age
				Response.Write("<td width='30'><img src='../images/spacer.gif' height='1' width='30'></td>" & chr(10))' education
				Response.Write("<td width='210'><img src='../images/spacer.gif' height='1' width='210'></td>" & chr(10))' name
				Response.Write("<td width='26'><img src='../images/spacer.gif' height='1' width='26'></td>" & chr(10))' CM
				Response.Write("<td width='22'><img src='../images/spacer.gif' height='1' width='22'></td>" & chr(10))' int
				Response.Write("<td width='22'><img src='../images/spacer.gif' height='1' width='22'></td>" & chr(10))' com
				Response.Write("<td width='22'><img src='../images/spacer.gif' height='1' width='22'></td>" & chr(10))' power
				Response.Write("<td width='22'><img src='../images/spacer.gif' height='1' width='22'></td>" & chr(10))' personal
				Response.Write("<td width='22'><img src='../images/spacer.gif' height='1' width='22'></td>" & chr(10))' social
				Response.Write("<td width='22'><img src='../images/spacer.gif' height='1' width='22'></td>" & chr(10))' entrusting
				Response.Write("<td width='22'><img src='../images/spacer.gif' height='1' width='22'></td>" & chr(10))' coll
				Response.Write("<td width='22'><img src='../images/spacer.gif' height='1' width='22'></td>" & chr(10))' contrib
				Response.Write("<td width='22'><img src='../images/spacer.gif' height='1' width='22'></td>" & chr(10))' vicarious
				Response.Write("<td width='16'><img src='../images/spacer.gif' height='1' width='16'></td>" & chr(10))' graph
				Response.Write("<td width='20'><img src='../images/spacer.gif' height='1' width='20'></td>" & chr(10))' print
				Response.Write("</tr>" & chr(10))
		
				Response.Write("<tr><td valign='bottom'>")
				if dbComCompositeID > 0 then
					Response.Write("<a href='javascript:document.buildComposite.submit();' onMouseOver=""rebuildC.src=rebuildC_hover.src"" onMouseOut=""rebuildC.src='../admin/images/text_rebuild.gif'""><img src='../admin/images/text_rebuild.gif' width='20' height='65' name='rebuildC' border='0'></a>")
				end if
				Response.Write("</td>" & chr(10))' label columns / checkbox
				Response.Write("<td align='center' valign='bottom' class='tableHeading'>&nbsp;<a href=""javascript:sortColumn('ID')"" class='tableHeadingLink'>ID#</a></td>" & chr(10))
				Response.Write("<td align='center' valign='bottom' class='tableHeading'>&nbsp;<a href=""javascript:sortColumn('date')"" class='tableHeadingLink'>Date</a></td>" & chr(10))
				Response.Write("<td align='center' valign='bottom' class='tableHeading'><a href=""javascript:sortColumn('sex')"" class='tableHeadingLink'>Sex</a>/<br><a href=""javascript:sortColumn('age')"" class='tableHeadingLink'>Age</a></td>" & chr(10))
				Response.Write("<td align='center' valign='bottom' class='tableHeading'>&nbsp;<a href=""javascript:sortColumn('edu')"" class='tableHeadingLink'>Edu</a>.</td>" & chr(10))
				Response.Write("<td align='center' valign='bottom' class='tableHeading'><a href=""javascript:sortColumn('lastName')"" class='tableHeadingLink'>Name</a></td>" & chr(10))
				Response.Write("<td valign='bottom' class='tableHeading'><a href=""javascript:sortColumn('cMean')"" class='tableHeadingLink'>CM</a></td>" & chr(10))
				Response.Write("<td align='center' valign='bottom' colspan='9' class='tableHeading'><img src='../admin/images/style_names.gif' width='198' height='65' border='0' usemap='#styles'></td>" & chr(10))
				Response.Write("<td></td><td></td></tr>" & chr(10))'graph / print
	
				Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
				
				bgColor = "#efefef"
				while not rsDB.EOF ' display records
					recordID = rsDB("ID")
					lblDate = shortDate(rsDB("lblDate"))
					firstName = rsDB("firstName")
					lastName = rsDB("lastName")
					fullName = firstName & " " & lastName
					privacy = rsDB("personalPrivacy")
					if sortBy = "lastName" then fullName = lastName & ", " & firstName
					if not session("adminAccess") and privacy then
						fullName = "Participant requested privacy"
						firstName = "private"
						lastName = "private"
					end if
					
					compSelect = "<input type='checkbox' name='comp" & recordID & "' value='" & recordID & "'>"
					if rsDB("assetComposite") then compSelect = "<input type='checkbox' name='comp" & recordID & "' value='" & recordID & "' checked>"
					
					theAge = rsDB("age")
					theSex = rsDB("sex")
					comEdu = rsDB("completed_education")
					if theSex = 1 then
						theSex="M"
						mCount = mCount + 1
					else
						if theSex = 2 then
							theSex="F"
							fCount = fCount + 1
						else
							theSex="U"
							uCount = uCount + 1
						end if
					end if
					
					email = rsDB("email")
					if not session("adminAccess") and privacy then
						email = "private"
						emailLink = "private"
					else
						if email <> "" and not isNull(email) and email <> " " then
							emailLink = "<a href='mailto:" & email & "?subject=The Achieving Styles inventory" & "'><img src='../images/system/icon_envelope.gif' border='0' alt='Email " & firstName & " " & lastName & "'></a>"
							emailList = emailList & email & ","
						else
							emailLink = "&nbsp;"
						end if
					end if
					
					graphLink = "<a href='../" & application("graphFolder") & "/graph_setup_overlay.asp?ID=" & recordID & "&comID=" & ID & "'><img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'></a>"
					printLink = "<a href='../instruments/results.asp?view=true&ID=" & recordID & "&lastName=" & lastName & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
					
					Response.Write("<tr bgcolor='" & bgColor & "'>" & chr(10))
					Response.Write("<td class='tableFont'>" & compSelect & "</td>" & chr(10))' checkbox
					if session("adminAccess") then
						Response.Write("<td class='tableFont'><a href='inventory_edit.asp?ID=" & recordID & "' class='tableLink'>" & recordID & "</a>&nbsp;</td>" & chr(10))' recordID
					else
						if privacy then
							Response.Write("<td class='tableFont'><font color='#666633'>private</font>&nbsp;</td>" & chr(10))' recordID
						else
							Response.Write("<td class='tableFont'><a href='../tools/group_user_edit.asp?ID=" & recordID & "' class='tableLink'>" & recordID & "</a>&nbsp;</td>" & chr(10))' recordID
						end if
					end if
					Response.Write("<td class='tableFont' align='right'>" & lblDate & "&nbsp;</td>" & chr(10))' date
					Response.Write("<td class='tableFont'>" & theSex & theAge & "</td>" & chr(10))' sex / age
					Response.Write("<td class='tableFont'>" & comEdu & "&nbsp;&nbsp;</td>" & chr(10))' education
					if session("adminAccess") then
						Response.Write("<td class='tableFont'>&nbsp;<a href='inventory_edit.asp?ID=" & recordID & "' class='tableLink'>" & fullName & "</a></td>" & chr(10))' name
					else
						if privacy then
							Response.Write("<td class='tableFont'>&nbsp;<font color='#666633'>" & fullName & "</font></td>" & chr(10))' name
						else
							Response.Write("<td class='tableFont'>&nbsp;<a href='inventory_edit.asp?ID=" & recordID & "' class='tableLink'>" & fullName & "</a></td>" & chr(10))' name
						end if
					end if
					Response.Write("<td class='tableFont'>" & addZero(rsDB("cMean")) & "</td>" & chr(10))' CM
					for count = 1 to 9
						Response.Write("<td class='tableFont'>" & addZero(rsDB("style" & count)) & "</td>" & chr(10))' Styles
					next
					if not session("adminAccess") and privacy then
						Response.Write("<td align='center'></td>" & chr(10))' graph
						Response.Write("<td align='center'></td></tr>" & chr(10))' print
					else
						Response.Write("<td align='center'>" & graphLink & "</td>" & chr(10))' graph
						Response.Write("<td align='center'>" & printLink & "</td></tr>" & chr(10))' print
					end if

					rsDB.MoveNext
					
					if bgColor = "#ffffff" then
						bgColor = "#efefef"
						else
							bgColor = "#ffffff"
					end if
				wend

				pT1 = "s"
				pT4 = "are"
				if rCount = 1 then
					pT1 = ""
					pT4 = "is"
				end if
	
				if rCount > 0 then	
					Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>")
					Response.Write("<tr><td colspan='" & colSpan & "' class='tableFont'><font color='#663300'>" & rCount & " record" & pT1 & " " & pT4 & " in this group.&nbsp;</font>")
				end if
				
				Response.Write("<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.buildComposite.submit();' class='tableHeadingLink'>")
				if dbComCompositeID > 0 then
					Response.Write("Rebuild the")
					else
						Response.Write("Create a new")
				end if
				
				Response.Write(" composite using the selected records.</a>&nbsp;</td></tr>" & chr(10))
				
		
				Response.Write("</table></center></div>" & chr(10))' assets chart table
		end if' rsDB.EOF and rsDB.BOF - assets's
		rsDB.Close

		Response.Write("</td></tr></table></center></div>" & chr(10)) ' main table
	end if ' listRanking

'	+++++++++ ASSET composite
	if listRanking = true then 
'		++++++++  get existing asset composite info from the log if available
		SQL = "SELECT dbComLblVer, dbComGroupCode, dbComCompositeID, dbComCount FROM log.assetInfo WHERE dbComGroupCode = " & compGroupCode
		rsDB.Open SQL,logConn,0,1
		if not rsDB.BOF and not rsDB.EOF then ' record found
			dbComLblVer = rsDB("dbComLblVer")
			dbComGroupCode = rsDB("dbComGroupCode")
			dbComCompositeID = rsDB("dbComCompositeID")
			dbComCount = rsDB("dbComCount")
		end if
		rsDB.Close	
		if isNull(dbComCompositeID) or dbComCompositeID = "" then dbComCompositeID = 0' new composite

		if dbComCompositeID > 0 then ' composite has been previously created
			tableWidth = 600
	
%>
			<div align="center"><center>
			<table border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
			  <tr>
				<%if session("adminAccess") then%>
				<td colspan="<%=colSpan%>"><font class="fontHeading">&nbsp;<br>ASSET composite:&nbsp;</font><br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'><br><b><a href="asset_edit.asp?ID=<%=ID%>" class="linkMed">ASSET ID# <%=ID%></a>&nbsp;<a href="groups_display.asp?groupCode=<%=groupCode%>" class="linkMed">group code <%=groupCode%></a>&nbsp;<a href="groups_display.asp?groupCode=<%=dbComGroupCode%>" class="linkMed">composite for group&nbsp;<%=dbComGroupCode%>&nbsp;<%=getLblText(dbComLblVer)%></a><br><%=assetTitle%> : <%=firstName & " " & lastName%><br><%=dbComCount%> ranked comparisons used in composite</td>
				<%else%>
				<td colspan="<%=colSpan%>"><font class="fontHeading">&nbsp;<br>ASSET composite:&nbsp;</font><br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'><br><b><a href="../tools/graph_setup.asp?ID=<%=ID%>" class="linkMed">ASSET ID# <%=ID%></a>&nbsp;<a href="../tools/group_menu.asp?gc=<%=groupCode%>" class="linkMed">group code <%=groupCode%></a>&nbsp;</td>
				<%end if%>
			  </tr>
			</table>
			</center></div>
<%
		tableWidth = 640
		colSpan = 17
%>
		<div align="center"><center>
		<table border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
		  <tr>
			<td width="40"><img src='../images/spacer.gif' height="2" width="40"></td><!-- comID-->
			<td width="60"><img src='../images/spacer.gif' height="2" width="60"></td><!-- date-->
			<td width="196"><img src='../images/spacer.gif' height="2" width="196"></td><!-- title-->
			<td width="20"><img src='../images/spacer.gif' height="2" width="40"></td><!-- comCount-->
			<td width="30"><img src='../images/spacer.gif' height="2" width="30"></td><!-- age-->
			<td width="30"><img src='../images/spacer.gif' height="2" width="30"></td><!-- education-->
			<td width="26"><img src='../images/spacer.gif' height="2" width="26"></td><!-- CM-->
			<td width="22"><img src='../images/spacer.gif' height="2" width="22"></td><!-- style1-->
			<td width="22"><img src='../images/spacer.gif' height="2" width="22"></td><!-- style2-->
			<td width="22"><img src='../images/spacer.gif' height="2" width="22"></td><!-- style3-->
			<td width="22"><img src='../images/spacer.gif' height="2" width="22"></td><!-- style4-->
			<td width="22"><img src='../images/spacer.gif' height="2" width="22"></td><!-- style5-->
			<td width="22"><img src='../images/spacer.gif' height="2" width="22"></td><!-- style6-->
			<td width="22"><img src='../images/spacer.gif' height="2" width="22"></td><!-- style7-->
			<td width="22"><img src='../images/spacer.gif' height="2" width="22"></td><!-- style8-->
			<td width="22"><img src='../images/spacer.gif' height="2" width="22"></td><!-- style9-->
			<td width="20"><img src='../images/spacer.gif' height="2" width="20"></td><!-- graph-->
		  </tr>
		  <tr>
			<td align="center" valign="bottom" class="tableHeading">&nbsp;ID#</a></td>
			<td align="center" valign="bottom" class="tableHeading">Date</a></td>
			<td align="left" valign="bottom" class="tableHeading">&nbsp;Title</a></td>
			<td align="center" valign="bottom" class="tableHeading">Count</a></td>
			<td align="center" valign="bottom" class="tableHeading">Avg.<br>Age</a></td>
			<td align="center" valign="bottom" class="tableHeading">&nbsp;Avg.<br>Edu.</a></td>
			<td align="center" valign="bottom" class="tableHeading">CM</a>&nbsp;</td>
			<td align="center" valign="bottom" colspan="9"><img src="../admin/images/style_names.gif" width="198" height="65" border="0"></td>
			<td></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>"><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'></td>
		  </tr>
<%
'			++++++++ Display database (custom) composite
			SQL = "SELECT composites.*, stanDev.* FROM composites.composites LEFT JOIN composites.stanDev ON composites.compositeID=stanDev.compositeID WHERE composites.compositeID=" & dbComCompositeID
			'Response.Write("SQL ASSET=" & SQL ) 'jwdel
			rsDB.Open SQL, comConn,0,1
			bgColor = "#efefef"
			rCount = 0
			if not rsDB.BOF and Not rsDB.EOF then
				compositeID = rsDB("compositeID")
				if session("adminAccess") then
					comLink = "<a href='composites_db_edit.asp?compositeID=" & compositeID & "' class='tableLink'>" & compositeID & "C</a>"
				else
					comLink = compositeID
				end if
				dateAdded =  shortDate(rsDB("dateAdded"))
				title = rsDB("title")
				if session("adminAccess") then
					if not isNull(title) then title = "<a href='composites_db_edit.asp?compositeID=" & compositeID & "' class='tableLink'>" & title & "</a>"
				else
					if not isNull(title) then title = title else title = "&nbsp;"
				end if
				
				comCount = rsDB("comCount")
				
				avgAge = rsDB("avgAge")
				if not isNumeric(avgAge) then avgAge = 0
				avgEdu = rsDB("avgEdu")
				if not isNumeric(avgEdu) then avgEdu = 0
				cMean = rsDB("cMean")
				if not isNumeric(cMean) then cMean = 0
				
				if session("adminAccess") then
					graphLink = "<a href='../" & application("graphFolder") & "/graph_setup_overlay.asp?ID=" & compositeID & "C&comID=" & ID & "A'><img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'></a>"
				else
					graphLink = "&nbsp;"
				end if
			
				call printRow()
			
'				++++++ standard dev set
				bgColor = "#ffffff"
				Response.Write("<tr bgcolor='" & bgColor & "'>" & chr(10))
				Response.Write("<td class='tableFont'>&nbsp;</td>" & chr(10))' ID
				Response.Write("<td class='tableFont'>&nbsp;</td>" & chr(10))' date
				Response.Write("<td class='tableFont'>&nbsp;<font color='#996600'>Standard deviation:</td>" & chr(10))' title
				Response.Write("<td align='right' class='tableFont'>" & rsDB("comCount") & "&nbsp;</td>" & chr(10))
				Response.Write("<td align='center' class='tableFont'><font color='#996600'>" & addZero(rsDB("sdAge")) & "</td>" & chr(10))' age
				Response.Write("<td align='center' class='tableFont'><font color='#996600'>" & addZero(rsDB("sdEdu")) & "&nbsp;</td>" & chr(10))' education
				Response.Write("<td align='center' class='tableFont'><font color='#996600'>" & addZero(rsDB("sdcMean")) & "</td>" & chr(10))' CM
				for count = 1 to 9
					Response.Write("<td class='tC'><font color='#996600'>" & addZero(rsDB("sdStyle" & count )) & "</td>" & chr(10))' Styles
				next
				Response.Write("<td align='center'>&nbsp;</td>" & chr(10))' graph
				Response.Write("<td>&nbsp;</td><td>&nbsp;</td></tr>" & chr(10))' print / delete

			end if

			rsDB.Close
			set rsDB = Nothing
	
%>
		  <tr>
			<td colspan="<%=colSpan%>"><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'></td>
		  </tr>
<%				
		end if ' dbComCompositeID > 0
%>
		<input type="hidden" name="compGroupCode" value="<%=compGroupCode%>">
		<input type="hidden" name="compDemandCount" value="<%=compDemandCount%>">
		<input type="hidden" name="compLblVer" value="<%=compLblVer%>">
		
		 </form>

		  </table>
		</center></div>
<%
	end if ' listRanking = true
%>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>

<%	
	function shortDate(theDate)'turn 7/26/2001 into 7/26/01
		if isDate(theDate) then
			shortDate = month(theDate) & "/" & day(theDate) & "/" & right(theDate,2)
			else
				shortDate = "&nbsp;"
		end if
	end function

	sub printRow()	
		Response.Write("<tr bgcolor='" & bgColor & "'>" & chr(10))
		Response.Write("<td align='right' class='tableFont'>" & comLink & "&nbsp;</td>" & chr(10))
		Response.Write("<td align='right' class='tableFont'>" & dateAdded & "&nbsp;&nbsp;</td>" & chr(10))
		Response.Write("<td align='left' class='tableFont'>&nbsp;" & title & "</td>" & chr(10))
		Response.Write("<td align='right' class='tableFont'>" & comCount & "&nbsp;</td>" & chr(10))
		Response.Write("<td align='center' class='tableFont'>" & formatNumber(avgAge,1) & "</td>" & chr(10))
		Response.Write("<td align='center' class='tableFont'>" & formatNumber(avgEdu,1) & "</td>" & chr(10))
		Response.Write("<td align='center' class='tableFont'>" & formatNumber(cMean,2) & "</td>" & chr(10))
		for count = 1 to 9
			styleScore = rsDB("style" & count)
			if not isNumeric(styleScore) then styleScore = 0
			Response.Write("<td align='center' class='tableFont'>" & formatNumber(styleScore,1) & "</td>" & chr(10))' Styles
		next
		Response.Write("<td align='center'>" & graphLink & "</td></tr>" & chr(10))' print
	end sub
%>