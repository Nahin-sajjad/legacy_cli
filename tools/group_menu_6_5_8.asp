<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

	<!--#include virtual='/ssi/functions_record_display.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
	set rsDB = Server.CreateObject("ADODB.RecordSet")

	if isNumeric(Request.QueryString("gc")) and Request.QueryString("gc") <> "" then
'		Get the ID# of the group being selected and compare it to the currently
'		logged in member.  If passAccess is set allow admin access and set new memberID from group
		session("memberGroupCode") = cInt(Request.QueryString("gc"))
		testGroupID = getMemberIDfromGroupCode(session("memberGroupCode")) ' functions_extras
		if testGroupID = session("memberID") or session("passAccess") then ' admin or leader of group
			session("memberID") = testGroupID ' set if this is an admin coming in
			session("memberName") = getAccountName(session("memberID")) ' set if this is an admin coming in
			session("memberAccess") = true ' set if this is an admin coming in
			session("accountType") = 2 ' set if this is an admin coming in ' group leader by default
			else ' access denied, will catch a leader trying to view a group not in their network
				set rsDB = nothing
				Response.Redirect("account_login.asp?task=logout")
		end if
		if session("passAccess") and Request.QueryString("task") = "full" then Response.Redirect("account_admin.asp")
	end if
	
'	if not session("memberAccess") then Response.Redirect("account_login.asp?task=logout")
	if not session("memberAccess") or session("accountType") <> 2 then Response.Redirect("account_login.asp?task=logout")

'	+++++	Define page vars
	frameName = "group_menu"
	extraWidth = 10
	tableWidth = 680 - extraWidth
	colSpan = 2

	pageTitle = "Group " & session("memberGroupCode") & " Details"
	basePageTitle = "<a href='account.asp' class='linkHeading'>ASI Certified Practitioners' Resource Center:</a>&nbsp;"
	
'	msgCode = Request.QueryString("msgCode")
	select case Request.QueryString("msgCode")
		case "1"
			msgText = "The The Group Status Report has been emailed <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "2" ' group_spss
			msgText = "<font color='#990000'>There has been an error creating the SPSS file.</font><br>The group code was not valid. No actions were taken.<br>&nbsp;"
		case "3" ' group_spss
			msgText = "<font color='#990000'>There has been an error creating the SPSS file.</font><br>The inventory type selection was not valid. No actions were taken.<br>&nbsp;"
				
'			msgText(1) = "Your contact information has been updated <font color='#009900'>successfully</font>.<br>&nbsp;"
'			msgText(2) = "<font color='#990000'>There has been an error processing your order.</font><br>The order was not saved or received by " & Application("companyName") & ".  Please try again or " & application("webmasterLink") & " if the problem continues.</font><br>&nbsp;"
	end select
	
'	+++++	common html blocks
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"
	
'	+++++	Get Group info
'	SQL = "SELECT info.* FROM info WHERE groupCode=" & session("memberGroupCode")
	SQL = "SELECT info.*, infoInfo.*, assetInfo.* FROM (info INNER JOIN infoInfo ON info.logID = infoInfo.logID) LEFT JOIN assetInfo ON info.logID=assetInfo.logID WHERE groupCode=" & session("memberGroupCode")
'	Response.Write("<br>SQL=" & SQL )
	rsDB.Open SQL, logConn,1,1
	if not rsDB.bof and not rsDB.eof then
		groupName = rsDB("groupName")
	'	leaderName = getGroupLeaderName("",rsDB("ID"))
		leaderEmail = getGroupLeaderEmail(rsDB("ID"))
		
		activeRecord = rsDB("activeRecord") ' This record will be used by all admin area features
		
		dateCollected = rsDB("dateCollected")
		if not isDate(dateCollected) then dateCollected = "N/A"
		if isNull(dateCollected) then dateCollected = "N/A"
			
		dateClosed = rsDB("dateClosed")
		if not isDate(dateClosed) then dateClosed = "N/A"
		if isNull(dateClosed) then dateClosed = "N/A"
		if dateClosed = "N/A" and activeRecord then dateClosed = "<font color='#009900'>Currently open</font>"
			
		activeAsiHtml = ""
		activeAsi = rsDB("asiAllowed")
		if activeAsi then activeAsiHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the ASI Inventory online"
		
		activeOasiHtml = ""
		activeOasi = rsDB("oasiAllowed")
		if activeOasi then activeOasiHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the OASI Inventory online"
		
		activeAssetHtml = ""
		activeAsset = rsDB("assetAllowed")
		if activeAsset then activeAssetHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the ASSET Inventory online"
			
		resultsAccessHtml = ""
		resultsAccess = rsDB("resultsAccess")
		if resultsAccess then resultsAccessHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> view their Inventory results online"
		
		groupTypeID = rsDB("groupTypeID")
		
		asiCount = rsDB("asiCount")
		asiCountM = rsDB("asiCountM")
		asiCountF = rsDB("asiCountF")
		asiCountU = rsDB("asiCountU")
		oasiCount = rsDB("oasiCount")
		assetCount = rsDB("assetCount")
		
'		+++++	Get 360 focal group record count info
		evaluatorCount = 0
		if rsDB("groupTypeID") = 2 then ' 360 feedback group
'			+++++	Get 360 focal group record count info
'			evaluatorCount = getEvaluatorCount(session("memberGroupCode"),0) ' functions_extras
'			-1 = not a 360 group, 0 = valid 360 feedback group; no evaluators, 1+ evaluator count
'			Get evaluatorCountMale and evaluatorCountFemale
			evaluatorCountMale = getEvaluatorCount(groupCode,1) ' functions_extras
			evaluatorCountFemale = getEvaluatorCount(groupCode,2) ' functions_extras
			evaluatorCount = evaluatorCountMale + evaluatorCountFemale
		end if
			
		asiUsers = rsDB("asiUsers") ' expected
		if not isNumeric(asiUsers) or asiUsers = "" then asiUsers = 0
		oasiUsers = rsDB("oasiUsers") ' expected
		if not isNumeric(oasiUsers) or oasiUsers = "" then oasiUsers = 0
		assetUsers = rsDB("assetUsers") ' expected
		if not isNumeric(assetUsers) or assetUsers = "" then assetUsers = 0

'		get any asset comparison info from the log
		prevCompLblVer = rsDB("compLblVer")
		prevCompGroupCode = rsDB("compGroupCode")
		prevCompAssetID = rsDB("compAssetID")
		prevDemandCount = rsDB("compDemandCount")
	end if
	rsDB.Close
	
'	+++++	Assemble group log info html
	groupDateInfo = "<b>Date data collected:</b> " & dateCollected
	groupDateInfo = groupDateInfo & "<br><b>Date group closed:</b> " & dateClosed
	
	groupInfo = ""'<tr><td colspan='" & colSpan & "'>" & chr(10)
	groupInfo = groupInfo & "<br>" & formatS(asiCount,"ASI","ASI's") & " (" & asiCountM & "M|" & asiCountF & "F|" & asiCountU & "U)"
	groupInfo = groupInfo & ", " & formatS(oasiCount,"OASI","OASI's")
	groupInfo = groupInfo & ", " & formatS(assetCount,"ASSET","ASSET's")
	if evaluatorCount > -1 then groupInfo = groupInfo & ", " & formatS(evaluatorCount,"360","360's")
	if asiUsers > 0 then groupInfo = groupInfo & " | Expected users: " & (asiUsers + oasiUsers + assetUsers)
	
	if activeAsiHtml <> "" then groupInfo = groupInfo & "<br>" & activeAsiHtml
	if activeOasiHtml <> "" then groupInfo = groupInfo & "<br>" & activeOasiHtml
	if activeAssetHtml <> "" then groupInfo = groupInfo & "<br>" & activeAssetHtml
	if resultsAccessHtml <> "" then groupInfo = groupInfo & "<br>" & resultsAccessHtml
'	groupInfo = groupInfo & "</td></tr>" & chr(10)
		
	pageIconHtml = "<img src='../images/system/icon_system_log.gif' width='18' height='18' border='0'>"

	minRecordCount = 3 ' Min. # of records needed to allow a composite to display
	
	function get360userCount(subGroupCode,subSex) ' subSex: 0=both, 1=males, 2=females
		get360userCount = -1 ' default error code
		if isNull(subGroupCode) or subGroupCode = "" then exit function
		
		select case subSex
			case "1" ' males
				subSqlWhere = " AND sex=1"
				
			case "2" ' females
				subSqlWhere = " AND sex=2"				
			
			case else ' both
				subSqlWhere = ""
				
		end select
		
		subSQL = "SELECT COUNT(contact.ID) AS recordsInGroup FROM contact INNER JOIN demog ON contact.ID=demog.ID WHERE (lblVersion='13EM' OR lblVersion='13EF') AND activeRecord=true AND groupCode=" & subGroupCode
		subSQL = subSQL & subSqlWhere	
'		Response.Write("<br>subSQL=" & subSQL)
		
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")		

		rsDBfunction.open subSQL, instConn,0,1
		if not rsDBfunction.eof then
			get360userCount = rsDBfunction("recordsInGroup")
			if get360userCount = "" or isNull(get360userCount) then get360userCount = 0
		end if
		
		rsDBfunction.close				
		set rsDBfunction = nothing
	end function
	
	
	function graphLinkHtml(subLblVer,subCount,subID)
		subGraphAllowed = true ' default always allow graph no matter how many records
		graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?lbl=" & subLblVer & "' class='linkMed'>"
		
		select case subLblVer
			case "13EG"
				graphVersion = "Evaluator Inventory (360&deg; ASI)"
				subImageName = "graph_sample_asi_group_comp.gif" ' make
				subLblType = "360" ' "Evaluator"
				subGraphAllowed = false
				
			case "13EM"
				graphVersion = "Male Evaluator graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_male_comp.gif"
				subLblType = "Male 360"
				subGraphAllowed = false
			
			case "13EF"
				graphVersion = "Female Evaluator graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_female_comp.gif"
				subLblType = "Female 360"
				subGraphAllowed = false
				
			case "13EMF"' overlay
				graphVersion = "Male / Female Evaluator Overlay graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "360"
				subGraphAllowed = false
				
			case "13R"
				graphVersion = "Individual Inventory (ASI)"
				subImageName = "graph_sample_asi_group_comp.gif" ' make
				subLblType = "ASI"
				
			case "13O"
				graphVersion = "Organizational Inventory (OASI)"
				subImageName = "graph_sample_oasi_group_comp.gif" ' make
				subLblType = "OASI"
				
			case "13G"
				graphVersion = "Group Composite graph (ASI)"
				subImageName = "graph_sample_asi_group_comp.gif"
				subLblType = "ASI"
				
			case "13M"
				graphVersion = "Male Composite graph (ASI)"
				subImageName = "graph_sample_asi_male_comp.gif"
				subLblType = "Male ASI"
				subGraphAllowed = false
			
			case "13F"
				graphVersion = "Female Composite graph (ASI)"
				subImageName = "graph_sample_asi_female_comp.gif"
				subLblType = "Female ASI"
				subGraphAllowed = false
			
			case "13GO"
				graphVersion = "Group Composite graph (OASI)"
				subImageName = "graph_sample_asi_group_comp.gif"
				subLblType = "OASI"
			
			case "13MO"
				graphVersion = "Male Composite graph (OASI)"
				subImageName = "graph_sample_asi_male_comp.gif"
				subLblType = "Male OASI"
				subGraphAllowed = false
				
			case "13FO"
				graphVersion = "Female Composite graph (OASI)"
				subImageName = "graph_sample_asi_female_comp.gif"
				subLblType = "Female OASI"
				subGraphAllowed = false
				
			case "13C"
				graphVersion = "Database Composite"
				subImageName = "graph_sample_dbcomp.gif"
				subLblType = "DBC"
				
			case "13CM"
				graphVersion = "Database Composite and Male Group Composite"
				subImageName = "graph_sample_dbcomp_male.gif"
				subLblType = "Male ASI"
				subGraphAllowed = false
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?subID=" & subID & "C&lbl=" & subLblVer & "' class='linkMed'>"
				
			case "13CF"
				graphVersion = "Database Composite and Female Group Composite"
				subImageName = "graph_sample_dbcomp_female.gif"
				subLblType = "Female ASI"
				subGraphAllowed = false
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?subID=" & subID & "C&lbl=" & subLblVer & "' class='linkMed'>"
						
			case "13A"
				graphVersion = "Situational Inventory (ASSET)"
				subImageName = "graph_sample_asset.gif"
				subLblType = "ASSET"
				
			case "13AM"
				graphVersion = "Situational Inventory (ASSET) and Male Group Composite"
				subImageName = "graph_sample_asset_male.gif"
				subLblType = "Male ASI"
				subGraphAllowed = false
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?subID=" & subID & "A&lbl=" & subLblVer & "' class='linkMed'>"
		
			case "13AF"
				graphVersion = "Situational Inventory (ASSET) and Female Group Composite"
				subImageName = "graph_sample_asset_female.gif"
				subLblType = "Female ASI"
				subGraphAllowed = false
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?subID=" & subID & "A&lbl=" & subLblVer & "' class='linkMed'>"
		
			case "13MF"' overlay
				graphVersion = "Male / Female Overlay graph (ASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "ASI"
				subGraphAllowed = false
		'		
			case "13MFO" ' overlay
				graphVersion = "Male / Female Overlay graph (OASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "OASI"
				subGraphAllowed = false
				
			case "13ROO"' overlay
				graphVersion = "ASI Group Composite / OASI Group Composite Overlay"
				subImageName = "graph_sample_asi_oasi_overlay.gif"
				subLblType = "ASI"
				subGraphAllowed = false
				
			case "13MOO"' overlay
				graphVersion = "OASI Group Composite / Male ASI's Overlay"
				subImageName = "graph_sample_oasi_male_overlay.gif"
				subLblType = "Male ASI"
				subGraphAllowed = false
				
			case "13FOO"' overlay
				graphVersion = "OASI Group Composite / Female ASI's Overlay"
				subImageName = "graph_sample_oasi_female_overlay.gif"
				subLblType = "Female ASI"
				subGraphAllowed = false
			end select

		if subCount < minRecordCount then ' not enough records
			if not subGraphAllowed then ' do not link and display X image
				graphLinkHtml = ""
				subImageName = replace(subImageName,".gif","_x.gif")
			end if
		end if
		
		graphLinkHtml = graphLinkHtml & "<img src='../images/" & subImageName & "' class='imageStyle1' border='0'>"
		graphLinkHtml = graphLinkHtml & "<br><b>" & formatS(subCount,subLblType,subLblType & "'s") & "</b><br></a>"
			
	end function
	
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner_cprc.asp'-->

<div align="center"><center>
<table class="tableStyle1i" width="<%=tableWidth+extraWidth%>" cellpadding="0" cellspacing="0">
  <tr>
    <td align="left" height="26"><%=basePageTitle%><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
<%
	call displayMsg(msgText) ' functions_extras.asp	
%>
  <tr>
	<td valign="top"><font class="fontLarge"><b>Group <%=session("memberGroupCode")%><br><%=groupName%></b></font></td>
	<td align="right"><%=groupDateInfo%></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">
<%
	if groupTypeID = 2 then Response.Write("&nbsp;<br><font color='#" & application("graphColor360") & "'><b>Group " & session("memberGroupCode") & " is a 360&deg; feedback group</font></b>")
%>
	</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><%=groupInfo%></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">
<%
	if session("accountType") = 8 then ' 
		Response.Write("&nbsp;<br>")
	end if
%>
	</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/system/icon_system_reports_group.gif" width="18" height="18">&nbsp;<a href="reports_group_summary.asp?gc=<%=session("memberGroupCode")%>" class="linkMed">View the Group <%=session("memberGroupCode")%> Summary Report and all participants in the group</a></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/system/icon_system_reports_group.gif" width="18" height="18">&nbsp;<a href="reports_group_summary.asp?task=current&amp;gc=<%=session("memberGroupCode")%>" class="linkMed">Email the Group <%=session("memberGroupCode")%> Summary Report to <%=leaderEmail%></a></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/system/icon_system_keywords.gif" width="18" height="18">&nbsp;<a href="group_tools.asp?task=emailPass" class="linkMed">Email a participant in this group the ID# required to log in and view his/her results.</a></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td valign="top" colspan="<%=colSpan%>"><font class="fontLarge"><b>Group <%=session("memberGroupCode")%> Participant Graphs and Text results</b></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">Graphs and Narrative Text results are available for all participants who have given permission for their group leader to view their private results.  These results are displayed by viewing the details for a participant found on <a href="reports_group_summary.asp?gc=<%=session("memberGroupCode")%>" class="linkMed">the group <%=session("memberGroupCode")%> Summary Report</a>.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td valign="top" colspan="<%=colSpan%>"><font class="fontLarge"><b>Group <%=session("memberGroupCode")%> Graphs</b></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>
<%
if asiCount > 0 then
	mfCount = asiCountM
	if asiCountM > asiCountF then mfCount = asiCountF ' use lowest male or female count
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center">
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	  <tr>
		<td align="center" width="50" bgColor="#9999cc" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13R"></a><img src="../images/text_asi.gif" border="0" WIDTH="18" HEIGHT="80"></td>
		<td align="center"><%=graphLinkHtml("13G",asiCount,0)%></td>
		<td align="center"><%=graphLinkHtml("13M",asiCountM,0)%></td>
		<td align="center"><%=graphLinkHtml("13F",asiCountF,0)%></td>
		<td align="center"><%=graphLinkHtml("13MF",mfCount,0)%></td>
	  </tr>
	</table>
	</td>
  </tr>
  
<%
end if
%>
<%
if oasiCount > 0 then
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center">
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	  <tr>
		<td align="center" width="50" bgColor="#99ff99" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13O"></a><img src="../images/text_oasi.gif" border="0" WIDTH="18" HEIGHT="80"></td>
		<td align="center"><%=graphLinkHtml("13GO",oasiCount,0)%></td>
		<td align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
		<td align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
		<td align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
	  </tr>
	</table>
	</td>
  </tr>
  
<%
end if
%>
<%
if evaluatorCount > 0 then
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center">
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	  <tr>
		<td align="center" width="50" bgColor="#<%=application("graphColor360")%>" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13EG"></a><img src="../images/text_evaluator.gif" border="0" WIDTH="18" HEIGHT="80"></td>
		<td align="center"><%=graphLinkHtml("13EG",evaluatorCount,0)%></td>
		<td align="center"><%=graphLinkHtml("13EM",evaluatorCountMale,0)%></td>
		<td align="center"><%=graphLinkHtml("13EF",evaluatorCountFemale,0)%></td>
		<td align="center"><%=graphLinkHtml("13EMF",evaluatorCountMale+evaluatorCountFemale,0)%></td>
	  </tr>
	</table>
	</td>
  </tr>
  
<%
end if
%>
<%
if oasiCount > 0 and asiCount > 0 then
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center">
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	  <tr>
		<td align="center" width="50" background="../images/background_asi_oasi.gif" valign="middle" class="imageStyle1"><img src="../images/text_asi.gif" border="0" WIDTH="18" HEIGHT="80"><img src="../images/text_oasi.gif" border="0" WIDTH="18" HEIGHT="80"></td>
		<td align="center"><%=graphLinkHtml("13ROO",asiCount,0)%></td>
		<td align="center"><%=graphLinkHtml("13MOO",asiCountM,0)%></td>
		<td align="center"><%=graphLinkHtml("13FOO",asiCountF,0)%></td>
		<td align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
	  </tr>
	</table>
	</td>
  </tr>
  
<%
end if
%>
<%
if assetCount > 0 then	' display asset graph options
	SQL = "SELECT  contact.ID, contact.assetTitle FROM contact WHERE activeRecord=true AND contact.groupCode=" & session("memberGroupCode")
	rsDB.Open SQL,assetConn,1,1
	while not rsDB.eof
	'	assetID = rsDB("ID")
		assetTitle = rsDB("assetTitle")
		if isNull(assetTitle) or assetTitle = "" then assetTitle = "No ASSET name on file"
		
		extraGraphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & rsDB("ID") & "A' class='linkSmall'>"
		extraGraphLinkHtml = extraGraphLinkHtml & "<img src='../images/graph_sample_asset.gif' class='imageStyle1' border='0'>"
		extraGraphLinkHtml = extraGraphLinkHtml & "<br>" & assetTitle & "</a>"
		
		
%>
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>" align="center">
			<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
			  <tr>
				<td align="center" width="50" bgColor="#ffcc99" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13O"></a><img src="../images/text_asset.gif" border="0" WIDTH="18" HEIGHT="80"></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><img src='../images/spacer.gif' width='1' height='93'><%=extraGraphLinkHtml%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><%=graphLinkHtml("13AM",asiCountM,rsDB("ID"))%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><%=graphLinkHtml("13AF",asiCountF,rsDB("ID"))%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
			  </tr>
			</table>
			</td>
		  </tr>
  
<%
		
		rsDB.MoveNext
	wend
	rsDB.Close
end if
%>
<%
'if assetCount > 0 then	
	SQL = "SELECT composites.compositeID, composites.title FROM composites WHERE activeRecord=true AND lblVersion = '13C' AND composites.groupCode=" & session("memberGroupCode")
	rsDB.Open SQL,comConn,1,1
	while not rsDB.eof
	'	assetID = rsDB("ID")
		compTitle = rsDB("title")
		if isNull(compTitle) or compTitle = "" then compTitle = "No ASSET name on file"
		
		extraGraphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & rsDB("compositeID") & "C' class='linkSmall'>"
		extraGraphLinkHtml = extraGraphLinkHtml & "<img src='../images/graph_sample_dbcomp.gif' class='imageStyle1' border='0'>"
		extraGraphLinkHtml = extraGraphLinkHtml & "<br>" & compTitle & "</a>"
%>
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>" align="center">
			<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
			  <tr>
				<td align="center" width="50" bgColor="#cccccc" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13O"></a><img src="../images/text_composite.gif" border="0" WIDTH="18" HEIGHT="80"></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><img src='../images/spacer.gif' width='1' height='93'><%=extraGraphLinkHtml%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><%=graphLinkHtml("13CM",asiCountM,rsDB("compositeID"))%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><%=graphLinkHtml("13CF",asiCountF,rsDB("compositeID"))%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
			  </tr>
			</table>
			</td>
		  </tr>  
<%		
		rsDB.MoveNext
	wend
	rsDB.Close
'end if
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

<img src="../images/spacer.gif" width="1" height="400">

</body>
</html>
