<%
'	Ver 3.2 2/20/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true

'	This page is created as an ASP variable which allows these functions:
'	1)	Page create through the autoCreate server scheduled task:
'		(page data assembled and emailed automatically)
'	2)	Page viewed by administrator:
'		(page data assembled and displayed with search and email options)
'	3)	Page emailed by administrator:
'		(page data assembled, extra text added, emailed and then display page with status message and search and email options)

	passLevel = Request.QueryString("passLevel") ' ASI - used for re-direct
	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")

	lastName = session("invLastName")
	ID = session("asiID")
	
	compResults = false ' default setting to display ASI or OASI results
	
	if Request.QueryString("view") = "true" then
		lastName = replace(Request.QueryString("lastName"),"_"," ")
		ID = Request.QueryString("ID")
		
		if ID = "0" then ' look for a group composite results setup info
			groupCode = Request.QueryString("gc")
			lblVersion = Request.QueryString("lbl")
			if (isNumeric(groupCode) and groupCode <> "" ) and lblVersion <> "" then
'				if left(lblVersion) = "13" then lblVersion = mid(lblVersion,3)
				lastName = ""				
				compResults = true
			end if
			
			if not compResults then Response.Redirect("../messages.asp?msgCode=4") ' &task=logout ' No valid records

		end if
		
	end if
	
	if ID = "" or not isNumeric(ID) then Response.Redirect("login_inventory.asp?passLevel=results&task=logout")
	ID = cInt(ID)
	
%>
<!--#include virtual='/ssi/dbconn.asp'-->
<%
	autoCreate = false ' use true for testing
	select case task
		case "auto"
			autoCreate = true
			
'		case "current" ' current report requested
'			autoCreate = true
'		'	check for email address
			
		case else ' verify access allowed
			if not validateAccess(ID) then ' no admin or member clearance, look for individual
'				look for logged in participant
				if session("resultsAccess") then ' participant logged in
'					Verify ID is for this participant				
					if ID <> session("asiID") then response.redirect("../messages.asp?msgCode=3&task=logout")
					else ' no participant logged in
						response.redirect("../messages.asp?msgCode=3&task=logout")
				end if
			end if

	end select
	
'	if not session("passAccess") then Response.Redirect("../admin/login.asp?task=logout")
'	if not session("memberAccess") and not session("passAccess") then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")

%>

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/display_style_scores.asp'-->

<!--#include virtual='/ssi/graph.asp'-->

<%
'	+++++	Define page vars
	frameName = "results"
	tableWidth = 680
	colspan = 2
	
	emailTableWidth = tableWidth
	emailColSpan = colSpan
	
	pageTitle = "Graph"

'	These vars are needed
'	session("invLastName")
'	session("asiID")
'	session("resultsAccess") must = true

'	session("language") = "english"
'	session("language") = "usa"
	if isNull(session("language")) or session("language") = "" then session("language") = "usa"
	session("language") = lCase(session("language"))
	
	Response.ExpiresAbsolute = Now() - 1
	Response.Expires = 0
	Response.CacheControl = "no-cache"
  	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	+++++	Common html blocks
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"

	imgOpen = "<img src='" & getServerImageUrl() & "instruments/images/" & session("language")
	imgClose = ".gif' border='0'>"

'	put style name and score together ex. Intrinsic (4.5)			
	function StyleScore(index) 
		if isNumeric(scores(1,index)) then  
			StyleScore = scores(0,index) & "&nbsp;&nbsp;(" & formatNumber(scores(1,index),1) & ")"'Add .0 to integer scores ex. 4 = 4.0
			if session("language") <> "usa" then
				setUp = "<table border='0' cellPadding='0' cellSpacing='0' width='" & tableWidth & "'>" & chr(10)
				setUp = setUp & "<tr><td width='10'>" & imgOpen & "/results_heading" & scores(3,index) & imgClose & "</td>" & chr(10)
				StyleScore = setUp & "<td align='left'><font color='blue' size='5'>&nbsp;&nbsp;(" & formatNumber(scores(1,index),1) & ")<br>" & spacerPad & "</td></tr><tr><td colspan='2'><img src='" & getServerImageUrl() & "images/spacer.gif' width='1' height='2'></td></tr></table>" & chr(10)
			end if
			else
				StyleScore = "error"
		end if
	end function

'	find style name
	function ScoreName(index)
		ScoreName = scores(0,index)
	end function
	
	if not compResults then ' Display ASI, OASI, ASSET or DB composite results
'		SQL = "SELECT contact.*, userInfo.*, demog.sex FROM (contact INNER JOIN userInfo ON contact.ID = userInfo.ID) INNER JOIN demog ON contact.ID=demog.ID WHERE (((contact.ID) = " & ID & ") AND ((contact.lastName) = """ & lastName & """))"
		SQL = "SELECT contact.firstName, contact.lastName, contact.groupCode, contact.lblDate, contact.lblVersion, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, demog.sex FROM (contact INNER JOIN userInfo ON contact.ID = userInfo.ID) INNER JOIN demog ON contact.ID=demog.ID WHERE contact.ID=" & ID & " AND contact.lastName= """ & lastName & """"
		if lastName = "" then SQL = "SELECT contact.firstName, contact.lastName, contact.groupCode, contact.lblDate, contact.lblVersion, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, demog.sex FROM (contact INNER JOIN userInfo ON contact.ID = userInfo.ID) INNER JOIN demog ON contact.ID=demog.ID WHERE contact.ID = " & ID
	
		if passLevel = "assetResults" then ' ASSET results requested
'			SQL = "SELECT contact.*, userInfo.* FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID WHERE (((contact.ID) = " & ID & ") AND ((contact.lastName) = """ & lastName & """))"
			SQL = "SELECT contact.assetTitle, contact.firstName, contact.lastName, contact.groupCode, contact.lblDate, contact.lblVersion, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID WHERE contact.ID=" & ID & " AND contact.lastName=""" & lastName & """"
			if lastName = "" then SQL = "SELECT contact.assetTitle, contact.firstName, contact.lastName, contact.groupCode, contact.lblDate, contact.lblVersion, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID WHERE contact.ID=" & ID
			rsDB.Open SQL, assetConn, 0,1
			
			else
				if passLevel = "dbCompResults" then ' Database composite results requested
					showSD = true ' displays SD note on page
					SQL = "SELECT composites.title AS firstName, composites.comCount, composites.buildText AS lastName, composites.groupCode, composites.dateAdded AS lblDate, composites.lblVersion, composites.style1, composites.style2, composites.style3, composites.style4, composites.style5, composites.style6, composites.style7, composites.style8, composites.style9, composites.cMean, stanDev.* FROM composites INNER JOIN stanDev ON composites.compositeID=stanDev.compositeID WHERE composites.compositeID=" & ID
					rsDB.Open SQL, comConn, 0,1
								
					else ' Use ASI or OASI record
						rsDB.Open SQL, instConn, 0,1
				end if
		end if
	
		if rsDB.BOF and rsDB.EOF then ' no record found
			rsDB.Close
			set rsDB = nothing
			response.redirect("../messages.asp?msgCode=3&task=logout")
		end if
	
		firstName = rsDB("firstName")
		lastName = rsDB("lastName")
		groupCode = rsDB("groupCode")
		lblDate = rsDB("lblDate")
		lblVersion = rsDB("lblVersion")
	
		call getScores() ' ssi/display_style_scores.asp
			
		select case lblVersion
			case "13R"
				lblVersionText = "Individual Inventory (L-BL ASI)"
				graphColor = application("graphColorDefault")
				if rsDB("sex") = 1 then graphColor = application("graphColorAsiM")
				if rsDB("sex") = 2 then graphColor = application("graphColorAsiF")
				
			case "13O"
				lblVersionText = "Organizational Inventory (L-BL OASI)"
				graphColor = application("graphColorDefault")
				if rsDB("sex") = 1 then graphColor = application("graphColorOasiM")
				if rsDB("sex") = 2 then graphColor = application("graphColorOasiF")

			case "13A"
				lblVersionText = "Situational Evaluation Technique (ASSET)"
				graphColor = application("graphColorAsset")
				assetTitle = rsDB("assetTitle")

			case "13C"
				lblVersionText = "Database Composite"
				graphColor = application("graphColorComposite")
				comTitle = firstName
				comBuildText = lastName
				
				firstName = "" ' reset so 'Prepared for...' text does not display
				lastName = ""
				
				comCount = rsDB("comCount")
				if comCount < 2 then Response.Redirect("../messages.asp?msgCode=6") ' &task=logout ' No valid records
				for c = 1 to 9 ' set 2nd number display to standard deviation scores
					scores(2,c) = "<font color='#996600'>(" & roundOne(rsDB("sdStyle" & c)) & ")"
				next
				scores(2,0) = "<font color='#996600'>(" & roundOne(rsDB("sdcMean")) & ")"
				
			case else
				graphColor = application("graphColorDefault")
				
		end select
			
		rsDB.Close
		
		else ' display group composite results
			firstName = "the group"
			lastName = getGroupName(groupCode) ' functions_extras
'			groupCode set by URL
			lblDate = date()
'			lblVersion set by URL
			
			select case lblVersion
				case "13G"
					lblVersionText = "ASI Composite"
					extraWhereSql = " AND lblVersion='13R'" ' calculate composite
					graphColor = application("graphColorAsiComp") ' graphColor = "cccccc"
		
				case "13M"
					lblVersionText = "Male ASI Composite"
					extraWhereSql = " AND lblVersion='13R' AND sex=1" ' calculate composite
					graphColor = application("graphColorAsiComp") ' graphColorAsiM
		
				case "13F"
					lblVersionText = "Female ASI Composite"
					extraWhereSql = " AND lblVersion='13R' AND sex=2" ' calculate composite
					graphColor = application("graphColorAsiComp") ' graphColorAsiF
		
				case "13GO"
					lblVersionText = "OASI Composite"
					extraWhereSql = " AND lblVersion='13O'" ' calculate composite
					graphColor = application("graphColorOasiComp")
		
				case "13MO"
					lblVersionText = "Male OASI Composite"
					extraWhereSql = " AND lblVersion='13O' AND sex=1" ' calculate composite
					graphColor = application("graphColorOasiComp") ' graphColorAsiM

				case "13FO"
					lblVersionText = "Female OASI Composite"
					extraWhereSql = " AND lblVersion='13O' AND sex=2" ' calculate composite
					graphColor = application("graphColorOasiComp") ' graphColorAsiF
					
			end select
			
			subSql = getCompositeSql(extraWhereSql,groupCode) ' display_style_scores
			rsDB.Open subSql,instConn,1,1
			if not rsDB.BOF and not rsDB.EOF then ' record found
				
				call getScores() ' ssi/display_style_scores.asp
				if isNumeric(scores(1,0)) then scores(1,0) = formatNumber(scores(1,0),2) ' cMean

				rCount = rsDB("rCount") ' count(demog.ID) AS rCount
				if rCount < 2 then Response.Redirect("../messages.asp?msgCode=6") ' &task=logout ' No valid records
				
'				avgAge = roundOne(rsDB("avgAge"))
'				avgEdu = roundOne(rsDB("avgEdu"))
				
'				++++++ standard dev set
'				sdPercent = round(( rsDB("rCount") / subCount ) * 100,0)
'				SDev = square root of[ (sum of Xsquared -((sum of X)*(sum of X)/N))/ (N-1)) ]
				showSD = true ' displays SD note on page
'				sdAge = roundOne(rsDB("sdAge"))
'				sdEdu = roundOne(rsDB("sdEdu"))					
				for c = 1 to 9 ' set 2nd number display to standard deviation scores
					scores(2,c) = "<font color='#996600'>(" & roundOne(rsDB("sdStyle" & c)) & ")"
				next
				scores(2,0) = "<font color='#996600'>(" & roundOne(rsDB("sdcMean")) & ")"
				
'				else ' no record found
'					showCompositeRow = "<tr><td colspan='" & colSpan & "'>No record found</td></tr>" & chr(10)
			end if
			rsDB.Close
	end if
	
	set rsDB = nothing
	
'	++++++++++++++ CODE relocated here 12/16/2008 to allow the frequentText to be IS/ARE sensitive

'	+++++	Create block2Data, graph image + scores and name info
'	Original scores() array needed to create the graph. SORT ONLY AFTER HERE
'	Create graph and get graphName
	set Image = Server.CreateObject("AspImage.Image") ' Set Image here, not in function because the AspImage object can only be created once
	graphName = createGraph(graphColor,graphColor2,brushStyle,"large") ' ssi/graph.asp, draws and saves graph then returns the graph name
	set Image = nothing
'	graphName used by sendEmailImage() also

'	Add graph to html or embed for email
	imageUrl = "../" ' local web
	if session("onWeb") then imageUrl = "http://www." & application("domainName") & "/"
	newGraphUrl = imageUrl & "results/graphs/" & graphName
	imagePath = server.MapPath("/results/graphs") & "\" & graphName ' used in sendEmailImage
'	Response.Write ("<br>imagePath=" & imagePath)
	
	dim imageArray(0,1) ' image only
	imageArray(0,0) = imagePath
	imageArray(0,1) = graphName

'	+++++	Create block3Data, scores and name info
	call sortScores() ' sort entire scores() array from higest to lowest : ssi/display_style_scores.asp

'	+++++	Finds scores that are within 0.5 of the highest score
'			(Scores must be sorted before using this routine)
	theSplit = 1 ' number of styles used most frequently, 1 by default
	for counter1 = 2 to 9
		if (cdbl(scores(1,1)) - cdbl(scores(1,counter1))) < .5 then
			theSplit = counter1
		end if
	next
'	theSplit = 2 ' temp
'	++++++++++++++ CODE relocated end
		
	select case lblVersion
		case "13R"
			ASI = true
			frequentText = "The following styles are the ones you tend to use most frequently:"
			if theSplit = 1 then frequentText = "The following style is the one you tend to use most frequently:"
			limitText = "Although the styles that you use most frequently are very useful and important, you should be aware that they have potential limitations.&nbsp; This is particularly the case when individuals rely upon them to the exclusion of other styles:"
			discripText = "The following styles are the ones you tend to use less frequently. Individuals who use these styles gain certain benefits that you may be foregoing unnecessarily:"
			closeText = "As you consider your unique Individual Achieving Styles Profile, please remember that Achieving Styles are learned, not innate.<br>&nbsp;<br>You can increase your available range of Achieving Styles by learning more about each style and practicing those that you seldom use now but would like to use more."
			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_asi_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_asi_ftext" & imgClose
				limitText = imgOpen & "/results_asi_ltext" & imgClose
				discripText = imgOpen & "/results_asi_dtext" & imgClose
				closeText = imgOpen & "/results_asi_ctext" & imgClose
			end if
			
		case "13O"
			ASI = false
			frequentText = "The following styles are the ones that the organization tends to reward most frequently:"
			if theSplit = 1 then frequentText = "The following style is the one that the organization tends to reward most frequently:"
			limitText = "Although the styles that the organization rewards most frequently are very useful and important, be aware that they have the following potential limitations. This is particularly the case when organizations reward those styles to the exclusion of other styles:"
			discripText = "The following styles are the ones the organization tends to reward less frequently. Organizations which reward these styles gain certain benefits that this organization may be foregoing unnecessarily:"
			closeText = "As you consider the organization's unique Organizational Achieving Styles Profile, please remember that rewarding other Achieving Styles may offer the organization a more complete repertoire of behaviors. A more complete repertoire of behaviors will be extremely useful in a dynamic, global environment."
			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_oasi_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_oasi_ftext" & imgClose
				limitText = imgOpen & "/results_oasi_ltext" & imgClose
				discripText = imgOpen & "/results_oasi_dtext" & imgClose
				closeText = imgOpen & "/results_oasi_ctext" & imgClose
			end if
			
		case "13A"
			ASI = false
			frequentText = "Asset:<br>The following styles are the ones that the task tends to reward most frequently:"
			if theSplit = 1 then frequentText = "Asset:<br>The following style is the one that the task tends to reward most frequently:"
			limitText = "Asset:<br>Although the styles that the task rewards most frequently are very useful and important, be aware that they have the following potential limitations. This is particularly the case when tasks reward those styles to the exclusion of other styles:"
			discripText = "Asset:<br>The following styles are the ones the task tends to reward less frequently. Organizations which reward these styles gain certain benefits that this organization may be foregoing unnecessarily:"
			closeText = "Asset:<br>As you consider the task's unique Achieving Styles Profile, please remember that rewarding other Achieving Styles may offer the task a more complete repertoire of behaviors. A more complete repertoire of behaviors will be extremely useful in a dynamic, global environment."
			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_asset_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_asset_ftext" & imgClose
				limitText = imgOpen & "/results_asset_ltext" & imgClose
				discripText = imgOpen & "/results_asset_dtext" & imgClose
				closeText = imgOpen & "/results_asset_ctext" & imgClose
			end if
			
		case "13G", "13M", "13F", "13GO", "13MO", "13FO"
			ASI = false
			frequentText = "Group composite:<br>The following styles are the ones that the group tends to reward most frequently:"
			if theSplit = 1 then frequentText = "Group composite:<br>The following style is the one that the group tends to reward most frequently:"
			limitText = "Group composite:<br>Although the styles that the group rewards most frequently are very useful and important, be aware that they have the following potential limitations. This is particularly the case when groups reward those styles to the exclusion of other styles:"
			discripText = "Group composite:<br>The following styles are the ones the group tends to reward less frequently. Groups which reward these styles gain certain benefits that this group may be foregoing unnecessarily:"
			closeText = "Group composite:<br>As you consider the group composite's unique Achieving Styles Profile, please remember that rewarding other Achieving Styles may offer the group a more complete repertoire of behaviors. A more complete repertoire of behaviors will be extremely useful in a dynamic, global environment."
			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_oasi_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_oasi_ftext" & imgClose
				limitText = imgOpen & "/results_oasi_ltext" & imgClose
				discripText = imgOpen & "/results_oasi_dtext" & imgClose
				closeText = imgOpen & "/results_oasi_ctext" & imgClose
			end if
			
		case "13C"
			ASI = false
			frequentText = "Database composite:<br>The following styles are the ones that the group tends to reward most frequently:"
			if theSplit = 1 then frequentText = "Database composite:<br>The following style is the one that the group tends to reward most frequently:"
			limitText = "Database composite:<br>Although the styles that the group rewards most frequently are very useful and important, be aware that they have the following potential limitations. This is particularly the case when groups reward those styles to the exclusion of other styles:"
			discripText = "Database composite:<br>The following styles are the ones the group tends to reward less frequently. Groups which reward these styles gain certain benefits that this group may be foregoing unnecessarily:"
			closeText = "Database composite:<br>As you consider the group composite's unique Achieving Styles Profile, please remember that rewarding other Achieving Styles may offer the group a more complete repertoire of behaviors. A more complete repertoire of behaviors will be extremely useful in a dynamic, global environment."
			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_oasi_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_oasi_ftext" & imgClose
				limitText = imgOpen & "/results_oasi_ltext" & imgClose
				discripText = imgOpen & "/results_oasi_dtext" & imgClose
				closeText = imgOpen & "/results_oasi_ctext" & imgClose
			end if
		
		case else
			response.redirect("../messages.asp?msgCode=5") ' &task=logout

	end select
	
	prepText = "&nbsp;"
	dateText = "&nbsp;"
	if isDate(lblDate) then dateText = "Date:&nbsp;" & lblDate
	
	gcText = "Group " & groupCode & ":&nbsp;ID " & ID & ":&nbsp;" & lblVersionText
	if compResults then gcText = "Group " & groupCode & " " & lblVersionText & " : " & rCount & " records"
	if passLevel = "assetResults" then gcText = "Group " & groupCode & " " & lblVersionText & "<br>ID# " & ID & "A : " & assetTitle
	if passLevel = "dbCompResults" then gcText = "<b>" & lblVersionText & ": " & comTitle & "</b><br>" & comBuildText & "<br>Group " & groupCode & ": ID# " & ID & "C : " & comCount & " records"
	
	analysisText = "<u>Achieving Styles Profile Analysis</u>"
	
	if session("language") = "usa" then
		if firstName <> "" then prepText = "Prepared for " & firstName & "&nbsp;" & lastName
	
		else
			analysisText = imgOpen & "/results_11" & imgClose
			if firstName <> "" then prepText = imgOpen & "/results_12" & imgClose & "<br>" & firstName & "&nbsp;" & lastName
			
	end if ' session("language") = "usa"
	
	showLanguages = true ' for ssi/banner.asp - top banner only
	
	pageTitle = application("companyInitials") & ": " & lblVersionText & " results for " & firstName & " " & lastName

'	Email report form fields
	formSubmitted = checkNull(Request.Form("formSubmitted"),"t/f") ' functions_formatting
	defaultSingleEmailSubject = pageTitle' & " : Group " & groupCode' " & groupCode & " activity status"' & application("domainName")
	singleEmailSubject = defaultSingleEmailSubject
	singleEmail = leaderEmail
	if formSubmitted then ' get form fields
		singleEmail = checkNull(Request.Form("singleEmail"),"memo")
		singleEmailSubject = checkNull(Request.Form("singleEmailSubject"),"memo")
		singleEmailBody = checkNull(Request.Form("singleEmailBody"),"memo")
		if isNull(singleEmailSubject) or singleEmailSubject = "" then singleEmailSubject = defaultSingleEmailSubject
		
		emailReport = checkNull(Request.Form("emailReport"),"t/f") ' functions_formatting
	end if ' emailReport

'	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}    
</style>

<script language="JavaScript">
<!--
//	popup window opener 6/1/5
	var newPopupWindow
	function openPopupWindow(pageName,windowHeight,windowWidth) {
		
		if (!newPopupWindow || newPopupWindow.closed) {
			newPopupWindow=window.open( pageName ,'popup_window','scrollbars,resizable,status,height=' + windowHeight + ',width=' + windowWidth + ',screenX=260,screenY=160' );
			if (!newPopupWindow.opener) {
				newPopupWindow.opener = window;
				}
			} else {
				newPopupWindow.location.href = pageName;
				newPopupWindow.focus();
			}
		} // openPopupWindow
//-->
</script>

</head>

<body background="../images/background.gif">

<!-- Prepare to display results  -->

<!--#include virtual='/ssi/banner.asp'-->

<%
			if Request.QueryString("type") <> "print" then
'				Display 'email page' links and info
				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())

'				Display 'printer friendly' link		
				if not compResults then ' Display ASI, OASI, ASSET or DB composite results
					Response.Write("<div align='center'><a href='" & frameName & ".asp?type=print&passLevel=" & passLevel & "&view=true&lastName=" & lastName & "&ID=" & ID & "' target='_blank'><img src='../images/system/icon_printer_friendly.png' border='0'></a></div>" & chr(10))
					else
						Response.Write("<div align='center'><a href='" & frameName & ".asp?type=print&passLevel=" & passLevel & "&view=true&ID=0&gc=" & groupCode & "&lbl=" & lblVersion & "' target='_blank'><img src='../images/system/icon_printer_friendly.png' border='0'></a></div>" & chr(10))
				end if

			end if
%>


<%
'	+++++	Set up html block html
	subTableWidth = 680
	reportPageTitle = "" ' not used
	autoEmailSubject = defaultSingleEmailSubject ' application("companyInitials") & " group " & groupCode & " graph"
	completeReportPage = "" ' reset.  Will contain all report data in html form
	block1Data = "" ' user text and leadership model image
	block2Data = "" ' graph image + scores and name info
'	block3Data = "" ' 
	block4Data = "" ' Frequently used skills
	block5Data = "" ' Limitations of frequently used skills
	block6Data = "" ' Skills used less frequently
	block7Data = "" ' Closing info

	tableSetup = "<div align='center' class='breakHere'><center>" & chr(10) & "<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='" & subTableWidth & "'>" & chr(10)
	tableSetup2 = "<div align='center' class='breakHere'><center>" & chr(10) & "<table class='tableStyle2m' border='0' cellPadding='0' cellSpacing='0' width='90%' align='center'>"
	
	if session("language") <> "usa" then tableSetup2 = "<div align='center' class='breakHere'><center>" & chr(10) & "<table class='tableStyle2m' border='0' cellPadding='0' cellSpacing='0' width='610' align='center'>"
	
'	set spacer for style value 	
	if session("language") = "english" then spacerPad = ""'<br><img src='" & getServerImageUrl() & "images/spacer.gif' width='1' height='2'>"
	if session("language") = "thai" then spacerPad = "" '<br><img src='" & getServerImageUrl() & "images/spacer.gif' width='1' height='19'>"

'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block1Data, user text and leadership model image
	showLanguages = false ' reset for ssi/banner.asp - show language flags on top banner only
	if session("language") = "usa" then ' only display leadership model fo USA version
		block1Data = "<font class='fontHeading'>&nbsp;<br>" & analysisText & "</font><br>"
		block1Data = block1Data & "<font class='fontlarge'>" & prepText & "<br></font><font class='fontMed'>" & gcText & "<br>" & dateText & "</font>" & chr(10)
		block1Data = block1Data & "<br>&nbsp;<br><img src='" & getServerImageUrl() & "images/connectivemodel_large.gif' width='500' height='500' alt='Connective Leadership Model'>"
		block1Data = block1Data & "<br><font class='fontHeading'>&nbsp;<br><u>The L-BL Achieving Styles Model</u></font>"
		block1Data = block1Data & "<br>&nbsp;<br>&nbsp;"
		
		block1Data = tableSetup & "<tr><td align='center'>" & block1Data & "</td></tr>" & chr(10) & getBlockHtmlCloseTable()' & "&nbsp;"

	end if ' session("language") = "usa"
'	Response.Write(block1Data)

'	+++++	Create block2Data, graph image + scores and name info
'	Original scores() array needed to create the graph. SORT ONLY AFTER HERE
'	Create graph and get graphName
'	set Image = Server.CreateObject("AspImage.Image") ' Set Image here, not in function because the AspImage object can only be created once
'	graphName = createGraph(graphColor,graphColor2,brushStyle,"large") ' ssi/graph.asp, draws and saves graph then returns the graph name
'	set Image = nothing
'	graphName used by sendEmailImage() also

'	Add graph to html or embed for email
'	imageUrl = "../" ' local web
'	if session("onWeb") then imageUrl = "http://www." & application("domainName") & "/"
'	newGraphUrl = imageUrl & "results/graphs/" & graphName
'	imagePath = server.MapPath("/results/graphs") & "\" & graphName ' used in sendEmailImage
'	Response.Write ("<br>imagePath=" & imagePath)
	
'	dim imageArray(0,1) ' image only
'	imageArray(0,0) = imagePath
'	imageArray(0,1) = graphName

'	++++++	Add graph to html
	block2Data = "<tr><td align='center'><img src='<!--replaceUrl-->' border='0'></td></tr>" & chr(10)

	block2DataEmbed = replace(block2Data,"<!--replaceUrl-->",graphName) ' Prepare graph to be embedded in an email
	block2Data = replace(block2Data,"<!--replaceUrl-->",newGraphUrl) ' prepare graph for html

'	++++++++++++++ CODE relocated 12/16/2008 to allow the frequentText to be IS/ARE sensitive
'	+++++	Create block3Data, scores and name info
'	call sortScores() ' sort entire scores() array from higest to lowest : ssi/display_style_scores.asp
'	++++++++++++++ CODE relocated end
	 
	block2Data = block2Data & "<tr><td align='center'>&nbsp;<br>" & displayScores(570) & "</td></tr>" & chr(10) '../ssi/display_style_scores.asp
	if showSD then block2Data = block2Data & "<tr><td align='center'><small><font color='#996600'>* Numbers in parenthesis are the Standard Deviation</font></small></td></tr>" & chr(10)
	block2Data = block2Data & "<tr><td align='center'>&nbsp;<br><font class='fontHeading'>" & analysisText & "</font><br>"
	block2Data = block2Data & "<font class='fontlarge'>" & prepText & "<br></font><font class='fontMed'>" & gcText & "</font></td></tr>" & chr(10)
	block2Data = block2Data & "<tr><td>&nbsp;<br>&nbsp;</td></tr>" & chr(10)
	
	block2Data =  getBlockHtmlBanner() & tableSetup & block2Data & getBlockHtmlCloseTable()' & "&nbsp;"
'	Response.Write(block2Data)

'	++++++++++++++ CODE relocated 12/16/2008 to allow the frequentText to be IS/ARE sensitive
'	+++++	Finds scores that are within 0.5 of the highest score
'			(Scores must be sorted before using this routine)
'	theSplit = 1 ' number of styles used most frequently, 1 by default
'	for counter1 = 2 to 9
'		if (cdbl(scores(1,1)) - cdbl(scores(1,counter1))) < .5 then
'			theSplit = counter1
'		end if
'	next
'	++++++++++++++ CODE relocated end

'	+++++	Prepare to create narrative text

'	+++++	Create block4Data, Frequently used skills
	block4Data = "<tr><td class='fontLarge'>" & frequentText & "</td></tr>" & chr(10)
	for counter = 1 to theSplit ' theSplit=number of styles used most frequently
		block4Data = block4Data & "<tr><td>"
		block4Data = block4Data & "&nbsp;<br><font color='blue' size='5'>"
		block4Data = block4Data & StyleScore(counter) ' function
		block4Data = block4Data & "</font></td></tr>" & chr(10)
		block4Data = block4Data & "<tr><td>"
		
		if ASI then
			block4Data = block4Data & StrengthASI(counter)
			else
				block4Data = block4Data & StrengthOASI(counter)
		end if
		block4Data = block4Data & "</td></tr>" & chr(10)
	next
	
	block4Data = block4Data & "<tr><td align='center'><img src='" & getServerImageUrl() & "images/div_curly.gif' width='40' height='19'></td></tr>"
	
	block4Data = tableSetup2 & block4Data & getBlockHtmlCloseTable()
	block4Data = getBlockHtmlBanner() & block4Data
'	Response.Write(block4Data)

'	+++++	Create block5Data, Limitations of frequently used skills
	block5Data = "<tr><td class='fontLarge'>" & limitText & "</td></tr>" & chr(10)
	for counter = 1 to theSplit
		block5Data = block5Data & "<tr><td>"
		block5Data = block5Data & "&nbsp;<br><font color='blue' size='5'>"
		block5Data = block5Data & StyleScore(counter)' function
		block5Data = block5Data & "</font></td></tr>" & chr(10)
		block5Data = block5Data & "<tr><td>"
		if ASI then
			block5Data = block5Data & LimitationsASI(counter)
			else
				block5Data = block5Data & LimitationsOASI(counter)
		end if
		block5Data = block5Data & "</td></tr>" & chr(10)
	next
	
	block5Data = block5Data & "<tr><td align='center'><img src='" & getServerImageUrl() & "images/div_curly.gif' width='40' height='19'></td></tr>"
	
	block5Data = tableSetup2 & block5Data & getBlockHtmlCloseTable()
'	Response.Write(block5Data)

'	+++++	Create block6Data, Skills used less frequently
	if theSplit < 9 then
		block6Data = "<tr><td class='fontLarge'>" & discripText & "</td></tr>" & chr(10)
		for counter = (theSplit + 1) To 9 ' skills used less frequently
			block6Data = block6Data & "<tr><td>"
			block6Data = block6Data & "&nbsp;<br><font color='blue' size='5'>"
			block6Data = block6Data & StyleScore(counter)' function
			block6Data = block6Data & "</font></td></tr>" & chr(10)
			block6Data = block6Data & "<tr><td>"
			if ASI then
				block6Data = block6Data & UnusedASI(counter)
				else
					block6Data = block6Data & UnusedOASI(counter)
			end if
			block6Data = block6Data & "</td></tr>" & chr(10)
		next
	
		block6Data = block6Data & "<tr><td align='center'><img src='" & getServerImageUrl() & "images/div_curly.gif' width='40' height='19'></td></tr>"
	
		block6Data = tableSetup2 & block6Data & getBlockHtmlCloseTable()
	end if
'	Response.Write(block6Data)
	
'	+++++	Create block7Data, Closing info
	block7Data = "<tr><td><p>" & closeText & "</p></td></tr>" & chr(10)
'	block7Data = block7Data & "<tr><td align='center'>&nbsp;<br><img src='" & getServerImageUrl() & "images/pencil.gif' width='270' height='20'></td></tr>"
	block7Data = tableSetup2 & getBlockHtmlBanner() & block7Data & "</td></tr>" & getBlockHtmlCloseTable()
	
'	+++++++++++++++++++++++++++++++++++++++
'	+++++	Create report options form html for admin page
	reportFormOpenHtml =					  "<form method='post' action='" & frameName & ".asp?passLevel=" & passLevel & "&view=true&lastName=" & lastName & "&ID=" & ID & "' name='reportForm' id='reportForm'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='formSubmitted' value='true'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='emailReport' value='false'>" & chr(10)
		
	reportFormCloseHtml = "</form>" & chr(10)

'	+++++	Create email report to an address form html for admin page
	emailFormHtml = makeEmailFormHtml(ID,frameName,emailColSpan,singleEmail,singleEmailSubject,singleEmailBody) ' functions_formatting

'	+++++++++++++++++++++++++++++
'	+++++	Create html for all pages
	completeReportPage = block1Data & block2Data & block3Data & block4Data & block5Data & block6Data & block7Data
	completeReportPageEmbed = block1Data & block2DataEmbed & block3Data & block4Data & block5Data & block6Data & block7Data
	
	if emailReport then ' email report to a single email address
		if not isNull(parseEmail(singleEmail)) then	' valid email address ' ssi/functions_formatting		
			if isNull(singleEmailSubject) then singleEmailSubject = defaultSingleEmailSubject

			singleEmailBodyHtml =						"<tr>" & chr(10)
		'	singleEmailBodyHtml = singleEmailBodyHtml & "  <td colspan='" & emailColSpan & "'>&nbsp;<br>" & parseCR(singleEmailBody) & "<br>&nbsp;</td>" & chr(10)
			singleEmailBodyHtml = singleEmailBodyHtml & "  <td colspan='" & emailColSpan & "'>" & parseCR(singleEmailBody) & "</td>" & chr(10)
			singleEmailBodyHtml = singleEmailBodyHtml & "</tr>" & chr(10)
			if isNull(singleEmailBody) then singleEmailBodyHtml = ""

'			+++++	Assemble page to email
			htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & singleEmailBodyHtml & getBlockHtmlCloseTable() & completeReportPage & getBlockHtmlFooter()
			htmlEmailMessageEmbed = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & singleEmailBodyHtml & getBlockHtmlCloseTable() & completeReportPageEmbed & getBlockHtmlFooter()

'			Response.Write ( htmlEmailMessage )
		
'			+++++	Email report to single email address
			if sendEmailImage(imageArray,singleEmail, Application("mainEmail"),singleEmailSubject,htmlEmailMessageEmbed,0) then msgCode = 2 ' report emailed ' ssi/functions_formatting
'			+++++	Email copy of report to the site admin
'			if sendEmailImage(imageArray,application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessageEmbed,0) and msgCode <> 2 then msgCode = 3 ' ssi/functions_formatting
'			call sendEmailImage(imageArray,application("mainEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessageEmbed,0) ' ssi/functions_formatting

			else
				msgCode = 1 ' not valid email address
		end if
	end if

'	+++++	Prepare status messages
	select case msgCode
		case "1"
			msgText = "Please enter a valid email address to send the results to.<br>&nbsp;"
		case "2"
			msgText = "The results have been emailed to " & singleEmail & " <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "3"
			msgText = "The results have been emailed to " & application("adminEmail") & " <font color='#009900'>successfully</font>.<br>&nbsp;"
		case else
			msgText = ""
	end select

'	+++++	Display message text if needed
	if msgText <> "" then
		Response.Write("</td></tr>")
		call displayMsg(msgText) ' functions_extras
		Response.Write("<tr><td colspan='" & colSpan & "' align='center'>" & chr(10))
	end if
	
	set rsDB = Nothing
	
	if autoCreate then ' do automated task 
'		+++++	Assemble page to email
		autoEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & completeReportPageEmbed & getBlockHtmlFooter()
'		Response.Write ( autoEmailMessage )

'		+++++	Email copy of report to the site admin
	'	call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		call sendEmail(application("mainEmail"), makeValidEmail(singleEmail),singleEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting

		if task = "current" then ' leader requested single email
'			+++++	Email report to single email address
			msgCode = 1
			if not isNull(parseEmail(leaderEmail)) then
				if sendEmail(leaderEmail, Application("mainEmail"),singleEmailSubject,autoEmailMessage,0) then msgCode = 2 ' report emailed ' ssi/functions_formatting
	
	'			call sendEmail(application("adminEmail"), leaderEmail,autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
				if msgCode = 2 then Response.Redirect("../" & application("cartFolder") & "/group_menu.asp?msgCode=1")
			end if
		end if
		
		Response.Write("Group " & groupCode & " results created") ' scheduled task run response message

		else ' display page in browser with extra report options 
			Response.Write(reportPageTitle & completeReportPage & getBlockCrLfHtml(colSpan))
			
			if Request.QueryString("type") <> "print" then
'				Display 'email page' links and info
				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())

'				Display 'printer friendly' link		
				if not compResults then ' Display ASI, OASI, ASSET or DB composite results
					Response.Write("<div align='center'><a href='" & frameName & ".asp?type=print&passLevel=" & passLevel & "&view=true&lastName=" & lastName & "&ID=" & ID & "' target='_blank'><img src='../images/system/icon_printer_friendly.png' border='0'></a></div>" & chr(10))
					else
						Response.Write("<div align='center'><a href='" & frameName & ".asp?type=print&passLevel=" & passLevel & "&view=true&ID=0&gc=" & groupCode & "&lbl=" & lblVersion & "' target='_blank'><img src='../images/system/icon_printer_friendly.png' border='0'></a></div>" & chr(10))
				end if

			end if
	end if

	if Request.QueryString("type") <> "print" then ' display footer
%>
		<!--#include virtual='/ssi/footer.asp'-->
<%
	end if
%>
</body>
</html>
<%

' The following styles are the ones you tend to use most frequently:
function StrengthASI(index) 
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "You are very self-motivated. You do not wait for others to help you. You look within yourself both for motivation and for standards of excellence. Even when others assure you that the job you have done is good enough, you are often dissatisfied, particularly if you do not feel you have given it your best shot. You enjoy the sense of autonomy that comes from not having to rely on others. Being in control of yourself and how you do the task gives you a sense of intellectual and creative freedom. You look within yourself for the resources to perform any given task. Tasks that represent a real challenge interest you regardless of whether or not you will receive any external reward. Doing a task well is reward enough for you. You know what needs to be done, and you usually can articulate that vision for others."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength1.gif'>" end if
		case "2"'Competitive
			temp = "You get tremendous satisfaction from performing a task better than anybody else. Being " & chr(34) & "number one" & chr(34) & " is what counts for you. Competition motivates you to do your best. It turns you on. Oftentimes, if a situation does not involve a competitive element, you lose interest. To avoid this, you frequently try to turn non-competitive situations into contests. If you do not come in first, you are disappointed, but not discouraged. You go back again and again, until you finally succeed."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength2.gif'>" end if
		case "3"'Power
			temp = "You like to be in charge of everything: the agenda, the task, events, people and resources. Leadership positions attract you and give zest and meaning to your activities. You have much less interest in situations that require you to be a follower, since you usually feel that you can do better than the current leader. You are very good at coordinating and organizing people and events. You know how to commandeer resources and use them to take control and get things done. Most of the time, you understand and act upon the need for delegating tasks to others. When you delegate, however, you tend to keep control of the end result. Since you do not relinquish responsibility for the task, you tend to monitor the delegated activity rather closely."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength3.gif'>" end if
		case "4"'Personal
			temp = "You tend to rely on yourself, using your personality, intelligence, wit, humor, charm, personal appearance, family background, and previous achievements as instruments for further success. You enjoy public speaking and usually can convince others to help in your task. You have a flair for dramatic gestures and symbolism, selecting just the right symbol to convey the core meaning and importance of your task. Your knack for taking counter-intuitive, or unexpected, action takes both your supporters and opponents by surprise and captivates their imaginations. You have a highly-developed sense of timing. You know how to use ritual and costume to communicate your message. You are very persuasive and use well-honed negotiating skills to resolve conflicts."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength4.gif'>" end if
		case "5"'Social
			temp = "Your basic approach to accomplishing things involves selecting other people whose special skills are relevant to the task at hand. You like to do things through other people, and you always recognize the connections between people and tasks. You keep good mental notes about the specific talents, knowledge and contacts of all your associates and easily link them to appropriate tasks. You have strong political and networking skills, which you call upon comfortably. You keep in touch with a large network of people, who feel remembered, liked and ready to help you. You gladly put associates who need assistance in touch with just the right helper. You are more likely to pick up the telephone and call someone for information than to go to the library or database to dig it out for yourself. Your network is your database."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "You know how to make other people feel that you are counting on them. Your confidence in others makes them feel they can do the task, even if they have no specifically relevant experience. You entrust your goals and tasks to others and believe they can accomplish the task as well as, or even better than, you can on your own. When you give a task to an associate, you generally expect that person to come through with minimal supervision. Your entrusting style usually has the effect of empowering those on whom you rely, although, at the outset, they may quietly wish you would give them more explicit directions and advice. Nonetheless, you are very good at bringing out the best in others. In most cases, you simply expect everyone around you to help with your tasks. You use leadership through expectation. You are less concerned than the social achiever/leader about selecting just the right person for a specific task, because you simply believe that people will reach within themselves to live up to your flattering expectations."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "You enjoy accomplishing a task by doing it with others, from a single collaborator to a team. Faced with a task, your first response is to call on one or several others to participate in the project. You feel an added surge of enthusiasm and creativity when you do things with others. Working in isolation rarely turns you on, and you usually try to avoid it. You like the camaraderie of working with others and feel devoted to the group and its goals. You are willing to do your portion of the work, but you also expect to receive your fair share of the prize. If the team does not succeed, you accept your proper measure of responsibility."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength7.gif'>" end if
		case "8"'Contributory
			temp = "You prefer to work behind the scenes to help others accomplish their tasks. You take satisfaction from doing your part well so that the other person or group is successful. You know that your contribution has made a difference to the other party's success, and this gives you a satisfying sense of accomplishment. You see yourself as a partner in the other person's task, but you also understand that the major accomplishment belongs to the other person. You are pleased to participate in important undertakings and often volunteer to help others whose goals you respect."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "You get a real sense of accomplishment from the success of others with whom you identify. You know how to be a good mentor, offering encouragement and guidance to others. You are happy to support other individuals and groups with reassurance, direction and praise, but you do not get into the act yourself. You feel very comfortable as a spectator or supporter of someone who is the main achiever, rather than as a direct participant in the task. Your sense of pride in the success of others is sufficient reward; you do not need to take credit for their accomplishments."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength9.gif'>" end if
	end select							 
	StrengthASI = temp
end function

function StrengthOASI(index) 
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "This group is very self-motivated. Most people in the group do not wait for others to help them. The group looks within itself both for its own motivation and standards of excellence. The group enjoys the sense of autonomy that comes from not relying on others. Being in control of themselves and how they do the task gives the group a sense of intellectual and creative freedom. Even when others assure them that the job they have done is good enough, they are often not completely satisfied, particularly if they do not feel they have given it their best shot. The group looks within itself for the resources to perform any given task, as well as for the evaluation of its performance. Tasks that represent a real challenge interest this group regardless of whether or not the group members will receive any external reward. Doing a task well is reward enough for you."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "This group gets tremendous satisfaction from performing a task better than any other group. Being 'number one' is what counts for this group. Competition motivates the members to do their best. It turns them on. Oftentimes, if a situation does not involve a competitive element, the group loses interest. To avoid this, the group frequently turns non-competitive situations into contests. If the group does not come in first, the members are disappointed, but not discouraged. They go back again and again, until they finally succeed."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "This group likes to be in charge. Leadership positions attract this group and give meaning to their activities. The group has much less interest in situations that require the group to be a follower, since the group usually feels that it can do better than the current front runners. This group is very good at coordinating and organizing people and events. The group knows how to commandeer resources and use them to take control. Most of the time, the group understands and acts upon the need for delegating tasks to others. When the group delegates tasks, however, it still maintains control over the end result. Since the group does not relinquish responsibility for the task, it closely monitors the activities of the group or individual to whom it has delegated the task."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "This group tends to be self reliant. Its members use their personalities, intelligence, wit, humor, charm, personal appearance, family background, and previous achievements as instruments for further success. The members enjoy public speaking and usually can convince their audience to help the group accomplish its task. Group members have a flair for dramatic gestures and symbolism, selecting just the right symbol to convey the importance and central meaning of their task. Their knack for taking counter-intuitive or unexpected action surprises their supporters and opponents. Their charismatic approach attracts other people. The group has a highly developed sense of timing. Group members know how to utilize ritual and costume to convey the meaning and importance of their cause to their audience. Group members are very persuasive and use well-honed negotiation skills to resolve conflicts. Because Personal groups make their tasks so attractive and exciting, others like to work with them."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "This group is skilled in selecting other people whose special skills are relevant to the task at hand. The group knows how to do things through other people and always recognizes the connections between people and tasks. Group members have strong networking and political skills, which they call upon comfortably. They maintain connections with many people and put many of their 'contacts' in touch with one another. Group members are more likely to pick up the telephone and call an associate(s) for help than go to the library or database to dig out the information for themselves. Their network is their database. This group has strong political skills which it uses to good advantage. The group believes it's not 'what you know, but whom you know' that counts."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "This group knows how to make other people feel that the group is counting on them. The confidence the group displays in others makes the people they call upon feel they can do the task. The group entrusts its goals and tasks to individuals and groups whom they believe can accomplish these assignments as well as, or even better than, the group can on its own. When the group assigns a task to an associate(s), it generally expects that party to perform with minimal supervision. The group's entrusting style ordinarily has the effect of empowering those on whom they rely. Those who are given such assignments, however, may quietly wish at the outset for more explicit directions and advice. Nonetheless, the group has a talent for bringing out the best in others. In most cases, group members simply expect everyone around them to help with the group's tasks. The group uses leadership through expectation. Entrusting groups are less concerned than Social groups about selecting just the right person for a specific task, because they expect people to reach within themselves to live up to the group's flattering expectations."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "This group's favorite way of accomplishing a task is to do it as a team project. Faced with a task, the group's first response is to call some or all of its members together to brainstorm about the project. The group feels an added surge of enthusiasm and creativity when the members work together on things. Group members do not like to work in isolation and usually try to avoid it. They enjoy the camaraderie of working with others and prefer team work over the solitude of doing things individually. Group members are willing to do their fair share of the work, but they also expect to receive their fair share of the prize. If the team does not succeed, each member accepts his or her portion of responsibility."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "This group enjoys working behind the scenes to help others accomplish their tasks. Contributory groups excel in staff functions. Group members do their part so well that the party they help is usually successful. The group knows that its contribution to other associates' tasks has been a major factor -- sometimes even the critical difference -- in the successful completion of those projects, and this gives the group a sense of accomplishment. Group members see themselves as contributors to the other party's task, but they are always aware that the major accomplishment belongs to the other party. Group members are always pleased to participate in important projects and often volunteer to help other individuals or groups whose purpose they respect."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "This group derives a real sense of accomplishment when the people or group with whom it identifies succeeds. Group members know how to be good mentors, offering encouragement and guidance to others. Group members eagerly support others with reassurance, guidance, and praise, but do not get into the act themselves. When others with whom they strongly identify succeed, group members feel a real sense of accomplishment themselves. They feel very comfortable being spectators or supporters of others who are the main achievers rather than engaging in action that leads to direct achievement of their own. Members try to offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	StrengthOASI = temp
end function

'styles you use frequently are important,  be aware that they have potential Limitations.
function LimitationsASI(index) 
	select case scores(3,index)
		case "1"'Intrinsic"
			temp = "People who prefer this style often push themselves to unrealistic or unnecessary standards of perfection. As a result, they may spend more time and energy on a task than it is worth. Because they like to do things their own way, people who use this style prefer not to ask for help. As a result, they often take the full brunt of the responsibility and resist delegating parts of the task that others could do equally well or better. People who use this style may cut themselves off from the ideas and other kinds of help and support that others might contribute."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation1.gif'>" end if
		case "2"'Competitive"
			temp = "People who prefer this style tend to define situations as competitions and other individuals as competitors, whether working alone or in a group. They often have difficulty directing their competitive efforts toward the external " & chr(34) & "opponent," & chr(34) & " rather than toward their own team members. They put winning ahead of most other goals, including outstanding performance. They tend to see achievement primarily in relative terms, that is, how much better one person's performance is than another's. By focusing only on these external, comparative standards, they may put less emphasis on their own internal standards. Also, by pitting themselves against others, they may lose out on the support and assistance that are common in more collaborative or team-oriented efforts. Because it is difficult for competitive people to see others win, they may have difficulty being good mentors to others."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation2.gif'>" end if
		case "3"'Power"
			temp = "People who prefer this style enjoy taking charge and organizing. Others may perceive them as dominating and using personal control or power over others to achieve their own ends. When they delegate tasks to others, they tend to monitor very closely how the task is being done. This tends to make those to whom the task is delegated look more to the power achiever/leader than to themselves for direction and inspiration. As a result, the people to whom tasks are delegated rarely feel empowered. Sometimes, people who prefer this style do not recognize when a contributory or collaborative style would be more appropriate."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation3.gif'>" end if
		case "4"'Personal"
			temp = "People who prefer this style use aspects of the self, such as their accomplishments and personal attributes. They tend to evaluate their achievements in terms of recognition, relationships or other accomplishments such achievements bring. They often rely too heavily on personal charisma, wit or intellect to persuade or influence others to become involved in their tasks. Their use of dramatic action or symbolic gestures to attract the attention and commitment of others may not always be appropriate or effective. Their charisma may be mistaken for " & chr(34) & "con artistry." & chr(34) & " Others may misinterpret their actions and consider them to be egotistical or overly self-assured."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation4.gif'>" end if
		case "5"'Social"
			temp = "People who prefer this style are adept at developing informal networks and receiving help from its members. A potential limitation is that they may look more to others than to themselves when they could do the task themselves social achievers/leaders may perceive others as more expert than themselves, even when that is not the case. Others may perceive the social achiever/leader as overly political or more concerned with process than substance. People who prefer this style may be perceived as " & chr(34) & "movers and shakers" & chr(34) & " who take undue delight in wielding influence."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation5.gif'>" end if
		case "6"'Entrusting"
			temp = "People who prefer this style may rely too much upon others to assume responsibility for tasks. They may depend too much on others when it would be better, faster, safer and more appropriate to do it themselves or to delegate it with more detailed guidelines. Others may misinterpret their behavior as not sufficiently assertive or directive, or even as dependent. Since people who prefer this style do not select helpers on the basis of task-specific experience, they may have unwarranted confidence in other people's abilities. They may need to consider when it would be better to depend upon someone with more task-relevant skills. They may overestimate others' interest and commitment, as well. Entrusting achievers/leaders may seek excessive encouragement and affirmation from others before moving forward as they may underestimate their own judgment or abilities to accomplish a task. This may take too much time and slow the progress of a task."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation6.gif'>" end if
		case "7"'Collaborative"
			temp = "People who prefer this style may be reluctant either to work alone or to take the initiative when solitary work is necessary. Their desire for camaraderie may make it difficult for them to work competitively when required. Because they like the egalitarian spirit of a team, they may be reluctant to take charge of the task and delegate responsibilities to others. On the other hand, they may want to participate as much as others when it may be more appropriate to be simply a secondary contributor to someone else's tasks.  People who prefer this style can get caught up in the intricacies of group process and group dynamics, spending more time and effort on analysis of the group's interaction than on the task itself."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation7.gif'>" end if
		case "8"'Contributory"
			temp = "People who prefer to use this style may tend to take a back seat when they really need to take the initiative, do it as an equal or do it alone. They may be too diffident to put forth a new idea or project as their own. They may wait for others to take the first step. They may undervalue their own talents and skills, as well as their own tasks or goals, compared to those of others. They may take on too much of another's task and not delegate or entrust enough of the task to others. Sometimes, their behavior is motivated by an unwillingness to take primary responsibility for failure. In such cases, they prefer to attach themselves to another who assumes the major accountability for failure, as well as for success. As a result, people who prefer this style may be willing to forego the excitement of success in order to avoid the despair of failure. Because they are so oriented toward helping others, they may not ask enough of others who may be able to help them accomplish their goals."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation8.gif'>" end if
		case "9"'Vicarious"
			temp = "People who prefer this style may remain behind the scenes or on the sidelines, not actively involved in tasks. They may put others' goals ahead of their own. They may be overly self-sacrificing and feel uncomfortable about putting their own goals or tasks ahead of others. They may be unwilling to devote the psychic and physical energy or other resources that are necessary to get directly involved in their own, a group's, or another's task.  Others may perceive them as lacking the self confidence or initiative to do it alone. In extreme cases, when they seem overly supportive, others may see them as groupies."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation9.gif'>" end if
	end select
	LimitationsASI = temp
end function

function LimitationsOASI(index) 
	select case scores(3,index)
		case "1"'Intrinsic"
			temp = "Groups who prefer the Intrinsic style often push themselves to unrealistic or unnecessary standards of perfection. As a result, such groups may spend more time and energy on a task than it is worth. Group members often take the full brunt of the responsibility themselves in order to meet their own high standards of excellence. Sometimes the group is unnecessarily reluctant to delegate parts of the task that others could do equally well or better. Because they like their own ways of doing things, groups who rely too heavily on the Intrinsic style may cut themselves off from ideas and various kinds of help and support that others could contribute. Such groups also may court burn out."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation1.gif'>" end if
		case "2"'Competitive"
			temp = "Groups who prefer the Competitive style tend to define all or most situations as competitions and other individuals as competitors. Such groups may put winning ahead of all other goals. They are mostly concerned with their achievement only as it compares to the performance of others. By focusing primarily on external standards, Competitive groups are in danger of overlooking the importance of their own internal standards of excellence. Also, by constantly pitting themselves against others, they may lose out on important support and assistance that might be gained in a more collaborative and less competitive effort."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation2.gif'>" end if
		case "3"'Power"
			temp = "Groups who prefer the Power style enjoy taking charge and controlling or organizing other individuals, resources, or tasks. Group members also enjoy dominating and exercising personal control or power over others as a means towards achieving their own ends. Because they find it difficult to give up control, Power groups tend to micro-manage delegated tasks. This difficulty in 'letting go' may stifle the creativity and sense of ownership of those to whom Power groups assign tasks. Because the group always likes to be in charge, it tends to create for itself and others a high stress environment. It tends to move from one 'take charge' situation to the next without taking sufficient 'down' time to recharge its batteries."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation3.gif'>" end if
		case "4"'Personal"
			temp = "Groups who prefer the Personal style use personal aspects of group members, such as their accomplishments and personal attributes, to attract others to participate in their tasks. They tend to evaluate their own and other individuals' achievements in terms of past accomplishments and the public recognition such achievements bring. Group members use personal charisma, wit and/or intellect to persuade or influence others to become involved in their tasks. Group members' use of dramatic or symbolic gestures to attract the attention of potential supporters or constituents may not always be appropriate or effective. Others may misinterpret the group's actions as too self-assured or overly dramatic. If carried too far, group members' charismatic behavior may be mistaken for 'con-artistry.'"
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation4.gif'>" end if
		case "5"'Social"
			temp = "Groups who prefer the Social style are adept at developing informal networks and receiving help from network members. A potential limitation is that these Social groups may look more to others than to themselves when they could do the task perfectly well on their own. Social groups may perceive others as more expert than themselves, even when that is not the case. Others may perceive the Social group as overly political or more concerned with process than with substance. Others may perceive group members as 'movers and shakers,' who take excessive delight in wielding influence."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation5.gif'>" end if
		case "6"'Entrusting"
			temp = "Groups who prefer the Entrusting style tend to rely upon others to assume part or all of the responsibility for the group's own task or goal. Group members may overestimate other people's abilities without real evidence for that conclusion. Group members may also overestimate others' commitment and interest, as well. They may depend too much on others when it would be better, faster, safer, and more appropriate to do it themselves or to delegate it with more explicit guidelines. Others may misinterpret this group's behavior as insufficiently assertive or direct. Group members may underestimate their own judgment or ability to accomplish a task and thus seek other peoples' confirmation of their ideas to an excessive degree before moving forward to accomplish a task. This strategy may take too much time and interfere with progress in reaching the goal."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation6.gif'>" end if
		case "7"'Collaborative"
			temp = "Groups who prefer the Collaborative style may be reluctant to work alone or to take the initiative when more solitary work is necessary. Collaborative groups may be unwilling to work competitively when required. They may have difficulty taking charge of the task and delegating to others. Group members may tend to be self-effacing, when they should be putting themselves forward. They may wish to be involved in the group process as an equal, when it may be more appropriate simply to be a contributor to others' tasks. Group members may rely too heavily on the excitement of the synergistic effect for their own creative energy. Collaborative groups may expend too much time and energy on examining the social dynamics of the group."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation7.gif'>" end if
		case "8"'Contributory"
			temp = "Groups who prefer to use the Contributory style may tend to take a back seat when they really need to take the initiative, do it as equals, or do it by themselves. Group members may tend to be too self-effacing or reluctant to put forth new ideas or projects as their own. They may wait for others to take the first step. Group members may undervalue their own talents compared to those of others. They may take on too much of another's task and not delegate or entrust parts of the task to others. Group members may not be willing to take responsibility for failure and thus may prefer to attach themselves to others who take major responsibility for failure, as well as success. As such, members of groups that rely too much on this style may be willing to forego the excitement of first-hand success in order to avoid the despair of failure. In addition, because groups who prefer this style are so oriented towards helping others, they may be less inclined to call upon others who may be able to help them."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation8.gif'>" end if
		case "9"'Vicarious"
			temp = "Groups who prefer this style may tend to remain behind the scenes or on the sidelines, not actively involved in tasks. As a result, their contributions to others' success may fail to be recognized. It could be that they tend to put others' goals ahead of their own. They tend to be overly self-sacrificing and somewhat uncomfortable about putting their own goals or tasks ahead of others'. Group members may be unwilling to devote the psychic and/or physical energy or other resources that are necessary to get directly involved in their own, the group's or another's task. They may be perceived by others as not having the self-confidence or initiative to do it."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation9.gif'>" end if
	end select
	LimitationsOASI = temp
end function

'description of remaining styles
function UnusedASI(index)
	select case scores(3,index)
		case "1"'Intrinsic"
			temp = "People who use this style tend to be self-motivated. They do not wait for others to help them. They look within themselves both for motivation and for standards of excellence. Even when others assure them that their performance is good enough, they often are dissatisfied, particularly if they do not feel they have given it their best shot. They enjoy the sense of autonomy that comes from not having to rely on others. Being in control of themselves and how they do the task affords them a sense of intellectual and creative freedom. They look within themselves for the resources to perform any given task. Tasks that represent a real challenge interest them regardless of whether or not they will receive any external reward. Doing a task, particularly a challenging one, well is reward enough for them. They feel they know what needs to be done, and they usually can articulate this vision for others."
			if session("language") <> "usa" then temp = imgOpen & "/results_description1.gif'>" end if
		case "2"'Competitive"
			temp = "People who use this style derive satisfaction from performing a task better than anyone else. They get an enormous thrill from winning. When they don't come in ahead of the pack, they are disappointed, but not discouraged. Competition motivates them to persist at a task until they succeed. People who use this style are less driven by internal standards of exquisite perfection than by comparisons with the performance of others. They judge themselves by more external and less personal standards."
			if session("language") <> "usa" then temp = imgOpen & "/results_description2.gif'>" end if
		case "3"'Power"
			temp = "People who prefer this style like to be in charge of everything: the agenda, the task, events, people and resources. They like to be in leadership positions and have little interest in being followers. They feel very comfortable taking control. They coordinate and organize people and events. Most of the time, they understand and act upon the need for delegating tasks to others. When they do delegate, however, they tend to continue to monitor the activity very closely. People who use this style are good at commandeering the resources."
			if session("language") <> "usa" then temp = imgOpen & "/results_description3.gif'>" end if
		case "4"'Personal"
			temp = "People who prefer this style tend to rely on themselves, using their personality, intelligence wit, humor, family background and previous achievements as instruments for new success. They are good public speakers and usually can convince others to help in their task. They have a flair for dramatic gestures and symbolism, selecting just the right symbol to convey the core meaning and importance of their task. Their knack for taking counter-intuitive, or unexpected, actions takes supporters and opponents, alike, by surprise. This behavior often captivates their audience's imagination, as well. They have a highly-developed sense of timing and know how to use ritual and costume to communicate their message. They are very persuasive and use well-honed negotiating skills to resolve conflicts."
			if session("language") <> "usa" then temp = imgOpen & "/results_description4.gif'>" end if
		case "5"'Social"
			temp = "People who prefer this style accomplish things by seeking the help of other people whose special skills or background are relevant to the task at hand. They like to do things through other people, and they quickly recognize the connections between people and tasks. They keep good mental notes about the specific talents, knowledge and contacts of their associates and easily link them to appropriate tasks. People who use this style have strong political and networking skills, which they call upon comfortably. They keep in touch with a large network of people, who feel remembered, liked and ready to help. They put associates who need assistance in touch with just the right helper. They are more likely to pick up the telephone and call someone for information than to go to the library or database to dig it out for themselves. Their network is their database."
			if session("language") <> "usa" then temp = imgOpen & "/results_description5.gif'>" end if
		case "6"'Entrusting"
			temp = "People who prefer this style know how to make other people feel that they are counting on them. They entrust their goals and tasks to others with the belief that others can accomplish the task as well as, or even better than, they could. Entrusting achievers/leaders inspire others to try new things. When they give a task to an associate, they generally expect that person to come through with minimal supervision. Their entrusting style usually has the effect of empowering those on whom they rely, although, at the outset, some people may quietly wish for more explicit directions and advice. Nonetheless, they are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help with their tasks. In fact, they tend to use leadership through expectation. People who use this style are less concerned than the social achiever/leader about selecting just the right person for a specific task, because they simply believe that people will reach within themselves to live up to their flattering expectations."
			if session("language") <> "usa" then temp = imgOpen & "/results_description6.gif'>" end if
		case "7"'Collaborative"
			temp = "People who favor this style prefer to work at a task with others, from a single collaborator to a team. Faced with a task, their first response is to call on one or several others to participate in the project. They feel an added surge of enthusiasm and creativity when they do things with others. Working in isolation rarely turns them on, and they ordinarily try to avoid it. They like the camaraderie of working with others and feel devoted to the group and its goals. They are willing to do their portion of the work, but they also expect to receive their fair share of the prize. If the team does not succeed, they accept their proper measure of responsibility. They know how to promote a sense of teamwork."
			if session("language") <> "usa" then temp = imgOpen & "/results_description7.gif'>" end if
		case "8"'Contributory"
			temp = "People who favor this style prefer to work behind the scenes to help others accomplish their tasks. They take satisfaction from doing their part well so that the other person or group is successful. They know that their contribution has made a difference to the other party's success, and this gives them a satisfying sense of accomplishment. They see themselves as partners in the other person's task, but they also understand that the major accomplishment belongs to the other person. They are pleased to participate in important undertakings and often volunteer to help others whose goals they respect."
			if session("language") <> "usa" then temp = imgOpen & "/results_description8.gif'>" end if
		case "9"'Vicarious"
			temp = "People who prefer this style derive a real sense of accomplishment when the people with whom they identify succeed. They know how to be good mentors, offering encouragement and guidance to others. They are happy to support other individuals and groups with reassurance, direction and praise, but they do not get into the act themselves. They feel very comfortable as spectators or supporters of someone else who is the main achiever, rather than as direct participants in the task. Their sense of pride in the success of others is sufficient reward; they do not need to take credit for the accomplishments of others whom they have encouraged."
			if session("language") <> "usa" then temp = imgOpen & "/results_description9.gif'>" end if
	end select
	UnusedASI = temp
end function

function UnusedOASI(index)
	select case scores(3,index)
		case "1"'Intrinsic"
			temp = "Groups who use this style tend to be very self-motivated. They do not wait for others to help them. They are self reliant and do not wait for others to help. They look within the group both for motivation and for standards of excellence. Even when others assure them that their performance is good enough, they often are dissatisfied, particularly if they do not feel they have given it their best shot. Groups who use this style enjoy the sense of autonomy that comes from not having to rely on others. Being in control of themselves and how they do the task affords group members a sense of intellectual and creative freedom. Groups who use this style look to themselves for the resources to perform any given task. Tasks that represent a real challenge interest them the most, regardless of whether or not any external reward is involved. Accomplishing a task well, particularly a challenging task, is reward enough. Groups who prefer this style feel they know what needs to be done, and they usually can articulate this vision for others."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description1.gif'>" end if
		case "2"'Competitive"
			temp = "Groups who use the Competitive style derive satisfaction from performing a task better than anyone else. Competition motivates these people to persist at a task until they succeed. By utilizing this style more, group members will learn to compare their performance with the performance of others' and learn to judge themselves against a more external and less personal standard. Groups who use this style tend to get a real thrill from winning and being the best. Groups who use this style are less driven by internal standards of exquisite perfection than by comparisons with the performance of others and realistic ambitions for being the best."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description2.gif'>" end if
		case "3"'Power"
			temp = "Groups who prefer the Power style like to be in charge. They like to be in leadership positions and are less interested in being followers. In using this style, the group will be better able to take control of tasks, situations and resources. Groups who prefer this style take responsibility for things, even though they may assign or delegate parts of the task to others. By learning to use this style, group members will improve their ability to coordinate and organize people and events. They will learn to commandeer resources and delegate parts of the task to others. Although they will learn the important skill of delegating, they will keep a close eye on how things they care about are being handled."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description3.gif'>" end if
		case "4"'Personal"
			temp = "Groups who prefer this style tend to rely on themselves, using group members' personality, intelligence, wit, humor, family background and previous achievements as instruments for further success. By using this style, the group will begin to rely more on group members' personal attributes and achievements to win the attention and persuade others. Groups that use this style encourage people who are persuasive public speakers, who can convince others to help accomplish their task. They appreciate the role of dramatic gestures and symbolism in conveying the core meaning and importance of the group's task. The group's ability to take counter-intuitive, or unexpected, action takes supporters and opponents, alike, by surprise.  Their behavior often captivates their audience's imagination and inspires them to support the group. Groups who use this style have a highly developed sense of timing and know how to use ritual, costume, even drama and pageantry to communicate their message to potential supporters. Learning to use the Personal style will also improve the group's negotiating skills."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description4.gif'>" end if
		case "5"'Social"
			temp = "Groups who use the Social style have strong 'networking' and political skills. They keep in touch with people and put many of their 'contacts' in touch with one another. Using this style, group members will select other people whose special knowledge, skills or background are relevant to the task at hand. Groups members to learn to do things through other people/groups and will begin to recognize the connections between people and tasks. They will learn to keep good mental notes about the specific talents, knowledge and contacts of their associates and begin to link them to appropriate tasks. Groups who use this style have strong political and networking skills, which they call upon comfortably. They keep in touch with large networks of people, who feel remembered, liked and ready to help. They put associates who need assistance in touch with just the right helper. Group members will become more willing to pick up the telephone and call an associate for help instead of always going to the library or database and digging out the information for themselves. Their network is their database."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description5.gif'>" end if
		case "6"'Entrusting"
			temp = "Groups who feel comfortable with the Entrusting style know how to make people feel that they are counted on for important assignments. They entrust their goals and tasks to others with the belief that those whom they have selected can accomplish the task as well as, or even better than, the group, itself, could. Learning to use this style will enable group members to put their confidence in others, making others feel they can do the task that is important to the group. Entrusting groups empower and inspire others to try new things. When they give a task to an associate, they generally expect that person/group to come through with minimal supervision. In this way, the group empowers those who are relied upon, although, at the outset, some people/groups may quietly wish for more explicit directions and advice. Nonetheless, Entrusting groups are very good at bringing out the best in others. In most cases, such groups simply expect everyone around them to help with their tasks. They use leadership through expectations. Groups who use this style are less concerned than groups who rely on the Social style about selecting just the right person for a specific task, because they believe that people/groups will reach within themselves to live up to the Entrusting group's flattering expectations."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description6.gif'>" end if
		case "7"'Collaborative"
			temp = "Groups who favor the Collaborative style prefer to work with team members and others in a team format. They derive an added surge of enthusiasm and creativity from doing things with others. They like the camaraderie of working together and feel devoted to the group and its goals. Collaborative groups expect all members to do their portion of the work, but they also expect to reward all members with their fair share of the prize. If the group does not succeed, it accepts its proper measure of responsibility for the failure. Using this style will enable this group to work more effectively on team projects and to develop a better sense of teamwork."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description7.gif'>" end if
		case "8"'Contributory"
			temp = "Groups who favor the Contributory style prefer to work behind the scenes to help others accomplish their tasks. Using this style allows group members to help others while staying out of the limelight, while still understanding that their contribution has made a difference to the other party's success. Group members will see themselves as partners in others' tasks, but they are always aware that the major accomplishment belongs to the other person/group. This style is very effective for groups that are involved in staff and support functions."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description8.gif'>" end if
		case "9"'Vicarious"
			temp = "Groups who prefer the Vicarious style derive a real sense of accomplishment when the people/group with whom they identify succeed. In using this style, group members will learn how to be good mentors, offering encouragement and guidance to others. Vicarious groups will willingly support others with reassurance, guidance and praise, but do not necessarily expect or need to get into the act. Their sense of pride in the success of others is sufficient reward; they do not need to take credit for the accomplishments of others whom they have encouraged. Group members will learn to feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to a direct achievement of their own. Members will try to offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description9.gif'>" end if
	end select
	UnusedOASI = temp
end function

'	Response.Write("session('language')=" & session("language") )

%>
