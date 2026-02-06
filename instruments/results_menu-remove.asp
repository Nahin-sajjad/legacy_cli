<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	Ver 3.2 2/20/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true

'	This page is created as an A-variable which allows these functions:
'	1)	Page create through the autoCreate server scheduled task:
'		(page data assembled and emailed automatically)
'	2)	Page viewed by administrator:
'		(page data assembled and displayed with search and email options)
'	3)	Page emailed by administrator:
'		(page data assembled, extra text added, emailed and then display page with status message and search and email options)

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		Response.Redirect("inventory_iderr.asp")
	end if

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
	PGRAPH = Request.QueryString("PGRAPH") '99=From PHP -> createPolarGraph.PHP
	PGRAPH = 99 'JWTEMP
	
	if ID = "" or not isNumeric(ID) then Response.Redirect("login_inventory.asp?passLevel=results&task=logout")
	ID = cLng(ID)
	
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
					'jw if ID <> session("asiID") then response.write("<br><font color='red'><b>loc 1</b></font>") 'jw
				else ' no participant logged in
'jw					response.redirect("../messages.asp?msgCode=3&task=logout")
					'jw response.write("<br><font color='red'><b>loc 2</b></font>") 'jw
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
			'jw response.write("<br><font color='red'><b>loc 3</b></font>") 'jw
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
				
			case "13AR"
				lblVersionText = "Aspirational Individual Inventory (L-BL A-ASI)"
				graphColor = application("graphColorDefault")
				if rsDB("sex") = 1 then graphColor = application("graphColorAsiM")
				if rsDB("sex") = 2 then graphColor = application("graphColorAsiF")
				
			case "13O"
				lblVersionText = "Organizational Inventory (L-BL OASI)"
				graphColor = application("graphColorDefault")
				if rsDB("sex") = 1 then graphColor = application("graphColorOasiM")
				if rsDB("sex") = 2 then graphColor = application("graphColorOasiF")
				
			case "13AO"
				lblVersionText = "Aspirational Organizational Inventory (L-BL A-OASI)"
				graphColor = application("graphColorDefault")
				if rsDB("sex") = 1 then graphColor = application("graphColorOasiM")
				if rsDB("sex") = 2 then graphColor = application("graphColorOasiF")

			case "13A"
				lblVersionText = "Situational Evaluation Technique (ASSET)"
				graphColor = application("graphColorAsset")
				assetTitle = rsDB("assetTitle")

			case "13TA"
				lblVersionText = "Situational Evaluation Technique (Asset-T)"
				graphColor = application("graphColorAsset")
				assetTitle = rsDB("assetTitle")

			case "13PA"
				lblVersionText = "Situational Evaluation Technique (Asset-P)"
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
		
				case "13AG"
					lblVersionText = "Aspirational ASI Composite"
					extraWhereSql = " AND lblVersion='13AR'" ' calculate composite
					graphColor = application("graphColorAsiComp") ' graphColor = "cccccc"
		
				case "13M"
					lblVersionText = "Male ASI Composite"
					extraWhereSql = " AND lblVersion='13R' AND sex=1" ' calculate composite
					graphColor = application("graphColorAsiComp") ' graphColorAsiM
		
				case "13AM"
					lblVersionText = "Aspirational Male ASI Composite"
					extraWhereSql = " AND lblVersion='13AR' AND sex=1" ' calculate composite
					graphColor = application("graphColorAsiComp") ' graphColorAsiM
		
				case "13F"
					lblVersionText = "Female ASI Composite"
					extraWhereSql = " AND lblVersion='13R' AND sex=2" ' calculate composite
					graphColor = application("graphColorAsiComp") ' graphColorAsiF
		
				case "13AF"
					lblVersionText = "Aspirational Female ASI Composite"
					extraWhereSql = " AND lblVersion='13AR' AND sex=2" ' calculate composite
					graphColor = application("graphColorAsiComp") ' graphColorAsiF
		
				case "13GO"
					lblVersionText = "OASI Composite"
					extraWhereSql = " AND lblVersion='13O'" ' calculate composite
					graphColor = application("graphColorOasiComp")
		
				case "13AGO"
					lblVersionText = "Aspirational OASI Composite"
					extraWhereSql = " AND lblVersion='13AO'" ' calculate composite
					graphColor = application("graphColorOasiComp")
		
				case "13MO"
					lblVersionText = "Male OASI Composite"
					extraWhereSql = " AND lblVersion='13O' AND sex=1" ' calculate composite
					graphColor = application("graphColorOasiComp") ' graphColorAsiM
		
				case "13AMO"
					lblVersionText = "Aspirational Male OASI Composite"
					extraWhereSql = " AND lblVersion='13AO' AND sex=1" ' calculate composite
					graphColor = application("graphColorOasiComp") ' graphColorAsiM

				case "13FO"
					lblVersionText = "Female OASI Composite"
					extraWhereSql = " AND lblVersion='13O' AND sex=2" ' calculate composite
					graphColor = application("graphColorOasiComp") ' graphColorAsiF

				case "13AFO"
					lblVersionText = "Aspirational Female OASI Composite"
					extraWhereSql = " AND lblVersion='13AO' AND sex=2" ' calculate composite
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
	if PGRAPH=99 then
'		graphImgTag = createPolarGraphImgTag(graphColor,graphColor,brushStyle,"large","t")
'		ljust=""
'		for c=1 to 12
'			ljust = ljust & "&nbsp;"
'		next
'		response.write ljust & graphImgTag
		imagePath = createPolarGraphImgTag(graphColor,graphColor,brushStyle,"large","")
		newGraphURL=imagePath
		graphName="Graph Image"
		'newGraphURL = http://assess.connectiveleadership.com/_stage/results/graphs/asi_g_imih.gif
		'imagePath=D:\inetpub\ConnectiveLeadership\_stage\results\graphs\asi_g_imih.gif
		'graphName=asi_g_imih.gif	
	else
		set Image = Server.CreateObject("AspImage.Image") ' Set Image here, not in function because the AspImage object can only be created once
		graphName = createGraph(graphColor,graphColor2,brushStyle,"large") ' ssi/graph.asp, draws and saves graph then returns the graph name
		set Image = nothing
	'	graphName used by sendEmailImage() also

	'	Add graph to html or embed for email
		imageUrl = "../" ' local web
		if session("onWeb") then imageUrl = "http://www." & application("domainName") & "/"
		URLArray = Split(Request.ServerVariables("URL"), "/")
		if URLArray(1) = "_stage" then imageUrl = imageUrl & URLArray(1) & "/"
		newGraphUrl = imageUrl & "results/graphs/" & graphName
		imagePath = server.MapPath("/results/graphs") & "\" & graphName ' used in sendEmailImage
	'	Response.Write ("<br>imagePath=" & imagePath)
	end if
	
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
		case "13R","13AR"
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
			
		case "13O","13AO"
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
			
		case "13TA"
			ASI = false
			frequentText = "Asset-T:<br>The following styles are the ones that the task tends to reward most frequently:"
			if theSplit = 1 then frequentText = "Asset-T:<br>The following style is the one that the task tends to reward most frequently:"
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
			
		case "13PA"
			ASI = false
			frequentText = "Asset-P:<br>The following styles are the ones that the task tends to reward most frequently:"
			if theSplit = 1 then frequentText = "Asset-P:<br>The following style is the one that the task tends to reward most frequently:"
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
			
		case "13G", "13M", "13F", "13GO", "13MO", "13FO" , "13AG", "13AM", "13AF", "13AGO", "13AMO", "13AFO"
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
	
	if Request.QueryString("type") <> "print" then	
		showLanguages = true ' for ssi/banner.asp - top banner only - remove languages for printing
	end if
	
	if Request.QueryString("type") = "print" then	
		menuName = "hide"
	end if
	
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

<!--#include virtual='/ssi/banner_menu-remove.asp'-->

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
			temp = "This organization values and rewards individuals who prefer the INTRINSIC Achieving Style, that is, people who are very self-motivated and have exceedingly high standards of performance for themselves. It seeks out people who want to excel in whatever they do, who enjoy using the INTRINSIC style.<br><br>This organization prefers individuals who judge their performance against an internal standard of excellence, that is, against their own previous performance and their own sense of perfection. This organization promotes people who are self-reliant, who want to reach outstanding levels of performance, and who do not wait for others to help them. It respects individuals who like significant challenges, regardless of whether or not any external reward is involved. In other words, this organization values individuals who select and perform tasks for the INTRINSIC satisfaction of engaging in a challenging task and doing it well.<br><br>This organization also rewards individuals who enjoy the sense of autonomy that comes from not having to rely on others. The organizational culture encourages individuals who derive a sense of intellectual and creative freedom from being in control of themselves, their tasks, and the means to perform those tasks. It values people who look to themselves for the resources to perform any given assignment. Individuals who feel they know what needs to be done and can articulate this vision for others do well in this organization."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "This organization values and rewards individuals who use the COMPETITIVE Achieving Style, that is, people who derive satisfaction from performing a task better than anyone else. The culture of this organization emphasizes competition. It rewards competitive individuals who compare their performance against an external standard of comparison, that is, the performance of relevant others.<br><br>This organization tends to select people who get a real thrill from winning and being the best. It understands and encourages individuals who are less driven by internal standards of exquisite perfection than by comparisons with the performance of relevant others and their ambitions for being ""Number One."""
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "This organization values and rewards individuals who prefer the POWER Achieving Style, that is, people who like being in charge of other people, situations, resources, tasks, and decisions. It prefers people who like to be in leadership positions and are less interested in being followers.<br><br>POWER achievers take satisfaction from bringing order out of chaos. This organization values people who can keep the organization on target in a systematic, orderly way. In fact, this organization prefers people who take responsibility for things, even though they may assign or delegate parts of the task to others. Nonetheless, they specify what the end result should look like.<br><br>POWER achievers who like to coordinate and organize people and events do well in this organization. The culture encourages people who can commandeer resources and delegate parts of the task to others, but keep a close eye on how things they have delegated are being handled."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "This organization values and rewards individuals who prefer the PERSONAL Achieving Style. PERSONAL achievers use everything about themselves -- their personality, intelligence, wit, humor, family background, and previous achievements -- as instruments for further success. These individuals rely on their PERSONAL attributes and achievements to attract others to help them accomplish their tasks. They are very persuasive.<br><br>This organization appreciates PERSONAL individuals who tend to be compelling public speakers and who can convince others to help them accomplish their organizational tasks. People who know how to use dramatic action, particularly counterintuitive -- or unexpected -- gestures and symbolism to convey the core meaning and significance of their vision are well-respected in this organization. Such counterintuitive action is usually effective because it takes supporters and opponents, alike, by surprise, captivating the intended audience's imagination and inspiring the intended targets to support the PERSONAL individual's vision.<br><br>This organization recognizes that people who favor this style have a highly-developed sense of timing and know how to use ritual, costume, even drama and pageantry, to communicate their message to potential supporters. People with strong PERSONAL skills make excellent negotiators and mediators, and this organization rewards individuals who display these skills."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "This organization values and rewards individuals who prefer the SOCIAL Achieving Style, that is, people who demonstrate strong ""networking,"" as well as other social and political skills. It appreciates people who keep in touch with a wide network of colleagues and friends and who are comfortable putting their ""contacts"" in touch with one another. When they need to accomplish a task, people who are skilled in the SOCIAL style select specific individuals whose special knowledge, skills, background, experience, or contacts are very relevant to the task at hand.<br><br>This organization rewards members who know how to do things through other people/groups and who recognize the connections between appropriate people and specific tasks. It respects individuals who keep good mental notes about the special talents, knowledge, and contacts of their associates and begin to link the most appropriate persons to specific tasks. This organization encourages people who readily use their strong political and networking skills.<br><br>SOCIAL achievers keep in touch with large networks of people, who feel remembered, liked, and ready to help. They put associates who need assistance in touch with just the right helper. The organization appreciates people who eagerly call, email, or even ""tweet"" associates for help instead of always going to the library or database and digging out the information for themselves. The organization understands that for people who prefer the SOCIAL Achieving Style, their network is their database."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "This organization values and rewards individuals who are comfortable using the ENTRUSTING Achieving Style and know how to make others feel that they are counted on for important assignments. People who are skilled at ENTRUSTING behavior entrust important goals and tasks to others. They do so with the belief that those whom they have selected can accomplish the task as well as, or even better than, they can. They feel confident about their choices even though the selected individual may have no particularly relevant knowledge, skill, or experience in that area.<br><br>The organization rewards people who put their confidence in others, making them feel they can do an important task even though they have never previously done anything similar. ENTRUSTING achievers empower and inspire others to try new things, and that is part of this organization's culture. Moreover, when ENTRUSTING individuals hand over a task to an associate, they generally expect that person to come through with minimal supervision. In this way, the ENTRUSTING person empowers those upon whom they rely.<br><br>Some individuals entrusted with such unfamiliar and important tasks may quietly wish for more explicit directions and advice. Nonetheless, ENTRUSTING people are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help them with their tasks. They count on the fact that the organization has vetted all of its members, so they can count on any organizational member.<br><br>ENTRUSTING achievers engage in ""leadership through expectations."" People who prefer the ENTRUSTING style are less concerned than individuals who rely upon the SOCIAL style about selecting a helper with just the right experience, knowledge, or contacts for a particular task. Their confidence stems from their belief that people will reach within themselves to live up to the entrusting person's flattering expectations, and they are rarely disappointed. Consequently, the organization can count on its members to deliver more than even they thought they could."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "This organization emphasizes teamwork and encourages people who prefer COLLABORATIVE behavior. Consequently, it values and rewards individuals who favor the COLLABORATIVE Achieving Style and enjoy working with others in a team format.<br><br>People who prefer COLLABORATIVE behavior experience an added surge of enthusiasm, creativity, and dedication from doing things with others. They like the camaraderie of working with others and feel devoted to their team and its goals, as well as to the organization.<br><br>COLLABORATIVE achievers expect all members of the team to do their portion of the work, but also expect all members will receive their fair share of the prize. If the team does not succeed, COLLABORATIVE achievers accept their proper measure of responsibility for the failure. Using this style enables all the participants to work more effectively on team projects and to develop a better sense of teamwork. This emphasis on collaboration is central to the culture of the organization."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "This organization values and rewards individuals who prefer the CONTRIBUTORY Achieving Style and prefer to work behind the scenes to help others accomplish their tasks. The organization encourages behavior that allows individuals to help others with significant parts of their role (i.e., their role tasks) without requiring public recognition.<br><br>At the same time, CONTRIBUTORY achievers understand that their contribution has made a difference to the success of other individuals and the organization. Individuals who prefer CONTRIBUTORY strategies see themselves as partners in others' organizational tasks, but they are always aware that the major credit belongs to the other person/group. This style is very effective for individuals who are involved in staff and support functions. Moreover, the organizational culture values CONTRIBUTORY behavior in these roles."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "This organization values and rewards individuals who prefer the VICARIOUS Achieving Style. These individuals derive a genuine sense of accomplishment when the person(s) or the organization(s) with whom they identify succeed. They are similar to the loyal fans of professional sports teams, rejoicing in their team's success and despairing at its losses.<br><br>Individuals who prefer the VICARIOUS Achieving Style are good mentors, offering encouragement and guidance to others. VICARIOUS achievers willingly support others with reassurance, advice, and praise, but do not necessarily expect or need to participate directly in the other individual's role tasks or success. Their sense of pride in the success of others is sufficient reward. They do not need to take credit for the accomplishments of others whom they have encouraged or whose success they have facilitated.<br><br>VICARIOUS achievers feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to a direct achievement of their own. They offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result. This organization recognizes the quiet contributions of VICARIOUS achievers, who support and encourage younger and newer members of the organization."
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
			temp = "Organizations that value and reward the INTRINSIC style to the exclusion of other Achieving Styles often do not notice when individuals are pushing themselves to unrealistic or unnecessary standards of perfection. As a result, by default, they may be encouraging such individuals to spend more time and energy on a task than it is worth, thereby wasting valuable organizational resources.<br><br>By rewarding such behavior to the exclusion of other Achieving Styles, such organizations do not foster the delegation of tasks or task components to others who could do them equally well, more easily, or even better than the individual who is overly committed to doing it alone, according to his/her personal standards of perfection. When organizations reward INTRINSIC behavior to the exclusion of other Achieving Styles, they run the risk of stifling, or at least not stimulating, important ideas and creative approaches that other organizational members might contribute. By overemphasizing the INTRINSIC Achieving Style, organizations run the risk of ""burn out"" on the part of those who prefer this behavioral strategy for accomplishing their tasks."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation1.gif'>" end if
		case "2"'Competitive"
			temp = "Organizations that overvalue the COMPETITIVE style tend to define all or most situations as competitions and other organizations as competitors. Such organizations may put winning ahead of all other goals. They are mostly concerned with their achievement only as it compares to the performance of others.<br><br>By focusing primarily on external standards of performance, organizations that stress COMPETITIVE behavior are in danger of overlooking the importance of their own internal standards of excellence. In addition, by rewarding people who constantly pit themselves against others, organizations may lose out on important assistance that might be gained in a more collaborative and less competitive atmosphere.<br><br>Organizations that value and reward the COMPETITIVE style to the exclusion of other Achieving Styles may not recognize that other organizations, groups, or individuals may be ""turned off"" by this behavior. This is particularly the case when it is used inappropriately or to the exclusion of other more relevant behaviors. This often occurs in team or partnership situations, where trying to outdo others may detract from the overall group or team effort.<br><br>In addition, when being ""Number One"" eclipses concerns about the quality of the product, process, or performance, the organization may suffer reputationally and/or in other respects, as well. Because individuals who prefer the COMPETITIVE style may tend to turn non-competitive, even collaborative, situations into competitions, they may be foregoing the advantages associated with camaraderie and brainstorming. When this occurs, the organization loses out, as well."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation2.gif'>" end if
		case "3"'Power"
			temp = "Organizations that overvalue the POWER style tend to reward individuals who enjoy taking charge and controlling or organizing other individuals, resources, or tasks. Such individuals also like to dominate and exercise personal control or power over others as a means towards achieving their own ends.<br><br>Because they find it difficult to give up control, individuals who prefer POWER behavior tend to micro-manage delegated tasks. This often creates an authoritarian, top-down system that can create serious stress and other problems for the organization. In managerial positions, people who prefer the POWER Achieving Style often move rapidly from one ""take charge"" situation to the next. By doing so, they may not allow themselves and others sufficient time to recharge their batteries. <br><br>The difficulty that POWER achievers often experience in ""letting go"" may stifle the creativity and sense of ownership of those to whom they delegate tasks. Consequently, the organization may not benefit as much as it might otherwise from the talents of those people who are overwhelmed by POWER supervisors. In addition, because POWER achievers may spend too much time micro-managing others, the organization may lose the POWER achievers' own greater productivity.<br><br>Organizations that value and reward the POWER style to the exclusion of other Achieving Styles may not be aware that other individuals, groups, or organizations may feel diminished by being treated as followers, rather than as equal partners. In addition, because individuals who prefer the POWER style have much less interest in situations that require them to be followers, they may not put forth their best efforts when they are not in charge. That, in turn, deprives the organization of their top performance. When these individuals commandeer resources and use them to take control, resentment can build up among other organizational members, as well as in inter-organizational contexts.<br><br>Because individuals who prefer the POWER style maintain tight control over the end result when they delegate tasks to others, individuals to whom they delegate responsibilities may feel they are not sufficiently empowered to use their own creativity and drive.  In addition, people who prefer the POWER style tend to have little tolerance for what they perceive to be chaos. Their need to control and restore order in such situations, while often useful, can also be perceived by others as ""authoritarian."" Consequently, unnecessary tensions can be generated within the organization."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation3.gif'>" end if
		case "4"'Personal"
			temp = "Organizations that value and reward the PERSONAL style to the exclusion of other Achieving Styles may not recognize the drawbacks of this style. For starters, these include wariness on the part of others about the sincerity or authenticity of people who engage in this behavior.  <br><br>Although many individuals may be drawn to the charisma, excitement, and theatricality of people who use the PERSONAL style, still others may perceive such individuals as overly self-assured or too caught up in their own egoistic concerns and goals. Consequently, the organization's purposes may not be well served in such circumstances. <br><br>Another, perhaps more subtle drawback of rewarding this behavior to the exclusion of other Achieving Styles lies in the degree to which people blinded by charisma may remain uncritical of such individuals, their motives, and their goals. When this happens, there is little protection for the organization against the individual engaging in PERSONAL behavior who is focused more on his/her own interests than the organization's.  Although individuals adept at the PERSONAL style usually exhibit strong negotiating and mediating skills, they may persist too doggedly in these behaviors when more direct, take charge action is demanded, particularly in times of crisis."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation4.gif'>" end if
		case "5"'Social"
			temp = "Organizations that value and reward the SOCIAL style to the exclusion of other Achieving Styles may find that such behavior involves a loss of organizational time and other valuable resources in cultivating individuals and entire networks that may not necessarily be useful to the organization. Another potential limitation of this behavior is that people who prefer the SOCIAL style may perceive others as more expert than themselves, even when that is not the case. Thus, they may look more to others than to themselves when they could do the task perfectly well on their own. This, too, wastes organizational resources.<br><br>In addition, others both within and outside the organization may perceive those who rely on SOCIAL Achieving Styles as overly political or more concerned with process than with substance. They may discount these individuals as ""movers and shakers,"" who take excessive delight in wielding influence. If these SOCIAL achievers are representing the organization, these negative evaluations may accrue to the organization."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation5.gif'>" end if
		case "6"'Entrusting"
			temp = "Organizations that value and reward the ENTRUSTING style to the exclusion of other Achieving Styles tend to encourage people who rely upon others without verifying their capacity to accomplish the assignment. Because ENTRUSTING achievers engage in ""leadership through expectations,"" they simply expect everyone in their orbit or even in the organization to rise to the occasion. Consequently, they may not make these decisions with sufficient care and deliberation. Because ENTRUSTING achievers count on others without real evidence that the relied upon individuals have the knowledge, skills, commitment, contacts, or interest to accomplish the task, the organization may be exposed to considerable risk.<br><br>The individuals being relied upon to undertake an unfamiliar task often experience considerable anxiety, particularly because they receive little concrete direction from the ENTRUSTING delegator. This may add to the uncertainty of the outcome. ENTRUSTING achievers may depend too much on others when it would be better, faster, safer, and more appropriate to 1) do it themselves, 2) delegate it with more explicit guidelines, or 3) entrust it to other people with the demonstrated experience, abilities, and resources to accomplish the task.<br><br>ENTRUSTING achievers may also underestimate their own judgment or ability to accomplish a task and thus seek other people's confirmation of their ideas to an excessive degree before moving forward to accomplish a task on their own. This strategy may take too much time and interfere with progress in reaching the goal. In addition, others may misinterpret the ENTRUSTING achiever's behavior as insufficiently assertive or direct and, therefore, discount their credibility."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation6.gif'>" end if
		case "7"'Collaborative"
			temp = "Organizations that value and reward the COLLABORATIVE style to the exclusion of other Achieving Styles tend to encourage people who may be reluctant to work alone or to take the initiative when more solitary work is necessary. COLLABORATIVE achievers may be unwilling to work competitively when required, since they depend upon the excitement and camaraderie of a team to stir their juices. In fact, they may rely too heavily on the exhilaration of the synergistic effect for their own creative energy.<br><br>People who prefer the COLLABORATIVE style may be overly self-effacing, tending to hang back with the crowd, when they should be putting themselves forward and taking the initiative. In fact, they may have difficulty taking charge of the task and delegating to others. As a result, the organization might miss an important opportunity because of this hesitation.<br><br>In addition, COLLABORATIVE achievers may wish to be involved in the group process as an equal, when it may be more appropriate simply to be a contributor to others' tasks. Valuable organizational resources may be at risk because COLLABORATIVE achievers often expend too much time, energy, and talent on examining the social dynamics of the group.<br><br>COLLABORATIVE achievers may rely too heavily on the excitement of a team's synergistic effect for their own creative energy. Consequently, they may disappoint the organization when they are called upon for solo action."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation7.gif'>" end if
		case "8"'Contributory"
			temp = "Organizations that value and reward the CONTRIBUTORY style to the exclusion of other Achieving Styles tend to encourage people who may tend to take a back seat when they really need to take the initiative, do it as equals, or do it by themselves. CONTRIBUTORY achievers may tend to be too self-effacing or reluctant to put forth new ideas or projects as their own. As a result, the organization may lose out on their really valuable independent contributions.<br><br>CONTRIBUTORY achievers may wait for others to take the first step. They may undervalue their own talents compared to those of others. They may take on too much of another's task and not delegate or entrust parts of the task to others. They may not be willing to take responsibility for failure and thus may prefer to attach themselves to others who will take major responsibility for failure, as well as success. As such, CONTRIBUTORY achievers may be willing to forego the excitement of first-hand success in order to avoid the despair of failure.<br><br>In addition, because individuals who prefer the CONTRIBUTORY style are so oriented towards helping others, they may be less inclined to call upon others who may be able to help them. As a result, the organization may not work as efficiently and effectively as it otherwise might."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation8.gif'>" end if
		case "9"'Vicarious"
			temp = "Organizations that value and reward the VICARIOUS style to the exclusion of other Achieving Styles tend to encourage people who prefer to remain behind the scenes or on the sidelines, cheering on others. VICARIOUS achievers prefer to be more passively, than actively, involved in others' tasks. As a result, the organization may fail to recognize that they frequently facilitate the success of other individuals with whom they identify. Consequently, their personal contributions to others' success may fail to be recognized.<br><br>VICARIOUS achievers frequently tend to put others' goals ahead of their own. In fact, VICARIOUS achievers may inappropriately put others' goals ahead of their own, when their own goals actually may be more closely aligned with the organization's. Sometimes, they tend to be overly self-sacrificing and somewhat uncomfortable about putting their own goals or tasks ahead of others'. As a consequence, the contributions they need to make on their own may fail to materialize, to the detriment of the organization. Organizations that overvalue individuals who prefer VICARIOUS behavior may have difficulty motivating these people to act more independently.<br><br>VICARIOUS achievers often facilitate others' success, by encouraging them or acting as their mentors. There is a risk that they will spend too much time and organizational resources in this activity or will select as protégés people who don't really need this help, while bypassing other individuals who actually need it more.<br><br>Sometimes, VICARIOUS achievers may be unwilling to devote the psychic, intellectual, and/or physical energy or other resources that are necessary to get more directly involved in their own task. They may be less willing or able to contribute actively to the actual ""role tasks"" of others, as opposed to simply encouraging others. They also may be perceived by others as not having the self-confidence or initiative to do so. This, in turn, may make it even more unlikely that they will be called upon to bring all of their talents and energy to bear on organizational initiatives. Because they work behind the scenes, offering advice, facilitating, or merely admiring other people's success, the organization may not receive any direct benefit from the VICARIOUS achiever's own creative accomplishments."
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
			temp = "Individuals who prefer the INTRINSIC Achieving Style are very self-motivated, with exceedingly high standards of performance for themselves. They want to excel in whatever they do. These individuals judge their performance against an internal standard of excellence, that is, against their own previous performance and their own sense of perfection. They are self-reliant, striving to reach outstanding levels of performance and not waiting for others to help them. They thrive on significant challenges, regardless of whether or not any external reward is involved. They focus primarily on mastering their own tasks, achieving their own goals. When they merge their own with the organization's goals, there is no stopping them. Organizations that reward INTRINSIC achievers can be sure that they will never cease trying until they achieve the organization's goals.<br><br>INTRINSIC achievers select and perform tasks for the intrinsic satisfaction of engaging in a challenging task and doing it well. They enjoy the sense of autonomy that comes from not having to rely on others. They also derive a sense of intellectual and creative freedom from being in control of themselves, their tasks, and the means to achieve their goals. They look to themselves for the resources to perform any given task. They also feel they know what needs to be done and can articulate this vision for others.<br><br>Organizations that value and reward this kind of behavior do not have to spend precious resources supervising or even encouraging INTRINSIC achievers to meet the organization's goals. Their drive comes from within, and they are not satisfied until they have met or surpassed their own, as well as the organization's, expectations."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description1.gif'>" end if
		case "2"'Competitive"
			temp = "Individuals who prefer the COMPETITIVE Achieving Style derive satisfaction primarily from performing a task better than anyone else. In contrast to the internal standard of performance that guides INTRINSIC achievers, COMPETITIVE achievers measure themselves against an external standard. That is, they strive to outperform all relevant others. They are not satisfied unless they are ""Number One"" in all contests.<br><br>In fact, COMPETITIVE achievers tend to perceive all events and interaction as competitions in which they must come out on top. That is what makes their juices flow. They get a real thrill from winning and being the best. Organizations that value and reward COMPETITIVE achievers can count on them to drive the organization to the winner's circle."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description2.gif'>" end if
		case "3"'Power"
			temp = "People who prefer the POWER Achieving Style enjoy being in charge of other people, situations, resources, tasks, and decisions. They prefer leadership positions and are less interested in being followers. Such individuals take satisfaction from bringing order out of chaos. They strive to keep the organization on target in a systematic, orderly way.<br><br>POWER achievers take responsibility for everything, even though they may assign or delegate parts of the task to others. They enjoy coordinating and organizing people and events. They know how to commandeer resources and delegate parts of the task to others, but keep a close eye on how things they have delegated are being handled. That is, they specify and keep control over the results.<br><br>Organizations benefit from the organizational skills of POWER achievers. They can rely on them to get things done in a timely and orderly fashion. They know POWER achievers will delegate tasks to others, but keep close track of the result. Organizations depend on such individuals to step in and take charge in times of chaos or crisis, or just in the ordinary flow of everyday organizational life."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description3.gif'>" end if
		case "4"'Personal"
			temp = "Individuals who prefer the PERSONAL Achieving Style use everything about themselves -- their personality, intelligence, wit, humor, physical appearance, family background, and previous achievements -- as instruments to accomplish the organizational – as well as their own -- goals. These people rely on their PERSONAL attributes and achievements to attract others to help them accomplish their tasks. They radiate charisma and easily draw others to the organization's goals.<br><br>People who prefer the PERSONAL Achieving Style tend to be compelling public speakers, who can convince others to help them accomplish their organizational tasks. They know how to use dramatic gestures, particularly counterintuitive -- or unexpected -- gestures and symbolism to convey the core meaning and significance of their vision. Such counterintuitive action is usually effective because it takes supporters and opponents, alike, by surprise, captivating the intended audience's imagination and inspiring the intended targets to support the PERSONAL individual's vision. When the PERSONAL achiever's vision coincides with the organization's, the organization can count on a compelling advocate.<br><br>PERSONAL achievers have a highly-developed sense of timing and know how to use ritual, costume, even drama and pageantry, to communicate the organization's message to potential supporters. People with strong PERSONAL skills make excellent negotiators and mediators, who can help resolve organizational conflicts and bring together diverse groups with seemingly adversarial agendas."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description4.gif'>" end if
		case "5"'Social"
			temp = "Individuals who prefer the SOCIAL Achieving Style demonstrate strong ""networking"" skills. They know how to navigate the social and political byways. They create and keep in touch with a wide network of colleagues and friends. They are also comfortable putting their ""contacts"" in touch with one another. When they need to accomplish a task, people who are skilled in the SOCIAL style call upon other individuals whose special knowledge, skills, background, experience, or contacts are precisely relevant to the task at hand. Organizations benefit from members who know how to do things through other people/groups and who recognize the connections between the most appropriate people and specific tasks.<br><br>SOCIAL achievers keep detailed mental notes about the special talents, knowledge, and contacts of their associates and are adept at linking the most appropriate person to any given task. They readily use their strong political and networking skills in the service of the organization.<br><br>SOCIAL achievers keep in touch with large networks of people, who, consequently, feel remembered, liked, and ready to help. They put associates who need assistance in touch with just the right helper. The organization expands its reach through SOCIAL achievers who eagerly email, ""tweet,"" or even call associates for help, instead of simply doing it themselves. Rather than going on the web or the library, they turn to their network for the information and help they need. For people who prefer the SOCIAL Achieving Style, their network is their database.<br><br>The organization counts on SOCIAL achievers to ensure that every task is carried out by the most qualified individual, whether that be someone inside or outside the organization. Through the networking and other political skills of SOCIAL achievers, the organization enlarges its reach well beyond its own borders."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description5.gif'>" end if
		case "6"'Entrusting"
			temp = "People who rely upon the ENTRUSTING Achieving Style know how to make others feel that they are counted on for important assignments. People like this entrust their goals and tasks to others with the belief that those whom they have selected can accomplish the task as well as, or even better than, they can. They feel confident about their choices even though the selected individual may have no particularly relevant knowledge, skill, or experience in that area.<br><br>ENTRUSTING achievers put their confidence in others, making them feel they can do an important task even though they have never previously done anything similar. ENTRUSTING achievers empower and inspire others to try new things, to reach within themselves for talents and creativity they might not have previously recognized. Moreover, when ENTRUSTING individuals entrust a task to an associate, they generally expect that person to come through with minimal supervision. In this way, the ENTRUSTING person empowers those upon whom they rely.<br><br>Some people entrusted with such unfamiliar and important tasks may quietly wish for more explicit directions and advice. Nonetheless, ENTRUSTING achievers are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help them with their organizational tasks.<br><br>ENTRUSTING achievers engage in ""leadership through expectations."" People who prefer the ENTRUSTING style are less concerned about selecting a helper with just the right experience, knowledge, or contacts for a particular task than are individuals who rely upon the SOCIAL style. Their confidence stems from their belief that people will reach within themselves to live up to and thereby reciprocate the entrusting person's flattering expectations. Because they are rarely wrong, the organization benefits from their strategy of ""leadership through expectations."""
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description6.gif'>" end if
		case "7"'Collaborative"
			temp = "Individuals who favor the COLLABORATIVE Achieving Style enjoy working with others in a team environment, dedicated to a common goal. They experience an added surge of enthusiasm, creativity, and dedication from doing things with others. They like the camaraderie of working with others and feel devoted to their team and its goals, as well as to the organization.<br><br>COLLABORATIVE achievers expect to share the responsibility and rewards, as well the successes and the failures, of the group or the parent organization.  Using this style enables all the participants to work more effectively on team projects and to develop a better sense of teamwork. In a global environment, COLLABORATIVE behavior is a real plus for an organization."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description7.gif'>" end if
		case "8"'Contributory"
			temp = "Individuals who prefer the CONTRIBUTORY Achieving Style like to work behind the scenes to help others accomplish their tasks. They actually take responsibility for some portion of the other person's task and quietly get it done. A speech writer who composes the leader's speech, but knows the leader will deliver it, is a good example of a CONTRIBUTORY achiever.<br><br>CONTRIBUTORY achievers understand that their contribution has made a difference to the success of other individuals and the organization. Individuals who prefer CONTRIBUTORY strategies see themselves as partners in others' tasks, but they are always aware that the major credit belongs to the other person/group. They experience a genuine sense of achievement if their contribution helps the other person succeed and an acute sense of failure if their contribution leads to anything less than the other person's success.<br><br>This CONTRIBUTORY Achieving Style is very effective for individuals who are involved in staff and support functions. The organization can count on the contributions of these unsung heroes and heroines to make the ""front line"" people very effective."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description8.gif'>" end if
		case "9"'Vicarious"
			temp = "People who prefer the VICARIOUS Achieving Style are very skilled as mentors of more junior or newer members of the organization, offering them encouragement and guidance. They provide useful political advice and connections to their protégés.  These individuals derive a genuine sense of accomplishment when the person(s) or the organization with whom they identify succeeds. They act very much like loyal fans of a sports team, who rejoice in their team's success and despair at its losses.<br><br>VICARIOUS individuals willingly support others with reassurance, advice, and praise, but do not necessarily expect or need to participate directly in the other individual's role tasks or success. Their sense of identification and pride in the success of others is sufficient reward. They do not need to take credit for the accomplishments of others whom they have encouraged or whose success they have facilitated. In many ways, they resemble proud parents who watch their children succeed on the playing field.<br><br>VICARIOUS individuals feel very comfortable as spectators or supporters of others who are the main achievers, rather than engaging in action that leads to a direct achievement of their own. They offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result.<br><br>Even when they do not have a direct relationship with an achiever and only identify with that individual from afar, they, nonetheless, feel a sense of achievement when that other individual succeeds. They treat organizations in a similar fashion, identifying with their successes and failures. Organizations receive an extra boost from dedicated VICARIOUS achievers who are always rooting for them."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description9.gif'>" end if
	end select
	UnusedOASI = temp
end function

'	Response.Write("session('language')=" & session("language") )

%>
