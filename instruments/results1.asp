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

	if (not isNull(session("resultsAccess")) and session("resultsAccess") = true and not isNull(session("asiID")) and session("asiID") <> "" and not isNull(session("invLastName")) and session("invLastName") <> "") or validateAccess(ID) then
		'good login
	else
		'before erroring, check if coming from Certified Practitioner
		if not session("memberAccess") and not session("passAccess") then
			Response.Redirect("inventory_iderr.asp")
		else
			'example link from CP: /instruments/results.asp?passLevel=results&view=true&ID=33416&lastName=Nafus
			session("asiID") = Request.QueryString("ID")
			session("invLastName") = Request.QueryString("lastName")
		end if
	end if
	PGRAPH = Request.QueryString("PGRAPH") '99=From PHP -> createPolarGraph.PHP
	PGRAPH = 99 'JWTEMP

	passLevel = Request.QueryString("passLevel") ' ASI - used for re-direct
	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")
	lblVersion = Request.QueryString("lbl")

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
	lastNameSQ=replace(lastName,"%27","'") 'handle escaped URL single quotes
	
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

<!--#include virtual='/ssi/functions_formatting4.asp'-->

<!--#include virtual='/ssi/display_style_scores.asp'-->

<!--#include virtual='/ssi/graph.asp'-->
<link rel="stylesheet" href="/print.css" type="text/css" media="print" />
<%
'	+++++	Define page vars
	frameName = "results1"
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

	uniqueKey = request.QueryString("uniqueKey")
  	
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
				StyleScore = setUp & "<td align='left'><font color='blue' size='4'>&nbsp;&nbsp;(" & formatNumber(scores(1,index),1) & ")<br>" & spacerPad & "</td></tr><tr><td colspan='2'><img src='" & getServerImageUrl() & "images/spacer.gif' width='1' height='2'></td></tr></table>" & chr(10)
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
		SQL = "SELECT contact.firstName, contact.lastName, contact.groupCode, contact.lblDate, contact.lblVersion, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, demog.sex FROM (contact INNER JOIN userInfo ON contact.ID = userInfo.ID) INNER JOIN demog ON contact.ID=demog.ID WHERE contact.ID=" & ID & " AND contact.lastName= """ & lastNameSQ & """"
		if lastName = "" then SQL = "SELECT contact.firstName, contact.lastName, contact.groupCode, contact.lblDate, contact.lblVersion, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, demog.sex FROM (contact INNER JOIN userInfo ON contact.ID = userInfo.ID) INNER JOIN demog ON contact.ID=demog.ID WHERE contact.ID = " & ID
	
		if passLevel = "assetResults" then ' ASSET results requested
'			SQL = "SELECT contact.*, userInfo.* FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID WHERE (((contact.ID) = " & ID & ") AND ((contact.lastName) = """ & lastName & """))"
			SQL = "SELECT contact.assetTitle, contact.firstName, contact.lastName, contact.groupCode, contact.lblDate, contact.lblVersion, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID WHERE contact.ID=" & ID & " AND contact.lastName=""" & lastNameSQ & """"
			if lastName = "" then SQL = "SELECT contact.assetTitle, contact.firstName, contact.lastName, contact.groupCode, contact.lblDate, contact.lblVersion, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID WHERE contact.ID=" & ID
			if lblVersion <> "" then
				SQL = SQL & " and lblVersion=""" & lblVersion & """"
			end if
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
				
			case "13O"
				lblVersionText = "Organizational Inventory (L-BL OASI)"
				graphColor = application("graphColorDefault")
				if rsDB("sex") = 1 then graphColor = application("graphColorOasiM")
				if rsDB("sex") = 2 then graphColor = application("graphColorOasiF")

			case "13AR"
				lblVersionText = "Aspirational Individual Inventory (L-BL A-ASI)"
				graphColor = application("graphColorDefault")
				if rsDB("sex") = 1 then graphColor = application("graphColorAsiM")
				if rsDB("sex") = 2 then graphColor = application("graphColorAsiF")
				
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
				lblVersionText = "Situational Evaluation Technique (ASSET-T)"
				graphColor = application("graphColorAsset")
				assetTitle = rsDB("assetTitle")

			case "13PA"
				lblVersionText = "Situational Evaluation Technique (ASSET-P)"
				graphColor = application("graphColorAsset")
				assetTitle = rsDB("assetTitle")
				
			case "13EG","13EM","13EF"
				lblVersionText = "Evaluation Group Composite graph (360&deg; ASI)"
				graphColor = application("graphColor360")
				if rsDB("sex") = 1 then graphColor = application("graphColor360M")
				if rsDB("sex") = 2 then graphColor = application("graphColor360F")
				
			case "13AEG","13AEM","13AEF"
				lblVersionText = "Aspirational Evaluation Group Composite graph (360&deg; ASI)"
				graphColor = application("graphColor360")
				if rsDB("sex") = 1 then graphColor = application("graphColor360M")
				if rsDB("sex") = 2 then graphColor = application("graphColor360F")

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
					extraWhereSql = " AND lblVersion='13R' AND sex=1" ' calculate composite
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
		if session("onWeb") then imageUrl = "https://" & application("domainName") & "/"
		URLArray = Split(Request.ServerVariables("URL"), "/")
		if URLArray(1) = "_stage" then imageUrl = imageUrl & URLArray(1) & "/"
		newGraphUrl = imageUrl & "results/graphs/" & graphName
		imagePath = server.MapPath("/results/graphs") & "\" & graphName ' used in sendEmailImage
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
		case "13R"
			ASI = true
			OASI = false
			ASPASI = false
			ASPOASI = false
			ASSET = false
			TASKASSET = false
			POSASSET = false
			ASI360 = false
			AspASI360 = false
			frequentText = "The following styles are the ones you tend to use most frequently:"
			if theSplit = 1 then frequentText = "The following style is the one you tend to use most frequently:"
			limitText = "Although the styles that you use most frequently are very useful and important, you should be aware that they have potential limitations.&nbsp; This is particularly the case when individuals rely upon them to the exclusion of other styles:"
			discripText = "The following styles are the ones you tend to use less frequently. Individuals who use these styles gain certain benefits that you may be foregoing unnecessarily:"
			closeText = "As you consider your unique Individual Achieving Styles Profile, please remember that Achieving Styles are learned, not innate. You can increase your available range of Achieving Styles by learning more about each style and practicing those that you currently seldom use but would like to use more.<br>&nbsp;<br>No individual style is intrinsically better than any other. Rather, the purpose of the Connective Leadership/Achieving Styles Model is to identify the broad range of leadership strategies, based on Achieving Styles, available to all leaders. Those leaders who employ the broadest, most flexible leadership repertoires, selected on the basis of situational cues, are most likely to meet the complex challenges of the Connective Era."
	closeText = closeText & "<center><p>If you have any questions, please feel free to contact us."
	closeText = closeText & "<br><strong>" &  Application("companyName") & "</strong>"& vbCrLf
	closeText = closeText & "<br>" &  Application("phoneNum") & vbCrLf
'	closeText = closeText & "<br>Fax: " &  Application("faxNum") & vbCrLf
	closeText = closeText & "<br>" &  Application("mainEmail") & vbCrLf
	closeText = closeText & "<br>www.ConnectiveLeadership.com" & vbCrLf
	closeText = closeText & "<p>&#169; " & Year(now) & " Jean Lipman-Blumen | All rights reserved</center>" & vbCrLf
			

			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_asi_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_asi_ftext" & imgClose
				limitText = imgOpen & "/results_asi_ltext" & imgClose
				discripText = imgOpen & "/results_asi_dtext" & imgClose
				closeText = imgOpen & "/results_asi_ctext" & imgClose
			end if
			
		case "13O"
			ASI = false
			OASI = true
			ASPASI = false
			ASPOASI = false
			ASSET = false
			TASKASSET = false
			POSASSET = false
			ASI360 = false
			AspASI360 = false
			frequentText = "The following styles are the ones that the organization tends to reward most frequently:"
			if theSplit = 1 then frequentText = "The following style is the one that the organization tends to reward most frequently:"
			limitText = "Although the styles that the organization rewards most frequently are very useful and important, be aware that they have the following potential limitations. This is particularly the case when organizations reward those styles to the exclusion of other styles:"
			discripText = "The following styles are the ones the organization tends to reward less frequently. Organizations which reward these styles gain certain benefits that this organization may be foregoing unnecessarily:"
			closeText = "As you consider the organization's unique Organizational Achieving Styles Profile, please remember that rewarding additional Achieving Styles may offer the organization a more complete repertoire of behaviors. No style is intrinsically better than any other. Rather, the purpose of the Connective Leadership/Achieving Styles Model is to identify the broad range of leadership strategies, based on Achieving Styles, and to call attention to the wide range of behaviors available to all leaders and organizations. Those organizations that employ the broadest, most flexible leadership repertoires, selected on the basis of situational cues, are most likely to meet the complex challenges of the Connective Era."
	closeText = closeText & "<center><p>If you have any questions, please feel free to contact us."
	closeText = closeText & "<br><strong>" &  Application("companyName") & "</strong>"& vbCrLf
	closeText = closeText & "<br>Tel.: " &  Application("phoneNum") & vbCrLf
	closeText = closeText & "<br>Fax: " &  Application("faxNum") & vbCrLf
	closeText = closeText & "<br>Email: " &  Application("mainEmail") & vbCrLf
	closeText = closeText & "<br>Web: www." &  Application("domainName") & vbCrLf
	closeText = closeText & "<p>&#169;" & year(date()) &" Jean Lipman-Blumen | All rights reserved</center>" & vbCrLf
			
			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_oasi_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_oasi_ftext" & imgClose
				limitText = imgOpen & "/results_oasi_ltext" & imgClose
				discripText = imgOpen & "/results_oasi_dtext" & imgClose
				closeText = imgOpen & "/results_oasi_ctext" & imgClose
			end if
			
		case "13AR"
			ASI = false
			OASI = false
			ASPASI = true
			ASPOASI = false
			ASSET = false
			TASKASSET = false
			POSASSET = false
			ASI360 = false
			AspASI360 = false
			frequentText = "The following styles are the ones you aspire to use most frequently:"
			if theSplit = 1 then frequentText = "The following style is the ones you aspire to use most frequently:"
			limitText = "Although the styles that you aspire to use most frequently are very useful and important, you should be aware that they have potential limitations. This is particularly the case when individuals rely upon them to the exclusion of other styles:"
			discripText = "The following styles are the ones you aspire to use less frequently. Individuals who use these styles gain certain benefits that you would be foregoing unnecessarily:"
			closeText = "As you consider your unique Individual Achieving Styles Profile, please remember that Achieving Styles are learned, not innate. You can increase your available range of Achieving Styles by learning more about each style and practicing those that you currently seldom use but would like to use more.<br>&nbsp;<br>No individual style is intrinsically better than any other. Rather, the purpose of the Connective Leadership/Achieving Styles Model is to identify the broad range of leadership strategies, based on Achieving Styles, available to all leaders. Those leaders who employ the broadest, most flexible leadership repertoires, selected on the basis of situational cues, are most likely to meet the complex challenges of the Connective Era."
	closeText = closeText & "<center><p>If you have any questions, please feel free to contact us."
	closeText = closeText & "<br><strong>" &  Application("companyName") & "</strong>"& vbCrLf
	closeText = closeText & "<br>Tel: " &  Application("phoneNum") & vbCrLf
	closeText = closeText & "<br>Fax: " &  Application("faxNum") & vbCrLf
	closeText = closeText & "<br>Email: " &  Application("mainEmail") & vbCrLf
	closeText = closeText & "<br>Web: www." &  Application("domainName") & vbCrLf
	closeText = closeText & "<p>&#169; 2013 Jean Lipman-Blumen | All rights reserved</center>" & vbCrLf
			

			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_asi_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_asi_ftext" & imgClose
				limitText = imgOpen & "/results_asi_ltext" & imgClose
				discripText = imgOpen & "/results_asi_dtext" & imgClose
				closeText = imgOpen & "/results_asi_ctext" & imgClose
			end if
			
		case "13AO"
			ASI = false
			OASI = false
			ASPASI = false
			ASPOASI = trueASSET = false
			TASKASSET = false
			POSASSET = false
			ASI360 = false
			AspASI360 = false
			frequentText = "The following styles are the ones that you desire the group/organization to reward most frequently:"
			if theSplit = 1 then frequentText = "The following style is the one that you desire the group/organization to reward most frequently:"
			limitText = "Although the styles that you desire the group/organization to reward most frequently are very useful and important, be aware that they have the following potential limitations. This is particularly the case when groups/organizations reward those styles to the exclusion of other styles:"
			discripText = "The following styles are the ones that you desire the group/organization to reward less frequently. Groups/organizations which reward these styles gain certain benefits that this group/organization may be foregoing unnecessarily:"
			closeText = "As you consider the organization's unique Organizational Achieving Styles Profile, please remember that rewarding additional Achieving Styles may offer the organization a more complete repertoire of behaviors. No style is intrinsically better than any other. Rather, the purpose of the Connective Leadership/Achieving Styles Model is to identify the broad range of leadership strategies, based on Achieving Styles, and to call attention to the wide range of behaviors available to all leaders and organizations. Those organizations that employ the broadest, most flexible leadership repertoires, selected on the basis of situational cues, are most likely to meet the complex challenges of the Connective Era."
	closeText = closeText & "<center><p>If you have any questions, please feel free to contact us."
	closeText = closeText & "<br><strong>" &  Application("companyName") & "</strong>"& vbCrLf
	closeText = closeText & "<br>Tel.: " &  Application("phoneNum") & vbCrLf
	closeText = closeText & "<br>Fax: " &  Application("faxNum") & vbCrLf
	closeText = closeText & "<br>Email: " &  Application("mainEmail") & vbCrLf
	closeText = closeText & "<br>Web: www." &  Application("domainName") & vbCrLf
	closeText = closeText & "<p>&#169;" & year(date()) &" Jean Lipman-Blumen | All rights reserved</center>" & vbCrLf
			
			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_oasi_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_oasi_ftext" & imgClose
				limitText = imgOpen & "/results_oasi_ltext" & imgClose
				discripText = imgOpen & "/results_oasi_dtext" & imgClose
				closeText = imgOpen & "/results_oasi_ctext" & imgClose
			end if
			
		case "13A"
			ASI = false
			OASI = false
			ASPASI = false
			ASPOASI = false
			ASSET = true
			TASKASSET = false
			POSASSET = false
			ASI360 = false
			AspASI360 = false
			frequentText = "Asset:<br>The following styles are the ones that the task tends to reward most frequently:"
			if theSplit = 1 then frequentText = "Asset:<br>The following style is the one that the task tends to reward most frequently:"
			limitText = "Asset:<br>Although the styles that the task rewards most frequently are very useful and important, be aware that they have the following potential limitations. This is particularly the case when tasks reward those styles to the exclusion of other styles:"
			discripText = "Asset:<br>The following styles are the ones the task tends to reward less frequently. Organizations which reward these styles gain certain benefits that this organization may be foregoing unnecessarily:"
'''<Beg comment out sections until ASSET text paragraphs have been revised  -MC 2013-20-02 >
'			closeText = "Asset:<br>As you consider the task's unique Achieving Styles Profile, please remember that rewarding other Achieving Styles may offer the task a more complete repertoire of behaviors. A more complete repertoire of behaviors will be extremely useful in a dynamic, global environment."
'''<Beg comment out sections until ASSET text paragraphs have been revised  -MC 2013-20-02 >
			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_asset_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_asset_ftext" & imgClose
				limitText = imgOpen & "/results_asset_ltext" & imgClose
				discripText = imgOpen & "/results_asset_dtext" & imgClose
				closeText = imgOpen & "/results_asset_ctext" & imgClose
			end if
			
		case "13TA"
			ASI = false
			OASI = false
			ASPASI = false
			ASPOASI = false
			ASSET = false
			TASKASSET = true
			POSASSET = false
			ASI360 = false
			AspASI360 = false
			frequentText = "Asset-T:<br>The following styles are the ones that the task tends to require most frequently:"
			if theSplit = 1 then frequentText = "Asset:<br>The following styles are the ones that the task tends to require most frequently:"
			limitText = "Asset:<br>Although the styles that the task rewards most frequently are very useful and important, be aware that they have the following potential limitations. This is particularly the case when tasks reward those styles to the exclusion of other styles:"
			discripText = "Asset:<br>The following styles are the ones the task tends to reward less frequently. Organizations which reward these styles gain certain benefits that this organization may be foregoing unnecessarily:"
'''<Beg comment out sections until ASSET text paragraphs have been revised  -MC 2013-20-02 >
'			closeText = "Asset:<br>As you consider the task's unique Achieving Styles Profile, please remember that rewarding other Achieving Styles may offer the task a more complete repertoire of behaviors. A more complete repertoire of behaviors will be extremely useful in a dynamic, global environment."
'''<Beg comment out sections until ASSET text paragraphs have been revised  -MC 2013-20-02 >
			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_asset_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_asset_ftext" & imgClose
				limitText = imgOpen & "/results_asset_ltext" & imgClose
				discripText = imgOpen & "/results_asset_dtext" & imgClose
				closeText = imgOpen & "/results_asset_ctext" & imgClose
			end if
			
		case "13PA"
			ASI = false
			OASI = false
			ASPASI = false
			ASPOASI = false
			ASSET = false
			TASKASSET = false
			POSASSET = true
			ASI360 = false
			AspASI360 = false
			frequentText = "Asset-P:<br>The following Achieving Styles are the ones that the position tends to require most frequently:"
			if theSplit = 1 then frequentText = "Asset:<br>The following Achieving Styles are the ones that the position tends to require most frequently:"
			limitText = "Asset:<br>Although the styles that the task rewards most frequently are very useful and important, be aware that they have the following potential limitations. This is particularly the case when tasks reward those styles to the exclusion of other styles:"
			discripText = "Asset:<br>The following styles are the ones the task tends to reward less frequently. Organizations which reward these styles gain certain benefits that this organization may be foregoing unnecessarily:"
'''<Beg comment out sections until ASSET text paragraphs have been revised  -MC 2013-20-02 >
'			closeText = "Asset:<br>As you consider the task's unique Achieving Styles Profile, please remember that rewarding other Achieving Styles may offer the task a more complete repertoire of behaviors. A more complete repertoire of behaviors will be extremely useful in a dynamic, global environment."
'''<Beg comment out sections until ASSET text paragraphs have been revised  -MC 2013-20-02 >
			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_asset_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_asset_ftext" & imgClose
				limitText = imgOpen & "/results_asset_ltext" & imgClose
				discripText = imgOpen & "/results_asset_dtext" & imgClose
				closeText = imgOpen & "/results_asset_ctext" & imgClose
			end if
			
		case "13EG","13EM","13EF"
			ASI = false
			OASI = false
			ASPASI = false
			ASPOASI = false
			ASSET = false
			TASKASSET = false
			POSASSET = false
			ASI360 = true
			AspASI360 = false
			frequentText = "The following styles are the ones your evaluators perceive you use most frequently:"
			if theSplit = 1 then frequentText = "The following style is the one your evaluators perceive you use most frequently:"
			limitText = "Although the styles that your evaluators perceive you use most frequently are very useful and important, you should be aware that they have potential limitations. This is particularly the case when individuals rely upon them to the exclusion of other styles:"
			discripText = "The following styles are the ones your evaluators perceive you use less frequently. Individuals who use these styles gain certain benefits that you may be foregoing unnecessarily:"
			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_asset_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_asset_ftext" & imgClose
				limitText = imgOpen & "/results_asset_ltext" & imgClose
				discripText = imgOpen & "/results_asset_dtext" & imgClose
				closeText = imgOpen & "/results_asset_ctext" & imgClose
			end if
			
		case "13AEG","13AEM","13AEF"
			ASI = false
			OASI = false
			ASPASI = false
			ASPOASI = false
			ASSET = false
			TASKASSET = false
			POSASSET = false
			ASI360 = false
			AspASI360 = true
			frequentText = "The following styles are the ones your evaluators prefer you use most frequently in the future:"
			if theSplit = 1 then frequentText = "The following style is the one your evaluators prefer you use most frequently in the future:"
			limitText = "Although the styles that your evaluators prefer you use most frequently in the future are very useful and important, you should be aware that they have potential limitations. This is particularly the case when individuals rely upon them to the exclusion of other styles:"
			discripText = "The following styles are the ones your evaluators prefer you use less frequently in the future. Individuals who use these styles gain certain benefits that you may be foregoing unnecessarily:"
			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_asset_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_asset_ftext" & imgClose
				limitText = imgOpen & "/results_asset_ltext" & imgClose
				discripText = imgOpen & "/results_asset_dtext" & imgClose
				closeText = imgOpen & "/results_asset_ctext" & imgClose
			end if
			
		case "13G", "13M", "13F", "13GO", "13MO", "13FO"
			ASI = false
			ASPASI = false
			ASPOASI = false
			frequentText = "Group composite:<br>The following styles are the ones that the group tends to reward most frequently:"
			if theSplit = 1 then frequentText = "Group composite:<br>The following style is the one that the group tends to reward most frequently:"
			limitText = "Group composite:<br>Although the styles that the group rewards most frequently are very useful and important, be aware that they have the following potential limitations. This is particularly the case when groups reward those styles to the exclusion of other styles:"
			discripText = "Group composite:<br>The following styles are the ones the group tends to reward less frequently. Groups which reward these styles gain certain benefits that this group may be foregoing unnecessarily:"
			closeText = "Group composite:<br>As you consider the group composite's unique Achieving Styles Profile, please remember that rewarding other Achieving Styles may offer the group a more complete repertoire of behaviors. A more complete repertoire of behaviors will be extremely useful in a dynamic, global environment."
	closeText = closeText & "<center><p>If you have any questions, please feel free to contact us."
	closeText = closeText & "<br><strong>" &  Application("companyName") & "</strong>"& vbCrLf
	closeText = closeText & "<br>Tel: " &  Application("phoneNum") & vbCrLf
	closeText = closeText & "<br>Fax: " &  Application("faxNum") & vbCrLf
	closeText = closeText & "<br>Email: " &  Application("mainEmail") & vbCrLf
	closeText = closeText & "<br>Web: www." &  Application("domainName") & vbCrLf
	closeText = closeText & "<p>&#169; 2013 Jean Lipman-Blumen | All rights reserved</center>" & vbCrLf
			
			
			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_oasi_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_oasi_ftext" & imgClose
				limitText = imgOpen & "/results_oasi_ltext" & imgClose
				discripText = imgOpen & "/results_oasi_dtext" & imgClose
				closeText = imgOpen & "/results_oasi_ctext" & imgClose
			end if
			
		case "13AG", "13AM", "13AF", "13AGO", "13AMO", "13AFO"
			ASI = false
			ASPASI = false
			ASPOASI = false
			frequentText = "Group composite:<br>The following styles are the ones that the group tends to reward most frequently:"
			if theSplit = 1 then frequentText = "Group composite:<br>The following style is the one that the group tends to reward most frequently:"
			limitText = "Group composite:<br>Although the styles that the group rewards most frequently are very useful and important, be aware that they have the following potential limitations. This is particularly the case when groups reward those styles to the exclusion of other styles:"
			discripText = "Group composite:<br>The following styles are the ones the group tends to reward less frequently. Groups which reward these styles gain certain benefits that this group may be foregoing unnecessarily:"
			closeText = "Group composite:<br>As you consider the group composite's unique Achieving Styles Profile, please remember that rewarding other Achieving Styles may offer the group a more complete repertoire of behaviors. A more complete repertoire of behaviors will be extremely useful in a dynamic, global environment."
	closeText = closeText & "<center><p>If you have any questions, please feel free to contact us."
	closeText = closeText & "<br><strong>" &  Application("companyName") & "</strong>"& vbCrLf
	closeText = closeText & "<br>Tel: " &  Application("phoneNum") & vbCrLf
	closeText = closeText & "<br>Fax: " &  Application("faxNum") & vbCrLf
	closeText = closeText & "<br>Email: " &  Application("mainEmail") & vbCrLf
	closeText = closeText & "<br>Web: www." &  Application("domainName") & vbCrLf
	closeText = closeText & "<p>&#169; 2013 Jean Lipman-Blumen | All rights reserved</center>" & vbCrLf
			
			
			if session("language") <> "usa" then
				frequentText = imgOpen & "/results_oasi_ftext" & imgClose
'				if theSplit = 1 then frequentText = imgOpen & "/results_oasi_ftext" & imgClose
				limitText = imgOpen & "/results_oasi_ltext" & imgClose
				discripText = imgOpen & "/results_oasi_dtext" & imgClose
				closeText = imgOpen & "/results_oasi_ctext" & imgClose
			end if
			
		case "13C"
			ASI = false
			ASPASI = false
			ASPOASI = false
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
		showLanguages = true ' for ssi/banner.asp - top banner only - remove languages for printer friendly view
	end if
	
	if Request.QueryString("type") = "print" then	
		menuName = "hide" ' for ssi/banner.asp - top banner only - remove menu for printer friendly view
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
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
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

<body>
<%
if task = "pdf" then
%>
<div class='pdfHide' style="display:none;">
<% end if %>
<!-- Prepare to display results  -->
<!--#include virtual='/ssi/banner.asp'-->

<%
			if Request.QueryString("type") <> "print" then
'				Display 'email page' links and info
				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())

'				Display 'printer friendly' link		
				if not compResults then ' Display ASI, OASI, ASSET or DB composite results
					Response.Write("<div align='center'><a href='" & frameName & ".asp?type=print&passLevel=" & passLevel & "&view=true&lastName=" & replace(lastName,"'","%27") & "&ID=" & ID & "' target='_blank'><img src='../images/system/icon_printer_friendly.png' border='0'></a></div>" & chr(10))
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

	tableSetup = "<div align='center' class='breakHere' style='margin:auto; width:602px;'><center>" & chr(10) & "<table class='fontMed' border='0' cellpadding='0' style='width:600px; margin:auto;' cellspacing='0' width='600' align='center'>" & chr(10)
	tableSetup2 = "<div align='center' class='breakHere'><center>" & chr(10) & "<table class='tableStyle2m' border='0' cellPadding='0' cellSpacing='0' width='100%' align='center'>"
	
	if session("language") <> "usa" then tableSetup2 = "<div align='center' class='breakHere'><center>" & chr(10) & "<table class='tableStyle2m' border='0' cellPadding='0' cellSpacing='0' width='600' align='center'>"
	
'	set spacer for style value 	
	if session("language") = "english" then spacerPad = ""'<br><img src='" & getServerImageUrl() & "images/spacer.gif' width='1' height='2'>"
	if session("language") = "thai" then spacerPad = "" '<br><img src='" & getServerImageUrl() & "images/spacer.gif' width='1' height='19'>"



'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block1Data, user text and leadership model image
	showLanguages = false ' reset for ssi/banner.asp - show language flags on top banner only
'	if session("language") = "usa" then ' only display leadership model fo USA version
		block0Data = "<h3>" & analysisText & "</h3>"
		block0Data = block0Data & "<p><strong>" & prepText & "</strong><br>" & gcText & "<br>" & dateText & "</p>" & chr(10)
		
		block1Data = block1Data & "<img class='img-responsive center-block' src='" & getServerImageUrl() & "images/connectivemodel_large.gif' width='500' height='500' alt='Connective Leadership Model'>"
		block1Data = block1Data & "<h3 class='text-center'>The L-BL Achieving Styles Model</h3>"
		


'	++++++	Add graph to html
	block2Data1 = "<img class='img-responsive center-block' src='<!--replaceUrl-->'>" & chr(10)

	'block2DataEmbed = replace(block2Data,"<!--replaceUrl-->",graphName) ' Prepare graph to be embedded in an email
	block2Data1 = replace(block2Data1,"<!--replaceUrl-->",newGraphUrl) ' prepare graph for html

	block2Data2 = block2Data1 & displayScoresResponsive1() & chr(10) 'use a differnt results display for PDF output
	block2Data3 = block2Data1 & displayScoresResponsive1() & displayScoresResponsive2() & chr(10) '../ssi/display_style_scores.asp
	if showSD then
		block2Data2 = block2Data2 & "<tr><td align='center'><small><font color='#996600'>* Numbers in parenthesis are the Standard Deviation</font></small></td></tr>" & chr(10)
		block2Data3 = block2Data3 & "<tr><td align='center'><small><font color='#996600'>* Numbers in parenthesis are the Standard Deviation</font></small></td></tr>" & chr(10)
	end if


'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block1Data, user text and leadership model image
'	showLanguages = false ' reset for ssi/banner.asp - show language flags on top banner only
'	if session("language") = "usa" then ' only display leadership model fo USA version
'		block1Data = "<div style='width:100%; margin:auto; display:block;'><font class='fontHeading2'>&nbsp;<br>" & analysisText & "</font><br>"
'		block1Data = block1Data & "<font class='fontlarge'>" & prepText & "<br></font><font class='fontMed'>" & gcText & "<br>" & dateText & "</font>" & chr(10)
'		block1Data = block1Data & "<br><font class='fontHeading'>&nbsp;<br>The L-BL Achieving Styles Model</font></div>"
'		block1Data = block1Data & "<div style='display:block;'><br>&nbsp;<br><img src='" & getServerImageUrl() & "images/connectivemodel_color_large.jpg' width='600' height='600' alt='Connective Leadership Model' style='margin:auto; width:600px;'></div>"
'		
'		block1Data = tableSetup & "<tr><td align='center'><center>" & block1Data & "</center></td></tr>" & chr(10) & getBlockHtmlCloseTable()' & "&nbsp;"
'
'	end if ' session("language") = "usa"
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
	block2Data = block2Data & "<tr><td align='center'><div style='display:block;'>&nbsp;<br><font class='fontHeading'>" & analysisText & "</font></div><br>"
	block2Data = "<tr><td align='center'><div style='display:block; height:490px;'><img src='<!--replaceUrl-->' border='0' style='width:594px; height:484px; margin:auto;' width='594' height='484'></div></td></tr>" & chr(10)

	'block2DataEmbed = replace(block2Data,"<!--replaceUrl-->",graphName) ' Prepare graph to be embedded in an email
	block2Data = replace(block2Data,"<!--replaceUrl-->",newGraphUrl) ' prepare graph for html

'	++++++++++++++ CODE relocated 12/16/2008 to allow the frequentText to be IS/ARE sensitive
'	+++++	Create block3Data, scores and name info
'	call sortScores() ' sort entire scores() array from higest to lowest : ssi/display_style_scores.asp
'	++++++++++++++ CODE relocated end
	 
	block2Data = block2Data & "<tr><td align='center'><div style='display:block !important; clear:both; width:600px;'>&nbsp;<br>" & displayScores(570) & "</div></td></tr>" & chr(10) '../ssi/display_style_scores.asp
	if showSD then block2Data = block2Data & "<tr><td align='center'><small><font color='#996600'>* Numbers in parenthesis are the Standard Deviation</font></small></td></tr>" & chr(10)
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

		if not session("resultsAccess") or (session("resultsAccess") and not ASI360 and not AspASI360) then
			block4Data = "<tr><td class='fontLarge'>" & frequentText & "</td></tr>" & chr(10)
			for counter = 1 to theSplit ' theSplit=number of styles used most frequently
				block4Data = block4Data & "<tr><td>"
				block4Data = block4Data & "&nbsp;<br><font color='blue' size='4'>"
				block4Data = block4Data & StyleScore(counter) ' function
				block4Data = block4Data & "</font></td></tr>" & chr(10)
				block4Data = block4Data & "<tr><td>"
				
				if ASI then
					block4Data = block4Data & StrengthASI(counter)
				elseif OASI then
					block4Data = block4Data & StrengthOASI(counter)
				elseif ASPASI then
					block4Data = block4Data & StrengthASI(counter)
				elseif ASPOASI then
					block4Data = block4Data & StrengthOASI(counter)
				elseif TASKASSET then
					block4Data = block4Data & StrengthASSETTask(counter)
				elseif POSASSET then
					block4Data = block4Data & StrengthASSETPos(counter)
				elseif ASI360 then
					block4Data = block4Data & StrengthASI(counter)
				elseif AspASI360 then
					block4Data = block4Data & StrengthASI(counter)
				else 
					block4Data = block4Data & StrengthASSET(counter)
				end if
				block4Data = block4Data & "</td></tr>" & chr(10)
			next
			
			block4Data = block4Data & "<tr><td align='center'><img src='" & getServerImageUrl() & "images/div_curly.gif' width='40' height='19'></td></tr>"
			
			block4Data = tableSetup2 & block4Data & getBlockHtmlCloseTable()
			block4Data = getBlockHtmlBanner() & block4Data
		end if

'	+++++	Create block5Data, Limitations of frequently used skills

		if not TASKASSET and not POSASSET and not ASSET then
			if not session("resultsAccess") or (session("resultsAccess") and not ASI360 and not AspASI360) then
				block5Data = "<tr><td class='fontLarge'>" & limitText & "</td></tr>" & chr(10)
				for counter = 1 to theSplit
					block5Data = block5Data & "<tr><td>"
					block5Data = block5Data & "&nbsp;<br><font color='blue' size='4'>"
					block5Data = block5Data & StyleScore(counter)' function
					block5Data = block5Data & "</font></td></tr>" & chr(10)
					block5Data = block5Data & "<tr><td>"
					if ASI then
						block5Data = block5Data & LimitationsASI(counter)
					elseif OASI then
						block5Data = block5Data & LimitationsOASI(counter)
					elseif ASPASI then
						block5Data = block5Data & LimitationsASPASI(counter)
					elseif ASPOASI then
						block5Data = block5Data & LimitationsASPOASI(counter)
					elseif TASKASSET then
						block5Data = block5Data & "" 'LimitationsASSETTask(counter)
					elseif POSASSET then
						block5Data = block5Data & "" 'LimitationsASSETPos(counter)
					elseif ASI360 then
						block5Data = block5Data & LimitationsASI360(counter)
					elseif AspASI360 then
						block5Data = block5Data & LimitationsAspASI360(counter)
					else 
						block5Data = block5Data & "" 'LimitationsASSET(counter)
					end if
					block5Data = block5Data & "</td></tr>" & chr(10)
				next
				
				block5Data = block5Data & "<tr><td align='center'><img src='" & getServerImageUrl() & "images/div_curly.gif' width='40' height='19'></td></tr>"
				
				block5Data = tableSetup2 & block5Data & getBlockHtmlCloseTable()
			end if
		end if
	
	'	+++++	Create block6Data, Skills used less frequently
		if theSplit < 9 then
			if not TASKASSET and not POSASSET and not ASSET then
				if not session("resultsAccess") or (session("resultsAccess") and not ASI360 and not AspASI360) then
					block6Data = "<tr><td class='fontLarge'>" & discripText & "</td></tr>" & chr(10)
					for counter = (theSplit + 1) To 9 ' skills used less frequently
						block6Data = block6Data & "<tr><td>"
						block6Data = block6Data & "&nbsp;<br><font color='blue' size='4'>"
						block6Data = block6Data & StyleScore(counter)' function
						block6Data = block6Data & "</font></td></tr>" & chr(10)
						block6Data = block6Data & "<tr><td>"
						if ASI then
							block6Data = block6Data & UnusedASI(counter)
						elseif OASI then
							block6Data = block6Data & UnusedOASI(counter)
						elseif ASPASI then
							block6Data = block6Data & UnusedASPASI(counter)
						elseif ASPOASI then
							block6Data = block6Data & UnusedASPOASI(counter)
						elseif TASKASSET then
							block6Data = block6Data & "" 'UnusedASSETTask(counter)
						elseif POSASSET then
							block6Data = block6Data & "" 'UnusedASSETPos(counter)
						elseif ASI360 then
							block6Data = block6Data & UnusedASI360(counter)
						elseif AspASI360 then
							block6Data = block6Data & UnusedAspASI360(counter)
						else 
							block6Data = block6Data & "" 'UnusedASSET(counter)
						end if
						block6Data = block6Data & "</td></tr>" & chr(10)
					next
				
					block6Data = block6Data & "<tr><td align='center'><img src='" & getServerImageUrl() & "images/div_curly.gif' width='40' height='19'></td></tr>"
				
					block6Data = tableSetup2 & block6Data & getBlockHtmlCloseTable()
				end if
			end if
		end if
	
'	+++++	Create block7Data, Closing info
	block7Data = "<tr><td><p>" & closeText & "</p></td></tr>" & chr(10)
'	block7Data = block7Data & "<tr><td align='center'>&nbsp;<br><img src='" & getServerImageUrl() & "images/pencil.gif' width='270' height='20'></td></tr>"
	block7Data = getBlockHtmlBanner() & block7Data & "</td></tr>" & getBlockHtmlCloseTable()
	
'	+++++++++++++++++++++++++++++++++++++++
'	+++++	Create report options form html for admin page
	reportFormOpenHtml =					  "<form method='post' action='" & frameName & ".asp?passLevel=" & passLevel & "&view=true&lastName=" & replace(lastName,"'","%27") & "&ID=" & ID & "' name='reportForm' id='reportForm'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='formSubmitted' value='true'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='emailReport' value='false'>" & chr(10)
		
	reportFormCloseHtml = "</form>" & chr(10)

'	+++++	Create email report to an address form html for admin page
	emailFormHtml = makeEmailFormHtml(ID,frameName,emailColSpan,singleEmail,singleEmailSubject,singleEmailBody) ' functions_formatting

'	+++++++++++++++++++++++++++++
'	+++++	Create html for all pages
	if Request.QueryString("type") = "print" then
	block5Data = getBlockHtmlBanner() & block5Data
	block6Data = getBlockHtmlBanner() & block6Data
	end if

	completeReportPage = block1Data & block2Data & block3Data & block4Data & block5Data & block6Data & block7Data
	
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
			htmlEmailMessageEmbed = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & singleEmailBodyHtml & getBlockHtmlCloseTable() & completeReportPage & getBlockHtmlFooter()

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
		autoEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & completeReportPage & getBlockHtmlFooter()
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
					Response.Write("<div align='center'><a href='" & frameName & ".asp?type=print&passLevel=" & passLevel & "&view=true&lastName=" & replace(lastName,"'","%27") & "&ID=" & ID & "' target='_blank'><img src='../images/system/icon_printer_friendly.png' border='0'></a></div>" & chr(10))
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
<%
if task = "pdf" then
%>
</div>
<% end if %>

</body>
</html>
<%

' The following styles are the ones you tend to use most frequently:
function StrengthASI(index) 
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "People who prefer the Intrinsic style tend to be very self-motivated. They do not wait for others to help them. They look within themselves both for motivation and for standards of excellence. Even when others assure them that the job they have done is good enough, they are often dissatisfied, particularly if they do not feel they have given it their best shot. They enjoy the sense of autonomy that comes from not having to rely on others. Being in control of themselves and how they do the task gives them a sense of intellectual and creative freedom. They look within themselves for the resources to perform any given task. Tasks that represent a real challenge interest them regardless of whether or not they will receive any external reward. Doing a task well is reward enough for individuals who prefer this style. They know what needs to be done, and they usually can articulate that vision for others."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength1.gif'>" end if
		case "2"'Competitive
			temp = "People who prefer the Competitive style get tremendous satisfaction from performing a task better than anybody else. Being " & chr(34) & "number one" & chr(34) & " is what counts for them. Competition motivates them to do their best. It turns them on. Oftentimes, if a situation does not involve a competitive element, they lose interest. To avoid this, they frequently try to turn non-competitive situations into contests. If they do not come in first, they are disappointed, but not discouraged. They go back again and again, until they finally succeed."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength2.gif'>" end if
		case "3"'Power
			temp = "People who prefer the Power style like to be in charge of everything: the agenda, the task, events, people, and resources. Leadership positions attract them and give zest and meaning to their activities. They have much less interest in situations that require them to be a follower, since they usually feel that they can do better than the current leader. They are very good at coordinating and organizing people and events. They know how to commandeer resources and use them to take control and get things done. Most of the time, they understand and act upon the need for delegating tasks to others. When they delegate, however, they tend to keep control of the end result. Since they do not relinquish responsibility for the task, they tend to monitor the delegated activity rather closely."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength3.gif'>" end if
		case "4"'Personal
			temp = "People who prefer the Personal style tend to rely on themselves, using their personality, intelligence, wit, humor, charm, personal appearance, family background, and previous achievements as instruments for further success. They enjoy public speaking and usually can convince others to help in their task. They have a flair for dramatic gestures and symbolism, selecting just the right symbol to convey the core meaning and importance of the task. Their knack for taking counter-intuitive, or unexpected, action takes both their supporters and opponents by surprise and captivates their imaginations. They have a highly-developed sense of timing. They know how to use ritual and costume to communicate their message. They are very persuasive and use well-honed negotiating skills to resolve conflicts."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength4.gif'>" end if
		case "5"'Social
			temp = "The basic approach to accomplishing things for people who prefer the Social style involves selecting other people whose special skills, experience, and/or contacts are relevant to the task at hand. They like to do things through other people and always recognize the connections between people and tasks. They keep good mental notes about the specific talents, knowledge, and contacts of all their associates and easily link them to appropriate tasks. They have strong political and networking skills, which they call upon comfortably. They keep in touch with a large network of people, who feel remembered, liked, and ready to help them. They gladly put associates who need assistance in touch with the most appropriate helper. They are more likely to pick up the telephone and call someone for information than to go to the library or database to dig it out for themselves. Their network is their database."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "People who prefer the Entrusting style know how to make other people feel that they are counting on them. Their confidence in others makes them feel they can do the task, even if they have no specifically relevant experience, skills, or contacts. They entrust their goals and tasks to others and believe those to whom they entrust the task can accomplish it as well as, or even better than, they can on their own. When they entrust a task to an associate, they generally expect that person to come through with minimal supervision. Their entrusting style usually has the effect of empowering those on whom they rely, although, at the outset, those entrusted with the task may quietly wish for more explicit directions and advice. Nonetheless, people who prefer this style are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help with their tasks. They use “leadership through expectation.” They are less concerned than the social achiever/leader about selecting the most appropriate person for a specific task, because they simply believe that people will entrusted with a task reach within themselves to live up to the entruster's flattering expectations."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "People who prefer the Collaborative style enjoy accomplishing a task by doing it with others, from a single collaborator to a team. Faced with a task, their first response is to call on one or several others to participate in the project. They feel an added surge of enthusiasm and creativity when they do things with others. Working in isolation rarely turns them on, and they usually try to avoid it. They like the camaraderie of working with others and feel devoted to the group and its goals. They are willing to do their portion of the work, but they also expect to receive their fair share of the prize. If the team does not succeed, they also accept their proper measure of responsibility."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength7.gif'>" end if
		case "8"'Contributory
			temp = "People who prefer to use the Contributory style enjoy working behind the scenes to help others accomplish their tasks. They take satisfaction from doing their part well so that the other person or group is successful. They know that their contribution has made a difference to the other party's success, and this gives them a satisfying sense of accomplishment. They see themselves as a partner in the other person's task, but they also understand that the major accomplishment belongs to the other person. They are pleased to participate in important undertakings and often volunteer to help others whose goals they respect."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "People who prefer the Vicarious style get a real sense of accomplishment from the success of others with whom they identify. They know how to be a good mentor, offering encouragement and guidance to others. They are happy to support other individuals and groups with reassurance, direction, and praise, but they do not get into the act themselves. They feel very comfortable as a spectator or supporter of someone who is the main achiever, rather than as a direct participant in the task. Their sense of pride in the success of others is sufficient reward; they do not need to take credit for their accomplishments."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength9.gif'>" end if
	end select							 
	StrengthASI = temp
end function

function StrengthASPASI(index) 
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "People who prefer the Intrinsic style tend to be very self-motivated. They do not wait for others to help them. They look within themselves both for motivation and for standards of excellence. Even when others assure them that the job they have done is good enough, they are often dissatisfied, particularly if they do not feel they have given it their best shot. They enjoy the sense of autonomy that comes from not having to rely on others. Being in control of themselves and how they do the task gives them a sense of intellectual and creative freedom. They look within themselves for the resources to perform any given task. Tasks that represent a real challenge interest them regardless of whether or not they will receive any external reward. Doing a task well is reward enough for individuals who prefer this style. They know what needs to be done, and they usually can articulate that vision for others."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength1.gif'>" end if
		case "2"'Competitive
			temp = "People who prefer the Competitive style get tremendous satisfaction from performing a task better than anybody else. Being ""number one"" is what counts for them. Competition motivates them to do their best. It turns them on. Oftentimes, if a situation does not involve a competitive element, they lose interest. To avoid this, they frequently try to turn non-competitive situations into contests. If they do not come in first, they are disappointed, but not discouraged. They go back again and again, until they finally succeed."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength2.gif'>" end if
		case "3"'Power
			temp = "People who prefer the Power style like to be in charge of everything: the agenda, the task, events, people, and resources. Leadership positions attract them and give zest and meaning to their activities. They have much less interest in situations that require them to be a follower, since they usually feel that they can do better than the current leader. They are very good at coordinating and organizing people and events. They know how to commandeer resources and use them to take control and get things done. Most of the time, they understand and act upon the need for delegating tasks to others. When they delegate, however, they tend to keep control of the end result. Since they do not relinquish responsibility for the task, they tend to monitor the delegated activity rather closely."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength3.gif'>" end if
		case "4"'Personal
			temp = "People who prefer the Personal style tend to rely on themselves, using their personality, intelligence, wit, humor, charm, personal appearance, family background, and previous achievements as instruments for further success. They enjoy public speaking and usually can convince others to help in their task. They have a flair for dramatic gestures and symbolism, selecting just the right symbol to convey the core meaning and importance of the task. Their knack for taking counter-intuitive, or unexpected, action takes both their supporters and opponents by surprise and captivates their imaginations. They have a highly-developed sense of timing. They know how to use ritual and costume to communicate their message. They are very persuasive and use well-honed negotiating skills to resolve conflicts."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength4.gif'>" end if
		case "5"'Social
			temp = "The basic approach to accomplishing things for people who prefer the Social style involves selecting other people whose special skills, experience, and/or contacts are relevant to the task at hand. They like to do things through other people and always recognize the connections between people and tasks. They keep good mental notes about the specific talents, knowledge, and contacts of all their associates and easily link them to appropriate tasks. They have strong political and networking skills, which they call upon comfortably. They keep in touch with a large network of people, who feel remembered, liked, and ready to help them. They gladly put associates who need assistance in touch with the most appropriate helper. They are more likely to pick up the telephone and call someone for information than to go to the library or database to dig it out for themselves. Their network is their database."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "People who prefer the Entrusting style know how to make other people feel that they are counting on them. Their confidence in others makes them feel they can do the task, even if they have no specifically relevant experience, skills, or contacts. They entrust their goals and tasks to others and believe those to whom they entrust the task can accomplish it as well as, or even better than, they can on their own. When they entrust a task to an associate, they generally expect that person to come through with minimal supervision. Their entrusting style usually has the effect of empowering those on whom they rely, although, at the outset, those entrusted with the task may quietly wish for more explicit directions and advice. Nonetheless, people who prefer this style are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help with their tasks. They use “leadership through expectation.” They are less concerned than the social achiever/leader about selecting the most appropriate person for a specific task, because they simply believe that people will entrusted with a task reach within themselves to live up to the entruster's flattering expectations."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "People who prefer the Collaborative style enjoy accomplishing a task by doing it with others, from a single collaborator to a team. Faced with a task, their first response is to call on one or several others to participate in the project. They feel an added surge of enthusiasm and creativity when they do things with others. Working in isolation rarely turns them on, and they usually try to avoid it. They like the camaraderie of working with others and feel devoted to the group and its goals. They are willing to do their portion of the work, but they also expect to receive their fair share of the prize. If the team does not succeed, they also accept their proper measure of responsibility."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength7.gif'>" end if
		case "8"'Contributory
			temp = "People who prefer to use the Contributory style enjoy working behind the scenes to help others accomplish their tasks. They take satisfaction from doing their part well so that the other person or group is successful. They know that their contribution has made a difference to the other party's success, and this gives them a satisfying sense of accomplishment. They see themselves as a partner in the other person's task, but they also understand that the major accomplishment belongs to the other person. They are pleased to participate in important undertakings and often volunteer to help others whose goals they respect."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "People who prefer the Vicarious style get a real sense of accomplishment from the success of others with whom they identify. They know how to be a good mentor, offering encouragement and guidance to others. They are happy to support other individuals and groups with reassurance, direction, and praise, but they do not get into the act themselves. They feel very comfortable as a spectator or supporter of someone who is the main achiever, rather than as a direct participant in the task. Their sense of pride in the success of others is sufficient reward; they do not need to take credit for their accomplishments."
			if session("language") <> "usa" then temp = imgOpen & "/results_strength9.gif'>" end if
	end select							 
	StrengthASPASI = temp
end function

function StrengthOASI(index) 
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "Groups or organizations that prefer the Intrinsic style tend to reward individuals who are very self-motivated. Groups/organizations that reward this leadership behavior prefer people who are self-reliant and do not wait for others to help them. They value individuals who looks within themselves both for their own motivation and standards of excellence. The group/organization rewards individuals who enjoy the sense of autonomy that comes from not relying on others. Being in control of themselves and how they do the task gives such individuals a sense of intellectual and creative freedom. Even when others assure them that the job they have done is good enough, Individuals who prefer Intrinsic behavior often are not completely satisfied, particularly if they do not feel they have given it their best shot. Groups/organizations that value Intrinsic behavior reward individuals who look within themselves for the resources to perform any given task, as well as for the evaluation of its performance. They also reward individuals who are interested in tasks that represent a real challenge, regardless of whether or not they will receive any external reward. Doing a task well is reward enough for these individuals."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "Groups or organizations that prefer the Competitive style tend to reward individuals who derive tremendous satisfaction from performing a task better than anybody else. Being ""number one"" is what counts for such individuals. This group/organization values competition in order to motivate individuals to do their best. This group/organization values people who frequently turn non-competitive situations into contests to motivate their members. This group/organization not only values individuals who come in first, but also those individuals who, when they do not succeed, go back again and again, until they finally succeed."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "Groups or organizations that prefer the Power style tend to reward individuals who like to organize and be in charge of other individuals, situations, and resources. This group/organization values individuals to whom leadership positions are attractive and give meaning to their activities. These groups/organizations tend to reward individuals who have much less interest in situations that require them to be a follower, since they usually feel that they can do better than the current leaders. Groups/organizations that prefer the Power style reward people who are very good at coordinating and organizing people and events. They reward people who know how to commandeer resources and use them to take control. These groups/organizations value individuals who, most of the time, understand and act upon the need for delegating tasks to others. (When such individuals delegate tasks, however, they still maintain control over the end result.) This group/organization rewards individuals who do not fully relinquish responsibility for tasks, and closely monitor the activities of the group or individual to whom they have delegated the tasks."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "Groups or organizations that prefer the Personal style tend to reward individuals who use their personalities, intelligence, wit, humor, charm, personal appearance, family background, and previous achievements as instruments for further success. These groups/organizations reward individuals who enjoy public speaking and usually can convince their audience to help the group accomplish its task. They value individuals who have a flair for dramatic gestures and symbolism, including selecting just the right symbol to convey the importance and central meaning of their task. This type of group/organization rewards individuals whose charismatic approach attracts other people and who have a knack for making counter-intuitive gesture or taking unexpected action that surprises their supporters and opponents. Groups/organizations who prefer the Personal style value individuals who have a highly developed sense of timing. They reward members who know how to utilize ritual, costume, and timing to convey the meaning and importance of their cause to their audience. These types of individuals are very persuasive and use well-honed negotiating and mediating skills to resolve conflicts. Groups/organizations who prefer the Personal style reward individuals who make their tasks so attractive and exciting that others like to work with them."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "Groups or organizations that prefer the Social style tend to reward individuals who are adept in selecting other people whose special skills, knowledge, experience, and/or contacts are relevant to the task at hand. This group/organization values individuals who know how to do things through other people and recognize the connections between people and tasks. They reward members who have strong networking and political skills, and can call upon them comfortably. Groups/organizations that prefer the Social style value individuals who maintain connections with many people and put many of their ""contacts"" in touch with one another. They reward individuals who are more likely to pick up the telephone and call an associate(s) for help than go to the library or database to dig out the information for themselves. (Their network is their database.) This group/organization values individuals with strong political skills, which they use to good advantage.  The group/organization believes it's not ""what you know, but whom you know"" that counts."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "Groups or organizations that prefer the Entrusting style tend to reward individuals who know how to make other people feel that they are counting on them. These groups/organizations value individuals whose confidence they display in others makes the people they call upon feel they can do the task. These groups/organizations rewards members who entrust their goals and tasks to individuals and groups whom they believe can accomplish these assignments as well as, or even better than, they can on their own. Group/organizations that value and reward Entrusting style leadership behaviors prefer individuals who, when they assign a task to an associate(s), generally expect that party to perform with minimal supervision. This ""leadership by expectation"" usually has the effect of empowering those on whom they rely and eliciting their creativity. (Those who are given such assignments, however, may quietly wish for more explicit directions and advice at the outset.) Nonetheless, the group/organization rewards members who have a talent for bringing out the best in others. In most cases, they value individuals who simply expect everyone around them to help with the group's tasks. Groups/organizations that reward individuals who use the Entrusting style are less concerned than those groups/organizations that value individuals with the Social style about selecting just the right person for a specific task. They simply expect people to reach within themselves to live up to their flattering expectations.  They agree on the ends, but leave the means to the entrusted individual, making clear that they meet high ethical and legal standards."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "Groups or organizations that prefer the Collaborative style tend to reward individuals whose preferred means of accomplishing a task is to do it as a team project. They value individuals who, when faced with a task, tend to call others together to brainstorm about the project. These groups/organizations tend to reward individuals who feel an added surge of enthusiasm and creativity when the group's/organization's members work together on things. These groups/organizations encourage members to try to avoid working in isolation. They value members who enjoy the camaraderie of working with others and prefer team work over the solitude of doing things individually. Groups/organizations that prefer the Collaborative style value members who are willing to do their fair share of the work, but who also expect to receive their fair portion of the prize. They create an atmosphere that encourages each member to accept his or her portion of responsibility, even if the team does not succeed."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "Groups or organizations that prefer the Contributory style tend to reward individuals who enjoy working behind the scenes to help others accomplish their tasks. They value individuals who excel in staff functions. They reward members who do their part so well that the party they help is usually successful. These groups/organizations tends to reward individuals who know that their contribution to other associates' tasks has been a major factor -- sometimes even the critical difference – in the successful completion of those projects that gives people who prefer Contributory behavior a sense of accomplishment. Such groups/organizations value individuals who see themselves as contributors to the other party's task, but who, nonetheless, are always aware that the major accomplishment belongs to the other party. Groups/organizations that prefer the Contributory style create an environment that enables their members to be pleased to participate in important projects and volunteer to help other individuals, groups, or organizations whose purpose they respect."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "Groups or organizations that prefer the Vicarious style tend to reward individuals who derive a real sense of accomplishment when the people, group, or organization with whom they identify succeeds. Its members know how to be good mentors, offering encouragement and guidance to others. Such groups/organizations encourage their members to support others enthusiastically with reassurance, guidance, and praise, but not to get into the act themselves. These groups/organizations value individuals who, when others with whom they strongly identify succeed, feel a real sense of accomplishment themselves. They reward individuals who feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to direct achievement of their own. Members of groups/organizations that value and reward individuals who prefer the Vicarious style try to offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	StrengthOASI = temp
end function

function StrengthASPOASI(index) 
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "Groups or organizations that prefer the Intrinsic style tend to reward individuals who are very self-motivated. Groups/organizations that reward this leadership behavior prefer people who are self-reliant and do not wait for others to help them. They value individuals who looks within themselves both for their own motivation and standards of excellence. The group/organization rewards individuals who enjoy the sense of autonomy that comes from not relying on others. Being in control of themselves and how they do the task gives such individuals a sense of intellectual and creative freedom. Even when others assure them that the job they have done is good enough, Individuals who prefer Intrinsic behavior often are not completely satisfied, particularly if they do not feel they have given it their best shot. Groups/organizations that value Intrinsic behavior reward individuals who look within themselves for the resources to perform any given task, as well as for the evaluation of its performance. They also reward individuals who are interested in tasks that represent a real challenge, regardless of whether or not they will receive any external reward. Doing a task well is reward enough for these individuals."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "Groups or organizations that prefer the Competitive style tend to reward individuals who derive tremendous satisfaction from performing a task better than anybody else. Being ""number one"" is what counts for such individuals. This group/organization values competition in order to motivate individuals to do their best. This group/organization values people who frequently turn non-competitive situations into contests to motivate their members. This group/organization not only values individuals who come in first, but also those individuals who, when they do not succeed, go back again and again, until they finally succeed."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "Groups or organizations that prefer the Power style tend to reward individuals who like to organize and be in charge of other individuals, situations, and resources. This group/organization values individuals to whom leadership positions are attractive and give meaning to their activities. These groups/organizations tend to reward individuals who have much less interest in situations that require them to be a follower, since they usually feel that they can do better than the current leaders. Groups/organizations that prefer the Power style reward people who are very good at coordinating and organizing people and events. They reward people who know how to commandeer resources and use them to take control. These groups/organizations value individuals who, most of the time, understand and act upon the need for delegating tasks to others. (When such individuals delegate tasks, however, they still maintain control over the end result.) This group/organization rewards individuals who do not fully relinquish responsibility for tasks, and closely monitor the activities of the group or individual to whom they have delegated the tasks."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "Groups or organizations that prefer the Personal style tend to reward individuals who use their personalities, intelligence, wit, humor, charm, personal appearance, family background, and previous achievements as instruments for further success. These groups/organizations reward individuals who enjoy public speaking and usually can convince their audience to help the group accomplish its task. They value individuals who have a flair for dramatic gestures and symbolism, including selecting just the right symbol to convey the importance and central meaning of their task. This type of group/organization rewards individuals whose charismatic approach attracts other people and who have a knack for making counter-intuitive gesture or taking unexpected action that surprises their supporters and opponents. Groups/organizations who prefer the Personal style value individuals who have a highly developed sense of timing. They reward members who know how to utilize ritual, costume, and timing to convey the meaning and importance of their cause to their audience. These types of individuals are very persuasive and use well-honed negotiating and mediating skills to resolve conflicts. Groups/organizations who prefer the Personal style reward individuals who make their tasks so attractive and exciting that others like to work with them."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "Groups or organizations that prefer the Social style tend to reward individuals who are adept in selecting other people whose special skills, knowledge, experience, and/or contacts are relevant to the task at hand. This group/organization values individuals who know how to do things through other people and recognize the connections between people and tasks. They reward members who have strong networking and political skills, and can call upon them comfortably. Groups/organizations that prefer the Social style value individuals who maintain connections with many people and put many of their ""contacts"" in touch with one another. They reward individuals who are more likely to pick up the telephone and call an associate(s) for help than go to the library or database to dig out the information for themselves. (Their network is their database.) This group/organization values individuals with strong political skills, which they use to good advantage.  The group/organization believes it's not ""what you know, but whom you know"" that counts."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting

			temp = "Groups or organizations that prefer the Entrusting style tend to reward individuals who know how to make other people feel that they are counting on them. These groups/organizations value individuals whose confidence they display in others makes the people they call upon feel they can do the task. These groups/organizations rewards members who entrust their goals and tasks to individuals and groups whom they believe can accomplish these assignments as well as, or even better than, they can on their own. Group/organizations that value and reward Entrusting style leadership behaviors prefer individuals who, when they assign a task to an associate(s), generally expect that party to perform with minimal supervision. This “leadership by expectation” usually has the effect of empowering those on whom they rely and eliciting their creativity. (Those who are given such assignments, however, may quietly wish for more explicit directions and advice at the outset.) Nonetheless, the group/organization rewards members who have a talent for bringing out the best in others. In most cases, they value individuals who simply expect everyone around them to help with the group's tasks.” Groups/organizations that reward individuals who use the Entrusting style are less concerned than those groups/organizations that value individuals with the Social style about selecting just the right person for a specific task. They simply expect people to reach within themselves to live up to their flattering expectations.  They agree on the ends, but leave the means to the entrusted individual, making clear that they meet high ethical and legal standards."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "Groups or organizations that prefer the Collaborative style tend to reward individuals whose preferred means of accomplishing a task is to do it as a team project. They value individuals who, when faced with a task, tend to call others together to brainstorm about the project. These groups/organizations tend to reward individuals who feel an added surge of enthusiasm and creativity when the group's/organization's members work together on things. These groups/organizations encourage members to try to avoid working in isolation. They value members who enjoy the camaraderie of working with others and prefer team work over the solitude of doing things individually. Groups/organizations that prefer the Collaborative style value members who are willing to do their fair share of the work, but who also expect to receive their fair portion of the prize. They create an atmosphere that encourages each member to accept his or her portion of responsibility, even if the team does not succeed."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "Groups or organizations that prefer the Contributory style tend to reward individuals who enjoy working behind the scenes to help others accomplish their tasks. They value individuals who excel in staff functions. They reward members who do their part so well that the party they help is usually successful. These groups/organizations tends to reward individuals who know that their contribution to other associates' tasks has been a major factor -- sometimes even the critical difference – in the successful completion of those projects that gives people who prefer Contributory behavior a sense of accomplishment. Such groups/organizations value individuals who see themselves as contributors to the other party's task, but who, nonetheless, are always aware that the major accomplishment belongs to the other party. Groups/organizations that prefer the Contributory style create an environment that enables their members to be pleased to participate in important projects and volunteer to help other individuals, groups, or organizations whose purpose they respect."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "Groups or organizations that prefer the Vicarious style tend to reward individuals who derive a real sense of accomplishment when the people, group, or organization with whom they identify succeeds. Its members know how to be good mentors, offering encouragement and guidance to others. Such groups/organizations encourage their members to support others enthusiastically with reassurance, guidance, and praise, but not to get into the act themselves. These groups/organizations value individuals who, when others with whom they strongly identify succeed, feel a real sense of accomplishment themselves. They reward individuals who feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to direct achievement of their own. Members of groups/organizations that value and reward individuals who prefer the Vicarious style try to offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	StrengthASPOASI = temp
end function

function StrengthASSET(index) 
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "This task requires individuals who prefer the INTRINSIC Achieving Style, that is, people who are very self-motivated and have exceedingly high standards of performance for themselves. To be carried out effectively, this task needs people who want to excel in whatever they do.<br />&nbsp;<br />This task also requires individuals who judge their performance against an internal standard of excellence, that is, against their own previous performance and their own sense of perfection. This task calls for people who are self-reliant, who want to reach outstanding levels of performance, and who do not wait for others to help them. It requires individuals who like significant challenges, regardless of whether or not any external reward is involved. In other words, this task is best performed by individuals who select and perform tasks for the INTRINSIC satisfaction of engaging in a challenging task and doing it well.<br />&nbsp;<br />This task also requires individuals who enjoy the sense of autonomy that comes from not having to rely on others. The culture surrounding the task encourages individuals who derive a sense of intellectual and creative freedom from being in control of themselves, their tasks, and the means to perform those tasks. It needs people who look to themselves for the resources to perform any given assignment. Individuals who feel they know what needs to be done and can articulate this vision for others do well in this task."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "This task needs individuals who use the COMPETITIVE Achieving Style, that is, people who derive satisfaction from performing a task better than anyone else. The culture surrounding the task emphasizes competition. The task requires competitive individuals who compare their performance against an external standard of comparison, that is, the performance of relevant others.<br />&nbsp;<br />This task is best performed by people who get a real thrill from winning and being the ""best."" This task is suited to individuals who are less driven by internal standards of exquisite perfection than by comparisons with the performance of relevant others and their ambition to be ""Number One."""
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "This task requires individuals who prefer the POWER Achieving Style, that is, people who like being in charge of other people, situations, resources, tasks, and decisions. It prefers people who like to be in leadership positions and are less interested in being followers.<br />&nbsp;<br />POWER achievers take satisfaction from being in control and bringing order out of chaos. This task needs people who can keep the task on target in a systematic, orderly way. In fact, this task calls for people who take responsibility for things, even though they may assign or delegate parts of the task to others. Nonetheless, they specify what the end result should be.<br />&nbsp;<br />POWER achievers who like to coordinate and organize people and events would do well in this task. The culture surrounding the task encourages people who can commandeer resources and delegate parts of the task to others, but keep a close eye on how things they have delegated are being handled."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "This task needs and requires individuals who prefer the PERSONAL Achieving Style. PERSONAL achievers use everything about themselves -- their personality, intelligence, wit, humor, educational and family background, personal appearance and previous achievements -- as instruments for further success. These individuals rely on their PERSONAL attributes and achievements to attract others to help them accomplish their tasks. They are very persuasive.<br />&nbsp;<br />This task calls for PERSONAL achievers, who tend to be compelling public speakers, who can convince others to help them accomplish their tasks. It requires people who know how to use dramatic action, including counterintuitive -- or unexpected -- gestures and symbolism, to convey the core meaning and significance of their vision. Such counterintuitive action is usually effective because it takes supporters and opponents, alike, by surprise. It captivates the intended audience's imagination and inspires them to support the PERSONAL individual's vision.<br />&nbsp;<br />This task is suited to people who have a highly-developed sense of timing. Individuals who know how to use ritual, costume, even drama and pageantry, to communicate their message to potential supporters would do this task well. People with strong PERSONAL skills make excellent negotiators and mediators, and this task requires individuals who display these skills."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "This task requires individuals who prefer the SOCIAL Achieving Style, that is, people who demonstrate strong ""networking,"" as well as other social and political skills. It needs people who keep in touch with a wide network of colleagues and friends and who are comfortable putting their ""contacts"" in touch with one another. This task calls for people who are skilled in identifying specific individuals whose special knowledge, skills, background, experience, or contacts are very relevant to their goals.<br />&nbsp;<br />This task requires individuals who know how to do things through other people/groups and who recognize the connections between appropriate people and specific tasks. It calls for individuals who keep good mental notes about the special talents, knowledge, and contacts of their associates and begin to link the most appropriate persons to specific tasks. People who readily use their strong political and networking skills would do this task well.<br />&nbsp;<br />SOCIAL achievers would be good at this task because they keep in touch with large networks of people, who feel remembered, liked, and ready to help. They put associates who need assistance in touch with just the right helper. The task requires people who eagerly call, email, or even ""tweet"" associates for help, instead of using a database or library to find the information for themselves. The task calls for people who understand their network is their database."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "This task requires individuals who are comfortable using the ENTRUSTING Achieving Style and know how to make others feel that they are counted on for important assignments. People who are skilled at ENTRUSTING behavior entrust important goals and tasks to others. They do so with the belief that those whom they have selected can accomplish the task as well as, or even better than, they can. They feel confident about their choices even though the selected individual may have no particularly relevant knowledge, skill, or experience in that area.<br />&nbsp;<br />The task calls for people who put their confidence in others, making them feel they can do an important task even though they have never previously done anything similar. ENTRUSTING achievers empower and inspire others to try new things. Moreover, when ENTRUSTING individuals hand over a task to an associate, they generally expect that person to come through with minimal supervision. In this way, the ENTRUSTING person empowers those upon whom they rely.<br />&nbsp;<br />Some individuals entrusted with such unfamiliar and important tasks may initially wish for more explicit directions and advice. Nonetheless, ENTRUSTING people are very good at bringing out the best, particularly the creativity in others. In most cases, they simply expect everyone around them to help them with their tasks. They count on the fact that the group is composed of talented people.<br />&nbsp;<br />ENTRUSTING achievers engage in ""leadership by expectations."" People who prefer the ENTRUSTING style are less concerned than individuals who rely upon the SOCIAL style about selecting a helper with just the right experience, knowledge, or contacts for a particular task. Their confidence stems from their belief that people will reach within themselves to live up to the entrusting person's flattering expectations, and they are rarely disappointed. Consequently, those counted on by the ENTRUSTING individual usually deliver more than even they thought they could."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "This task emphasizes teamwork and encourages people who prefer COLLABORATIVE behavior. Consequently, it calls for individuals who favor the COLLABORATIVE Achieving Style and enjoy working with others in a team format.<br />&nbsp;<br />People who prefer COLLABORATIVE behavior experience an added surge of enthusiasm, creativity, and dedication from doing things with others. They like the camaraderie of working with others and feel devoted to their team and its goals, as well as to the task. Thus, this task would suit them well.<br />&nbsp;<br />This task calls for all members of the team to do their portion of the work, but also allows all members to receive their fair share of the prize. If the team does not succeed, COLLABORATIVE achievers engaged in the task accept their proper measure of responsibility for the failure. This task requires people who can work effectively on team projects and develop a strong sense of teamwork. This emphasis on collaboration is central to the culture surrounding the task."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "This task requires individuals who prefer the CONTRIBUTORY Achieving Style and like to work behind the scenes to help others accomplish their tasks. The task calls for behavior that allows individuals to help others with significant parts of their role (i.e., their role tasks) without requiring public recognition.<br />&nbsp;<br />At the same time, CONTRIBUTORY achievers understand that their contribution has made a difference to the success of other individuals and the task. Individuals who prefer CONTRIBUTORY strategies see themselves as partners in others' tasks, but they are always aware that the major credit belongs to the other person/group. This style is very effective for individuals who are involved in staff and support functions. Moreover, the culture surrounding the task rewards CONTRIBUTORY behavior."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "This task requires individuals who prefer the VICARIOUS Achieving Style. These individuals derive a genuine sense of accomplishment when others with whom they identify succeed. They are similar to the loyal fans of professional sports teams, rejoicing in their team's success and despairing at its losses.<br />&nbsp;<br />Individuals who are good mentors, offering encouragement and guidance to others would do well in this task. VICARIOUS achievers willingly support others with reassurance, advice, and praise, but do not necessarily expect or need to participate directly in the other individual's role tasks or success. Consequently, VICARIOUS achievers bring special talents to this task. Their sense of pride in the success of others is sufficient require. They do not need to take credit for the accomplishments of others whom they have encouraged or whose success they have facilitated.<br />&nbsp;<br />This is an appropriate task for VICARIOUS achievers, who feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to a direct achievement of their own. This task requires individuals who can offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result. This task calls for the quiet contributions of VICARIOUS achievers, who support and encourage younger and newer members of the group."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	StrengthASSET = temp
end function

function StrengthASSETTask(index) 
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "This task requires individuals who prefer the INTRINSIC Achieving Style, that is, people who are very self-motivated and have exceedingly high standards of performance for themselves. To be carried out effectively, this task needs people who want to excel in whatever they do.<br />&nbsp;<br />This task also requires individuals who judge their performance against an internal standard of excellence, that is, against their own previous performance and their own sense of perfection. This task calls for people who are self-reliant, who want to reach outstanding levels of performance, and who do not wait for others to help them. It requires individuals who like significant challenges, regardless of whether or not any external reward is involved. In other words, this task is best performed by individuals who select and perform tasks for the INTRINSIC satisfaction of engaging in a challenging task and doing it well.<br />&nbsp;<br />This task also requires individuals who enjoy the sense of autonomy that comes from not having to rely on others. The culture surrounding the task encourages individuals who derive a sense of intellectual and creative freedom from being in control of themselves, their tasks, and the means to perform those tasks. It needs people who look to themselves for the resources to perform any given assignment. Individuals who feel they know what needs to be done and can articulate this vision for others do well in this task."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "This task needs individuals who use the COMPETITIVE Achieving Style, that is, people who derive satisfaction from performing a task better than anyone else. The culture surrounding the task emphasizes competition. The task requires competitive individuals who compare their performance against an external standard of comparison, that is, the performance of relevant others.<br />&nbsp;<br />This task is best performed by people who get a real thrill from winning and being the ""best."" This task is suited to individuals who are less driven by internal standards of exquisite perfection than by comparisons with the performance of relevant others and their ambition to be ""Number One."""
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "This task requires individuals who prefer the POWER Achieving Style, that is, people who like being in charge of other people, situations, resources, tasks, and decisions. It prefers people who like to be in leadership positions and are less interested in being followers.<br />&nbsp;<br />POWER achievers take satisfaction from being in control and bringing order out of chaos. This task needs people who can keep the task on target in a systematic, orderly way. In fact, this task calls for people who take responsibility for things, even though they may assign or delegate parts of the task to others. Nonetheless, they specify what the end result should be.<br />&nbsp;<br />POWER achievers who like to coordinate and organize people and events would do well in this task. The culture surrounding the task encourages people who can commandeer resources and delegate parts of the task to others, but keep a close eye on how things they have delegated are being handled."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "This task needs and requires individuals who prefer the PERSONAL Achieving Style. PERSONAL achievers use everything about themselves -- their personality, intelligence, wit, humor, educational and family background, personal appearance and previous achievements -- as instruments for further success. These individuals rely on their PERSONAL attributes and achievements to attract others to help them accomplish their tasks. They are very persuasive.<br />&nbsp;<br />This task calls for PERSONAL achievers, who tend to be compelling public speakers, who can convince others to help them accomplish their tasks. It requires people who know how to use dramatic action, including counterintuitive -- or unexpected -- gestures and symbolism, to convey the core meaning and significance of their vision. Such counterintuitive action is usually effective because it takes supporters and opponents, alike, by surprise. It captivates the intended audience's imagination and inspires them to support the PERSONAL individual's vision.<br />&nbsp;<br />This task is suited to people who have a highly-developed sense of timing. Individuals who know how to use ritual, costume, even drama and pageantry, to communicate their message to potential supporters would do this task well. People with strong PERSONAL skills make excellent negotiators and mediators, and this task requires individuals who display these skills."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "This task requires individuals who prefer the SOCIAL Achieving Style, that is, people who demonstrate strong ""networking,"" as well as other social and political skills. It needs people who keep in touch with a wide network of colleagues and friends and who are comfortable putting their ""contacts"" in touch with one another. This task calls for people who are skilled in identifying specific individuals whose special knowledge, skills, background, experience, or contacts are very relevant to their goals.<br />&nbsp;<br />This task requires individuals who know how to do things through other people/groups and who recognize the connections between appropriate people and specific tasks. It calls for individuals who keep good mental notes about the special talents, knowledge, and contacts of their associates and begin to link the most appropriate persons to specific tasks. People who readily use their strong political and networking skills would do this task well.<br />&nbsp;<br />SOCIAL achievers would be good at this task because they keep in touch with large networks of people, who feel remembered, liked, and ready to help. They put associates who need assistance in touch with just the right helper. The task requires people who eagerly call, email, or even ""tweet"" associates for help, instead of using a database or library to find the information for themselves. The task calls for people who understand their network is their database."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "This task requires individuals who are comfortable using the ENTRUSTING Achieving Style and know how to make others feel that they are counted on for important assignments. People who are skilled at ENTRUSTING behavior entrust important goals and tasks to others. They do so with the belief that those whom they have selected can accomplish the task as well as, or even better than, they can. They feel confident about their choices even though the selected individual may have no particularly relevant knowledge, skill, or experience in that area.<br />&nbsp;<br />The task calls for people who put their confidence in others, making them feel they can do an important task even though they have never previously done anything similar. ENTRUSTING achievers empower and inspire others to try new things. Moreover, when ENTRUSTING individuals hand over a task to an associate, they generally expect that person to come through with minimal supervision. In this way, the ENTRUSTING person empowers those upon whom they rely.<br />&nbsp;<br />Some individuals entrusted with such unfamiliar and important tasks may initially wish for more explicit directions and advice. Nonetheless, ENTRUSTING people are very good at bringing out the best, particularly the creativity in others. In most cases, they simply expect everyone around them to help them with their tasks. They count on the fact that the group is composed of talented people.<br />&nbsp;<br />ENTRUSTING achievers engage in ""leadership by expectations."" People who prefer the ENTRUSTING style are less concerned than individuals who rely upon the SOCIAL style about selecting a helper with just the right experience, knowledge, or contacts for a particular task. Their confidence stems from their belief that people will reach within themselves to live up to the entrusting person's flattering expectations, and they are rarely disappointed. Consequently, those counted on by the ENTRUSTING individual usually deliver more than even they thought they could."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "This task emphasizes teamwork and encourages people who prefer COLLABORATIVE behavior. Consequently, it calls for individuals who favor the COLLABORATIVE Achieving Style and enjoy working with others in a team format.<br />&nbsp;<br />People who prefer COLLABORATIVE behavior experience an added surge of enthusiasm, creativity, and dedication from doing things with others. They like the camaraderie of working with others and feel devoted to their team and its goals, as well as to the task. Thus, this task would suit them well.<br />&nbsp;<br />This task calls for all members of the team to do their portion of the work, but also allows all members to receive their fair share of the prize. If the team does not succeed, COLLABORATIVE achievers engaged in the task accept their proper measure of responsibility for the failure. This task requires people who can work effectively on team projects and develop a strong sense of teamwork. This emphasis on collaboration is central to the culture surrounding the task."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "This task requires individuals who prefer the CONTRIBUTORY Achieving Style and like to work behind the scenes to help others accomplish their tasks. The task calls for behavior that allows individuals to help others with significant parts of their role (i.e., their role tasks) without requiring public recognition.<br />&nbsp;<br />At the same time, CONTRIBUTORY achievers understand that their contribution has made a difference to the success of other individuals and the task. Individuals who prefer CONTRIBUTORY strategies see themselves as partners in others' tasks, but they are always aware that the major credit belongs to the other person/group. This style is very effective for individuals who are involved in staff and support functions. Moreover, the culture surrounding the task rewards CONTRIBUTORY behavior."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "This task requires individuals who prefer the VICARIOUS Achieving Style. These individuals derive a genuine sense of accomplishment when others with whom they identify succeed. They are similar to the loyal fans of professional sports teams, rejoicing in their team's success and despairing at its losses.<br />&nbsp;<br />Individuals who are good mentors, offering encouragement and guidance to others would do well in this task. VICARIOUS achievers willingly support others with reassurance, advice, and praise, but do not necessarily expect or need to participate directly in the other individual's role tasks or success. Consequently, VICARIOUS achievers bring special talents to this task. Their sense of pride in the success of others is sufficient require. They do not need to take credit for the accomplishments of others whom they have encouraged or whose success they have facilitated.<br />&nbsp;<br />This is an appropriate task for VICARIOUS achievers, who feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to a direct achievement of their own. This task requires individuals who can offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result. This task calls for the quiet contributions of VICARIOUS achievers, who support and encourage younger and newer members of the group."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	StrengthASSETTask = temp
end function

function StrengthASSETPos(index) 
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "This position requires individuals who prefer the INTRINSIC Achieving Style, that is, people who are very self-motivated with exceedingly high standards of performance for themselves. To be carried out effectively, this position needs people who want to excel in whatever they do, without concern for any external reward. In other words, this position needs individuals who select and perform tasks for the INTRINSIC satisfaction of engaging in a challenging task and doing it well.<br />&nbsp;<br />This position also calls for individuals who judge their performance against an internal standard of excellence, that is, against their own previous performance and their own sense of perfection. This position is well served by people who are self-reliant, who want to reach outstanding levels of performance, and who do not wait for others to help them.<br />&nbsp;<br />In addition, this position requires individuals who enjoy the sense of autonomy that comes from not having to rely on others. The culture surrounding this position encourages individuals who derive a sense of intellectual and creative freedom from being in control of themselves, their tasks, and the means to perform those tasks. It needs people who look to themselves for the resources to perform any given assignment. Individuals who feel they know what needs to be done and can articulate this vision for others do well in this position."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "This position requires individuals who use the COMPETITIVE Achieving Style, that is, people who derive satisfaction from performing a task better than anyone else. The culture surrounding this position emphasizes competition and winning. It requires competitive individuals who compare their performance against an external standard of comparison, that is, the performance of relevant others.<br />&nbsp;<br />This position is well served by people who get a real thrill from winning and being the best at what they do. Individuals who are less driven by personal standards of exquisite perfection than by comparisons with the performance of relevant others and their ambitions for being ""Number One"" would do well in this position."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "This position requires individuals who prefer the POWER Achieving Style, that is, people who like being in charge of other people, situations, resources, tasks, and decisions. It is best served by people who like to be in leadership positions and are less interested in being followers.<br />&nbsp;<br />This position is well served by POWER achievers, who take satisfaction from bringing order out of chaos. People who can keep the position on target in a systematic, orderly way ordinarily do well in this role. In fact, this position prefers people who take responsibility for things, even though they may assign or delegate parts of the task to others. Nonetheless, they specify what the end result should look like.<br />&nbsp;<br />POWER achievers who like to coordinate and organize people and events do well in this position. The culture encourages people who can commandeer resources and delegate parts of the task to others, but keep a close eye on how things they have delegated are being handled."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "This position needs and requires individuals who prefer the PERSONAL Achieving Style. PERSONAL achievers use everything about themselves -- their personality, intelligence, wit, humor, family background, and previous achievements -- as instruments for further success. These individuals rely on their PERSONAL attributes and achievements to attract others to help them accomplish their tasks. They are very persuasive.<br />&nbsp;<br />This position is suited to PERSONAL individuals, who tend to be compelling public speakers and who can convince others to help them accomplish their tasks relating to their position. People who know how to use dramatic action, particularly counterintuitive -- or unexpected -- gestures and symbolism to convey the core meaning and significance of their vision are well-respected in this position. Such counterintuitive action is usually effective because it takes supporters and opponents, alike, by surprise, captivating the intended audience's imagination and inspiring the intended targets to support the PERSONAL individual's vision.<br />&nbsp;<br />This position calls for people who have a highly-developed sense of timing and know how to use ritual, costume, even drama and pageantry, to communicate their message to potential supporters. People with strong PERSONAL skills make excellent negotiators and mediators, and this position requires individuals who display these skills."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "This position needs individuals who prefer the SOCIAL Achieving Style, that is, people who demonstrate strong ""networking,"" as well as other social and political skills. It appreciates people who keep in touch with a wide network of colleagues and friends and who are comfortable putting their ""contacts"" in touch with one another. When they need to accomplish a task, people who are skilled in the SOCIAL style select specific individuals whose special knowledge, skills, background, experience, or contacts are very relevant to the task at hand.<br />&nbsp;<br />This position requires members who know how to do things through other people/groups and who recognize the connections between appropriate people and specific tasks. It respects individuals who keep good mental notes about the special talents, knowledge, and contacts of their associates and begin to link the most appropriate persons to specific tasks. This position suits people who readily use their strong political and networking skills.<br />&nbsp;<br />SOCIAL achievers keep in touch with large networks of people, who feel remembered, liked, and ready to help. They put associates who need assistance in touch with just the right helper. The position calls for people who eagerly call, email, or even ""tweet"" associates for help instead of using a database or library to find the information for themselves. The position would be well suited to people who prefer the SOCIAL Achieving Style, their network is their database."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "This position requires individuals who are comfortable using the ENTRUSTING Achieving Style and know how to make others feel that they are counted on for important assignments. People who are skilled at ENTRUSTING behavior entrust important goals and tasks to others. They do so with the belief that those whom they have selected can accomplish the task as well as, or even better than, they can. They feel confident about their choices even though the selected individual may have no particularly relevant knowledge, skill, or experience in that area.<br />&nbsp;<br />The position requires people who put their confidence in others, making them feel they can do an important task even though they have never previously done anything similar. ENTRUSTING achievers empower and inspire others to try new things, and that is part of this position's culture. Moreover, when ENTRUSTING individuals hand over a task to an associate, they generally expect that person to come through with minimal supervision. In this way, the ENTRUSTING person empowers those upon whom they rely.<br />&nbsp;<br />Some individuals entrusted with such unfamiliar and important tasks may quietly wish for more explicit directions and advice. Nonetheless, ENTRUSTING people are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help them with their tasks. They count on the fact that the organization has vetted all of its members, so they can count on any member.<br />&nbsp;<br />ENTRUSTING achievers engage in ""leadership by expectations."" People who prefer the ENTRUSTING style are less concerned than individuals who rely upon the SOCIAL style about selecting a helper with just the right experience, knowledge, or contacts for a particular task. Their confidence stems from their belief that people will reach within themselves to live up to the entrusting person's flattering expectations, and they are rarely disappointed. This role needs individuals to deliver more than even they thought they could."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "This position calls for teamwork and encourages people who prefer COLLABORATIVE behavior. Consequently, it needs and requires individuals who favor the COLLABORATIVE Achieving Style and enjoy working with others in a team format.<br />&nbsp;<br />People who prefer COLLABORATIVE behavior experience an added surge of enthusiasm, creativity, and dedication from doing things with others. They like the camaraderie of working with others and feel devoted to their team and its goals, as well as to the position. Those people would suit this position.<br />&nbsp;<br />COLLABORATIVE achievers expect all members of the team to do their portion of the work, but also expect all members will receive their fair share of the prize. If the team does not succeed, COLLABORATIVE achievers accept their proper measure of responsibility for the failure. Using this style enables all the participants to work more effectively on team projects and to develop a better sense of teamwork. This emphasis on collaboration is central to the culture surrounding this position."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "This position needs individuals who prefer the CONTRIBUTORY Achieving Style and prefer to work behind the scenes to help others accomplish their tasks. The position encourages behavior that allows individuals to help others with significant parts of their role (i.e., their role tasks) without requiring public recognition.<br />&nbsp;<br />At the same time, CONTRIBUTORY achievers understand that their contribution has made a difference to the success of other individuals. Individuals who prefer CONTRIBUTORY strategies see themselves as partners in others' tasks, but they are always aware that the major credit belongs to the other person/group. This style is very effective for individuals who are involved in staff and support functions. Moreover, the culture surrounding this position needs CONTRIBUTORY behavior in these positions."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "This position needs individuals who prefer the VICARIOUS Achieving Style. These individuals derive a genuine sense of accomplishment when the person(s) or the role(s) with whom they identify succeed. They are similar to the loyal fans of professional sports teams, rejoicing in their team's success and despairing at its losses.<br />&nbsp;<br />Individuals who prefer the VICARIOUS Achieving Style are good mentors, offering encouragement and guidance to others. VICARIOUS achievers willingly support others with reassurance, advice, and praise, but do not necessarily expect or need to participate directly in the other individual's tasks or success. Their sense of pride in the success of others is sufficient require. They do not need to take credit for the accomplishments of others whom they have encouraged or whose success they have facilitated.<br />&nbsp;<br />VICARIOUS achievers feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to a direct achievement of their own. They offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	StrengthASSETPos = temp
end function

function StrengthASI360(index) 
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "People who prefer the Intrinsic style tend to be very self-motivated. They do not wait for others to help them. They look within themselves both for motivation and for standards of excellence. Even when others assure them that the job they have done is good enough, they are often dissatisfied, particularly if they do not feel they have given it their best shot. They enjoy the sense of autonomy that comes from not having to rely on others. Being in control of themselves and how they do the task gives them a sense of intellectual and creative freedom. They look within themselves for the resources to perform any given task. Tasks that represent a real challenge interest them regardless of whether or not they will receive any external reward. Doing a task well is reward enough for individuals who prefer this style. They know what needs to be done, and they usually can articulate that vision for others."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "People who prefer the Competitive style get tremendous satisfaction from performing a task better than anybody else. Being ""number one"" is what counts for them. Competition motivates them to do their best. It turns them on. Oftentimes, if a situation does not involve a competitive element, they lose interest. To avoid this, they frequently try to turn non-competitive situations into contests. If they do not come in first, they are disappointed, but not discouraged. They go back again and again, until they finally succeed."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "People who prefer the Power style like to be in charge of everything: the agenda, the task, events, people, and resources. Leadership positions attract them and give zest and meaning to their activities. They have much less interest in situations that require them to be a follower, since they usually feel that they can do better than the current leader. They are very good at coordinating and organizing people and events. They know how to commandeer resources and use them to take control and get things done. Most of the time, they understand and act upon the need for delegating tasks to others. When they delegate, however, they tend to keep control of the end result. Since they do not relinquish responsibility for the task, they tend to monitor the delegated activity rather closely."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "People who prefer the Personal style tend to rely on themselves, using their personality, intelligence, wit, humor, charm, personal appearance, family background, and previous achievements as instruments for further success. They enjoy public speaking and usually can convince others to help in their task. They have a flair for dramatic gestures and symbolism, selecting just the right symbol to convey the core meaning and importance of the task. Their knack for taking counter-intuitive, or unexpected, action takes both their supporters and opponents by surprise and captivates their imaginations. They have a highly-developed sense of timing. They know how to use ritual and costume to communicate their message. They are very persuasive and use well-honed negotiating skills to resolve conflicts."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "The basic approach to accomplishing things for people who prefer the Social style involves selecting other people whose special skills, experience, and/or contacts are relevant to the task at hand. They like to do things through other people and always recognize the connections between people and tasks. They keep good mental notes about the specific talents, knowledge, and contacts of all their associates and easily link them to appropriate tasks. They have strong political and networking skills, which they call upon comfortably. They keep in touch with a large network of people, who feel remembered, liked, and ready to help them. They gladly put associates who need assistance in touch with the most appropriate helper. They are more likely to pick up the telephone and call someone for information than to go to the library or database to dig it out for themselves. Their network is their database."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "People who prefer the Entrusting style know how to make other people feel that they are counting on them. Their confidence in others makes them feel they can do the task, even if they have no specifically relevant experience, skills, or contacts. They entrust their goals and tasks to others and believe those to whom they entrust the task can accomplish it as well as, or even better than, they can on their own. When they entrust a task to an associate, they generally expect that person to come through with minimal supervision. Their entrusting style usually has the effect of empowering those on whom they rely, although, at the outset, those entrusted with the task may quietly wish for more explicit directions and advice. Nonetheless, people who prefer this style are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help with their tasks. They use ""leadership through expectation."" They are less concerned than the social achiever/leader about selecting the most appropriate person for a specific task, because they simply believe that people will entrusted with a task reach within themselves to live up to the entruster's flattering expectations."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "People who prefer the Collaborative style enjoy accomplishing a task by doing it with others, from a single collaborator to a team. Faced with a task, their first response is to call on one or several others to participate in the project. They feel an added surge of enthusiasm and creativity when they do things with others. Working in isolation rarely turns them on, and they usually try to avoid it. They like the camaraderie of working with others and feel devoted to the group and its goals. They are willing to do their portion of the work, but they also expect to receive their fair share of the prize. If the team does not succeed, they also accept their proper measure of responsibility."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "People who prefer to use the Contributory style enjoy working behind the scenes to help others accomplish their tasks. They take satisfaction from doing their part well so that the other person or group is successful. They know that their contribution has made a difference to the other party's success, and this gives them a satisfying sense of accomplishment. They see themselves as a partner in the other person's task, but they also understand that the major accomplishment belongs to the other person. They are pleased to participate in important undertakings and often volunteer to help others whose goals they respect."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "People who prefer the Vicarious style get a real sense of accomplishment from the success of others with whom they identify. They know how to be a good mentor, offering encouragement and guidance to others. They are happy to support other individuals and groups with reassurance, direction, and praise, but they do not get into the act themselves. They feel very comfortable as a spectator or supporter of someone who is the main achiever, rather than as a direct participant in the task. Their sense of pride in the success of others is sufficient reward; they do not need to take credit for their accomplishments."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	StrengthASI360 = temp
end function

function StrengthAspASI360(index) 
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "People who prefer the Intrinsic style tend to be very self-motivated. They do not wait for others to help them. They look within themselves both for motivation and for standards of excellence. Even when others assure them that the job they have done is good enough, they are often dissatisfied, particularly if they do not feel they have given it their best shot. They enjoy the sense of autonomy that comes from not having to rely on others. Being in control of themselves and how they do the task gives them a sense of intellectual and creative freedom. They look within themselves for the resources to perform any given task. Tasks that represent a real challenge interest them regardless of whether or not they will receive any external reward. Doing a task well is reward enough for individuals who prefer this style. They know what needs to be done, and they usually can articulate that vision for others."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "People who prefer the Competitive style get tremendous satisfaction from performing a task better than anybody else. Being ""number one"" is what counts for them. Competition motivates them to do their best. It turns them on. Oftentimes, if a situation does not involve a competitive element, they lose interest. To avoid this, they frequently try to turn non-competitive situations into contests. If they do not come in first, they are disappointed, but not discouraged. They go back again and again, until they finally succeed."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "People who prefer the Power style like to be in charge of everything: the agenda, the task, events, people, and resources. Leadership positions attract them and give zest and meaning to their activities. They have much less interest in situations that require them to be a follower, since they usually feel that they can do better than the current leader. They are very good at coordinating and organizing people and events. They know how to commandeer resources and use them to take control and get things done. Most of the time, they understand and act upon the need for delegating tasks to others. When they delegate, however, they tend to keep control of the end result. Since they do not relinquish responsibility for the task, they tend to monitor the delegated activity rather closely."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "People who prefer the Personal style tend to rely on themselves, using their personality, intelligence, wit, humor, charm, personal appearance, family background, and previous achievements as instruments for further success. They enjoy public speaking and usually can convince others to help in their task. They have a flair for dramatic gestures and symbolism, selecting just the right symbol to convey the core meaning and importance of the task. Their knack for taking counter-intuitive, or unexpected, action takes both their supporters and opponents by surprise and captivates their imaginations. They have a highly-developed sense of timing. They know how to use ritual and costume to communicate their message. They are very persuasive and use well-honed negotiating skills to resolve conflicts."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "The basic approach to accomplishing things for people who prefer the Social style involves selecting other people whose special skills, experience, and/or contacts are relevant to the task at hand. They like to do things through other people and always recognize the connections between people and tasks. They keep good mental notes about the specific talents, knowledge, and contacts of all their associates and easily link them to appropriate tasks. They have strong political and networking skills, which they call upon comfortably. They keep in touch with a large network of people, who feel remembered, liked, and ready to help them. They gladly put associates who need assistance in touch with the most appropriate helper. They are more likely to pick up the telephone and call someone for information than to go to the library or database to dig it out for themselves. Their network is their database."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "People who prefer the Entrusting style know how to make other people feel that they are counting on them. Their confidence in others makes them feel they can do the task, even if they have no specifically relevant experience, skills, or contacts. They entrust their goals and tasks to others and believe those to whom they entrust the task can accomplish it as well as, or even better than, they can on their own. When they entrust a task to an associate, they generally expect that person to come through with minimal supervision. Their entrusting style usually has the effect of empowering those on whom they rely, although, at the outset, those entrusted with the task may quietly wish for more explicit directions and advice. Nonetheless, people who prefer this style are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help with their tasks. They use “leadership through expectation.” They are less concerned than the social achiever/leader about selecting the most appropriate person for a specific task, because they simply believe that people will entrusted with a task reach within themselves to live up to the entruster's flattering expectations."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "People who prefer the Collaborative style enjoy accomplishing a task by doing it with others, from a single collaborator to a team. Faced with a task, their first response is to call on one or several others to participate in the project. They feel an added surge of enthusiasm and creativity when they do things with others. Working in isolation rarely turns them on, and they usually try to avoid it. They like the camaraderie of working with others and feel devoted to the group and its goals. They are willing to do their portion of the work, but they also expect to receive their fair share of the prize. If the team does not succeed, they also accept their proper measure of responsibility."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "People who prefer to use the Contributory style enjoy working behind the scenes to help others accomplish their tasks. They take satisfaction from doing their part well so that the other person or group is successful. They know that their contribution has made a difference to the other party's success, and this gives them a satisfying sense of accomplishment. They see themselves as a partner in the other person's task, but they also understand that the major accomplishment belongs to the other person. They are pleased to participate in important undertakings and often volunteer to help others whose goals they respect."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "People who prefer the Vicarious style get a real sense of accomplishment from the success of others with whom they identify. They know how to be a good mentor, offering encouragement and guidance to others. They are happy to support other individuals and groups with reassurance, direction, and praise, but they do not get into the act themselves. They feel very comfortable as a spectator or supporter of someone who is the main achiever, rather than as a direct participant in the task. Their sense of pride in the success of others is sufficient reward; they do not need to take credit for their accomplishments."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	StrengthAspASI360 = temp
end function

'styles you use frequently are important,  be aware that they have potential Limitations.
function LimitationsASI(index) 
	select case scores(3,index)
		case "1"'Intrinsic"
			temp = "People who prefer the Intrinsic style often push themselves to unrealistic or unnecessary standards of perfection. As a result, they may spend more time and energy on a task than it is worth. Because they like to do things their own way, people who use this style prefer not to ask for help. As a result, they often take the full brunt of the responsibility and resist delegating parts of the task that others could do equally well or better. People who use this style may cut themselves off from the ideas and other kinds of help and support that others might contribute."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation1.gif'>" end if
		case "2"'Competitive"
			temp = "People who prefer the Competitive style tend to define situations as competitions and other individuals as competitors, whether working alone or in a group. They often have difficulty directing their competitive efforts toward the external " & chr(34) & "opponent," & chr(34) & " rather than toward their own team members. They put winning ahead of most other goals, including outstanding performance. They tend to see achievement primarily in relative terms, that is, how much better one person's performance is than another's. By focusing only on these external, comparative standards, they may put less emphasis on their own internal standards. Also, by pitting themselves against others, they may lose out on the support and assistance that are common in more collaborative or team-oriented efforts. Because it is difficult for competitive people to see others win, they may have difficulty being good mentors to others."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation2.gif'>" end if
		case "3"'Power"
			temp = "People who prefer the Power style enjoy taking charge and organizing. Others may perceive them as dominating and using personal control or power over others to achieve their own ends. When they delegate tasks to others, they tend to monitor very closely how the task is being done. This tends to make those to whom the task is delegated look more to the power achiever/leader than to themselves for direction and inspiration. As a result, the people to whom tasks are delegated rarely feel empowered. Sometimes, people who prefer this style do not recognize when a contributory or collaborative style would be more appropriate."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation3.gif'>" end if
		case "4"'Personal"
			temp = "People who prefer the Personal style use aspects of the self, such as their accomplishments and personal attributes. They tend to evaluate their achievements in terms of recognition, relationships or other accomplishments such achievements bring. They often rely too heavily on personal charisma, wit or intellect to persuade or influence others to become involved in their tasks. Their use of dramatic action or symbolic gestures to attract the attention and commitment of others may not always be appropriate or effective. Their charisma may be mistaken for " & chr(34) & "con artistry." & chr(34) & " Others may misinterpret their actions and consider them to be egotistical or overly self-assured."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation4.gif'>" end if
		case "5"'Social"
			temp = "People who prefer the Social style are adept at developing informal networks and receiving help from its members. A potential limitation is that they may look more to others than to themselves when they could do the task themselves social achievers/leaders may perceive others as more expert than themselves, even when that is not the case. Others may perceive the social achiever/leader as overly political or more concerned with process than substance. People who prefer this style may be perceived as " & chr(34) & "movers and shakers" & chr(34) & " who take undue delight in wielding influence."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation5.gif'>" end if
		case "6"'Entrusting"
			temp = "People who prefer the Entrusting style may rely too much upon others to assume responsibility for tasks. They may depend too much on others when it would be better, faster, safer and more appropriate to do it themselves or to delegate it with more detailed guidelines. Others may misinterpret their behavior as not sufficiently assertive or directive, or even as dependent. Since people who prefer this style do not select helpers on the basis of task-specific experience, they may have unwarranted confidence in other peoples abilities. They may need to consider when it would be better to depend upon someone with more task-relevant skills. They may overestimate others interest and commitment, as well. Entrusting achievers/leaders may seek excessive encouragement and affirmation from others before moving forward as they may underestimate their own judgment or abilities to accomplish a task. This may take too much time and slow the progress of a task."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation6.gif'>" end if
		case "7"'Collaborative"
			temp = "People who prefer the Collaborative style may be reluctant either to work alone or to take the initiative when solitary work is necessary. Their desire for camaraderie may make it difficult for them to work competitively when required. Because they like the egalitarian spirit of a team, they may be reluctant to take charge of the task and delegate responsibilities to others. On the other hand, they may want to participate as much as others when it may be more appropriate to be simply a secondary contributor to someone else's tasks. People who prefer this style can get caught up in the intricacies of group process and group dynamics, spending more time and effort on analysis of the group's interaction than on the task itself."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation7.gif'>" end if
		case "8"'Contributory"
			temp = "People who prefer to use the Contributory style may tend to take a back seat when they really need to take the initiative, do it as an equal or do it alone. They may be too diffident to put forth a new idea or project as their own. They may wait for others to take the first step. They may undervalue their own talents and skills, as well as their own tasks or goals, compared to those of others. They may take on too much of another's task and not delegate or entrust enough of the task to others. Sometimes, their behavior is motivated by an unwillingness to take primary responsibility for failure. In such cases, they prefer to attach themselves to another who assumes the major accountability for failure, as well as for success. As a result, people who prefer this style may be willing to forego the excitement of success in order to avoid the despair of failure. Because they are so oriented toward helping others, they may not ask enough of others who may be able to help them accomplish their goals."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation8.gif'>" end if
		case "9"'Vicarious"
			temp = "People who prefer the Vicarious style may remain behind the scenes or on the sidelines, not actively involved in tasks. They may put others goals ahead of their own. They may be overly self-sacrificing and feel uncomfortable about putting their own goals or tasks ahead of others. They may be unwilling to devote the psychic and physical energy or other resources that are necessary to get directly involved in their own, a groups or another's task. Others may perceive them as lacking the self-confidence or initiative to do it alone. In extreme cases, when they seem overly supportive, others may see them as groupies."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation9.gif'>" end if
	end select
	LimitationsASI = temp
end function

function LimitationsASPASI(index) 
	select case scores(3,index)
		case "1"'Intrinsic"
			temp = "People who prefer the Intrinsic style often push themselves to unrealistic or unnecessary standards of perfection. As a result, they may spend more time and energy on a task than it is worth. Because they like to do things their own way, people who use this style prefer not to ask for help. As a result, they often take the full brunt of the responsibility and resist delegating parts of the task that others could do equally well or better. People who use this style may cut themselves off from the ideas and other kinds of help and support that others might contribute."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation1.gif'>" end if
		case "2"'Competitive"
			temp = "People who prefer the Competitive style tend to define situations as competitions and other individuals as competitors, whether working alone or in a group. They often have difficulty directing their competitive efforts toward the external ""opponent,"" rather than toward their own team members. They put winning ahead of most other goals, including outstanding performance. They tend to see achievement primarily in relative terms, that is, how much better one person's performance is than another's. By focusing only on these external, comparative standards, they may put less emphasis on their own internal standards. Also, by pitting themselves against others, they may lose out on the support and assistance that are common in more collaborative or team-oriented efforts. Because it is difficult for competitive people to see others win, they may have difficulty being good mentors to others."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation2.gif'>" end if
		case "3"'Power"
			temp = "People who prefer the Power style enjoy taking charge and organizing. Others may perceive them as dominating and using personal control or power over others to achieve their own ends. When they delegate tasks to others, they tend to monitor very closely how the task is being done. This tends to make those to whom the task is delegated look more to the power achiever/leader than to themselves for direction and inspiration. As a result, the people to whom tasks are delegated rarely feel empowered. Sometimes, people who prefer this style do not recognize when a contributory or collaborative style would be more appropriate."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation3.gif'>" end if
		case "4"'Personal"
			temp = "People who prefer the Personal style use aspects of the self, such as their accomplishments and personal attributes. They tend to evaluate their achievements in terms of recognition, relationships or other accomplishments such achievements bring. They often rely too heavily on personal charisma, wit or intellect to persuade or influence others to become involved in their tasks. Their use of dramatic action or symbolic gestures to attract the attention and commitment of others may not always be appropriate or effective. Their charisma may be mistaken for ""con artistry."" Others may misinterpret their actions and consider them to be egotistical or overly self-assured."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation4.gif'>" end if
		case "5"'Social"
			temp = "People who prefer the Social style are adept at developing informal networks and receiving help from its members. A potential limitation is that they may look more to others than to themselves when they could do the task themselves social achievers/leaders may perceive others as more expert than themselves, even when that is not the case. Others may perceive the social achiever/leader as overly political or more concerned with process than substance. People who prefer this style may be perceived as ""movers and shakers"" who take undue delight in wielding influence."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation5.gif'>" end if
		case "6"'Entrusting"
			temp = "People who prefer the Entrusting style may rely too much upon others to assume responsibility for tasks. They may depend too much on others when it would be better, faster, safer and more appropriate to do it themselves or to delegate it with more detailed guidelines. Others may misinterpret their behavior as not sufficiently assertive or directive, or even as dependent. Since people who prefer this style do not select helpers on the basis of task-specific experience, they may have unwarranted confidence in other peoples abilities. They may need to consider when it would be better to depend upon someone with more task-relevant skills. They may overestimate others interest and commitment, as well. Entrusting achievers/leaders may seek excessive encouragement and affirmation from others before moving forward as they may underestimate their own judgment or abilities to accomplish a task. This may take too much time and slow the progress of a task."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation6.gif'>" end if
		case "7"'Collaborative"
			temp = "People who prefer the Collaborative style may be reluctant either to work alone or to take the initiative when solitary work is necessary. Their desire for camaraderie may make it difficult for them to work competitively when required. Because they like the egalitarian spirit of a team, they may be reluctant to take charge of the task and delegate responsibilities to others. On the other hand, they may want to participate as much as others when it may be more appropriate to be simply a secondary contributor to someone else's tasks. People who prefer this style can get caught up in the intricacies of group process and group dynamics, spending more time and effort on analysis of the group's interaction than on the task itself."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation7.gif'>" end if
		case "8"'Contributory"
			temp = "People who prefer to use the Contributory style may tend to take a back seat when they really need to take the initiative, do it as an equal or do it alone. They may be too diffident to put forth a new idea or project as their own. They may wait for others to take the first step. They may undervalue their own talents and skills, as well as their own tasks or goals, compared to those of others. They may take on too much of another's' task and not delegate or entrust enough of the task to others. Sometimes, their behavior is motivated by an unwillingness to take primary responsibility for failure. In such cases, they prefer to attach themselves to another who assumes the major accountability for failure, as well as for success. As a result, people who prefer this style may be willing to forego the excitement of success in order to avoid the despair of failure. Because they are so oriented toward helping others, they may not ask enough of others who may be able to help them accomplish their goals."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation8.gif'>" end if
		case "9"'Vicarious"
			temp = "People who prefer the Vicarious style may remain behind the scenes or on the sidelines, not actively involved in tasks. They may put others goals ahead of their own. They may be overly self-sacrificing and feel uncomfortable about putting their own goals or tasks ahead of others. They may be unwilling to devote the psychic and physical energy or other resources that are necessary to get directly involved in their own, a groups or another's task. Others may perceive them as lacking the self-confidence or initiative to do it alone. In extreme cases, when they seem overly supportive, others may see them as groupies."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation9.gif'>" end if
	end select
	LimitationsASPASI = temp
end function

function LimitationsOASI(index) 
	select case scores(3,index)
		case "1"'Intrinsic"
			temp = "Groups or organizations that prefer the Intrinsic style tend to reward individuals who often push themselves to unrealistic or unnecessary standards of perfection. As a result, these individuals may spend more time and energy on a task than it is worth. Such groups/organizations value members who often take the full brunt of the responsibility themselves in order to meet their own high standards of excellence. This group/organization also rewards individuals who are sometimes unnecessarily reluctant to delegate parts of the task that others could do equally well or better. Because these individuals like their own ways of doing things, they may cut themselves off from ideas and various kinds of help and support that others could contribute. Groups/organizations that value the Intrinsic style in individuals need to be cognizant of potential member ""burnout."""
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation1.gif'>" end if
		case "2"'Competitive"
			temp = "Groups or organizations that prefer the Competitive style tend to reward individuals who define all or most situations as competitions and other individuals as competitors. Such groups/organizations may put winning ahead of all other goals. They value individuals who are mostly concerned with their achievement only as it compares to the performance of others. By focusing primarily on external standards of excellence, groups/organizations that reward individuals who prefer the Competitive style are in danger of overlooking the importance of their own internal standards of excellence. Also, by constantly pitting their members against one another, their members may lose out on important support and assistance that might be gained in a more collaborative and less competitive effort."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation2.gif'>" end if
		case "3"'Power"
			temp = "Groups or organizations that prefer the Power style tend to reward individuals who enjoy taking charge and controlling or organizing other individuals, resources, or tasks. They value members who enjoy dominating and exercising personal control or power over others as a means to achieving certain ends. Groups/organizations who prefer the Power style often reward individuals who tend to micro-manage delegated tasks because they find it difficult to give up control. This difficulty in ""letting go"" may stifle the creativity and sense of ownership of those to whom they assign tasks. Because the group/organization values individuals who always like to be in charge, it often creates a high stress environment. Groups/organizations that reward Power style leadership behavior tend to value individuals who move from one ""take charge"" situation to the next, without taking sufficient ""down"" time to recharge their batteries."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation3.gif'>" end if
		case "4"'Personal"
			temp = "Groups or organizations that prefer the Personal style tend to reward individuals who use personal strength, such as their attributes and accomplishments, including charisma, intellect, wit, family, and educational background to attract, persuade, or influence others to participate in their tasks. They tend to value individuals who evaluate their own and other individuals' achievements primarily in terms of past accomplishments and the public recognition such achievements bring. The use of dramatic or symbolic gestures to attract the attention of potential supporters or constituents may not always be appropriate or effective. Others may misinterpret these actions as too self-assured or overly dramatic. Groups/organizations that value the Personal style run the risk of its members' charismatic behavior being mistaken for ""con-artistry,"" if carried too far."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation4.gif'>" end if
		case "5"'Social"
			temp = "Groups or organizations that prefer the Social style tend to reward individuals who are adept at developing informal networks and receiving help from network members. A potential limitation for groups/organizations that value the Social style is that its members may look more to others than to themselves, when they could do the task perfectly well on their own. They may value individuals who perceive others as more expert than themselves, even when that is not the case. Groups/organizations who prefer individuals with Social style leadership behaviors run the risk of these individuals being perceived as overly political or more concerned with process than with substance. Members may perceive the group/organization as only rewarding ""movers and shakers"" who take excessive delight in wielding influence."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation5.gif'>" end if
		case "6"'Entrusting"
			temp = "Groups or organizations that prefer the Entrusting style tend to reward individuals who rely upon others to assume part or all of the responsibility for the group's task or goal. This can result in its members overestimating other people's abilities, commitment, and interest without real evidence for that conclusion.  Such groups/organizations tend to value individuals who may depend too much on others when it would be better, faster, safer, and more appropriate to do it themselves or to delegate it with more explicit guidelines. This type of behavior may be misinterpreted as insufficiently assertive or direct. As a result, groups/organizations that prefer individuals with the Entrusting style actually may reward those members who underestimate their own judgment or ability to accomplish a task and thus seek other people's confirmation of their ideas to an excessive degree before moving forward to accomplish a task. This strategy may take too much time and interfere with progress in reaching the group's/organization's goals. Additionally, the result may not live up to the Entrusting leader's expectations or standards. So, the Entrusting leader must be prepared for surprise results some of which may exceed, but others which may not meet the leader's expected standards."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation6.gif'>" end if
		case "7"'Collaborative"
			temp = "Groups or organizations that prefer the Collaborative style tend to reward individuals who may be reluctant to work alone or to take the initiative when more solitary work is necessary. Such groups/organizations may inadvertently reward individuals who are unwilling to work competitively when required. Groups/organizations that prefer the Collaborative style may value members who have difficulty taking charge of the task and delegating to others. As a result, the group's/organization's members may tend to be self-effacing, when they should be putting themselves forward. These groups/organizations tend to reward individuals who wish to be involved in the group process as an equal, when it may be more appropriate simply to be a contributor to others' tasks. Its members may rely too heavily on the excitement of the synergistic effect for their own creative energy. Groups/organizations that prefer the Collaborative style tend to reward individuals who may expend too much time and energy on examining the social dynamics of the group rather than on the task itself."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation7.gif'>" end if
		case "8"'Contributory"
			temp = "Groups or organizations that favor the Contributory style tend to reward individuals who prefer to take a back seat when they really need to take the initiative, do it as equals, or do it by themselves. Its members may tend to be too self-effacing or reluctant to put forth new ideas or projects on their own. They may wait for others to take the first step. Such groups/organizations may inadvertently reward individuals who may undervalue their own talents, compared to those of others. They tend to value members who may take on too much of another's task and not delegate or entrust parts of the task to others. These groups/organizations may create an environment where members may not be willing to take responsibility for failure and, thus, may prefer to attach themselves to others who take major responsibility for failure, as well as success. As such, groups/organizations that value the Contributory style excessively may reward individuals who are willing to forego the excitement of first-hand success in order to avoid the despair of failure. In addition, because members of groups/organizations who value this style are so oriented towards helping others, they may be less inclined to do it themselves or call upon others who may be able to help them."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation8.gif'>" end if
		case "9"'Vicarious"
			temp = "Groups or organizations that favor the Vicarious style tend to reward individuals who prefer to remain behind the scenes or on the sidelines, not actively involved in tasks. As a result, their passive contributions to others' success may fail to be recognized. It could be that individuals in such groups/organizations tend to put others' goals ahead of their own. Oftentimes, these groups/organizations reward individuals who tend to be overly self-sacrificing and somewhat uncomfortable about putting their own goals or tasks ahead of others'. Its members may be unwilling to devote the psychic and/or physical energy or other resources that are necessary to get directly involved in their own, the group's, or another's task. Members of groups/organizations that prefer individuals who are adept at the Vicarious style may be perceived by others as not having the self-confidence or initiative to do the task themselves."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation9.gif'>" end if
	end select
	LimitationsOASI = temp
end function

function LimitationsASPOASI(index) 
	select case scores(3,index)
		case "1"'Intrinsic"
			temp = "Groups or organizations that prefer the Intrinsic style tend to reward individuals who often push themselves to unrealistic or unnecessary standards of perfection. As a result, these individuals may spend more time and energy on a task than it is worth. Such groups/organizations value members who often take the full brunt of the responsibility themselves in order to meet their own high standards of excellence. This group/organization also rewards individuals who are sometimes unnecessarily reluctant to delegate parts of the task that others could do equally well or better. Because these individuals like their own ways of doing things, they may cut themselves off from ideas and various kinds of help and support that others could contribute. Groups/organizations that value the Intrinsic style in individuals need to be cognizant of potential member “burnout.”"
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation1.gif'>" end if
		case "2"'Competitive"
			temp = "Groups or organizations that prefer the Competitive style tend to reward individuals who define all or most situations as competitions and other individuals as competitors. Such groups/organizations may put winning ahead of all other goals. They value individuals who are mostly concerned with their achievement only as it compares to the performance of others. By focusing primarily on external standards of excellence, groups/organizations that reward individuals who prefer the Competitive style are in danger of overlooking the importance of their own internal standards of excellence. Also, by constantly pitting their members against one another, their members may lose out on important support and assistance that might be gained in a more collaborative and less competitive effort."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation2.gif'>" end if
		case "3"'Power"
			temp = "Groups or organizations that prefer the Power style tend to reward individuals who enjoy taking charge and controlling or organizing other individuals, resources, or tasks. They value members who enjoy dominating and exercising personal control or power over others as a means to achieving certain ends. Groups/organizations who prefer the Power style often reward individuals who tend to micro-manage delegated tasks because they find it difficult to give up control. This difficulty in ""letting go"" may stifle the creativity and sense of ownership of those to whom they assign tasks. Because the group/organization values individuals who always like to be in charge, it often creates a high stress environment. Groups/organizations that reward Power style leadership behavior tend to value individuals who move from one ""take charge"" situation to the next, without taking sufficient ""down"" time to recharge their batteries"
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation3.gif'>" end if
		case "4"'Personal"
			temp = "Groups or organizations that prefer the Personal style tend to reward individuals who use personal strength, such as their attributes and accomplishments, including charisma, intellect, wit, family, and educational background to attract, persuade, or influence others to participate in their tasks. They tend to value individuals who evaluate their own and other individuals' achievements primarily in terms of past accomplishments and the public recognition such achievements bring. The use of dramatic or symbolic gestures to attract the attention of potential supporters or constituents may not always be appropriate or effective. Others may misinterpret these actions as too self-assured or overly dramatic. Groups/organizations that value the Personal style run the risk of its members' charismatic behavior being mistaken for ""con-artistry,"" if carried too far."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation4.gif'>" end if
		case "5"'Social"
			temp = "Groups or organizations that prefer the Social style tend to reward individuals who are adept at developing informal networks and receiving help from network members. A potential limitation for groups/organizations that value the Social style is that its members may look more to others than to themselves, when they could do the task perfectly well on their own. They may value individuals who perceive others as more expert than themselves, even when that is not the case. Groups/organizations who prefer individuals with Social style leadership behaviors run the risk of these individuals being perceived as overly political or more concerned with process than with substance. Members may perceive the group/organization as only rewarding ""movers and shakers"" who take excessive delight in wielding influence."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation5.gif'>" end if
		case "6"'Entrusting"
			temp = "Groups or organizations that prefer the Entrusting style tend to reward individuals who rely upon others to assume part or all of the responsibility for the group's task or goal. This can result in its members overestimating other people's abilities, commitment, and interest without real evidence for that conclusion.  Such groups/organizations tend to value individuals who may depend too much on others when it would be better, faster, safer, and more appropriate to do it themselves or to delegate it with more explicit guidelines. This type of behavior may be misinterpreted as insufficiently assertive or direct. As a result, groups/organizations that prefer individuals with the Entrusting style actually may reward those members who underestimate their own judgment or ability to accomplish a task and thus seek other people's confirmation of their ideas to an excessive degree before moving forward to accomplish a task. This strategy may take too much time and interfere with progress in reaching the group's/organization's goals. Additionally, the result may not live up to the Entrusting leader's expectations or standards. So, the Entrusting leader must be prepared for surprise results some of which may exceed, but others which may not meet the leader's expected standards."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation6.gif'>" end if
		case "7"'Collaborative"
			temp = "Groups or organizations that favor the Contributory style tend to reward individuals who prefer to take a back seat when they really need to take the initiative, do it as equals, or do it by themselves. Its members may tend to be too self-effacing or reluctant to put forth new ideas or projects on their own. They may wait for others to take the first step. Such groups/organizations may inadvertently reward individuals who may undervalue their own talents, compared to those of others. They tend to value members who may take on too much of another's task and not delegate or entrust parts of the task to others. These groups/organizations may create an environment where members may not be willing to take responsibility for failure and, thus, may prefer to attach themselves to others who take major responsibility for failure, as well as success. As such, groups/organizations that value the Contributory style excessively may reward individuals who are willing to forego the excitement of first-hand success in order to avoid the despair of failure. In addition, because members of groups/organizations who value this style are so oriented towards helping others, they may be less inclined to do it themselves or call upon others who may be able to help them."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation7.gif'>" end if
		case "8"'Contributory"
			temp = "Groups or organizations that favor the Contributory style tend to reward individuals who prefer to take a back seat when they really need to take the initiative, do it as equals, or do it by themselves. Its members may tend to be too self-effacing or reluctant to put forth new ideas or projects on their own. They may wait for others to take the first step. Such groups/organizations may inadvertently reward individuals who may undervalue their own talents, compared to those of others. They tend to value members who may take on too much of another's task and not delegate or entrust parts of the task to others. These groups/organizations may create an environment where members may not be willing to take responsibility for failure and, thus, may prefer to attach themselves to others who take major responsibility for failure, as well as success. As such, groups/organizations that value the Contributory style excessively may reward individuals who are willing to forego the excitement of first-hand success in order to avoid the despair of failure. In addition, because members of groups/organizations who value this style are so oriented towards helping others, they may be less inclined to do it themselves or call upon others who may be able to help them."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation8.gif'>" end if
		case "9"'Vicarious"
			temp = "Groups or organizations that favor the Vicarious style tend to reward individuals who prefer to remain behind the scenes or on the sidelines, not actively involved in tasks. As a result, their passive contributions to others' success may fail to be recognized. It could be that individuals in such groups/organizations tend to put others' goals ahead of their own. Oftentimes, these groups/organizations reward individuals who tend to be overly self-sacrificing and somewhat uncomfortable about putting their own goals or tasks ahead of others'. Its members may be unwilling to devote the psychic and/or physical energy or other resources that are necessary to get directly involved in their own, the group's, or another's task. Members of groups/organizations that prefer individuals who are adept at the Vicarious style may be perceived by others as not having the self-confidence or initiative to do the task themselves."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_limitation9.gif'>" end if
	end select
	LimitationsASPOASI = temp
end function

function LimitationsASSET(index) 
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "This task requires individuals who prefer the INTRINSIC Achieving Style, that is, people who are very self-motivated and have exceedingly high standards of performance for themselves. To be carried out effectively, this task needs people who want to excel in whatever they do.<br />&nbsp;<br />This task also requires individuals who judge their performance against an internal standard of excellence, that is, against their own previous performance and their own sense of perfection. This task calls for people who are self-reliant, who want to reach outstanding levels of performance, and who do not wait for others to help them. It requires individuals who like significant challenges, regardless of whether or not any external reward is involved. In other words, this task is best performed by individuals who select and perform tasks for the INTRINSIC satisfaction of engaging in a challenging task and doing it well.<br />&nbsp;<br />This task also requires individuals who enjoy the sense of autonomy that comes from not having to rely on others. The culture surrounding the task encourages individuals who derive a sense of intellectual and creative freedom from being in control of themselves, their tasks, and the means to perform those tasks. It needs people who look to themselves for the resources to perform any given assignment. Individuals who feel they know what needs to be done and can articulate this vision for others do well in this task."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "This task needs individuals who use the COMPETITIVE Achieving Style, that is, people who derive satisfaction from performing a task better than anyone else. The culture surrounding the emphasizes competition. The task requires competitive individuals who compare their performance against an external standard of comparison, that is, the performance of relevant others.<br />&nbsp;<br />This task is best performed by people who get a real thrill from winning and being the ""best."" This task is suited to individuals who are less driven by internal standards of exquisite perfection than by comparisons with the performance of relevant others and their ambition to be ""Number One."""
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "This task requires individuals who prefer the POWER Achieving Style, that is, people who like being in charge of other people, situations, resources, tasks, and decisions. It prefers people who like to be in leadership positions and are less interested in being followers.<br />&nbsp;<br />POWER achievers take satisfaction from being in control and bringing order out of chaos. This task needs people who can keep the task on target in a systematic, orderly way. In fact, this task calls for people who take responsibility for things, even though they may assign or delegate parts of the task to others. Nonetheless, they specify what the end result should be.<br />&nbsp;<br />POWER achievers who like to coordinate and organize people and events would do well in this task. The culture surrounding the task encourages people who can commandeer resources and delegate parts of the task to others, but keep a close eye on how things they have delegated are being handled."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "This task needs and requires individuals who prefer the PERSONAL Achieving Style. PERSONAL achievers use everything about themselves -- their personality, intelligence, wit, humor, educational and family background, personal appearance and previous achievements -- as instruments for further success. These individuals rely on their PERSONAL attributes and achievements to attract others to help them accomplish their tasks. They are very persuasive.<br />&nbsp;<br />This task calls for PERSONAL achievers, who tend to be compelling public speakers, who can convince others to help them accomplish their tasks. It requires people who know how to use dramatic action, including counterintuitive -- or unexpected -- gestures and symbolism, to convey the core meaning and significance of their vision. Such counterintuitive action is usually effective because it takes supporters and opponents, alike, by surprise. It captivates the intended audience's imagination and inspires them to support the PERSONAL individual's vision.<br />&nbsp;<br />This task is suited to people who have a highly-developed sense of timing. Individuals who know how to use ritual, costume, even drama and pageantry, to communicate their message to potential supporters would do this task well. People with strong PERSONAL skills make excellent negotiators and mediators, and this task requires individuals who display these skills."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "This task requires individuals who prefer the SOCIAL Achieving Style, that is, people who demonstrate strong ""networking,"" as well as other social and political skills. It needs people who keep in touch with a wide network of colleagues and friends and who are comfortable putting their ""contacts"" in touch with one another. This task calls for people who are skilled in identifying specific individuals whose special knowledge, skills, background, experience, or contacts are very relevant to their goals.<br />&nbsp;<br />This task requires individuals who know how to do things through other people/groups and who recognize the connections between appropriate people and specific tasks. It calls for individuals who keep good mental notes about the special talents, knowledge, and contacts of their associates and begin to link the most appropriate persons to specific tasks. People who readily use their strong political and networking skills would do this task well.<br />&nbsp;<br />SOCIAL achievers would be good at this task because they keep in touch with large networks of people, who feel remembered, liked, and ready to help. They put associates who need assistance in touch with just the right helper. The task requires people who eagerly call, email, or even ""tweet"" associates for help, instead of using a database or library to find the information for themselves. The task calls for people who understand their network is their database."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "This task requires individuals who are comfortable using the ENTRUSTING Achieving Style and know how to make others feel that they are counted on for important assignments. People who are skilled at ENTRUSTING behavior entrust important goals and tasks to others. They do so with the belief that those whom they have selected can accomplish the task as well as, or even better than, they can. They feel confident about their choices even though the selected individual may have no particularly relevant knowledge, skill, or experience in that area.<br />&nbsp;<br />The task calls for people who put their confidence in others, making them feel they can do an important task even though they have never previously done anything similar. ENTRUSTING achievers empower and inspire others to try new things. Moreover, when ENTRUSTING individuals hand over a task to an associate, they generally expect that person to come through with minimal supervision. In this way, the ENTRUSTING person empowers those upon whom they rely.<br />&nbsp;<br />Some individuals entrusted with such unfamiliar and important tasks may initially wish for more explicit directions and advice. Nonetheless, ENTRUSTING people are very good at bringing out the best, particularly the creativity in others. In most cases, they simply expect everyone around them to help them with their tasks. They count on the fact that the group is composed of talented people.<br />&nbsp;<br />ENTRUSTING achievers engage in ""leadership by expectations."" People who prefer the ENTRUSTING style are less concerned than individuals who rely upon the SOCIAL style about selecting a helper with just the right experience, knowledge, or contacts for a particular task. Their confidence stems from their belief that people will reach within themselves to live up to the entrusting person's flattering expectations, and they are rarely disappointed. Consequently, those counted on by the ENTRUSTING individual usually deliver more than even they thought they could."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "This task emphasizes teamwork and encourages people who prefer COLLABORATIVE behavior. Consequently, it calls for individuals who favor the COLLABORATIVE Achieving Style and enjoy working with others in a team format.<br />&nbsp;<br />People who prefer COLLABORATIVE behavior experience an added surge of enthusiasm, creativity, and dedication from doing things with others. They like the camaraderie of working with others and feel devoted to their team and its goals, as well as to the task. Thus, this task would suit them well.<br />&nbsp;<br />This task calls for all members of the team to do their portion of the work, but also allows all members to receive their fair share of the prize. If the team does not succeed, COLLABORATIVE achievers engaged in the task accept their proper measure of responsibility for the failure. This task requires people who can work effectively on team projects and develop a strong sense of teamwork. This emphasis on collaboration is central to the culture surrounding the task."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "This task requires individuals who prefer the CONTRIBUTORY Achieving Style and like to work behind the scenes to help others accomplish their tasks. The task calls for behavior that allows individuals to help others with significant parts of their role (i.e., their role tasks) without requiring public recognition.<br />&nbsp;<br />At the same time, CONTRIBUTORY achievers understand that their contribution has made a difference to the success of other individuals and the task. Individuals who prefer CONTRIBUTORY strategies see themselves as partners in others' tasks, but they are always aware that the major credit belongs to the other person/group. This style is very effective for individuals who are involved in staff and support functions. Moreover, the culture surrounding the task rewards CONTRIBUTORY behavior."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "This task requires individuals who prefer the VICARIOUS Achieving Style. These individuals derive a genuine sense of accomplishment when others with whom they identify succeed. They are similar to the loyal fans of professional sports teams, rejoicing in their team's success and despairing at its losses.<br />&nbsp;<br />Individuals who are good mentors, offering encouragement and guidance to others would do well in this task. VICARIOUS achievers willingly support others with reassurance, advice, and praise, but do not necessarily expect or need to participate directly in the other individual's role tasks or success. Consequently, VICARIOUS achievers bring special talents to this task. Their sense of pride in the success of others is sufficient require. They do not need to take credit for the accomplishments of others whom they have encouraged or whose success they have facilitated.<br />&nbsp;<br />This is an appropriate task for VICARIOUS achievers, who feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to a direct achievement of their own. This task requires individuals who can offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result. This task calls for the quiet contributions of VICARIOUS achievers, who support and encourage younger and newer members of the group."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	LimitationsASSET = temp
end function

function LimitationsASSETTask(index) 
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "This task requires individuals who prefer the INTRINSIC Achieving Style, that is, people who are very self-motivated and have exceedingly high standards of performance for themselves. To be carried out effectively, this task needs people who want to excel in whatever they do.<br />&nbsp;<br />This task also requires individuals who judge their performance against an internal standard of excellence, that is, against their own previous performance and their own sense of perfection. This task calls for people who are self-reliant, who want to reach outstanding levels of performance, and who do not wait for others to help them. It requires individuals who like significant challenges, regardless of whether or not any external reward is involved. In other words, this task is best performed by individuals who select and perform tasks for the INTRINSIC satisfaction of engaging in a challenging task and doing it well.<br />&nbsp;<br />This task also requires individuals who enjoy the sense of autonomy that comes from not having to rely on others. The culture surrounding the task encourages individuals who derive a sense of intellectual and creative freedom from being in control of themselves, their tasks, and the means to perform those tasks. It needs people who look to themselves for the resources to perform any given assignment. Individuals who feel they know what needs to be done and can articulate this vision for others do well in this task."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "This task needs individuals who use the COMPETITIVE Achieving Style, that is, people who derive satisfaction from performing a task better than anyone else. The culture surrounding the task emphasizes competition. The task requires competitive individuals who compare their performance against an external standard of comparison, that is, the performance of relevant others.<br />&nbsp;<br />This task is best performed by people who get a real thrill from winning and being the ""best."" This task is suited to individuals who are less driven by internal standards of exquisite perfection than by comparisons with the performance of relevant others and their ambition to be ""Number One."""
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "This task requires individuals who prefer the POWER Achieving Style, that is, people who like being in charge of other people, situations, resources, tasks, and decisions. It prefers people who like to be in leadership positions and are less interested in being followers.<br />&nbsp;<br />POWER achievers take satisfaction from being in control and bringing order out of chaos. This task needs people who can keep the task on target in a systematic, orderly way. In fact, this task calls for people who take responsibility for things, even though they may assign or delegate parts of the task to others. Nonetheless, they specify what the end result should be.<br />&nbsp;<br />POWER achievers who like to coordinate and organize people and events would do well in this task. The culture surrounding the task encourages people who can commandeer resources and delegate parts of the task to others, but keep a close eye on how things they have delegated are being handled."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "This task needs and requires individuals who prefer the PERSONAL Achieving Style. PERSONAL achievers use everything about themselves -- their personality, intelligence, wit, humor, educational and family background, personal appearance and previous achievements -- as instruments for further success. These individuals rely on their PERSONAL attributes and achievements to attract others to help them accomplish their tasks. They are very persuasive.<br />&nbsp;<br />This task calls for PERSONAL achievers, who tend to be compelling public speakers, who can convince others to help them accomplish their tasks. It requires people who know how to use dramatic action, including counterintuitive -- or unexpected -- gestures and symbolism, to convey the core meaning and significance of their vision. Such counterintuitive action is usually effective because it takes supporters and opponents, alike, by surprise. It captivates the intended audience's imagination and inspires them to support the PERSONAL individual's vision.<br />&nbsp;<br />This task is suited to people who have a highly-developed sense of timing. Individuals who know how to use ritual, costume, even drama and pageantry, to communicate their message to potential supporters would do this task well. People with strong PERSONAL skills make excellent negotiators and mediators, and this task requires individuals who display these skills."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "This task requires individuals who prefer the SOCIAL Achieving Style, that is, people who demonstrate strong ""networking,"" as well as other social and political skills. It needs people who keep in touch with a wide network of colleagues and friends and who are comfortable putting their ""contacts"" in touch with one another. This task calls for people who are skilled in identifying specific individuals whose special knowledge, skills, background, experience, or contacts are very relevant to their goals.<br />&nbsp;<br />This task requires individuals who know how to do things through other people/groups and who recognize the connections between appropriate people and specific tasks. It calls for individuals who keep good mental notes about the special talents, knowledge, and contacts of their associates and begin to link the most appropriate persons to specific tasks. People who readily use their strong political and networking skills would do this task well.<br />&nbsp;<br />SOCIAL achievers would be good at this task because they keep in touch with large networks of people, who feel remembered, liked, and ready to help. They put associates who need assistance in touch with just the right helper. The task requires people who eagerly call, email, or even ""tweet"" associates for help, instead of using a database or library to find the information for themselves. The task calls for people who understand their network is their database."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "This task requires individuals who are comfortable using the ENTRUSTING Achieving Style and know how to make others feel that they are counted on for important assignments. People who are skilled at ENTRUSTING behavior entrust important goals and tasks to others. They do so with the belief that those whom they have selected can accomplish the task as well as, or even better than, they can. They feel confident about their choices even though the selected individual may have no particularly relevant knowledge, skill, or experience in that area.<br />&nbsp;<br />The task calls for people who put their confidence in others, making them feel they can do an important task even though they have never previously done anything similar. ENTRUSTING achievers empower and inspire others to try new things. Moreover, when ENTRUSTING individuals hand over a task to an associate, they generally expect that person to come through with minimal supervision. In this way, the ENTRUSTING person empowers those upon whom they rely.<br />&nbsp;<br />Some individuals entrusted with such unfamiliar and important tasks may initially wish for more explicit directions and advice. Nonetheless, ENTRUSTING people are very good at bringing out the best, particularly the creativity in others. In most cases, they simply expect everyone around them to help them with their tasks. They count on the fact that the group is composed of talented people.<br />&nbsp;<br />ENTRUSTING achievers engage in ""leadership by expectations."" People who prefer the ENTRUSTING style are less concerned than individuals who rely upon the SOCIAL style about selecting a helper with just the right experience, knowledge, or contacts for a particular task. Their confidence stems from their belief that people will reach within themselves to live up to the entrusting person's flattering expectations, and they are rarely disappointed. Consequently, those counted on by the ENTRUSTING individual usually deliver more than even they thought they could."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "This task emphasizes teamwork and encourages people who prefer COLLABORATIVE behavior. Consequently, it calls for individuals who favor the COLLABORATIVE Achieving Style and enjoy working with others in a team format.<br />&nbsp;<br />People who prefer COLLABORATIVE behavior experience an added surge of enthusiasm, creativity, and dedication from doing things with others. They like the camaraderie of working with others and feel devoted to their team and its goals, as well as to the task. Thus, this task would suit them well.<br />&nbsp;<br />This task calls for all members of the team to do their portion of the work, but also allows all members to receive their fair share of the prize. If the team does not succeed, COLLABORATIVE achievers engaged in the task accept their proper measure of responsibility for the failure. This task requires people who can work effectively on team projects and develop a strong sense of teamwork. This emphasis on collaboration is central to the culture surrounding the task."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "This task requires individuals who prefer the CONTRIBUTORY Achieving Style and like to work behind the scenes to help others accomplish their tasks. The task calls for behavior that allows individuals to help others with significant parts of their role (i.e., their role tasks) without requiring public recognition.<br />&nbsp;<br />At the same time, CONTRIBUTORY achievers understand that their contribution has made a difference to the success of other individuals and the task. Individuals who prefer CONTRIBUTORY strategies see themselves as partners in others' tasks, but they are always aware that the major credit belongs to the other person/group. This style is very effective for individuals who are involved in staff and support functions. Moreover, the culture surrounding the task rewards CONTRIBUTORY behavior."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "This task requires individuals who prefer the VICARIOUS Achieving Style. These individuals derive a genuine sense of accomplishment when others with whom they identify succeed. They are similar to the loyal fans of professional sports teams, rejoicing in their team's success and despairing at its losses.<br />&nbsp;<br />Individuals who are good mentors, offering encouragement and guidance to others would do well in this task. VICARIOUS achievers willingly support others with reassurance, advice, and praise, but do not necessarily expect or need to participate directly in the other individual's role tasks or success. Consequently, VICARIOUS achievers bring special talents to this task. Their sense of pride in the success of others is sufficient require. They do not need to take credit for the accomplishments of others whom they have encouraged or whose success they have facilitated.<br />&nbsp;<br />This is an appropriate task for VICARIOUS achievers, who feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to a direct achievement of their own. This task requires individuals who can offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result. This task calls for the quiet contributions of VICARIOUS achievers, who support and encourage younger and newer members of the group."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	LimitationsASSETTask = temp
end function

function LimitationsASSETPos(index) 
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "This position requires individuals who prefer the INTRINSIC Achieving Style, that is, people who are very self-motivated with exceedingly high standards of performance for themselves. To be carried out effectively, this position needs people who want to excel in whatever they do, without concern for any external reward. In other words, this position needs individuals who select and perform tasks for the INTRINSIC satisfaction of engaging in a challenging task and doing it well.<br />&nbsp;<br />This position also calls for individuals who judge their performance against an internal standard of excellence, that is, against their own previous performance and their own sense of perfection. This position is well served by people who are self-reliant, who want to reach outstanding levels of performance, and who do not wait for others to help them.<br />&nbsp;<br />In addition, this position requires individuals who enjoy the sense of autonomy that comes from not having to rely on others. The culture surrounding this position encourages individuals who derive a sense of intellectual and creative freedom from being in control of themselves, their tasks, and the means to perform those tasks. It needs people who look to themselves for the resources to perform any given assignment. Individuals who feel they know what needs to be done and can articulate this vision for others do well in this position."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "This position requires individuals who use the COMPETITIVE Achieving Style, that is, people who derive satisfaction from performing a task better than anyone else. The culture surrounding this position emphasizes competition and winning. It requires competitive individuals who compare their performance against an external standard of comparison, that is, the performance of relevant others.<br />&nbsp;<br />This position is well served by people who get a real thrill from winning and being the best at what they do. Individuals who are less driven by personal standards of exquisite perfection than by comparisons with the performance of relevant others and their ambitions for being ""Number One"" would do well in this position."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "This position requires individuals who prefer the POWER Achieving Style, that is, people who like being in charge of other people, situations, resources, tasks, and decisions. It is best served by people who like to be in leadership positions and are less interested in being followers.<br />&nbsp;<br />This position is well served by POWER achievers, who take satisfaction from bringing order out of chaos. People who can keep the position on target in a systematic, orderly way ordinarily do well in this role. In fact, this position prefers people who take responsibility for things, even though they may assign or delegate parts of the task to others. Nonetheless, they specify what the end result should look like.<br />&nbsp;<br />POWER achievers who like to coordinate and organize people and events do well in this position. The culture encourages people who can commandeer resources and delegate parts of the task to others, but keep a close eye on how things they have delegated are being handled."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "This position needs and requires individuals who prefer the PERSONAL Achieving Style. PERSONAL achievers use everything about themselves -- their personality, intelligence, wit, humor, family background, and previous achievements -- as instruments for further success. These individuals rely on their PERSONAL attributes and achievements to attract others to help them accomplish their tasks. They are very persuasive.<br />&nbsp;<br />This position is suited to PERSONAL individuals, who tend to be compelling public speakers and who can convince others to help them accomplish their tasks relating to their position. People who know how to use dramatic action, particularly counterintuitive -- or unexpected -- gestures and symbolism to convey the core meaning and significance of their vision are well-respected in this position. Such counterintuitive action is usually effective because it takes supporters and opponents, alike, by surprise, captivating the intended audience's imagination and inspiring the intended targets to support the PERSONAL individual's vision.<br />&nbsp;<br />This position calls for people who have a highly-developed sense of timing and know how to use ritual, costume, even drama and pageantry, to communicate their message to potential supporters. People with strong PERSONAL skills make excellent negotiators and mediators, and this position requires individuals who display these skills."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "This position needs individuals who prefer the SOCIAL Achieving Style, that is, people who demonstrate strong ""networking,"" as well as other social and political skills. It appreciates people who keep in touch with a wide network of colleagues and friends and who are comfortable putting their ""contacts"" in touch with one another. When they need to accomplish a task, people who are skilled in the SOCIAL style select specific individuals whose special knowledge, skills, background, experience, or contacts are very relevant to the task at hand.<br />&nbsp;<br />This position requires members who know how to do things through other people/groups and who recognize the connections between appropriate people and specific tasks. It respects individuals who keep good mental notes about the special talents, knowledge, and contacts of their associates and begin to link the most appropriate persons to specific tasks. This position suits people who readily use their strong political and networking skills.<br />&nbsp;<br />SOCIAL achievers keep in touch with large networks of people, who feel remembered, liked, and ready to help. They put associates who need assistance in touch with just the right helper. The position calls for people who eagerly call, email, or even ""tweet"" associates for help instead of using a database or library to find the information for themselves. The position would be well suited to people who prefer the SOCIAL Achieving Style, their network is their database."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "This position requires individuals who are comfortable using the ENTRUSTING Achieving Style and know how to make others feel that they are counted on for important assignments. People who are skilled at ENTRUSTING behavior entrust important goals and tasks to others. They do so with the belief that those whom they have selected can accomplish the task as well as, or even better than, they can. They feel confident about their choices even though the selected individual may have no particularly relevant knowledge, skill, or experience in that area.<br />&nbsp;<br />The position requires people who put their confidence in others, making them feel they can do an important task even though they have never previously done anything similar. ENTRUSTING achievers empower and inspire others to try new things, and that is part of this position's culture. Moreover, when ENTRUSTING individuals hand over a task to an associate, they generally expect that person to come through with minimal supervision. In this way, the ENTRUSTING person empowers those upon whom they rely.<br />&nbsp;<br />Some individuals entrusted with such unfamiliar and important tasks may quietly wish for more explicit directions and advice. Nonetheless, ENTRUSTING people are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help them with their tasks. They count on the fact that the organization has vetted all of its members, so they can count on any member.<br />&nbsp;<br />ENTRUSTING achievers engage in ""leadership by expectations."" People who prefer the ENTRUSTING style are less concerned than individuals who rely upon the SOCIAL style about selecting a helper with just the right experience, knowledge, or contacts for a particular task. Their confidence stems from their belief that people will reach within themselves to live up to the entrusting person's flattering expectations, and they are rarely disappointed. This role needs individuals to deliver more than even they thought they could."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "This position calls for teamwork and encourages people who prefer COLLABORATIVE behavior. Consequently, it needs and requires individuals who favor the COLLABORATIVE Achieving Style and enjoy working with others in a team format.<br />&nbsp;<br />People who prefer COLLABORATIVE behavior experience an added surge of enthusiasm, creativity, and dedication from doing things with others. They like the camaraderie of working with others and feel devoted to their team and its goals, as well as to the position. Those people would suit this position.<br />&nbsp;<br />COLLABORATIVE achievers expect all members of the team to do their portion of the work, but also expect all members will receive their fair share of the prize. If the team does not succeed, COLLABORATIVE achievers accept their proper measure of responsibility for the failure. Using this style enables all the participants to work more effectively on team projects and to develop a better sense of teamwork. This emphasis on collaboration is central to the culture surrounding this position."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "This position needs individuals who prefer the CONTRIBUTORY Achieving Style and prefer to work behind the scenes to help others accomplish their tasks. The position encourages behavior that allows individuals to help others with significant parts of their role (i.e., their role tasks) without requiring public recognition.<br />&nbsp;<br />At the same time, CONTRIBUTORY achievers understand that their contribution has made a difference to the success of other individuals. Individuals who prefer CONTRIBUTORY strategies see themselves as partners in others' tasks, but they are always aware that the major credit belongs to the other person/group. This style is very effective for individuals who are involved in staff and support functions. Moreover, the culture surrounding this position needs CONTRIBUTORY behavior in these positions."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "This position needs individuals who prefer the VICARIOUS Achieving Style. These individuals derive a genuine sense of accomplishment when the person(s) or the role(s) with whom they identify succeed. They are similar to the loyal fans of professional sports teams, rejoicing in their team's success and despairing at its losses.<br />&nbsp;<br />Individuals who prefer the VICARIOUS Achieving Style are good mentors, offering encouragement and guidance to others. VICARIOUS achievers willingly support others with reassurance, advice, and praise, but do not necessarily expect or need to participate directly in the other individual's tasks or success. Their sense of pride in the success of others is sufficient require. They do not need to take credit for the accomplishments of others whom they have encouraged or whose success they have facilitated.<br />&nbsp;<br />VICARIOUS achievers feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to a direct achievement of their own. They offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	LimitationsASSETPos = temp
end function

function LimitationsASI360(index) 
	select case scores(3,index)
		case "1"'Intrinsic"
			temp = "People who prefer the Intrinsic style often push themselves to unrealistic or unnecessary standards of perfection. As a result, they may spend more time and energy on a task than it is worth. Because they like to do things their own way, people who use this style prefer not to ask for help. As a result, they often take the full brunt of the responsibility and resist delegating parts of the task that others could do equally well or better. People who use this style may cut themselves off from the ideas and other kinds of help and support that others might contribute."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation1.gif'>" end if
		case "2"'Competitive"
			temp = "People who prefer the Competitive style tend to define situations as competitions and other individuals as competitors, whether working alone or in a group. They often have difficulty directing their competitive efforts toward the external ""opponent,"" rather than toward their own team members. They put winning ahead of most other goals, including outstanding performance. They tend to see achievement primarily in relative terms, that is, how much better one person's performance is than another's. By focusing only on these external, comparative standards, they may put less emphasis on their own internal standards. Also, by pitting themselves against others, they may lose out on the support and assistance that are common in more collaborative or team-oriented efforts. Because it is difficult for competitive people to see others win, they may have difficulty being good mentors to others."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation2.gif'>" end if
		case "3"'Power"
			temp = "People who prefer the Power style enjoy taking charge and organizing. Others may perceive them as dominating and using personal control or power over others to achieve their own ends. When they delegate tasks to others, they tend to monitor very closely how the task is being done. This tends to make those to whom the task is delegated look more to the power achiever/leader than to themselves for direction and inspiration. As a result, the people to whom tasks are delegated rarely feel empowered. Sometimes, people who prefer this style do not recognize when a contributory or collaborative style would be more appropriate."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation3.gif'>" end if
		case "4"'Personal"
			temp = "People who prefer the Personal style use aspects of the self, such as their accomplishments and personal attributes. They tend to evaluate their achievements in terms of recognition, relationships or other accomplishments such achievements bring. They often rely too heavily on personal charisma, wit or intellect to persuade or influence others to become involved in their tasks. Their use of dramatic action or symbolic gestures to attract the attention and commitment of others may not always be appropriate or effective. Their charisma may be mistaken for ""con artistry."" Others may misinterpret their actions and consider them to be egotistical or overly self-assured."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation4.gif'>" end if
		case "5"'Social"
			temp = "People who prefer the Social style are adept at developing informal networks and receiving help from its members. A potential limitation is that they may look more to others than to themselves when they could do the task themselves social achievers/leaders may perceive others as more expert than themselves, even when that is not the case. Others may perceive the social achiever/leader as overly political or more concerned with process than substance. People who prefer this style may be perceived as ""movers and shakers"" who take undue delight in wielding influence."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation5.gif'>" end if
		case "6"'Entrusting"
			temp = "People who prefer the Entrusting style may rely too much upon others to assume responsibility for tasks. They may depend too much on others when it would be better, faster, safer and more appropriate to do it themselves or to delegate it with more detailed guidelines. Others may misinterpret their behavior as not sufficiently assertive or directive, or even as dependent. Since people who prefer this style do not select helpers on the basis of task-specific experience, they may have unwarranted confidence in other peoples abilities. They may need to consider when it would be better to depend upon someone with more task-relevant skills. They may overestimate others interest and commitment, as well. Entrusting achievers/leaders may seek excessive encouragement and affirmation from others before moving forward as they may underestimate their own judgment or abilities to accomplish a task. This may take too much time and slow the progress of a task."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation6.gif'>" end if
		case "7"'Collaborative"
			temp = "People who prefer the Collaborative style may be reluctant either to work alone or to take the initiative when solitary work is necessary. Their desire for camaraderie may make it difficult for them to work competitively when required. Because they like the egalitarian spirit of a team, they may be reluctant to take charge of the task and delegate responsibilities to others. On the other hand, they may want to participate as much as others when it may be more appropriate to be simply a secondary contributor to someone else's tasks. People who prefer this style can get caught up in the intricacies of group process and group dynamics, spending more time and effort on analysis of the group's interaction than on the task itself."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation7.gif'>" end if
		case "8"'Contributory"
			temp = "People who prefer to use the Contributory style may tend to take a back seat when they really need to take the initiative, do it as an equal or do it alone. They may be too diffident to put forth a new idea or project as their own. They may wait for others to take the first step. They may undervalue their own talents and skills, as well as their own tasks or goals, compared to those of others. They may take on too much of another's task and not delegate or entrust enough of the task to others. Sometimes, their behavior is motivated by an unwillingness to take primary responsibility for failure. In such cases, they prefer to attach themselves to another who assumes the major accountability for failure, as well as for success. As a result, people who prefer this style may be willing to forego the excitement of success in order to avoid the despair of failure. Because they are so oriented toward helping others, they may not ask enough of others who may be able to help them accomplish their goals."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation8.gif'>" end if
		case "9"'Vicarious"
			temp = "People who prefer the Vicarious style may remain behind the scenes or on the sidelines, not actively involved in tasks. They may put others goals ahead of their own. They may be overly self-sacrificing and feel uncomfortable about putting their own goals or tasks ahead of others. They may be unwilling to devote the psychic and physical energy or other resources that are necessary to get directly involved in their own, a groups or another's task. Others may perceive them as lacking the self-confidence or initiative to do it alone. In extreme cases, when they seem overly supportive, others may see them as groupies."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation9.gif'>" end if
	end select
	LimitationsASI360 = temp
end function

function LimitationsAspASI360(index) 
	select case scores(3,index)
		case "1"'Intrinsic"
			temp = "People who prefer the Intrinsic style often push themselves to unrealistic or unnecessary standards of perfection. As a result, they may spend more time and energy on a task than it is worth. Because they like to do things their own way, people who use this style prefer not to ask for help. As a result, they often take the full brunt of the responsibility and resist delegating parts of the task that others could do equally well or better. People who use this style may cut themselves off from the ideas and other kinds of help and support that others might contribute."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation1.gif'>" end if
		case "2"'Competitive"
			temp = "People who prefer the Competitive style tend to define situations as competitions and other individuals as competitors, whether working alone or in a group. They often have difficulty directing their competitive efforts toward the external ""opponent,"" rather than toward their own team members. They put winning ahead of most other goals, including outstanding performance. They tend to see achievement primarily in relative terms, that is, how much better one person's performance is than another's. By focusing only on these external, comparative standards, they may put less emphasis on their own internal standards. Also, by pitting themselves against others, they may lose out on the support and assistance that are common in more collaborative or team-oriented efforts. Because it is difficult for competitive people to see others win, they may have difficulty being good mentors to others."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation2.gif'>" end if
		case "3"'Power"
			temp = "People who prefer the Power style enjoy taking charge and organizing. Others may perceive them as dominating and using personal control or power over others to achieve their own ends. When they delegate tasks to others, they tend to monitor very closely how the task is being done. This tends to make those to whom the task is delegated look more to the power achiever/leader than to themselves for direction and inspiration. As a result, the people to whom tasks are delegated rarely feel empowered. Sometimes, people who prefer this style do not recognize when a contributory or collaborative style would be more appropriate."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation3.gif'>" end if
		case "4"'Personal"
			temp = "People who prefer the Personal style use aspects of the self, such as their accomplishments and personal attributes. They tend to evaluate their achievements in terms of recognition, relationships or other accomplishments such achievements bring. They often rely too heavily on personal charisma, wit or intellect to persuade or influence others to become involved in their tasks. Their use of dramatic action or symbolic gestures to attract the attention and commitment of others may not always be appropriate or effective. Their charisma may be mistaken for ""con artistry."" Others may misinterpret their actions and consider them to be egotistical or overly self-assured."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation4.gif'>" end if
		case "5"'Social"
			temp = "People who prefer the Social style are adept at developing informal networks and receiving help from its members. A potential limitation is that they may look more to others than to themselves when they could do the task themselves social achievers/leaders may perceive others as more expert than themselves, even when that is not the case. Others may perceive the social achiever/leader as overly political or more concerned with process than substance. People who prefer this style may be perceived as ""movers and shakers"" who take undue delight in wielding influence."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation5.gif'>" end if
		case "6"'Entrusting"
			temp = "People who prefer the Entrusting style may rely too much upon others to assume responsibility for tasks. They may depend too much on others when it would be better, faster, safer and more appropriate to do it themselves or to delegate it with more detailed guidelines. Others may misinterpret their behavior as not sufficiently assertive or directive, or even as dependent. Since people who prefer this style do not select helpers on the basis of task-specific experience, they may have unwarranted confidence in other peoples abilities. They may need to consider when it would be better to depend upon someone with more task-relevant skills. They may overestimate others interest and commitment, as well. Entrusting achievers/leaders may seek excessive encouragement and affirmation from others before moving forward as they may underestimate their own judgment or abilities to accomplish a task. This may take too much time and slow the progress of a task."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation6.gif'>" end if
		case "7"'Collaborative"
			temp = "People who prefer the Collaborative style may be reluctant either to work alone or to take the initiative when solitary work is necessary. Their desire for camaraderie may make it difficult for them to work competitively when required. Because they like the egalitarian spirit of a team, they may be reluctant to take charge of the task and delegate responsibilities to others. On the other hand, they may want to participate as much as others when it may be more appropriate to be simply a secondary contributor to someone else's tasks. People who prefer this style can get caught up in the intricacies of group process and group dynamics, spending more time and effort on analysis of the group's interaction than on the task itself."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation7.gif'>" end if
		case "8"'Contributory"
			temp = "People who prefer to use the Contributory style may tend to take a back seat when they really need to take the initiative, do it as an equal or do it alone. They may be too diffident to put forth a new idea or project as their own. They may wait for others to take the first step. They may undervalue their own talents and skills, as well as their own tasks or goals, compared to those of others. They may take on too much of another's' task and not delegate or entrust enough of the task to others. Sometimes, their behavior is motivated by an unwillingness to take primary responsibility for failure. In such cases, they prefer to attach themselves to another who assumes the major accountability for failure, as well as for success. As a result, people who prefer this style may be willing to forego the excitement of success in order to avoid the despair of failure. Because they are so oriented toward helping others, they may not ask enough of others who may be able to help them accomplish their goals."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation8.gif'>" end if
		case "9"'Vicarious"
			temp = "People who prefer the Vicarious style may remain behind the scenes or on the sidelines, not actively involved in tasks. They may put others goals ahead of their own. They may be overly self-sacrificing and feel uncomfortable about putting their own goals or tasks ahead of others. They may be unwilling to devote the psychic and physical energy or other resources that are necessary to get directly involved in their own, a groups or another's task. Others may perceive them as lacking the self-confidence or initiative to do it alone. In extreme cases, when they seem overly supportive, others may see them as groupies."
			if session("language") <> "usa" then temp = imgOpen & "/results_limitation9.gif'>" end if
	end select
	LimitationsAspASI360 = temp
end function

'description of remaining styles
function UnusedASI(index)
	select case scores(3,index)
		case "1"'Intrinsic"
			temp = "People who use the Intrinsic style tend to be self-motivated. They do not wait for others to help them. They look within themselves both for motivation and for standards of excellence. Even when others assure them that their performance is good enough, they often are dissatisfied, particularly if they do not feel they have given it their best shot. They enjoy the sense of autonomy that comes from not having to rely on others. Being in control of themselves and how they do the task affords them a sense of intellectual and creative freedom. They look within themselves for the resources to perform any given task. Tasks that represent a real challenge interest them regardless of whether or not they will receive any external reward. Doing a task, particularly a challenging one, well is reward enough for them. They feel they know what needs to be done, and they usually can articulate this vision for others."
			if session("language") <> "usa" then temp = imgOpen & "/results_description1.gif'>" end if
		case "2"'Competitive"
			temp = "People who use the Competitive style derive satisfaction from performing a task better than anyone else. They get an enormous thrill from winning. When they don't come in ahead of the pack, they are disappointed, but not discouraged. Competition motivates them to persist at a task until they succeed. People who use this style are less driven by internal standards of exquisite perfection than by comparisons with the performance of others. They judge themselves by more external and less personal standards."
			if session("language") <> "usa" then temp = imgOpen & "/results_description2.gif'>" end if
		case "3"'Power"
			temp = "People who prefer the Power style like to be in charge of everything: the agenda, the task, events, people and resources. They like to be in leadership positions and have little interest in being followers. They feel very comfortable taking control. They coordinate and organize people and events. Most of the time, they understand and act upon the need for delegating tasks to others. When they do delegate, however, they tend to continue to monitor the activity very closely. People who use this style are good at commandeering the resources."
			if session("language") <> "usa" then temp = imgOpen & "/results_description3.gif'>" end if
		case "4"'Personal"
			temp = "People who prefer the Personal style tend to rely on themselves, using their personality, intelligence wit, humor, family background and previous achievements as instruments for new success. They are good public speakers and usually can convince others to help in their task. They have a flair for dramatic gestures and symbolism, selecting just the right symbol to convey the core meaning and importance of their task. Their knack for taking counter-intuitive, or unexpected, actions takes supporters and opponents, alike, by surprise. This behavior often captivates their audience's imagination, as well. They have a highly-developed sense of timing and know how to use ritual and costume to communicate their message. They are very persuasive and use well-honed negotiating skills to resolve conflicts."
			if session("language") <> "usa" then temp = imgOpen & "/results_description4.gif'>" end if
		case "5"'Social"
			temp = "People who prefer the Social style accomplish things by seeking the help of other people whose special skills or background are relevant to the task at hand. They like to do things through other people, and they quickly recognize the connections between people and tasks. They keep good mental notes about the specific talents, knowledge and contacts of their associates and easily link them to appropriate tasks. People who use this style have strong political and networking skills, which they call upon comfortably. They keep in touch with a large network of people, who feel remembered, liked and ready to help. They put associates who need assistance in touch with just the right helper. They are more likely to pick up the telephone and call someone for information than to go to the library or database to dig it out for themselves. Their network is their database."
			if session("language") <> "usa" then temp = imgOpen & "/results_description5.gif'>" end if
		case "6"'Entrusting"
			temp = "People who prefer the Entrusting style know how to make other people feel that they are counting on them. They entrust their goals and tasks to others with the belief that others can accomplish the task as well as, or even better than, they could. Entrusting achievers/leaders inspire others to try new things. When they give a task to an associate, they generally expect that person to come through with minimal supervision. Their entrusting style usually has the effect of empowering those on whom they rely, although, at the outset, some people may quietly wish for more explicit directions and advice. Nonetheless, they are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help with their tasks. In fact, they tend to use leadership through expectation. People who use this style are less concerned than the social achiever/leader about selecting just the right person for a specific task, because they simply believe that people will reach within themselves to live up to their flattering expectations."
			if session("language") <> "usa" then temp = imgOpen & "/results_description6.gif'>" end if
		case "7"'Collaborative"
			temp = "People who favor the Collaborative style prefer to work at a task with others, from a single collaborator to a team. Faced with a task, their first response is to call on one or several others to participate in the project. They feel an added surge of enthusiasm and creativity when they do things with others. Working in isolation rarely turns them on, and they ordinarily try to avoid it. They like the camaraderie of working with others and feel devoted to the group and its goals. They are willing to do their portion of the work, but they also expect to receive their fair share of the prize. If the team does not succeed, they accept their proper measure of responsibility. They know how to promote a sense of teamwork."
			if session("language") <> "usa" then temp = imgOpen & "/results_description7.gif'>" end if
		case "8"'Contributory"
			temp = "People who favor the Contributory style prefer to work behind the scenes to help others accomplish their tasks. They take satisfaction from doing their part well so that the other person or group is successful. They know that their contribution has made a difference to the other party's success, and this gives them a satisfying sense of accomplishment. They see themselves as partners in the other persons' task, but they also understand that the major accomplishment belongs to the other person. They are pleased to participate in important undertakings and often volunteer to help others whose goals they respect."
			if session("language") <> "usa" then temp = imgOpen & "/results_description8.gif'>" end if
		case "9"'Vicarious"
			temp = "People who prefer the Vicarious style derive a real sense of accomplishment when the people with whom they identify succeed. They know how to be good mentors, offering encouragement and guidance to others. They are happy to support other individuals and groups with reassurance, direction and praise, but they do not get into the act themselves. They feel very comfortable as spectators or supporters of someone else who is the main achiever, rather than as direct participants in the task. Their sense of pride in the success of others is sufficient reward; they do not need to take credit for the accomplishments of others whom they have encouraged."
			if session("language") <> "usa" then temp = imgOpen & "/results_description9.gif'>" end if
	end select
	UnusedASI = temp
end function

function UnusedASPASI(index)
	select case scores(3,index)
		case "1"'Intrinsic"
			temp = "People who use the Intrinsic style tend to be self-motivated. They do not wait for others to help them. They look within themselves both for motivation and for standards of excellence. Even when others assure them that their performance is good enough, they often are dissatisfied, particularly if they do not feel they have given it their best shot. They enjoy the sense of autonomy that comes from not having to rely on others. Being in control of themselves and how they do the task affords them a sense of intellectual and creative freedom. They look within themselves for the resources to perform any given task. Tasks that represent a real challenge interest them regardless of whether or not they will receive any external reward. Doing a task, particularly a challenging one, well is reward enough for them. They feel they know what needs to be done, and they usually can articulate this vision for others."
			if session("language") <> "usa" then temp = imgOpen & "/results_description1.gif'>" end if
		case "2"'Competitive"
			temp = "People who use the Competitive style derive satisfaction from performing a task better than anyone else. They get an enormous thrill from winning. When they don't come in ahead of the pack, they are disappointed, but not discouraged. Competition motivates them to persist at a task until they succeed. People who use this style are less driven by internal standards of exquisite perfection than by comparisons with the performance of others. They judge themselves by more external and less personal standards."
			if session("language") <> "usa" then temp = imgOpen & "/results_description2.gif'>" end if
		case "3"'Power"
			temp = "People who prefer the Power style like to be in charge of everything: the agenda, the task, events, people and resources. They like to be in leadership positions and have little interest in being followers. They feel very comfortable taking control. They coordinate and organize people and events. Most of the time, they understand and act upon the need for delegating tasks to others. When they do delegate, however, they tend to continue to monitor the activity very closely. People who use this style are good at commandeering the resources."
			if session("language") <> "usa" then temp = imgOpen & "/results_description3.gif'>" end if
		case "4"'Personal"
			temp = "People who prefer the Personal style tend to rely on themselves, using their personality, intelligence wit, humor, family background and previous achievements as instruments for new success. They are good public speakers and usually can convince others to help in their task. They have a flair for dramatic gestures and symbolism, selecting just the right symbol to convey the core meaning and importance of their task. Their knack for taking counter-intuitive, or unexpected, actions takes supporters and opponents, alike, by surprise. This behavior often captivates their audience's imagination, as well. They have a highly-developed sense of timing and know how to use ritual and costume to communicate their message. They are very persuasive and use well-honed negotiating skills to resolve conflicts."
			if session("language") <> "usa" then temp = imgOpen & "/results_description4.gif'>" end if
		case "5"'Social"
			temp = "People who prefer the Social style accomplish things by seeking the help of other people whose special skills or background are relevant to the task at hand. They like to do things through other people, and they quickly recognize the connections between people and tasks. They keep good mental notes about the specific talents, knowledge and contacts of their associates and easily link them to appropriate tasks. People who use this style have strong political and networking skills, which they call upon comfortably. They keep in touch with a large network of people, who feel remembered, liked and ready to help. They put associates who need assistance in touch with just the right helper. They are more likely to pick up the telephone and call someone for information than to go to the library or database to dig it out for themselves. Their network is their database."
			if session("language") <> "usa" then temp = imgOpen & "/results_description5.gif'>" end if
		case "6"'Entrusting"
			temp = "People who prefer the Entrusting style know how to make other people feel that they are counting on them. They entrust their goals and tasks to others with the belief that others can accomplish the task as well as, or even better than, they could. Entrusting achievers/leaders inspire others to try new things. When they give a task to an associate, they generally expect that person to come through with minimal supervision. Their entrusting style usually has the effect of empowering those on whom they rely, although, at the outset, some people may quietly wish for more explicit directions and advice. Nonetheless, they are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help with their tasks. In fact, they tend to use leadership through expectation. People who use this style are less concerned than the social achiever/leader about selecting just the right person for a specific task, because they simply believe that people will reach within themselves to live up to their flattering expectations."
			if session("language") <> "usa" then temp = imgOpen & "/results_description6.gif'>" end if
		case "7"'Collaborative"
			temp = "People who favor the Collaborative style prefer to work at a task with others, from a single collaborator to a team. Faced with a task, their first response is to call on one or several others to participate in the project. They feel an added surge of enthusiasm and creativity when they do things with others. Working in isolation rarely turns them on, and they ordinarily try to avoid it. They like the camaraderie of working with others and feel devoted to the group and its goals. They are willing to do their portion of the work, but they also expect to receive their fair share of the prize. If the team does not succeed, they accept their proper measure of responsibility. They know how to promote a sense of teamwork."
			if session("language") <> "usa" then temp = imgOpen & "/results_description7.gif'>" end if
		case "8"'Contributory"
			temp = "People who favor the Contributory style prefer to work behind the scenes to help others accomplish their tasks. They take satisfaction from doing their part well so that the other person or group is successful. They know that their contribution has made a difference to the other party's success, and this gives them a satisfying sense of accomplishment. They see themselves as partners in the other persons' task, but they also understand that the major accomplishment belongs to the other person. They are pleased to participate in important undertakings and often volunteer to help others whose goals they respect."
			if session("language") <> "usa" then temp = imgOpen & "/results_description8.gif'>" end if
		case "9"'Vicarious"
			temp = "People who prefer the Vicarious style derive a real sense of accomplishment when the people with whom they identify succeed. They know how to be good mentors, offering encouragement and guidance to others. They are happy to support other individuals and groups with reassurance, direction and praise, but they do not get into the act themselves. They feel very comfortable as spectators or supporters of someone else who is the main achiever, rather than as direct participants in the task. Their sense of pride in the success of others is sufficient reward; they do not need to take credit for the accomplishments of others whom they have encouraged."
			if session("language") <> "usa" then temp = imgOpen & "/results_description9.gif'>" end if
	end select
	UnusedASPASI = temp
end function

function UnusedOASI(index)
	select case scores(3,index)
		case "1"'Intrinsic"
			temp = "Groups or organizations that prefer the Intrinsic style tend to reward individuals who are very self-motivated. Groups/organizations that reward this leadership behavior prefer people who are self-reliant and do not wait for others to help them. They value the type of individual who looks within himself/herself both for their own motivation and standards of excellence. Even when others assure them that the job they have done is good enough, people who prefer Intrinsic behavior are often not completely satisfied, particularly if they do not feel they have given it their best shot. The group/organization rewards individuals who enjoy the sense of autonomy that comes from not relying on others. Being in control of themselves and how they do the task gives individuals who prefer Intrinsic behavior a sense of intellectual and creative freedom. These groups/organizations reward individuals who look within themselves for the resources to perform any given task, as well as for the evaluation of its performance. They also reward individuals who are interested in tasks that represent a real challenge, regardless of whether or not the individual will receive any external reward. They value individuals for whom doing a task well is reward enough. These groups/organizations value individuals who feel know what needs to be done and who usually can articulate this vision for others."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description1.gif'>" end if
		case "2"'Competitive"
			temp = "Groups or organizations that prefer the Competitive style tend to reward individuals who derive tremendous satisfaction from performing a task better than anybody else. These groups/organizations value individuals who are motivated to persist at a task until they perform better than anyone else. They reward individuals who compare their performance with the performance of others and learn to judge themselves against a more external and less personal standard. These groups/organizations tend to value members who get a real thrill from winning and being the best. These groups/organizations tend to reward individuals who are less driven by internal standards of exquisite perfection than by comparisons with the performance of others and realistic ambitions for being the best."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description2.gif'>" end if
		case "3"'Power"
			temp = "Groups or organizations that prefer the Power style tend to reward individuals who like to be in charge of everything. Groups/organizations tend to reward individuals who have much less interest in situations that require them to be a follower. They reward people who are better able to take control of tasks, situations and resources. These groups/organizations value individuals who take responsibility for things, even though they may assign or delegate parts of the task to others. By valuing this style, groups/organizations encourage their members to learn to improve their ability to coordinate and organize people and events. These groups/organizations reward individuals who learn to commandeer resources and delegate parts of the task to others. They value individuals who not only learn the important skill of delegating, but keep a close eye on how things they care about are being handled."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description3.gif'>" end if
		case "4"'Personal"
			temp = "Groups or organizations that prefer the Personal style tend to reward individuals who are self-reliant, using their personalities, intelligence, wit, humor, charm, personal appearance, family background, and previous achievements as instruments for further success. Groups/organizations who value the Personal style tend to rely on their members' personal attributes and achievements to win attention and persuade others. These groups/organizations reward individuals who enjoy public speaking and usually can convince their audience to help the group accomplish its task. They value individuals who have a flair for dramatic gestures and symbolism, who can select just the right symbol to convey the importance and central meaning of their task. This type of group/organization rewards individuals whose charismatic approach attracts other people and who have a knack for making counter-intuitive gestures or taking unexpected action that surprises their supporters and opponents. They value individuals whose behavior often captivates their audiences' imagination and inspires them to support the group. Groups/organizations who prefer the Personal style reward individuals who have a highly-developed sense of timing and know how to use ritual, costume, even drama and pageantry, to communicate their message to potential supporters. They value individuals who have strong negotiating and mediating skills."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description4.gif'>" end if
		case "5"'Social"
			temp = "Groups or organizations that prefer the Social style tend to reward individuals who have strong ""networking"" and political skills. They value individuals who maintain connections with many people and put many of their ""contacts"" in touch with one another. Groups/organizations that prefer the Social style reward members who select people for tasks whose special knowledge, skills, background, or contacts are relevant to that task. These groups/organizations values individuals who know how to do things through other people and recognize the connections between people and tasks. They reward individuals who learn to keep good mental notes about the specific talents, knowledge, and contacts of their associates and begin to link them to appropriate tasks. They reward members who have strong networking and political skills and can call upon them comfortably. Groups/organizations that prefer the Social style encourage individuals to keep in touch with large networks of people, who feel remembered, liked, and ready to help. They value associates who connect others in need of assistance with just the right helper. Groups/organizations that prefer the Social style encourage members to become more willing to pick up the telephone and call an associate(s) for help instead of always going to the library or database and digging out the information for themselves. (Their network is their database.)"
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description5.gif'>" end if
		case "6"'Entrusting"
			temp = "Groups or organizations that prefer the Entrusting style tend to reward individuals who know how to make people feel that they are counted on for important assignments. These groups/organizations value members who entrust their goals and tasks to individuals and groups whom they believe can accomplish these assignments as well as, or even better than, they can on their own. They articulate the goal, but leave the means to the discretion of the Entrusted individual. Nonetheless, there is mutual recognition of the importance of ethical and legal means. These groups/organizations reward individuals whose confidence they display in others makes the people they call upon feel they can do the task. They value individuals who empower and inspire others to try innovative approaches. Group/organizations that value the Entrusting style prefer individuals who, when they assign a task to an associate(s), generally expect that party to perform with minimal supervision. This usually has the effect of empowering individuals on whom they rely, although, at the outset, some people/groups may quietly wish for more explicit directions and advice. Nonetheless, these groups/organizations reward members who have a talent for bringing out the best in others. In most cases, they value individuals who simply expect everyone around them to help with the group's tasks. These groups/organizations encourage “leadership through expectation.” Groups/organizations that reward individuals who utilize the Entrusting style are less concerned than those groups/organizations that value individuals who rely on the Social style about selecting just the right person for a specific task. They expect people to reach within themselves to live up to the flattering expectations such Entrusting behaviors imply."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description6.gif'>" end if
		case "7"'Collaborative"
			temp = "Groups or organizations that favor the Collaborative style tend to reward individuals who prefer to work with team members and others in a team format. Its members derive an added surge of enthusiasm and creativity from doing things with others. Such groups/organizations reward individuals who like the camaraderie of working together and feel devoted to the group and its goals. They value individuals who expect all members of the group to do their portion of the work, but they also expect to reward all members with their fair share of the prize. These groups/organizations create an atmosphere that encourages each member to accept his or her portion of responsibility even if the team does not succeed. Using this style will enable individuals in this group/organization to work more effectively on team projects and to develop a better sense of teamwork."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description7.gif'>" end if
		case "8"'Contributory"
			temp = "Groups or organizations that prefer the Contributory style tend to reward individuals who enjoy working behind the scenes to help others accomplish their tasks. Rewarding this style allows their members to help others while staying out of the limelight, yet still understanding that their contribution has made a difference to the other party's success. Individuals in groups/organizations that value the Contributory style tend to see themselves as partners in others' tasks, but they are always aware that the major accomplishment belongs to the other person, group, or organization. This style is very effective for groups/organizations that desire individuals to be involved in staff and support functions."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description8.gif'>" end if
		case "9"'Vicarious"
			temp = "Groups or organizations that prefer the Vicarious style tend to reward individuals who derive a real sense of accomplishment when the people, group, or organization with whom they identify succeeds. Such groups/organizations encourage their members to support others eagerly with reassurance, guidance, and praise without expecting or needing to get into the act themselves. These groups/organizations value individuals for whom their sense of pride in the success of others is sufficient reward; they do not need to take credit for the accomplishments of others whom they have encouraged. They reward individuals who feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to direct achievement of their own. Members of groups/organizations that value individuals who use the Vicarious style readily act as mentors, offering sound wisdom and counsel to others and feeling satisfied when that advice produces a successful result."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description9.gif'>" end if
	end select
	UnusedOASI = temp
end function

function UnusedASPOASI(index)
	select case scores(3,index)
		case "1"'Intrinsic"
			temp = "Groups or organizations that prefer the Intrinsic style tend to reward individuals who are very self-motivated. Groups/organizations that reward this leadership behavior prefer people who are self-reliant and do not wait for others to help them. They value the type of individual who looks within himself/herself both for their own motivation and standards of excellence. Even when others assure them that the job they have done is good enough, people who prefer Intrinsic behavior are often not completely satisfied, particularly if they do not feel they have given it their best shot. The group/organization rewards individuals who enjoy the sense of autonomy that comes from not relying on others. Being in control of themselves and how they do the task gives individuals who prefer Intrinsic behavior a sense of intellectual and creative freedom. These groups/organizations reward individuals who look within themselves for the resources to perform any given task, as well as for the evaluation of its performance. They also reward individuals who are interested in tasks that represent a real challenge, regardless of whether or not the individual will receive any external reward. They value individuals for whom doing a task well is reward enough. These groups/organizations value individuals who feel know what needs to be done and who usually can articulate this vision for others."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description1.gif'>" end if
		case "2"'Competitive"
			temp = "Groups or organizations that prefer the Competitive style tend to reward individuals who derive tremendous satisfaction from performing a task better than anybody else. These groups/organizations value individuals who are motivated to persist at a task until they perform better than anyone else. They reward individuals who compare their performance with the performance of others and learn to judge themselves against a more external and less personal standard. These groups/organizations tend to value members who get a real thrill from winning and being the best. These groups/organizations tend to reward individuals who are less driven by internal standards of exquisite perfection than by comparisons with the performance of others and realistic ambitions for being the best."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description2.gif'>" end if
		case "3"'Power"
			temp = "Groups or organizations that prefer the Power style tend to reward individuals who like to be in charge of everything. Groups/organizations tend to reward individuals who have much less interest in situations that require them to be a follower. They reward people who are better able to take control of tasks, situations and resources. These groups/organizations value individuals who take responsibility for things, even though they may assign or delegate parts of the task to others. By valuing this style, groups/organizations encourage their members to learn to improve their ability to coordinate and organize people and events. These groups/organizations reward individuals who learn to commandeer resources and delegate parts of the task to others. They value individuals who not only learn the important skill of delegating, but keep a close eye on how things they care about are being handled."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description3.gif'>" end if
		case "4"'Personal"
			temp = "Groups or organizations that prefer the Personal style tend to reward individuals who are self-reliant, using their personalities, intelligence, wit, humor, charm, personal appearance, family background, and previous achievements as instruments for further success. Groups/organizations who value the Personal style tend to rely on their members' personal attributes and achievements to win attention and persuade others. These groups/organizations reward individuals who enjoy public speaking and usually can convince their audience to help the group accomplish its task. They value individuals who have a flair for dramatic gestures and symbolism, who can select just the right symbol to convey the importance and central meaning of their task. This type of group/organization rewards individuals whose charismatic approach attracts other people and who have a knack for making counter-intuitive gestures or taking unexpected action that surprises their supporters and opponents. They value individuals whose behavior often captivates their audiences' imagination and inspires them to support the group. Groups/organizations who prefer the Personal style reward individuals who have a highly-developed sense of timing and know how to use ritual, costume, even drama and pageantry, to communicate their message to potential supporters. They value individuals who have strong negotiating and mediating skills."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description4.gif'>" end if
		case "5"'Social"
			temp = "Groups or organizations that prefer the Social style tend to reward individuals who have strong ""networking"" and political skills. They value individuals who maintain connections with many people and put many of their ""contacts"" in touch with one another. Groups/organizations that prefer the Social style reward members who select people for tasks whose special knowledge, skills, background, or contacts are relevant to that task. These groups/organizations values individuals who know how to do things through other people and recognize the connections between people and tasks. They reward individuals who learn to keep good mental notes about the specific talents, knowledge, and contacts of their associates and begin to link them to appropriate tasks. They reward members who have strong networking and political skills and can call upon them comfortably. Groups/organizations that prefer the Social style encourage individuals to keep in touch with large networks of people, who feel remembered, liked, and ready to help. They value associates who connect others in need of assistance with just the right helper. Groups/organizations that prefer the Social style encourage members to become more willing to pick up the telephone and call an associate(s) for help instead of always going to the library or database and digging out the information for themselves. (Their network is their database.)"
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description5.gif'>" end if
		case "6"'Entrusting"
			temp = "Groups or organizations that prefer the Entrusting style tend to reward individuals who know how to make people feel that they are counted on for important assignments. These groups/organizations value members who entrust their goals and tasks to individuals and groups whom they believe can accomplish these assignments as well as, or even better than, they can on their own. They articulate the goal, but leave the means to the discretion of the Entrusted individual. Nonetheless, there is mutual recognition of the importance of ethical and legal means. These groups/organizations reward individuals whose confidence they display in others makes the people they call upon feel they can do the task. They value individuals who empower and inspire others to try innovative approaches. Group/organizations that value the Entrusting style prefer individuals who, when they assign a task to an associate(s), generally expect that party to perform with minimal supervision. This usually has the effect of empowering individuals on whom they rely, although, at the outset, some people/groups may quietly wish for more explicit directions and advice. Nonetheless, these groups/organizations reward members who have a talent for bringing out the best in others. In most cases, they value individuals who simply expect everyone around them to help with the group's tasks. These groups/organizations encourage “leadership through expectation.” Groups/organizations that reward individuals who utilize the Entrusting style are less concerned than those groups/organizations that value individuals who rely on the Social style about selecting just the right person for a specific task. They expect people to reach within themselves to live up to the flattering expectations such Entrusting behaviors imply."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description6.gif'>" end if
		case "7"'Collaborative"
			temp = "Groups or organizations that favor the Collaborative style tend to reward individuals who prefer to work with team members and others in a team format. Its members derive an added surge of enthusiasm and creativity from doing things with others. Such groups/organizations reward individuals who like the camaraderie of working together and feel devoted to the group and its goals. They value individuals who expect all members of the group to do their portion of the work, but they also expect to reward all members with their fair share of the prize. These groups/organizations create an atmosphere that encourages each member to accept his or her portion of responsibility even if the team does not succeed. Using this style will enable individuals in this group/organization to work more effectively on team projects and to develop a better sense of teamwork."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description7.gif'>" end if
		case "8"'Contributory"
			temp = "Groups or organizations that prefer the Contributory style tend to reward individuals who enjoy working behind the scenes to help others accomplish their tasks. Rewarding this style allows their members to help others while staying out of the limelight, yet still understanding that their contribution has made a difference to the other party's success. Individuals in groups/organizations that value the Contributory style tend to see themselves as partners in others' tasks, but they are always aware that the major accomplishment belongs to the other person, group, or organization. This style is very effective for groups/organizations that desire individuals to be involved in staff and support functions."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description8.gif'>" end if
		case "9"'Vicarious"
			temp = "Groups or organizations that prefer the Vicarious style tend to reward individuals who derive a real sense of accomplishment when the people, group, or organization with whom they identify succeeds. Such groups/organizations encourage their members to support others eagerly with reassurance, guidance, and praise without expecting or needing to get into the act themselves. These groups/organizations value individuals for whom their sense of pride in the success of others is sufficient reward; they do not need to take credit for the accomplishments of others whom they have encouraged. They reward individuals who feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to direct achievement of their own. Members of groups/organizations that value individuals who use the Vicarious style readily act as mentors, offering sound wisdom and counsel to others and feeling satisfied when that advice produces a successful result."
			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_description9.gif'>" end if
	end select
	UnusedASPOASI = temp
end function

function UnusedASSET(index)
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "This task requires individuals who prefer the INTRINSIC Achieving Style, that is, people who are very self-motivated and have exceedingly high standards of performance for themselves. To be carried out effectively, this task needs people who want to excel in whatever they do.<br />&nbsp;<br />This task also requires individuals who judge their performance against an internal standard of excellence, that is, against their own previous performance and their own sense of perfection. This task calls for people who are self-reliant, who want to reach outstanding levels of performance, and who do not wait for others to help them. It requires individuals who like significant challenges, regardless of whether or not any external reward is involved. In other words, this task is best performed by individuals who select and perform tasks for the INTRINSIC satisfaction of engaging in a challenging task and doing it well.<br />&nbsp;<br />This task also requires individuals who enjoy the sense of autonomy that comes from not having to rely on others. The culture surrounding the task encourages individuals who derive a sense of intellectual and creative freedom from being in control of themselves, their tasks, and the means to perform those tasks. It needs people who look to themselves for the resources to perform any given assignment. Individuals who feel they know what needs to be done and can articulate this vision for others do well in this task."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "This task needs individuals who use the COMPETITIVE Achieving Style, that is, people who derive satisfaction from performing a task better than anyone else. The culture surrounding the task emphasizes competition. The task requires competitive individuals who compare their performance against an external standard of comparison, that is, the performance of relevant others.<br />&nbsp;<br />This task is best performed by people who get a real thrill from winning and being the ""best."" This task is suited to individuals who are less driven by internal standards of exquisite perfection than by comparisons with the performance of relevant others and their ambition to be ""Number One."""
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "This task requires individuals who prefer the POWER Achieving Style, that is, people who like being in charge of other people, situations, resources, tasks, and decisions. It prefers people who like to be in leadership positions and are less interested in being followers.<br />&nbsp;<br />POWER achievers take satisfaction from being in control and bringing order out of chaos. This task needs people who can keep the task on target in a systematic, orderly way. In fact, this task calls for people who take responsibility for things, even though they may assign or delegate parts of the task to others. Nonetheless, they specify what the end result should be.<br />&nbsp;<br />POWER achievers who like to coordinate and organize people and events would do well in this task. The culture surrounding the task encourages people who can commandeer resources and delegate parts of the task to others, but keep a close eye on how things they have delegated are being handled."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "This task needs and requires individuals who prefer the PERSONAL Achieving Style. PERSONAL achievers use everything about themselves -- their personality, intelligence, wit, humor, educational and family background, personal appearance and previous achievements -- as instruments for further success. These individuals rely on their PERSONAL attributes and achievements to attract others to help them accomplish their tasks. They are very persuasive.<br />&nbsp;<br />This task calls for PERSONAL achievers, who tend to be compelling public speakers, who can convince others to help them accomplish their tasks. It requires people who know how to use dramatic action, including counterintuitive -- or unexpected -- gestures and symbolism, to convey the core meaning and significance of their vision. Such counterintuitive action is usually effective because it takes supporters and opponents, alike, by surprise. It captivates the intended audience's imagination and inspires them to support the PERSONAL individual's vision.<br />&nbsp;<br />This task is suited to people who have a highly-developed sense of timing. Individuals who know how to use ritual, costume, even drama and pageantry, to communicate their message to potential supporters would do this task well. People with strong PERSONAL skills make excellent negotiators and mediators, and this task requires individuals who display these skills."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "This task requires individuals who prefer the SOCIAL Achieving Style, that is, people who demonstrate strong ""networking,"" as well as other social and political skills. It needs people who keep in touch with a wide network of colleagues and friends and who are comfortable putting their ""contacts"" in touch with one another. This task calls for people who are skilled in identifying specific individuals whose special knowledge, skills, background, experience, or contacts are very relevant to their goals.<br />&nbsp;<br />This task requires individuals who know how to do things through other people/groups and who recognize the connections between appropriate people and specific tasks. It calls for individuals who keep good mental notes about the special talents, knowledge, and contacts of their associates and begin to link the most appropriate persons to specific tasks. People who readily use their strong political and networking skills would do this task well.<br />&nbsp;<br />SOCIAL achievers would be good at this task because they keep in touch with large networks of people, who feel remembered, liked, and ready to help. They put associates who need assistance in touch with just the right helper. The task requires people who eagerly call, email, or even ""tweet"" associates for help, instead of using a database or library to find the information for themselves. The task calls for people who understand their network is their database."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "This task requires individuals who are comfortable using the ENTRUSTING Achieving Style and know how to make others feel that they are counted on for important assignments. People who are skilled at ENTRUSTING behavior entrust important goals and tasks to others. They do so with the belief that those whom they have selected can accomplish the task as well as, or even better than, they can. They feel confident about their choices even though the selected individual may have no particularly relevant knowledge, skill, or experience in that area.<br />&nbsp;<br />The task calls for people who put their confidence in others, making them feel they can do an important task even though they have never previously done anything similar. ENTRUSTING achievers empower and inspire others to try new things. Moreover, when ENTRUSTING individuals hand over a task to an associate, they generally expect that person to come through with minimal supervision. In this way, the ENTRUSTING person empowers those upon whom they rely.<br />&nbsp;<br />Some individuals entrusted with such unfamiliar and important tasks may initially wish for more explicit directions and advice. Nonetheless, ENTRUSTING people are very good at bringing out the best, particularly the creativity in others. In most cases, they simply expect everyone around them to help them with their tasks. They count on the fact that the group is composed of talented people.<br />&nbsp;<br />ENTRUSTING achievers engage in ""leadership by expectations."" People who prefer the ENTRUSTING style are less concerned than individuals who rely upon the SOCIAL style about selecting a helper with just the right experience, knowledge, or contacts for a particular task. Their confidence stems from their belief that people will reach within themselves to live up to the entrusting person's flattering expectations, and they are rarely disappointed. Consequently, those counted on by the ENTRUSTING individual usually deliver more than even they thought they could."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "This task emphasizes teamwork and encourages people who prefer COLLABORATIVE behavior. Consequently, it calls for individuals who favor the COLLABORATIVE Achieving Style and enjoy working with others in a team format.<br />&nbsp;<br />People who prefer COLLABORATIVE behavior experience an added surge of enthusiasm, creativity, and dedication from doing things with others. They like the camaraderie of working with others and feel devoted to their team and its goals, as well as to the task. Thus, this task would suit them well.<br />&nbsp;<br />This task calls for all members of the team to do their portion of the work, but also allows all members to receive their fair share of the prize. If the team does not succeed, COLLABORATIVE achievers engaged in the task accept their proper measure of responsibility for the failure. This task requires people who can work effectively on team projects and develop a strong sense of teamwork. This emphasis on collaboration is central to the culture surrounding the task."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "This task requires individuals who prefer the CONTRIBUTORY Achieving Style and like to work behind the scenes to help others accomplish their tasks. The task calls for behavior that allows individuals to help others with significant parts of their role (i.e., their role tasks) without requiring public recognition.<br />&nbsp;<br />At the same time, CONTRIBUTORY achievers understand that their contribution has made a difference to the success of other individuals and the task. Individuals who prefer CONTRIBUTORY strategies see themselves as partners in others' tasks, but they are always aware that the major credit belongs to the other person/group. This style is very effective for individuals who are involved in staff and support functions. Moreover, the culture surrounding the task rewards CONTRIBUTORY behavior."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "This task requires individuals who prefer the VICARIOUS Achieving Style. These individuals derive a genuine sense of accomplishment when others with whom they identify succeed. They are similar to the loyal fans of professional sports teams, rejoicing in their team's success and despairing at its losses.<br />&nbsp;<br />Individuals who are good mentors, offering encouragement and guidance to others would do well in this task. VICARIOUS achievers willingly support others with reassurance, advice, and praise, but do not necessarily expect or need to participate directly in the other individual's role tasks or success. Consequently, VICARIOUS achievers bring special talents to this task. Their sense of pride in the success of others is sufficient require. They do not need to take credit for the accomplishments of others whom they have encouraged or whose success they have facilitated.<br />&nbsp;<br />This is an appropriate task for VICARIOUS achievers, who feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to a direct achievement of their own. This task requires individuals who can offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result. This task calls for the quiet contributions of VICARIOUS achievers, who support and encourage younger and newer members of the group."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	UnusedASSET = temp
end function

function UnusedASSETTask(index)
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "This task requires individuals who prefer the INTRINSIC Achieving Style, that is, people who are very self-motivated and have exceedingly high standards of performance for themselves. To be carried out effectively, this task needs people who want to excel in whatever they do.<br />&nbsp;<br />This task also requires individuals who judge their performance against an internal standard of excellence, that is, against their own previous performance and their own sense of perfection. This task calls for people who are self-reliant, who want to reach outstanding levels of performance, and who do not wait for others to help them. It requires individuals who like significant challenges, regardless of whether or not any external reward is involved. In other words, this task is best performed by individuals who select and perform tasks for the INTRINSIC satisfaction of engaging in a challenging task and doing it well.<br />&nbsp;<br />This task also requires individuals who enjoy the sense of autonomy that comes from not having to rely on others. The culture surrounding the task encourages individuals who derive a sense of intellectual and creative freedom from being in control of themselves, their tasks, and the means to perform those tasks. It needs people who look to themselves for the resources to perform any given assignment. Individuals who feel they know what needs to be done and can articulate this vision for others do well in this task."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "This task needs individuals who use the COMPETITIVE Achieving Style, that is, people who derive satisfaction from performing a task better than anyone else. The culture surrounding the task emphasizes competition. The task requires competitive individuals who compare their performance against an external standard of comparison, that is, the performance of relevant others.<br />&nbsp;<br />This task is best performed by people who get a real thrill from winning and being the ""best."" This task is suited to individuals who are less driven by internal standards of exquisite perfection than by comparisons with the performance of relevant others and their ambition to be ""Number One."""
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "This task requires individuals who prefer the POWER Achieving Style, that is, people who like being in charge of other people, situations, resources, tasks, and decisions. It prefers people who like to be in leadership positions and are less interested in being followers.<br />&nbsp;<br />POWER achievers take satisfaction from being in control and bringing order out of chaos. This task needs people who can keep the task on target in a systematic, orderly way. In fact, this task calls for people who take responsibility for things, even though they may assign or delegate parts of the task to others. Nonetheless, they specify what the end result should be.<br />&nbsp;<br />POWER achievers who like to coordinate and organize people and events would do well in this task. The culture surrounding the task encourages people who can commandeer resources and delegate parts of the task to others, but keep a close eye on how things they have delegated are being handled."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "This task needs and requires individuals who prefer the PERSONAL Achieving Style. PERSONAL achievers use everything about themselves -- their personality, intelligence, wit, humor, educational and family background, personal appearance and previous achievements -- as instruments for further success. These individuals rely on their PERSONAL attributes and achievements to attract others to help them accomplish their tasks. They are very persuasive.<br />&nbsp;<br />This task calls for PERSONAL achievers, who tend to be compelling public speakers, who can convince others to help them accomplish their tasks. It requires people who know how to use dramatic action, including counterintuitive -- or unexpected -- gestures and symbolism, to convey the core meaning and significance of their vision. Such counterintuitive action is usually effective because it takes supporters and opponents, alike, by surprise. It captivates the intended audience's imagination and inspires them to support the PERSONAL individual's vision.<br />&nbsp;<br />This task is suited to people who have a highly-developed sense of timing. Individuals who know how to use ritual, costume, even drama and pageantry, to communicate their message to potential supporters would do this task well. People with strong PERSONAL skills make excellent negotiators and mediators, and this task requires individuals who display these skills."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "This task requires individuals who prefer the SOCIAL Achieving Style, that is, people who demonstrate strong ""networking,"" as well as other social and political skills. It needs people who keep in touch with a wide network of colleagues and friends and who are comfortable putting their ""contacts"" in touch with one another. This task calls for people who are skilled in identifying specific individuals whose special knowledge, skills, background, experience, or contacts are very relevant to their goals.<br />&nbsp;<br />This task requires individuals who know how to do things through other people/groups and who recognize the connections between appropriate people and specific tasks. It calls for individuals who keep good mental notes about the special talents, knowledge, and contacts of their associates and begin to link the most appropriate persons to specific tasks. People who readily use their strong political and networking skills would do this task well.<br />&nbsp;<br />SOCIAL achievers would be good at this task because they keep in touch with large networks of people, who feel remembered, liked, and ready to help. They put associates who need assistance in touch with just the right helper. The task requires people who eagerly call, email, or even ""tweet"" associates for help, instead of using a database or library to find the information for themselves. The task calls for people who understand their network is their database."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "This task requires individuals who are comfortable using the ENTRUSTING Achieving Style and know how to make others feel that they are counted on for important assignments. People who are skilled at ENTRUSTING behavior entrust important goals and tasks to others. They do so with the belief that those whom they have selected can accomplish the task as well as, or even better than, they can. They feel confident about their choices even though the selected individual may have no particularly relevant knowledge, skill, or experience in that area.<br />&nbsp;<br />The task calls for people who put their confidence in others, making them feel they can do an important task even though they have never previously done anything similar. ENTRUSTING achievers empower and inspire others to try new things. Moreover, when ENTRUSTING individuals hand over a task to an associate, they generally expect that person to come through with minimal supervision. In this way, the ENTRUSTING person empowers those upon whom they rely.<br />&nbsp;<br />Some individuals entrusted with such unfamiliar and important tasks may initially wish for more explicit directions and advice. Nonetheless, ENTRUSTING people are very good at bringing out the best, particularly the creativity in others. In most cases, they simply expect everyone around them to help them with their tasks. They count on the fact that the group is composed of talented people.<br />&nbsp;<br />ENTRUSTING achievers engage in ""leadership by expectations."" People who prefer the ENTRUSTING style are less concerned than individuals who rely upon the SOCIAL style about selecting a helper with just the right experience, knowledge, or contacts for a particular task. Their confidence stems from their belief that people will reach within themselves to live up to the entrusting person's flattering expectations, and they are rarely disappointed. Consequently, those counted on by the ENTRUSTING individual usually deliver more than even they thought they could."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "This task emphasizes teamwork and encourages people who prefer COLLABORATIVE behavior. Consequently, it calls for individuals who favor the COLLABORATIVE Achieving Style and enjoy working with others in a team format.<br />&nbsp;<br />People who prefer COLLABORATIVE behavior experience an added surge of enthusiasm, creativity, and dedication from doing things with others. They like the camaraderie of working with others and feel devoted to their team and its goals, as well as to the task. Thus, this task would suit them well.<br />&nbsp;<br />This task calls for all members of the team to do their portion of the work, but also allows all members to receive their fair share of the prize. If the team does not succeed, COLLABORATIVE achievers engaged in the task accept their proper measure of responsibility for the failure. This task requires people who can work effectively on team projects and develop a strong sense of teamwork. This emphasis on collaboration is central to the culture surrounding the task."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "This task requires individuals who prefer the CONTRIBUTORY Achieving Style and like to work behind the scenes to help others accomplish their tasks. The task calls for behavior that allows individuals to help others with significant parts of their role (i.e., their role tasks) without requiring public recognition.<br />&nbsp;<br />At the same time, CONTRIBUTORY achievers understand that their contribution has made a difference to the success of other individuals and the task. Individuals who prefer CONTRIBUTORY strategies see themselves as partners in others' tasks, but they are always aware that the major credit belongs to the other person/group. This style is very effective for individuals who are involved in staff and support functions. Moreover, the culture surrounding the task rewards CONTRIBUTORY behavior."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "This task requires individuals who prefer the VICARIOUS Achieving Style. These individuals derive a genuine sense of accomplishment when others with whom they identify succeed. They are similar to the loyal fans of professional sports teams, rejoicing in their team's success and despairing at its losses.<br />&nbsp;<br />Individuals who are good mentors, offering encouragement and guidance to others would do well in this task. VICARIOUS achievers willingly support others with reassurance, advice, and praise, but do not necessarily expect or need to participate directly in the other individual's role tasks or success. Consequently, VICARIOUS achievers bring special talents to this task. Their sense of pride in the success of others is sufficient require. They do not need to take credit for the accomplishments of others whom they have encouraged or whose success they have facilitated.<br />&nbsp;<br />This is an appropriate task for VICARIOUS achievers, who feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to a direct achievement of their own. This task requires individuals who can offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result. This task calls for the quiet contributions of VICARIOUS achievers, who support and encourage younger and newer members of the group."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	UnusedASSETTask = temp
end function

function UnusedASSETPos(index)
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "This position requires individuals who prefer the INTRINSIC Achieving Style, that is, people who are very self-motivated with exceedingly high standards of performance for themselves. To be carried out effectively, this position needs people who want to excel in whatever they do, without concern for any external reward. In other words, this position needs individuals who select and perform tasks for the INTRINSIC satisfaction of engaging in a challenging task and doing it well.<br />&nbsp;<br />This position also calls for individuals who judge their performance against an internal standard of excellence, that is, against their own previous performance and their own sense of perfection. This position is well served by people who are self-reliant, who want to reach outstanding levels of performance, and who do not wait for others to help them.<br />&nbsp;<br />In addition, this position requires individuals who enjoy the sense of autonomy that comes from not having to rely on others. The culture surrounding this position encourages individuals who derive a sense of intellectual and creative freedom from being in control of themselves, their tasks, and the means to perform those tasks. It needs people who look to themselves for the resources to perform any given assignment. Individuals who feel they know what needs to be done and can articulate this vision for others do well in this position."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "This position requires individuals who use the COMPETITIVE Achieving Style, that is, people who derive satisfaction from performing a task better than anyone else. The culture surrounding this position emphasizes competition and winning. It requires competitive individuals who compare their performance against an external standard of comparison, that is, the performance of relevant others.<br />&nbsp;<br />This position is well served by people who get a real thrill from winning and being the best at what they do. Individuals who are less driven by personal standards of exquisite perfection than by comparisons with the performance of relevant others and their ambitions for being ""Number One"" would do well in this position."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "This position requires individuals who prefer the POWER Achieving Style, that is, people who like being in charge of other people, situations, resources, tasks, and decisions. It is best served by people who like to be in leadership positions and are less interested in being followers.<br />&nbsp;<br />This position is well served by POWER achievers, who take satisfaction from bringing order out of chaos. People who can keep the position on target in a systematic, orderly way ordinarily do well in this role. In fact, this position prefers people who take responsibility for things, even though they may assign or delegate parts of the task to others. Nonetheless, they specify what the end result should look like.<br />&nbsp;<br />POWER achievers who like to coordinate and organize people and events do well in this position. The culture encourages people who can commandeer resources and delegate parts of the task to others, but keep a close eye on how things they have delegated are being handled."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "This position needs and requires individuals who prefer the PERSONAL Achieving Style. PERSONAL achievers use everything about themselves -- their personality, intelligence, wit, humor, family background, and previous achievements -- as instruments for further success. These individuals rely on their PERSONAL attributes and achievements to attract others to help them accomplish their tasks. They are very persuasive.<br />&nbsp;<br />This position is suited to PERSONAL individuals, who tend to be compelling public speakers and who can convince others to help them accomplish their tasks relating to their position. People who know how to use dramatic action, particularly counterintuitive -- or unexpected -- gestures and symbolism to convey the core meaning and significance of their vision are well-respected in this position. Such counterintuitive action is usually effective because it takes supporters and opponents, alike, by surprise, captivating the intended audience's imagination and inspiring the intended targets to support the PERSONAL individual's vision.<br />&nbsp;<br />This position calls for people who have a highly-developed sense of timing and know how to use ritual, costume, even drama and pageantry, to communicate their message to potential supporters. People with strong PERSONAL skills make excellent negotiators and mediators, and this position requires individuals who display these skills."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "This position needs individuals who prefer the SOCIAL Achieving Style, that is, people who demonstrate strong ""networking,"" as well as other social and political skills. It appreciates people who keep in touch with a wide network of colleagues and friends and who are comfortable putting their ""contacts"" in touch with one another. When they need to accomplish a task, people who are skilled in the SOCIAL style select specific individuals whose special knowledge, skills, background, experience, or contacts are very relevant to the task at hand.<br />&nbsp;<br />This position requires members who know how to do things through other people/groups and who recognize the connections between appropriate people and specific tasks. It respects individuals who keep good mental notes about the special talents, knowledge, and contacts of their associates and begin to link the most appropriate persons to specific tasks. This position suits people who readily use their strong political and networking skills.<br />&nbsp;<br />SOCIAL achievers keep in touch with large networks of people, who feel remembered, liked, and ready to help. They put associates who need assistance in touch with just the right helper. The position calls for people who eagerly call, email, or even ""tweet"" associates for help instead of using a database or library to find the information for themselves. The position would be well suited to people who prefer the SOCIAL Achieving Style, their network is their database."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "This position requires individuals who are comfortable using the ENTRUSTING Achieving Style and know how to make others feel that they are counted on for important assignments. People who are skilled at ENTRUSTING behavior entrust important goals and tasks to others. They do so with the belief that those whom they have selected can accomplish the task as well as, or even better than, they can. They feel confident about their choices even though the selected individual may have no particularly relevant knowledge, skill, or experience in that area.<br />&nbsp;<br />The position requires people who put their confidence in others, making them feel they can do an important task even though they have never previously done anything similar. ENTRUSTING achievers empower and inspire others to try new things, and that is part of this position's culture. Moreover, when ENTRUSTING individuals hand over a task to an associate, they generally expect that person to come through with minimal supervision. In this way, the ENTRUSTING person empowers those upon whom they rely.<br />&nbsp;<br />Some individuals entrusted with such unfamiliar and important tasks may quietly wish for more explicit directions and advice. Nonetheless, ENTRUSTING people are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help them with their tasks. They count on the fact that the organization has vetted all of its members, so they can count on any member.<br />&nbsp;<br />ENTRUSTING achievers engage in ""leadership by expectations."" People who prefer the ENTRUSTING style are less concerned than individuals who rely upon the SOCIAL style about selecting a helper with just the right experience, knowledge, or contacts for a particular task. Their confidence stems from their belief that people will reach within themselves to live up to the entrusting person's flattering expectations, and they are rarely disappointed. This role needs individuals to deliver more than even they thought they could."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "This position calls for teamwork and encourages people who prefer COLLABORATIVE behavior. Consequently, it needs and requires individuals who favor the COLLABORATIVE Achieving Style and enjoy working with others in a team format.<br />&nbsp;<br />People who prefer COLLABORATIVE behavior experience an added surge of enthusiasm, creativity, and dedication from doing things with others. They like the camaraderie of working with others and feel devoted to their team and its goals, as well as to the position. Those people would suit this position.<br />&nbsp;<br />COLLABORATIVE achievers expect all members of the team to do their portion of the work, but also expect all members will receive their fair share of the prize. If the team does not succeed, COLLABORATIVE achievers accept their proper measure of responsibility for the failure. Using this style enables all the participants to work more effectively on team projects and to develop a better sense of teamwork. This emphasis on collaboration is central to the culture surrounding this position."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "This position needs individuals who prefer the CONTRIBUTORY Achieving Style and prefer to work behind the scenes to help others accomplish their tasks. The position encourages behavior that allows individuals to help others with significant parts of their role (i.e., their role tasks) without requiring public recognition.<br />&nbsp;<br />At the same time, CONTRIBUTORY achievers understand that their contribution has made a difference to the success of other individuals. Individuals who prefer CONTRIBUTORY strategies see themselves as partners in others' tasks, but they are always aware that the major credit belongs to the other person/group. This style is very effective for individuals who are involved in staff and support functions. Moreover, the culture surrounding this position needs CONTRIBUTORY behavior in these positions."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "This position needs individuals who prefer the VICARIOUS Achieving Style. These individuals derive a genuine sense of accomplishment when the person(s) or the role(s) with whom they identify succeed. They are similar to the loyal fans of professional sports teams, rejoicing in their team's success and despairing at its losses.<br />&nbsp;<br />Individuals who prefer the VICARIOUS Achieving Style are good mentors, offering encouragement and guidance to others. VICARIOUS achievers willingly support others with reassurance, advice, and praise, but do not necessarily expect or need to participate directly in the other individual's tasks or success. Their sense of pride in the success of others is sufficient require. They do not need to take credit for the accomplishments of others whom they have encouraged or whose success they have facilitated.<br />&nbsp;<br />VICARIOUS achievers feel very comfortable being spectators or supporters of others who are the main achievers, rather than engaging in action that leads to a direct achievement of their own. They offer sound wisdom and counsel to others and feel satisfied when that advice produces a successful result."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	UnusedASSETPos = temp
end function

function UnusedASI360(index)
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "People who use the Intrinsic style tend to be self-motivated. They do not wait for others to help them. They look within themselves both for motivation and for standards of excellence. Even when others assure them that their performance is good enough, they often are dissatisfied, particularly if they do not feel they have given it their best shot. They enjoy the sense of autonomy that comes from not having to rely on others. Being in control of themselves and how they do the task affords them a sense of intellectual and creative freedom. They look within themselves for the resources to perform any given task. Tasks that represent a real challenge interest them regardless of whether or not they will receive any external reward. Doing a task, particularly a challenging one, well is reward enough for them. They feel they know what needs to be done, and they usually can articulate this vision for others."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "People who use the Competitive style derive satisfaction from performing a task better than anyone else. They get an enormous thrill from winning. When they don't come in ahead of the pack, they are disappointed, but not discouraged. Competition motivates them to persist at a task until they succeed. People who use this style are less driven by internal standards of exquisite perfection than by comparisons with the performance of others. They judge themselves by more external and less personal standards."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "People who prefer the Power style like to be in charge of everything: the agenda, the task, events, people and resources. They like to be in leadership positions and have little interest in being followers. They feel very comfortable taking control. They coordinate and organize people and events. Most of the time, they understand and act upon the need for delegating tasks to others. When they do delegate, however, they tend to continue to monitor the activity very closely. People who use this style are good at commandeering the resources."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "People who prefer the Personal style tend to rely on themselves, using their personality, intelligence wit, humor, family background and previous achievements as instruments for new success. They are good public speakers and usually can convince others to help in their task. They have a flair for dramatic gestures and symbolism, selecting just the right symbol to convey the core meaning and importance of their task. Their knack for taking counter-intuitive, or unexpected, actions takes supporters and opponents, alike, by surprise. This behavior often captivates their audience's imagination, as well. They have a highly-developed sense of timing and know how to use ritual and costume to communicate their message. They are very persuasive and use well-honed negotiating skills to resolve conflicts."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "People who prefer the Social style accomplish things by seeking the help of other people whose special skills or background are relevant to the task at hand. They like to do things through other people, and they quickly recognize the connections between people and tasks. They keep good mental notes about the specific talents, knowledge and contacts of their associates and easily link them to appropriate tasks. People who use this style have strong political and networking skills, which they call upon comfortably. They keep in touch with a large network of people, who feel remembered, liked and ready to help. They put associates who need assistance in touch with just the right helper. They are more likely to pick up the telephone and call someone for information than to go to the library or database to dig it out for themselves. Their network is their database."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "People who prefer the Entrusting style know how to make other people feel that they are counting on them. They entrust their goals and tasks to others with the belief that others can accomplish the task as well as, or even better than, they could. Entrusting achievers/leaders inspire others to try new things. When they give a task to an associate, they generally expect that person to come through with minimal supervision. Their entrusting style usually has the effect of empowering those on whom they rely, although, at the outset, some people may quietly wish for more explicit directions and advice. Nonetheless, they are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help with their tasks. In fact, they tend to use leadership through expectation. People who use this style are less concerned than the social achiever/leader about selecting just the right person for a specific task, because they simply believe that people will reach within themselves to live up to their flattering expectations."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "People who favor the Collaborative style prefer to work at a task with others, from a single collaborator to a team. Faced with a task, their first response is to call on one or several others to participate in the project. They feel an added surge of enthusiasm and creativity when they do things with others. Working in isolation rarely turns them on, and they ordinarily try to avoid it. They like the camaraderie of working with others and feel devoted to the group and its goals. They are willing to do their portion of the work, but they also expect to receive their fair share of the prize. If the team does not succeed, they accept their proper measure of responsibility. They know how to promote a sense of teamwork."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "People who favor the Contributory style prefer to work behind the scenes to help others accomplish their tasks. They take satisfaction from doing their part well so that the other person or group is successful. They know that their contribution has made a difference to the other party's success, and this gives them a satisfying sense of accomplishment. They see themselves as partners in the other persons' task, but they also understand that the major accomplishment belongs to the other person. They are pleased to participate in important undertakings and often volunteer to help others whose goals they respect."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "People who prefer the Vicarious style derive a real sense of accomplishment when the people with whom they identify succeed. They know how to be good mentors, offering encouragement and guidance to others. They are happy to support other individuals and groups with reassurance, direction and praise, but they do not get into the act themselves. They feel very comfortable as spectators or supporters of someone else who is the main achiever, rather than as direct participants in the task. Their sense of pride in the success of others is sufficient reward; they do not need to take credit for the accomplishments of others whom they have encouraged."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	UnusedASI360 = temp
end function

function UnusedAspASI360(index)
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "People who use the Intrinsic style tend to be self-motivated. They do not wait for others to help them. They look within themselves both for motivation and for standards of excellence. Even when others assure them that their performance is good enough, they often are dissatisfied, particularly if they do not feel they have given it their best shot. They enjoy the sense of autonomy that comes from not having to rely on others. Being in control of themselves and how they do the task affords them a sense of intellectual and creative freedom. They look within themselves for the resources to perform any given task. Tasks that represent a real challenge interest them regardless of whether or not they will receive any external reward. Doing a task, particularly a challenging one, well is reward enough for them. They feel they know what needs to be done, and they usually can articulate this vision for others."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength1.gif'>" end if
		case "2"'Competitive
			temp = "People who use the Competitive style derive satisfaction from performing a task better than anyone else. They get an enormous thrill from winning. When they don't come in ahead of the pack, they are disappointed, but not discouraged. Competition motivates them to persist at a task until they succeed. People who use this style are less driven by internal standards of exquisite perfection than by comparisons with the performance of others. They judge themselves by more external and less personal standards."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength2.gif'>" end if
		case "3"'Power
			temp = "People who prefer the Power Style like to be in charge of everything: the agenda, the task, events, people and resources. They like to be in leadership positions and have little interest in being followers. They feel very comfortable taking control. They coordinate and organize people and events. Most of the time, they understand and act upon the need for delegating tasks to others. When they do delegate, however, they tend to continue to monitor the activity very closely. People who use this style are good at commandeering the resources."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength3.gif'>" end if
		case "4"'Personal"
			temp = "People who prefer the Personal style tend to rely on themselves, using their personality, intelligence wit, humor, family background and previous achievements as instruments for new success. They are good public speakers and usually can convince others to help in their task. They have a flair for dramatic gestures and symbolism, selecting just the right symbol to convey the core meaning and importance of their task. Their knack for taking counter-intuitive, or unexpected, actions takes supporters and opponents, alike, by surprise. This behavior often captivates their audience's imagination, as well. They have a highly-developed sense of timing and know how to use ritual and costume to communicate their message. They are very persuasive and use well-honed negotiating skills to resolve conflicts."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength4.gif'>" end if
		case "5"'Social
			temp = "People who prefer the Social style accomplish things by seeking the help of other people whose special skills or background are relevant to the task at hand. They like to do things through other people, and they quickly recognize the connections between people and tasks. They keep good mental notes about the specific talents, knowledge and contacts of their associates and easily link them to appropriate tasks. People who use this style have strong political and networking skills, which they call upon comfortably. They keep in touch with a large network of people, who feel remembered, liked and ready to help. They put associates who need assistance in touch with just the right helper. They are more likely to pick up the telephone and call someone for information than to go to the library or database to dig it out for themselves. Their network is their database."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength5.gif'>" end if
		case "6"'Entrusting
			temp = "People who prefer the Entrusting style know how to make other people feel that they are counting on them. They entrust their goals and tasks to others with the belief that others can accomplish the task as well as, or even better than, they could. Entrusting achievers/leaders inspire others to try new things. When they give a task to an associate, they generally expect that person to come through with minimal supervision. Their entrusting style usually has the effect of empowering those on whom they rely, although, at the outset, some people may quietly wish for more explicit directions and advice. Nonetheless, they are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help with their tasks. In fact, they tend to use leadership through expectation. People who use this style are less concerned than the social achiever/leader about selecting just the right person for a specific task, because they simply believe that people will reach within themselves to live up to their flattering expectations."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength6.gif'>" end if
		case "7"'Collaborative
			temp = "People who favor the Collaborative style prefer to work at a task with others, from a single collaborator to a team. Faced with a task, their first response is to call on one or several others to participate in the project. They feel an added surge of enthusiasm and creativity when they do things with others. Working in isolation rarely turns them on, and they ordinarily try to avoid it. They like the camaraderie of working with others and feel devoted to the group and its goals. They are willing to do their portion of the work, but they also expect to receive their fair share of the prize. If the team does not succeed, they accept their proper measure of responsibility. They know how to promote a sense of teamwork."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength7.gif'>" end if
		case "8"'Contributory
			temp = "People who favor the Contributory style prefer to work behind the scenes to help others accomplish their tasks. They take satisfaction from doing their part well so that the other person or group is successful. They know that their contribution has made a difference to the other party's success, and this gives them a satisfying sense of accomplishment. They see themselves as partners in the other person's task, but they also understand that the major accomplishment belongs to the other person. They are pleased to participate in important undertakings and often volunteer to help others whose goals they respect."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength8.gif'>" end if
		case "9"'Vicarious
			temp = "People who prefer the Vicarious style derive a real sense of accomplishment when the people with whom they identify succeed. They know how to be good mentors, offering encouragement and guidance to others. They are happy to support other individuals and groups with reassurance, direction and praise, but they do not get into the act themselves. They feel very comfortable as spectators or supporters of someone else who is the main achiever, rather than as direct participants in the task. Their sense of pride in the success of others is sufficient reward; they do not need to take credit for the accomplishments of others whom they have encouraged."
'			if session("language") <> "usa" then temp = imgOpen & "/results_oasi_strength9.gif'>" end if
	end select
	UnusedAspASI360 = temp
end function

'	Response.Write("session('language')=" & session("language") )

if task = "pdf" then
	htmlStart = "<html><head><meta http-equiv='Content-Type' content='text/html; charset=utf-8'/><style>"
	htmlStart = htmlStart & "</style></head><body>"
	htmlEnd = "</body></html>"
	printedPrepText = "<p><strong>" & prepText & "</strong><br>" & gcText & "<br>" & dateText & "</p>"
	formatCenterBegin = "<div style='text-align:center; width:100%'>"
	formatCenterEnd = "</div>"
	formatPageBreak = "<div style='page-break-before:always;'></div>"
	uniqueKey = epochTimeStamp
	'	response.Write("Exported to: ")
	resultFile = Server.MapPath("\") & "\classes\dompdf\output\output_" & ID & "_" & uniqueKey & ".html"
	'response.Write(resultFile)
	dim fs,f
	set fs=Server.CreateObject("Scripting.FileSystemObject")
	set f=fs.CreateTextFile(resultFile,true)
	f.write(htmlStart & formatCenterBegin & block0Data & block1Data & printedPrepText & formatCenterEnd & formatPageBreak & formatCenterBegin & block2Data2 & formatCenterEnd & formatPageBreak & block4Data & formatPageBreak & block5Data & formatPageBreak & block6Data &  formatCenterBegin & closeText & formatCenterEnd & htmlEnd)
	f.close
	set f=nothing
	set fs=nothing
end if
%>
