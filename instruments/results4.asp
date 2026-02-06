<%
	Response.Buffer = false

'	This page is created as an A-variable which allows these functions:
'	1)	Page create through the autoCreate server scheduled task:
'		(page data assembled and emailed automatically)
'	2)	Page viewed by administrator:
'		(page data assembled and displayed with search and email options)
'	3)	Page emailed by administrator:
'		(page data assembled, extra text added, emailed and then display page with status message and search and email options)

'required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"
	Session.CodePage = 65001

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
	pdf = Request.QueryString("pdf")
	emailFlag = Request.QueryString("emailFlag")
	if pdf = true then
		h4PrintedFix = " h4PrintedFix "
	end if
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
<!--#include virtual='/ssi/language.asp'-->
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

'	misc page variables and other settings
dim responsiveUpdate, epochTimeStamp
responsiveUpdate = 1

'if (request.QueryString("uniqueKey") = "" OR isNull(request.QueryString("uniqueKey"))) then
''	uniqueKey = generateRandomString(32, 32)
	'uniqueKey = date2epoch(Now())
'else
''	uniqueKey = request.QueryString("uniqueKey")
'end if


session("asiAllowed") = False
session("oasiAllowed") = False
session("aspAsiAllowed") = False
session("aspOasiAllowed") = False
session("asi360Allowed") = False
session("aspAsi360Allowed") = False
session("assessmentAccess") = False


%>

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/display_style_scores3.asp'-->

<!--#include virtual='/ssi/graph.asp'-->
<%
'	+++++	Define page vars

	iFrameDelayedLoad = true

'	These vars are needed
'	session("invLastName")
'	session("asiID")
'	session("resultsAccess") must = true

	'Response.ExpiresAbsolute = Now() - 1
	'Response.Expires = 0
	'Response.CacheControl = "no-cache"

	set rsDB = Server.CreateObject("ADODB.Recordset")

'	+++++	Common html blocks
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"

'	put style name and score together ex. Intrinsic (4.5)
	function StyleScore(index)
		if isNumeric(scores(1,index)) then
			StyleScore = scores(0,index) & "&nbsp;&nbsp;(" & formatNumber(scores(1,index),1) & ")"'Add .0 to integer scores ex. 4 = 4.0
'			setUp = setUp & "<tr><td width='10'>" & imgOpen & "/results_heading" & scores(3,index) & imgClose & "</td>" & chr(10)
			setUp = setUp & languageGetText(23, "results_heading" & scores(3,index), activeLanguage) & "</strong>" & chr(10)
			StyleScore = setUp & formatNumber(scores(1,index),1) &  chr(10)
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
		SQL = "SELECT contact.firstName, contact.lastName, contact.groupCode, contact.lblDate, contact.lblVersion, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, userInfo.pdfToken, demog.sex FROM (instruments.contact INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID) INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE contact.ID=" & ID & " AND contact.lastName= N'" & ProtectSQL(lastNameSQ) & "'"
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
					SQL = "SELECT composites.title AS firstName, composites.comCount, composites.buildText AS lastName, composites.groupCode, composites.dateAdded AS lblDate, composites.lblVersion, composites.style1, composites.style2, composites.style3, composites.style4, composites.style5, composites.style6, composites.style7, composites.style8, composites.style9, composites.cMean, stanDev.* FROM composites.composites INNER JOIN composites.stanDev ON composites.compositeID=stanDev.compositeID WHERE composites.compositeID=" & ID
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
		lastNameSan=Replace(lastName, "'", "") 'handle escaped URL single quotes
		groupCode = rsDB("groupCode")
		lblDate = FormatDateTime((rsDB("lblDate")), vbShortDate )
		lblVersion = rsDB("lblVersion")
		token = rsDB("pdfToken")

		dim checkToken
		checkToken = Left(token,7)
		if checkToken = "queued_" then Response.Cookies("routineState" & token) = "0"

		if (token = "" OR isNull(token)) then
			'token = generateRandomString(32, 32)
			Response.Cookies("routineState" & token) = "0"
		else
			Response.Cookies("routineState" & token) = "100%"
		end if

		call getScores() ' ssi/display_style_scores.asp

		select case lblVersion
			case "13EM","13EF" '360
				iImage = "../images/lbl_360.gif"
			case "13AEM","13AEF" 'A-360
				iImage = "../images/lbl_A-ASI_360.png"
			case "13R" 'asi
				iImage = "../images/lbl_asi.gif"
			case "13O" 'oasi
				iImage = "../images/lbl_oasi.gif"
			case "13AR" 'A-asi
				iImage = "../images/lbl_A-ASI.png"
			case "13AO" 'A-oasi
				iImage = "../images/lbl_A-OASI.png"
		end select

		select case lblVersion
			case "13R"
				'lblVersionText = "Individual Inventory (L-BL ASI)"
				lblVersionText = "Individual L-BL Achieving Styles Inventory (ASI)"
				graphColor = application("graphColorDefault")
				if rsDB("sex") = 1 then graphColor = application("graphColorAsiM")
				if rsDB("sex") = 2 then graphColor = application("graphColorAsiF")

			case "13O"
				'lblVersionText = "Organizational Inventory (L-BL OASI)"
				lblVersionText = "Organizational L-BL Achieving Styles Inventory (OASI)"
				graphColor = application("graphColorDefault")
				if rsDB("sex") = 1 then graphColor = application("graphColorOasiM")
				if rsDB("sex") = 2 then graphColor = application("graphColorOasiF")

			case "13AR"
				'lblVersionText = "Aspirational Individual Inventory (L-BL A-ASI)"
				lblVersionText = "Aspirational Individual L-BL Achieving Styles Inventory (A-ASI)"
				graphColor = application("graphColorDefault")
				if rsDB("sex") = 1 then graphColor = application("graphColorAsiM")
				if rsDB("sex") = 2 then graphColor = application("graphColorAsiF")

			case "13AO"
				'lblVersionText = "Aspirational Organizational Inventory (L-BL A-OASI)"
				lblVersionText = "Aspirational Organizational L-BL Achieving Styles Inventory (A-OASI)"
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

				rCount = CInt(rsDB("rCount")) ' count(demog.ID) AS rCount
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
		imagePath = createPolarGraphImgTag3(graphColor,graphColor,brushStyle,"large","",activeLanguage)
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
			stylesPreface = languageGetText(23, "stylesPreface_13R", activeLanguage)
			dominantText = languageGetText(18, "dominant13R", activeLanguage)
			snapshotTitle = languageGetText(18, "snapshotTitle", activeLanguage)
			bulletPreface = ""
			frequentText = languageGetText(19, "frequentTexts", activeLanguage) & ":"
			if theSplit = 1 then frequentText = languageGetText(19, "frequentText", activeLanguage) & ":"
			feedbackPageID = 19
			feedbackLbl = "Results"
			limitText = languageGetText(19, "limitText", activeLanguage) & ":"
			discripText = languageGetText(19, "discripText", activeLanguage) & ":"
			closeText = "<p class='text-left;'>" & languageGetText(23, "results_asi_ctext", activeLanguage) & "</p>"
			closeText = closeText & "<div class='text-center'><p>If you have any questions, please feel free to contact us."
			closeText = closeText & "<br><strong>" &  Application("companyName") & "</strong>"& vbCrLf
			closeText = closeText & "<br>" &  Application("phoneNum") & vbCrLf
		'	closeText = closeText & "<br>Fax: " &  Application("faxNum") & vbCrLf
			closeText = closeText & "<br>" &  Application("mainEmail") & vbCrLf
			closeText = closeText & "<br>www.ConnectiveLeadership.com" & vbCrLf
			closeText = closeText & "<p>&#169; " & Year(now) & " Jean Lipman-Blumen | All rights reserved</div>" & vbCrLf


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
			dominantText = languageGetText(18, "dominant13O", activeLanguage)
			stylesPreface = languageGetText(23, "stylesPreface_13O", activeLanguage)
			snapshotTitle = languageGetText(18, "snapshotTitle", activeLanguage)
			bulletPreface = languageGetText(18, "bulletPreface13O", activeLanguage)
			frequentText = languageGetText(19, "frequentTexts", activeLanguage) & ":"
			if theSplit = 1 then frequentText = languageGetText(19, "frequentText", activeLanguage) & ":"
			feedbackPageID = 19
			feedbackLbl = "Results"
			limitText = languageGetText(19, "limitText", activeLanguage) & ":"
			discripText = languageGetText(19, "discripText", activeLanguage) & ":"
			closeText = "<p class='text-left;'>" & languageGetText(23, "results_oasi_ctext", activeLanguage) & "</p>"
			closeText = closeText & "<div class='text-center'><p>If you have any questions, please feel free to contact us."
			closeText = closeText & "<br><strong>" &  Application("companyName") & "</strong>"& vbCrLf
			closeText = closeText & "<br>Tel.: " &  Application("phoneNum") & vbCrLf
			closeText = closeText & "<br>Fax: " &  Application("faxNum") & vbCrLf
			closeText = closeText & "<br>Email: " &  Application("mainEmail") & vbCrLf
			closeText = closeText & "<br>Web: www." &  Application("vanityDomainName") & vbCrLf
			closeText = closeText & "<p>&#169; " & Year(now) & " Jean Lipman-Blumen | All rights reserved</div>" & vbCrLf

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
			dominantText = languageGetText(18, "dominant13AR", activeLanguage)
			stylesPreface = languageGetText(23, "stylesPreface_13R", activeLanguage)
			snapshotTitle = languageGetText(18, "snapshotTitle", activeLanguage)
			bulletPreface = ""
			frequentText = "The following styles are the ones you aspire to use most frequently:"
			if theSplit = 1 then frequentText = "The following style is the ones you aspire to use most frequently:"
			feedbackPageID = 19
			feedbackLbl = "Results"
			limitText = "Although the styles that you aspire to use most frequently are very useful and important, you should be aware that they have potential limitations. This is particularly the case when individuals rely upon them to the exclusion of other styles:"
			discripText = "The following styles are the ones you aspire to use less frequently. Individuals who use these styles gain certain benefits that you would be foregoing unnecessarily:"
			closeText = "<p class='text-left;'>" & languageGetText(23, "results_a-asi_ctext", activeLanguage) & "</p>"
			closeText = closeText & "<div class='text-center'><p>If you have any questions, please feel free to contact us."
			closeText = closeText & "<br><strong>" &  Application("companyName") & "</strong>"& vbCrLf
			closeText = closeText & "<br>Tel.: " &  Application("phoneNum") & vbCrLf
			closeText = closeText & "<br>Fax: " &  Application("faxNum") & vbCrLf
			closeText = closeText & "<br>Email: " &  Application("mainEmail") & vbCrLf
			closeText = closeText & "<br>Web: www." &  Application("vanityDomainName") & vbCrLf
			closeText = closeText & "<p>&#169; " & Year(now) & " Jean Lipman-Blumen | All rights reserved</div>" & vbCrLf

		case "13AO"
			ASI = false
			OASI = false
			ASPASI = false
			ASPOASI = trueASSET = false
			TASKASSET = false
			POSASSET = false
			ASI360 = false
			AspASI360 = false
			dominantText = languageGetText(18, "dominant13AO", activeLanguage)
			stylesPreface = languageGetText(23, "stylesPreface_13AO", activeLanguage)
			snapshotTitle = languageGetText(18, "snapshotTitle", activeLanguage)
			bulletPreface = languageGetText(18, "bulletPreface13AO", activeLanguage)
			frequentText = "The following styles are the ones that you desire the group/organization to reward most frequently:"
			if theSplit = 1 then frequentText = "The following style is the one that you desire the group/organization to reward most frequently:"
			feedbackPageID = 19
			feedbackLbl = "Results"
			limitText = "Although the styles that you desire the group/organization to reward most frequently are very useful and important, be aware that they have the following potential limitations. This is particularly the case when groups/organizations reward those styles to the exclusion of other styles:"
			discripText = "The following styles are the ones that you desire the group/organization to reward less frequently. Groups/organizations which reward these styles gain certain benefits that this group/organization may be foregoing unnecessarily:"
			closeText = "<p class='text-left;'>" & languageGetText(23, "results_a-oasi_ctext", activeLanguage) & "</p>"
			closeText = closeText & "<div class='text-center'><p>If you have any questions, please feel free to contact us."
			closeText = closeText & "<br><strong>" &  Application("companyName") & "</strong>"& vbCrLf
			closeText = closeText & "<br>Tel.: " &  Application("phoneNum") & vbCrLf
			closeText = closeText & "<br>Fax: " &  Application("faxNum") & vbCrLf
			closeText = closeText & "<br>Email: " &  Application("mainEmail") & vbCrLf
			closeText = closeText & "<br>Web: www." &  Application("vanityDomainName") & vbCrLf
			closeText = closeText & "<p>&#169; " & Year(now) & " Jean Lipman-Blumen | All rights reserved</div>" & vbCrLf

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
'''<Begin comment out sections until ASSET text paragraphs have been revised  -MC 2013-20-02 >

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
'''<Begin comment out sections until ASSET text paragraphs have been revised  -MC 2013-20-02 >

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
	closeText = closeText & "<br>Web: www." &  Application("vanityDomainName") & vbCrLf
	closeText = closeText & "<p>&#169; 2013 Jean Lipman-Blumen | All rights reserved</center>" & vbCrLf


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
	closeText = closeText & "<br>Web: www." &  Application("vanityDomainName") & vbCrLf
	closeText = closeText & "<p>&#169; 2013 Jean Lipman-Blumen | All rights reserved</center>" & vbCrLf


		case "13C"
			ASI = false
			ASPASI = false
			ASPOASI = false
			frequentText = "Database composite:<br>The following styles are the ones that the group tends to reward most frequently:"
			if theSplit = 1 then frequentText = "Database composite:<br>The following style is the one that the group tends to reward most frequently:"
			limitText = "Database composite:<br>Although the styles that the group rewards most frequently are very useful and important, be aware that they have the following potential limitations. This is particularly the case when groups reward those styles to the exclusion of other styles:"
			discripText = "Database composite:<br>The following styles are the ones the group tends to reward less frequently. Groups which reward these styles gain certain benefits that this group may be foregoing unnecessarily:"
			closeText = "Database composite:<br>As you consider the group composite's unique Achieving Styles Profile, please remember that rewarding other Achieving Styles may offer the group a more complete repertoire of behaviors. A more complete repertoire of behaviors will be extremely useful in a dynamic, global environment."

		case else
			response.redirect("../messages.asp?msgCode=5") ' &task=logout

	end select

	prepText = "&nbsp;"
	dateText = "&nbsp;"
	if isDate(lblDate) then dateText = "Date:&nbsp;" & lblDate

	gcText = "Group: " & groupCode & ", ID: " & ID & ", " & lblVersionText
	if compResults then gcText = "Group " & groupCode & " " & lblVersionText & " : " & rCount & " records"
	if passLevel = "assetResults" then gcText = "Group " & groupCode & " " & lblVersionText & "<br>ID# " & ID & "A : " & assetTitle
	if passLevel = "dbCompResults" then gcText = "<b>" & lblVersionText & ": " & comTitle & "</b><br>" & comBuildText & "<br>Group " & groupCode & ": ID# " & ID & "C : " & comCount & " records"

	analysisText = lblVersionText & " Analysis"


	if firstName <> "" then prepText = "Prepared for " & firstName & "&nbsp;" & lastName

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

<%
printBannerFirst = "<div class='printBanner'><img src='https://assess.connectiveleadership.com/images/banner_asi.gif'></div>"
'printBanner = "<div class='printBanner' style='page-break-before:always !important;'><img src='https://assess.connectiveleadership.com/images/banner_asi.gif'></div>"
printBanner = "<pagebreak  sheet-size='letter'  />"

'	+++++++++++++++++++++++++++++
'	+++++	Create user info html
	if not personalPrivacy then
'if session("memberid")=847 then response.write "<br>id: " & id:response.end 'jwdel

		if ID = "" or not isNumeric(ID) then Response.Redirect("account.asp?msgCode=12")

		set rsDBmodal = Server.CreateObject("ADODB.RecordSet")

	'	Always set fields that cannot be edited from db
	'	SQL = "SELECT contact.*, userInfo.*, demog.* FROM (demog INNER JOIN (contact INNER JOIN userInfo ON contact.ID = userInfo.ID) ON demog.ID = contact.ID) WHERE (contact.ID = " & ID & ")"
		SQL = "SELECT contact.*, userInfo.*, demog.sex, demog.age, demog.completed_education FROM (instruments.demog INNER JOIN (instruments.contact INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID) ON demog.ID = contact.ID) WHERE contact.ID = " & ID
		rsDBmodal.Open SQL, instConn,0,1
		if rsDBmodal.BOF and rsDBmodal.EOF then ' no record found
			rsDBmodal.Close ' determine error
			set rsDBmodal = Nothing
			Response.Redirect("account.asp?msgCode=13")
		end if

	'	Contact table fields
		dateAdded = FormatDateTime((rsDBmodal("dateAdded")), vbShortDate )
		dateUpdated = FormatDateTime((rsDBmodal("dateUpdated")), vbShortDate )
		activeRecord = CBool(rsDBmodal("activeRecord"))
		personalPrivacy = CBool(rsDBmodal("personalPrivacy"))

		lblDate = FormatDateTime((rsDBmodal("lblDate")), vbShortDate )
		lblTime = FormatDateTime((rsDBmodal("lblTime")), vbLongTime )
		firstName = rsDBmodal("firstName")
		lastName = rsDBmodal("lastName")
		fullName = firstName & " " & lastName

		groupCode = rsDBmodal("groupCode")
		lblVersion = rsDBmodal("lblVersion")
		email = rsDBmodal("email")
		asiLanguage = rsDBmodal("asiLanguage") ' changed from text to code#

	'	userInfo table fields
		phoneNum = rsDBmodal("phoneNum")
		address = rsDBmodal("address")
		address2 = rsDBmodal("address2")
		city = rsDBmodal("city")
		state = rsDBmodal("state")
		zip = rsDBmodal("zip")
		country = rsDBmodal("country") ' countryCode 840=usa
		ipaddr = rsDBmodal("UserIPAddress")

		dateDeleted = rsDBmodal("dateDeleted")
		deletedByAdminID = rsDBmodal("deletedByAdminID")

		cMean = rsDBmodal("cMean")

	'	demog table fields
		sex = rsDBmodal("sex")
		age = rsDBmodal("age")
		edu = rsDBmodal("completed_education")

		rsDBmodal.close

		if personalPrivacy then ' group leader not allowed access to this page
			if not session("passAccess") then
				rsDBmodal.Close ' determine error
				set rsDBmodal = Nothing
				Response.Redirect("account.asp?msgCode=14")
			end if
		end if
	end if



%>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8"/>
<!--#include virtual='/ssi/responsive/head3.asp'-->
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">
<!-- Return to Top -->
<a href="javascript:" id="return-to-top" class="hidden-print"><i class="icon-chevron-up"></i></a>


<!-- ICON NEEDS FONT AWESOME FOR CHEVRON UP ICON -->
<link href="//netdna.bootstrapcdn.com/font-awesome/3.2.1/css/font-awesome.css" rel="stylesheet">

<link href="https://fonts.googleapis.com/css?family=Orbitron:400,500,700,900" rel="stylesheet">

<script src="https://ajax.aspnetcdn.com/ajax/jquery.validate/1.15.0/jquery.validate.js"></script>
<script src="/Scripts/jQuery.Cookie/js.cookie.js"></script>
<script src="/Scripts/jquery.binarytransport.js"></script>

<link href="../Scripts/lity/lity.css" rel="stylesheet">
<script src="../Scripts/lity/lity.min.js"></script>

<script src="/Scripts/bootstrap-notify/bootstrap-notify.min.js"></script>
<link href="../Scripts/bootstrap-notify/animate.css" rel="stylesheet">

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
<style type="text/css">
	.btn-primary{
    -webkit-transition: all 0.5s ease;
    -moz-transition: all 0.5s ease;
    -o-transition: all 0.5s ease;
    transition: all 0.5s ease;
	}

#return-to-top{
	z-index: 1000;
	}

.se-pre-con {
	position: fixed;
	left: 0px;
	top: 0px;
	width: 100%;
	height: 100%;
	z-index: 9999;
	background: rgba(255,255,255,1.0);
/*	background: url(/images/loader-64x/ellipsis.svg) center no-repeat rgba(255,255,255,0.5);*/
}
.token-label{
	max-width: 350px !important;
}

.tokenfield .token{
	color: #333 !important;
}


</style>


</head>

<body>
<!-- Prepare to display results  -->
<%
'response.write("token: " & token)
%>
<% showBsBanner = "1" %>
<!--#include virtual='/ssi/responsive/banner3.asp'-->
<div class="modal fade" id="userInfo" tabindex="-1" role="dialog" aria-labelledby="iserInfoLabel">
  <div class="modal-dialog" role="document">
    <div class="modal-content">
      <div class="modal-header">
        <button type="button" class="close" data-dismiss="modal" aria-label="Close"><span aria-hidden="true">&times;</span></button>
        <h4 class="modal-title" id="myModalLabel">Additional Info</h4>
      </div>
      <div class="modal-body">
      <div class="row">
      	<div class="col-md-12">
   		<%	Response.Write("This Assessment was added to the database on " & dateAdded & ", " & lblTime & ".")' and last updated " & dateUpdated & ".")%>
        </div>
      </div>

      <div class="row">
      	<div class="col-md-3 col-md-offset-1">
   		 L-BL version:
        </div>
      	<div class="col-md-6">
   		 <%=lblVersion%>
        </div>
      </div>

      <div class="row">
      	<div class="col-md-3 col-md-offset-1">
   		 First name:
        </div>
      	<div class="col-md-6">
   		 <%=firstName%>
        </div>
      </div>

      <div class="row">
      	<div class="col-md-3 col-md-offset-1">
   		 Last name:
        </div>
      	<div class="col-md-6">
   		 <%=lastName%>
        </div>
      </div>

      <div class="row">
      	<div class="col-md-3 col-md-offset-1">
   		 Address:
        </div>
      	<div class="col-md-6">
   		 <%=address%>
        </div>
      </div>

      <div class="row">
      	<div class="col-md-3 col-md-offset-1">
   		 Address2:
        </div>
      	<div class="col-md-6">
   		 <%=address2%>
        </div>
      </div>

      <div class="row">
      	<div class="col-md-3 col-md-offset-1">
   		 City:
        </div>
      	<div class="col-md-6">
   		 <%=city%>
        </div>
      </div>

      <div class="row">
      	<div class="col-md-3 col-md-offset-1">
   		 State:
        </div>
      	<div class="col-md-6">
   		 <%=state%>
        </div>
      </div>

      <div class="row">
      	<div class="col-md-3 col-md-offset-1">
   		 Zip code:
        </div>
      	<div class="col-md-6">
   		 <%=zip%>
        </div>
      </div>

      <div class="row">
      	<div class="col-md-3 col-md-offset-1">
   		 Country:
        </div>
      	<div class="col-md-6">
   		 <%=getCountryName(country)%>
        </div>
      </div>

      <div class="row">
      	<div class="col-md-3 col-md-offset-1">
   		 Phone #:
        </div>
      	<div class="col-md-6">
   		 <%=phoneNum%>
        </div>
      </div>

      <div class="row">
      	<div class="col-md-3 col-md-offset-1">
   		 Email:
        </div>
      	<div class="col-md-6">
   		 <%=email%>
        </div>
      </div>

      <div class="row">
      	<div class="col-md-3 col-md-offset-1">
   		 Personal info:
        </div>
      	<div class="col-md-6">
   		 <%if personalPrivacy then Response.Write("User requests contact info is kept from group leader") else Response.Write("Group leader may view personal contact info")%>
        </div>
      </div>

      <div class="row">
      	<div class="col-md-3 col-md-offset-1">
   		 IP Address:
        </div>
      	<div class="col-md-8">
   		 <%=ipAddr%>
        </div>
      </div>

      </div>
      <div class="modal-footer">
        <button type="button" class="btn btn-default" data-dismiss="modal">Close</button>
      </div>
    </div>
  </div>
</div>

<div class="container-fluid hidden-print">
  <div class="row">
      <div class="col-md-12">
<%
			if Request.QueryString("type") <> "print" then
'				Display 'email page' links and info
				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())

'				Display 'printer friendly' link
				if not compResults then ' Display ASI, OASI, ASSET or DB composite results
'					Response.Write("<div align='center'><a href='" & frameName & ".asp?type=print&passLevel=" & passLevel & "&view=true&lastName=" & replace(lastName,"'","%27") & "&ID=" & ID & "' target='_blank'><img src='../images/system/icon_printer_friendly.png' border='0'></a></div>" & chr(10))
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
	tableSetup2 = "<div align='center' class='breakHere'><center>" & chr(10) & "<table class='tableStyle2m' border='0' cellPadding='0' cellSpacing='0' width='100%' align='center'>"


'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block1Data, user text and leadership model image
	showLanguages = false ' reset for ssi/banner.asp - show language flags on top banner only
'	if session("language") = "usa" then ' only display leadership model fo USA version
		block0Data = "<h1 class='page-header'>" & analysisText & " <small>" & prepText & "</small></h1>"
		'block0Data = block0Data & "<p style='color:#333;line-height:1.0em; text-align:right;'><small>" & gcText & "</small><p style='color:#333;line-height:1.0em;text-align:right;'><small>" & dateText & "</small></p>" & chr(10)

		block1Data = block1Data & "<img class='img-responsive center-block' src='" & getServerImageUrl() & "images/connectivemodel_large.gif' width='500' height='500' alt='Connective Leadership Model'>"
		block1Data = block1Data & "<h3 class='text-center'>The L-BL Achieving Styles Model</h3>"



'	++++++	Add graph to html
	block2Data1 = "<p style='margin-bottom:20px;'>" & lblVersionText & " Polar Graph</p>"

	graphSetupLink = "../" & application("graphFolder") & "/graph_setup3.asp?ID=" & ID

	if session("accountType") = 2 then

		block2Data1 = block2Data1 & "<a href=" & graphSetupLink & " data-lity><div style='background-color:#fff; padding:20px; border-bottom:0px;' id='polarGraphDiv'><img class='img-responsive center-block' src='<!--replaceUrl-->' style='margin-bottom:20px;'></div></a>" & chr(10)
	else

	block2Data1 = block2Data1 & "<div style='background-color:#fff; padding:20px; border-bottom:0px;' id='polarGraphDiv'><img class='img-responsive center-block' src='<!--replaceUrl-->' style='margin-bottom:20px;'></div>" & chr(10)

	end if

	'block2DataEmbed = replace(block2Data,"<!--replaceUrl-->",graphName) ' Prepare graph to be embedded in an email
	block2Data1 = replace(block2Data1,"<!--replaceUrl-->",newGraphUrl) ' prepare graph for html

	block2Data2 = block2Data1 & displayScoresResponsive1() & chr(10) 'use a differnt results display for PDF output
	block2Data3 = block2Data1 & displayScoresResponsive1() & "<div class='hidden-print'>" & displayScoresResponsive2() & "</div>" & chr(10) '../ssi/display_style_scores.asp
	if showSD then
		block2Data2 = block2Data2 & "<tr><td align='center'><small><font color='#996600'>* Numbers in parenthesis are the Standard Deviation</font></small></td></tr>" & chr(10)
		block2Data3 = block2Data3 & "<tr><td align='center'><small><font color='#996600'>* Numbers in parenthesis are the Standard Deviation</font></small></td></tr>" & chr(10)
	end if

'	+++++	Prepare to create narrative text

'	+++++	Create block4Data, Frequently used skills
		if pdf = true then
			pdfSpacer = "<br><br><br>"
		end if
		if not session("resultsAccess") or (session("resultsAccess") and not ASI360 and not AspASI360) then
			block4Data = "<p class='lead'>" & frequentText & "</p>" & chr(10)
			for counter = 1 to theSplit ' theSplit=number of styles used most frequently
				block4Data = block4Data & pdfSpacer & "<h4 class=' " & h4PrintedFix & " '><font color='blue'>"
				block4Data = block4Data & StyleScore(counter) ' function
				block4Data = block4Data & "</font></h4>" & chr(10)

				if ASI then
					block4Data = block4Data & StrengthASI(counter)
				elseif OASI then
					'block4Data = block4Data & StrengthOASI(counter)
					block4Data = block4Data & StrengthASI(counter)
				elseif ASPASI then
					block4Data = block4Data & StrengthASI(counter)
				elseif ASPOASI then
					'block4Data = block4Data & StrengthOASI(counter)
					block4Data = block4Data & StrengthASI(counter)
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
			next


'			block4Data = getBlockHtmlBanner() & block4Data
		end if

'	+++++	Create block5Data, Limitations of frequently used skills

		if not TASKASSET and not POSASSET and not ASSET then
			if not session("resultsAccess") or (session("resultsAccess") and not ASI360 and not AspASI360) then
				block5Data = "<p class='lead'>" & limitText & "</p>" & chr(10)
				for counter = 1 to theSplit
					block5Data = block5Data &  pdfSpacer & "<h4 class='" & h4PrintedFix & "'><font color='blue'>"
					block5Data = block5Data & StyleScore(counter)' function
					block5Data = block5Data & "</font></h4>" & chr(10)
					if ASI then
						block5Data = block5Data & LimitationsASI(counter)
					elseif OASI then
						'block5Data = block5Data & LimitationsOASI(counter)
						block5Data = block5Data & LimitationsASI(counter)
					elseif ASPASI then
						'block5Data = block5Data & LimitationsASPASI(counter)
						block5Data = block5Data & LimitationsASI(counter)
					elseif ASPOASI then
						'block5Data = block5Data & LimitationsASPOASI(counter)
						block5Data = block5Data & LimitationsASI(counter)
					elseif TASKASSET then
						block5Data = block5Data & "" 'LimitationsASSETTask(counter)
					elseif POSASSET then
						block5Data = block5Data & "" 'LimitationsASSETPos(counter)
					elseif ASI360 then
						'block5Data = block5Data & LimitationsASI360(counter)
						block5Data = block5Data & LimitationsASI(counter)
					elseif AspASI360 then
						'block5Data = block5Data & LimitationsAspASI360(counter)
						block5Data = block5Data & LimitationsASI(counter)
					else
						block5Data = block5Data & "" 'LimitationsASSET(counter)
					end if
				next

'				block5Data = tableSetup2 & block5Data & getBlockHtmlCloseTable()
			end if
		end if

	'	+++++	Create block6Data, Skills used less frequently
		if theSplit < 9 then
			if not TASKASSET and not POSASSET and not ASSET then
				if not session("resultsAccess") or (session("resultsAccess") and not ASI360 and not AspASI360) then
					block6Data = "<p class='lead'>" & discripText & "</p>" & chr(10)
					for counter = (theSplit + 1) To 9 ' skills used less frequently
						block6Data = block6Data &  pdfSpacer & "<h4 class='" & h4PrintedFix & "'><font color='blue'>"
						block6Data = block6Data & StyleScore(counter)' function
						block6Data = block6Data & "</font></h4>" & chr(10)
						if ASI then
							block6Data = block6Data & UnusedASI(counter)
						elseif OASI then
							'block6Data = block6Data & UnusedOASI(counter)
							block6Data = block6Data & UnusedASI(counter)
						elseif ASPASI then
							'block6Data = block6Data & UnusedASPASI(counter)
							block6Data = block6Data & UnusedASI(counter)
						elseif ASPOASI then
							'block6Data = block6Data & UnusedASPOASI(counter)
							block6Data = block6Data & UnusedASI(counter)
						elseif TASKASSET then
							block6Data = block6Data & "" 'UnusedASSETTask(counter)
						elseif POSASSET then
							block6Data = block6Data & "" 'UnusedASSETPos(counter)
						elseif ASI360 then
							'block6Data = block6Data & UnusedASI360(counter)
							block6Data = block6Data & UnusedASI(counter)
						elseif AspASI360 then
							'block6Data = block6Data & UnusedAspASI360(counter)
							block6Data = block6Data & UnusedASI(counter)
						else
							block6Data = block6Data & "" 'UnusedASSET(counter)
						end if
					next


'					block6Data = tableSetup2 & block6Data & getBlockHtmlCloseTable()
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

'	+++++++++++++++++++++++++++++

	msgCode = request.QueryString("msgCode")

'	+++++	Prepare status messages
	select case msgCode
		case "1"
			msgText = "Please enter a valid email address to send the results to.<br>&nbsp;"
		case "2"
			msgText = "The results have been emailed successfully."
'			msgText = "The results have been emailed to " & emailTo & " successfully."
		case "3"
			msgText = "The results have been emailed to " & application("adminEmail") & " <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "4"
			msgText = "PDF created!  Please check your browser's Downloads folder."
		case else
			msgText = ""
	end select

'	+++++	Display message text if needed
'	if msgText <> "" then
'		printMsgText = displayMsgBootstrap(msgText,"success") ' functions_extras
'	end if

	set rsDB = Nothing

	if autoCreate then ' do automated task
'		+++++	Assemble page to email
		autoEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & completeReportPage & getBlockHtmlFooter()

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
'			Response.Write(reportPageTitle & completeReportPage & getBlockCrLfHtml(colSpan))
%>                <%=printBannerFirst%>


				<div><%=block0Data%></div></div>


    	<div class="col-md-7">
           <ul class="nav nav-tabs printHidden" role="tablist">
           		<li role='presentation' class="active"><a href="#tiersIntro" aria-controls='home' role='tab' data-toggle='tab'>Intro</a></li>
           		<li role='presentation'><a href="#tiersModel" aria-controls='home' role='tab' data-toggle='tab'>The Model</a></li>
           		<li role='presentation'><a href="#tiersInfo" aria-controls='home' role='tab' data-toggle='tab'>Tiers Info</a></li>
	       		<%
				call ScoresToTiers
    			response.write( displayTieredNavTabs() )
    			%>
           		<li role='presentation'><a href="#tiersReflection" aria-controls='home' role='tab' data-toggle='tab'>Reflection</a></li>

            </ul>
            <div class="tab-content">
	            <%
	    			response.write( displayTieredTabContent() )
	    		%>

	    		<div role='tabpanel' class='tab-pane fade' id='tiersInfo'>
	    			<% response.write("<h2>" & languageGetText(18, "tiersTab1", activeLanguage) & "</h2>")%>
	    			<% response.write("<p>" & languageGetText(18, "tiersTab2", activeLanguage) & "</p>")%>
	    			<% response.write( tiersCell() ) %>
	    		</div>

	    		<div role='tabpanel' class='tab-pane fade in active' id='tiersIntro'>
	    			<% response.write("<h3>" & languageGetText(18, "reportPg3_1_forWeb", activeLanguage) & "</h3>")%>
	    			<% response.write("<p>" & languageGetText(18, "reportPg3_3", activeLanguage) & "</p>")%>
	    			<% response.write("<p>" & languageGetText(18, "reportPg3_6", activeLanguage) & "</p>")%>
	    		</div>

	    		<div role='tabpanel' class='tab-pane fade' id='tiersModel'>
	    			<img class='img-responsive center-block' src='<%=getServerImageUrl()%>images/connectivemodel_large.gif' width='500' height='500' alt='Connective Leadership Model' style="margin-bottom:10px;">

	    			<%
	    			if not stylesPreface = "" then
	    				response.write("<p class='text-left lead' style='margin-top:40px;'>" & stylesPreface & "</p>")
	    			end if
	    			%>

	    			<div class="row">
		    			<div class="col-md-4">
		    				<% response.write("<h3>" & languageGetText(18, "directStyle0", activeLanguage) & "</h3>")%>
		    				<% response.write("<ul><li><p>" & languageGetText(18, "directStyle1", activeLanguage) & "</p></li>")%>
		    				<% response.write("<li><p>" & languageGetText(18, "directStyle2", activeLanguage) & "</p></li>")%>
		    				<% response.write("<li><p>" & languageGetText(18, "directStyle3", activeLanguage) & "</p></li>")%>
		    				<% response.write("<li><p>" & languageGetText(18, "directStyle4", activeLanguage) & "</p></li></ul>")%>
		    			</div>
		    			<div class="col-md-4">
		    				<% response.write("<h3>" & languageGetText(18, "instruStyle0", activeLanguage) & "</h3>")%>
		    				<% response.write("<ul><li><p>" & languageGetText(18, "instruStyle1", activeLanguage) & "</p></li>")%>
		    				<% response.write("<li><p>" & languageGetText(18, "instruStyle2", activeLanguage) & "</p></li>")%>
								<% response.write("<li><p>" & languageGetText(18, "instruStyle3", activeLanguage) & "</p></li>")%>
								<% response.write("<li><p>" & languageGetText(18, "instruStyle4", activeLanguage) & "</p></li></ul>")%>
		    			</div>
		    			<div class="col-md-4">
		    				<% response.write("<h3>" & languageGetText(18, "relatStyle0", activeLanguage) & "</h3>")%>
		    				<% response.write("<ul><li><p>" & languageGetText(18, "relatStyle1", activeLanguage) & "</p></li>")%>
		    				<% response.write("<li><p>" & languageGetText(18, "relatStyle2", activeLanguage) & "</p></li>")%>
		    				<% response.write("<li><p>" & languageGetText(18, "relatStyle3", activeLanguage) & "</p></li>")%>
		    				<% response.write("<li><p>" & languageGetText(18, "relatStyle4", activeLanguage) & "</p></li></ul>")%>
		    			</div>
	    			</div>







	    		</div>


	    		<div role='tabpanel' class='tab-pane fade' id='tiersReflection'>
	    			<h2>Personal Reflection</h2>
	    			<p class="lead">Apply the following reflective questions to each of the nine styles</p>
	    			<ul>
	    			<li><p>When and how do you typically utilize each achieving style? To what effect?</p></li>
	    			<li><p>What do you appreciate most about each style?</p></li>
	    			<li><p>What would you like to enhance or change about each style?</p></li>
	    			</ul>
	    		</div>

            </div>
            <div>
            </div>
    	</div>

    <div class="row">
        <div class="col-md-5 text-center center-block hidden-print">
					<div class="panel panel-default" style="margin-top:40px;">
						<div class="panel-body">
			<%=block2Data3%>
			<%=printBanner%>
			<div class="text-left"><hr><%=closeText%></div></div></div>
				<!--<%'=block1Data%>-->
        </div>
        <div class="col-md-5 text-center center-block visible-print-block ">
				<%=block1Data%>
				<%=printBanner%>
				<%=block2Data3%>
        </div>

	</div>

<!--#include virtual='/ssi/emailModal4.asp'-->

<%
loc1LastName = Server.URLEncode(lastName)
loc1 = "/tools/pdfManager.asp?ID=" & ID & "&lastName=" & loc1LastName & "&lbl=" & lblVersion & "&token=" & token & "&routineState=0&pdfJob=single"
%>

</script>

		<!--#include virtual='/ssi/responsive/footer.asp'-->
<%
	end if
%>
</div>
		</div>
	</div>
</div>

<div class="container-fluid text-center visible-print">
	<div class="row">
	<div class="col-md-12">
	<h2>TO PRINT THIS REPORT, PLEASE PRESS THE PDF BUTTON AND PRINT FROM THERE</h2>
	</div>
	</div>
</div>

<script>
function validateEmail(email) {
    var re = /^(([^<>()\[\]\\.,;:\s@"]+(\.[^<>()\[\]\\.,;:\s@"]+)*)|(".+"))@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}])|(([a-zA-Z\-0-9]+\.)+[a-zA-Z]{2,}))$/;
    return re.test(email);
}


</script>

<script type="text/javascript">


$( "#btnReturnToGroup" ).click(function() {
	$(".se-pre-con").fadeIn("fast");
	$('.btn').blur();
	window.location.assign("/tools/reports_group_summary2.asp?gc=<%=groupCode%>")
});

$( "#btnReturnToOverview" ).click(function() {
	$(".se-pre-con").fadeIn("fast");
	$('.btn').blur();
	window.location.assign("/tools/group_user_edit.asp?ID=<%=ID%>&lblV=<%=lblVersion%>")
});


function savePDFtoBrowser(varURL,lastName,ID){
	$.ajax({
		url: varURL,
		type: "GET",
		dataType: 'binary',
		success: function(result) {
		var url = (window.URL ? URL : webkitURL).createObjectURL(result);
		var $a = $('<a />', {
	  	'href': url,
	  	'download': lastName + '_' + ID + '_assessmentResults.pdf',
	  	'text': "click"
		}).hide().appendTo("body")[0].click();
		setTimeout(function() {
		  (window.URL ? URL : webkitURL).revokeObjectURL(url);
		}, 10000);
	}
    });
}



$('#emailModal').on('shown.bs.modal', function(e){
    $('.btn').one('focus', function(e){$(this).blur();});

});
$('#userInfo').on('shown.bs.modal', function(e){
    $('.btn').one('focus', function(e){$(this).blur();});
});


// ===== Scroll to Top ====
$(window).scroll(function() {
    if ($(this).scrollTop() >= 50) {        // If page is scrolled more than 50px
        $('#return-to-top').fadeIn(200);    // Fade in the arrow
    } else {
        $('#return-to-top').fadeOut(200);   // Else fade out the arrow
    }
});
$('#return-to-top').click(function() {      // When arrow is clicked
    $('body,html').animate({
        scrollTop : 0                       // Scroll to top of body
    }, 500);
});

function showPdfTooltip(){
	$('#btnPDF').tooltip('show');
}

$(document).ready(function(){
    $('[data-toggle="tooltip"]').tooltip();
	var lastNamePretty = '<%=lastName%>'.replace("&#39;", "'");
	var lastnameEscaped = lastNamePretty.replace("'", "%27");

	$( '#emailTo' ).tokenfield('setTokens', '<%=firstName%> ' + lastNamePretty + '|' + '<%=email%>');
	$( "#emailTo" ).data( "pdfToken", '<%=token%>' );
	$( "#emailTo" ).data( "lastnameEscaped", lastnameEscaped );
	$( "#emailTo" ).data( "ID", '<%=ID%>' );
});
</script>

<script type="text/javascript">

function delayHtmlLoad() {

	if ( Cookies.get('routineState<%=token%>') == "100%" ) {

		console.log( Cookies.get('routineState<%=token%>') );

		setTimeout(function(){
				$( ".pdfSpinner" ).hide();
				$( ".delayedBtnText" ).show();
				$( '#btnEmail' ).prop("disabled", false);
				$( '#btnPDF' ).prop("disabled", false);
				$( '#btnPDF' ).tooltip('hide');
				$( '#btnPDF' ).attr('data-original-title', '');

				$( "#btnPDF" ).click(function() {
					$('.btn').blur();
					createPdfOutput('0','<%=lastNameSan%>','<%=ID%>','0',' ',' ',' ','<%=token%>');
				});

				$( "#btnEmail" ).click(function() {
					$('.btn').blur();
					$('#btnEmail').blur();
				});


				$( "#btnLogOut" ).click(function() {
					$('.btn').blur();
					window.location.assign("login_inventory.asp?passLevel=results")
				});
		}, 1000);

	} else {


			var pdfChecker = setInterval(function() {
			    $.post("checkPdfToken.asp",
				    {
				        ID: "<%=ID%>"
				    },

				    function(data, status){
				        //alert("Data: " + data + "\nStatus: " + status);
			          	//console.log("data = " + data);
						if ( data != 0 ) {
							clearInterval(pdfChecker);
							$( ".pdfSpinner" ).hide();
							$( ".delayedBtnText" ).show();
							$( '#btnEmail' ).prop("disabled", false);
							$( '#btnPDF' ).prop("disabled", false);
							$('#btnPDF').tooltip('hide');
							$('#btnPDF').attr('data-original-title', '');

							$( "#emailTo" ).data( "pdfToken", data );


							$( "#btnPDF" ).click(function() {
								$('.btn').blur();
								createPdfOutput('0','<%=lastNameSan%>','<%=ID%>','0',' ',' ',' ', data);
							});

							$( "#btnEmail" ).click(function() {
								$('.btn').blur();
								$('#btnEmail').blur();
							});


							$( "#btnLogOut" ).click(function() {
								$('.btn').blur();
								window.location.assign("login_inventory.asp?passLevel=results")
							});

			          	}

				    });

			}, 5000);
	}

}
</script>
<!--end "display: screen" html -->

<iframe id="htmlframe" style="display: none;" width="1" height="1" src="">
<iframe id="pdfIframe" style="display: none;" width="1" height="1" src="">


</body>
</html>
<%

' The following styles are the ones you tend to use most frequently:
function StrengthASI(index)
	select case scores(3,index)

		case "1"'Intrinsic
			temp = "<p>" & languageGetText(19, "Results_strength1", activeLanguage) & "</p><hr>"
		case "2"'Competitive
			temp = "<p>" & languageGetText(19, "Results_strength2", activeLanguage) & "</p><hr>"
		case "3"'Power
			temp = "<p>" & languageGetText(19, "Results_strength3", activeLanguage) & "</p><hr>"
		case "4"'Personal
			temp = "<p>" & languageGetText(19, "Results_strength4", activeLanguage) & "</p><hr>"
		case "5"'Social
			temp = "<p>" & languageGetText(19, "Results_strength5", activeLanguage) & "</p><hr>"
		case "6"'Entrusting
			temp = "<p>" & languageGetText(19, "Results_strength6", activeLanguage) & "</p>asdfasdf<hr>"
		case "7"'Collaborative
			temp = "<p>" & languageGetText(19, "Results_strength7", activeLanguage) & "</p><hr>"
		case "8"'Contributory
			temp = "<p>" & languageGetText(19, "Results_strength8", activeLanguage) & "</p><hr>"
		case "9"'Vicarious
			temp = "<p>" & languageGetText(19, "Results_strength9", activeLanguage) & "</p><hr>"
	end select
	StrengthASI = temp
end function

'styles you use frequently are important,  be aware that they have potential Limitations.
function LimitationsASI(index)
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "<p>" & languageGetText(19, "Results_limitation1", activeLanguage) & "<hr>"
		case "2"'Competitive
			temp = "<p>" & languageGetText(19, "Results_limitation2", activeLanguage) & "<hr>"
		case "3"'Power
			temp = "<p>" & languageGetText(19, "Results_limitation3", activeLanguage) & "<hr>"
		case "4"'Personal
			temp = "<p>" & languageGetText(19, "Results_limitation4", activeLanguage) & "<hr>"
		case "5"'Social
			temp = "<p>" & languageGetText(19, "Results_limitation5", activeLanguage) & "<hr>"
		case "6"'Entrusting
			temp = "<p>" & languageGetText(19, "Results_limitation6", activeLanguage) & "<hr>"
		case "7"'Collaborative
			temp = "<p>" & languageGetText(19, "Results_limitation7", activeLanguage) & "<hr>"
		case "8"'Contributory
			temp = "<p>" & languageGetText(19, "Results_limitation8", activeLanguage) & "<hr>"
		case "9"'Vicarious
			temp = "<p>" & languageGetText(19, "Results_limitation9", activeLanguage) & "<hr>"
	end select
	LimitationsASI = temp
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


'description of remaining styles
function UnusedASI(index)
	select case scores(3,index)
		case "1"'Intrinsic
			temp = "<p>" & languageGetText(19, "Results_description1", activeLanguage) & "<hr>"
		case "2"'Competitive
			temp = "<p>" & languageGetText(19, "Results_description2", activeLanguage) & "<hr>"
		case "3"'Power
			temp = "<p>" & languageGetText(19, "Results_description3", activeLanguage) & "<hr>"
		case "4"'Personal
			temp = "<p>" & languageGetText(19, "Results_description4", activeLanguage) & "<hr>"
		case "5"'Social
			temp = "<p>" & languageGetText(19, "Results_description5", activeLanguage) & "<hr>"
		case "6"'Entrusting
			temp = "<p>" & languageGetText(19, "Results_description6", activeLanguage) & "<hr>"
		case "7"'Collaborative
			temp = "<p>" & languageGetText(19, "Results_description7", activeLanguage) & "<hr>"
		case "8"'Contributory
			temp = "<p>" & languageGetText(19, "Results_description8", activeLanguage) & "<hr>"
		case "9"'Vicarious
			temp = "<p>" & languageGetText(19, "Results_description9", activeLanguage) & "<hr>"
	end select
	UnusedASI = temp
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


%>
