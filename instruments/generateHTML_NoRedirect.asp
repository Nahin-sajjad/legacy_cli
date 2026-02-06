<%
' Safe date formatting function
Function SafeFormatDateTime(dateValue, formatType)
    On Error Resume Next
    If IsNull(dateValue) Or Not IsDate(dateValue) Then
        SafeFormatDateTime = FormatDateTime(Date(), formatType)
    Else
        SafeFormatDateTime = FormatDateTime(dateValue, formatType)
    End If
    If Err.Number <> 0 Then
        SafeFormatDateTime = FormatDateTime(Date(), formatType)
    End If
End Function
%>
<%
	Response.Buffer = false

'required to display foreign language characters in Unicode format
	CodePage = 65001
	'Response.CharSet = "utf-8"
	Session.CodePage = 65001

	PGRAPH = Request.QueryString("PGRAPH") '99=From PHP -> createPolarGraph.PHP
	PGRAPH = 99 'JWTEMP
%>

<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/language.asp'-->

<%
	set rsDB = Server.CreateObject("ADODB.Recordset")

	selectSQL = "SELECT TOP 10 contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.lastName, userinfo.pdfToken "
	fromSQL = "FROM instruments.contact INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE ( "
	whereSQL = whereSQL & "contact.lblVersion = '13R' OR "
	whereSQL = whereSQL & "contact.lblVersion = '13O' OR "
	whereSQL = whereSQL & "contact.lblVersion = '13AR' OR "
	whereSQL = whereSQL & "contact.lblVersion = '13EM' OR "
	whereSQL = whereSQL & "contact.lblVersion = '13EF' OR "
	whereSQL = whereSQL & "contact.lblVersion = '13AEM' OR "
	whereSQL = whereSQL & "contact.lblVersion = '13AEF' ) AND "
	whereSQL = whereSQL & "contact.personalPrivacy <> 1 AND "
	whereSQL = whereSQL & "contact.activeRecord=1 AND "
	whereSQL = whereSQL & "contact.lastName != '' AND "
	whereSQL = whereSQL & "contact.lastName IS NOT NULL AND "
	'whereSQL = whereSQL & "contact.lastName NOT LIKE '%#%' AND "
	whereSQL = whereSQL & "contact.dateUpdated != '' AND "
	whereSQL = whereSQL & "contact.lblTime != '' AND "
	'whereSQL = whereSQL & "contact.dateUpdated > '5/1/2017' AND "
	'whereSQL = whereSQL & "userinfo.ID = 44897 AND "
	whereSQL = whereSQL & "userinfo.pdfToken IS NULL "
	SQL = selectSQL & fromSQL & whereSQL

	rsDB.Open SQL, instConn, 0,1
		while not rsDB.eof
			If rsDB.RecordCount = 0 Then 'no records found
				response.end
			else
				ID = rsDB("ID")
				lastName = rsDB("lastName")
				response.write("<br>ID: " & ID)
				response.write("<br>lastName: " & lastName)
				token = generateRandomString(25, 25)
				rsDB.MoveNext
			end if
		wend

	'if not rsDB.RecordCount = 0 then
	rsDB.Close

	'response.write("currentJob: " & currentJob & "<br>")	
	'response.write("batchTotal: " & currentJob & "<br>")	
	'response.write("destinationURL: " & destinationURL)	
	'response.end

'destinationURL = "done"
'response.end



	passLevel = Request.QueryString("passLevel") ' ASI - used for re-direct
	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")
	lblVersion = Request.QueryString("lbl")
	routineState=Request.QueryString("routineState")
	
	pdfJob=Request.QueryString("pdfJob")
	'if pdfJob = "batch" then response.end
	
	'lastName = Request.QueryString("lastName")
	'ID = Request.QueryString("ID")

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
	lastNameSQ=replace(lastName,"%20"," ") 'handle escaped URL single quotes

	if ID = "" or not isNumeric(ID) then Response.Redirect("login_inventory.asp?passLevel=results&task=logout")
	ID = cLng(ID)

%>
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
					if ID <> session("asiID") then response.redirect("../messages.asp?msgCode=3&task=logout&error=1")
					'jw if ID <> session("asiID") then response.write("<br><font color='red'><b>loc 1</b></font>") 'jw
				else ' no participant logged in
'jw					response.redirect("../messages.asp?msgCode=3&task=logout")
					'jw response.write("<br><font color='red'><b>loc 2</b></font>") 'jw
				end if
			end if

	end select



'	misc page variables and other settings
dim maxEmails, responsiveUpdate, epochTimeStamp
responsiveUpdate = 1
'token = request.QueryString("token")
maxEmails = 5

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
<link rel="stylesheet" href="/print.css" type="text/css" media="print" />
<%
'	+++++	Define page vars

	iFrameDelayedLoad = true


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
		SQL = "SELECT contact.firstName, contact.lastName, contact.groupCode, contact.lblDate, contact.lblVersion, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, demog.sex FROM (instruments.contact INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID) INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE contact.ID=" & ID & " AND contact.lastName= N'" & ProtectSQL(lastNameSQ) & "'"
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
	'response.write(SQL)
		if rsDB.BOF and rsDB.EOF then ' no record found
			response.write("<br>no record found<br>")
			'rsDB.Close
			'set rsDB = nothing
			'response.redirect("../messages.asp?msgCode=3&task=logout&error=2")
			'jw response.write("<br><font color='red'><b>loc 3</b></font>") 'jw
		end if

		firstName = rsDB("firstName")
		lastName = rsDB("lastName")
		lastNameSan=Replace(lastName, "&#39;", "'") 'handle escaped URL single quotes
		'response.write(lastNameSan)
		'response.end
		groupCode = rsDB("groupCode")
		lblDate = SafeFormatDateTime((rsDB("lblDate")), vbShortDate)
		lblVersion = rsDB("lblVersion")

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
			snapshotTitle = languageGetText(18, "snapshotTitle", activeLanguage)
			dominantText = languageGetText(18, "dominant13R", activeLanguage)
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
		'changed from mainEmail 02072020
			closeText = closeText & "<br>" &  Application("adminEmail") & vbCrLf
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
			snapshotTitle = languageGetText(18, "snapshotTitle", activeLanguage)
			dominantText = languageGetText(18, "dominant13O", activeLanguage)
			stylesPreface = languageGetText(23, "stylesPreface_13O", activeLanguage)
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
			'changed from mainEmail 02072020
			closeText = closeText & "<br>Email: " &  Application("adminEmail") & vbCrLf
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
			snapshotTitle = languageGetText(18, "snapshotTitle", activeLanguage)
			dominantText = languageGetText(18, "dominant13AR", activeLanguage)
			stylesPreface = languageGetText(23, "stylesPreface_13R", activeLanguage)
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
			'changed from mainEmail 02072020
			closeText = closeText & "<br>Email: " &  Application("adminEmail") & vbCrLf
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
			snapshotTitle = languageGetText(18, "snapshotTitle", activeLanguage)
			dominantText = languageGetText(18, "dominant13AO", activeLanguage)
			stylesPreface = languageGetText(23, "stylesPreface_13AO", activeLanguage)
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
			'changed from mainEmail 02072020
			closeText = closeText & "<br>Email: " &  Application("adminEmail") & vbCrLf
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
	'changed from mainEmail 02072020
	closeText = closeText & "<br>Email: " &  Application("adminEmail") & vbCrLf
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
	'changed from mainEmail 02072020
	closeText = closeText & "<br>Email: " &  Application("adminEmail") & vbCrLf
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

	analysisText = "Achieving Styles Profile Analysis"


	if firstName <> "" then prepText = "Prepared for " & firstName & "&nbsp;" & lastName

	if Request.QueryString("type") <> "print" then
		showLanguages = true ' for ssi/banner.asp - top banner only - remove languages for printer friendly view
	end if



%>

<%
printBannerFirst = "<div class='printBanner'><img src='https://assess.connectiveleadership.com/images/banner_asi.gif'></div>"
'printBanner = "<div class='printBanner' style='page-break-before:always !important;'><img src='https://assess.connectiveleadership.com/images/banner_asi.gif'></div>"
printBanner = "<pagebreak  sheet-size='letter'  />"

'	+++++++++++++++++++++++++++++
'	+++++	Create user info html
	if not personalPrivacy then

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
		dateAdded = SafeFormatDateTime((rsDBmodal("dateAdded")), vbShortDate)
		dateUpdated = SafeFormatDateTime((rsDBmodal("dateUpdated")), vbShortDate)
		activeRecord = CBool(rsDBmodal("activeRecord"))
		personalPrivacy = CBool(rsDBmodal("personalPrivacy"))

		lblDate = SafeFormatDateTime((rsDBmodal("lblDate")), vbShortDate)
		lblTime = SafeFormatDateTime((rsDBmodal("lblTime")), vbLongTime)
		firstName = rsDBmodal("firstName")
		lastName = rsDBmodal("lastName")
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
<link rel="stylesheet" href="../styles.css" type="text/css">
<!-- ICON NEEDS FONT AWESOME FOR CHEVRON UP ICON -->
<link href="//netdna.bootstrapcdn.com/font-awesome/3.2.1/css/font-awesome.css" rel="stylesheet">
<link href="https://fonts.googleapis.com/css?family=Orbitron:400,500,700,900" rel="stylesheet">

<%
printBlock1 = printBlock1 & "<div  class='pageNumberContainer'>"
printBlock1 = printBlock1 & "<div  style='position:relative !important; width:100%; display: table; height:98%;'>"
printBlock1 = printBlock1 & 			"<div id='pg1TitleWrapper'>"
printBlock1 = printBlock1 & 				"<div id='pg1Title'>"
printBlock1 = printBlock1 & 					"<div style='float:left;width:100px;display:inline-block;'><img style='width:100px; height:auto;' src='https://assess.connectiveleadership.com/images/cli-logo-white.png'></div>"
printBlock1 = printBlock1 & 						"<div id='pg1Title1' style='float:left; border:0px solid red; width:570px; margin-left:8px; text-align:left;'><p style='text-align:left; margin:40px 0px 0px 0px; color:#fff !important;text-align:left;font-size:1.80em; border-bottom:3px solid #fff;display:inline-block;'>Connective Leadership Institute</p>"
printBlock1 = printBlock1 & "<div style='text-align:left; font-size:1.0em !important;'><p style='margin:0px; padding:0px; color:#fff; font-size:1.0em; font-weight:700; padding-top:-3px;letter-spacing:1px;'>When Inclusion is Critical & Connection Inevitable</div></p></div>"
printBlock1 = printBlock1 & 				"</div>"
printBlock1 = printBlock1 & 			"<div style='float:right; display:block; padding-right:20px;font-family: 'dejavusans' !important;'>"
printBlock1 = printBlock1 & 			"<p style='text-align:right; color:#2d4173 !important; font-family: 'dejavusans';'>Achieving Styles Profile Analysis<br>"
printBlock1 = printBlock1 & 			"Group " & groupCode & ": ID: " & ID & ": " & lblVersionText & "<br>"
printBlock1 = printBlock1 & 			"Prepared for " & firstName & " " & lastName & "<br>"
printBlock1 = printBlock1 & 			"Date: " & dateAdded & "</p>"
printBlock1 = printBlock1 & 			"</div>"
printBlock1 = printBlock1 & 		"</div>"
printBlock1 = printBlock1 & "</div>"
printBlock1 = printBlock1 & "</div>"


printBlock2 = printBlock2 & "<div class='pageNumberContainer'>"
printBlock2 = printBlock2 & "<div class='containter-fluid visible-print-block printablePageContainer pg2'>"
printBlock2 = printBlock2 & 	"<div class='row'>"
printBlock2 = printBlock2 & 		"<div class='col-md-12 center-block' style='display:block; overflow:hidden; width:100%;'>"
printBlock2 = printBlock2 & 				"<h4 class='text-center pageTitle' style='margin-bottom:30px;'>" & languageGetText(18, "reportPg3_1", activeLanguage) & "</h4>"
printBlock2 = printBlock2 & 				"<img src='https://assess.connectiveleadership.com/images/connectivemodel_large.gif' alt='Connective Leadership Model' style='width:435px; margin:45px auto 20px auto !important;'>"
printBlock2 = printBlock2 & 		"</div>"
printBlock2 = printBlock2 & 	"</div>"

if not stylesPreface = "" then
	printBlock2 = printBlock2 & 	"<div class='row' style='margin-top:20px !important; text-align:center;font-weight:800;'>"
	printBlock2 = printBlock2 & 	"<p class='lead'>" & stylesPreface & "</p>"
	printBlock2 = printBlock2 & 	"</div>"
end if
printBlock2 = printBlock2 & 	"<div class='row' style='margin-top:0px !important; text-align:left;font-weight:800;'>"
printBlock2 = printBlock2 & 		"<div class='col-xs-4' style='padding-right:15px !important; width:30% !important; float:left;'>"
printBlock2 = printBlock2 & 			"<h3>" & languageGetText(18, "directStyle0", activeLanguage) & "</h3>"
printBlock2 = printBlock2 & 			"<p>&bull; " & languageGetText(18, "directStyle1", activeLanguage) & "</p>"
printBlock2 = printBlock2 & 			"<p>&bull; " & languageGetText(18, "directStyle2", activeLanguage) & "</p>"
printBlock2 = printBlock2 & 			"<p>&bull; " & languageGetText(18, "directStyle3", activeLanguage) & "</p>"
printBlock2 = printBlock2 & 			"<p>&bull; " & languageGetText(18, "directStyle4", activeLanguage) & "</p>"
printBlock2 = printBlock2 & 		"</div>"
printBlock2 = printBlock2 & 		"<div class='col-xs-4' style='border-left:1px solid #ddd; border-right:1px solid #ddd; padding-right:15px !important;padding-left:15px !important;width:30% !important; float:left;'>"
printBlock2 = printBlock2 & 			"<h3>" & languageGetText(18, "instruStyle0", activeLanguage) & "</h3>"
printBlock2 = printBlock2 & 			"<p>&bull; " & languageGetText(18, "instruStyle1", activeLanguage) & "</p>"
printBlock2 = printBlock2 & 			"<p>&bull; " & languageGetText(18, "instruStyle2", activeLanguage) & "</p>"
printBlock2 = printBlock2 & 			"<p>&bull; " & languageGetText(18, "instruStyle3", activeLanguage) & "</p>"
printBlock2 = printBlock2 & 			"<p>&bull; " & languageGetText(18, "instruStyle4", activeLanguage) & "</p>"
printBlock2 = printBlock2 & 		"</div>"
printBlock2 = printBlock2 & 		"<div class='col-xs-4' style='padding-left: 15px !important;width:30% !important; float:left; clear:none;'>"
printBlock2 = printBlock2 & 		"<h3>" & languageGetText(18, "relatStyle0", activeLanguage) & "</h3>"
printBlock2 = printBlock2 & 		"<p>&bull; " & languageGetText(18, "relatStyle1", activeLanguage) & "</p>"
printBlock2 = printBlock2 & 		"<p>&bull; " & languageGetText(18, "relatStyle2", activeLanguage) & "</p>"
printBlock2 = printBlock2 & 		"<p>&bull; " & languageGetText(18, "relatStyle3", activeLanguage) & "</p>"
printBlock2 = printBlock2 & 		"<p>&bull; " & languageGetText(18, "relatStyle4", activeLanguage) & "</p>"
printBlock2 = printBlock2 & 		"</div>"
printBlock2 = printBlock2 & 	"</div>"
printBlock2 = printBlock2 & "</div>"
printBlock2 = printBlock2 & "<p class='pageNumbers'>2</p>"
printBlock2 = printBlock2 & "</div>"


printBlock3 = printBlock3 & "<div class='page_break'></div>"

printBlock3 = printBlock3 & "<div class='pageNumberContainer'>"
printBlock3 = printBlock3 & "<div class='containter-fluid visible-print-block printablePageContainer pg3'>"
printBlock3 = printBlock3 & 	"<div class='row'>"
printBlock3 = printBlock3 & 		"<div class='col-md-12 center-block' style='display:block; overflow:hidden; margin-bottom:0px !important;'>"
printBlock3 = printBlock3 & 				"<h4 class='text-center pageTitle'>" & languageGetText(18, "reportPg3_1", activeLanguage) & "</h4>"
printBlock3 = printBlock3 & 		"</div>"
printBlock3 = printBlock3 & 	"</div>"

printBlock3 = printBlock3 & 	"<div class='row'>"
printBlock3 = printBlock3 & 		"<div class='col-xs-4' style='width:24%; float:left; text-align:right;'>"
printBlock3 = printBlock3 & 				"<h3 class='text-right'>" & languageGetText(18, "reportPg3_2", activeLanguage) & "</h3>"
printBlock3 = printBlock3 & 		"</div>"

printBlock3 = printBlock3 & 		"<div class='col-xs-8 column-xs-offset-1' style='width:73%; float:right;padding-left:20px !important; text-align: justify !important;'>"
printBlock3 = printBlock3 & 				"<p>" & languageGetText(18, "reportPg3_3", activeLanguage) & " </p>"
printBlock3 = printBlock3 & 		"</div>"
printBlock3 = printBlock3 & 	"</div>"

printBlock3 = printBlock3 & 	"<div class='row' style='margin-top:0px !important;'>"
printBlock3 = printBlock3 & 		"<div class='col-xs-8' style='width:73%; float:left; text-align: justify !important;padding-right:20px !important;'>"
printBlock3 = printBlock3 & 				"<p>" & languageGetText(18, "reportPg3_6", activeLanguage) & "</p>"
printBlock3 = printBlock3 & 		"</div>"

printBlock3 = printBlock3 & 		"<div class='col-xs-4' style='width:24%; float:left;'>"
printBlock3 = printBlock3 & 				"<h3 class='text-left' style=' text-align: left;'>" & languageGetText(18, "reportPg3_5", activeLanguage) & "</h3>"
printBlock3 = printBlock3 & 		"</div>"
printBlock3 = printBlock3 & 	"</div>"

printBlock3 = printBlock3 & "</div>"
printBlock3 = printBlock3 & "<p class='pageNumbers'>3</p>"
printBlock3 = printBlock3 & "</div>"



printBlock4 = printBlock4 & "<div class='page_break'></div>"

printBlock4 = printBlock4 & "<div class='pageNumberContainer'>"
printBlock4 = printBlock4 & "<div class='containter-fluid visible-print-block printablePageContainer pg4'>"
printBlock4 = printBlock4 & 	"<div class='row'>"
printBlock4 = printBlock4 & 		"<div class='col-md-12 center-block' style='display:block; overflow:hidden; margin-bottom:30px !important;'>"
printBlock4 = printBlock4 & 				"<h4 class='text-center pageTitle' style='text-transform:uppercase;'>" & lblVersionText & " POLAR GRAPH</h4>"
printBlock4 = printBlock4 & 		"</div>"
printBlock4 = printBlock4 & 	"</div>"

printBlock4 = printBlock4 & 	"<div class='row'>"
printBlock4 = printBlock4 & 		"<div class='col-md-12 center-block' style='display:block; overflow:hidden; margin-bottom:40px !important; width:100%;'>"

printBlock4 = printBlock4 & 			"<img src='" & imagePath & "' style='width:500px !important; height:auto !important; margin: auto; '>"

printBlock4 = printBlock4 & 		"</div>"
printBlock4 = printBlock4 & 	"</div>"

printBlock4 = printBlock4 & 	"<div class='row' style='margin-bottom:20px !important;'>"
printBlock4 = printBlock4 & 		"<div class='col-xs-12'>"
printBlock4 = printBlock4 & 				"<h4 class='text-center pageTitle' style='text-transform:uppercase;'>" & lblVersionText & " SCORES</h4>"
printBlock4 = printBlock4 & 		"</div>"
printBlock4 = printBlock4 & 	"</div>"

printBlock4 = printBlock4 &  displayScoresResponsive3

'printBlock4 = printBlock4 & "</div>"
printBlock4 = printBlock4 & "<p class='pageNumbers'>4</p>"
printBlock4 = printBlock4 & "</div>"



printBlock5 = printBlock5 & "<div class='page_break'></div>"

printBlock5 = printBlock5 & printStylePages


printBlock6 = printBlock6 & "<div class='page_break'></div>"

printBlock6 = printBlock6 & "<div class='pageNumberContainer'>"
printBlock6 = printBlock6 & "<div class='containter-fluid visible-print-block printablePageContainer pgLast'>"
printBlock6 = printBlock6 & 				"<h4 class='text-center pageTitle' style='margin-bottom:30px; text-align:center;'>" & languageGetText(18, "reportPg3_1", activeLanguage) & "</h4>"
printBlock6 = printBlock6 & 		"<div style='width:32%; float:left; text-align:right;'>"
printBlock6 = printBlock6 & 			"<h3>" & languageGetText(18, "closeTextSnippet", activeLanguage) & "</h3>"
printBlock6 = printBlock6 & 		"</div>"

printBlock6 = printBlock6 & 		"<div style='width: 65%; float:right; text-align:justify;'>"
printBlock6 = printBlock6 & 				"<p>" & languageGetText(23, "results_asi_ctext", activeLanguage) & "</p>"
printBlock6 = printBlock6 & 		"</div>"


printBlock6 = printBlock6 & 		"<div style='margin-top:400px;border-top:1px solid #ccc; padding-top:20px !important; text-align:center; width:100%; display:block; height:auto;clear:both;'>"
printBlock6 = printBlock6 & 			"<p class='noSpace'>If you have any questions, please feel free to contact us.</p>"
printBlock6 = printBlock6 & 			"<p class='noSpace'>Connective Leadership Institute</p>"
printBlock6 = printBlock6 & 			"<p class='noSpace'>1-626-584-5800</p>"
'changed from cli@ 02072020
printBlock6 = printBlock6 & 			"<p class='noSpace'>tech@connectiveleadership.com</p>"
printBlock6 = printBlock6 & 			"<p class='noSpace'>www.ConnectiveLeadership.com</p>"
printBlock6 = printBlock6 & 			"<br>"
printBlock6 = printBlock6 & 			"<p class='noSpace'>&copy; 2017 Jean Lipman-Blumen | All rights reserved</p>"
printBlock6 = printBlock6 & 		"</div>"

printBlock6 = printBlock6 & "</div>"

printBlock6 = printBlock6 & "<p class='pageNumbers'>23</p>"
printBlock6 = printBlock6 & "</div>"

if lblVersion = "13R" or  lblVersion = "13AR" then
else
	printBlock6 = ""
end if

%>

<%
htmlStart = "<html><head><meta http-equiv='Content-Type' content='text/html; charset=utf-8'/><meta charset='utf-8'><link rel='stylesheet' type='text/css' href='https://assess.connectiveleadership.com/css/printMedia3.css'><style>@page { sheet-size: letter; }"
htmlStart = htmlStart & "</style></head><body>"
htmlEnd = "</body></html>"
printedPrepText = "<p><strong>" & prepText & "</strong><br>" & gcText & "<br>" & dateText & "</p>"
formatCenterBegin = "<div style='text-align:center; width:100%'>"
formatCenterEnd = "</div>"
formatPageBreak = "<div style='page-break-before:always;'></div>"
resultFile = Server.MapPath("/results/html") & "\output_" & ID & "_" & token & ".html"
dim fS,fStream
set fS=Server.CreateObject("ADODB.Stream")


'fS.Mode = adModeReadWrite
fS.Open
fS.Type = 2
fS.Charset = "UTF-8"
fS.Position = 0

fStream = htmlStart & formatCenterBegin & printBlock1 & printBlock2 & printBlock3 & printBlock4 & printBlock5 & printBlock6 & htmlEnd
fS.WriteText fStream
fS.SavetoFile resultFile,2

fS.close
set fS=nothing
set fStream=nothing

set rsDB = Server.CreateObject("ADODB.Recordset")
SQL = "SELECT userinfo.pdfToken, userinfo.ID FROM instruments.userinfo WHERE userinfo.ID = '" & ID & "'"
rsDB.Open SQL, instConn, 1, 3
rsDB("pdfToken") = "queued_" & token
rsDB.Update
rsDB.Close

'response.write(progressCookie)

'dim destinationURL

'destinationURL = "/instruments/generatePDF3.php?ID=" & ID & "&lastName=" & lastNameSan & "&lbl=" & lblVersion & "&token=" & token & "&routineState=" & progressCookie & "&gc=" & groupCode & "&emailPDF=1&pdfJob=" & pdfJob & "&currentJob=" & currentJob & "&batchTotal=" & batchTotal

'Response.Cookies("routineState" & token) = progressCookie
'Response.Redirect(destinationURL)

%>
<!DOCTYPE html>
<html>
<head>
<%


%>

<title></title>
</head>
<body>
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
			temp = "<p>" & languageGetText(19, "Results_strength6", activeLanguage) & "</p><hr>"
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
