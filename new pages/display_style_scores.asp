<%
'	ver 7.0 4/12/6
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	<!--#include virtual='/ssi/display_style_scores.asp'-->
	
'	Functions & subs
'	addZero()
'	dim scores(x,x)
'	getScores()
'	sortScores()
'	displayScores()

'	createComposite() ' asset comparison and db composite creation replaced with SQL system 2/5/7
'	getLblText()

'	roundOne() ' 2/2/7
'	getCompositeSql() ' 2/2/7
	
	if isNull(session("language")) or session("language") = "" then session("language") = "usa"
	session("language") = lCase(session("language"))
	
	function addZero(theNumber)
		if isNumeric(theNumber) then
			if theNumber = Int(theNumber) then  'Add .0 to integer scores ex. 4 = 4.0
				theNumber = theNumber & ".0"
			end if
			else
				theNumber = "N/A"
		end if
		addZero = theNumber
	end function
	
'	++++++++++++ Retreive scores and calculate results
	dim scores(3,10)'  0=name, 1=style score, 2=standard dev, 3=style number ID (1-9)

	if session("language") = "usa" then
		scores(0,0) = "Cumulative Mean"
		scores(0,1) = "Intrinsic"
		scores(0,2) = "Competitive"
		scores(0,3) = "Power"
		scores(0,4) = "Personal"
		scores(0,5) = "Social"
		scores(0,6) = "Entrusting"
		scores(0,7) = "Collaborative"
		scores(0,8) = "Contributory"
		scores(0,9) = "Vicarious"
		scores(0,10) = "Cumulative Mean&nbsp;"
		spacerPad = ""
		else
			imgOpen = "<img src='" & getServerImageUrl() & "instruments/images/" & session("language")
			imgClose = ".gif' border='0'>"
			
			for c = 1 to 10' set foreign language result labels
				scores(0,c) = imgOpen & "/results_" & c & imgClose
			next
			
'			set spacer for style value 	
			if session("language") = "english" then spacerPad = ""'<br><img src='" & getServerImageUrl() & "images/spacer.gif' width='1' height='2'>"
			if session("language") = "thai" then spacerPad = "<br><img src='" & getServerImageUrl() & "images/spacer.gif' width='1' height='2'>"
	
	end if ' session("language") = "usa"
	
	sub getScores()
		for c = 1 to 9
			scores(1,c) = rsDB("style" & c)
			scores(3,c) = c ' style number ID
			if isNull(scores(1,c)) then scores(1,c) = 0
			scores(1,c) = formatNumber(scores(1,c),1)
			scores(1,c) = addZero(scores(1,c))
		next
		scores(1,0) = rsDB("cMean")
		if isNull(scores(1,0)) then scores(1,0) = 0
	end sub
	
	sub sortScores() '	sort the scores array and put the highest scores first
		for counter1 = 1 to 9
			high = cdbl(scores(1,counter1))
			doSwitch = false
			
			for counter2 = counter1+1 to 9
				if cdbl(scores(1,counter2)) > high then
					high = cdbl(scores(1,counter2))
	'				highSD = scores(2,counter2)
	'				highID = scores(3,counter2)
					highplace = counter2
					doSwitch = true ' only switch scores if higher value found
				end if
			next
			
			if doSwitch then
				tempname =  scores(0,counter1)
				tempnum =   scores(1,counter1)
				tempSD =	scores(2,counter1)
				tempID =	scores(3,counter1)
				scores(0,counter1) = scores(0,highplace)
				scores(1,counter1) = scores(1,highplace)
				scores(2,counter1) = scores(2,highplace)
				scores(3,counter1) = scores(3,highplace)
				scores(0,highplace) = tempname
				scores(1,highplace) = tempnum
				scores(2,highplace) = tempSD
				scores(3,highplace) = tempID
				doSwitch = false
			end if
		next
	end sub
	
	function displayScores(subWidth)
		displayScores = "<div align='center'><center>" & chr(10)
		displayScores = displayScores & "<table width='" & subWidth & "' cellpadding='2' cellspacing='1' border='0'>" & chr(10)
		displayScores = displayScores & "  <tr>"
		displayScores = displayScores & "	<td width='" & (subWidth-210)/3 & "'><img src='" & getServerImageUrl() & "images/spacer.gif' width='" & (subWidth-210)/3 & "' height='2'></td>" & chr(10)
		displayScores = displayScores & "	<td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='30' height='2'></td>"
		displayScores = displayScores & "	<td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='30' height='2'></td>"
		displayScores = displayScores & "	<td width='15'><img src='" & getServerImageUrl() & "images/spacer.gif' width='15' height='2'></td>"
		displayScores = displayScores & "	<td width='" & (subWidth-210)/3 & "'><img src='" & getServerImageUrl() & "images/spacer.gif' width='" & (subWidth-210)/3 & "' height='2'></td>" & chr(10)
		displayScores = displayScores & "	<td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='30' height='2'></td>"
		displayScores = displayScores & "	<td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='30' height='2'></td>"
		displayScores = displayScores & "	<td width='15'><img src='" & getServerImageUrl() & "images/spacer.gif' width='15' height='2'></td>"
		displayScores = displayScores & "	<td width='" & (subWidth-210)/3 & "'><img src='" & getServerImageUrl() & "images/spacer.gif' width='" & (subWidth-210)/3 & "' height='2'></td>" & chr(10)
		displayScores = displayScores & "	<td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='30' height='2'></td>"
		displayScores = displayScores & "	<td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='30' height='2'></td>"
		displayScores = displayScores & "  </tr>"
		
		newRow = 0
		
		for c = 0 to 2 ' loop through 9 style scores
			displayScores = displayScores & "  <tr class='fontLarge'>" & chr(10) ' 1,4,7
			displayScores = displayScores & "	<td valign='bottom'>" & scores(0,c+1) & "</td>" & chr(10)
			displayScores = displayScores & "	<td valign='bottom' align='right'>" & scores(1,c+1) & spacerPad & "</td>" & chr(10)
			displayScores = displayScores & "	<td valign='bottom'>" & scores(2,c+1) & "</td>" & chr(10)
			displayScores = displayScores & "	<td></td>" & chr(10) ' 2,5,8
			
			displayScores = displayScores & "	<td valign='bottom'>" & scores(0,c+4) & "</td>" & chr(10)
			displayScores = displayScores & "	<td valign='bottom' align='right'>" & scores(1,c+4) & spacerPad & "</td>" & chr(10)
			displayScores = displayScores & "	<td valign='bottom'>" & scores(2,c+4) & "</td>" & chr(10)
			displayScores = displayScores & "	<td></td>" & chr(10) ' 3,6,9
			
			displayScores = displayScores & "	<td valign='bottom'>" & scores(0,c+7) & "</td>" & chr(10)
			displayScores = displayScores & "	<td valign='bottom' align='right'>" & scores(1,c+7) & spacerPad & "</td>" & chr(10)
			displayScores = displayScores & "	<td valign='bottom'>" & scores(2,c+7) & "</td>" & chr(10)
			displayScores = displayScores & "  </tr>" & chr(10)
		next
		
		displayScores = displayScores & "  <tr class='fontLarge'>" & chr(10)
		displayScores = displayScores & "	<td colspan='5' valign='bottom' align='right'>" & scores(0,10) & "</td><!-- Cumulative Mean-->" & chr(10)
		displayScores = displayScores & "	<td colspan='1' valign='bottom' align='right'>" & scores(1,0) & spacerPad & "</td>" & chr(10)
		displayScores = displayScores & "	<td colspan='5' valign='bottom' align='left'>&nbsp;" & scores(2,0) & spacerPad & "</td>" & chr(10)
		displayScores = displayScores & "  </tr>" & chr(10)
		displayScores = displayScores & "</table></center></div>"
		
	end function
	
'	This sub replaced with SQL stanDev feature
'	Keep routine. MySql and SQL server 2000 do not support the stanDev function, only Access
	'sub createComposite(theCounter)' 10/10/2002 ' 2/18/7 function not used, keep for SD calulation info
	'	theCounter = cInt(theCounter)
	'	
'	'	global vars must be set
'	'	dim style(11,2)' 9 scores : 0 = sums, 1 = sd squared - remove style() array
'	'	comCount = 0
'	'	ageCount = 0
'	'	eduCount = 0
'	'	cAge = 0
'	'	sdAge = 0
'	'	cEdu = 0
'	'	sdEdu = 0
'	'	cMean = 0
'	'	sdcMean = 0
	'
'	'	+++++	Populate style(,) array and prepare to calculate StanDev		
	'	do while not rsDB.EOF
	'		for count = 1 to 9 ' get style scores
	'			styleScore =  cdbl(rsDB("style" & count))
	'			style(count,0) = style(count,0) + styleScore
	'			style(count,1) = style(count,1) + (styleScore * styleScore)' standard dev.
	'		next
	'		
'	'		SDev = square root of[ (sum of Xsquared -((sum of X)*(sum of X)/N))/ (N-1)) ]
	'		cMean = cMean + cdbl(rsDB("cMean"))
	'		sdcMean = sdcMean + (rsDB("cMean") * rsDB("cMean"))' standard dev.
	'			
	'		if isNumeric(rsDB("age")) AND rsDB("age") <> 0 then
	'			age = cdbl(rsDB("age"))
	'			cAge = cAge + age
	'			sdAge = sdAge + (age * age)' standard dev.
	'			ageCount = ageCount + 1
	'		end if
	'			
	'		if isNumeric(rsDB("completed_education")) then
	'			comEdu = cdbl( rsDB("completed_education"))
	'			cEdu = cEdu + comEdu
	'			sdEdu = sdEdu + (comEdu * comEdu)' standard dev.
	'			eduCount = eduCount + 1
	'		end if
	'		
	'		comCount = comCount + 1
	'		if theCounter > 0 and comCount => theCounter then exit do
	'		rsDB.MoveNext
	'	loop
'	'	Response.Write("<br>comCount=" & comCount )
'	'	Response.Write("<br>theCounter=" & theCounter )
	'	
'	'	+++++++++++++ average scores
	'	if comCount > 1 then
	'		for c = 1 to 9
	''			SDev = square root of[ (sum of Xsquared -((sum of X)*(sum of X)/N))/ (N-1)) ]
	'			SDev = sqr(1161-((87*87)/9))/(9-1)
	'                  
	'			style(c,1) = round(sqr((style(c,1) - ((style(c,0) * style(c,0)) / comCount)) / (comcount-1)),1)' calculate sDev before calculating style mean
	'			style(c,0) = round((style(c,0) / comCount),1)' average style scores
	''			Response.Write("<br> style" & c & " sDev=" & style(c,1))
	'		next
	'
	'		sdcMean = round(sqr((sdcMean - ((cMean * cMean) / comCount)) / (comcount-1)),2)
	'		cMean = round((cMean / comCount),2)
	'	
	'		else
	'			for c = 1 to 9
	'				style(c,1) = 0
	'			next
	'			sdcMean = 0
	'	end if	
	'		
	'	if ageCount > 1 then
	'		sdAge = round(sqr((sdAge - ((cAge * cAge) / ageCount)) / (ageCount-1)),1)
	'		else
	'			sdAge = 0
	'	end if
	'	if ageCount > 0 then	
	'		cAge = round((cAge / ageCount),1)' age
	'	end if
	'							
	'	if eduCount > 1 then
	'		sdEdu = round(sqr((sdEdu - ((cEdu * cEdu) / eduCount)) / (eduCount-1)),1)
	'		else
	'			sdEdu = 0
	'	end if
	'	if eduCount > 0 then							
	'		cEdu = round((cEdu / eduCount),1)' completed_education
	'	end if
	'
	'end sub
	
	function getLblText(subLblVersion)
		select case subLblVersion
			case "13R"
				getLblText = "ASI's"
			case "13O"
				getLblText = "OASI's"
			case else
				getLblText = "N/A"
		end select
	end function	
	
	
	function roundOne(subVal) ' 2/2/7
		if isNull(subVal) or subVal = "0" or subVal = "" then subVal = null'"N/A"
		if isNumeric(subVal) then roundOne = (round(subVal,1))
	end function
	
	
	function getCompositeSql(subExtraSql,subGroupCode) ' 2/2/2007 Create composite and StanDev at the same time	
		getCompositeSql = "SELECT count(demog.ID) AS rCount"
		getCompositeSql = getCompositeSql & ", avg(demog.age) AS avgAge, avg(demog.completed_education) AS avgEdu "
		getCompositeSql = getCompositeSql & ", StDev(demog.age) AS sdAge, StDev(demog.completed_education) AS sdEdu"
		for subC = 1 to 9
			getCompositeSql = getCompositeSql & ", avg(userInfo.style" & subC & ") AS style" & subC
			getCompositeSql = getCompositeSql & ", StDev(userInfo.style" & subC & ") AS sdStyle" & subC
		next
		getCompositeSql = getCompositeSql & ", avg(userInfo.cMean) AS cMean"
		getCompositeSql = getCompositeSql & ", StDev(userInfo.cMean) AS sdcMean"
		getCompositeSql = getCompositeSql & " FROM (instruments.demog INNER JOIN instruments.contact ON demog.ID=contact.ID) INNER JOIN instruments.userInfo ON demog.ID=userInfo.ID"
		
		if subGroupCode = 0 then ' custom build SQL
			getCompositeSql = getCompositeSql & " WHERE (activeRecord=1)"
			else ' single group build
				getCompositeSql = getCompositeSql & " WHERE (activeRecord=1 AND groupCode = " & subGroupCode & ")"
		end if
		getCompositeSql = getCompositeSql & subExtraSql
		
'		Response.Write("<br>getCompositeSql=" & getCompositeSql )
'		Response.flush
	end function
	
%>