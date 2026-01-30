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
'	displayScoresResponsive()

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
	dim scores(4,10)'  0=name, 1=style score, 2=standard dev, 3=style number ID (1-9), 4=tier group (1 - max of 9)

if responsiveUpdate = 1 then
	scores(0,0) = languageGetText(23, "results_heading10", activeLanguage)
	scores(0,1) = languageGetText(23, "resultsHeadingFull1", activeLanguage)
	scores(0,2) = languageGetText(23, "resultsHeadingFull2", activeLanguage)
	scores(0,3) = languageGetText(23, "resultsHeadingFull3", activeLanguage)
	scores(0,4) = languageGetText(23, "resultsHeadingFull4", activeLanguage)
	scores(0,5) = languageGetText(23, "resultsHeadingFull5", activeLanguage)
	scores(0,6) = languageGetText(23, "resultsHeadingFull6", activeLanguage)
	scores(0,7) = languageGetText(23, "resultsHeadingFull7", activeLanguage)
	scores(0,8) = languageGetText(23, "resultsHeadingFull8", activeLanguage)
	scores(0,9) = languageGetText(23, "resultsHeadingFull9", activeLanguage)
	scores(0,10) = languageGetText(23, "results_heading10", activeLanguage)
	spacerPad = ""

	else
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
end if
'		else
'			imgOpen = "<img src='" & getServerImageUrl() & "instruments/images/" & session("language")
'			imgClose = ".gif' border='0'>"

'			for c = 1 to 10' set foreign language result labels
'				scores(0,c) = imgOpen & "/results_" & c & imgClose
'			next

'			set spacer for style value
'			if session("language") = "english" then spacerPad = ""'<br><img src='" & getServerImageUrl() & "images/spacer.gif' width='1' height='2'>"
'			if session("language") = "thai" then spacerPad = "<br><img src='" & getServerImageUrl() & "images/spacer.gif' width='1' height='2'>"

'	end if ' session("language") = "usa"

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

	sub ScoresToTiers()	' move the sorted scores into tiers of 0.5
		highScore = scores(1,1)
		scores(4,1) = 1
		tierCounter = 1
		currentHighValue = scores(1,1)
		for c = 1 to 9
			valueDiff = currentHighValue - scores(1,c)
			if valueDiff <= 0.5 then
				scores(4,c) = tierCounter
			else
				scores(4,c) = tierCounter + 1
				tierCounter = tierCounter + 1
				currentHighValue = scores(1,c)
			end if
		next
	end sub


 function tiersCell()
	maxTiers = scores(4,9)
	tiersCell = tiersCell & "<div class='row'><div class='col-md-12'>"
	x = 1
	xx = 1
	for tier = 1 to maxTiers
	tiersCell = tiersCell & "<div class='panel panel-default'>"
	tiersCell = tiersCell & "<div class='panel-heading'>"
	tiersCell = tiersCell & "<h2>Tier " & tier & "</h2></div>"
	tiersCell = tiersCell & "<div class='panel-body'>"

		for s = 1 to 9
			if ( scores(4,s) = tier ) then
				tiersCell = tiersCell & "<p>" & scores(0,s) & " <span class='label label-primary'>" & scores(1,s) & "</label></p>"
			end if
		next
		tiersCell = tiersCell & "</div></div>"


	next
	tiersCell = tiersCell & "</div></div>"

end function

	function displayTieredNavTabs()
        maxTiers = scores(4,9)
		displayTieredNavTabs = displayTieredNavTabs & "<li class='dropdown'><a class='dropdown-toggle' data-toggle='dropdown' href='#''>Your Report <span class='caret'></span></a><ul class='dropdown-menu'>"
		for c = 1 to maxTiers
''			if c = 1 then firstTab = " active "
''            displayTieredNavTabs = displayTieredNavTabs & "<li class='" & firstTab & "' role='presentation'><a href='#tabcontent" & c & "' aria-controls='tier'" & c & " role='tab' data-toggle='tab'>Tier " & c & "</a></li>"
 ''           firstTab = ""
			displayTieredNavTabs = displayTieredNavTabs & "<li><a href='#tabcontent" & c & "' data-toggle='tab'>Tier " & c & " Styles</a></li>"
		next
		displayTieredNavTabs = displayTieredNavTabs & "</ul></li>"
	end function


	function displayTieredTabContent()
        maxTiers = scores(4,9)
		for tab = 1 to maxTiers
			'if tab = 1 then firstTab = " in active "
			displayTieredTabContent = displayTieredTabContent & "<div style='padding-top:0px;' role='tabpanel' class='tab-pane fade " & firstTab & " fade in' id='tabcontent" & tab & "'>" & printBanner & ""

			displayTieredTabContent = displayTieredTabContent & "<div class='panel panel-default'style='border-top:0px;'><div class='panel-heading'>"

			firstTab = ""

			displayTieredTabContent = displayTieredTabContent & "<div style='margin-bottom:0px;'>"

			displayTieredTabContent = displayTieredTabContent & "<h3>Tier " & tab & " Styles</h3>"
			displayTieredTabContent = displayTieredTabContent & "<ul class='nav nav-pills' role='tablist' style='margin-top:10px;'>"
			firstPillTab = " active "
			for s = 1 to 9
				if ( scores(4,s) = tab ) then
					displayTieredTabContent = displayTieredTabContent & " <li role='presentation' class='" & firstPillTab & "'><a href='#styleContent" & s & "' aria-controls='home' role='tab' data-toggle='tab'>" & scores(0,s) & " " & scores(1,s) & "</a></li>"
					firstPillTab = " "
				end if
			next
			displayTieredTabContent = displayTieredTabContent & "</ul>"
			displayTieredTabContent = displayTieredTabContent & "</div></div>"


			firstPillContent = " in active "
			displayTieredTabContent = displayTieredTabContent & "<div class='panel-body'><div class='tab-content'>"
			for s = 1 to 9
				if ( scores(4,s) = tab ) then
					displayTieredTabContent = displayTieredTabContent & "<div role='tabpanel' class='tab-pane fade " & firstPillContent & "' id='styleContent" & s & "'>"

					displayTieredTabContent = displayTieredTabContent & "<div class='col-lg-12'><div class='well'>"
					displayTieredTabContent = displayTieredTabContent & "<img class='img-responsive' style='float:right;' src='" & getServerImageUrl() & "images/modelStyle" & scores(3,s) & ".png' width='188' height='auto' alt='" & scores(0,s) & "Style'>"
					displayTieredTabContent = displayTieredTabContent & "<h1 class='pill-header'>" & languageGetText(23, "resultsHeadingFull" & scores(3,s), activeLanguage) & " <small>(" & scores(1,s) & ")</small></h1>"
					displayTieredTabContent = displayTieredTabContent & "<h3 style='text-transform:uppercase;'>" & snapshotTitle & "</h3>"
					displayTieredTabContent = displayTieredTabContent & "<p>" & bulletPreface & "</p>"
					displayTieredTabContent = displayTieredTabContent & "<ul>"

					set rsDB9 = Server.CreateObject("ADODB.Recordset")
					'SQL = "SELECT * from language.foreign_text WHERE page_id = '" & feedbackPageID & "' AND section_code LIKE 'snapshot" & s & "_%' "
					SQL = "SELECT COUNT(*) AS numSnaps FROM language.foreign_text WHERE page_id = 19 AND section_code LIKE '%snapshot" & scores(3,s) & "_%'"
					rsDB9.Open SQL, languageConn,1,3
					if not rsDB9.Eof then iTotalRecords = rsDB9.Fields("numSnaps")

					for snap = 1 to iTotalRecords
						displayTieredTabContent = displayTieredTabContent & "<li>" & languageGetText(19, "snapshot" & scores(3,s) & "_" & snap, activeLanguage) & "</li>"
					Next
					rsDB9.Close

					displayTieredTabContent = displayTieredTabContent & "</ul>"
					displayTieredTabContent = displayTieredTabContent & "</div></div>"


					displayTieredTabContent = displayTieredTabContent & "<div class='col-lg-12'>"
					displayTieredTabContent = displayTieredTabContent & "<h3>" & languageGetText(18, "titleBenefits", activeLanguage) & "</h3>"

					' Benefits text
					benefitsText = languageGetText(feedbackPageID, feedbackLbl & "_strength" & scores(3,s), activeLanguage)
					benefitsText = Replace(benefitsText,"<br>","<p>")

					displayTieredTabContent = displayTieredTabContent & "<div class='text-justify benefitsLimitations'><p>" & benefitsText & "</div>"
					displayTieredTabContent = displayTieredTabContent & "</div>"

					displayTieredTabContent = displayTieredTabContent & "<div class='col-lg-12'>"
					displayTieredTabContent = displayTieredTabContent & "<h3>" & languageGetText(18, "titleDrawbacks", activeLanguage) & "</h3>"

					'Drawbacks text
					drawbacksText = languageGetText(feedbackPageID, feedbackLbl & "_limitation" & scores(3,s), activeLanguage)
					drawbacksText = Replace(drawbacksText,"<br>","<p>")

					displayTieredTabContent = displayTieredTabContent & "<div class='text-justify benefitsLimitations'><p><em>" & languageGetText(feedbackPageID, "limitText", activeLanguage) & "</em></p>"
					displayTieredTabContent = displayTieredTabContent & "<p>" & drawbacksText & "</div>"

					displayTieredTabContent = displayTieredTabContent & "</div>"
					firstPillContent = " "

					displayTieredTabContent = displayTieredTabContent & "<div class='col-lg-12'>"
					set rsDB8 = Server.CreateObject("ADODB.Recordset")
					SQL = "SELECT * from language.foreign_text WHERE section_code LIKE 'styleQuote" & s & "_%' "
					rsDB8.Open SQL, languageConn,0,1
					counter4 = 1
					while not rsDB8.EOF 'record found
						displayTieredTabContent = displayTieredTabContent & "<div class='text-center quotes alert alert-info'><p>" & languageGetText(18, "styleQuote" & scores(3,s) & "_" & counter4, activeLanguage) & "</p></div>"
						counter4 = counter4 + 1
					rsDB8.MoveNext
					wend
					displayTieredTabContent = displayTieredTabContent & "</div>"

					iteration = scores(3,s)
					select case iteration
							case 6
									maxStrat = 1
							case 7
									maxStrat = 1
							case 3
									maxStrat = 2
							case 4
									maxStrat = 2
							case 5
									maxStrat = 2
							case 1
									maxStrat = 1
							case 8
									maxStrat = 2
							case 9
									maxStrat = 2
							case 2
									maxStrat = 1
							case else
									maxStrat = ""
					end select

					displayTieredTabContent = displayTieredTabContent & "<div class='col-lg-12'><h3>" & languageGetText(18, "devStrat0", activeLanguage) & "</h3><ul>"
					set rsDB8 = Server.CreateObject("ADODB.Recordset")
					SQL = "SELECT TOP " & maxStrat & " * from language.foreign_text WHERE section_code LIKE 'devStrat" & s & "_%' "
					rsDB8.Open SQL, languageConn,0,1
					counter4 = 1
					while not rsDB8.EOF 'record found
						displayTieredTabContent = displayTieredTabContent & "<li><p>" & languageGetText(18, "devStrat" & scores(3,s) & "_" & counter4, activeLanguage) & "</p></li>"
						counter4 = counter4 + 1
					rsDB8.MoveNext
					wend
					displayTieredTabContent = displayTieredTabContent & "</ul>"


					displayTieredTabContent = displayTieredTabContent & "</div></div>"


				end if
			next
			displayTieredTabContent = displayTieredTabContent & "</div>"


			'for s = 1 to 9
			'	displayTieredTabContent = displayTieredTabContent & scores(0,s) & ": " & scores(1,s) & " tab of array=" & scores(4,s) & ", tab = " & tab & "<br>"
			'next

			displayTieredTabContent = displayTieredTabContent & "<footer></div></div></div>"
		next
    end function



	function displayScores(subWidth)
		displayScores = "<div align='center' style='display:block; width: 600px; clear:both; margin:auto;'><center>" & chr(10)
		displayScores = displayScores & "<table width='" & subWidth & "' cellpadding='2' cellspacing='1' border='0' style='width:" & subWidth & "px;'>" & chr(10)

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

	function displayScores2(subWidth)
		displayScores2 = "<div align='center' style='display:block; width: 600px; clear:both; margin:auto;'><center>" & chr(10)
		displayScores2 = displayScores2 & "<table width='" & subWidth & "' cellpadding='2' cellspacing='1' border='0' style='width:" & subWidth & "px;'>" & chr(10)

		newRow = 0

		for c = 0 to 2 ' loop through 9 style scores
			displayScores2 = displayScores2 & "  <tr class='fontLarge'>" & chr(10) ' 1,4,7
			displayScores2 = displayScores2 & "	<td valign='bottom'>" & scores(0,c+1) & "</td>" & chr(10)
			displayScores2 = displayScores2 & "	<td valign='bottom' align='right'>" & scores(1,c+1) & spacerPad & "</td>" & chr(10)
			displayScores2 = displayScores2 & "	<td valign='bottom'>" & scores(2,c+1) & "</td>" & chr(10)
			displayScores2 = displayScores2 & "	<td></td>" & chr(10) ' 2,5,8

			displayScores2 = displayScores2 & "	<td valign='bottom'>" & scores(0,c+4) & "</td>" & chr(10)
			displayScores2 = displayScores2 & "	<td valign='bottom' align='right'>" & scores(1,c+4) & spacerPad & "</td>" & chr(10)
			displayScores2 = displayScores2 & "	<td valign='bottom'>" & scores(2,c+4) & "</td>" & chr(10)
			displayScores2 = displayScores2 & "	<td></td>" & chr(10) ' 3,6,9

			displayScores2 = displayScores2 & "	<td valign='bottom'>" & scores(0,c+7) & "</td>" & chr(10)
			displayScores2 = displayScores2 & "	<td valign='bottom' align='right'>" & scores(1,c+7) & spacerPad & "</td>" & chr(10)
			displayScores2 = displayScores2 & "	<td valign='bottom'>" & scores(2,c+7) & "</td>" & chr(10)
			displayScores2 = displayScores2 & "  </tr>" & chr(10)
		next

		displayScores2 = displayScores2 & "  <tr class='fontLarge'>" & chr(10)
		displayScores2 = displayScores2 & "	<td colspan='5' valign='bottom' align='right'>" & scores(0,10) & "</td><!-- Cumulative Mean-->" & chr(10)
		displayScores2 = displayScores2 & "	<td colspan='1' valign='bottom' align='right'>" & scores(1,0) & spacerPad & "</td>" & chr(10)
		displayScores2 = displayScores2 & "	<td colspan='5' valign='bottom' align='left'>&nbsp;" & scores(2,0) & spacerPad & "</td>" & chr(10)
		displayScores2 = displayScores2 & "  </tr>" & chr(10)
		displayScores2 = displayScores2 & "</table></center></div>"

	end function


		function displayScoresResponsive1()
		displayScoresResponsive1 = displayScoresResponsive1 & "<div><table align='center' class='table visible-sm visible-md visible-lg visible-print table-condensed table-responsive'>" & chr(10)
		newRow = 0
		for c = 0 to 2 ' loop through 9 style scores
			displayScoresResponsive1 = displayScoresResponsive1 & "  <tr>" & chr(10) ' 1,4,7
			displayScoresResponsive1 = displayScoresResponsive1 & "	<td>" & scores(0,c+1) & "</td>" & chr(10)
			displayScoresResponsive1 = displayScoresResponsive1 & "	<td align='right'>" & scores(1,c+1) & "</td>" & chr(10)
			displayScoresResponsive1 = displayScoresResponsive1 & "	<td>" & scores(2,c+1) & "</td>" & chr(10)
			displayScoresResponsive1 = displayScoresResponsive1 & "	<td></td>" & chr(10) ' 2,5,8

			displayScoresResponsive1 = displayScoresResponsive1 & "	<td>" & scores(0,c+4) & "</td>" & chr(10)
			displayScoresResponsive1 = displayScoresResponsive1 & "	<td align='right'>" & scores(1,c+4) & "</td>" & chr(10)
			displayScoresResponsive1 = displayScoresResponsive1 & "	<td>" & scores(2,c+4) & "</td>" & chr(10)
			displayScoresResponsive1 = displayScoresResponsive1 & "	<td></td>" & chr(10) ' 3,6,9

			displayScoresResponsive1 = displayScoresResponsive1 & "	<td>" & scores(0,c+7) & "</td>" & chr(10)
			displayScoresResponsive1 = displayScoresResponsive1 & "	<td align='right'>" & scores(1,c+7) & "</td>" & chr(10)
			displayScoresResponsive1 = displayScoresResponsive1 & "	<td>" & scores(2,c+7) & "</td>" & chr(10)
			displayScoresResponsive1 = displayScoresResponsive1 & "  </tr>" & chr(10)
		next

		displayScoresResponsive1 = displayScoresResponsive1 & "  <tr>" & chr(10)
		displayScoresResponsive1 = displayScoresResponsive1 & "	<td colspan='11' align='center'>" & scores(0,10) & " " & scores(1,0) & scores(2,0) & "</td><!-- Cumulative Mean-->" & chr(10)
'		displayScoresResponsive1 = displayScoresResponsive1 & "	<td colspan='1' align='right'>" & scores(1,0) & spacerPad & "</td>" & chr(10)
'		displayScoresResponsive1 = displayScoresResponsive1 & "	<td colspan='5' align='left'>&nbsp;" & scores(2,0) & spacerPad & "</td>" & chr(10)
		displayScoresResponsive1 = displayScoresResponsive1 & "  </tr>" & chr(10)
		displayScoresResponsive1 = displayScoresResponsive1 & "</table></div>"

		displayScoresResponsive1 = displayScoresResponsive1 & "<div class='row'>"
		displayScoresResponsive1 = displayScoresResponsive1 & "<div class='col-md-12 text-center'><div class='alert alert-info'>"
		displayScoresResponsive1 = displayScoresResponsive1 & "<p class='dominant'>" & dominantText & "</p>"

		call ScoresToTiers
		for c = 1 to 9 ' loop through 9 style scores
			if scores(4,c) = 1 then displayScoresResponsive1 = displayScoresResponsive1 & "<p>" & scores(0,c) & " (" & scores(1,c) & ")</p>"
		next
		displayScoresResponsive1 = displayScoresResponsive1 & "</div></div></div>"
	end function


	function displayScoresResponsive2()
				displayScoresResponsive2 = displayScoresResponsive2 & "<div class='visible-xs visible-sm'>" & chr(10)
				newRow = 0
				for c = 0 to 2 ' loop through 9 style scores
					displayScoresResponsive2 = displayScoresResponsive2 & " <div class='row'>" & chr(10) ' 1,4,7
					displayScoresResponsive2 = displayScoresResponsive2 & "	<div class='col-xs-4 col-xs-offset-4 text-left resultsClass "&middleRow&"'>" & scores(0,c+1) & "</div>" & chr(10)
					displayScoresResponsive2 = displayScoresResponsive2 & "	<div class='col-xs-1 text-right resultsClass "&middleRow&"'>" & scores(1,c+1) & scores(2,c+1) &"</div>" & chr(10)
					displayScoresResponsive2 = displayScoresResponsive2 & " </div>" & chr(10) ' 1,4,7

					displayScoresResponsive2 = displayScoresResponsive2 & " <div class='row'>" & chr(10) ' 1,4,7
					displayScoresResponsive2 = displayScoresResponsive2 & "	<div class='col-xs-4 col-xs-offset-4 text-left resultsClass "&middleRow&"'>" & scores(0,c+4) & "</div>" & chr(10)
					displayScoresResponsive2 = displayScoresResponsive2 & "	<div class='col-xs-1 text-right resultsClass "&middleRow&"'>" & scores(1,c+4) & scores(2,c+4) &"</div>" & chr(10)
					displayScoresResponsive2 = displayScoresResponsive2 & " </div>" & chr(10) ' 1,4,7

					displayScoresResponsive2 = displayScoresResponsive2 & " <div class='row'>" & chr(10) ' 1,4,7
					displayScoresResponsive2 = displayScoresResponsive2 & "	<div class='col-xs-4 col-xs-offset-4 text-left resultsClass "&middleRow&"'>" & scores(0,c+7) & "</div>" & chr(10)
					displayScoresResponsive2 = displayScoresResponsive2 & "	<div class='col-xs-1 text-right resultsClass "&middleRow&"'>" & scores(1,c+7) & scores(2,c+7) & "</div>" & chr(10)
					displayScoresResponsive2 = displayScoresResponsive2 & "  </div>" & chr(10)
					next

				displayScoresResponsive2 = displayScoresResponsive2 & "  <div class='row'>" & chr(10)
				displayScoresResponsive2 = displayScoresResponsive2 & "	<div class='col-xs-5 col-xs-offset-3 text-left'>" & scores(0,10) & " </div><!-- Cumulative Mean-->" & chr(10)
				displayScoresResponsive2 = displayScoresResponsive2 & "	<div class='col-xs-4 text-right resultsClass'>" & scores(1,0) & scores(2,0) & "</div><!-- Cumulative Mean-->" & chr(10)
		'		displayScoresResponsive2 = displayScoresResponsive2 & "	<td colspan='1' align='right'>" & scores(1,0) & spacerPad & "</td>" & chr(10)
		'		displayScoresResponsive2 = displayScoresResponsive2 & "	<td colspan='5' align='left'>&nbsp;" & scores(2,0) & spacerPad & "</td>" & chr(10)
				displayScoresResponsive2 = displayScoresResponsive2 & "  </div>" & chr(10)
				displayScoresResponsive2 = displayScoresResponsive2 & " </div>"
	end function


		function displayScoresResponsive3()
		displayScoresResponsive3 = displayScoresResponsive3 & "<div style='background-color:#2d4173;'><table align='center' class='table table-responsive printTable'>" & chr(10)
		newRow = 0
		for c = 0 to 2 ' loop through 9 style scores
			displayScoresResponsive3 = displayScoresResponsive3 & "  <tr>" & chr(10) ' 1,4,7
			displayScoresResponsive3 = displayScoresResponsive3 & "	<td></td>" & chr(10)
			displayScoresResponsive3 = displayScoresResponsive3 & "	<td>" & scores(0,c+1) & "</td>" & chr(10)
			displayScoresResponsive3 = displayScoresResponsive3 & "	<td align='left'>" & scores(1,c+1) & "</td>" & chr(10)
			displayScoresResponsive3 = displayScoresResponsive3 & "	<td>" & scores(2,c+1) & "</td>" & chr(10)
			displayScoresResponsive3 = displayScoresResponsive3 & "	<td></td>" & chr(10) ' 2,5,8

			displayScoresResponsive3 = displayScoresResponsive3 & "	<td></td>" & chr(10)
			displayScoresResponsive3 = displayScoresResponsive3 & "	<td>" & scores(0,c+4) & "</td>" & chr(10)
			displayScoresResponsive3 = displayScoresResponsive3 & "	<td align='left'>" & scores(1,c+4) & "</td>" & chr(10)
			displayScoresResponsive3 = displayScoresResponsive3 & "	<td>" & scores(2,c+4) & "</td>" & chr(10)
			displayScoresResponsive3 = displayScoresResponsive3 & "	<td></td>" & chr(10) ' 3,6,9

			displayScoresResponsive3 = displayScoresResponsive3 & "	<td></td>" & chr(10)
			displayScoresResponsive3 = displayScoresResponsive3 & "	<td>" & scores(0,c+7) & "</td>" & chr(10)
			displayScoresResponsive3 = displayScoresResponsive3 & "	<td align='left'>" & scores(1,c+7) & "</td>" & chr(10)
			displayScoresResponsive3 = displayScoresResponsive3 & "	<td>" & scores(2,c+7) & "</td>" & chr(10)
			displayScoresResponsive3 = displayScoresResponsive3 & "	<td></td>" & chr(10)
			displayScoresResponsive3 = displayScoresResponsive3 & "  </tr>" & chr(10)
		next

		displayScoresResponsive3 = displayScoresResponsive3 & "  <tr>" & chr(10)
		displayScoresResponsive3 = displayScoresResponsive3 & "	<td colspan='15' align='center'>" & scores(0,10) & " " & scores(1,0) & scores(2,0) & "</td><!-- Cumulative Mean-->" & chr(10)
'		displayScoresResponsive3 = displayScoresResponsive3 & "	<td colspan='1' align='right'>" & scores(1,0) & spacerPad & "</td>" & chr(10)
'		displayScoresResponsive3 = displayScoresResponsive3 & "	<td colspan='5' align='left'>&nbsp;" & scores(2,0) & spacerPad & "</td>" & chr(10)
		displayScoresResponsive3 = displayScoresResponsive3 & "  </tr>" & chr(10)
		displayScoresResponsive3 = displayScoresResponsive3 & "</table></div>"

		displayScoresResponsive3 = displayScoresResponsive3 & "<div class='row'>"
		displayScoresResponsive3 = displayScoresResponsive3 & "<div class='col-md-12 text-center' style='margin-top:25px !important;'>"
		displayScoresResponsive3 = displayScoresResponsive3 & "<h4 class='pageTitle' style='text-transform:uppercase;'>" & dominantText & "</h4></div></div>"

		displayScoresResponsive3 = displayScoresResponsive3 & "<div class='row'>"
		displayScoresResponsive3 = displayScoresResponsive3 & "<div class='col-md-12 text-center dominant'>"
		call ScoresToTiers
		for c = 1 to 9 ' loop through 9 style scores
			if scores(4,c) = 1 then displayScoresResponsive3 = displayScoresResponsive3 & "<p>" & scores(0,c) & " (" & scores(1,c) & ")</p>"
		next
		displayScoresResponsive3 = displayScoresResponsive3 & "</div></div></div>"
	end function



		function printStylePages()
		dim pageNumber
		pageNumber = 4
		for c = 1 to 9 ' loop through 9 style scores
			pageNumber = pageNumber + 1
			printStylePages = printStylePages & "<div class='pageNumberContainer'>"
			printStylePages = printStylePages & "<div class='containter-fluid printablePageContainer pgStyles'>"
			printStylePages = printStylePages & "<h4 class='text-center pageTitle' style='margin-bottom:10px; text-align:center; text-transform:uppercase;'>" & lblVersionText & " SUMMARY</h4>" & chr(10)

			printStylePages = printStylePages & "<div class='row' style='display: block; padding-bottom:5px;border-bottom:1px solid #ccc;margin-bottom:10px;'>" & chr(10)
			printStylePages = printStylePages & "<div class='col-xs-9' style='width:74%; float:left; text-align:left;'>" & chr(10)
			printStylePages = printStylePages & "<h3>" & scores(0,c) & " (" & scores(1,c) & ")</h3> " & chr(10)
			printStylePages = printStylePages & "<p style='font-size:1.1em; padding-top:5px; margin-top:0px !important;margin-bottom:10px !important;'><span style='text-transform:uppercase;'>" & snapshotTitle & "</span><br>" & bulletPreface & "</p>" & chr(10)

			printStylePages = printStylePages & "<ul class='pgStyles'>" & chr(10)

			set rsDB9 = Server.CreateObject("ADODB.Recordset") 'insert snapshot items
			SQL = "SELECT * from language.foreign_text WHERE page_id = '" & feedbackPageID & "' AND section_code LIKE 'snapshot" & c & "%%' "
			rsDB9.Open SQL, languageConn,0,1
			counter3 = 1
			while not rsDB9.EOF 'record found
				printStylePages = printStylePages & "<li><p>" & languageGetText(feedbackPageID, "snapshot" & scores(3,c) & "_" & counter3, activeLanguage) & "</p></li>"
				counter3 = counter3 + 1
			rsDB9.MoveNext
			wend
			printStylePages = printStylePages & "</ul>" & chr(10)

			printStylePages = printStylePages & "</div><div class='col-xs-3' style='width:24%; float:right;'><img class='img-responsive' style='float:right; width:188px; height:auto;' src='" & getServerImageUrl() & "images/modelStyle" & scores(3,c) & ".png' width='188' height='auto' alt='" & scores(0,c) & "Style'></div>"

			printStylePages = printStylePages & "</div>" & chr(10)



			printStylePages = printStylePages & "<div style='width:48%;float:left; clear:left;padding-bottom:5px !important;'>"

			'Benefits title
			printStylePages = printStylePages & "<p style='font-size:1.0em; padding-top:0px !important; padding-bottom:0px !important;margin-bottom:0px !important;'>" & languageGetText(18, "titleBenefits", activeLanguage) & "</p>"

			' Benefits text
			benefitsText = languageGetText(feedbackPageID, feedbackLbl & "_strength" & scores(3,c), activeLanguage)
			benefitsText = Replace(benefitsText,"<br>","<p>")
			printStylePages = printStylePages & "<div class='benefitsLimitations'><p>" & benefitsText & "</div>"

			printStylePages = printStylePages & "</div>"
			printStylePages = printStylePages & "<div style='width:48%; float:right; clear:none;padding-bottom:5px !important;'>"


			'Drawbacks title
			printStylePages = printStylePages & "<p style='font-size:1.0em; padding-top:0px !important; padding-bottom:0px !important;margin-bottom:0px !important;'>" & languageGetText(18, "titleDrawbacks", activeLanguage) & "</p>"

			'Drawbacks text
			drawbacksText = languageGetText(feedbackPageID, feedbackLbl & "_limitation" & scores(3,c), activeLanguage)
			drawbacksText = Replace(drawbacksText,"<br>","<p>")
			printStylePages = printStylePages & "<div class='benefitsLimitations'><p><em>" & languageGetText(feedbackPageID, "limitText", activeLanguage) & "</em></p>"
			printStylePages = printStylePages & "<p>" & drawbacksText & "</div>"




			printStylePages = printStylePages & "</div>"



			printStylePages = printStylePages & "<div class='row' style='clear:both;border-top:1x solid #ccc;'>"
			printStylePages = printStylePages & "<div class='col-xs-12 printedQuotes'>"
			set rsDB8 = Server.CreateObject("ADODB.Recordset")
			SQL = "SELECT * from language.foreign_text WHERE section_code LIKE 'styleQuote" & c & "_%' "
			rsDB8.Open SQL, languageConn,0,1
			counter4 = 1
			while not rsDB8.EOF 'record found
				printStylePages = printStylePages & "<p class='printedQuotes' style='margin-top:20px !important;margin-bottom:0px !important;padding-bottom:0px !important;'>" & languageGetText(18, "styleQuote" & scores(3,c) & "_" & counter4, activeLanguage) & "</p>"
				counter4 = counter4 + 1
			rsDB8.MoveNext
			wend
			printStylePages = printStylePages & "</div>"
			printStylePages = printStylePages & "</div>"




			printStylePages = printStylePages & "</div>" & chr(10)





'			printStylePages = printStylePages & "</div>" & chr(10)
			printStylePages = printStylePages & "<p class='pageNumbers'>" & pageNumber & "</p>" & chr(10)
			printStylePages = printStylePages & "</div>" & chr(10)



		if lblVersion = "13R" or lblVersion = "13AR" then
			'printStylePages = printStylePages & "<div class='page_break'></div>" & chr(10)
			printStylePages = printStylePages & "<pagebreak  sheet-size='letter'  />" & chr(10)



			printStylePages = printStylePages & "<div class='pageNumberContainer'>"
			printStylePages = printStylePages & "<div class='containter-fluid visible-print-block printablePageContainer pgStyles'>"
			printStylePages = printStylePages & "<div class='row'>" & chr(10)
			printStylePages = printStylePages & "<h4 class='text-center pageTitle' style='margin-bottom:10px !important; text-align:center; text-transform:uppercase;'>" & lblVersionText & " SUMMARY</h4>" & chr(10)
			printStylePages = printStylePages & "</div>" & chr(10)

			printStylePages = printStylePages & "<div class='row' style='border-bottom:1px solid #ccc !important; padding-bottom:20px !important;'>" & chr(10)
			printStylePages = printStylePages & "<div class='col-xs-12'>" & chr(10)
			printStylePages = printStylePages & "<h3 style='text-align:left;'>" & scores(0,c) & " (" & scores(1,c) & ")</h3> " & chr(10)

			iteration = scores(3,c)
			select case iteration
					case 6
							maxStrat = 1
					case 7
							maxStrat = 1
					case 3
							maxStrat = 2
					case 4
							maxStrat = 2
					case 5
							maxStrat = 2
					case 1
							maxStrat = 1
					case 8
							maxStrat = 2
					case 9
							maxStrat = 2
					case 2
							maxStrat = 1
					case else
							maxStrat = ""
			end select



			printStylePages = printStylePages & "<p style='font-size:1.1em !important;margin-top:15px !important;'>" & languageGetText(18, "devStrat0", activeLanguage) & "</p><ul>"


			set rsDB8 = Server.CreateObject("ADODB.Recordset")
			SQL = "SELECT TOP " & maxStrat & " * from language.foreign_text WHERE section_code LIKE 'devStrat" & c & "_%' "
			rsDB8.Open SQL, languageConn,-1
			counter2 = 1
			do while not rsDB8.EOF 'record found
				printStylePages = printStylePages & "<li style='margin-top:15px !important;'><p>" & languageGetText(18, "devStrat" & scores(3,c) & "_" & counter2, activeLanguage) & "</p></li>"
				counter2 = counter2 + 1
			rsDB8.MoveNext
			loop
			printStylePages = printStylePages & "</ul>"




			printStylePages = printStylePages & "</div>" & chr(10)
			printStylePages = printStylePages & "</div>" & chr(10)

			printStylePages = printStylePages & "<div class='row' style='padding-top:20px !important;'>" & chr(10)
			printStylePages = printStylePages & "<div class='col-xs-12'>" & chr(10)
			printStylePages = printStylePages & "<p style='font-size:1.1em !important;margin-bottom:20px !important;'>" & languageGetText(18, "personalReflection0", activeLanguage) & "</p>" & chr(10)
			printStylePages = printStylePages & "<p style='margin-bottom:190px !important;'>When and how do you typically utilize this achieving style? To what effect?</p>" & chr(10)

			printStylePages = printStylePages & "<p style='margin-bottom:190px !important;'>What do you appreciate most about this style?</p>" & chr(10)
			printStylePages = printStylePages & "<p>What would you like to enhance or change about this style?</p>" & chr(10)


			printStylePages = printStylePages & "</div>" & chr(10)
			printStylePages = printStylePages & "</div>" & chr(10)


			pageNumber = pageNumber + 1

			printStylePages = printStylePages & "</div>" & chr(10)
			printStylePages = printStylePages & "<p class='pageNumbers'>" & pageNumber & "</p>" & chr(10)
			printStylePages = printStylePages & "</div>" & chr(10)

		end if
			next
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
			case "13AR"
				getLblText = "Aspirational ASI's"
			case "13O"
				getLblText = "OASI's"
			case "13AO"
				getLblText = "Aspirational OASI's"
			case else
				getLblText = "N/A"
		end select
	end function


	function roundOne(subVal) ' 3/22/2016
		if isNull(subVal) or subVal = "0" or subVal = "" then
			subVal = null'"N/A"
		else
			roundOne = addZero(round(subVal,1))
		end if
	end function


'	function roundOne(subVal) ' 2/2/7
'		if isNull(subVal) or subVal = "0" or subVal = "" then subVal = null'"N/A"
'		if isNumeric(subVal) then roundOne = addZero(round(subVal,1))
'	end function


	function getCompositeSql(subExtraSql,subGroupCode) ' 2/2/2007 Create composite and StanDev at the same time
		getCompositeSql = "SELECT count(demog.ID) AS rCount"
		getCompositeSql = getCompositeSql & ", sum(if(demog.sex=1,1,0)) as genderM"
		getCompositeSql = getCompositeSql & ", sum(if(demog.sex=2,1,0)) as genderF"
		getCompositeSql = getCompositeSql & ", sum(if(demog.sex <> 1 and demog.sex <> 2,1,0)) as genderU "
		getCompositeSql = getCompositeSql & ", avg(demog.age) AS avgAge, avg(demog.completed_education) AS avgEdu "
		getCompositeSql = getCompositeSql & ", StdDev(demog.age) AS sdAge, StdDev(demog.completed_education) AS sdEdu"
		for subC = 1 to 9
			getCompositeSql = getCompositeSql & ", avg(userInfo.style" & subC & ") AS style" & subC
			getCompositeSql = getCompositeSql & ", StdDev(userInfo.style" & subC & ") AS sdStyle" & subC
		next
		getCompositeSql = getCompositeSql & ", avg(userInfo.cMean) AS cMean"
		getCompositeSql = getCompositeSql & ", StdDev(userInfo.cMean) AS sdcMean"
		getCompositeSql = getCompositeSql & " FROM (demog INNER JOIN contact ON demog.ID=contact.ID) INNER JOIN userInfo ON demog.ID=userInfo.ID"

		if subGroupCode = 0 then ' custom build SQL
			getCompositeSql = getCompositeSql & " WHERE (activeRecord=true)"
			else ' single group build
				getCompositeSql = getCompositeSql & " WHERE (activeRecord=true AND groupCode = " & subGroupCode & ")"
		end if
		getCompositeSql = getCompositeSql & subExtraSql

'		Response.Write("<br>getCompositeSql=" & getCompositeSql )
'		Response.flush
	end function

%>
