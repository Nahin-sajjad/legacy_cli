<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

	Response.Buffer = true

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		Response.Redirect("inventory_iderr.asp")
	end if
	
	if not session("asiAllowed") and not session("oasiAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then Response.Redirect("login_inventory.asp?task=logout")
	if not session("section1OK") then Response.Redirect("info.asp?task=error")
	'response.write "<br><font color='orange'>section2index=" & session("section2index") & "</font>":response.end 'jwdel
	if session("section2index") < 1 then Response.Redirect("info.asp?task=error")
	
	if session("groupCode") = "9001" then
		call saveTmpInstrumentsData() 'save the session variables
		Response.Redirect("section2_factor.asp")' factor analysis project 12/12/01
	end if
	
	userSex = Request.QueryString("userSex")' Megan Beyer ASI male/female project 2/18/04
	if session("groupCode") = "9750" or session("groupCode") = "9751" then
		call saveTmpInstrumentsData() 'save the session variables
		Response.Redirect("section2_megan.asp?userSex=" & userSex)' Megan Beyer ASI male/female project 2/18/04
	end if
	
	'response.write "<br><font color='orange'>invTmpInstrumentsTaken=?" & "</font>":response.end 'jwdel
	'response.write "<br><font color='orange'>invTmpInstrumentsTaken=" & invTmpInstrumentsTaken() & ", invTmpIinstrumentsSect2Taken=" & invTmpIinstrumentsSect2Taken() & "</font>":response.end 'jwdel
	
	'check if no section 3
	dim skipSect3: skipSect3="n"
	if not isNull(session("groupCode")) and isNumeric(session("groupCode")) then
		set rsDBns = Server.CreateObject("ADODB.Recordset")
		SQL = "SELECT infoInfo.skipSect3 FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE info.groupCode=" & session("groupCode")
		rsDBns.Open SQL, logConn,0,1
		if not rsDBns.BOF and not rsDBns.EOF then 'record found
			skipSect3=rsDBns("skipSect3") & ""
			rsDBns.Close
			set rsDBns = Nothing
		end if
	end if
	if skipSect3="y" then skipSect3=true else skipSect3=false
	
	'check if already processed section 2 and 3
	if invTmpInstrumentsTaken() then
		'already processed sections 2 and 3
		call saveTmpInstrumentsData() 'save the session variables
'		response.write ("in sec 2"):response.end 'jwdel
		Response.Redirect("confirm.asp")
	end if
	if invTmpIinstrumentsSect2Taken() then
		'already processed section 2
		call saveTmpInstrumentsData() 'save the session variables
		if skipSect3 then Response.Redirect("process.asp")
		Response.Redirect("section3.asp")
	end if

	Response.ExpiresAbsolute = Now() - 1
	Response.Expires = 0
	Response.CacheControl = "no-cache"
	
	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language")
	imgClose = ".gif' border='0'>"

	if session("groupTypeID") = 2 then session("language") = "usa" ' 360 feedback group in English only
	call saveTmpInstrumentsData() 'save the session variables				
	
'	set spacer for questions	
	if session("language") = "thai" then spacerPad = "<img src='../images/spacer.gif' width='1' height='5'><br>"
	
	formSubmit = "images/button_next_five.gif"
	formSubmitHover = "images/button_next_five_hover.gif"
	formSubmitSection2 = "images/button_section2.gif"
	formSubmitHoverSection2 = "images/button_section2_hover.gif"
	 
	dim inventory(45)' array for qNums on this version - ASI, OASI, A-ASI, A-OASI, 360EF, 360EM	
	textCount = 28
	dim section2()
	redim section2(textCount)
	if session("language") = "usa" then
		section2(1) = "This organization rewards people:"
		section2(2) = "&nbsp;&nbsp;Never"
		section2(3) = "Always&nbsp;&nbsp;"
		section2(4) = "Please answer question number"
		section2(5) = "<a href=""javascript:submitBatch('" & session("section2index") & "')"" onMouseOver=""submit_next_five.src=button_next_five_hover.src"" onMouseOut=""submit_next_five.src=button_next_five.src""><img src='images/button_next_five.gif' alt='Submit this section' border='0' align='center' name='submit_next_five'></a>"
		section2(6) = "<a href=""javascript:submitBatch('" & session("section2index") & "')"" onMouseOver=""submit_section2.src=button_section2_hover.src"" onMouseOut=""submit_section2.src=button_section2.src""><img src='images/button_section2.gif' alt='Finish section 2' border='0' align='center' name='submit_section2'></a>"
		section2(7) = "Seven Answer Choices Ranging from Never to Always."
'		section2(8) = "Fill in the bubble that you aspire to be the description of your future behavior:"
		section2(8) = ""
		section2(9) = "The person I am describing,"
'		section2(10) = "Fill in the bubble that you aspire to be the description of"
		section2(10) = ""
'		section2(11) = "future behavior:"
		section2(11) = ""
'		section2(12) = "In the future, this organization should reward people:"
		section2(12) = ""
		section2(13) = "Fill in the bubble that you"
		section2(14) = "<b><font color='red'>aspire</font></b>"
		section2(15) = "to be the description of your"
		section2(16) = "<b><font color='red'>future</font></b>"
		section2(17) = "behavior:"
		section2(18) = "In the"
		section2(26) = "<b><font color='red'>future</font></b>"
		section2(27) = ", this organization"
		section2(19) = "<b><font color='red'>should</font></b>"
		section2(20) = "reward people:"
		section2(21) = "Fill in the bubble that you"
		section2(22) = "<b><font color='red'>aspire</font></b>"
		section2(23) = "to be the description of"
		section2(24) = "<b><font color='red'>future</font></b>"
		section2(25) = "behavior:"
		section2(28) = "<p><center><b><font color='red'>This Assessment was already started.<br>You have been directed to the page where the Assessment left off.</font></b><br>&nbsp;<br></center>"
	
		
		
		select case session("lblVersion")
			case "13EM" ' Male 360 ASI inventory questions
				qNumHeader = "<b>" & section2(9) & " " & session("focalPersonName") & ":</b>" ' text on top of block of qNums
				
				inventory(1) = "Is most gratified when he has solved a tough problem"
				'inventory(1) = "Is most gratified when " & session("focalPersonName") & " has solved a tough problem"
				inventory(2) = "Gets to know important people in order to succeed"
				inventory(3) = "Achieves goals through contributing to the success of others"
				inventory(4) = "Believes winning is the most important thing"
				inventory(5) = "Looks for assistance when he wants to achieve something"
				'inventory(5) = "Looks for assistance when " & session("focalPersonName") & " wants to achieve something"
				
				inventory(6) = "Works hard to achieve so people will think well of him"
				'inventory(6) = "Works hard to achieve so people will think well of " & session("focalPersonName")
				inventory(7) = "Wants to be the leader"
				inventory(8) = "Likes to take on a challenging task more than anything else"
				inventory(9) = "Prefers a team approach to an individual one when faced with a task"
				inventory(10) = "Seeks out leadership positions"
				
				inventory(11) = "Believes winning in competition is the most thrilling thing that can be imagined"
				inventory(12) = "Feels the successes or failures of those close to him as if they were his own"
				'inventory(12) = "Feels the successes or failures of those close to " & session("focalPersonName") & " as if they were " & session("focalPersonName") & "'s own"
				inventory(13) = "Strives to achieve so that he will be well liked"
				'inventory(13) = "Strives to achieve so that " & session("focalPersonName") & " will be well liked"
				inventory(14) = "The more competitive the situation, the better he likes it"
				'inventory(14) = "The more competitive the situation, the better " & session("focalPersonName") & " likes it"
				inventory(15) = "Believes real team effort is the best way for him to get a job done"
				'inventory(15) = "Believes real team effort is the best way for " & session("focalPersonName") & " to get a job done"
				
				inventory(16) = "Achieves by guiding others toward their goals"
				inventory(17) = "Feels that the most exciting thing is working on a tough problem"
				inventory(18) = "Seeks guidance when he has a task to accomplish"
				'inventory(18) = "Seeks guidance when " & session("focalPersonName") & " has a task to accomplish"
				inventory(19) = "Has a sense of failure when those he cares about do poorly"
				'inventory(19) = "Has a sense of failure when those " & session("focalPersonName") & " cares about do poorly"
				inventory(20) = "Develops some relationships with others to get what he needs to succeed"
				'inventory(20) = "Develops some relationships with others to get what " & session("focalPersonName") & " needs to succeed"
				
				inventory(21) = "Seeks positions of authority"
				inventory(22) = "Is not happy if he does not come out on top in a competitive situation"
				'inventory(22) = "Is not happy if " & session("focalPersonName") & " does not come out on top in a competitive situation"
				inventory(23) = "Achieves by coaching others to their own successes"
				inventory(24) = "Believes group effort is the most effective means to accomplishment"
				inventory(25) = "Looks for support from others when undertaking a new task"
				
				inventory(26) = "Establishes some relationships for the benefits they bring"
				inventory(27) = "Tries to be successful at what he does so that he will be respected"
				'inventory(27) = "Tries to be successful at what " & session("focalPersonName") & " does so that " & session("focalPersonName") & " will be respected"
				inventory(28) = "Wants to take charge when working with others"
				inventory(29) = "When a loved one succeeds, the person I am describing also has a sense of accomplishment although he makes no direct contribution"
				'inventory(29) = "When a loved one succeeds, " & session("focalPersonName") & " also has a sense of accomplishment although " & session("focalPersonName") & " makes no direct contribution"
				inventory(30) = "Strives to achieve in order to gain recognition"
				
				inventory(31) = "Looks for reassurance from others when making decisions"
				inventory(32) = "Feels the greatest accomplishment is when the people he loves achieve their goals"
				'inventory(32) = "Feels the greatest accomplishment is when the people " & session("focalPersonName") & " loves achieve their goals"
				inventory(33) = "Goes out of his way to work on challenging tasks"
				'inventory(33) = "Goes out of " & session("focalPersonName") & "'s way to work on challenging tasks"
				inventory(34) = "Succeeds by taking an active part in helping others achieve success"
				inventory(35) = "Uses his relationships with others to get things done"
				'inventory(35) = "Uses " & session("focalPersonName") & "'s relationships with others to get things done"
				
				inventory(36) = "Believes that working with others brings out his best efforts"
				'inventory(36) = "Believes that working with others brings out " & session("focalPersonName") & "'s best efforts"
				inventory(37) = "Selects competitive situations because he does better when he competes"
				'inventory(37) = "Selects competitive situations because " & session("focalPersonName") & " does better when " & session("focalPersonName") & " competes"
				inventory(38) = "Is excited about being the person in charge"
				inventory(39) = "Works to accomplish his goals to gain the admiration of others"
				'inventory(39) = "Works to accomplish " & session("focalPersonName") & "'s goals to gain the admiration of others"
				inventory(40) = "Establishes a relationship with one person in order to get to know others"
				
				inventory(41) = "Achieves by helping others to learn how to get what they want"
				inventory(42) = "Feels a sense of accomplishment through the accomplishments of others"
				inventory(43) = "Feels the greatest satisfaction comes from breaking through to the solution of a new problem"
				inventory(44) = "Goes for help when he encounters a difficult problem"
				'inventory(44) = "Goes for help when " & session("focalPersonName") & " encounters a difficult problem"
				inventory(45) = "His best achievements occur from working with others"
				'inventory(45) = "" & session("focalPersonName") & "'s best achievements occur from working with others"

			case "13EF" ' Female 360 ASI inventory questions
				qNumHeader = "<b>The person I am describing, " & session("focalPersonName") & ":</b>" ' text on top of block of qNums

				inventory(1) = "Is most gratified when she has solved a tough problem"
				'inventory(1) = "Is most gratified when " & session("focalPersonName") & " has solved a tough problem"
				inventory(2) = "Gets to know important people in order to succeed"
				inventory(3) = "Achieves goals through contributing to the success of others"
				inventory(4) = "Believes winning is the most important thing"
				inventory(5) = "Looks for assistance when she wants to achieve something"
				'inventory(5) = "Looks for assistance when " & session("focalPersonName") & " wants to achieve something"
				
				inventory(6) = "Works hard to achieve so people will think well of her"
				'inventory(6) = "Works hard to achieve so people will think well of " & session("focalPersonName")
				inventory(7) = "Wants to be the leader"
				inventory(8) = "Likes to take on a challenging task more than anything else"
				inventory(9) = "Prefers a team approach to an individual one when faced with a task"
				inventory(10) = "Seeks out leadership positions"
				
				inventory(11) = "Believes winning in competition is the most thrilling thing that can be imagined"
				inventory(12) = "Feels the successes or failures of those close to her as if they were her own"
				'inventory(12) = "Feels the successes or failures of those close to " & session("focalPersonName") & " as if they were " & session("focalPersonName") & "'s own"
				inventory(13) = "Strives to achieve so that she will be well liked"
				'inventory(13) = "Strives to achieve so that " & session("focalPersonName") & " will be well liked"
				inventory(14) = "The more competitive the situation, the better she likes it"
				'inventory(14) = "The more competitive the situation, the better " & session("focalPersonName") & " likes it"
				inventory(15) = "Believes real team effort is the best way for her to get a job done"
				'inventory(15) = "Believes real team effort is the best way for " & session("focalPersonName") & " to get a job done"
				
				inventory(16) = "Achieves by guiding others toward their goals"
				inventory(17) = "Feels that the most exciting thing is working on a tough problem"
				inventory(18) = "Seeks guidance when she has a task to accomplish"
				'inventory(18) = "Seeks guidance when " & session("focalPersonName") & " has a task to accomplish"
				inventory(19) = "Has a sense of failure when those she cares about do poorly"
				'inventory(19) = "Has a sense of failure when those " & session("focalPersonName") & " cares about do poorly"
				inventory(20) = "Develops some relationships with others to get what she needs to succeed"
				'inventory(20) = "Develops some relationships with others to get what " & session("focalPersonName") & " needs to succeed"
				
				inventory(21) = "Seeks positions of authority"
				inventory(22) = "Is not happy if she does not come out on top in a competitive situation"
				'inventory(22) = "Is not happy if " & session("focalPersonName") & " does not come out on top in a competitive situation"
				inventory(23) = "Achieves by coaching others to their own successes"
				inventory(24) = "Believes group effort is the most effective means to accomplishment"
				inventory(25) = "Looks for support from others when undertaking a new task"
				
				inventory(26) = "Establishes some relationships for the benefits they bring"
				inventory(27) = "Tries to be successful at what she does so that she will be respected"
				'inventory(27) = "Tries to be successful at what " & session("focalPersonName") & " does so that " & session("focalPersonName") & " will be respected"
				inventory(28) = "Wants to take charge when working with others"
				inventory(29) = "When a loved one succeeds, the person I am describing also has a sense of accomplishment although she makes no direct contribution"
				'inventory(29) = "When a loved one succeeds, " & session("focalPersonName") & " also has a sense of accomplishment although " & session("focalPersonName") & " makes no direct contribution"
				inventory(30) = "Strives to achieve in order to gain recognition"
				
				inventory(31) = "Looks for reassurance from others when making decisions"
				inventory(32) = "Feels the greatest accomplishment is when the people she loves achieve their goals"
				'inventory(32) = "Feels the greatest accomplishment is when the people " & session("focalPersonName") & " loves achieve their goals"
				inventory(33) = "Goes out of her way to work on challenging tasks"
				'inventory(33) = "Goes out of " & session("focalPersonName") & "'s way to work on challenging tasks"
				inventory(34) = "Succeeds by taking an active part in helping others achieve success"
				inventory(35) = "Uses her relationships with others to get things done"
				'inventory(35) = "Uses " & session("focalPersonName") & "'s relationships with others to get things done"
				
				inventory(36) = "Believes that working with others brings out her best efforts"
				'inventory(36) = "Believes that working with others brings out " & session("focalPersonName") & "'s best efforts"
				inventory(37) = "Selects competitive situations because she does better when she competes"
				'inventory(37) = "Selects competitive situations because " & session("focalPersonName") & " does better when " & session("focalPersonName") & " competes"
				inventory(38) = "Is excited about being the person in charge"
				inventory(39) = "Works to accomplish her goals to gain the admiration of others"
				'inventory(39) = "Works to accomplish " & session("focalPersonName") & "'s goals to gain the admiration of others"
				inventory(40) = "Establishes a relationship with one person in order to get to know others"
				
				inventory(41) = "Achieves by helping others to learn how to get what they want"
				inventory(42) = "Feels a sense of accomplishment through the accomplishments of others"
				inventory(43) = "Feels the greatest satisfaction comes from breaking through to the solution of a new problem"
				inventory(44) = "Goes for help when she encounters a difficult problem"
				'inventory(44) = "Goes for help when " & session("focalPersonName") & " encounters a difficult problem"
				inventory(45) = "Her best achievements occur from working with others"
				'inventory(45) = "" & session("focalPersonName") & "'s best achievements occur from working with others"
								
			case "13R" ' ASI inventory questions
				qNumHeader = "" ' text on top of block of qNums
				
				inventory(1) = "For me, the most gratifying thing is to have solved a tough problem"
				inventory(2) = "I get to know important people in order to succeed"
				inventory(3) = "I achieve my goals through contributing to the success of others"
				inventory(4) = "For me, winning is the most important thing"
				inventory(5) = "When I want to achieve something, I look for assistance"

				inventory(6) = "I work hard to achieve so people will think well of me"
				inventory(7) = "I want to be the leader"
				inventory(8) = "More than anything else, I like to take on a challenging task"
				inventory(9) = "Faced with a task, I prefer a team approach to an individual one"
				inventory(10) = "I seek out leadership positions"

				inventory(11) = "Winning in competition is the most thrilling thing I can imagine"
				inventory(12) = "I feel the successes or failures of those close to me as if they were my own"
				inventory(13) = "I strive to achieve so that I will be well liked"
				inventory(14) = "The more competitive the situation, the better I like it"
				inventory(15) = "Real team effort is the best way for me to get a job done"

				inventory(16) = "I achieve by guiding others towards their goals"
				inventory(17) = "For me, the most exciting thing is working on a tough problem"
				inventory(18) = "I seek guidance when I have a task to accomplish"
				inventory(19) = "I have a sense of failure when those I care about do poorly"
				inventory(20) = "I develop some relationships with others to get what I need to succeed"

				inventory(21) = "I seek positions of authority"
				inventory(22) = "I am not happy if I don't come out on top in a competitive situation"
				inventory(23) = "My way of achieving is by coaching others to their own success"
				inventory(24) = "For me, group effort is the most effective means to accomplishment"
				inventory(25) = "I look for support from others when undertaking a new task"

				inventory(26) = "I establish some relationships for the benefits they bring"
				inventory(27) = "I try to be successful at what I do so that I will be respected"
				inventory(28) = "I want to take charge when working with others"
				inventory(29) = "When a loved one succeeds, I also have a sense of accomplishment although I make no direct contribution"
				inventory(30) = "I strive to achieve in order to gain recognition"

				inventory(31) = "I look for reassurance from others when making decisions"
				inventory(32) = "For me, the greatest accomplishment is when the people I love achieve their goals"
				inventory(33) = "I go out of my way to work on challenging tasks"
				inventory(34) = "I succeed by taking an active part in helping others achieve success"
				inventory(35) = "I use my relationships with others to get things done"

				inventory(36) = "Working with others brings out my best efforts"
				inventory(37) = "I select competitive situations because I do better when I compete"
				inventory(38) = "Being the person in charge is exciting to me"
				inventory(39) = "I work to accomplish my goals to gain the admiration of others"
				inventory(40) = "I establish a relationship with one person in order to get to know others"

				inventory(41) = "My way of achieving is by helping others to learn how to get what they want"
				inventory(42) = "The accomplishments of others give me a feeling of accomplishment as well"
				inventory(43) = "For me, the greatest satisfaction comes from breaking through to the solution of a new problem"
				inventory(44) = "When I encounter a difficult problem, I go for help"
				inventory(45) = "My best achievements come from working with others"

			case "13O" ' OASI inventory questions
				qNumHeader = "<b>" & section2(1) & "</b>"' This organization rewards people:
				
				inventory(1) = "Who are most gratified by solving a tough problem"
				inventory(2) = "Who get to know important people in order to succeed"
				inventory(3) = "Who achieve their own goals through contributing to the success of others"
				inventory(4) = "For whom winning is the most important thing"
				inventory(5) = "Who look for assistance when they want to achieve something"

				inventory(6) = "Who work hard to achieve so people will think well of them"
				inventory(7) = "Who want to be leaders"
				inventory(8) = "Who like to take charge on a challenging task more than anything else"
				inventory(9) = "Who, when faced with a task, prefer a team approach to an individual one"
				inventory(10) = "Who seek out leadership positions"

				inventory(11) = "For whom winning in competition is the most thrilling thing they can imagine"
				inventory(12) = "Who feel the successes or failures of those close to them as if they were their own"
				inventory(13) = "Who strive to achieve so that they will be well liked"
				inventory(14) = "Who like a situation more, the more competitive it is"
				inventory(15) = "Who believe that real team effort is the best way to get a job done"

				inventory(16) = "Who enjoy guiding others towards their goals"
				inventory(17) = "For whom the most exciting thing is working on tough problems"
				inventory(18) = "Who seek guidance when they have a task to accomplish"
				inventory(19) = "Who have a sense of failure when those they care about do poorly"
				inventory(20) = "Who develop some relationships with others to get what they need to succeed"

				inventory(21) = "Who seek positions of authority"
				inventory(22) = "Who are not happy if they don't come out on top in a competitive situation"
				inventory(23) = "Whose way of achieving is by coaching others to their own success"
				inventory(24) = "For whom group effort is the most effective means to accomplishment"
				inventory(25) = "Who look for support from others when undertaking a new task"

				inventory(26) = "Who establish relationships for the benefits they can bring"
				inventory(27) = "Who try to be successful at what they do so that they will be respected"
				inventory(28) = "Who want to take charge when working with others"
				inventory(29) = "Who have a sense of accomplishment when someone close to them succeeds, even though they make no direct contribution"
				inventory(30) = "Who strive to achieve in order to gain recognition"

				inventory(31) = "Who look for reassurance from others when making decisions"
				inventory(32) = "Whose greatest accomplishment is when people they are close to achieve their goals"
				inventory(33) = "Who go out of their way to work on challenging tasks"
				inventory(34) = "Who succeed by taking an active part in helping others achieve success"
				inventory(35) = "Who use their relationships with others to get things done"

				inventory(36) = "Whose best efforts are brought out by working with others"
				inventory(37) = "Who select competitive situations because they do better when they compete"
				inventory(38) = "For whom being the person in charge is exciting"
				inventory(39) = "Who work to accomplish their goals to gain the admiration of others"
				inventory(40) = "Who establish a relationship with one person in order to get to know others"

				inventory(41) = "Who achieve by helping others learn how to get what they want"
				inventory(42) = "Who get a feeling of accomplishment from the accomplishments of people close to them"
				inventory(43) = "For whom the greatest satisfaction comes from breaking through to the solution of a new problem"
				inventory(44) = "Who go for help when they encounter a difficult problem"
				inventory(45) = "Whose best achievements come from working with others"

			case "13AEM" ' Male 360 Aspirational ASI inventory questions
				'qNumHeader = "The person I am describing, " & session("focalPersonName") & ":" ' text on top of block of qNums
'				qNumHeader = section2(7)& "<br><b>"&section2(10)&" " & session("focalPersonName") & "'s "& section2(11) &"</b>"
				qNumHeader = section2(7)& "<br><b>"&section2(21)&" "&section2(22)&" " &section2(23)&" "& session("focalPersonName") & "'s "& section2(24) &" "&section2(25)&"</b>"

				inventory(1) = "Is most gratified when he has solved a tough problem."
				inventory(2) = "Gets to know important people in order to succeed."
				inventory(3) = "Achieves goals through contributing to the success of others."
				inventory(4) = "Believes winning is the most important thing."
				inventory(5) = "Looks for assistance when he wants to achieve something."
				inventory(6) = "Works hard to achieve so people will think well of him."
				inventory(7) = "Wants to be the leader."
				inventory(8) = "Likes to take on a challenging task more than anything else."
				inventory(9) = "Prefers a team approach to an individual one when faced with a task."
				inventory(10) = "Seeks out leadership positions."
				inventory(11) = "Believes winning in competition is the most thrilling thing that can be imagined."
				inventory(12) = "Feels the successes or failures of those close to him as if they were his own."
				inventory(13) = "Strives to achieve so that he will be well liked."
				inventory(14) = "The more competitive the situation, the better he likes it."
				inventory(15) = "Believes real team effort is the best way for him to get a job done."
				inventory(16) = "Achieves by guiding others towards their goals."
				inventory(17) = "Feels that the most exciting thing is working on a tough problem."
				inventory(18) = "Seeks guidance when he has a task to accomplish."
				inventory(19) = "Has a sense of failure when those he cares about do poorly."
				inventory(20) = "Develops some relationships with others to get what he needs to succeed."
				inventory(21) = "Seeks positions of authority."
				inventory(22) = "Is not happy if he does not come out on top in a competitive situation."
				inventory(23) = "Achieves by coaching others to their own success."
				inventory(24) = "Believes group effort is the most effective means to accomplishment."
				inventory(25) = "Looks for support from others when undertaking a new task."
				inventory(26) = "Establishes some relationships for the benefits they bring."
				inventory(27) = "Tries to be successful at what he does so that he will be respected."
				inventory(28) = "Wants to take charge when working with others."
				inventory(29) = "When a loved one succeeds, the person I am describing also has a sense of accomplishment although he makes no direct contribution."
				inventory(30) = "Strives to achieve in order to gain recognition."
				inventory(31) = "Looks for reassurance from others when making decisions."
				inventory(32) = "Feels the greatest accomplishment is when the people he loves achieve their goals."
				inventory(33) = "Goes out of his way to work on challenging tasks."
				inventory(34) = "Succeeds by taking an active part in helping others achieve success."
				inventory(35) = "Uses his relationships with others to get things done."
				inventory(36) = "Believes that working with others brings out his best efforts."
				inventory(37) = "Selects competitive situations because he does better when he competes."
				inventory(38) = "Is excited about being the person in charge."
				inventory(39) = "Works to accomplish his goals to gain the admiration of others."
				inventory(40) = "Establishes a relationship with one person in order to get to know others."
				inventory(41) = "Achieves by helping others to learn how to get what they want."
				inventory(42) = "Feels a sense of accomplishment through the accomplishments of others."
				inventory(43) = "Feels the greatest satisfaction comes from breaking through to the solution of a new problem."
				inventory(44) = "Goes for help when he encounters a difficult problem."
				inventory(45) = "His best achievements come from working with others."

			case "13AEF" ' Female 360 Aspirational ASI inventory questions
				'qNumHeader = "The person I am describing, " & session("focalPersonName") & ":" ' text on top of block of qNums
'				qNumHeader = section2(7)& "<br><b>"&section2(10)&" " & session("focalPersonName") & "'s "& section2(11) &"</b>"
				qNumHeader = section2(7)& "<br><b>"&section2(21)&" "&section2(22)&" " &section2(23)&" "& session("focalPersonName") & "'s "& section2(24) &" "&section2(25)&"</b>"

				inventory(1) = "Is most gratified when she has solved a tough problem."
				inventory(2) = "Gets to know important people in order to succeed."
				inventory(3) = "Achieves goals through contributing to the success of others."
				inventory(4) = "Believes winning is the most important thing."
				inventory(5) = "Looks for assistance when she wants to achieve something."
				inventory(6) = "Works hard to achieve so people will think well of her."
				inventory(7) = "Wants to be the leader."
				inventory(8) = "Likes to take on a challenging task more than anything else."
				inventory(9) = "Prefers a team approach to an individual one when faced with a task."
				inventory(10) = "Seeks out leadership positions."
				inventory(11) = "Believes winning in competition is the most thrilling thing that can be imagined."
				inventory(12) = "Feels the successes or failures of those close to her as if they were her own."
				inventory(13) = "Strives to achieve so that she will be well liked."
				inventory(14) = "The more competitive the situation, the better she likes it."
				inventory(15) = "Believes real team effort is the best way for her to get a job done."
				inventory(16) = "Achieves by guiding others towards their goals."
				inventory(17) = "Feels that the most exciting thing is working on a tough problem."
				inventory(18) = "Seeks guidance when she has a task to accomplish."
				inventory(19) = "Has a sense of failure when those she cares about do poorly."
				inventory(20) = "Develops some relationships with others to get what she needs to succeed."
				inventory(21) = "Seeks positions of authority."
				inventory(22) = "Is not happy if she does not come out on top in a competitive situation."
				inventory(23) = "Achieves by coaching others to their own success."
				inventory(24) = "Believes group effort is the most effective means to accomplishment."
				inventory(25) = "Looks for support from others when undertaking a new task."
				inventory(26) = "Establishes some relationships for the benefits they bring."
				inventory(27) = "Tries to be successful at what she does so that she will be respected."
				inventory(28) = "Wants to take charge when working with others."
				inventory(29) = "When a loved one succeeds, the person I am describing also has a sense of accomplishment although she makes no direct contribution."
				inventory(30) = "Strives to achieve in order to gain recognition."
				inventory(31) = "Looks for reassurance from others when making decisions."
				inventory(32) = "Feels the greatest accomplishment is when the people she loves achieve their goals."
				inventory(33) = "Goes out of her way to work on challenging tasks."
				inventory(34) = "Succeeds by taking an active part in helping others achieve success."
				inventory(35) = "Uses her relationships with others to get things done."
				inventory(36) = "Believes that working with others brings out her best efforts."
				inventory(37) = "Selects competitive situations because she does better when she competes."
				inventory(38) = "Is excited about being the person in charge."
				inventory(39) = "Works to accomplish her goals to gain the admiration of others."
				inventory(40) = "Establishes a relationship with one person in order to get to know others."
				inventory(41) = "Achieves by helping others to learn how to get what they want."
				inventory(42) = "Feels a sense of accomplishment through the accomplishments of others."
				inventory(43) = "Feels the greatest satisfaction comes from breaking through to the solution of a new problem."
				inventory(44) = "Goes for help when she encounters a difficult problem."
				inventory(45) = "Her best achievements come from working with others."
								
			case "13AR" ' Aspirational ASI inventory questions
				'qNumHeader = "" ' text on top of block of qNums
				qNumHeader = section2(7)&"<br><br><b>"&section2(13)&" "&section2(14)&" "&section2(15)&" "&section2(16)&" "&section2(17)&"</b>"
				
				inventory(1) = "For me the most gratifying thing is to have solved a tough problem."
				inventory(2) = "I get to know important people in order to succeed."
				inventory(3) = "I achieve my goals through contributing to the success of others."
				inventory(4) = "For me, winning is the most important thing."
				inventory(5) = "When I want to achieve something, I look for assistance."
				inventory(6) = "I work hard to achieve so people will think well of me."
				inventory(7) = "I want to be the leader."
				inventory(8) = "More than anything else, I like to take on a challenging task."
				inventory(9) = "Faced with a task, I prefer a team approach to an individual one."
				inventory(10) = "I seek out leadership positions."
				inventory(11) = "Winning in competition is the most thrilling thing I can imagine."
				inventory(12) = "I feel the successes or failures of those close to me as if they were my own."
				inventory(13) = "I strive to achieve so that I will be well liked."
				inventory(14) = "The more competitive the situation, the better I like it."
				inventory(15) = "Real team effort is the best way for me to get a job done."
				inventory(16) = "I achieve by guiding others towards their goals."
				inventory(17) = "For me, the most exciting thing is working on a tough problem."
				inventory(18) = "I seek guidance when I have a task to accomplish."
				inventory(19) = "I have a sense of failure when those I care about do poorly."
				inventory(20) = "I develop some relationships with others to get what I need to succeed."
				inventory(21) = "I seek positions of authority."
				inventory(22) = "I am not happy if I don't come out on top in a competitive situation."
				inventory(23) = "My way of achieving is by coaching others to their own success."
				inventory(24) = "For me, group effort is the most effective means to accomplishment."
				inventory(25) = "I look for support from others when undertaking a new task."
				inventory(26) = "I establish some relationships for the benefits they bring."
				inventory(27) = "I try to be successful at what I do so that I will be respected."
				inventory(28) = "I want to take charge when working with others."
				inventory(29) = "When a loved one succeeds, I also have a sense of accomplishment although I make no direct contribution."
				inventory(30) = "I strive to achieve in order to gain recognition."
				inventory(31) = "I look for reassurance from others when making decisions."
				inventory(32) = "For me, the greatest accomplishment is when the people I love achieve their goals."
				inventory(33) = "I go out of my way to work on challenging tasks."
				inventory(34) = "I succeed by taking an active part in helping others achieve success."
				inventory(35) = "I use my relationships with others to get things done."
				inventory(36) = "Working with others brings out my best efforts."
				inventory(37) = "I selected competitive situations because I do better when I compete."
				inventory(38) = "Being the person in charge is exciting to me."
				inventory(39) = "I work to accomplish my goals to gain the admiration of others."
				inventory(40) = "I establish a relationship with one person in order to get to know others."
				inventory(41) = "My way of achieving is by helping others to learn how to get what they want."
				inventory(42) = "The accomplishments of others give me a feeling of accomplishment as well."
				inventory(43) = "For me, the greatest satisfaction comes from breaking through to the solution of a new problem."
				inventory(44) = "When I encounter a difficult problem, I go for help."
				inventory(45) = "My best achievements come from working with others."

			case "13AO" ' Aspirational OASI inventory questions
				'qNumHeader = section2(1)' This organization rewards people:
				qNumHeader = section2(7)&"<br><br><b>"&section2(18)&" "&section2(26)&""&section2(27)&" "&section2(19)&" "&section2(20)&"</b>"
				
				inventory(1) = "Who are most gratified by solving a tough problem."
				inventory(2) = "Who get to know important people in order to succeed."
				inventory(3) = "Who achieve their own goals through contributing to the success of others."
				inventory(4) = "For whom winning is the most important thing."
				inventory(5) = "Who look for assistance when they want to achieve something."
				inventory(6) = "Who work hard to achieve so people will think well of them."
				inventory(7) = "Who want to be leaders."
				inventory(8) = "Who like to take charge on a challenging task more than anything else."
				inventory(9) = "Who, when faced with a task, prefer a team approach to an individual one."
				inventory(10) = "Who seek out leadership positions."
				inventory(11) = "For whom winning in competition is the most thrilling thing they can imagine."
				inventory(12) = "Who feel the successes or failures of those close to them as if they were their own."
				inventory(13) = "Who strive to achieve so that they will be well liked."
				inventory(14) = "Who like a situation more, the competitive it is."
				inventory(15) = "Who believe that real team effort is the best way to get a job done."
				inventory(16) = "Who enjoy guiding others towards goals."
				inventory(17) = "For whom the most exciting work on tough problems."
				inventory(18) = "Who seek guidance when they have a task to accomplish."
				inventory(19) = "Who have a sense of failure when those they care about do poorly."
				inventory(20) = "Who develop some relationships with others to get what they need to succeed."
				inventory(21) = "Who seek positions of authority."
				inventory(22) = "Who are not happy if they don't come out on top in a competitive situation."
				inventory(23) = "Whose way of achieving is by coaching others to their own success."
				inventory(24) = "For whom group effort is the most effective means to accomplishment."
				inventory(25) = "Who look for support from others when undertaking a new task."
				inventory(26) = "Who establish relationships for the benefits they can bring."
				inventory(27) = "Who try to be successful at what they do so that they will be respected."
				inventory(28) = "Who want to take charge when working with others."
				inventory(29) = "Who have a sense of accomplishment when someone close to them succeeds, even though they make no direct contribution."
				inventory(30) = "Who strive to achieve in order to gain recognition."
				inventory(31) = "Who look for reassurance from others when making decisions."
				inventory(32) = "Whose greatest accomplishment is when people they are close to achieve their goals."
				inventory(33) = "Who go out of their way to work on challenging tasks."
				inventory(34) = "Who succeed by taking an active part in help others achieve success."
				inventory(35) = "Who use their relationships with others to get things done."
				inventory(36) = "Whose best efforts are brought out by working with others."
				inventory(37) = "Who select competitive situations because they do better when they compete."
				inventory(38) = "For whom being the person in charge is exciting."
				inventory(39) = "Who work to accomplish their goals to gain the admiration of others."
				inventory(40) = "Who establish a relationship with one person in order to get to know others."
				inventory(41) = "Who achieve by helping others learn how to get what they want."
				inventory(42) = "Who get a feeling of accomplishment from the accomplishments of people close to them."
				inventory(43) = "For whom the greatest satisfaction comes from breaking through to the solution of a new problem."
				inventory(44) = "Who go for help when they encounter a difficult problem."
				inventory(45) = "Whose best achievements come from working with others."
	
			case else' error
				Response.Redirect("info.asp?task=error")
				
		end select
		
		else ' foreign version
			for c = 1 to textCount
				section2(c) = imgOpen & "/section2_" & c & imgClose
			next
			section2(4) = section2(4) & "<br>" ' answer question number ??
			
			section2(5) = imgOpen & "/section2_5.gif' border='0' name='submit_next_five'>"
			section2(5) = "<a href=""javascript:send();"" onMouseOver=""submit_next_five.src=button_next_five_hover.src"" onMouseOut=""submit_next_five.src=button_next_five.src"">" & section2(5) & "</a>"' next five
			section2(6) = imgOpen & "/section2_6.gif' border='0' name='submit_section2'>"
			section2(6) = "<a href=""javascript:send();"" onMouseOver=""submit_section2.src=button_section2_hover.src"" onMouseOut=""submit_section2.src=button_section2.src"">" & section2(6) & "</a>"' submit section2
			
			formSubmit = "images/" & session("language") & "/section2_5.gif"
			formSubmitHover = "images/" & session("language") & "/section2_5_hover.gif"
			formSubmitSection2 = "images/" & session("language") & "/section2_6.gif"
			formSubmitHoverSection2 = "images/" & session("language") & "/section2_6_hover.gif"
	
			select case session("lblVersion")
				case "13R" ' ASI inventory questions
					qNumHeader = "" ' text on top of block of qNums
					
					for c = 1 to 45
						inventory(c) = imgOpen & "/section2_asi" & c & imgClose
					next
				
				case "13O" ' OASI inventory questions
					qNumHeader = "<b>" & section2(1) & "</b>"' This organization rewards people:
					for c = 1 to 45
						inventory(c) = imgOpen & "/section2_oasi" & c & imgClose
					next

				case "13AR" ' Aspirational ASI inventory questions
					qNumHeader = "" ' text on top of block of qNums
					
					for c = 1 to 45 'need to add new folder when new foreign text added
						inventory(c) = imgOpen & "/section2_asi" & c & imgClose
					next
				
				case "13AO" ' Aspirational OASI inventory questions
					qNumHeader = "<b>" & section2(12) & "</b>"' In the future, this organization should reward people:
					for c = 1 to 45 'need to add new folder when new foreign text added
						inventory(c) = imgOpen & "/section2_oasi" & c & imgClose
					next

				case "13EF" ' Female 360 ASI inventory questions
					qNumHeader = "" ' text on top of block of qNums
					
					for c = 1 to 45
						inventory(c) = imgOpen & "/section2_ef" & c & imgClose
					next
				
				case "13EM" ' Male 360 ASI inventory questions
					qNumHeader = "" ' text on top of block of qNums
					
					for c = 1 to 45
						inventory(c) = imgOpen & "/section2_em" & c & imgClose
					next

				case "13AEF" ' Female 360 Aspirational ASI inventory questions
					qNumHeader = "" ' text on top of block of qNums
					
					for c = 1 to 45
						inventory(c) = imgOpen & "/section2_ef" & c & imgClose
					next
				
				case "13AEM" ' Male 360 Aspirational ASI inventory questions
					qNumHeader = "" ' text on top of block of qNums
					
					for c = 1 to 45
						inventory(c) = imgOpen & "/section2_em" & c & imgClose
					next
								
				case else' error
					Response.Redirect("info.asp?task=error")
					
			end select
		
	end if ' session("language") = "usa"

'	validation
	dim qError(7)
	if Request.QueryString("qNumMissing") <> "" then
		eText = "&nbsp;<br>" & section2(4) & "&nbsp;" & Request.QueryString("qNumMissing")
		formData = Request.QueryString("formData")	
	end if
%>

<html>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.01//EN" "http://www.w3.org/TR/html4/strict.dtd">
<head>
<script language="JavaScript">
<!--
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};

	var button_next_five = new Image(); button_next_five.src = "<%=formSubmit%>";
	var button_next_five_hover = new Image(); button_next_five_hover.src = "<%=formSubmitHover%>";
	var button_section2 = new Image(); button_section2.src = "<%=formSubmitSection2%>";
	var button_section2_hover = new Image(); button_section2_hover.src = "<%=formSubmitHoverSection2%>";

	var submitted = false
	function submitCheck(){
	  if (submitted) {
	    alert("You have already submitted this batch of questions. Please wait....");
	    return false;
		}
		else {
		 submitted = true;
			return true;
			}
		}
	
	function send() {
//		if (submitCheck()) {
			document.lblForm.submit();
			}
//		}
		
	function submitBatch(batchNum) {
//		if (submitCheck()) {
			if (validate(batchNum)) {
				document.lblForm.submit();
				} //else {
				//	submitted = false
				//	}
//			}
	        return;
		}

	function validate(bNum) {
		var ele=document.getElementById('trSubBtn');
		ele.style.display="none";
		document.body.style.cursor = 'wait';
		var form = document.lblForm;
		var index = 0;
		var pass = 0;
		var startQ = ((bNum-1) * 5) + 1;// start checking at this qNum#
		var endQ = startQ + 5;

//		alert('startq=' + startQ + ' endQ='+endQ )
	
		for ( var qNum = startQ ; qNum < endQ; qNum++ ) { // loop thru qNum #'s
			pass = 0;
			for ( var radio = 0 ; radio < 7 ; radio ++ ) {// loop thru radio array for a qNum
				if ( form.elements[index].checked ) {
					pass = 1
					}
				index = index + 1;
			} // next radio

				if ( pass == 0) {
					ele.style.display="";
					document.body.style.cursor = 'default';
					alert("Please answer question number " + qNum);
					return (false);
				}
				pass = 0;
			} // next qNum
			return (true);
		}
		
	function setRandom(bNum) {
		var randomChoice = 0;
		var startQ = ((bNum-1) * 5) + 1;// start checking at this qNum#
		var endQ = startQ + 5;
		for ( var qNum = startQ ; qNum < endQ; qNum++ ) { // loop thru qNum #'s
			randomChoice = Math.round(Math.random() * 6 );
			eval("document.lblForm.q" + qNum + "[" + randomChoice + "]").checked = true; // netscape and msie
//			document.lblForm.tempVar[randomChoice].checked = true; // works in netscape only
			} // next qNum
		}// setRandom
	
	function skipSection(bNum) {
		setRandom(bNum);
		location.href = 'section2_skip.asp';
		}//skipSection
		
-->
</script>

<title><%=Session("invTitle")%> Assessment - Section 2, batch <%=session("section2index")%></title>

<!--<link rel="stylesheet" href="../styles.css" type="text/css">
<link rel="stylesheet" href="../instrument_styles.css" type="text/css">-->
<style>
	.hoverRow{
		background: #ffffff;
	}
	/* Define the hover highlight color for the table row */
    .hoverRow:hover {
          background-color: #eee;
    }
	
	

input[type="radio"] {
  display: none;
}

input[type="radio"] + label {
  color: #ccc;
  font-family: Arial, sans-serif;
  font-size: 14px;
}

input[type="radio"] + label span {
  display: inline-block;
  width: 35px;
  height: 35px;
  margin: -1px 10px 0 0;
  vertical-align: middle;
  cursor: pointer;
  -moz-border-radius: 50%;
  border-radius: 50%;
}

input[type="radio"] + label span {
  background-color: #ccc;
}

input[type="radio"]:checked + label span {
  background-color: #034d91;
}

input[type="radio"] + label:hover span {
  background-color: #034d91;
}

input[type="radio"] + label span,
input[type="radio"]:checked + label span,
input[type="radio"]:hover + label span {
  -webkit-transition: background-color 0.2s linear;
  -o-transition: background-color 0.2s linear;
  -moz-transition: background-color 0.2s linear;
  transition: background-color 0.2s linear;
}

	
</style>

</head>

<body>
    <!--#include virtual='/ssi/banner.asp'-->

<div align="center"><center>
<table border="0" width="600" height="74" cellspacing="0" cellpadding="0">
  <tr>
    <td align="center">

<!--    <img src="../images/banner_asi_580w.gif" alt="Go to the CLI home page" border="0" width="580" height="90"></a>--></td>
  </tr>
  <tr>
	<td align='center' class='fontLarge' valign='middle'><font color='#990000'><%=eText%></font></td>
  </tr>
</table>
</center></div>

<form method="post" action="section2_process.asp" onSubmit='return submitCheck();' id="lblForm" name="lblForm">

<%
	if not isNull(session("redirectedInventory")) and session("redirectedInventory") = "1" then
		response.write( "<center>" & section2(28) & "<center>" & chr(10))
		session("redirectedInventory") = 0
	end if

	submitButton = section2(5)
	if session("section2index") = 9 then submitButton = section2(6)
	
	startQnum = ((session("section2index")-1)*5)+1
		
	Response.Write("<div align='center'><center>" & chr(10))' banner 
	Response.Write("<table class='fontMed' width='600' cellspacing='0' cellpadding='0' border='0'>" & chr(10))
 	Response.Write("<tr><td width='30'><img src='../images/spacer.gif' width='30' height='2'></td>" & chr(10))
 	Response.Write("<td width='400'><img src='../images/spacer.gif' width='400' height='2'></td>" & chr(10))
 	Response.Write("<td width='85'><img src='../images/spacer.gif' width='85' height='2'></td>" & chr(10))
 	Response.Write("<td width='85'><img src='../images/spacer.gif' width='85' height='2'></td></tr>" & chr(10))
 		
	Response.Write("<tr><td></td><td>" & qNumHeader & "</td>" & chr(10))
   	Response.Write("<td align='left' valign='bottom'>" & section2(2) & "</td>" & chr(10))
 	Response.Write("<td align='right' valign='bottom'>" & section2(3) & "</td></tr>" & chr(10))
	Response.Write("<tr><td colspan='4'><img src='../images/spacer.gif' width='600' height='8'></td></tr>" & chr(10))

	qCounter = 0
	for qNum = startQnum to startQnum + 4' qNums
		if eText <> "" then ' mark form radio fields if checked
			qCounter = qCounter + 1
			for c = 1 to 7
				qError(c) = ""
			next
			if mid(formData,qCounter,1) <> "0" then
				qError(cInt(mid(formData,qCounter,1))) = " checked"
			end if
		end if
			
		Response.Write("<tr class='hoverRow'><td height='40' valign='middle' align='right'>" & spacerPad )
		Response.Write("<font color='#000099'>" & qNum & ".&nbsp;</font></td>" & chr(10))
 		Response.Write("<td valign='middle' align='left'>" & inventory(qNum) & "</td>" & chr(10))
 		Response.Write("<td valign='middle' colspan='2' style='padding-top:16px; padding-bottom:16px;'>" & spacerPad & "<img src='../images/spacer.gif' width='3' height='10'>")
 		
		Response.Write("<div><input type='radio' id='radio01' name='radio1" & qNum & "' value='1'" & qError(1) & "><img src='../images/spacer.gif' width='3' height='10'><label for='radio01'><span>.</span></label></div>")
		Response.Write("<input type='radio' name='q" & qNum & "' value='2'" & qError(3) & "><img src='../images/spacer.gif' width='3' height='10'>")
		Response.Write("<input type='radio' name='q" & qNum & "' value='3'" & qError(3) & "><img src='../images/spacer.gif' width='3' height='10'>")
		Response.Write("<input type='radio' name='q" & qNum & "' value='4'" & qError(4) & "><img src='../images/spacer.gif' width='3' height='10'>")
		Response.Write("<input type='radio' name='q" & qNum & "' value='5'" & qError(5) & "><img src='../images/spacer.gif' width='3' height='10'>")
		Response.Write("<input type='radio' name='q" & qNum & "' value='6'" & qError(6) & "><img src='../images/spacer.gif' width='3' height='10'>")
		Response.Write("<input type='radio' name='q" & qNum & "' value='7'" & qError(7) & "></td></tr>" & chr(10))
	next

	Response.Write("<tr id='trSubBtn'><td colspan='4' align='right'>&nbsp;<br>")
	Response.Write( submitButton & "</td></tr>" & chr(10))' use next 5 or submit section 3 button
	if session("adminAccess") then
		Response.Write("<tr><td colspan='2'></td><td colspan='2' align='center'><br><img src='images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:setRandom('" & session("section2index") & "');"" class='linkMed'>Set random answers</a>&nbsp;<img src='images/nav_dot.gif' width='10' height='18'>")
		Response.Write("<br><img src='images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:skipSection('" & session("section2index") & "');"" class='linkMed'>Go to section 3</a>&nbsp;<img src='images/nav_dot.gif' width='10' height='18'></td></tr>")
	end if
	
	Response.Write("</table></center></div>" & chr(10))
'	Response.Write("<p align='center'><img src='images/pencil.gif' width='270' height='20'></p>" & chr(10))
	Response.Write("<img src='../images/spacer.gif' width='10' height='200'>" & chr(10))
	call saveTmpInstrumentsData() 'save the session variables				
%>	

</form>
</body>
</html>
