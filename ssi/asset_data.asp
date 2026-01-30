<%
'	9/17/2002 Version 7.3
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com


if session("language") = "usa" then

'	Asset 1.0 Question and section information - 75 questions
	dim qTextv1(75)
	'	I. The Task – 19 QUESTIONS 
		qTextv1(1) = "Is this task too complex for a single individual?"
		qTextv1(2) = "Regardless of its complexity, is this task too much work for one person?"
		qTextv1(3) = "Is this a very challenging task?"
		qTextv1(4) = "Must this task be done perfectly?"
		qTextv1(5) = "Is this the first time this task will be done?"
		qTextv1(6) = "Is this the first and only time this task will <em>ever</em> be done?"
		qTextv1(7) = "Does the candidate want to do this task?"
		qTextv1(8) = "Do the candidate's potential peers want to do this task?"
		qTextv1(9) = "Do the candidate's potential subordinates want to do this task?"
		qTextv1(10) = "Do the candidate's potential subordinates want to do this task?"
		qTextv1(11) = "Do friendly associates outside this organization want to do this task?"
		qTextv1(12) = "Do internal organizational rivals want to do this task?"
		qTextv1(13) = "Do rivals outside the organization want to do this task?"
		qTextv1(14) = "Is this task rewarding only to the candidate?"
		qTextv1(15) = "Would the candidate be responsible for this task?"
		qTextv1(16) = "Is the candidate's potential peer(s) responsible for this task?"
		qTextv1(17) = "Is the candidate's potential subordinate(s) responsible for this task?"
		qTextv1(18) = "Is the candidate's superordinate(s) responsible for this task?"
		qTextv1(19) = "Is an associate(s) outside this organization responsible for this task?"
	'	II. Resources – 14 QUESTIONS
		qTextv1(20) = "Does this task require special abilities or expertise?<br><small>(If not, circle the No's in the next six questions.)</small>"
		qTextv1(21) = "...Does this task require only the candidate's expertise?"
		qTextv1(22) = "...Does this task require only the expertise of others?"
		qTextv1(23) = "...Does this task require the candidate's expertise, plus that of others?"
		qTextv1(24) = "...Does this task require the candidate's expertise, plus that of the candidate's peers?"
		qTextv1(25) = "...Does this task require the candidate's expertise, plus that of the candidate's subordinates?"
		qTextv1(26) = "...Does this task require the candidate's expertise, plus that of outside associates?"
		qTextv1(27) = "Does the candidate control all the resources needed for this task?"
		qTextv1(28) = "Does the candidate's peer(s) control the resources needed for this task?"
		qTextv1(29) = "Does the candidate's subordinate(s) control the resources needed for this task?"
		qTextv1(30) = "Does the candidate's superordinate(s) control the resources needed for this task?"
		qTextv1(31) = "Do friendly associates outside the organization control the needed resources?"
		qTextv1(32) = "Is time a critical factor?"
		qTextv1(33) = "If the candidate does not have critical resources, can the candidate get them by exchanging resources or help?"
	'	III. Importance of Success – 13 QUESTIONS
		qTextv1(34) = "If someone else beats the candidate to it, will the candidate or the organization be hurt?"
		qTextv1(35) = "Is this task risky in any way to the candidate, the unit, or the organization?<br><small>(If no, skip the next three questions.)</small>"
		qTextv1(36) = "...Is it physically risky?"
		qTextv1(37) = "...Is it risky financially?"
		qTextv1(38) = "...Is it risky politically or professionally?"
		qTextv1(39) = "Would the candidate or the unit be downsized if this task is not completed?"
		qTextv1(40) = "Would the candidate or the unit be downsized if this task is not completed well?"
		qTextv1(41) = "Would the candidate or the unit be downsized if this task is not completed on time?"
		qTextv1(42) = "Will failure, incompletion, or a mediocre result permit the unit or organization to survive, but profoundly alter the way the candidate works?"
		qTextv1(43) = "Will failure, incompletion, or a mediocre result permit the unit or organization to survive, but profoundly alter the candidate's future chances for success?"
		qTextv1(44) = "Is there potential for great gain for the candidate?"	
		qTextv1(45) = "Will the successful completion of the task bring future possibilities to the candidate?"
		qTextv1(46) = "Will the successful completion of the task bring future possibilities to the unit or organization?"
	'	IV. Internal Environment – 13 QUESTIONS
		qTextv1(47) = "Are most of the members of the candidate's potential unit or organization 'old-timers'?"
		qTextv1(48) = "Is this unit noted for internal teamwork?"
		qTextv1(49) = "Are there key individuals who prefer to work alone?"
		qTextv1(50) = "Is there much political activity in this unit?"
		qTextv1(51) = "Is there much political activity in this organization as a whole?"
		qTextv1(52) = "Are there clear political leaders in this unit or organization?<br><small>(If not, skip the next four questions.)</small>"
		qTextv1(53) = "...Are these political leaders the candidate's allies?"
		qTextv1(54) = "...Are they allied with one another, but not with the candidate?"
		qTextv1(55) = "...If they are not the candidate's allies, can the candidate accomplish the task without their help?"
		qTextv1(56) = "...If they are not the candidate's allies, can the candidate accomplish the task despite their opposition?"
		qTextv1(57) = "Is this unit well regarded in the larger organization?"
		qTextv1(58) = "Is this unit or organization in a growth mode?"
		qTextv1(59) = "Is this unit or organization in a declining mode?"
	'	V. External Environment – 7 QUESTIONS
		qTextv1(60) = "Is the external environment in transition?"
		qTextv1(61) = "Are major changes on the horizon because of technology?"
		qTextv1(62) = "Are major changes on the horizon because of mergers or acquisitions?"
		qTextv1(63) = "Does the candidate, the unit, or the organization have connections with other similar organizations?"
		qTextv1(64) = "Does the candidate, the unit, or the organization rank high in the field?"
		qTextv1(65) = "Is the environment uncertain?"
		qTextv1(66) = "Does anyone with clout in the external environment oppose the accomplishment of this task?"
	'	VI. The Candidate's Potential Situation in the Unit/Organization – 9 QUESTIONS
		qTextv1(67) = "Relative to the people the candidate needs to help accomplish this task, would the candidate be a peer?"
		qTextv1(68) = "Relative to the people the candidate needs to help accomplish this task, would the candidate be a subordinate?"
		qTextv1(69) = "Relative to the people the candidate needs to help accomplish this task, would the candidate be a superordinate?"
		qTextv1(70) = "Relative to the people the candidate needs to help accomplish this task, would the candidate be officially outside of the organization?"
		qTextv1(71) = "Would the candidate have adequate authority to do this task?"
		qTextv1(72) = "Would the candidate have primary responsibility for this task?"
		qTextv1(73) = "Is the candidate a newcomer?"
		qTextv1(74) = "Is the candidate 'tuned in' to the informal network?"
		qTextv1(75) = "Does the candidate have high credibility with the people who are key to this task?"

	'	Asset 2.0 Task Question and section information - 76 questions
	dim qTextv2Task(76)
	'	I. The Task – 19 questions
		qTextv2Task(1) = "Is this task too complex for a single individual?"
		qTextv2Task(2) = "Regardless of its complexity, is this task too much work for one person?"
		qTextv2Task(3) = "Is this a very challenging task?"
		qTextv2Task(4) = "Must this task be done perfectly?"
		qTextv2Task(5) = "Is this the first time this task will be done?"
		qTextv2Task(6) = "Is this the first and only time this task will ever be done?"
		qTextv2Task(7) = "Does the candidate want to do this task?"
		qTextv2Task(8) = "Do the candidate's potential peers want to do this task?"
		qTextv2Task(9) = "Do the candidate's potential direct reports want to do this task?"
		qTextv2Task(10) = "Does the candidate's potential supervisor want to do this task?"
		qTextv2Task(11) = "Do friendly associates outside this organization want to do this task?"
		qTextv2Task(12) = "Do internal organizational rivals want to do this task?"
		qTextv2Task(13) = "Do rivals outside the organization want to do this task?"
		qTextv2Task(14) = "Is this task rewarding only to the candidate?"
		qTextv2Task(15) = "Would the candidate be responsible for this task?"
		qTextv2Task(16) = "Are the candidate's potential peers responsible for this task?"
		qTextv2Task(17) = "Are the candidate's potential direct reports responsible for this task?" 
		qTextv2Task(18) = "Is the candidate's supervisor responsible for this task?"
		qTextv2Task(19) = "Are associates outside this organization responsible for this task?"
	'	II. Resources – 14 questions
		qTextv2Task(20) = "Does this task require special abilities or expertise?<br><small>(If not, skip the next six questions.)</small>"
		qTextv2Task(21) = "...Does this task require only the candidate's expertise?" 
		qTextv2Task(22) = "...Does this task require only the expertise of others?"
		qTextv2Task(23) = "...Does this task require the candidate's expertise, plus that of others?"
		qTextv2Task(24) = "...Does this task require the candidate's expertise, plus that of the candidate's peers?"
		qTextv2Task(25) = "...Does this task require the candidate's expertise, plus that of the candidate's supervisor?" 
		qTextv2Task(26) = "...Will this task require the candidate's expertise, plus that of outside associates?"
		qTextv2Task(27) = "Does the candidate control all the resources needed for this task?"
		qTextv2Task(28) = "Do the candidate's peers control the resources needed for this task?"
		qTextv2Task(29) = "Do the candidate's direct reports control the resources needed for this task?"
		qTextv2Task(30) = "Does the candidate's supervisor control the resources needed for this task?"
		qTextv2Task(31) = "Do friendly associates outside the organization control the needed resources?"
		qTextv2Task(32) = "Is time a critical factor?"
		qTextv2Task(33) = "If the candidate does not have critical resources, can the candidate acquire them by buying or exchanging resources?"
	'	III. Importance of Success – 13 questions
		qTextv2Task(34) = "If someone else beats the candidate to successful completion of the task, will the candidate or the organization be hurt?"
		qTextv2Task(35) = "Is this task risky in any way to the candidate, the unit, or the organization?<small>(If not, skip the next three questions.)</small>"
		qTextv2Task(36) = "...Is it physically risky?"
		qTextv2Task(37) = "...Is it risky financially?"
		qTextv2Task(38) = "...Is it risky politically or professionally?"
		qTextv2Task(39) = "Would the candidate or the unit be downsized if this task is not completed?"
		qTextv2Task(40) = "Would the candidate or the unit be downsized if this task is not completed well?"
		qTextv2Task(41) = "Would the candidate or the unit be downsized if this task is not completed on time?"
		qTextv2Task(42) = "Will failure, incompletion, or a mediocre result permit the unit or organization to survive, but profoundly alter the way the candidate or the unit works?"
		qTextv2Task(43) = "Will failure, incompletion, or a mediocre result permit the unit or organization to survive, but profoundly alter the candidate's future chances for success?"
		qTextv2Task(44) = "Is there potential for great gain for the candidate?" 
		qTextv2Task(45) = "Will the successful completion of the task bring future possibilities to the candidate?" 
		qTextv2Task(46) = "Will the successful completion of the task bring future possibilities to the unit or organization?" 
	'	IV. Internal Environment – 14 questions
		qTextv2Task(47) = "Are most members of the candidate's potential unit or organization 'old-timers'?"
		qTextv2Task(48) = "Is this unit noted for strong internal teamwork?"
		qTextv2Task(49) = "Are there key individuals in this unit who prefer to work alone?"
		qTextv2Task(50) = "Is there much political activity in this unit?"
		qTextv2Task(51) = "Is there much political activity in this organization as a whole?"
		qTextv2Task(52) = "Are there clear political leaders in this unit or organization?<small>(If not, skip the next five questions.)</small>"
		qTextv2Task(53) = "...Do these political leaders know the candidate?"  
		qTextv2Task(54) = "...Are these political leaders the candidate's allies?"
		qTextv2Task(55) = "...Are they allied with one another, but not with the candidate?"
		qTextv2Task(56) = "...If they are not the candidate's allies, can the candidate     accomplish the task without their help?"
		qTextv2Task(57) = "...If they are not the candidate's allies, can the candidate   accomplish the task despite their opposition?"
		qTextv2Task(58) = "Is this unit well regarded in the larger organization?"
		qTextv2Task(59) = "Is this unit or organization in a growth mode?"
		qTextv2Task(60) = "Is this unit or organization in a declining mode?"
	'	V. External Environment – 7 questions
		qTextv2Task(61) = "Is the external environment in transition?"
		qTextv2Task(62) = "Are major changes on the horizon because of technology?"
		qTextv2Task(63) = "Are major changes on the horizon because of mergers or acquisitions?"
		qTextv2Task(64) = "Does the candidate, the unit, or the organization have connections with other similar organizations?"
		qTextv2Task(65) = "Does the candidate, the unit, or the organization rank high in the field?"
		qTextv2Task(66) = "Is the external environment uncertain?"
		qTextv2Task(67) = "Does anyone with clout in the external environment oppose the accomplishment of this task?"
	'	VI. The Candidate's Potential Situation in the Unit/Organization – 9 questions
		qTextv2Task(68) = "Is the candidate a newcomer?"  
		qTextv2Task(69) = "Relative to the people the candidate needs to help accomplish this task, would the candidate be a peer?"
		qTextv2Task(70) = "Relative to the people the candidate needs to help accomplish this task, would the candidate be a direct report?"
		qTextv2Task(71) = "Relative to the people the candidate needs to help accomplish this task, would the candidate be a supervisor?"
		qTextv2Task(72) = "Relative to the people the candidate needs to help accomplish this task, would the candidate be officially outside of their organization?"
		qTextv2Task(73) = "Would the candidate have adequate authority to do this task?"
		qTextv2Task(74) = "Would the candidate have primary responsibility for this task?"
		qTextv2Task(75) = "Is the candidate 'tuned in' to the informal network?"
		qTextv2Task(76) = "Does the candidate have high credibility with the people who are key to this task?"

	'	Asset 2.0 Position Question and section information - 67 questions
	dim qTextv2Pos(67)
	'	I. The Position - 14 Questions
		qTextv2Pos(1) = "Is this position too complex for a single individual?"
		qTextv2Pos(2) = "Regardless of its complexity, is this position too much work for one person?"
		qTextv2Pos(3) = "Is this a very challenging position?"
		qTextv2Pos(4) = "Must this position be enacted perfectly?"
		qTextv2Pos(5) = "Is this the first time this position will be filled?"
		qTextv2Pos(6) = "Is this the first and only time this position will ever be filled?"
		qTextv2Pos(7) = "Does the candidate want to take this position?"
		qTextv2Pos(8) = "Do the candidate's potential peers want to take this position?"
		qTextv2Pos(9) = "Do the candidate's potential direct reports want to take this position?"
		qTextv2Pos(10) = "Does the candidate's potential supervisor want to take this position?"
		qTextv2Pos(11) = "Do friendly associates outside this organization want to take this position?"
		qTextv2Pos(12) = "Do internal organizational rivals want to take this position?"
		qTextv2Pos(13) = "Do rivals outside the organization want to take this position?"
		qTextv2Pos(14) = "Is this position rewarding only to the candidate?"
	'	II. Resources - 14 Questions
		qTextv2Pos(15) = "Does this position require special abilities or expertise?<small>(If not, skip the next six questions.)</small>"
		qTextv2Pos(16) = "...Does this position require only the candidate's expertise?" 
		qTextv2Pos(17) = "...Does this position require only the expertise of others?"
		qTextv2Pos(18) = "...Does this position require the candidate's expertise, plus that of others?"
		qTextv2Pos(19) = "...Does this position require the candidate's expertise, plus that of the candidate's peers?"
		qTextv2Pos(20) = "...Does this position require the candidate's expertise, plus that of the candidate's supervisor?" 
		qTextv2Pos(21) = "...Does this position require the candidate's expertise, plus that of outside associates?"
		qTextv2Pos(22) = "Does the candidate control all the resources needed for this position?"
		qTextv2Pos(23) = "Do the candidate's peers control the resources needed for this position?"
		qTextv2Pos(24) = "Do the candidate's direct reports control the resources needed for this position?"
		qTextv2Pos(25) = "Does the candidate's supervisor control the resources needed for this position?"
		qTextv2Pos(26) = "Do friendly associates outside the organization control the needed resources?"
		qTextv2Pos(27) = "Is time a critical factor?"
		qTextv2Pos(28) = "If the candidate does not have critical resources, can the candidate acquire them by buying or exchanging resources?"
	'	III. Importance of Success  - 10 Questions
		qTextv2Pos(29) = "Is this position risky in any way to the candidate, the unit, or the organization?<small>(If not, skip the next three questions.)</small>"
		qTextv2Pos(30) = "...Is it physically risky?"
		qTextv2Pos(31) = "...Is it risky financially?"
		qTextv2Pos(32) = "...Is it risky politically or professionally?"
		qTextv2Pos(33) = "Would the candidate or the unit be downsized if this position is not enacted well?"
		qTextv2Pos(34) = "Will failure or mediocre results permit the unit or organization to survive, but profoundly alter the way the candidate works?"
		qTextv2Pos(35) = "Will failure, incompletion, or mediocre results permit the unit or organization to survive, but profoundly alter the candidate's future chances for success?"
		qTextv2Pos(36) = "Is there potential for great gain for the candidate?" 
		qTextv2Pos(37) = "Will the successful enactment of the position bring future possibilities to the candidate?"  
		qTextv2Pos(38) = "Will the successful enactment of the position bring future possibilities to the unit or organization?" 
	'	IV. Internal Environment - 13 questions
		qTextv2Pos(39) = "Are most members of the candidate's potential unit or organization 'old-timers'?"
		qTextv2Pos(40) = "Is this unit noted for internal teamwork?"
		qTextv2Pos(41) = "Are there key individuals who prefer to work alone?"
		qTextv2Pos(42) = "Is there much political activity in this unit?"
		qTextv2Pos(43) = "Is there much political activity in this organization as a whole?"
		qTextv2Pos(44) = "Are there clear political leaders in this unit or organization?<small>(If not, skip the next four questions.)</small>"
		qTextv2Pos(45) = "...Are these political leaders the candidate's allies?"
		qTextv2Pos(46) = "...Are they allied with one another, but not with the candidate?"
		qTextv2Pos(47) = "...If they are not the candidate's allies, can the candidate be successful in the position without their help?"
		qTextv2Pos(48) = "...If they are not the candidate's allies, can the candidate be successful in the position despite their opposition?"
		qTextv2Pos(49) = "Is this unit well regarded in the larger organization?"
		qTextv2Pos(50) = "Is this unit or organization in a growth mode?"
		qTextv2Pos(51) = "Is this unit or organization in a declining mode?"
	'	V. External Environment - 7 Questions
		qTextv2Pos(52) = "Is the external environment in transition?"
		qTextv2Pos(53) = "Are major changes on the horizon because of technology?"
		qTextv2Pos(54) = "Are major changes on the horizon because of mergers or acquisitions?"
		qTextv2Pos(55) = "Does the candidate, the unit, or the organization have connections with other similar organizations?"
		qTextv2Pos(56) = "Does the candidate, the unit, or the organization rank high in the field?"
		qTextv2Pos(57) = "Is the environment uncertain?"
		qTextv2Pos(58) = "Does anyone with clout in the external environment oppose the successful enactment of this position?"
	'	VI. The Candidate's Potential Situation in the Unit/Organization - 9 Questions
		qTextv2Pos(59) = "Is the candidate a newcomer?"
		qTextv2Pos(60) = "Relative to the people the candidate needs to be successful in this position, would the candidate be a peer?"
		qTextv2Pos(61) = "Relative to the people the candidate needs to be successful in this position, would the candidate be a direct report?"
		qTextv2Pos(62) = "Relative to the people the candidate needs to be successful in this position, would the candidate be a supervisor?"
		qTextv2Pos(63) = "Relative to the people the candidate needs to be successful in this position, would the candidate be officially outside of their organization?"
		qTextv2Pos(64) = "Would the candidate have adequate authority to do this position?"
		qTextv2Pos(65) = "Would the candidate have primary responsibility for this position?"
		qTextv2Pos(66) = "Is the candidate 'tuned in' to the informal network?"
		qTextv2Pos(67) = "Does the candidate have high credibility with the people who are key to this position?"
	
	dim qGroupv1(6)' block of questions
		qGroupv1(0) = 0 'section 1, 19 questions
		qGroupv1(1) = 19 'section 2, 14 questions
		qGroupv1(2) = 33 'section 3, 13 questions
		qGroupv1(3) = 46 'section 4, 13 questions
		qGroupv1(4) = 59 'section 5, 7 questions
		qGroupv1(5) = 66 'section 6, 9 questions
		qGroupv1(6) = 75
		
	dim qGroupv2Task(6)' block of questions
		qGroupv2Task(0) = 0 'section 1, 19 questions
		qGroupv2Task(1) = 19 'section 2, 14 questions
		qGroupv2Task(2) = 33 'section 3, 13 questions
		qGroupv2Task(3) = 46 'section 4, 14 questions
		qGroupv2Task(4) = 60 'section 5, 7 questions
		qGroupv2Task(5) = 67 'section 6, 9 questions
		qGroupv2Task(6) = 76
		
	dim qGroupv2Pos(6)' block of questions
		qGroupv2Pos(0) = 0 'section 1, 14 questions
		qGroupv2Pos(1) = 14 'section 2, 14 questions
		qGroupv2Pos(2) = 28 'section 3, 10 questions
		qGroupv2Pos(3) = 38 'section 4, 13 questions
		qGroupv2Pos(4) = 51 'section 5, 7 questions
		qGroupv2Pos(5) = 58 'section 6, 9 questions
		qGroupv2Pos(6) = 67
		
	dim qGroupTypev1(6)
		qGroupTypev1(1) = "&nbsp;&nbsp;I. The Task"
		qGroupTypev1(2) = "&nbsp;II. Resources"
		qGroupTypev1(3) = "III. Importance of Success"
		qGroupTypev1(4) = "&nbsp;IV. Internal Environment"
		qGroupTypev1(5) = "&nbsp;&nbsp;V. External Environment"
		qGroupTypev1(6) = "&nbsp;VI. The Candidate's Potential Situation in the Unit/Organization"
		
	dim qGroupTypev2Task(6)
		qGroupTypev2Task(1) = "&nbsp;&nbsp;I. The Task"
		qGroupTypev2Task(2) = "&nbsp;II. Resources"
		qGroupTypev2Task(3) = "III. Importance of Success"
		qGroupTypev2Task(4) = "&nbsp;IV. Internal Environment"
		qGroupTypev2Task(5) = "&nbsp;&nbsp;V. External Environment"
		qGroupTypev2Task(6) = "&nbsp;VI. The Candidate's Potential Situation in the Unit/Organization"
		
	dim qGroupTypev2Pos(6)
		qGroupTypev2Pos(1) = "&nbsp;&nbsp;I. The Position"
		qGroupTypev2Pos(2) = "&nbsp;II. Resources"
		qGroupTypev2Pos(3) = "III. Importance of Success"
		qGroupTypev2Pos(4) = "&nbsp;IV. Internal Environment"
		qGroupTypev2Pos(5) = "&nbsp;&nbsp;V. External Environment"
		qGroupTypev2Pos(6) = "&nbsp;VI. The Candidate's Potential Situation in the Unit/Organization"
	
else ' foreign version
	dim assetLangImgPath
		assetLangImgPath = "/asset/" & session("language") & "/"
	'	Asset 2.0 Task Question and section information - 76 questions
	redim qTextv2Task(76)
	'	I. The Task – 19 questions
		qTextv2Task(1) = "<img src='" & assetLangImgPath & "qTextv2Task_1.gif'>"
		qTextv2Task(2) = "<img src='" & assetLangImgPath & "qTextv2Task_2.gif'>"
		qTextv2Task(3) = "<img src='" & assetLangImgPath & "qTextv2Task_3.gif'>"
		qTextv2Task(4) = "<img src='" & assetLangImgPath & "qTextv2Task_4.gif'>"
		qTextv2Task(5) = "<img src='" & assetLangImgPath & "qTextv2Task_5.gif'>"
		qTextv2Task(6) = "<img src='" & assetLangImgPath & "qTextv2Task_6.gif'>"
		qTextv2Task(7) = "<img src='" & assetLangImgPath & "qTextv2Task_7.gif'>"
		qTextv2Task(8) = "<img src='" & assetLangImgPath & "qTextv2Task_8.gif'>"
		qTextv2Task(9) = "<img src='" & assetLangImgPath & "qTextv2Task_9.gif'>"
		qTextv2Task(10) = "<img src='" & assetLangImgPath & "qTextv2Task_10.gif'>"
		qTextv2Task(11) = "<img src='" & assetLangImgPath & "qTextv2Task_11.gif'>"
		qTextv2Task(12) = "<img src='" & assetLangImgPath & "qTextv2Task_12.gif'>"
		qTextv2Task(13) = "<img src='" & assetLangImgPath & "qTextv2Task_13.gif'>"
		qTextv2Task(14) = "<img src='" & assetLangImgPath & "qTextv2Task_14.gif'>"
		qTextv2Task(15) = "<img src='" & assetLangImgPath & "qTextv2Task_15.gif'>"
		qTextv2Task(16) = "<img src='" & assetLangImgPath & "qTextv2Task_16.gif'>"
		qTextv2Task(17) = "<img src='" & assetLangImgPath & "qTextv2Task_17.gif'>"
		qTextv2Task(18) = "<img src='" & assetLangImgPath & "qTextv2Task_18.gif'>"
		qTextv2Task(19) = "<img src='" & assetLangImgPath & "qTextv2Task_19.gif'>"

	'	II. Resources – 14 questions
		qTextv2Task(20) = "<img src='" & assetLangImgPath & "qTextv2Task_20a.gif'><br><img src='" & assetLangImgPath & "qTextv2Task_20b.gif'>"
		qTextv2Task(21) = "<img src='" & assetLangImgPath & "qTextv2Task_21.gif'>"
		qTextv2Task(22) = "<img src='" & assetLangImgPath & "qTextv2Task_22.gif'>"
		qTextv2Task(23) = "<img src='" & assetLangImgPath & "qTextv2Task_23.gif'>"
		qTextv2Task(24) = "<img src='" & assetLangImgPath & "qTextv2Task_24.gif'>"
		qTextv2Task(25) = "<img src='" & assetLangImgPath & "qTextv2Task_25.gif'>"
		qTextv2Task(26) = "<img src='" & assetLangImgPath & "qTextv2Task_26.gif'>"
		qTextv2Task(27) = "<img src='" & assetLangImgPath & "qTextv2Task_27.gif'>"
		qTextv2Task(28) = "<img src='" & assetLangImgPath & "qTextv2Task_28.gif'>"
		qTextv2Task(29) = "<img src='" & assetLangImgPath & "qTextv2Task_29.gif'>"
		qTextv2Task(30) = "<img src='" & assetLangImgPath & "qTextv2Task_30.gif'>"
		qTextv2Task(31) = "<img src='" & assetLangImgPath & "qTextv2Task_31.gif'>"
		qTextv2Task(32) = "<img src='" & assetLangImgPath & "qTextv2Task_32.gif'>"
		qTextv2Task(33) = "<img src='" & assetLangImgPath & "qTextv2Task_33.gif'>"

	'	III. Importance of Success – 13 questions
		qTextv2Task(34) = "<img src='" & assetLangImgPath & "qTextv2Task_34.gif'>"
		qTextv2Task(35) = "<img src='" & assetLangImgPath & "qTextv2Task_35a.gif'><br><img src='" & assetLangImgPath & "qTextv2Task_35b.gif'>"
		qTextv2Task(36) = "<img src='" & assetLangImgPath & "qTextv2Task_36.gif'>"
		qTextv2Task(37) = "<img src='" & assetLangImgPath & "qTextv2Task_37.gif'>"
		qTextv2Task(38) = "<img src='" & assetLangImgPath & "qTextv2Task_38.gif'>"
		qTextv2Task(39) = "<img src='" & assetLangImgPath & "qTextv2Task_39.gif'>"
		qTextv2Task(40) = "<img src='" & assetLangImgPath & "qTextv2Task_40.gif'>"
		qTextv2Task(41) = "<img src='" & assetLangImgPath & "qTextv2Task_41.gif'>"
		qTextv2Task(42) = "<img src='" & assetLangImgPath & "qTextv2Task_42.gif'>"
		qTextv2Task(43) = "<img src='" & assetLangImgPath & "qTextv2Task_43.gif'>"
		qTextv2Task(44) = "<img src='" & assetLangImgPath & "qTextv2Task_44.gif'>"
		qTextv2Task(45) = "<img src='" & assetLangImgPath & "qTextv2Task_45.gif'>"
		qTextv2Task(46) = "<img src='" & assetLangImgPath & "qTextv2Task_46.gif'>"
	'	IV. Internal Environment – 14 questions
		qTextv2Task(47) = "<img src='" & assetLangImgPath & "qTextv2Task_47.gif'>"
		qTextv2Task(48) = "<img src='" & assetLangImgPath & "qTextv2Task_48.gif'>"
		qTextv2Task(49) = "<img src='" & assetLangImgPath & "qTextv2Task_49.gif'>"
		qTextv2Task(50) = "<img src='" & assetLangImgPath & "qTextv2Task_50.gif'>"
		qTextv2Task(51) = "<img src='" & assetLangImgPath & "qTextv2Task_51.gif'>"
		qTextv2Task(52) = "<img src='" & assetLangImgPath & "qTextv2Task_52a.gif'><br><img src='" & assetLangImgPath & "qTextv2Task_52b.gif'>"
		qTextv2Task(53) = "<img src='" & assetLangImgPath & "qTextv2Task_53.gif'>"
		qTextv2Task(54) = "<img src='" & assetLangImgPath & "qTextv2Task_54.gif'>"
		qTextv2Task(55) = "<img src='" & assetLangImgPath & "qTextv2Task_55.gif'>"
		qTextv2Task(56) = "<img src='" & assetLangImgPath & "qTextv2Task_56.gif'>"
		qTextv2Task(57) = "<img src='" & assetLangImgPath & "qTextv2Task_57.gif'>"
		qTextv2Task(58) = "<img src='" & assetLangImgPath & "qTextv2Task_58.gif'>"
		qTextv2Task(59) = "<img src='" & assetLangImgPath & "qTextv2Task_59.gif'>"
		qTextv2Task(60) = "<img src='" & assetLangImgPath & "qTextv2Task_60.gif'>"
	'	V. External Environment – 7 questions
		qTextv2Task(61) = "<img src='" & assetLangImgPath & "qTextv2Task_61.gif'>"
		qTextv2Task(62) = "<img src='" & assetLangImgPath & "qTextv2Task_62.gif'>"
		qTextv2Task(63) = "<img src='" & assetLangImgPath & "qTextv2Task_63.gif'>"
		qTextv2Task(64) = "<img src='" & assetLangImgPath & "qTextv2Task_64.gif'>"
		qTextv2Task(65) = "<img src='" & assetLangImgPath & "qTextv2Task_65.gif'>"
		qTextv2Task(66) = "<img src='" & assetLangImgPath & "qTextv2Task_66.gif'>"
		qTextv2Task(67) = "<img src='" & assetLangImgPath & "qTextv2Task_67.gif'>"
	'	VI. The Candidate's Potential Situation in the Unit/Organization – 9 questions
		qTextv2Task(68) = "<img src='" & assetLangImgPath & "qTextv2Task_68.gif'>"
		qTextv2Task(69) = "<img src='" & assetLangImgPath & "qTextv2Task_69.gif'>"
		qTextv2Task(70) = "<img src='" & assetLangImgPath & "qTextv2Task_70.gif'>"
		qTextv2Task(71) = "<img src='" & assetLangImgPath & "qTextv2Task_71.gif'>"
		qTextv2Task(72) = "<img src='" & assetLangImgPath & "qTextv2Task_72.gif'>"
		qTextv2Task(73) = "<img src='" & assetLangImgPath & "qTextv2Task_73.gif'>"
		qTextv2Task(74) = "<img src='" & assetLangImgPath & "qTextv2Task_74.gif'>"
		qTextv2Task(75) = "<img src='" & assetLangImgPath & "qTextv2Task_75.gif'>"
		qTextv2Task(76) = "<img src='" & assetLangImgPath & "qTextv2Task_76.gif'>"

	'	Asset 2.0 Position Question and section information - 67 questions
	redim qTextv2Pos(67)
	'	I. The Position - 14 Questions
		qTextv2Pos(1) = "<img src='" & assetLangImgPath & "qTextv2Pos_1.gif'>"
		qTextv2Pos(2) = "<img src='" & assetLangImgPath & "qTextv2Pos_2.gif'>"
		qTextv2Pos(3) = "<img src='" & assetLangImgPath & "qTextv2Pos_3.gif'>"
		qTextv2Pos(4) = "<img src='" & assetLangImgPath & "qTextv2Pos_4.gif'>"
		qTextv2Pos(5) = "<img src='" & assetLangImgPath & "qTextv2Pos_5.gif'>"
		qTextv2Pos(6) = "<img src='" & assetLangImgPath & "qTextv2Pos_6.gif'>"
		qTextv2Pos(7) = "<img src='" & assetLangImgPath & "qTextv2Pos_7.gif'>"
		qTextv2Pos(8) = "<img src='" & assetLangImgPath & "qTextv2Pos_8.gif'>"
		qTextv2Pos(9) = "<img src='" & assetLangImgPath & "qTextv2Pos_9.gif'>"
		qTextv2Pos(10) = "<img src='" & assetLangImgPath & "qTextv2Pos_10.gif'>"
		qTextv2Pos(11) = "<img src='" & assetLangImgPath & "qTextv2Pos_11.gif'>"
		qTextv2Pos(12) = "<img src='" & assetLangImgPath & "qTextv2Pos_12.gif'>"
		qTextv2Pos(13) = "<img src='" & assetLangImgPath & "qTextv2Pos_13.gif'>"
		qTextv2Pos(14) = "<img src='" & assetLangImgPath & "qTextv2Pos_14.gif'>"
	'	II. Resources - 14 Questions
		qTextv2Pos(15) = "<img src='" & assetLangImgPath & "qTextv2Pos_15a.gif'><br><img src='" & assetLangImgPath & "qTextv2Pos_15b.gif'>"
		qTextv2Pos(16) = "<img src='" & assetLangImgPath & "qTextv2Pos_16.gif'>"
		qTextv2Pos(17) = "<img src='" & assetLangImgPath & "qTextv2Pos_17.gif'>"
		qTextv2Pos(18) = "<img src='" & assetLangImgPath & "qTextv2Pos_18.gif'>"
		qTextv2Pos(19) = "<img src='" & assetLangImgPath & "qTextv2Pos_19.gif'>"
		qTextv2Pos(20) = "<img src='" & assetLangImgPath & "qTextv2Pos_20.gif'>"
		qTextv2Pos(21) = "<img src='" & assetLangImgPath & "qTextv2Pos_21.gif'>"
		qTextv2Pos(22) = "<img src='" & assetLangImgPath & "qTextv2Pos_22.gif'>"
		qTextv2Pos(23) = "<img src='" & assetLangImgPath & "qTextv2Pos_23.gif'>"
		qTextv2Pos(24) = "<img src='" & assetLangImgPath & "qTextv2Pos_24.gif'>"
		qTextv2Pos(25) = "<img src='" & assetLangImgPath & "qTextv2Pos_25.gif'>"
		qTextv2Pos(26) = "<img src='" & assetLangImgPath & "qTextv2Pos_26.gif'>"
		qTextv2Pos(27) = "<img src='" & assetLangImgPath & "qTextv2Pos_27.gif'>"
		qTextv2Pos(28) = "<img src='" & assetLangImgPath & "qTextv2Pos_28.gif'>"
	'	III. Importance of Success  - 10 Questions
		qTextv2Pos(29) = "<img src='" & assetLangImgPath & "qTextv2Pos_29a.gif'><br><img src='" & assetLangImgPath & "qTextv2Pos_29b.gif'>"
		qTextv2Pos(30) = "<img src='" & assetLangImgPath & "qTextv2Pos_30.gif'>"
		qTextv2Pos(31) = "<img src='" & assetLangImgPath & "qTextv2Pos_31.gif'>"
		qTextv2Pos(32) = "<img src='" & assetLangImgPath & "qTextv2Pos_32.gif'>"
		qTextv2Pos(33) = "<img src='" & assetLangImgPath & "qTextv2Pos_33.gif'>"
		qTextv2Pos(34) = "<img src='" & assetLangImgPath & "qTextv2Pos_34.gif'>"
		qTextv2Pos(35) = "<img src='" & assetLangImgPath & "qTextv2Pos_35.gif'>"
		qTextv2Pos(36) = "<img src='" & assetLangImgPath & "qTextv2Pos_36.gif'>"
		qTextv2Pos(37) = "<img src='" & assetLangImgPath & "qTextv2Pos_37.gif'>"
		qTextv2Pos(38) = "<img src='" & assetLangImgPath & "qTextv2Pos_38.gif'>"
	'	IV. Internal Environment - 13 questions
		qTextv2Pos(39) = "<img src='" & assetLangImgPath & "qTextv2Pos_39.gif'>"
		qTextv2Pos(40) = "<img src='" & assetLangImgPath & "qTextv2Pos_40.gif'>"
		qTextv2Pos(41) = "<img src='" & assetLangImgPath & "qTextv2Pos_41.gif'>"
		qTextv2Pos(42) = "<img src='" & assetLangImgPath & "qTextv2Pos_42.gif'>"
		qTextv2Pos(43) = "<img src='" & assetLangImgPath & "qTextv2Pos_43.gif'>"
		qTextv2Pos(44) = "<img src='" & assetLangImgPath & "qTextv2Pos_44a.gif'><br><img src='" & assetLangImgPath & "qTextv2Pos_44b.gif'>"
		qTextv2Pos(45) = "<img src='" & assetLangImgPath & "qTextv2Pos_45.gif'>"
		qTextv2Pos(46) = "<img src='" & assetLangImgPath & "qTextv2Pos_46.gif'>"
		qTextv2Pos(47) = "<img src='" & assetLangImgPath & "qTextv2Pos_47.gif'>"
		qTextv2Pos(48) = "<img src='" & assetLangImgPath & "qTextv2Pos_48.gif'>"
		qTextv2Pos(49) = "<img src='" & assetLangImgPath & "qTextv2Pos_49.gif'>"
		qTextv2Pos(50) = "<img src='" & assetLangImgPath & "qTextv2Pos_50.gif'>"
		qTextv2Pos(51) = "<img src='" & assetLangImgPath & "qTextv2Pos_51.gif'>"
	'	V. External Environment - 7 Questions
		qTextv2Pos(52) = "<img src='" & assetLangImgPath & "qTextv2Pos_52.gif'>"
		qTextv2Pos(53) = "<img src='" & assetLangImgPath & "qTextv2Pos_53.gif'>"
		qTextv2Pos(54) = "<img src='" & assetLangImgPath & "qTextv2Pos_54.gif'>"
		qTextv2Pos(55) = "<img src='" & assetLangImgPath & "qTextv2Pos_55.gif'>"
		qTextv2Pos(56) = "<img src='" & assetLangImgPath & "qTextv2Pos_56.gif'>"
		qTextv2Pos(57) = "<img src='" & assetLangImgPath & "qTextv2Pos_57.gif'>"
		qTextv2Pos(58) = "<img src='" & assetLangImgPath & "qTextv2Pos_58.gif'>"
	'	VI. The Candidate's Potential Situation in the Unit/Organization - 9 Questions
		qTextv2Pos(59) = "<img src='" & assetLangImgPath & "qTextv2Pos_59.gif'>"
		qTextv2Pos(60) = "<img src='" & assetLangImgPath & "qTextv2Pos_60.gif'>"
		qTextv2Pos(61) = "<img src='" & assetLangImgPath & "qTextv2Pos_61.gif'>"
		qTextv2Pos(62) = "<img src='" & assetLangImgPath & "qTextv2Pos_62.gif'>"
		qTextv2Pos(63) = "<img src='" & assetLangImgPath & "qTextv2Pos_63.gif'>"
		qTextv2Pos(64) = "<img src='" & assetLangImgPath & "qTextv2Pos_64.gif'>"
		qTextv2Pos(65) = "<img src='" & assetLangImgPath & "qTextv2Pos_65.gif'>"
		qTextv2Pos(66) = "<img src='" & assetLangImgPath & "qTextv2Pos_66.gif'>"
		qTextv2Pos(67) = "<img src='" & assetLangImgPath & "qTextv2Pos_67.gif'>"
	
	redim qGroupv1(6)' block of questions
		qGroupv1(0) = 0 'section 1, 19 questions
		qGroupv1(1) = 19 'section 2, 14 questions
		qGroupv1(2) = 33 'section 3, 13 questions
		qGroupv1(3) = 46 'section 4, 13 questions
		qGroupv1(4) = 59 'section 5, 7 questions
		qGroupv1(5) = 66 'section 6, 9 questions
		qGroupv1(6) = 75
		
	redim qGroupv2Task(6)' block of questions
		qGroupv2Task(0) = 0 'section 1, 19 questions
		qGroupv2Task(1) = 19 'section 2, 14 questions
		qGroupv2Task(2) = 33 'section 3, 13 questions
		qGroupv2Task(3) = 46 'section 4, 14 questions
		qGroupv2Task(4) = 60 'section 5, 7 questions
		qGroupv2Task(5) = 67 'section 6, 9 questions
		qGroupv2Task(6) = 76
		
	redim qGroupv2Pos(6)' block of questions
		qGroupv2Pos(0) = 0 'section 1, 14 questions
		qGroupv2Pos(1) = 14 'section 2, 14 questions
		qGroupv2Pos(2) = 28 'section 3, 10 questions
		qGroupv2Pos(3) = 38 'section 4, 13 questions
		qGroupv2Pos(4) = 51 'section 5, 7 questions
		qGroupv2Pos(5) = 58 'section 6, 9 questions
		qGroupv2Pos(6) = 67
		
	redim qGroupTypev1(6)
		qGroupTypev1(1) = "<img src='" & assetLangImgPath & "qGroupTypev_1.gif'>"
		qGroupTypev1(2) = "<img src='" & assetLangImgPath & "qGroupTypev_2.gif'>"
		qGroupTypev1(3) = "<img src='" & assetLangImgPath & "qGroupTypev_3.gif'>"
		qGroupTypev1(4) = "<img src='" & assetLangImgPath & "qGroupTypev_4.gif'>"
		qGroupTypev1(5) = "<img src='" & assetLangImgPath & "qGroupTypev_5.gif'>"
		qGroupTypev1(6) = "<img src='" & assetLangImgPath & "qGroupTypev_6.gif'>"
		
	redim qGroupTypev2Task(6)
		qGroupTypev2Task(1) = "<img src='" & assetLangImgPath & "qGroupTypev2Task_1.gif'>"
		qGroupTypev2Task(2) = "<img src='" & assetLangImgPath & "qGroupTypev2Task_2.gif'>"
		qGroupTypev2Task(3) = "<img src='" & assetLangImgPath & "qGroupTypev2Task_3.gif'>"
		qGroupTypev2Task(4) = "<img src='" & assetLangImgPath & "qGroupTypev2Task_4.gif'>"
		qGroupTypev2Task(5) = "<img src='" & assetLangImgPath & "qGroupTypev2Task_5.gif'>"
		qGroupTypev2Task(6) = "<img src='" & assetLangImgPath & "qGroupTypev2Task_6.gif'>"
		
	redim qGroupTypev2Pos(6)
		qGroupTypev2Pos(1) = "<img src='" & assetLangImgPath & "qGroupTypev2Pos_1.gif'>"
		qGroupTypev2Pos(2) = "<img src='" & assetLangImgPath & "qGroupTypev2Pos_2.gif'>"
		qGroupTypev2Pos(3) = "<img src='" & assetLangImgPath & "qGroupTypev2Pos_3.gif'>"
		qGroupTypev2Pos(4) = "<img src='" & assetLangImgPath & "qGroupTypev2Pos_4.gif'>"
		qGroupTypev2Pos(5) = "<img src='" & assetLangImgPath & "qGroupTypev2Pos_5.gif'>"
		qGroupTypev2Pos(6) = "<img src='" & assetLangImgPath & "qGroupTypev2Pos_6.gif'>"

end if ' session("language") = "usa"	
%>