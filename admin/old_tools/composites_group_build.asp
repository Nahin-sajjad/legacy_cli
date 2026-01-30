<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<%	
'		rsDB("zip") = rCount' # of records in composite
'		rsDB("city") = avgAge
'		rsDB("state") = avgEdu
	
	pageTitle = "Create the Group Composite Set"
	
	groupCode = Request.QueryString("groupCode")
	if groupCode = "" then Response.Redirect("inventory.asp")
	if not isNumeric(groupCode) then Response.Redirect("inventory.asp")
		
	function setValues()' set the style(x,y), cMean(y), avgAge and avgEdu values
		gCount = 0 ' group count
		mCount = 0 ' males count
		fCount = 0 ' females count
		ageCount = 0
		eduCount = 0
		fAgeCount = 0
		fEduCount = 0
		mAgeCount = 0
		mEduCount = 0
		for count = 0 to 11 ' 0=cMean, 1-9 styles,10=age,11=edu
			style(count,1) = 0 ' group scores
			style(count,2) = 0 ' male scores
			style(count,3) = 0 ' female scores
			style(count,4) = 0 ' sum of (group SD)squared
			style(count,5) = 0 ' sum of (male SD)squared
			style(count,6) = 0 ' sum of (female SD)squared
		next

		While Not rsDB.EOF ' add style scores for this group
			gCount = gCount + 1
			age = null
			comEdu = null
			for count = 1 to 9
				styleScore	= cdbl(rsDB("style" & count))
				style(count,1) = style(count,1) + styleScore
				style(count,4) = style(count,4) + (styleScore * styleScore) ' Used for standard dev. (sum of Xsquared)
			next	
					
'			SDev = square root of[ (sum of Xsquared -((sum of X)*(sum of X)/N))/ (N-1)) ]

			cMean = cdbl(rsDB("cMean"))
			style(0,1) = style(0,1) + cMean
			style(0,4) = style(0,4) + (cMean * cMean)' standard dev.
			
			if isNumeric(rsDB("age")) AND rsDB("age") <> "" then
				age = cdbl(rsDB("age"))
				style(10,1) = style(10,1) + age
				style(10,4) = style(10,4) + (age * age)' standard dev.
				ageCount = ageCount + 1
			end if
			
			if isNumeric(rsDB("completed_education")) then
				comEdu = cdbl( rsDB("completed_education"))
				style(11,1) = style(11,1) + comEdu
				style(11,4) = style(11,4) + (comEdu * comEdu)' standard dev.
				eduCount = eduCount + 1
			end if
				
			if rsDB("sex") = 1 then 'add males
				mCount = mCount + 1
				
				for count = 1 to 9
					styleScore	= cdbl(rsDB("style" & count))
					style(count,2) = style(count,2) + styleScore
					style(count,5) = style(count,5) + (styleScore * styleScore)' standard dev.
				next

				style(0,2) = style(0,2) + cMean
				style(0,5) = style(0,5) + (cMean * cMean)' standard dev.

				if isNumeric(age) then
					style(10,2) = style(10,2) + age
					style(10,5) = style(10,5) + (age * age)' standard dev.
					mAgeCount = mAgeCount + 1
				end if
				if isNumeric(comEdu) then
					style(11,2) = style(11,2) + comEdu
					style(11,5) = style(11,5) + (comEdu * comEdu)' standard dev.
					mEduCount = mEduCount + 1
				end if
			end if
					
			if rsDB("sex") = 2 then 'add females
				fCount = fCount + 1
				
				for count = 1 to 9
					styleScore	= cdbl(rsDB("style" & count))
					style(count,3) = style(count,3) + styleScore
					style(count,6) = style(count,6) + (styleScore * styleScore)' standard dev.
				next
				
				style(0,3) = style(0,3) + cMean
				style(0,6) = style(0,6) + (cMean * cMean)' standard dev.
				
				if isNumeric(age) then
					style(10,3) = style(10,3) + age
					style(10,6) = style(10,6) + (age * age)' standard dev.
					fAgeCount = fAgeCount + 1
				end if
				if isNumeric(comEdu) then
					style(11,3) = style(11,3) + comEdu
					style(11,6) = style(11,6) + (comEdu * comEdu)' standard dev.
					fEduCount = fEduCount + 1
				end if					
			end if
					
			rsDB.MoveNext
		Wend
		
'		+++++++++++++ average scores
		if gCount = 0  then
			for c = 0 to 11
				style(c,1) = 0
				style(c,4) = 0
			next
			else
				for c = 0 to 9 ' 9 styles + the cumulative mean.
	'				SDev = square root of[ (sum of Xsquared -((sum of X)*(sum of X)/N))/ (N-1)) ]
	'				SDev = sqr(1161-((87*87)/9))/(9-1)
		            if gCount > 1 then
						style(c,4) = round(sqr((style(c,4) - ((style(c,1) * style(c,1)) / gCount)) / (gCount-1)),1)' calculate sDev before calculating style mean
						Response.Write("<br>style(c,4)=" & style(c,4) & " : style(c,1)=" & style(c,1) & " : gCount=" & gCount)
						else
							style(c,4) = 0
					end if       
					style(c,1) = round((style(c,1) / gCount),1)' average style scores
	'				Response.Write("<br> style" & c & " sDev=" & style(c,1))
				next
						
				if ageCount > 1 then
					style(10,4) = round(sqr((style(10,4) - ((style(10,1) * style(10,1)) / ageCount)) / (ageCount-1)),1) ' calculate sDev
					else
						style(10,4) = 0
				end if
				if ageCount > 0 then	
					style(10,1) = round((style(10,1) / ageCount),1)' age
				end if
				
				if eduCount > 1 then
					style(11,4) = round(sqr((style(11,4) - ((style(11,1) * style(11,1)) / eduCount)) / (eduCount-1)),1) ' calculate sDev
					else
						style(11,4) = 0
				end if
				if eduCount > 0 then							
					style(11,1) = round((style(11,1) / eduCount),1)' completed_education
				end if
		end if
			
		if mCount = 0 then ' set default values
			for c = 0 to 11
				style(c,2) = 0
				style(c,5) = 0
			next
			else ' avoid division by zero
				for c = 0 to 9
					if mCount > 1 then
						Response.Write("<br>c=" & c & ": style(c,5)=" & style(c,5) & ": style(c,2)=" & style(c,2) & ": mCount=" & mCount)
						Response.Write(": SD=" & (style(c,5) - ((style(c,2) * style(c,2)) / mCount)) / (mCount-1))
						style(c,5) = round(sqr((style(c,5) - ((style(c,2) * style(c,2)) / mCount)) / (mCount-1)),1) ' calculate sDev before calculating style mean
						else
							style(c,5) = 0
					end if
					style(c,2) = round((style(c,2) / mCount),1)' average style scores
				next
				
				if mAgeCount > 1 then
					style(10,5) = round(sqr((style(10,5) - ((style(10,2) * style(10,2)) / mAgeCount)) / (mAgeCount-1)),1) ' calculate sDev
					else
						style(10,5) = 0
				end if
				style(10,2) = round((style(10,2) / mAgeCount),1)' age
				
				if mEduCount > 1 then
					style(11,5) = round(sqr((style(11,5) - ((style(11,2) * style(11,2)) / mEduCount)) / (mEduCount-1)),1) ' calculate sDev
'					style(11,5) = 0 ' SD issue 9/11/6
					else
						style(11,5) = 0
				end if
				style(11,2) = round((style(11,2) / mEduCount),1)' completed_education
		end if
		
		if fCount = 0 then' set default values
			for c = 0 to 11
				style(c,3) = 0
				style(c,6) = 0
			next
			else' avoid division by zero
				for c = 0 to 9
					if fCount > 1 then
						style(c,6) = round(sqr((style(c,6) - ((style(c,3) * style(c,3)) / fCount)) / (fCount-1)),1)' calculate sDev before calculating style mean
						else
							style(c,6) = 0
					end if
					style(c,3) = round((style(c,3) / fCount),1)' average style scores
				next
				
				if fAgeCount > 1 then
					style(10,6) = round(sqr((style(10,6) - ((style(10,3) * style(10,3)) / fAgeCount)) / (fAgeCount-1)),1) ' calculate sDev
					else
						style(10,6) = 0
				end if
				style(10,3) = round((style(10,3) / fAgeCount),1)' age
				
				if fEduCount > 1 then
					style(11,6) = round(sqr((style(11,6) - ((style(11,3) * style(11,3)) / fEduCount)) / (fEduCount-1)),1) ' calculate sDev
					else
						style(11,6) = 0
				end if	
				style(11,3) = round((style(11,3) / fEduCount),1)' completed_education
		end if
	end function

	
	sub saveData(subLblVersion,rCount,comCode)' groupCode must be set
		SQL = "SELECT composites.* FROM composites WHERE ((composites.groupCode = " & groupCode & ") AND (composites.lblVersion = '" & subLblVersion & "'))"  ' 13C = db composite
		rsDB.Open SQL, comConn,0,1
		If rsDB.EOF And rsDB.BOF Then ' no composite yet, create one
			rsDB.Close
			rsDB.Open "composites",comConn,1,3
			rsDB.AddNew
			rsDB("dateAdded") = date()
			rsDB("activeRecord") = true
			rsDB.Update
			compositeID = rsDB("compositeID") ' get record ID#
			rsDB.Close
						
			rsDB.Open "stanDev",comConn,1,3
			rsDB.AddNew
			rsDB("compositeID") = compositeID ' set record ID#
			rsDB.Update
			
			else ' composite exists, retrieve record ID#
				compositeID = rsDB("compositeID")
				
		end if
		rsDB.Close

		Select case subLblVersion
			case "13G"
				lblType = "Group ASI"
			case "13M"
				lblType = "Male ASI"
			case "13F"
				lblType = "Female ASI"
			case "13GO"
				lblType = "Group OASI"
			case "13MO"
				lblType = "Male OASI"
			case "13FO"
				lblType = "Female OASI"
		end select

	'	Save composite info to database	
		SQL = "SELECT composites.*, stanDev.* FROM composites INNER JOIN stanDev ON stanDev.compositeID = composites.compositeID WHERE composites.compositeID=" & compositeID
		rsDB.Open SQL, comConn,1,3
		if not rsDB.EOF then
			rsDB("dateUpdated") = date()
			rsDB("lblVersion") = subLblVersion
			rsDB("groupCode") = groupCode
		
			rsDB("comCount") = rCount' # of records in composite
			rsDB("title") = lblType & " composite"
	
			rsDB("avgAge") = style(10,comCode)
			rsDB("sdAge") = style(10,comCode+3)
			rsDB("avgEdu") = style(11,comCode)
			rsDB("sdEdu") = style(11,comCode+3)
			
			if buildText = "" then buildText = null
			rsDB("buildText") = buildText
			
			for count = 1 to 9
				rsDB("style" & count) = style(count,comCode)
				rsDB("sdStyle" & count) = style(count,comCode+3) ' standard dev
			next
			rsDB("cMean") = style(0,comCode)
			rsDB("sdcMean") = style(0,comCode+3)
	
			rsDB.Update
		end if
		rsDB.Close
		
	end sub
	
	dim style(11,6) ' 0=style name: 1=group scores: 2=male scores: 3=female scores: 4=sum of (group SD)squared: 5=sum of (male SD)squared: 6=sum of (female SD)squared
	style(0,0) = "Cumulative Mean"
	style(1,0) = "Intrinsic"
	style(2,0) = "Competitive"
	style(3,0) = "Power"
	style(4,0) = "Personal"
	style(5,0) = "Social"
	style(6,0) = "Entrusting"
	style(7,0) = "Collaborative"
	style(8,0) = "Contributory"
	style(9,0) = "Vicarious"
	style(10,0) = "Age"
	style(11,0) = "completed_education"
	
'	global vars
	gCount = 0 ' group count
	mCount = 0 ' males count
	fCount = 0 ' females count
	ageCount = 0
	eduCount = 0
	fAgeCount = 0
	fEduCount = 0
	mAgeCount = 0
	mEduCount = 0
	
	pageTitle = pageTitle & " for group " & groupCode
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<%
	Response.Write("<div align='center'><center>" & chr(10))' Main table
	Response.Write("<table border='0' cellpadding='0' cellspacing='0' width='640'>" & chr(10))

'	recDisplay = "../" & application("graphFolder") & "/graph_setup.asp?ID="
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")

	baseSQL = "SELECT contact.groupCode, contact.lblVersion, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
	fromSQL = "FROM (contact INNER JOIN userInfo ON contact.ID = userInfo.ID) INNER JOIN demog ON contact.ID = demog.ID "
	whereSQLasi =  "WHERE (contact.groupCode=" & groupCode & " AND contact.lblVersion='13R' AND activeRecord=true)"
	whereSQLoasi = "WHERE (contact.groupCode=" & groupCode & " AND contact.lblVersion='13O' AND activeRecord=true)"

'	++++++++++++++  create ASI Composites ++++++++++++
	SQL = baseSQL & fromSQL & whereSQLasi
	rsDB.Open SQL, instConn, 0,1 ' get all 13R inventories for this group number
	if rsDB.BOF And rsDB.EOF then ' no 13r records
		rsDB.Close
		set rsDB = nothing
		Response.Write("<tr><td colspan='2' align='center'>There are no ASI (13R) records for group " & groupCode & ".</td></tr>")
		else
			call setValues()
			rsDB.Close
			
			call saveData("13G",gCount,1)'	save group asi composite in database
			call saveData("13M",mCount,2)'	save male asi composite in database
			call saveData("13F",fCount,3)'	save female asi composite in database
	end if' rsDB.BOF And rsDB.EOF - no ASI (13r's) found
	
'	++++++++++++++  create OASI Composites +++++++++++
	SQL = baseSQL & fromSQL & whereSQLoasi
	rsDB.Open SQL, instConn, 0,1 ' get all 13O inventories for this group number
	if rsDB.BOF And rsDB.EOF then ' no 13o records
		rsDB.Close
		set rsDB = nothing
		Response.Write("<tr><td colspan='16' align='center'>There are no OASI (13O) records for group " & groupCode & ".</td></tr>")
		else
			call setValues()
			rsDB.Close
			
			call saveData("13GO",gCount,1)'  save group oasi composite in database
			call saveData("13MO",mCount,2)'  save male oasi composite in database
			call saveData("13FO",fCount,3)'  save female oasi composite in database
	end if' rsDB.BOF And rsDB.EOF - no OASI (13o's) found

	Response.write("</table></center></div>" &chr(10))

	Set rsDB = Nothing

	Response.Redirect("groups_display.asp?groupCode=" & groupCode )

%>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>