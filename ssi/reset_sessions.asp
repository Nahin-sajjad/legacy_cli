<%
'	3/8/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com
'	Variables from global.asa code

'		+++++	Admin area vars
		session("adminID") = 0 ' Company access levels
		session("adminFullName") = ""
		session("translatorAccess") = false ' lowest level clearance (language translations)
		session("passAccess") = false ' low level clearance
		session("adminAccess") = false ' mid level clearance
		session("webMasterAccess") = false ' high level clearance
		session("searchField") = ""
		session("searchText") = ""
		session("searchFilter") = ""
		session("sortBy") = ""
		session("lowHigh") = ""
		session("recordsPerPage") = 30 ' records per page on admin screens			
		session("menuTree") = ":" ' 5/8/2004 - structure of nav.asp menu
		
		session("administratorYear") = cStr(year(date()))
		session("instrumentYear") = cStr(year(date()))
		session("logYear") = cStr(year(date()))
		session("documentYear") = cStr(year(date()))
		session("linkYear") = cStr(year(date()))
		session("leadYear") = cStr(year(date()))
		session("memberYear") = cStr(year(date()))
		session("leaderYear") = cStr(year(date()))
		session("orderYear") = cStr(year(date()))
		session("productYear") = cStr(year(date()))
		
'		+++++	Shopping cart vars
		session("cartSummaryHtml") = "The cart is empty"
		session("orderSaved") = false
		
		session("cartItem") = 0 ' how many items in the cart
		for c = 1 to application("maxQty")
			session("itemID" & c ) = ""
			session("itemNum" & c ) = ""
			session("itemName" & c ) = ""
			session("itemQ" & c ) = 0
			session("itemPrice" & c ) = 0
		next

'		+++++	Customer order system vars
'		Vars from shipping_edit screen used by the invoice systems
		session("shipMethodID") = 2 ' ups ground default
		session("poNum") = ""
		session("comments") = "" ' order comments

'		+++++	Customer / group leader Intranet vars
		session("memberID") = 0 ' Resource Center & cart system
		session("memberAccess") = false
		session("memberName") = ""
		session("accountType") = 0
		session("orderTypeID") = 0
		
		session("memberGroupCode") = 0
		session("groupMenuHtml") = ""
		
'		ASI specific vars
		session("overlayRecord1") = ""
		session("overlayRecord2") = ""
		
		session("groupCode") = 0
		session("groupName") = ""
		session("groupTypeID") = 0
		
		session("asiAllowed") = false ' access to use an ASI inventory
		session("oasiAllowed") = false ' access to use an OASI inventory
		session("assetAllowed") = false ' access to use an ASSET inventory
		session("aspAsiAllowed") = false ' access to use an ASI inventory
		session("aspOasiAllowed") = false ' access to use an OASI inventory
		session("asi360Allowed") = false ' access to use an ASI inventory
		session("aspAsi360Allowed") = false ' access to use an ASI inventory
		
'		ASI ASSET vars		
		for c = 1 to 6
			Session("asset" & c) = ""
		next
	
'		ASI L-BL Inventory vars
		'session("language") = "usa" ' default, Matches folder name for foreign language images
		session("lblVersion") = "" ' 13R, 13O, 13A
		session("section1OK") = false
		session("section2OK") = false
		session("section2") = ""
		session("section2index") = 0
		for c = 1 to 9
			session("section2batch" & c) = ""
		next
		
		session("asiID") = 0 ' ASI ID# for inventories
		session("resultsAccess") = false ' access to view inventory results after submission
	
		session("invDate") = ""
		session("invTitle") = ""
		session("invFirstName") = ""
		session("invLastName") = ""
		session("invAddress") = ""
		session("invAddress2") = ""
		session("invCity") = ""
		session("invState") = ""
		session("invZip") = ""
		session("invCountry") = 840
		session("invPhone") = ""
		session("invEmail") = ""
		session("invUserName") = ""
		session("invPassWord") = ""
		session("redirectedInventory") = ""
		
		session("relToFocalPerson1") = null
		session("relToFocalPerson2") = null
		session("relToFocalPerson3") = null
		session("relToFocalPerson4") = null
		session("relToFocalPerson5") = null
		session("focalPerson") = null
		session("focalPersonName") = ""
		
		session("lblStart") = 0
		
		session("showGovOnly") = false ' 8/13/2003 - for SOC and NAICS lookup utilities
		session("showAllSOC") = false ' 10/22/2003 - used in admin area to view all codes
		
		session("deleteActive") = false ' 5/8/2004 - allow record delete in admin area

		if Request.QueryString("redirecturl") <> "" then Response.Redirect(Request.QueryString("redirecturl"))
%>
