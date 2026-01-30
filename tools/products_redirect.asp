<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true

	searchField = Request.form("searchField")
	if isNull(searchField) or searchField = "" then Response.Redirect("products_display.asp")

	searchText = Request.form("searchText")
	if not isNumeric(searchText) or searchText = "" then Response.Redirect("products_display.asp")

	Session("searchField") = Request.Form("searchField") ' get form field
	Session("searchText") = Request.Form("searchText") ' get form field

	select case searchField
		case "depID"
			Response.Redirect("../" & application("itemListsFolder") & "/department_" & searchText & ".asp")

		case "catID"
			Response.Redirect("../" & application("itemListsFolder") & "/category_" & searchText & ".asp")

		case "manID"
			Response.Redirect("../" & application("itemListsFolder") & "/manufacturer_" & searchText & ".asp")


	end select

	Response.Redirect("products_display.asp")
%>