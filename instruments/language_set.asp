<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com
	
	if Request.QueryString("language") <> "" then
		session("language") = lCase(Request.QueryString("language"))
		Response.Cookies("language") = lCase(Request.QueryString("language"))
		Response.Cookies("language").Expires = DATE() + 1825
	end if
	If Request.Cookies ("language") <> "" then
		session("language") = Request.Cookies ("language")
		else
			if session("language") = "" or isNull(session("language")) then session("language") = "usa"
	end if

	refererPath = Request.ServerVariables("HTTP_REFERER")
	if len(refererPath) then refererPage = right(refererPath,len(refererPath)-inStrRev(refererPath,"/"))
'	if inStr(refererPage,"?") then refererPage = left(refererPage,inStr(refererPage,"?")-1)' remove old querystring
	dim p_uid
	p_uid=""
	'removed  and cstr(session("groupCode")) <> "" from the if statement below 03062020
	if not isNull(session("groupCode")) and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	end if

'	p_uid = Request.Form("p_uid") & ""
'	if p_uid = "" then
'		p_uid = Request.QueryString("p_uid") & ""
'	end if
	if not IsEmpty(p_uid) and not IsNull(p_uid) and p_uid <> "" then
		p_uid = p_uid & ""
		call saveTmpInstrumentsData() 'save the session variables
	end if
	'Response.Write("<br>refererPath=" & refererPath )
	'Response.Write("<br>refererPage=" & refererPage ):response.end
	if p_uid="" then session("nopiderror")="1" else session("nopiderror")=""
'	if inStr(refererPage,"?p_uid") or inStr(refererPage,"&p_uid") then
	Response.Redirect( refererPage )
'	else
'		if inStr(refererPage,"?") then
'			Response.Redirect( refererPage & "&p_uid=" & p_uid )
'		else
'			Response.Redirect( refererPage & "?p_uid=" & p_uid )
'		end if
'	end if
	
'	Response.Write("<br>refererPath=" & refererPath )
'	Response.Write("<br>refererPage=" & refererPage )
	
%>
