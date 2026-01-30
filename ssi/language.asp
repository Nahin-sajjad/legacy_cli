<%
if isNull(session("language")) or session("language") = "" then session("language") = "usa"
session("language") = lCase(session("language"))
selectedlanguage = session("language")
activeLanguage = "lang_" & selectedlanguage
%>