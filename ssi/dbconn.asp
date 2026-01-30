<%
' ADO database connection settings (LOCAL server)
' This SSI is included by Classic ASP pages in subfolders.
' Also update /Scripts/sendQueuedEmails.php to match (see note below).

' ---- Base connection (ODBC Driver 17/18) ----
' Uses default instance on port 1433. If you changed the port, replace 1433.
sConnectionString = "Provider=MSOLEDBSQL;" & _
                    "Server=localhost,1433;" & _
                    "Uid=clidbuser;" & _
                    "Pwd=fasfDhfdFVcsdf&s&kijuhy;" & _
                    "Encrypt=yes;TrustServerCertificate=yes;" & _
                    "Connection Timeout=30;"

' ---- Per-database connection strings ----
adminConn       = "Database=admin;"       & sConnectionString
assetConn       = "Database=asset;"       & sConnectionString
codesConn       = "Database=codes;"       & sConnectionString
comConn         = "Database=composites;"  & sConnectionString
emailConn       = "Database=emails;"      & sConnectionString
instConn        = "Database=instruments;" & sConnectionString
jobseekersConn  = "Database=jobseekers;"  & sConnectionString
keywordsConn    = "Database=keywords;"    & sConnectionString
languageConn    = "Database=language;"    & sConnectionString
linkedinConn    = "Database=linkedin;"    & sConnectionString
logConn         = "Database=log;"         & sConnectionString
productsConn    = "Database=products;"    & sConnectionString
recordsConn     = "Database=records;"     & sConnectionString
statsConn       = "Database=stats;"       & sConnectionString
userInvConn     = "Database=userinv;"     & sConnectionString  ' <-- ensure actual DB name; change to userInv if that's how you restored it
%>
