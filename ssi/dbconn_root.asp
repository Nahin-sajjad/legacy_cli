<%
'	ADO database connection settings
'	Use this ssi on pages in the root folder

'	Also be sure to update the connection string located in /Scripts/sendQueuedEmails.php

	sPort="3306"
	sServer="localhost"
	sUser="connectiveleader"
	sPassword="c^C3safGTssS3GC3"
	'sDriver="{MySQL ODBC 5.3 UNICODE DRIVER}"
	sDriver="{MySQL ODBC 5.3 ANSI Driver}"	
	sCharset="utf8"

'	adminPath = Server.MapPath("_private/admin.mdb")
'	adminConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & adminPath & ";"
	adminConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "admin" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"

'	assetPath = Server.MapPath("_private/asset.mdb")
'	assetConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & assetPath & ";"
	assetConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "asset" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"

'	codesPath = Server.MapPath("_private/codes.mdb")
'	codesConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & codesPath & ";"
	codesConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "codes" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"

'	comPath = Server.MapPath("_private/composites.mdb")
'	comConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & comPath & ";"
	comConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "composites" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"

'	instPath = Server.MapPath("_private/instruments.mdb")
'	instConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & instPath & ";"
	instConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "instruments" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"

'	userInvPath = Server.MapPath("/_private/userInv.mdb")
'	userInvConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & userInvPath & ";"
	userInvConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "userInv" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"
	
'	logPath = Server.MapPath("_private/log.mdb")
'	logConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & logPath & ";"
	logConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "log" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"
	
'	statsPath = Server.MapPath("_private/stats.mdb")
'	statsConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & statsPath & ";"
	statsConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "stats" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"

'	keywordsPath = Server.MapPath("/_private/keywords.mdb")
'	keywordsConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & keywordsPath & ";"
	keywordsConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "keywords" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"

'	recordsPath = Server.MapPath("_private/records.mdb")
'	recordsConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & recordsPath & ";"
	recordsConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "records" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"
	
'	productsPath = Server.MapPath("_private/products.mdb")
'	productsConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & productsPath & ";"
	productsConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "products" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"
	
'	languagePath = Server.MapPath("_private/language.mdb")
'	languageConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & languagePath & ";"
	languageConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "language" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;charset=UTF8;"

'	emailPath = Server.MapPath("/_private/emails.mdb")
'	emailConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & emailPath & ";"
	emailConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "emails" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"	

'	linkedinPath = Server.MapPath("/_private/linkedin.mdb")
'	linkedinConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & emailPath & ";"
	linkedinConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "linkedin" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"	

	jobseekersConn = "charset=" & sCharset & "; Driver=" & sDriver & ";Server=" & sServer & ";Port=" & sPort & ";Database=" & "jobseekers" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"	
	
%>