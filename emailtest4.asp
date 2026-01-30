<%

' http://msdn.microsoft.com/en-us/library/ms526318(v=exchg.10).aspx
' Its good practice to use the module constants defined in the
' type library for the names.  The full names are used here to
' indicate that this is what is going on

 Const cdoSendUsingMethod        = _
 "http://schemas.microsoft.com/cdo/configuration/sendusing"
 Const cdoSendUsingPort          = 2
 Const cdoSMTPServer             = _
 "http://schemas.microsoft.com/cdo/configuration/smtpserver"
 Const cdoSMTPServerPort         = _
 "http://schemas.microsoft.com/cdo/configuration/smtpserverport"
 Const cdoSMTPConnectionTimeout  = _
 "http://schemas.microsoft.com/cdo/configuration/smtpconnectiontimeout"
 Const cdoSMTPAuthenticate       = _
 "http://schemas.microsoft.com/cdo/configuration/smtpauthenticate"
 Const cdoBasic                  = 1
 Const cdoSendUserName           = _
 "http://schemas.microsoft.com/cdo/configuration/sendusername"
 Const cdoSendPassword           = _
 "http://schemas.microsoft.com/cdo/configuration/sendpassword"
 'Use SSL for the connection (False or True)
 Const cdoSendTLS        = _
 "http://schemas.microsoft.com/cdo/configuration/smtpusessl"

' create CDOSYS objects
Set myMail.Configuration = CreateObject("CDO.Configuration")
Set Fields = myMail.Configuration.Fields

' CDOSYS SMTP configuration
With Fields
 .Item(cdoSendUsingMethod)       = cdoSendUsingPort
 .Item(cdoSMTPServer)            = "smtp.office365.com"
 .Item(cdoSMTPServerPort)        = 587 ' SMTP port, 587 is possible too
 .Item(cdoSMTPAuthenticate)      = cdoBasic ' send using SMTP authentication
 .Item(cdoSendUserName)          = "cli@connectiveleadership.com"  ' email address username
 .Item(cdoSendPassword)          = "b8&7Y4Sj2ptf!!$rainy55Mic"
 .Item(cdoSendTLS)               = true 'send using TLS
 .Update 'update the configuration
End With

%>