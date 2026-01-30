<%
		response.Redirect("http://cnn.com")

		if session("onWeb") then
			if not isNull(parseEmail(emailTo)) then 
				if emailBodyFormat = 1 then
					HTML=0
				else
					HTML=1
				end if

			dim fs,f,rand
			Randomize
			rand = (Int((9999999-1000000+1)*Rnd+1000000))
			set fs=Server.CreateObject("Scripting.FileSystemObject")
			set f=fs.CreateTextFile("C:\Inetpub\vhosts\connectiveleadership.com\httpdocs\temp\test"&rand&".txt",true)
			f.write(emailMessage)
			f.close
			set f=nothing
			set fs=nothing
			
'			Response.Redirect "/ssi/emailProcess.php?emailTo="&emailTo&"&emailFrom="&emailFrom&"&emailSubject="&emailSubject&"&emailBodyFormat="&emailBodyFormat&"&emailId="&rand&""

%>			
			
			<script>
			function loadXMLDoc()
				{
				var xmlhttp;
				xmlhttp=new XMLHttpRequest();
				xmlhttp.open("POST","emailProcess.php",true);
				xmlhttp.setRequestHeader("Content-type","application/x-www-form-urlencoded");
				xmlhttp.send("emailTo="&emailTo&"&emailFrom="&emailFrom&"&emailSubject="&emailSubject&"&emailBodyFormat="&emailBodyFormat&"&emailId="&rand&"");
			}
			</script>

<%
			end if
			
		end if

%>