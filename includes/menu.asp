  <div id="boxtab-blue">
            <ul>                                        

                <li class='<%if menuName="home" then Response.Write("current-first") else Response.Write("first")%>'><a class='<%if menuName="home" then Response.Write("current") else Response.Write("")%>' href='/'>Home</a></li>
                <li class='<%if menuName="conlead" then Response.Write("current") else Response.Write("")%>'><a class='<%if menuName="conlead" then Response.Write("current") else Response.Write("")%>' href='/asi/connective_leadership.asp'>Connective Leadership</a></li>
                <li class='<%if menuName="asi" then Response.Write("current") else Response.Write("")%>'><a class='<%if menuName="asi" then Response.Write("current") else Response.Write("")%>' href='/asi/achieving_styles.asp'>Achieving Styles</a></li>
                <li class='<%if menuName="inv" then Response.Write("current") else Response.Write("")%>'><a class='<%if menuName="inv" then Response.Write("current") else Response.Write("")%>' href='/asi/inventories/instrument_overview.asp'>Assessments</a></li>
                <li class='<%if menuName="appusage" then Response.Write("current") else Response.Write("")%>'><a class='<%if menuName="appusage" then Response.Write("current") else Response.Write("")%>' href='/asi/instrument-applications.asp'>Application and Usage</a></li>
                <li class='<%if menuName="seminars" then Response.Write("current") else Response.Write("")%>'><a class='<%if menuName="seminars" then Response.Write("current") else Response.Write("")%>' href='/asi/cli_seminars.asp'>Seminars</a></li>
                <li class='<%if menuName="about" then Response.Write("current") else Response.Write("last")%>'><a class='<%if menuName="about" then Response.Write("current") else Response.Write("")%>' href='/asi/cli_info.asp'>About Us</a></li>
            </ul>
      </div>