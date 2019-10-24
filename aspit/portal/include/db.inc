<%


    ' データベース接続用項目設定
  '  Application("SrvPor") = "aspitsv"
    Application("SrvPor") = "aspitdbdev"

    Application("DBPor") = Application("SrvPor") & ".Aspit.dbo."

    Application("ConnectString") = _
            "Provider=SQLOLEDB.1;User ID=sa;password=sa; Persist Security Info=True;" & _
            "Data Source=" & Application("SrvPor") & ";Initial Catalog=Aspit"
    Application("TopPage") = "http://www.aspit.jp/"
''    Application("TopPage") = "http://aspitsv/index2.html"
    'Application("portal") = "../../../aspit/portal/default.asp"
	Application("portal") = "../../../aspit2/portal/top"
%>