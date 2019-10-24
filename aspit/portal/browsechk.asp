<%
    option explicit
    Response.Buffer = True

    Dim objBrowserCheck
    Dim strBrowserName
    Dim strBrowserVersion

    ' ブラウザ確認
    Set objBrowserCheck = Server.CreateObject("MSWC.BrowserType")
    strBrowserName = objBrowserCheck.Browser
    strBrowserVersion = objBrowserCheck.Version
    Set objBrowserCheck = Nothing

'    If strBrowserName = "IE" Then
'        If strBrowserVersion < "5.0" Then
'            Response.Write "<html><head><title>ブラウザチェックエラー</title></head>" & vbCrLf
'            Response.Write "<body>" & vbCrLf
'            Response.Write "<br><br><br><br>" & vbCrLf
'            Response.Write "<center>" & vbCrLf
'            Response.Write "<h3>当ページは、5.0以前のMicrosoft Internet Explorerには対応していません。<br><br>Microsoft Internet Explorer5.0以上でご覧下さい。</h3>" & vbCrLf
'            Response.Write "<br><br>" & vbCrLf
'            Response.Write "<a href=""" & Application("TopPage") & """>Aspitホームへ移動する</a>" & vbCrLf
'            Response.Write "</center>" & vbCrLf
'            Response.Write "</body>" & vbCrlf
'            Response.Write "</html>" & vbCrLf
'            Response.End
'        End If
'    Else
'        Response.Write "<html><head><title>ブラウザチェックエラー</title></head>" & vbCrLf
'        Response.Write "<body>" & vbCrLf
'        Response.Write "<br><br><br><br>" & vbCrLf
'        Response.Write "<center>" & vbCrLf
'        Response.Write "<h3>当ページは、NetScapeには対応していません。<br><br>Microsoft Internet Explorer5.0以上でご覧下さい。</h3>" & vbCrLf
'        Response.Write "<br><br>" & vbCrLf
'        Response.Write "<a href=""" & Application("TopPage") & """>Aspitホームへ移動する</a>" & vbCrLf
'        Response.Write "</center>" & vbCrLf
'        Response.Write "</body>" & vbCrlf
'        Response.Write "</html>" & vbCrLf
'        Response.End
'    End If

%>
<script language="JavaScript">
<!--
    if(navigator.cookieEnabled == false)
    {
        location.replace ('login.asp?chk=err') ;
    }else{
        location.replace ('login.asp') ;
    }
-->
</script>
