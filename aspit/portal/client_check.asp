<%Option Explicit%>
<%Response.Buffer = True%>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE virtual="/urlcheck/urlcheck.asp"-->                <% 'ログインユーザチェック用(IISサイトごとに設定が必要) %>
<!--#INCLUDE FILE="../food/common_t/include_core.asp"-->        <% '共通的な一括INCLUDE %>
<!--#INCLUDE FILE="../food/common/putlog.asp"-->                <% 'ログ出力ファイル %>
<%
'************************************************************************
'*  ファイル名  : client_check.asp
'*  機能概要    : 証明書チェックＵＲＬのasp
'*  備考        : 通常 → ログオン画面（ＰＨＰ版）にリダイレクト
'*              : 三菱（証明書が妥当） → パラメータを付与してログオン画面（ＰＨＰ版）にリダイレクト
'*              : 三菱（証明書がＮＧ） → 証明書エラー画面を表示
'*  更新履歴    : Rev 17.11.27 No.17_034 PHPログオン対応 新規作成 by 吉村
'************************************************************************
    
    '主処理
    Call asMain()

'************************************************************************
'*  関数名      : asMain
'*  機能概要    : 主処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.11.27 No.17_034 PHPログオン対応 新規作成 by 吉村
'************************************************************************
Sub asMain()
    
    If CHK_URL = "" Then
        '通常 → ログオン画面（ＰＨＰ版）にリダイレクト
        Call asCreateHtml_RedirectLogon(False)
    Else
        '証明書チェックを実施
        If InStr(Request.ClientCertificate("SUBJECTCN"), "ASPIT") = 0 Then
            Call csOutputLogTxt(0, "SUBJECTCN：" & Request.ClientCertificate("SUBJECTCN"), "Error","SUBJECTCN_ERR")
            '証明証ＮＧ
            Call asCreateHtml_CommonNameError()
        Else
            '証明証ＯＫ
            Call asCreateHtml_RedirectLogon(True)
        End If
    End If
    
End Sub

'************************************************************************
'*  関数名      : Sub asCreateHtml_CommonNameError()
'*  機能概要    : 証明書エラー画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.11.27 No.17_034 PHPログオン対応 新規作成 by 吉村
'************************************************************************
Sub asCreateHtml_CommonNameError()
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Strict//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-strict.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=shift_jis"/>
<title>403 - 許可されていません: アクセスが拒否されました。</title>
<style type="text/css">
<!--
body{margin:0;font-size:.7em;font-family:Verdana, Arial, Helvetica, sans-serif;background:#EEEEEE;}
fieldset{padding:0 15px 10px 15px;} 
h1{font-size:2.4em;margin:0;color:#FFF;}
h2{font-size:1.7em;margin:0;color:#CC0000;} 
h3{font-size:1.2em;margin:10px 0 0 0;color:#000000;} 
#header{width:96%;margin:0 0 0 0;padding:6px 2% 6px 2%;font-family:"trebuchet MS", Verdana, sans-serif;color:#FFF;
background-color:#555555;}
#content{margin:0 0 0 2%;position:relative;}
.content-container{background:#FFF;width:96%;margin-top:8px;padding:10px;position:relative;}
-->
</style>
</head>
<body>
<div id="header"><h1>サーバー エラー</h1></div>
<div id="content">
 <div class="content-container"><fieldset>
  <h2>403 - 許可されていません: アクセスが拒否されました。</h2>
  <h3>指定した資格情報を使用して、このディレクトリまたはページを表示するアクセス許可がありません。</h3>
 </fieldset></div>
</div>
</body>
</html>
<%
End Sub

'************************************************************************
'*  関数名      : Sub asCreateHtml_RedirectLogon()
'*  機能概要    : ログオン画面（ＰＨＰ版）にリダイレクト
'*  引数        : ByVal vblnAppendParameter : 証明書チェックＯＫのパラメータを渡す場合True
'*  備考        : 
'*  更新履歴    : Rev 17.11.27 No.17_034 PHPログオン対応 新規作成 by 吉村
'************************************************************************
Sub asCreateHtml_RedirectLogon(ByVal vblnAppendParameter)
    Dim xstrPath
    Dim xParameters
    xParameters = ""
    If vblnAppendParameter Then
        xParameters = "<input type=""hidden"" name=""client_check"" value=""1"">"
    End If
    If Trim(CStr(Request("kuValue"))) <> "" Then
        xParameters = xParameters & "<input type=""hidden"" name=""kuValue"" value=""" & Trim(CStr(Request("kuValue"))) & """>"
        xParameters = xParameters & "<input type=""hidden"" name=""strPath"" value=""" & Trim(CStr(Request("strPath"))) & """>"
    End If
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<html>
<head>
    <meta charset="Shift_JIS"/>
    <META Http-equiv="Content-Type" Content="text/html;charset=Shift_JIS">
    <meta http-equiv="Pragma" content="no-cache"/>
    <meta http-equiv="Cache-Control" content="no-cache"/>
    <meta http-equiv="Expires" content="0"/>
    <title>転送します</title>
</head>
<body>
    <form action="<%= LOAD_MAPPATH_2 %>/logon/index" method="post" name="frmLogon" target="_self"><% Response.Write xParameters %></form>
    <script Language="JavaScript">
        frmLogon.submit();
    </script>
</body>
</html>
<%
End Sub
%>
