<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 13.3.26 -->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  機能概要	: ASPITご利用ガイド
'*  備考		: 
'*  更新履歴	: Rev 13.3.26  新規作成 by 田坂
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ASPITご利用ガイド</title>
</head>
<script type="text/javascript">
<!--
    // ブラウザの戻るボタンを無効化
    history.forward();
-->
</script>
<body>
    <table>
        <tr>
            <td colspan="2">
                <img src="images/title_ASPITGoriyouGuide.jpg" alt="ASPITご利用ガイド" / WIDTH="682" HEIGHT="82">
            </td>
        </tr>
        <tr>
            <td align="center">
	            <form action="pdf/仕入先業者様業務の流れ.pdf" target="return false;">
                    <input type="image" onclick="open3(this.form)" src="images/btnGyoumunagare_off.jpg" alt="仕入先業者様業務の流れ" onMouseOver="this.src='images/btnGyoumunagare_on.jpg';window.status='仕入先業者様業務の流れを表示します'" onMouseOut="this.src='images/btnGyoumunagare_off.jpg';window.status=''" WIDTH="320" HEIGHT="224">
	            </form>
            </td>
            <td align="center">
	            <form action="pdf/よくある質問集.pdf" target="return false;">
                    <input type="image" onclick="open3(this.form)" src="images/btnYokuaru_off.jpg" alt="よくある質問集" onMouseOver="this.src='images/btnYokuaru_on.jpg';window.status='よくある質問集を表示します'" onMouseOut="this.src='images/btnYokuaru_off.jpg';window.status=''" WIDTH="320" HEIGHT="224">
	            </form>
            </td>
        </tr>
        <tr>
            <td colspan="2" align="center">
                <span>※各アイコンをクリック(タップ)すると別画面でPDFファイルとして展開されます。</span>
            </td>
        </tr>
    </table>
    <br />
</body>
</html>
<script type="text/javascript">
    function open3(f) {
        window.name = (new Date()).getTime();
        var date = new Date();
        var time = date.getTime()
        f.target = window.name + time;
        var w = window.open("about:blank", f.target, 'width=800, height=800,resizable=yes');
        w.focus();
        f.submit();
    }
</script>