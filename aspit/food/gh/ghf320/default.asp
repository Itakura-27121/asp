<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2010/10/05 Ver 10.10.5 新規作成  by 土井
'*  更新履歴      : 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'*	更新履歴	　: 2012/04/16 Rev 12.4.16 食材コードの大小チェックバグ修正 by 山村
'*	更新履歴	　: 2012/04/16 Rev 12.4.16 食材コードの大小チェックバグ修正 by 山村
'*          　　　: Rev 14.10.30  食材単位管理の場合に管理対象外企業のデータも加味されていたバグ対応  by 土井
'*                : Rev 15.3.16  明細単位・賞味期限単位の理論在庫数が不正になる不具合を修正 by 田坂
'*                : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>

<!-- Revision 22.5.11 -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<title>在庫照会</title>
</head>
<%
'縦幅の設定
If Cstr(SESSION("wk_ComType")) <> CON_SIIRE Then
	'本部・店舗ﾛｸﾞｲﾝ
	xRow = "265px"
Else
	'仕入先ﾛｸﾞｲﾝ
	xRow = "235px"
End If
%>
<style>
#containerTitle {
	position: absolute;
	top: 0;
	left: 0;
	width: calc(100% - 755px);
	height: <%= xRow %>;
    overflow: hidden;
}
#containerKensaku {
	position: absolute;
	top: 0;
	right: 120px;
	width: 635px;
	height: <%= xRow %>;
    overflow: hidden;
}
#containerCommand {
	position: absolute;
	top: 0;
	right: 0;
	width: 120px;
	height: <%= xRow %>;
    overflow: hidden;
}
#containerMeisai {
	position: absolute;
	bottom: 0;
    left: 0;
    width: 100%;
	height: calc(100% - <%= xRow %>);
    overflow: auto;
}
#containerNyushukkoTitle {
	position: absolute;
	top: 0;
	left: 0;
	width: calc(100% - 715px);
	height: 155px;
    overflow: hidden;
}
#containerNyushukkoKensaku {
	position: absolute;
	top: 0;
	right: 120px;
	width: 595px;
	height: 155px;
    overflow: hidden;
}
#containerNyushukkoCommand {
	position: absolute;
	top: 0;
	right: 0;
	width: 120px;
	height: 155px;
    overflow: hidden;
}
#containerNyushukkoMeisai {
	position: absolute;
	bottom: 0;
    left: 0;
	width: 100%;
	height: calc(100% - 155px);
    overflow: auto;
}
#containerSyukkaTitle {
	position: absolute;
	top: 0;
	left: 0;
	width: calc(100% - 660px);
	height: 130px;
    overflow: hidden;
}
#containerSyukkaKensaku {
	position: absolute;
	top: 0;
	right: 120px;
	width: 540px;
	height: 130px;
    overflow: hidden;
}
#containerSyukkaCommand {
	position: absolute;
	top: 0;
	right: 0;
	width: 120px;
	height: 130px;
    overflow: hidden;
}
#containerSyukkaMeisai {
	position: absolute;
	bottom: 0;
    left: 0;
	width: calc(100% - 2px);
	height: calc(100% - 130px);
    overflow: auto;
}
iframe {
	border: 1px solid gray;
	height: 100%;
	width: 100%;
    box-sizing : border-box;
    overflow: hidden;
}
</style>

<%
	Dim xPrm	'引継ぎﾊﾟﾗﾒｰﾀｰ
	Dim xRow	'縦幅の設定
	
	SESSION("PROCID") = "GHF320"	
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet

	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>

<%
'在庫照会画面初期表示時
if Request("hidDefaultHyojiFlg") = "" then
	%>
<!--元々の	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="<%= xRow %>,*">
<!--      		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,635px,120px">
<!--      			<!--タイトル部分のファイル指定(上右)-->
<!--    			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
<!--      			<!--検索部分のファイル指定(上中)-->
<!--	    		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight=5px marginwidth=5px>
<!--	    		<!--コマンドボタン部分のファイル指定(上左)-->
<!--	       		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
<!--	    	</frameset>
<!--	    	<!--入力部分のファイル指定(下)-->
<!--	    	<frame name="fraMeisai" scrolling="auto" src="../null_zaiko.asp" marginheight=15px marginwidth=5px>
<!--	    </frameset>-->
    <div>
        <div>
            <div id="containerTitle">
                <!--タイトル部分のファイル指定(上右)-->
                <iframe name="fraTitle" src="title.asp"></iframe>
            </div>
            <div id="containerKensaku">
                <!--検索部分のファイル指定(上中)-->
                <iframe name="fraKensaku" src="kensaku.asp"></iframe>
            </div>
            <div id="containerCommand">
                <!--コマンドボタン部分のファイル指定(上左)-->
                <iframe name="fraCommand" src="command.asp"></iframe>
            </div>
        </div>
        <div id="containerMeisai">
            <!--入力部分のファイル指定(下)-->
            <iframe name="fraMeisai" src="../null_zaiko.asp"></iframe>
        </div>
    </div>

<%
'在庫照会入出庫明細画面初期表示時（在庫照会画面からの遷移）
elseif Request("hidDefaultHyojiFlg") = "0" then		
	%>
	<!--※URLに引数だと、項目に"&"が入っている場合があるため、hidden項目に変更※ Rev 11.6.15 -->
	<form name="frmDefault" action="kensaku_nyusyukko.asp" target="fraKensaku" method="post" onsubmit="return false">
		<input type="hidden" name="hidSessionID"       value="<%=Request("hidSessionID")%>">
		<input type="hidden" name="hidSessionDateTime" value="<%=Request("hidSessionDateTime")%>">
		<input type="hidden" name="hidYear_From"       value="<%=Request("hidYear_From")%>">
		<input type="hidden" name="hidMonth_From"      value="<%=Request("hidMonth_From")%>">
		<input type="hidden" name="hidDay_From"        value="<%=Request("hidDay_From")%>">
		<input type="hidden" name="hidSiiresakiCd"     value="<%=Request("hidSiiresakiCd")%>">
		<input type="hidden" name="hidEigyosyoCd"      value="<%=Request("hidEigyosyoCd")%>">
		<input type="hidden" name="hidEigyosyoNm"      value="<%=Request("hidEigyosyoNm")%>">
		<input type="hidden" name="hidKigyoCd"         value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="hidKigyoNm"         value="<%=Request("hidKigyoNm")%>">
		<input type="hidden" name="hidSyokuzaiCd"      value="<%=Request("hidSyokuzaiCd")%>">
		<input type="hidden" name="hidSyokuzaiNm"      value="<%=Request("hidSyokuzaiNm")%>">
		<input type="hidden" name="hidKikaku"          value="<%=Request("hidKikaku")%>">
		<input type="hidden" name="hidTani"            value="<%=Request("hidTani")%>">
		<input type="hidden" name="hidIrisu"           value="<%=Request("hidIrisu")%>">
		<input type="hidden" name="hidZaikoTani"       value="<%=Request("hidZaikoTani")%>">
		<input type="hidden" name="rdoHyojiZaiko"      value="<%=Request("rdoHyojiZaiko")%>">
		<input type="hidden" name="selKensu"           value="<%=Request("selKensu")%>">
		<input type="hidden" name="hidKigyoSyokuzaiCd" value="<%=Request("hidKigyoSyokuzaiCd")%>">
		<input type="hidden" name="hidKigyoSyokuzaiNm" value="<%=Request("hidKigyoSyokuzaiNm")%>">
		<input type="hidden" name="hidCommandHyojiFlg" value="0">
		<input type="hidden" name="hidKensakuFlg"      value="1">
		<input type="hidden" name="hidSelKikanTo"      value="<%=Request("hidSelKikanTo")%>">
		<input type="hidden" name="hidKensakuHoukou"   value="<%=Request("hidKensakuHoukou")%>">
		<input type="hidden" name="hidRcdNumber"       value="<%=Request("hidRcdNumber")%>">
	</form>

<!--	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="155px,*" id="fraNyushukkoParent"
<!--	 onload="frmDefault.submit();">
<!--		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,595px,120px">
<!--			<!--タイトル部分のファイル指定(上右)-->
<!--			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
<!--			<!--検索部分のファイル指定(上中)-->
<!--			<frame name="fraKensaku" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
<!--			<!--コマンドボタン部分のファイル指定(上左)-->
<!--			<!--<frame name="fraCommand" scrolling="no" src="command.asp?<%=xPrm%>&hidCommandHyojiFlg=0&hidKensakuFlg=1" marginheight=5px marginwidth=5px>-->
<!--			<frame name="fraCommand" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
<!--		</frameset>
<!--		<!--入力部分のファイル指定(下)-->
<!--		<!--<frame name="fraMeisai" scrolling="aute" src="meisai_nyusyukko.asp?<%=xPrm%>" marginheight=15px marginwidth=5px>-->
<!--		<frame name="fraMeisai" scrolling="aute" src="../null_zaiko.asp" marginheight=15px marginwidth=5px>
<!--	</frameset>
-->
    <div id="fraNyushukkoParent">
        <div>
            <div id="containerNyushukkoTitle">
                <!--タイトル部分のファイル指定(上右)-->
                <iframe name="fraTitle" src="title.asp"></iframe>
            </div>
            <div id="containerNyushukkoKensaku">
                <!--検索部分のファイル指定(上中)-->
                <iframe name="fraKensaku" src="../null_zaiko.asp"></iframe>
            </div>
            <div id="containerNyushukkoCommand">
                <!--コマンドボタン部分のファイル指定(上左)-->
                <iframe name="fraCommand" src="../null_zaiko.asp"></iframe>
            </div>
        </div>
        <div id="containerNyushukkoMeisai">
            <!--入力部分のファイル指定(下)-->
            <iframe name="fraMeisai" src="../null_zaiko.asp"></iframe>
        </div>
        <script>
            window.onload = frmDefault.submit();
        </script>
    </div>
	
<%
'在庫照会出荷情報明細画面初期表示時（在庫照会入出庫明細画面からの遷移）
elseif Request("hidDefaultHyojiFlg") = "1" then
	%>
	<!--※URLに引数だと、項目に"&"が入っている場合があるため、hidden項目に変更※ Rev 11.6.15 -->
	<form name="frmDefault" action="kensaku_syukka.asp??hidCookieFlg=1" target="fraKensaku" method="post" onsubmit="return false">
		<input type="hidden" name="hidSessionID"        value="<%=Request("hidSessionID")%>">
		<input type="hidden" name="hidSessionDateTime"  value="<%=Request("hidSessionDateTime")%>">
		<input type="hidden" name="selKensu"            value="<%=Request("selKensu")%>">
		<input type="hidden" name="hidYear_From"        value="<%=Request("hidYear_From")%>">
		<input type="hidden" name="hidMonth_From"       value="<%=Request("hidMonth_From")%>">
		<input type="hidden" name="hidDay_From"         value="<%=Request("hidDay_From")%>">
		<input type="hidden" name="hidSiiresakiCd"      value="<%=Request("hidSiiresakiCd")%>">
		<input type="hidden" name="hidEigyosyoCd"       value="<%=Request("hidEigyosyoCd")%>">
		<input type="hidden" name="hidEigyosyoNm"       value="<%=Request("hidEigyosyoNm")%>">
		<input type="hidden" name="hidKigyoCd"          value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="hidKigyoNm"          value="<%=Request("hidKigyoNm")%>">
		<input type="hidden" name="hidSyokuzaiCd"       value="<%=Request("hidSyokuzaiCd")%>">
		<input type="hidden" name="hidSyokuzaiNm"       value="<%=Request("hidSyokuzaiNm")%>">
		<input type="hidden" name="hidKikaku"           value="<%=Request("hidKikaku")%>">
		<input type="hidden" name="hidTani"             value="<%=Request("hidTani")%>">
		<input type="hidden" name="hidIrisu"            value="<%=Request("hidIrisu")%>">
		<input type="hidden" name="hidZaikoTani"        value="<%=Request("hidZaikoTani")%>">
		<input type="hidden" name="hidRironZaikoSu"     value="<%=Request("hidRironZaikoSu")%>">
		<input type="hidden" name="hidLotNo"            value="<%=Request("hidLotNo")%>">
		<input type="hidden" name="hidNyusyukkobi"      value="<%=Request("hidNyusyukkobi")%>">
		<input type="hidden" name="hidSyomikigen"       value="<%=Request("hidSyomikigen")%>">
		<input type="hidden" name="hidNyukoSu"          value="<%=Request("hidNyukoSu")%>">
		<input type="hidden" name="hidNyukoYoteiSu"     value="<%=Request("hidNyukoYoteiSu")%>">
		<input type="hidden" name="hidSyukkoSu"         value="<%=Request("hidSyukkoSu")%>">
		<input type="hidden" name="hidSyukkoYoteiSu"    value="<%=Request("hidSyukkoYoteiSu")%>">
		<input type="hidden" name="hidMikakuteiSu"      value="<%=Request("hidMikakuteiSu")%>">
		<input type="hidden" name="hidNSKubun"          value="<%=Request("hidNSKubun")%>">
		<input type="hidden" name="hidKeiFlg"           value="<%=Request("hidKeiFlg")%>">
		<input type="hidden" name="rdoHyojiZaiko"       value="<%=Request("rdoHyojiZaiko")%>">
		<input type="hidden" name="hidKigyoSyokuzaiCd"  value="<%=Request("hidKigyoSyokuzaiCd")%>">
		<input type="hidden" name="hidKigyoSyokuzaiNm"  value="<%=Request("hidKigyoSyokuzaiNm")%>">
		<input type="hidden" name="hidCommandHyojiFlg"  value="1">
		<input type="hidden" name="hidKensakuFlg"       value="1">
		<input type="hidden" name="hidSelNyushukkoFrom" value="<%=Request("hidSelNyushukkoFrom")%>">
		<input type="hidden" name="hidSelNyushukkoTo"   value="<%=Request("hidSelNyushukkoTo")%>">
		<input type="hidden" name="hidKensakuHoukou"    value="<%=Request("hidKensakuHoukou")%>">
		<input type="hidden" name="hidRcdNumber"        value="<%=Request("hidRcdNumber")%>">
	</form>

<!--	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="130px,*" id="fraSyukkaParent"
<!--	 onload="frmDefault.submit();">
<!--		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,540px,120px">
<!--			<!--タイトル部分のファイル指定(上右)-->
<!--			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
<!--			<!--検索部分のファイル指定(上中)-->
<!--			<frame name="fraKensaku" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
<!--			<!--コマンドボタン部分のファイル指定(上左)-->
<!--			<!--<frame name="fraCommand" scrolling="no" src="command.asp?<%=xPrm%>&hidCommandHyojiFlg=1&hidKensakuFlg=1" marginheight=5px marginwidth=5px>-->
<!--			<frame name="fraCommand" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
<!--		</frameset>
<!--		<!--入力部分のファイル指定(下)-->
<!--		<!--<frame name="fraMeisai" scrolling="aute" src="meisai_syukka.asp?hidUpFlg=0&<%=xPrm%>" marginheight=15px marginwidth=5px>-->
<!--		<frame name="fraMeisai" scrolling="aute" src="../null_zaiko.asp" marginheight=15px marginwidth=5px>
<!--	</frameset>-->
    <div id="fraSyukkaParent">
        <div>
            <div id="containerSyukkaTitle">
                <!--タイトル部分のファイル指定(上右)-->
                <iframe name="fraTitle" src="title.asp"></iframe>
            </div>
            <div id="containerSyukkaKensaku">
                <!--検索部分のファイル指定(上中)-->
                <iframe name="fraKensaku" src="../null_zaiko.asp"></iframe>
            </div>
            <div id="containerSyukkaCommand">
                <!--コマンドボタン部分のファイル指定(上左)-->
                <iframe name="fraCommand" src="../null_zaiko.asp"></iframe>
            </div>
        </div>
        <div id="containerSyukkaMeisai">
            <!--入力部分のファイル指定(下)-->
            <iframe name="fraMeisai" src="../null_zaiko.asp"></iframe>
        </div>
        <script>
            window.onload = frmDefault.submit();
        </script>
    </div>
	

<%
'在庫照会画面表示時（在庫照会入出庫明細画面からの戻り）
elseif Request("hidDefaultHyojiFlg") = "10" then
	%>
	<!--※URLに引数だと、項目に"&"が入っている場合があるため、hidden項目に変更※ Rev 11.6.15 -->
	<form name="frmDefault" action="kensaku.asp?hidCookieFlg=1" target="fraKensaku" method="post" onsubmit="return false">
		<input type="hidden" name="hidSessionID"       value="<%=Request("hidSessionID")%>">
		<input type="hidden" name="hidSessionDateTime" value="<%=Request("hidSessionDateTime")%>">
		<input type="hidden" name="selKensu"           value="<%=Request("selKensu")%>">
		<input type="hidden" name="selYear_From"       value="<%=Request("hidYear_From")%>">
		<input type="hidden" name="selMonth_From"      value="<%=Request("hidMonth_From")%>">
		<input type="hidden" name="selDay_From"        value="<%=Request("hidDay_From")%>">
		<input type="hidden" name="rdoHyojiZaiko"      value="<%=Request("rdoHyojiZaiko")%>">
		<input type="hidden" name="hidUpFlg"           value="0">
		<input type="hidden" name="hidKensakuFlg"      value="1">
		<input type="hidden" name="hidKensakuHoukou"   value="<%=Request("hidKensakuHoukou")%>">
		<input type="hidden" name="hidRcdNumber"       value="<%=Request("hidRcdNumber")%>">
	</form>

<!--	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="<%= xRow %>,*"
<!--	 onload="frmDefault.submit();">
<!--		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,635px,120px">
<!--			<!--タイトル部分のファイル指定(上右)-->
<!--			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
<!--			<!--検索部分のファイル指定(上中)-->
<!--			<frame name="fraKensaku" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
<!--			<!--コマンドボタン部分のファイル指定(上左)-->
<!--			<!--<frame name="fraCommand" scrolling="no" src="command.asp?<%=xPrm%>&hidKensakuFlg=1" marginheight=5px marginwidth=5px>-->
<!--			<frame name="fraCommand" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
<!--		</frameset>
<!--		<!--入力部分のファイル指定(下)-->
<!--		<!--<frame name="fraMeisai" scrolling="aute" src="meisai.asp?hidUpFlg=0&<%=xPrm%>" marginheight=15px marginwidth=5px>-->
<!--		<frame name="fraMeisai" scrolling="aute" src="../null_zaiko.asp" marginheight=15px marginwidth=5px>
<!--	</frameset>-->
    <div>
        <div>
            <div id="containerTitle">
                <!--タイトル部分のファイル指定(上右)-->
                <iframe name="fraTitle" src="title.asp"></iframe>
            </div>
            <div id="containerKensaku">
                <!--検索部分のファイル指定(上中)-->
                <iframe name="fraKensaku" src="../null_zaiko.asp"></iframe>
            </div>
            <div id="containerCommand">
                <!--コマンドボタン部分のファイル指定(上左)-->
                <iframe name="fraCommand" src="../null_zaiko.asp"></iframe>
            </div>
        </div>
        <div id="containerMeisai">
            <!--入力部分のファイル指定(下)-->
            <iframe name="fraMeisai" src="../null_zaiko.asp"></iframe>
        </div>
    </div>
	<script>
        window.onload = frmDefault.submit();
    </script>

<%
'在庫照会入出庫明細画面表示時（在庫照会出荷引当明細画面からの戻り）
elseif Request("hidDefaultHyojiFlg") = "11" then
	%>
	<!--※URLに引数だと、項目に"&"が入っている場合があるため、hidden項目に変更※ Rev 11.6.15 -->
	<form name="frmDefault" action="kensaku_nyusyukko.asp?hidCookieFlg=1" target="fraKensaku" method="post" onsubmit="return false">
		<input type="hidden" name="hidSessionID"       value="<%=Request("hidSessionID")%>">
		<input type="hidden" name="hidSessionDateTime" value="<%=Request("hidSessionDateTime")%>">
		<input type="hidden" name="selKensu"           value="<%=Request("selKensu")%>">
		<input type="hidden" name="hidYear_From"       value="<%=Request("hidYear_From")%>">
		<input type="hidden" name="hidMonth_From"      value="<%=Request("hidMonth_From")%>">
		<input type="hidden" name="hidDay_From"        value="<%=Request("hidDay_From")%>">
		<input type="hidden" name="hidSiiresakiCd"     value="<%=Request("hidSiiresakiCd")%>">
		<input type="hidden" name="hidEigyosyoCd"      value="<%=Request("hidEigyosyoCd")%>">
		<input type="hidden" name="hidEigyosyoNm"      value="<%=Request("hidEigyosyoNm")%>">
		<input type="hidden" name="hidKigyoCd"         value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="hidKigyoNm"         value="<%=Request("hidKigyoNm")%>">
		<input type="hidden" name="hidSyokuzaiCd"      value="<%=Request("hidSyokuzaiCd")%>">
		<input type="hidden" name="hidSyokuzaiNm"      value="<%=Request("hidSyokuzaiNm")%>">
		<input type="hidden" name="hidKikaku"          value="<%=Request("hidKikaku")%>">
		<input type="hidden" name="hidTani"            value="<%=Request("hidTani")%>">
		<input type="hidden" name="hidIrisu"           value="<%=Request("hidIrisu")%>">
		<input type="hidden" name="hidZaikoTani"       value="<%=Request("hidZaikoTani")%>">
		<input type="hidden" name="rdoHyojiZaiko"      value="<%=Request("rdoHyojiZaiko")%>">
		<input type="hidden" name="hidKigyoSyokuzaiCd" value="<%=Request("hidKigyoSyokuzaiCd")%>">
		<input type="hidden" name="hidKigyoSyokuzaiNm" value="<%=Request("hidKigyoSyokuzaiNm")%>">
		<input type="hidden" name="hidUpFlg"           value="0">
		<input type="hidden" name="hidCommandHyojiFlg" value="0">
		<input type="hidden" name="hidKensakuFlg"      value="1">
		<input type="hidden" name="hidKensakuHoukou"   value="<%=Request("hidKensakuHoukou")%>">
		<input type="hidden" name="hidRcdNumber"       value="<%=Request("hidRcdNumber")%>">
	</form>

<!--	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="155px,*" id="fraNyushukkoParent"
<!--	 onload="frmDefault.submit();">
<!--		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,595px,120px">
<!--			<!--タイトル部分のファイル指定(上右)-->
<!--			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
<!--			<!--検索部分のファイル指定(上中)-->
<!--			<frame name="fraKensaku" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
<!--			<!--コマンドボタン部分のファイル指定(上左)-->
<!--			<!--<frame name="fraCommand" scrolling="no" src="command.asp?<%=xPrm%>&hidCommandHyojiFlg=0&hidKensakuFlg=1" marginheight=5px marginwidth=5px>-->
<!--			<frame name="fraCommand" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
<!--		</frameset>
<!--		<!--入力部分のファイル指定(下)-->
<!--		<!--<frame name="fraMeisai" scrolling="aute" src="meisai_nyusyukko.asp?hidUpFlg=0&<%=xPrm%>" marginheight=15px marginwidth=5px>-->
<!--		<frame name="fraMeisai" scrolling="aute" src="../null_zaiko.asp" marginheight=15px marginwidth=5px>
<!--	</frameset>-->
    <div id="fraNyushukkoParent">
        <div>
            <div id="containerNyushukkoTitle">
                <!--タイトル部分のファイル指定(上右)-->
                <iframe name="fraTitle" src="title.asp"></iframe>
            </div>
            <div id="containerNyushukkoKensaku">
                <!--検索部分のファイル指定(上中)-->
                <iframe name="fraKensaku" src="../null_zaiko.asp"></iframe>
            </div>
            <div id="containerNyushukkoCommand">
                <!--コマンドボタン部分のファイル指定(上左)-->
                <iframe name="fraCommand" src="../null_zaiko.asp"></iframe>
            </div>
        </div>
        <div id="containerNyushukkoMeisai">
            <!--入力部分のファイル指定(下)-->
            <iframe name="fraMeisai" src="../null_zaiko.asp"></iframe>
        </div>
    </div>
	<script>
        window.onload = frmDefault.submit();
    </script>
<%
end if
%>

	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	</html>
	<%
end sub
%>
