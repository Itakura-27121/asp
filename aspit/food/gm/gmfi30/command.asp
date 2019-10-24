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
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド部を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function imgKensaku1(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function imgKensaku2(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi.gif";}
}
function imgKoushin1(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin_on.gif";}
}
function imgKoushin2(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin.gif";}
}
function imgSentaku1(){
	if (imgSentaku.disabled==false){
		document.imgSentaku.src="images/sentakunomihyoji_on.gif";}
}
function imgSentaku2(){
	if (imgSentaku.disabled==false){
		document.imgSentaku.src="images/sentakunomihyoji.gif";}
}
function imgMisentaku1(){
	if (imgMisentaku.disabled==false){
		document.imgMisentaku.src="images/misettei_on.gif";}
}
function imgMisentaku2(){
	if (imgMisentaku.disabled==false){
		document.imgMisentaku.src="images/misettei.gif";}
}
function imgMenu1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2()
{
document.imgMenu.src="../images/menu.gif";
}
function imgTop1()
{
document.imgTop.src="../images/top_on.gif";
}
function imgTop2()
{
document.imgTop.src="../images/top.gif";
}
function imgFukusya1(){
	if (imgFukusya.disabled==false){
		document.imgFukusya.src="../images/fukusya_on.gif";}
}
function imgFukusya2(){
	if (imgFukusya.disabled==false){
		document.imgFukusya.src="../images/fukusya.gif";}
}
function afAskEnd()
{

	//プログラム終了確認
	<% csAskEnd "取扱商品グループ設定マスタ" %>
	return true;
}


function afFrmInfo(xFlg)
{

	parent.fraKensaku.ajChkSQL();
	//選択日付の妥当性チェック  
	if(parent.fraKensaku.afTaisyobiChk()){}else{return false;}
	
	parent.fraKensaku.document.frmKensaku.hidBtnAllFlg.value=0;
	
	if (xFlg==1){
		parent.fraKensaku.document.frmKensaku.hidBtnMode.value = "未選択分";
	
	}else{
		parent.fraKensaku.document.frmKensaku.hidBtnMode.value = "選択分";
		if (xFlg==0) {
			parent.fraKensaku.document.frmKensaku.hidBtnAllFlg.value=1;
		}
	}
	

	if (parent.fraKensaku.document.frmKensaku.hidUpFlg.value==1) {
		<% if Not(Request("selCenterList") = "0" and Session("wk_BrcCd") <> "0") then %>
			if (confirm("更新後検索実行しますが、よろしいですか？")==true) {
				
				parent.fraKensaku.afSetDefaultKensu();
				parent.fraKensaku.document.frmKensaku.hidUpFlg.value = 0;
				parent.fraKensaku.document.frmKensaku.hidPhase.value = xFlg;

				parent.fraMeisai.document.frmMeisai.hidUpFlg.value=3;
				parent.fraKensaku.document.frmKensaku.action = "meisai.asp";
				parent.fraKensaku.document.frmKensaku.target = "fraMeisai";
				
				document.imgKensaku.disabled=true;
				document.imgKensaku.src="../images/kensakukaishi_disable.gif";
				document.imgKoushin.disabled=true;
				document.imgKoushin.src="../images/Koushin_disable.gif";
				document.imgSentaku.disabled=true;
				document.imgSentaku.src="images/sentakunomihyoji_disable.gif";
				document.imgMisentaku.disabled=true;
				document.imgMisentaku.src="images/misettei_disable.gif";
	
				parent.fraMeisai.document.frmMeisai.submit();
				return true;
			}
		<%end if	%>
		
	}
	
	document.imgKensaku.disabled=true;
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgKoushin.disabled=true;
	document.imgKoushin.src="../images/Koushin_disable.gif";
	document.imgSentaku.disabled=true;
	document.imgSentaku.src="images/sentakunomihyoji_disable.gif";
	document.imgMisentaku.disabled=true;
	document.imgMisentaku.src="images/misettei_disable.gif";
	
	parent.fraKensaku.afSetDefaultKensu();
	parent.fraKensaku.document.frmKensaku.hidUpFlg.value = 0;
	parent.fraKensaku.document.frmKensaku.hidPhase.value = xFlg;
	parent.fraKensaku.document.frmKensaku.action = "meisai.asp";
	parent.fraKensaku.document.frmKensaku.target = "fraMeisai";
	parent.fraKensaku.document.frmKensaku.submit();

}

-->
</script>
</head>
<%
Dim agintTenpoKbn
Dim agintError
	
	call main()
	
sub main()
'*****************************************************
'ファイル名　: sub main()
'版数　　　　: 001 
'機能概要　　: メイン処理
'備考　　　　: 
'*  更新履歴　　　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'*****************************************************
	'仕入先起動 or 企業起動		
	if  Session("wk_ComType") = 2 then
		agintTenpoKbn = 1
	end if

%>
<body>
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">
<%	'HTML文作成
		%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
		<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="{afFrmInfo(0)}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--選択のみ表示ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgSentaku1()" onMouseOut="imgSentaku2()">
		<img SRC="images/sentakunomihyoji.gif" name="imgSentaku" alt="選択のみ表示" onclick="{afFrmInfo(1);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--未設定食材検索ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgMisentaku1()" onMouseOut="imgMisentaku2()">
		<img SRC="images/misettei.gif" name="imgMisentaku" alt="どの取扱商品ｸﾞﾙｰﾌﾟにも設定されていない食材のみ表示" onclick="{afFrmInfo(4);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>

<%
		select case Request("hidCommandPhase")
		Case "1"
		'検索結果表示後	
%>
		<% if Request("selCenterList") = "0" and Session("wk_BrcCd") <> "0" then %>
		<!--更新ボタン(使用不可)-->
		<tr><td align="center" NOWRAP>
		<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt border="0" WIDTH="90" HEIGHT="18"></a>
		</td>
		</tr>		
		<% else %>
		<!--更新ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
		<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="parent.fraMeisai.afUpdateMsg();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<% end if %>
<%
		case else
		'初期表示	
%>
		<!--更新ボタン(使用不可)-->
		<tr><td align="center" NOWRAP>
		<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
<%
		end select
%>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
		<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
		<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	</table>
	</td>
	</tr>
	

	</table>	
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>

</body>
</html>
<%
end sub


Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/11 Ver 001 版数を001とする  by みやぎ
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>