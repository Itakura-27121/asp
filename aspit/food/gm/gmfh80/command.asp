<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/15 Ver 001 版数を001とする  by 高木
'*                : Rev 22.1.7 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}
//コマンドボタン動作処理
function imgKensaku1(){
    if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function imgKensaku2(){
    if (afIsEnabled(document.imgKensaku)) {
        document.imgKensaku.src="../images/kensakukaishi.gif";}
}
function imgKoguchiShiiresaki1(){
    if (afIsEnabled(document.imgKoguchiShiiresaki)) {
		document.imgKoguchiShiiresaki.src="images/koguchishiiresaki_on.gif";}
}
function imgKoguchiShiiresaki2(){
    if (afIsEnabled(document.imgKoguchiShiiresaki)) {
        document.imgKoguchiShiiresaki.src="images/koguchishiiresaki.gif";}
}
function imgKoushin1(){
    if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/koushin_on.gif";}
}
function imgKoushin2(){
    if (afIsEnabled(document.imgKoushin)) {
        document.imgKoushin.src="../images/koushin.gif";}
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
function afAskEnd()
{

	//プログラム終了確認
	<% csAskEnd "小口仕入先商品関連付けマスタ" %>
	return true;

}
var Win;
function asWindowChk()
{
	if (Win==null){
		return true;
	}else{
		Win.close();
	}
}
function afInputKoguchiShiire()
{

	asWindowChk();
	Win = window.open("../gmfh80/default_koguchi.asp","RptFrame","width=800,height=600,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");

}
function afFrmInfo(xFlg)
{
    //検索不可の場合
    if (!afIsEnabled(document.imgKensaku)) {
        return false;
    }
    
    //選択日付の妥当性チェック  
    if(parent.fraKensaku.afTaisyobiChk()){}else{return false;}
    //入力条件のチェック
    if(parent.fraKensaku.afChkSearch()){}else{return false;}
	
    //小口仕入先のデータがあるかチェック
    if (parent.fraKensaku.document.frmKensaku.hidKoguchiDataFlg.value != 0){
        alert("小口仕入先を登録してください。");
        return false;
    }
	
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
        
        //更新不可の場合
        if (!afIsEnabled(document.imgKoushin)) {
            return false;
        }
        if (confirm("更新後検索実行しますが、よろしいですか？")==true) {
			
            parent.fraKensaku.afSetDefaultKensu();
            parent.fraKensaku.afSetHyoujiKubun();
            parent.fraKensaku.document.frmKensaku.hidUpFlg.value = 0;

            parent.fraMeisai.document.frmMeisai.hidUpFlg.value=3;
            parent.fraKensaku.document.frmKensaku.action = "meisai.asp";
            parent.fraKensaku.document.frmKensaku.target = "fraMeisai";
			
            document.imgKensaku.setAttribute("disabled", true);
            document.imgKensaku.src="../images/kensakukaishi_disable.gif";
            document.imgKoushin.setAttribute("disabled", true);
            document.imgKoushin.src="../images/Koushin_disable.gif";
            parent.fraMeisai.document.frmMeisai.submit();
        }		
    }
	
    document.imgKensaku.setAttribute("disabled", true);
    document.imgKensaku.src="../images/kensakukaishi_disable.gif";
    document.imgKoushin.setAttribute("disabled", true);
    document.imgKoushin.src="../images/Koushin_disable.gif";

    parent.fraKensaku.afSetDefaultKensu();
    parent.fraKensaku.afSetHyoujiKubun();
    parent.fraKensaku.document.frmKensaku.hidUpFlg.value = 0;
    parent.fraKensaku.document.frmKensaku.action = "meisai.asp";
    parent.fraKensaku.document.frmKensaku.target = "fraMeisai";
    parent.fraKensaku.document.frmKensaku.submit();

}
-->
</script>
</head>
<%
Dim agintError

	call main()
	
sub main()
'***************************************************************
'*  ファイル名　: sub main()
'*  版数　　　　: 001 
'*  機能概要　　: メイン処理
'*  備考　　　　: 
'*  更新履歴　　: 2011/04/15 Ver 001 版数を001とする  by 高木
'***************************************************************

%>
<body>
<table  height="100%" width="100%">
<tr><td valign=middle ALIGN="center">
<%	'HTML文作成
		%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--■小口仕入先設定ボタン-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKoguchiShiiresaki1()" onMouseOut="imgKoguchiShiiresaki2()">
		<img SRC="images/koguchiShiiresaki.gif" name="imgKoguchiShiiresaki" alt="小口仕入先設定" onclick="afInputKoguchiShiire();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--■検索ボタン-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
		<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afFrmInfo(<%= Request("rdoDispExpire")%>);" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--■更新ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
			<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新" onclick="parent.fraMeisai.afUpdateMsg();" border="0" WIDTH="90" HEIGHT="18" disabled></a></td>
		</tr>
		<!--■ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
		<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){asWindowChk(); frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--■ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
		<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){asWindowChk(); frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	</table>
	</td>
	</tr>
	

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">

</form>
</table>	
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
'*  更新履歴　: 2011/04/15 Ver 001 版数を001とする  by 高木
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