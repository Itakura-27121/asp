<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  更新履歴　　　: 2001/11/27 Ver 002 複写登録ボタン追加  by 宮城
'*  更新履歴　　　: 2001/12/12 Ver 003 店舗起動時複写登録不可  by 宮城
'*  更新履歴　　　: 2004/08/09 Ver 004 複数業態・店舗への複写対応  by toho大森
'*  更新履歴　　　: 2009/11/20 Rev9.11.20 閉店非表示対応、検索条件Cookie保存 by 池松
'*                : Rev 12.7.24 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'*                : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function imgKensaku1(){
    if (afIsEnabled(document.imgKensaku)){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function imgKensaku2(){
    if (afIsEnabled(document.imgKensaku)){
		document.imgKensaku.src="../images/kensakukaishi.gif";}
}
function imgKoushin1(){
    if (afIsEnabled(document.imgKoushin)){
		document.imgKoushin.src="../images/koushin_on.gif";}
}
function imgKoushin2(){
    if (afIsEnabled(document.imgKoushin)){
		document.imgKoushin.src="../images/koushin.gif";}
}
function imgSentaku1(){
    if (afIsEnabled(document.imgSentaku)){
		document.imgSentaku.src="images/sentakunomihyoji_on.gif";}
}
function imgSentaku2(){
    if (afIsEnabled(document.imgSentaku)){
		document.imgSentaku.src="images/sentakunomihyoji.gif";}
}
function imgMisentaku1(){
    if (afIsEnabled(document.imgMisentaku)){
		document.imgMisentaku.src="images/misettei_on.gif";}
}
function imgMisentaku2(){
    if (afIsEnabled(document.imgMisentaku)){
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
    if (afIsEnabled(document.imgFukusya)){
		document.imgFukusya.src="../images/fukusya_on.gif";}
}
function imgFukusya2(){
    if (afIsEnabled(document.imgFukusya)){
		document.imgFukusya.src="../images/fukusya.gif";}
}
function afAskEnd()
{

	//プログラム終了確認
	<% csAskEnd "オーダブックマスタ" %>
	//未更新確認
	if (parent.fraKensaku.document.frmKensaku.hidUpFlg.value==1) {
		if (confirm("更新していないデータがありますが、終了してよろしいですか？")==false){return false}
	}
	return true;
}

var Win;
function afcopy()
{
	

<%	'別ウィンドウにてオープン → 追加 %>
	parent.fraKensaku.document.frmKensaku.action = "copydef.asp";
	parent.fraKensaku.document.frmKensaku.target = "fraCopyKensaku";
//	Win = window.open('','fraCopyKensaku','Width=789,Height=545,toolbar=no,menubar=no,scrollbar=no,status=yes,location=no,resizable=yes');
	Win = window.open('','fraCopyKensaku','Width=770,Height=660,toolbar=no,menubar=no,scrollbar=yes,status=no,location=no,resizable=yes');
	Win.moveTo(0,0);
	parent.fraKensaku.document.frmKensaku.submit();
}

function afUpdate()
{
    if (afIsEnabled(document.imgKoushin)) {
        if (parent.fraMeisai.afNumChk()) {
            parent.fraMeisai.afUpdateMsg();
        }
    }
}

//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}
-->
</script>
</head>
<%
Dim agintTenpoKbn
Dim agintError
Dim apintHattyubunruiDelTenpoFlg '発注分類店舗削除フラグ
	
	
	call main()
	
sub main()
'*****************************************************
'ファイル名　: sub main()
'版数　　　　: 001 
'機能概要　　: メイン処理
'備考　　　　: 
'更新履歴　　: 新規作成		2001/12/11 by みやぎ
'*           : Rev 12.7.24 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'*****************************************************
	'仕入先起動 or 企業起動		
	if  Session("wk_ComType") = 2 then
		agintTenpoKbn = 1
	else
		'店舗区分取得
		if Not (afGetTenpoKbn()) then
			call asErrorHTML
			exit sub
		end if
	end if
	
	'発注分類店舗削除対象判断（店舗ログイン時）
	apintHattyubunruiDelTenpoFlg = 0
	If CStr(Session("wk_ComType"))<>CStr(CON_SIIRE) and agintTenpoKbn = "0" Then
		If afHattyubunruiTenpoDelTaisyo = False Then
			Exit sub
		End If
	end if

%>
<body onUnload="asWindowChk();">
<table  height="100%" width="100%">
<tr><td valign=middle ALIGN="center">
<%	'HTML文作成
		%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索ボタン(使用可)-->
		<tr>
		<td align="center" NOWRAP>
		<%If apintHattyubunruiDelTenpoFlg = 0 Then%>
			<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="{afFrmInfo(0)}" border="0" WIDTH="90" HEIGHT="18"></a>
		<%end if%>
		</td>
		</tr>
		<!--選択のみ表示ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgSentaku1()" onMouseOut="imgSentaku2()">
			<img SRC="images/sentakunomihyoji.gif" name="imgSentaku" alt="選択のみ表示" onclick="{afFrmInfo(1);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--未設定食材検索ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<%If apintHattyubunruiDelTenpoFlg = 0 Then%>
			<a href="#" target="_self" onMouseOver="imgMisentaku1()" onMouseOut="imgMisentaku2()">
			<img SRC="images/misettei.gif" name="imgMisentaku" alt="どの発注分類にも設定されていない食材のみ表示" onclick="{afFrmInfo(4);}" border="0" WIDTH="90" HEIGHT="18"></a>
		<%end if%>
		</td>
		</tr>
<%if (agintTenpoKbn = "1") then '【本部】%>
		<!--複写登録ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgFukusya1()" onMouseOut="imgFukusya2()">
		<img SRC="../images/fukusya.gif" name="imgFukusya" alt="複写登録" onclick="afcopy();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
<%end if%>
<%
		select case Request("hidCommandPhase")
		Case "1"
		'検索結果表示後	
%>
		<!--更新ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
		<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" 
		onclick="afUpdate();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>

<%
		case else
		'初期表示	
%>
		<!--更新ボタン(使用不可)-->
		<tr><td align="center" NOWRAP>
		<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="" border="0" WIDTH="90" HEIGHT="18"></a></td>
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
	

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">

</form>
	</table>	
<script Language="JavaScript">
<!--

function afFrmInfo(xFlg)
{	
    if (xFlg==0){
        if (afIsEnabled(document.imgKensaku)==false){return false;}
    }else if(xFlg==1){
        if (afIsEnabled(document.imgSentaku)==false){return false;}
    }else if(xFlg==4){
        if (afIsEnabled(document.imgMisentaku)==false){return false;}
    }

	//チェック処理
	if (parent.fraKensaku.afInputCheck()==false){return false;}
	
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
		if (confirm("更新後検索実行しますが、よろしいですか？")==true) {
			
			if (parent.fraMeisai.afNumChk()==false) {
				return false;
			}
			parent.fraKensaku.afSetDefaultKensu();
			parent.fraKensaku.document.frmKensaku.hidUpFlg.value = 0;
			parent.fraKensaku.document.frmKensaku.hidPhase.value = xFlg;

			parent.fraMeisai.document.frmMeisai.hidUpFlg.value=3;
			parent.fraKensaku.document.frmKensaku.action = "meisai.asp";
			parent.fraKensaku.document.frmKensaku.target = "fraMeisai";
			
<%If apintHattyubunruiDelTenpoFlg = 0 Then%>
			document.imgKensaku.setAttribute("disabled", true);
			document.imgKensaku.src="../images/kensakukaishi_disable.gif";
<%end if%>
			document.imgKoushin.setAttribute("disabled", true);
			document.imgKoushin.src="../images/Koushin_disable.gif";
			document.imgSentaku.setAttribute("disabled", true);
			document.imgSentaku.src="images/sentakunomihyoji_disable.gif";
<%If apintHattyubunruiDelTenpoFlg = 0 Then%>
			document.imgMisentaku.setAttribute("disabled", true);
			document.imgMisentaku.src="images/misettei_disable.gif";
<%end if%>
	
			parent.fraMeisai.document.frmMeisai.submit();
			return true;
		}
	}
<%If apintHattyubunruiDelTenpoFlg = 0 Then%>
	document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
<%end if%>
	document.imgKoushin.setAttribute("disabled", true);
	document.imgKoushin.src="../images/Koushin_disable.gif";
	document.imgSentaku.setAttribute("disabled", true);
	document.imgSentaku.src="images/sentakunomihyoji_disable.gif";
<%If apintHattyubunruiDelTenpoFlg = 0 Then%>
	document.imgMisentaku.setAttribute("disabled", true);
	document.imgMisentaku.src="images/misettei_disable.gif";
<%end if%>
	
	parent.fraKensaku.afSetDefaultKensu();
	parent.fraKensaku.document.frmKensaku.hidUpFlg.value = 0;
	parent.fraKensaku.document.frmKensaku.hidPhase.value = xFlg;
	parent.fraKensaku.document.frmKensaku.action = "meisai.asp";
	parent.fraKensaku.document.frmKensaku.target = "fraMeisai";
	parent.fraKensaku.document.frmKensaku.submit();

}
-->
</script>
</body>
</html>
<%
end sub

function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 引継ぎ情報の店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/11 Ver 001 版数を001とする  by みやぎ
'************************************************************************
	Dim agstrSql
	
	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & Session("wk_ComCD") & " " _
			 & "AND	  M_店舗.店舗CD = " & Session("wk_BrcCD") & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,True)
	case SQL_NG
		call csOutputLogTxt(Err.Number, " afGetTenpoKbn(command.asp):" & Err.Description & "【SQL】" & agstrSql, "Error", "gmf260")
		agintError = 99
		exit function
	case SQL_DATA_NONE
		agintError = 4
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function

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

<%
function afHattyubunruiTenpoDelTaisyo()
'************************************************************************
'*  関数名　　: function afHattyubunruiTenpoDelTaisyo() 
'*  機能概要　: 発注分類管理対象企業判断
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: Rev 12.7.24 新規作成 by tamura
'************************************************************************
Dim xResultFlg
Dim xTblData()
Dim xTotalData

	afHattyubunruiTenpoDelTaisyo = False

	'SQL文作成

	xStr ="SELECT 企業CD "
	xStr = xStr & " FROM MNT_発注分類管理 "
	xStr = xStr & " where 企業CD =" & Session("wk_ComCD")


	'検索データの取得
	xResultFlg = cfMkArraySearchData(xStr,xTotalData,xTblData,True)
	select case xResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number, " afHattyubunruiTenpoDelTaisyo(command.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf260")
		agintError = 99
		exit function
	case else
		apintHattyubunruiDelTenpoFlg = 1
	end select	
	
	afHattyubunruiTenpoDelTaisyo = true

	Exit Function
End function
%>