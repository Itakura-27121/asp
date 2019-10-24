<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : command.asp
'*  ?A???@?@?@?@?@: 002
'*  ?@?\?T?v?@?@?@: ?R?}???h?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2000/02/22 Ver 001 ?A???d001?A?・?e  by ???{
'                 : 2010/08/04 Ver 002 表示条件に表示区分ｺｰﾄﾞを追加 by 樋野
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
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afPreviewimg1()
{
	if(document.imgPreview.disabled == false) {
		document.imgPreview.src="../images/preview_on.gif";
	}
}
function afPreviewimg2()
{
	if(document.imgPreview.disabled == false) {
		document.imgPreview.src="../images/preview.gif";
	}
}
function afKensakuimg1()
{
	if(document.imgKensaku.disabled == false) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2()
{
	if(document.imgKensaku.disabled == false) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function afMenuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenu.src="../images/menu.gif";
}
function afTopimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTop.src="../images/top.gif";
}
function afKoushinimg1()
{
document.imgKoushin.src="../images/koushin_on.gif";
}
function afKoushinimg2()
{
document.imgKoushin.src="../images/koushin.gif";
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "入金確定書" %>
	return true;
}

//検索開始
function afKensakuKaishi()
{
	//表示区分(表示されている時のみ)
	if (parent.fraList.document.frmSearch.hidHyojiFlg.value == 1){
		var apIdx;
		for (apIdx = 0; apIdx < parent.fraList.document.frmSearch.rdoHyojiKbn.length; apIdx++) {
			if (parent.fraList.document.frmSearch.rdoHyojiKbn[apIdx].checked) {
				csSetCookie("DefaultHyojiKbn",parent.fraList.document.frmSearch.rdoHyojiKbn[apIdx].value);
//				return;
			}
		}
	}	

	parent.fraList.document.frmSearch.submit();
}

//選択チェック
function afCheckedChk()
{
	var aplngIdx=0;
	var aplngRowCnt = parent.fraMeisai.document.frmIchiran.chkSentaku.length;
	var aplngChkCnt=0;
	
	//1件も選択されていない場合エラー
	if (aplngRowCnt == null){	
		//企業CDが1件のとき
		if (parent.fraMeisai.document.frmIchiran.chkSentaku.checked == false){
			alert("対象企業を選択してください");
			return false;
		}
	}else{
		//企業CDが複数件のとき
		while (aplngIdx < aplngRowCnt){
			if (parent.fraMeisai.document.frmIchiran.chkSentaku[aplngIdx].checked == true){ 
				aplngChkCnt++; 
			}
			aplngIdx++;
		}
		
		if (aplngChkCnt > 200){ //企業が200件より多く指定されていたらエラー
			alert("企業は1度に200件まで選択可能です");
			return false;
		}
		if (aplngChkCnt == 0){ //企業指定が0件の場合エラー
			alert("対象企業を選択してください");
			return false;
		}
	}
	return true; 
}

//Windowの制御(start)
var Win;

//出力用aspをオープンする
function asOpenRpt(){
	
	//RptWin（Window名）
    Win = window.open("","RptWin","resizable=yes,personalbar=no,locationbar=no,menubar=no,statusbar=no,toolbar=no,scrollbars=no,width = 900,height = 600");
	afPreview();
}

//Windowの制御(end)
function asCloseWin()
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

function afPreview()
{
	document.imgKensaku.src = '../images/kensakukaishi_disable.gif';
	document.imgKensaku.disabled = true;
	document.imgPreview.src = '../images/preview_disable.gif';
	document.imgPreview.disabled = true;
	parent.fraMeisai.frmIchiran.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraMeisai.document.frmIchiran.submit();	
}

-->
</script>
<% 

	Call csSetCookie
	call csGetCookie	'クッキー取得関数の呼び出し
%>
</head>
<body onunload="asCloseWin();">
<%
	select case Request("hidCommandPhase")
	Case "1"
'検索結果表示後	
%>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
		<tr><td NOWRAP>
		<!--コマンドボタン-->
		<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<!--検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afKensakuKaishi();" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
				<!--実行ボタン(使用不可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afPreviewimg1()" onMouseOut="afPreviewimg2()">
				<img SRC="../images/preview.gif" name="imgPreview" alt="プレビュー" onclick="if(afCheckedChk()){asOpenRpt();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		</table>
		</td></tr>
<%
Case else
'初期表示
%>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
		<tr><td NOWRAP>
		<!--コマンドボタン-->
		<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<!--検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afKensakuKaishi();" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
				<!--実行ボタン(使用不可)-->
				<td NOWRAP ALIGN="center">
				<img SRC="../images/preview_disable.gif" name="imgPreview" alt="プレビュー不可" border="0" WIDTH="90" HEIGHT="18" disabled></td></a>
			</tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		</table>
		</td></tr>
<%
	end select
%>

		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
		</table>
</body>
</html>

