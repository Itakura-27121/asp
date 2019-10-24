<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/30 Ver 001 版数を001とする  by 樋野
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim i				'カウンタ
	Dim xChikuData()	'検索結果データ
	Dim xTotalData		'検索データ総数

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

var SubWin

//コマンドボタン動作処理
function afKensakuimg1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
}

function afExecimg1()
{
document.imgExec.src="../images/urikakeitiran_on.gif";
}
function afExecimg2()
{
document.imgExec.src="../images/urikakeitiran.gif";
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

//検索開始
function afKensakuKaishi()
{
	var apIdx;
	for (apIdx = 0; apIdx < parent.fraList.document.frmSearch.rdoSyonin.length; apIdx++) {
		if (parent.fraList.document.frmSearch.rdoSyonin[apIdx].checked) {
			csSetCookie("DefaultSyonin",parent.fraList.document.frmSearch.rdoSyonin[apIdx].value);
			apIdx == 4
		}
	}
	
	parent.fraList.document.frmSearch.submit();
	
}


//全行チェック
function afSentakuChecked(apFlg,apRecCnt)
{
	var apIdx = 0;
	while (apIdx <= apRecCnt){
		if (document.frmKousin.elements["hidBox" + apIdx].value=="1"){
			if (apFlg == 0){
				document.frmKousin.elements["chkSentaku" + apIdx].checked = true;
				document.frmKousin.elements["hidSentaku" + apIdx].value="checked";
			}else{
				document.frmKousin.elements["chkSentaku" + apIdx].checked = false;
				document.frmKousin.elements["hidSentaku" + apIdx].value="";
			}	
		}	
		apIdx++;
	}
	return true;
}

//ｳ ｲﾝﾄﾞｳの制御 & 項目の送信
function asOpenWin(apstrMoji1)
{
	
	asWindowChk()
	
	var url
	var option
	
	url = "../../gu/gur070/default.asp?hdnParFlg=" + apstrMoji1
	option = 'width=900,height=800,'
	option = option + 'toolbar=no,menubar=no,scrollbar=yes,'
	option = option + 'status=no,location=no,resizable=yes'

    SubWin = window.open(url,'SubWin2',option)
    
}

//ウインドウを閉じる
function asWindowChk()
{
	if (SubWin==null){
		return true;
	}
	if (SubWin.closed){
		return true;
	}else{
		SubWin.close();
	}
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "買掛締承認" %>
	return true;
}
-->
</script>
<% 
	Call csSetCookie
	call csGetCookie	'クッキー取得関数の呼び出し
%>

</head>
<body>

<%
'初期表示
%>
		<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 height="100%">
		<TR><TD NOWRAP>
		<!--コマンドボタン-->
		<table  width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<!--検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afKensakuKaishi();" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
				<!--売掛一覧遷移-->
				<td NOWRAP ALIGN="center"><A href="javascript:asOpenWin(1);" onMouseOver="afExecimg1()" onMouseOut="afExecimg2()">
				<img SRC="../images/urikakeitiran.gif" name="imgExec" alt="売掛一覧"  border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
				onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る"  
				onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		</table>
		</TD></TR>

			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			</form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
			</form>
		</TABLE>
</body>
</html>
