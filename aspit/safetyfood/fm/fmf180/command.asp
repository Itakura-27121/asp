<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　: command.asp
'*  機能概要　　: コマンド画面を表示
'*  備考　　　　:
'*  更新履歴　　: 2010/10/14 Ver 001 新規作成  by 神田
'*              : 2014/06/24 Rev 14.6.24 カレンダー追加 by 樋野
'*              : Rev 22.1.14 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<script Language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

// コマンドボタン動作処理
function afKensakuimg1()
{
    if (afIsEnabled(document.imgKensaku)) {
        document.imgKensaku.src="../images/kensakukaishi_on.gif";
    }
}
function afKensakuimg2()
{
    if (afIsEnabled(document.imgKensaku)) {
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

// 2重クリック防止
function afDisable()
{
	imgKensaku.src="../images/kensakukaishi_disable.gif"
	imgKensaku.setAttribute("disabled", true);
}

// 2重クリック解除
function afDisOffKensaku()
{
	imgKensaku.src="../images/kensakukaishi.gif"
	imgKensaku.removeAttribute("disabled");
}

// プログラム終了確認
function askEnd()
{
	<% csAskEnd "商品関連付けマスタ" %>
	return true;
}

function asWindowClose()
{
	if (parent.fraKensaku.subWin!=null){
		parent.fraKensaku.subWin.close();
	}
}

// 検索
function afKensaku()
{
    if (afIsEnabled(document.imgKensaku)) {
        afDisable();
        asWindowClose();

        //仕入先ﾎﾟｯﾌﾟを閉じる
        parent.fraKensaku.ajShiireSubWinChk();
	
        // 入力チェック
        if(parent.fraKensaku.afjNyuryokuChk()==false){
            imgKensaku.src="../images/kensakukaishi.gif"
            imgKensaku.removeAttribute("disabled");
            return false;
        };
        parent.fraKensaku.asSetDispCnt();
        parent.fraKensaku.frmSearch.submit();
    }
}


//-->
</script>
<%
	'クッキー操作関数
	Call csGetCookie
	Call csSetCookie
%>
</head>
<body onload="parent.fraKensaku.location.href='kensaku.asp';" class="BODY">
	<table class="tblCommand" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table class="tblCommand" >
		<!--検索ボタン(使用可)-->
		<tr><td nowrap align="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afKensaku();" border="0" width="90" height="18"></td></a>
		</tr>		
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td nowrap align="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../../food/menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			</form>
		</tr>
		<!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
		<tr><td nowrap align="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
			</form>
		</tr>
	</table>
		<form action="copydef.asp" method="POST" name="frmCopy" target="fraCopyKensaku">
		</form>
	</td></tr>
	</table>
</body>
</html>

