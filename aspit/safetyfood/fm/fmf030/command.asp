<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*              : 2009/10/30 Rev 9.10.30 項目【業者食材コード】追加　レイアウト変更 by Seike
'*              : 2010/03/30 Ver 003 SVF化 by 鈴木
'*              : 2014/06/24 Rev 14.6.24 カレンダー追加 by 樋野
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.1.14  No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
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
function afFdbRepimg1()
{
	if (afIsEnabled(document.imgFdbReport)) {
		document.imgFdbReport.src="../images/fdbreport_on.gif";
	}
}
function afFdbRepimg2()
{
	if (afIsEnabled(document.imgFdbReport)) {
		document.imgFdbReport.src="../images/fdbreport.gif";
	}
}
function afFdbCsvimg1()
{
	if (afIsEnabled(document.imgFdbCsv)) {
		document.imgFdbCsv.src="../images/fdbcsv_on.gif";
	}
}
function afFdbCsvimg2()
{
	if (afIsEnabled(document.imgFdbCsv)) {
		document.imgFdbCsv.src="../images/fdbcsv.gif";
	}
}

function afMailimg1()
{
	if (afIsEnabled(document.imgMail)) {
		document.imgMail.src="../images/mail_on.gif";
	}
}
function afMailimg2()
{
	if (afIsEnabled(document.imgMail)) {
		document.imgMail.src="../images/mail.gif";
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
	imgFdbReport.src="../images/fdbreport_disable.gif"
	imgFdbReport.setAttribute("disabled", true);
	imgFdbCsv.src="../images/fdbcsv_disable.gif"
	imgFdbCsv.setAttribute("disabled", true);
	imgMail.src="../images/mail_disable.gif"
	imgMail.setAttribute("disabled", true);
}

// 2重クリック解除
function afDisOffKensaku()
{
	imgKensaku.src="../images/kensakukaishi.gif"
	imgKensaku.removeAttribute("disabled");
	imgFdbReport.src="../images/fdbreport.gif"
	imgFdbReport.removeAttribute("disabled");
	imgFdbCsv.src="../images/fdbcsv.gif"
	imgFdbCsv.removeAttribute("disabled");
	imgMail.src="../images/mail.gif"
	imgMail.removeAttribute("disabled");
}

// プログラム終了確認
function askEnd()
{
	<% csAskEnd "商品関連付けマスタ" %>
	return true;
}

// 検索
function afKensaku()
{
    // 入力チェック
	if(parent.fraKensaku.afjNyuryokuChk()==false){
	    imgKensaku.src="../images/kensakukaishi.gif"
		imgKensaku.removeAttribute("disabled");
		return false;
	};
	parent.fraKensaku.asSetDispCnt();
	parent.fraKensaku.frmSearch.submit();
}
function asOnClickKensaku() {
    if (afIsEnabled(document.imgKensaku)) {
        afDisable();
        asWindowClose();
        afKensaku();
    }
}

function asWindowClose()
{
	if (parent.fraKensaku.subWin!=null){
		parent.fraKensaku.subWin.close();
	}
}

// FDB登録依頼表
function afFdbReport()
{
    if (afIsEnabled(document.imgFdbReport)) {
        afDisable();
        parent.fraMeisai.frmIchiran.hidUpFlg.value=2;
        parent.fraMeisai.frmIchiran.hidKensakuHoukou.value=0;
        parent.fraMeisai.document.frmIchiran.action='meisai.asp'
        parent.fraMeisai.document.frmIchiran.target='fraMeisai'
        parent.fraMeisai.frmIchiran.submit();
        if (parent.fraMeisai.frmIchiran.hidSkipFlg.value=false){
            parent.fraMeisai.ajCrwWindowChk();
            parent.fraMeisai.asWindowOpen();
        }
    }
}

// FDB登録依頼表
function afPreview()
{
	parent.fraMeisai.document.frmIchiran.action ='crw.asp?hidSessionID=' + parent.fraMeisai.frmIchiran.hidSessionID.value + '&hidDateTime=' + parent.fraMeisai.frmIchiran.hidDateTime.value + '&hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime'); 
	parent.fraMeisai.document.frmIchiran.submit();
}

// FDB登録依頼CSV
function afFdbCsv()
{
    if (afIsEnabled(document.imgFdbCsv)) {
        afDisable();
        parent.fraMeisai.frmIchiran.hidUpFlg.value=3;
        parent.fraMeisai.frmIchiran.hidKensakuHoukou.value=0;
        parent.fraMeisai.document.frmIchiran.action='meisai.asp'
        parent.fraMeisai.document.frmIchiran.target='fraMeisai'
        parent.fraMeisai.frmIchiran.submit();
    }
}

// 関連付け依頼確認
function afMail()
{
    if (afIsEnabled(document.imgMail)) {
        if (confirm("チェックされた商品の関連付け依頼を確認済みにしますか？"))
        {
            afDisable();
            parent.fraMeisai.frmIchiran.hidUpFlg.value=4;
            parent.fraMeisai.frmIchiran.hidKensakuHoukou.value=0;
            parent.fraMeisai.document.frmIchiran.action='meisai.asp'
            parent.fraMeisai.document.frmIchiran.target='fraMeisai'
            parent.fraMeisai.frmIchiran.submit();
        }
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
	<table class="tblCommand" style="border-spacing:0">
		<!--検索ボタン(使用可)-->
		<tr><td nowrap align="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="asOnClickKensaku();" border="0" width="90" height="18"></a></td>
		</tr>
		<!--FDB登録依頼表ボタン(使用不可)-->
		<tr><td nowrap align="center"><a href="#" target="_self" onMouseOver="afFdbRepimg1()" onMouseOut="afFdbRepimg2()">
			<img src="../images/fdbreport_disable.gif" name="imgFdbReport" alt="FDB登録依頼表" onclick="afFdbReport();" border="0" width="90" height="18" disabled></a></td>
		</tr>
		<!--FDB登録依頼CSVボタン(使用不可)-->
		<tr><td nowrap align="center"><a href="#" target="_self" onMouseOver="afFdbCsvimg1()" onMouseOut="afFdbCsvimg2()">
			<img src="../images/fdbcsv_disable.gif" name="imgFdbCsv" alt="FDB登録依頼CSV" onclick="afFdbCsv();" border="0" width="90" height="18" disabled></a></td>
		</tr>
		<!--関連付け依頼確認(使用不可)-->
		<tr><td nowrap align="center"><a href="#" target="_self" onMouseOver="afMailimg1()" onMouseOut="afMailimg2()">
			<img src="../images/mail_disable.gif" name="imgMail" alt="関連付け依頼確認" onclick="afMail();" border="0" width="90" height="18" disabled></a></td>
		</tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td nowrap align="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" width="90" height="18"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
		<tr><td nowrap align="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" width="90" height="18"></a></td>
		</tr>
	</table>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../../food/menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<form action="copydef.asp" method="POST" name="frmCopy" target="fraCopyKensaku">
		</form>
	</td></tr>
	</table>
	
</body>
</html>

