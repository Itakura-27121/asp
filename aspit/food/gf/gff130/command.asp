<%@ Language=VBScript %>
<% Option Explicit %>
<%

'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  　　　　　　　: 2008/11/10 Ver 8.11.13 確定ボタン追加 by 北原
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************

	
	Call csSetCookie
	

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_StyleSheet %>">
<script Language="JavaScript">
<!--
	history.forward(); 

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}
//コマンドボタン動作処理
function kensakuimg1()
{
    if (afIsEnabled(document.kensakuimg)) {
        document.kensakuimg.src="../images/kensakukaishi_on.gif";
    }
}
function kensakuimg2()
{
    if (afIsEnabled(document.kensakuimg)) {
        document.kensakuimg.src="../images/kensakukaishi.gif";
    }
}
//確定ボタンの表示処理
<% if (request("hidTenpoKbn")) = "1" then %>
	function kakuteiimg1()
	{
	    if (afIsEnabled(document.kakuteiimg)==false){
			document.kakuteiimg.src="../images/kakutei_disable.gif";
		}else{
			document.kakuteiimg.src="../images/kakutei_on.gif";
		}
	}
	function kakuteiimg2()
	{
	    if (afIsEnabled(document.kakuteiimg)==false){
			document.kakuteiimg.src="../images/kakutei_disable.gif";
		}else{
			document.kakuteiimg.src="../images/kakutei.gif";
		}
	}
<% end if %>
function tourokuimg1()
{
document.tourokuimg.src="../images/touroku_on.gif";
}
function tourokuimg2()
{
document.tourokuimg.src="../images/touroku.gif";
}
function menuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function menuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function topimg1()
{
document.topimg.src="../images/top_on.gif";
}
function topimg2()
{
document.topimg.src="../images/top.gif";
}

//検索ボタン押下時
function asjClkSearch(){

    if (afIsEnabled(document.kensakuimg)==false) {return false};

	//入力チェック
	if(parent.fraList.afjNyuryokuChk()==false){return false};
	
    //検索ボタンのDisabled制御
	document.kensakuimg.setAttribute("disabled", true);
	document.kensakuimg.src="../images/kensakukaishi_disable.gif";

    //表示件数クッキー保存
	csSetCookie("DefaultKensu",parent.fraList.frmList.selHyoujiKensu.value);
	
	//確定ボタンのDisabled制御解除
	<% if (request("hidTenpoKbn")) = "1" then %>
		document.kakuteiimg.removeAttribute("disabled");
		document.kakuteiimg.src="../images/kakutei.gif";
	<% end if %>
	
	parent.fraList.frmList.hidHyoujiKensu.value = parent.fraList.frmList.selHyoujiKensu.value;
	parent.fraList.frmList.submit(); 

}

//確定ボタン押下時
function asjClkKakutei(){

    if (afIsEnabled(document.kakuteiimg)==false) {return false};

	//入力チェック
	if(parent.fraList.afjNyuryokuChk()==false){return false};
	
    //確定ボタンのDisabled制御
	document.kakuteiimg.setAttribute("disabled", true);
	document.kakuteiimg.src="../images/kakutei_disable.gif";

	//表示件数クッキー保存
	csSetCookie("DefaultKensu",parent.fraList.frmList.selHyoujiKensu.value);
	
	parent.fraMeisai.frmNextPage.hidHyoujiKensu.value = parent.fraList.frmList.selHyoujiKensu.value;
	parent.fraMeisai.frmNextPage.hidUpdFlg.value = 2;
	
	parent.fraMeisai.frmNextPage.submit();

}

var apSubWin;

//window open
function asWindowOpen(xPrm){
	
	asCloseSubwin();
	apSubWin = window.open("../gff130/n_default.asp" + xPrm, "SecondWin",
	                       "toolbar=no,location=no,width=980,height=600,directories=no," + 
	                       "status=no,menubar=no,scrollbars=no,resizable=yes");
	apSubWin.moveTo(0,0);
}

//window close
function asCloseSubwin()
{
	if (apSubWin==null) {
		return true;
	}
	if (apSubWin.closed){
		return true;
	} else {
		apSubWin.close();
		return true;
	}
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "小口現金伝票一覧" %>
	return true;
}

-->
</script>

</head>

<body onunload="asCloseSubwin();">
	<form name="frmCommand" >
		
		<!--コマンドボタン-->
		<table width="100%" ALIGN="center" HEIGHT="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr align="center"><td>
		<table width="110px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<!--検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
				<img SRC="../../gf/images/kensakukaishi.gif" name="kensakuimg" alt="検索" onclick="asjClkSearch();" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<% if (request("hidTenpoKbn")) = "1" then %>
			<tr>
				<!--確定ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="kakuteiimg1()" onMouseOut="kakuteiimg2()">
				<img SRC="../../gf/images/kakutei_disable.gif" name="kakuteiimg" alt="確定" onclick="asjClkKakutei();" border="0" WIDTH="90" HEIGHT="18" disabled ></td></a>
			</tr>
			<% end if %>
			<tr>
				<!--新規登録ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="tourokuimg1()" onMouseOut="tourokuimg2()">
				<img SRC="../../gf/images/touroku.gif" name="tourokuimg" alt="新規作成" onclick="asWindowOpen('?hidTenpoCd=' + parent.fraList.frmList.selTenpo.value + '&hidKakuteiFlg=0');" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
				<img SRC="../../gf/images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
				<img SRC="../../gf/images/top.gif" name="topimg" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		</table>
		</td></tr>
		</table>
		</td></tr>
	</form>
	
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
		
	</table>
</body>
</html>

