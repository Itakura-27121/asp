<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : command.asp
'*  版数            : 001
'*  機能概要        : コマンド画面を表示
'*  備考            :
'*  更新履歴        : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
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
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1()
{
	if (document.imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2()
{
	if (document.imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function afKoushinimg1()
{
	if (document.imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin_on.gif";
	}
}
function afKoushinimg2()
{
	if (document.imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin.gif";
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
function afTojiruimg1()
{
document.imgTojiru.src="../images/tojiru_on.gif";
}
function afTojiruimg2()
{
document.imgTojiru.src="../images/tojiru.gif";
}
function afKensakuDisOn()
{
	document.imgKensaku.disabled=true;
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
}
function afKensakuDisOff()
{
	document.imgKensaku.disabled=false;
	document.imgKensaku.src="../images/kensakukaishi.gif";
}
function afKoushinDisOn()
{
	document.imgKoushin.disabled=true;
	document.imgKoushin.src="../images/koushin_disable.gif";
}
function afKoushinDisOff()
{
	document.imgKoushin.disabled=false;
	document.imgKoushin.src="../images/koushin.gif";
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "摘要文言設定" %>
	return true;
}

//入力項目チェック/検索時
function asChkDataKensaku()
{
	//◆◆◆部門チェック◆◆◆
	if (parent.fraList.document.frmSearch.selBumon.length!=1){
		if (parent.fraList.document.frmSearch.selBumon.selectedIndex==0){
			alert('部門を指定して入力してください');
			parent.fraList.document.frmSearch.selBumon.focus();
			return false;
		}
	}
	//◆◆◆納品日チェック◆◆◆
	if (asChkDate() == false){
		return false;
	}
	//◆◆◆企業食材CDチェック◆◆◆
	//全角から半角へ変更(txtCodeFrom)
	<% csToHankaku "parent.fraList.document.frmSearch.txtCodeFrom" %>
	//全角から半角へ変更(txtCodeTo)
	<% csToHankaku "parent.fraList.document.frmSearch.txtCodeTo" %>
	//大小比較チェック(txtCodeFrom/txtCodeTo)
	<% csNumcompare "parent.fraList.document.frmSearch.txtCodeFrom","parent.fraList.document.frmSearch.txtCodeTo" %>
	//◆◆◆企業食材名称チェック◆◆◆
	//名称検索SQLチェック
	<% csChkSQL "parent.fraList.document.frmSearch.txtName" %>
	
	return true;
}

//日付妥当性チェック
function asChkDate()
{

	var xYear=parent.fraList.document.frmSearch.selNouhinbi_Year.value;
	var xMonth=parent.fraList.document.frmSearch.selNouhinbi_Month.value;
	var xDay=parent.fraList.document.frmSearch.selNouhinbi_Day.value;
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	//parent.fraList.frmSearch.hidKensakuHoukou.value=0;
	if ((xYear!=0)||(xMonth!=0)||(xDay!=0)){
		if (xYear==0){
			alert("日付の設定が誤っています");
			if(parent.fraList.document.frmSearch.selNouhinbi_Year.disabled == false){
				parent.fraList.document.frmSearch.selNouhinbi_Year.focus();
			}
			return false;
		}
		if (xMonth==0){
			alert("日付の設定が誤っています");
			if(parent.fraList.document.frmSearch.selNouhinbi_Month.disabled == false){
				parent.fraList.document.frmSearch.selNouhinbi_Month.focus();
			}
			return false;
		}
		if (xDay==0){
			alert("日付の設定が誤っています");
			if(parent.fraList.document.frmSearch.selNouhinbi_Day.disabled == false){
				parent.fraList.document.frmSearch.selNouhinbi_Day.focus();
			}
			return false;
		}

		chkMonth = xDate.getMonth();
		if (xMonth - 1 != chkMonth){
			alert("日付の設定が誤っています");
			if(parent.fraList.document.frmSearch.selNouhinbi_Year.disabled == false){
				parent.fraList.document.frmSearch.selNouhinbi_Year.focus();
			}
			return false;
		}
	}
	return true;
}

//検索開始
function KensakuKaishi()
{
	afKensakuDisOn(); //DISABLED
	afKoushinDisOn(); //DISABLED
	
	// 検索条件をCookieに保存
	csSetCookie("DefaultKensu", parent.fraList.document.frmSearch.selKensu.value);	

	//submit
	parent.fraList.document.frmSearch.submit();
	
}

//更新開始
function KoushinKaishi()
{
	afKensakuDisOn(); //DISABLED
	afKoushinDisOn(); //DISABLED

	//登録ﾌﾗｸﾞ/ﾌｪｰｽﾞ
	parent.fraUpdate.document.frmUpdate.hidPhase.value = "1";
	parent.fraUpdate.document.frmUpdate.hidTourokuFlg.value = "2";
	//submit
	parent.fraUpdate.document.frmUpdate.submit();
}

//-->
</script>

</head>

<%
	'Cookie設定
	call csSetCookie()
%>

<body>
	<TABLE ALIGN="center" BORDER=0 CELLSPACING=0 CELLPADDING=0 width="100%" height="100%">
	<TR><TD NOWRAP>
	<!--コマンドボタン-->
	<table  ALIGN="center" width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="if(asChkDataKensaku()){KensakuKaishi();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
			<!--更新ボタン(使用可)-->
			<td NOWRAP align="center" disabled><a href="#" target="_self" onMouseOver="afKoushinimg1()" onMouseOut="afKoushinimg2()">
			<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新" onclick="if(parent.fraUpdate.afAddDateChk()){KoushinKaishi();}" border="0" WIDTH="90" HEIGHT="18" disabled></a></td>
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
	</TABLE>

<!--入力部へ-->
<form action="update.asp" method="POST" name="frmSend" target="fraUpdate">
	<input type="hidden" name="hidKigyoCD" value="">  
</form>

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
</body>
</html>
