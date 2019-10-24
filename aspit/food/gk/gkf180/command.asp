<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim i				'カウンタ
	Dim xChikuData()	'検索結果データ
	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
<script Language="JavaScript">
<!--
	history.forward(); 

//コマンドボタン動作処理
function kensakuimg1(){
document.kensakuimg.src="../images/kensakukaishi_on.gif";
}
function kensakuimg2(){
document.kensakuimg.src="../images/kensakukaishi.gif";
}
function tourokuimg1(){
document.tourokuimg.src="../images/touroku_on.gif";
}
function tourokuimg2(){
document.tourokuimg.src="../images/touroku.gif";
}
function menuimg1(){
document.menuimg.src="../images/menu_on.gif";
}
function menuimg2(){
document.menuimg.src="../images/menu.gif";
}
function topimg1(){
document.topimg.src="../images/top_on.gif";
}
function topimg2(){
document.topimg.src="../images/top.gif";
}

function asChkShiiresaki(){
	if (parent.fraKensaku.frmSearch.selShiiresaki.value == "") {
		alert("仕入先を選択してください")
		return false;
	}
	return true;
}

//テキストボックスの内容別にリンク先を指定
var Win;
function asWhereInfo(xFlg)
{
	//新規登録押下時
	if (xFlg == 1){
		parent.fraKensaku.asCloseSubwin();
		Win = window.open("","SecondWin","toolbar=no,location=no,width=775,height=480,directories=no,status=yes,menubar=no,scrollbars=no,resizable=no");
		Win.moveTo(0,0);
		parent.fraKensaku.document.frmSearch.hidPhase.value = 1
		parent.fraKensaku.document.frmSearch.action = "../gkf190/default.asp"
		parent.fraKensaku.document.frmSearch.target = "SecondWin"
		parent.fraKensaku.document.frmSearch.submit();
		//アクションの初期化
		parent.fraKensaku.document.frmSearch.target="fraMeisai"
		parent.fraKensaku.document.frmSearch.action="javascript:void(0)";
		return true;
	}

	//伝票番号が未入力時==>明細asp
	if (parent.fraKensaku.document.frmSearch.txtDenpyouNo.value == "") {
		//リストボックスで[選択なし]が選択されているかチェック
		if (parent.fraKensaku.document.frmSearch.selShiiresaki[0].selected == true){
			parent.fraKensaku.document.frmSearch.hidSelected.value = 0;}
		else{
			parent.fraKensaku.document.frmSearch.hidSelected.value = "";}
		parent.fraKensaku.document.frmSearch.hidPhase.value = 0
		parent.fraKensaku.document.frmSearch.action = "meisai.asp"
		parent.fraKensaku.document.frmSearch.target = "fraMeisai"
		parent.fraKensaku.document.frmSearch.submit();

		//ボタン制御
		document.kensakuimg.disabled=true;
		document.kensakuimg.src="../images/kensakukaishi_disable.gif";

		return true;
	}
	//伝票番号入力時==>第二画面へ
	else	
	{	
		//伝票ナンバー入力チェック
		var xValue=parent.fraKensaku.document.frmSearch.txtDenpyouNo.value;
		var i=0;
			
		while(xValue.search("[ 　]")!=-1){
			xValue=xValue.replace(" ", "").replace("　", "");
		}
		while (xValue.charAt(i)=="0"){
			xValue = xValue.slice(1,99)
		}
		if (xValue=="" && parent.fraKensaku.document.frmSearch.txtDenpyouNo.value!=""){
			xValue = "0";
		}
		for (i=0; i<xValue.length; i++)
		{
			if ("0123456789".indexOf(xValue.charAt(i),0) < 0){
				alert("正しい数値を入力してください");
				if(parent.fraKensaku.document.frmSearch.txtDenpyouNo.disabled == false){
					parent.fraKensaku.document.frmSearch.txtDenpyouNo.focus();
				}
				return false;
			}
		}
		parent.fraKensaku.document.frmSearch.txtDenpyouNo.value = xValue;

		frmTyokuDenpyo.hidDenpyouNo.value = parent.fraKensaku.document.frmSearch.txtDenpyouNo.value;
		frmTyokuDenpyo.selKigyo.value = parent.fraKensaku.document.frmSearch.selKigyo.value;
		frmTyokuDenpyo.hidPhase.value = 0
		frmTyokuDenpyo.submit();
		return true;
	}
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "支払伝票一覧" %>
	return true;
}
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


-->
</script>
</head>

<body onunload="asCloseWin();">
	<!--コマンドボタン-->
	<table width="100%" ALIGN="center" HEIGHT="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr align="center"><td>
	<table width="110px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索" onclick="if (asChkShiiresaki()){asWhereInfo(0);}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
			<!--新規登録ボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="tourokuimg1()" onMouseOut="tourokuimg2()">
			<img SRC="../images/touroku.gif" name="tourokuimg" alt="支払伝票へ" onclick="{asWhereInfo(1);}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
	</table>
	</td></tr>
	</table>
	</td></tr>

		<form action="meisai.asp" name="frmTyokuDenpyo" method="post" target="fraMeisai">
			<input type="hidden" name="hidDenpyouNo">
			<input type="hidden" name="selKigyo">
			<input type="hidden" name="hidPhase">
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

