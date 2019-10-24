<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="vbscript_const.asp" -->
<!--#INCLUDE FILE="javascript.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET %>">

<script language="JavaScript">
<!--

<%
	call csFuncIsBlank
	call csFuncIsNumeric2
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
	call csFuncIsNumeric
%>

//ブラウザの戻るボタンを無効化
	history.forward();


//検索ボタン押下時データ処理
function csjKensaku_Chk()
{
	if (csjDateChk()==false){return false};
	if (csjSend_Value()==false){return false};
	return true;
}

//取扱日妥当チェック
function csjDateChk()
{
var jDate

	jDate = parent.fraKensaku.document.frmSearch.selToriToYear.value;
	jDate += parent.fraKensaku.document.frmSearch.selToriToMonth.value;
	jDate += parent.fraKensaku.document.frmSearch.selToriToDay.value;

	//日付が入力された場合は入力ﾁｪｯｸ
	if (jDate){
	<% csChkDate "parent.fraKensaku.document.frmSearch.selToriToYear", _
			     "parent.fraKensaku.document.frmSearch.selToriToMonth", _
			     "parent.fraKensaku.document.frmSearch.selToriToDay" %>
	};
	
//	document.kensakuimg.disabled=true;
//	document.kensakuimg.src="../images/kensakukaishi_disable.gif";
	return true;
}

//検索画面の値を取得
function csjSend_Value()
{
	//引継業者CD
	document.frmKensaku.hidGyoshaCd.value=parent.fraKensaku.document.frmSearch.hidGyoshaCd.value;
	
	//表示件数
	document.frmKensaku.hidSrchKensu.value=parent.fraKensaku.document.frmSearch.selHyoujiKensuList.value;
	//業者食材CD(From)
	document.frmKensaku.hidSrchShokuCdFrom.value=parent.fraKensaku.document.frmSearch.txtSyokuzaiCodeFrom.value;
	//業者食材CD(To)
	document.frmKensaku.hidSrchShokuCdTo.value=parent.fraKensaku.document.frmSearch.txtSyokuzaiCodeTo.value;
	//業者食材名称
	document.frmKensaku.hidSrchShokuNm.value=parent.fraKensaku.document.frmSearch.txtSyokuzaiName.value;
	//取扱日
	document.frmKensaku.hidSrchYear.value=parent.fraKensaku.document.frmSearch.selToriToYear.value;
	document.frmKensaku.hidSrchMonth.value=parent.fraKensaku.document.frmSearch.selToriToMonth.value;
	document.frmKensaku.hidSrchDay.value=parent.fraKensaku.document.frmSearch.selToriToDay.value;
	//業者企業食材設定
	document.frmKensaku.hidSrchSettei.value=parent.fraKensaku.document.frmSearch.hidSetteiKbn.value;
	return true;
}

-->
</script>
</head>

<body>
	<!--コマンドボタン-->
	<table  width="100%" align="center" height="100%" border="0" cellspacing="0" cellpadding="0">
		<tr align="center"><td>
			<table  width="110px" align="center" border="0" cellspacing="0" cellpadding="0">
				<tr>
					<!--検索ボタン(使用可)-->
					<td nowrap align="center">
						<a href="#" target="_self" onMouseOver="asjkensakuimg1()" onMouseOut="asjkensakuimg2()">
						<img src="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
							onclick="if(csjKensaku_Chk()){frmKensaku.submit();}" border="0" width="90" height="18">
						</a>
					</td>
				</tr>
				<tr>
					<!--新規登録ボタン(使用可)-->
					<td nowrap align="center">
						<a href="#" target="_self" onMouseOver="asjShinkiimg1()" onMouseOut="asjShinkiimg2()">
						<img src="../images/touroku.gif" name="shinkiimg" alt="新規登録"
							onclick="csjCloseSubwin_Input();asjOpenSubWindow('default_input.asp','<%=Session("wk_ComCD")%>','','<%=G_CON_SHINKI%>');" border="0" width="90" height="18">
						</a>
					</td>
				</tr>
				<tr>
				    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
					<td nowrap align="center">
						<a href="#" target="_self" onMouseOver="asjmenuimg1()" onMouseOut="asjmenuimg2()">
						<img src="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る"  
						onclick="if(csjAskEnd()){frmMenu.submit();}" border="0" width="90" height="18">
						</a>
					</td>
				</tr>
				<tr>
				    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
					<td nowrap align="center">
						<a href="#" target="_self" onMouseOver="asjtopimg1()" onMouseOut="asjtopimg2()">
						<img src="../images/top.gif" name="topimg" alt="topに戻る"  
						onclick="if(csjAskEnd()){frmLogin.submit();}" border="0" width="90" height="18">
						</a>
					</td>
				</tr>
			</table>
		</td></tr>
	</table>

	<!--検索ボタン押下時にvalueを設定-->
	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai">
		<input type="hidden" name="hidGyoshaCd">				<%'業者CD%>
		<!--検索項目-->
		<input type="hidden" name="hidSrchKensu">				<%'表示件数%>
	    <input type="hidden" name="hidSrchShokuCdFrom">			<%'業者食材ｺｰﾄﾞFrom%>
	    <input type="hidden" name="hidSrchShokuCdTo">			<%'業者食材ｺｰﾄﾞTo%>
	    <input type="hidden" name="hidSrchShokuNm">				<%'業者食材名称%>
	    <input type="hidden" name="hidSrchYear">				<%'取扱日(年)%>
	    <input type="hidden" name="hidSrchMonth">				<%'取扱日(月)%>
	    <input type="hidden" name="hidSrchDay">					<%'取扱日(日)%>
		<input type="hidden" name="hidSrchSettei">				<%'業者企業食材設定%>
		<!--検索ﾃﾞｰﾀ取得用変数-->
		<input type="hidden" name="hidKensakuHoukou"value="0">	<%'検索方向%>
		<input type="hidden" name="hidRcdNumber"	value="0">	<%'検索開始ﾚｺｰﾄﾞ位置%>
	</form>

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>

	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>

</body>
</html>
