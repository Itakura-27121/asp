<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : pop_command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴	　: 2009/06/25 Rev 9.6.25 新規作成(PF2次フェーズ対応) by 土井
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<SCRIPT Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
//検索ボタン
function imgKensaku1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function imgKensaku2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
}
//閉じるボタン
function closeimg1()
{
document.closeimg.src="../images/tojiru_on.gif";
}
function closeimg2()
{
document.closeimg.src="../images/tojiru.gif";
}

//選択業態/店舗チェック
function afSentakuChk()
{
	if (parent.fraKensakuPop.document.frmKensaku.selMeisaiList.value=="") {
		if (parent.fraKensakuPop.document.frmKensaku.hidSetteiTaisyo.value!='2') {
			alert('複写先を選択してください')
			return false;
		}
	} 
	return true;
}

//検索ﾎﾞﾀﾝ押下時処理
function afKensakuJikko(){
	imgKensaku.disabled=true;
	imgKensaku.src="../images/kensakukaishi_disable.gif";
		
	//明細画面の表示
	parent.fraKensakuPop.document.frmKensaku.submit();
	imgKensaku.disabled=false;
	imgKensaku.src="../images/kensakukaishi.gif";
}

//プログラム終了確認
function AskEnd()
{
	<% csAskEnd "販促チラシの複写登録" %>
	return true;
}
-->
</SCRIPT>
</HEAD>

<BODY>
	<TABLE border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<TR><TD>
		<TABLE border="0" cellspacing="0" cellpadding="0" align="center">
			<TR>
				<!--検索ボタン(使用可)-->
				<TD nowrap><A href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
				<IMG src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="if (afSentakuChk()) {afKensakuJikko();}" border="0" WIDTH="90" HEIGHT="18"></A></TD>
			</TR>
			<TR>
				<!--閉じるボタン(使用可)-->
				<TD NOWRAP><A href="#" target="_self" onMouseOver="closeimg1()" onMouseOut="closeimg2()">
				<IMG SRC="../images/tojiru.gif" name="closeimg" alt="閉じる" onclick="if(AskEnd()){parent.window.close();}" border="0" WIDTH="90" HEIGHT="18"></A></TD>
			</TR>
		</TABLE>
	</TD></TR>
	</TABLE>
</BODY>
</HTML>
