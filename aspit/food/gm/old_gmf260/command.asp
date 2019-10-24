<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  更新履歴　　　: 2001/11/27 Ver 002 複写登録ボタン追加  by 宮城
'*  更新履歴　　　: 2001/12/12 Ver 003 店舗起動時複写登録不可  by 宮城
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function imgKensaku1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function imgKensaku2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
}
function imgSentaku1()
{
document.imgSentaku.src="images/sentakunomihyoji_on.gif";
}
function imgSentaku2()
{
document.imgSentaku.src="images/sentakunomihyoji.gif";
}
function imgMisentaku1()
{
document.imgMisentaku.src="images/misentakunomihyoji_on.gif";
}
function imgMisentaku2()
{
document.imgMisentaku.src="images/misentakunomihyoji.gif";
}
function imgKoushin1()
{
document.imgKoushin.src="../images/koushin_on.gif";
}
function imgKoushin2()
{
document.imgKoushin.src="../images/koushin.gif";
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
function imgFukusya1()
{
document.imgFukusya.src="../images/fukusya_on.gif";
}
function imgFukusya2()
{
document.imgFukusya.src="../images/fukusya.gif";
}
function afAskEnd()
{

	//プログラム終了確認
	<% csAskEnd "オーダブックマスタ" %>
	return true;
}


function afFrmInfo(xFlg)
{

	//選択日付の妥当性チェック  2001/11/19 追加 
	if(parent.fraKensaku.afTaisyobiChk()){}else{return false;}
	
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
			
			parent.fraKensaku.document.frmKensaku.hidUpFlg.value = 0;
			parent.fraKensaku.document.frmKensaku.hidPhase.value = xFlg;

			parent.fraMeisai.document.frmMeisai.hidUpFlg.value=3;
			parent.fraKensaku.document.frmKensaku.action = "meisai.asp";
			parent.fraKensaku.document.frmKensaku.target = "fraMeisai";
			parent.fraMeisai.document.frmMeisai.submit();
			return true;
		}
		
	}
	
	
	parent.fraKensaku.document.frmKensaku.hidUpFlg.value = 0;
	parent.fraKensaku.document.frmKensaku.hidPhase.value = xFlg;
	parent.fraKensaku.document.frmKensaku.action = "meisai.asp";
	parent.fraKensaku.document.frmKensaku.target = "fraMeisai";
	parent.fraKensaku.document.frmKensaku.submit();

}
function afcopy()
{
	
	parent.fraKensaku.document.frmKensaku.action = "copy.asp?hidphase=0";
	parent.fraKensaku.document.frmKensaku.target = "fraCopy";
	parent.fraKensaku.document.frmKensaku.submit();
}

-->
</script>
</head>
<%
Dim agintTenpoKbn
Dim agintError
	
	call main()
	
sub main()
'*****************************************************
'ファイル名　: sub main()
'版数　　　　: 001 
'機能概要　　: メイン処理
'備考　　　　: 
'更新履歴　　: 新規作成		2001/12/11 by みやぎ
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

%>
<body>
<table  height="100%" width="100%">
<tr><td valign=middle ALIGN="center">
<%	'HTML文作成
		%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
		<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="{afFrmInfo(0)}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--選択のみ表示ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgSentaku1()" onMouseOut="imgSentaku2()">
		<img SRC="images/sentakunomihyoji.gif" name="imgSentaku" alt="選択のみ表示" onclick="{afFrmInfo(1);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--未選択のみ表示ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgMisentaku1()" onMouseOut="imgMisentaku2()">
		<img SRC="images/misentakunomihyoji.gif" name="imgMisentaku" alt="未選択のみ表示" onclick="{afFrmInfo(4);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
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
		onclick="if (parent.fraMeisai.afNumChk()){parent.fraMeisai.afUpdateMsg();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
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