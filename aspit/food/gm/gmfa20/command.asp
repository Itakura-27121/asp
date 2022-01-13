<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : command.asp
'*  ?@?\?T?v?@?@?@: ?R?}???h?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/01/17 Ver 001 ?A???d001?A??E?e  by ?a?J
'*  ?X?V???d?@?@?@: 2001/11/27 Ver 002 ?!?E?o?^?{?^???C?A  by ?{?e
'*  ?X?V???d?@?@?@: 2001/12/12 Ver 003 ?X?U?N?R???!?E?o?^?s?A  by ?{?e
'*				  : Rev 11.12.19 食材コード表示追加、終了食材背景グレー表示処理追加 by 田坂
'*				  : Rev 13.5.15 検索条件のクッキー処理追加、業者食材マスタから遷移時のボタン表示対応 by 佐藤
'*				  : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<%Call csSetCookie %>   <!--クッキー保存-->
<script type="text/javascript">
<!--
<%Call csFuncChkSQL %>  //SQL文チェック(シングルクォーテーションは使用不可)

//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function imgKensaku1()
{
    if (afIsEnabled(document.imgKensaku)) {
        document.imgKensaku.src="../images/kensakukaishi_on.gif";
    }
}
function imgKensaku2()
{
    if (afIsEnabled(document.imgKensaku)) {
        document.imgKensaku.src="../images/kensakukaishi.gif";
    }
}
function imgKoushin1()
{
    if (afIsEnabled(document.imgKoushin)) {
        document.imgKoushin.src="../images/koushin_on.gif";
    }
}
function imgKoushin2()
{
    if (afIsEnabled(document.imgKoushin)) {
        document.imgKoushin.src="../images/koushin.gif";
    }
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
function afTojiruimg1()
{
document.imgTojiru.src="../images/tojiru_on.gif";
}
function afTojiruimg2()
{
document.imgTojiru.src="../images/tojiru.gif";
}

function afAskEnd()
{

	//プログラム終了確認
	<% csAskEnd "オーダーブックマスタ(食材指定)" %>
	return true;
}


function afFrmInfo(xFlg)
{
	if (parent.fraKensaku.frmKensaku.hidShokuzaiCd.value==""){
		alert("食材を選択してください");
		return false;
	}
	
	if (parent.fraKensaku.document.frmKensaku.rdoJyouken[0].checked) {
	//業態選択ﾁｪｯｸ
		if (parent.fraKensaku.frmKensaku.selGyotaiList.value==''){
			alert("業態名を選択してください");
			return false;
		}
	}else{
	//店舗選択ﾁｪｯｸ
	
		if (parent.fraKensaku.frmKensaku.selTenpoList.value==''){
			alert("店舗名を選択してください");
			return false;
		}
	}	
	
    //クッキー保存
    //表示件数
    csSetCookie("selKensu",parent.fraKensaku.document.frmKensaku.selKensu.value);
    
    //2013/05/16 add sato
    //検索条件
	if (parent.fraKensaku.document.frmKensaku.rdoJyouken[0].checked) {
		csSetCookie("Jyoken_orderbookMS","1");
	}else{
		csSetCookie("Jyoken_orderbookMS","0");
	}
 
   	
    //SQL文チェック(シングルクォーテーションは使用不可)
    csFuncChkSQL(parent.fraKensaku.document.frmKensaku.txtHachuNM)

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
			
			imgKensaku.setAttribute("disabled", true);
			imgKensaku.src="../images/kensakukaishi_disable.gif";

			parent.fraKensaku.document.frmKensaku.hidUpFlg.value = 0;
			parent.fraKensaku.document.frmKensaku.hidPhase.value = xFlg;

			parent.fraMeisai.document.frmMeisai.hidUpFlg.value=3;
			parent.fraKensaku.document.frmKensaku.action = "meisai.asp";
			parent.fraKensaku.document.frmKensaku.target = "fraMeisai";
			parent.fraMeisai.document.frmMeisai.submit();
			return true;
		}
		
	}

	imgKensaku.setAttribute("disabled", true);
	imgKensaku.src="../images/kensakukaishi_disable.gif";

	parent.fraKensaku.document.frmKensaku.hidUpFlg.value = 0;
	parent.fraKensaku.document.frmKensaku.hidPhase.value = xFlg;
	
	// ---- upd-sta (Rev 9.11.25) by y.ikematsu ----
	// 仕入先ログイン時
	if (<%=Session("wk_ComType")%>	 == "2"){
		parent.fraKensaku.document.frmKensaku.selKigyoList.value = parent.fraKensaku.document.frmKensaku.selKigyoNameList.value;
	}
	// ---- upd-end (Rev 9.11.25) by y.ikematsu ----
	
	parent.fraKensaku.document.frmKensaku.action = "meisai.asp";
	parent.fraKensaku.document.frmKensaku.target = "fraMeisai";
	parent.fraKensaku.document.frmKensaku.submit();
	
}

function asOnClickKensaku()
{
    if (afIsEnabled(document.imgKensaku)) {
        afFrmInfo(0);
    }
}

function asOnClickKoushin()
{
    if (afIsEnabled(document.imgKoushin)) {
        if (parent.fraMeisai.afNumChk()) {
            imgKoushin.setAttribute("disabled", true);
            imgKoushin.src="../images/koushin_disable.gif";
            parent.fraMeisai.afUpdateMsg();
        }
    }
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
'機能概要　　: メイン処理
'備考　　　　: 
'更新履歴　　: 新規作成		2004/01/21 by 井上
'　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
	
Dim flgFromGMF210
	
	flgFromGMF210 = Request("hidFromGMF210")

%>
<body>
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">
<%	'HTML文作成
		%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索ボタン(使用可)-->
		<tr>
            <td align="center" NOWRAP>
		        <a target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
		            <img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="asOnClickKensaku();" border="0" WIDTH="90" HEIGHT="18" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()"style="cursor:hand;">
                </a>
            </td>
		</tr>
<%
		select case Request("hidCommandPhase")
		Case "1"
		'検索結果表示後
%>
		<!--更新ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="command.asp?hidCommandPhase=1&hidFromGMF210=<%=Request("hidFromGMF210")%>" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
		<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="asOnClickKoushin();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>

<%
		case else
		'初期表示	
%>
		<!--更新ボタン(使用不可)-->
		<tr><td align="center" NOWRAP>
		<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt border="0" WIDTH="90" HEIGHT="18"></td>
		</tr>
<%
		end select
%>

<% if (flgFromGMF210 <> "true") then %>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
		<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
		<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		
<% else %>
		<!--閉じるボタン-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="afTojiruimg1()" onMouseOut="afTojiruimg2()">
		<img SRC="../images/tojiru.gif" name="imgTojiru" alt="閉じる" onclick="if (afAskEnd()){parent.window.close();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>

<% end if %>
	
		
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
	<script type="text/javascript">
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