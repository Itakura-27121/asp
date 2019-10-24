<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../portal/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../food/common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 一覧検索画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/08/28 Rev 9.8.27 新規作成  by M.Iiduka
'*  更新履歴      : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'************************************************************************
Dim agStrSessionId         'SessionId
Dim agStrCreateDate        '作成日時
Dim agStrTourokutaishou    '投稿対象(20:利用者選択、30:企業選択、40:ﾒﾆｭｰ選択、50:ﾕｰｻﾞ選択)
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../<% = PORTAL_STYLESHEET %>">
</head>

<%

	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	if not cfPortalSessionChk then exit sub
	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(pop/kensaku.asp):データベース接続エラー " &  err.Description, "Error",Request("hidProc"))
		call asErrorHTML(99)
		exit sub
	end if

	'Request変数セット
	agStrSessionId = Request("hidSessionId")
	agStrCreateDate = Request("hidCreateDate")
	agStrTourokutaishou = Request("hidToukoutaishou")

	'検索画面表示
	call asHTML()

End Sub
%>
<%
Sub asHTML()
'************************************************************************
'*  関数名　　: asHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/28 Rev 9.8.27 新規作成  by M.Iiduka
'*  更新履歴  : 2011/01/26 Rev 11.1.26 form onsubmit時に入力ﾁｪｯｸを追加　by 神田
'************************************************************************
Dim aplngCnt
Dim xIdx
Dim xToukouTaishou
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function afAskEnd()
{
	//プログラム終了確認
	if(frmKensaku.hidChangeFlg.value!=0){
		if (confirm("変更内容が設定されていません。中止してよろしいですか？")==true) {
			return true;
		}else{
			return false;
		}
	}else{
		if(frmKensaku.hidSetteiFlg.value==0){
			if (confirm("投稿先選択が設定されていません。中止してよろしいですか？")==true) {
				return true;
			}else{
				return false;
			}
		}	
	}
	return true;	
}
//設定内容クリア
function afSetteiClear()
{
	frmKensaku.hidChangeFlg.value=0; //変更ﾌﾗｸﾞクリア
	frmKensaku.hidSetteiFlg.value=0; //設定有無ﾌﾗｸﾞクリア
}

//検索時入力チェック
function afChkKigyo()
{
	if(frmKensaku.chkGaishoku.value==0 && frmKensaku.chkTorihikisaki.value==0
		&& frmKensaku.chkMaker.value==0){
		alert("検索対象を選択してください");
		return false;
	}
	//キーワードSQLチェック
	<% csChkSQL "document.frmKensaku.txtKeyword" %>
	return true;
}
function afChkMenu()
{
	if(frmKensaku.chkGaishokuHonbu.value==0 && frmKensaku.chkGaishokuTenpo.value==0
		&& frmKensaku.chkTorihikisaki.value==0 && frmKensaku.chkMaker.value==0){
		alert("検索対象を選択してください");
		return false;
	}
	//キーワードSQLチェック
	<% csChkSQL "document.frmKensaku.txtKeyword" %>
	return true;
}
function afChkUser()
{  
	if(frmKensaku.chkGaishokuHonbu.value==0 && frmKensaku.chkGaishokuTenpo.value==0
		&& frmKensaku.chkTorihikisakiEigyo.value==0 && frmKensaku.chkTorihikisaki.value==0 && frmKensaku.chkMaker.value==0){
		alert("検索対象を選択してください");
		return false;
	}
	if(frmKensaku.chkKeyGaishoku.value==0 && frmKensaku.chkKeyTenpo.value==0
		&& frmKensaku.chkKeyUser.value==0 && frmKensaku.txtKeyword.value!=''){
		alert("キーワード入力時は、キーワード検索対象を選択してください");
		return false;
	}
	//キーワードSQLチェック
	<% csChkSQL "document.frmKensaku.txtKeyword" %>
	return true;
}

//登録処理
function afTouroku()
{
	//1件以上の設定要
	if (parent.fraMeisai.frmMeisai.hidSetteiCnt.value==0){
		alert("投稿先を選択してください");
		return false;
	}
	
	frmKensaku.hidPhase.value=1;
	frmKensaku.hidRiyouKbn.value=parent.fraMeisai.frmMeisai.hidRiyouKbn.value;
	frmKensaku.hidKigyoKbn.value=parent.fraMeisai.frmMeisai.hidKigyoKbn.value;
	frmKensaku.hidUserId.value=parent.fraMeisai.frmMeisai.hidUserId.value;
	frmKensaku.hidKigyoCd.value=parent.fraMeisai.frmMeisai.hidKigyoCd.value;
	frmKensaku.hidTenpoCd.value=parent.fraMeisai.frmMeisai.hidTenpoCd.value;
	frmKensaku.hidMenuId.value=parent.fraMeisai.frmMeisai.hidMenuId.value;
	frmKensaku.submit();
}

//入力ﾁｪｯｸ関数まとめ  add Rev 11.1.26
function csjChkTogether(){

<%If CStr(agStrTourokutaishou) = "2" Then%>
	return true;
<%Else%>

	afSetteiClear();
	<%Select Case CStr(agStrTourokutaishou)%>
	<%Case "3" '企業選択%>
		if(afChkKigyo()){

	<%Case "4" 'ﾒﾆｭｰ選択%>
		if(afChkMenu()){

	<%Case "5" 'ﾕｰｻﾞ選択%>
		if(afChkUser()){

	<%End Select%>

			frmKensaku.hidPhase.value=2;
			return true;
		}else{
			return false;
		}
<%End If%>
}

//-->
</script>

<body onload="frmKensaku.submit();" style="margin:0px;">
<form action="meisai.asp" method="post" name="frmKensaku" target="fraMeisai" onsubmit="return csjChkTogether();">
<%
select case CStr(agStrTourokutaishou)
case "2"
	xToukouTaishou = "「利用区分選択」"
case "3"
	xToukouTaishou = "「企業選択」"
case "4"
	xToukouTaishou = "「メニュー選択」"
case "5"
	xToukouTaishou = "「ユーザ選択」"
end select
%>
<table cellspacing="0" cellpadding="0" border="0" width="880px">
	<tr><td>&nbsp;</td></tr>
	<tr><td>
		<table width="880px" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td align="left">
					&nbsp;■投稿先を選択してください。
					&nbsp;<font color="red">投稿対象：<%=xToukouTaishou%></font>
				</td>
				<td align="right">
					<img src="../../image/button/settei.gif" WIDTH="85" HEIGHT="27" name=btnSettei
					onclick="afTouroku();" style="cursor:pointer;">
					<img src="../../image/button/close.gif" WIDTH="85" HEIGHT="27" name=btnClose
					onclick="if(afAskEnd()){top.window.close();}" style="cursor:pointer;">
				</td>
			</tr>
		</table>
	</td></tr>
<%
select case CStr(agStrTourokutaishou)
case "3" '企業選択
%>
	<tr><td>
		<table width="880px" border="0" cellspacing="0" cellpadding="0">
		<td align="left">
			&nbsp;検索対象：
			<input type="checkbox" name="chkGaishoku" value="1" checked
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">外食企業
			<input type="checkbox" name="chkTorihikisaki" value="1" checked
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">取引先
			<input type="checkbox" name="chkMaker" value="1" checked
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">メーカー
		</td>
		</table>
	</td></tr>
	<tr><td>
		<table width="880px" border="0" cellspacing="0" cellpadding="0">
		<td colspan="2">&nbsp;</td>
	</tr>
	<tr>
		<td align="left">
			&nbsp;キーワード(外食企業/取引先/メーカー名称)：
		</td>
		</table>
	</td></tr>
	<tr><td>
		<table width="880px" border="0" cellspacing="0" cellpadding="0">
		<td align="left">
			&nbsp;&nbsp;&nbsp;<input type="text" name="txtKeyword" value="" size="60">
			<input type="radio" name="rdoAndOr" value="0" onclick="frmKensaku.rdoAndOr.value=this.value;">AND
			<input type="radio" name="rdoAndOr" value="1" checked onclick="frmKensaku.rdoAndOr.value=this.value;">OR
		</td>
		<td align="right">
			<img src="../../image/button/kensaku.gif" WIDTH="85" HEIGHT="27" name=btnKensaku style="cursor:pointer;"
			onclick="afSetteiClear();if(afChkKigyo()){frmKensaku.hidPhase.value=2;frmKensaku.submit();}">
		</td>
		</table>
	</td></tr>
<%
case "4" 'ﾒﾆｭｰ選択
%>
	<tr><td>
		<table width="880px" border="0" cellspacing="0" cellpadding="0">
		<td align="left">
			&nbsp;検索対象：
			<input type="checkbox" name="chkGaishokuHonbu" value="1" checked
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">外食企業本部ﾒﾆｭｰ
			<input type="checkbox" name="chkGaishokuTenpo" value="1" checked
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">外食企業店舗ﾒﾆｭｰ
			<input type="checkbox" name="chkTorihikisaki" value="1" checked
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">取引先ﾒﾆｭｰ
			<input type="checkbox" name="chkMaker" value="1" checked
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">ﾒｰｶｰﾒﾆｭｰ
		</td>
		</table>
	</td></tr>
	<tr><td>&nbsp;
	</td></tr>
	<tr><td>
		<table width="880px" border="0" cellspacing="0" cellpadding="0">
		<td align="left">
			&nbsp;キーワード：
			<input type="text" name="txtKeyword" value="" size="60">
			<input type="radio" name="rdoAndOr" value="0" onclick="frmKensaku.rdoAndOr.value=this.value;">AND
			<input type="radio" name="rdoAndOr" value="1" checked onclick="frmKensaku.rdoAndOr.value=this.value;">OR
		</td>
		<td align="right">
			<img src="../../image/button/kensaku.gif" WIDTH="85" HEIGHT="27" name=btnKensaku style="cursor:pointer;"
			onclick="afSetteiClear();if(afChkMenu()){frmKensaku.hidPhase.value=2;frmKensaku.submit();}">
		</td>
		</table>
	</td></tr>
<%
case "5" 'ﾕｰｻﾞ選択
%>
	<tr><td>
		<table width="880px" border="0" cellspacing="0" cellpadding="0">
		<td align="left">
			&nbsp;検索対象：
			<input type="checkbox" name="chkGaishokuHonbu" value="1" checked
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">外食企業本部ﾕｰｻﾞ
			<input type="checkbox" name="chkGaishokuTenpo" value="1" checked
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">外食企業店舗ﾕｰｻﾞ
			<input type="checkbox" name="chkTorihikisaki" value="1" checked
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">取引先ﾕｰｻﾞ
			<input type="checkbox" name="chkTorihikisakiEigyo" value="1" checked
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">取引先営業所ﾕｰｻﾞ
			<input type="checkbox" name="chkMaker" value="1" checked
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">ﾒｰｶｰﾕｰｻﾞ
		</td>
		</table>
	</td></tr>
	<tr><td>&nbsp;
	</td></tr>
	<tr><td>
		<table width="880px" border="0" cellspacing="0" cellpadding="0">
		<td align="left">
			&nbsp;キーワード：
			<input type="text" name="txtKeyword" value="" size="60">
			<input type="radio" name="rdoAndOr" value="0" onclick="frmKensaku.rdoAndOr.value=this.value;">AND
			<input type="radio" name="rdoAndOr" value="1" checked onclick="frmKensaku.rdoAndOr.value=this.value;">OR
		</td>
		</table>
	</td></tr>
	<tr><td>
		<table width="880px" border="0" cellspacing="0" cellpadding="0">
		<td align="left">
			&nbsp;
			<input type="checkbox" name="chkKeyGaishoku" value="0"
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">外食企業/取引先/ﾒｰｶｰ名称
			<input type="checkbox" name="chkKeyTenpo" value="0"
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">店舗/営業所名称
			<input type="checkbox" name="chkKeyUser" value="0"
			onclick="if(this.checked==true){this.value=1}else{this.value=0}">ﾕｰｻﾞID/ﾕｰｻﾞ名
		</td>
		<td align="right">
			<img src="../../image/button/kensaku.gif" WIDTH="85" HEIGHT="27" name=btnKensaku style="cursor:pointer;"
			onclick="afSetteiClear();if(afChkUser()){frmKensaku.hidPhase.value=2;frmKensaku.submit();}">
		</td>
		</table>
	</td></tr>
<%
end select
%>
	<!--hidden-->
	<input type="hidden" name="hidSessionId" value=<%=agStrSessionId%>>
	<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
	<input type="hidden" name="hidToukoutaishou" value=<%=agStrTourokutaishou%>>
	<input type="hidden" name="hidPhase" value=0>
	<input type="hidden" name="hidChangeFlg" value=0> <%'変更ﾌﾗｸﾞ(1：変更あり)%>
	<input type="hidden" name="hidSetteiFlg" value=0> <%'設定件数%>
	<input type="hidden" name="hidRiyouKbn" value=""> <%'利用者選択時%>
	<input type="hidden" name="hidKigyoKbn" value=""> <%'企業選択時%>
	<input type="hidden" name="hidMenuId" value="">   <%'ﾒﾆｭｰ選択時%>
	<input type="hidden" name="hidUserId" value="">   <%'ﾕｰｻﾞ選択時%>
	<input type="hidden" name="hidKigyoCd" value="">  <%'企業選択時/ﾕｰｻﾞ選択時%>
	<input type="hidden" name="hidTenpoCd" value="">  <%'ﾕｰｻﾞ選択時%>
	<input type="hidden" name="hidShokiFlg" value=0> <%'初期ﾌﾗｸﾞ(0:検索済み)%>
	
	<input type="hidden" name="hidProc" value=<%=Request("hidProc")%>>
</table>
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();">
	</body>
<%
End Sub
%>