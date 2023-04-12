<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : list.asp
'*  版数            : 001
'*  機能概要        : 検索画面（左上）を表示
'*  備考            :
'*  更新履歴        : 2009/04/15 Ver 001 版数を001とする by 田中
'*                  : 2011/05/18 Rev 11.05.18 申請項目追加 by 佐藤
'*                  : 2023/04/11 V2A9-98 食の安心情報サービスリニューアル by 村山
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>メーカーマスタ</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
'グローバル定数定義
'Const TABLE_WIDTH = "240px"
Const TABLE_WIDTH = "250px"

	call csSetCookie

'グローバルRequest変数定義
Dim agPageHoukou		'検索方向
Dim agintHyoujiKensu	'表示件数
Dim aglngLoginCdFrom	'検索条件：ログインコードFrom
Dim aglngLoginCdTo		'検索条件：ログインコードTo
Dim aglngMakerCdFrom	'検索条件：メーカーコードFrom
Dim aglngMakerCdTo		'検索条件：メーカーコードTo
Dim agstrName			'検索条件：名称
Dim agintHyoujiCd    	'検索条件：表示コード
Dim agRcdNumber			'レコードナンバー
Dim agstrShinsei     	'変更申請
	
'グローバル変数定義
Dim agResultTbl()	'検索結果格納配列(OUT)
Dim agRcdCount		'検索結果レコード数(OUT)
Dim agResultValue	'検索結果戻り値
	
	Call asMain()
	
Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'************************************************************************
Dim xSql			'SQL文
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Request変数取得
	agPageHoukou = Request("hidKensakuHoukou")
	agintHyoujiKensu = Request("selHyoujiKensuList")
	'表示コード
	agintHyoujiCd = Request("radHyoujiCd")
	
	If Not(IsNumeric(agintHyoujiKensu)) or agintHyoujiKensu < 5 Then
		agintHyoujiKensu = 5
	Else
		agintHyoujiKensu = CInt(agintHyoujiKensu)
	End If
	If Err.Number <> 0 Then
		Call asDisplayMsg(Err.Number)
		Exit Sub
	End If
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．再検索時、検索画面表示
	If agPageHoukou = "" Then
		Call asMakeKensakuHTML
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．CD、名称検索
	'Request変数取得（検索条件）
	
	
	'検索範囲設定
	if Request("txtName")="" then
		agstrName = ""
	else
		agstrName = Request("txtName")
	end if
	
	if Request("txtLoginFrom")="" then
		aglngLoginCdFrom = 0
	else
		aglngLoginCdFrom = Request("txtLoginFrom")
	end if
	if Request("txtLoginTo")="" then
		aglngLoginCdTo = 99999999
	else
		aglngLoginCdTo = Request("txtLoginTo")
	end if
	
	if Request("txtMakerFrom")="" then
		aglngMakerCdFrom = 0
	else
		aglngMakerCdFrom = Request("txtMakerFrom")
	end if
	if Request("txtMakerTo")="" then
		aglngMakerCdTo = 9999999999
	else
		aglngMakerCdTo = Request("txtMakerTo")
	end if
	
	'申請中のみ
	if Request("chkShinsei")="" then
		agstrShinsei = ""
	else
		agstrShinsei = Request("chkShinsei")
	end if	
	
	
	
	'SQL文
'	select case agintHyoujiCd
'	case "0"
'		xSql = "select ASPITﾒｰｶｰCD,ﾒｰｶｰ名称"
'	case "1"
'		xSql = "select ﾒｰｶｰCD,ﾒｰｶｰ名称"
'	end select

'	xSql = xSql & " from M_ﾒｰｶｰ where ASPITﾒｰｶｰCD >= " & aglngLoginCdFrom & " and ASPITﾒｰｶｰCD <= " & aglngLoginCdTo
'	xSql = xSql & " and CONVERT(numeric,ﾒｰｶｰCD) >= " & aglngMakerCdFrom & " and convert(numeric,ﾒｰｶｰCD) <= " & aglngMakerCdTo
	

	if (agintHyoujiCd = "1") then
		xSql = "select M_ﾒｰｶｰ.ﾒｰｶｰCD,M_ﾒｰｶｰ.ﾒｰｶｰ名称 "
	else
		xSql = "select M_ﾒｰｶｰ.ASPITﾒｰｶｰCD,M_ﾒｰｶｰ.ﾒｰｶｰ名称 "
	end if
	
	
	xSql = xSql & ",case when M_ﾒｰｶｰ_申請.ASPITﾒｰｶｰCD is not null then '有' else '　' end as 申請 "

	xSql = xSql & " from M_ﾒｰｶｰ "
	xSql = xSql & " left join M_ﾒｰｶｰ_申請 "
	xSql = xSql & " on M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = M_ﾒｰｶｰ_申請.ASPITﾒｰｶｰCD and M_ﾒｰｶｰ_申請.反映済フラグ = '0' "
	
	xSql = xSql & " where M_ﾒｰｶｰ.ASPITﾒｰｶｰCD >= " & aglngLoginCdFrom & " and M_ﾒｰｶｰ.ASPITﾒｰｶｰCD <= " & aglngLoginCdTo
	xSql = xSql & " and CONVERT(numeric,M_ﾒｰｶｰ.ﾒｰｶｰCD) >= " & aglngMakerCdFrom & " and convert(numeric,M_ﾒｰｶｰ.ﾒｰｶｰCD) <= " & aglngMakerCdTo
	
	if agstrName <> "" then
		xSql = xSql & " and M_ﾒｰｶｰ.ﾒｰｶｰ名称 like '%" & agstrName & "%' "
	end if
	
	if agstrShinsei <> "" then
		xSql = xSql & " and M_ﾒｰｶｰ_申請.ASPITﾒｰｶｰCD is not null "
	end if	
	

	if (agintHyoujiCd = "1") then
		xSql = xSql & " order by convert(numeric,M_ﾒｰｶｰ.ﾒｰｶｰCD)"
	else
		xSql = xSql & " order by M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"
	end if
	
	
	'検索開始レコード位置設定
	agRcdNumber = Request("hidRcdNumber")
	'検索データの取得
	agResultValue = cfMkSearchTbl(xSql, agPageHoukou, agintHyoujiKensu, agRcdNumber, agRcdCount, agResultTbl, True)
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．画面出力
	Select Case agResultValue
	Case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfg20")
		Call asDisplayMsg(99)
	Case SQL_DATA_NONE
	'データ無し処理
		Call asDisplayMsg(1)
	Case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		Call asDisplayMsg(2)
	Case Else
	'HTML文作成
		Call asMakeHTML
	End Select
	
End Sub


Sub asMakeKensakuHTML
'************************************************************************
'*  関数名      : Sub asMakeKensakuHTML()
'*  版数        : 001
'*  機能概要    : 検索画面HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'*  更新履歴    : 2011/05/18 Rev 11.05.18 申請項目追加 by 佐藤
'************************************************************************
Dim xIdx				'一時INDEX
%>
<script Language="JavaScript">
<!--
//初期化処理
function afInitialize()
{
	document.frmSearch.txtLoginFrom.focus();
}
//検索内容のチェック
function afChkSearch()
{	
	//全角から半角へ変更(LoginFrom)
	<% csToHankaku "document.frmSearch.txtLoginFrom" %>
	//数値チェック(LoginFrom)
	<% csIsCode "document.frmSearch.txtLoginFrom" %>
	//桁数チェック
	<% csChkLength "document.frmSearch.txtLoginFrom","8" %>
	//全角から半角へ変更(LoginTo)
	<% csToHankaku "document.frmSearch.txtLoginTo" %>
	//数値チェック(LoginTo)
	<% csIsCode "document.frmSearch.txtLoginTo" %>
	//桁数チェック
	<% csChkLength "document.frmSearch.txtLoginTo","8" %>
	//大小比較チェック(Login)
	<% csNumcompare "document.frmSearch.txtLoginFrom","document.frmSearch.txtLoginTo" %>
	
	//全角から半角へ変更(MakerFrom)
	<% csToHankaku "document.frmSearch.txtMakerFrom" %>
	//数値チェック(MakerFrom)
	<% csIsCode "document.frmSearch.txtMakerFrom" %>
	//桁数チェック
	<% csChkLength "document.frmSearch.txtMakerFrom","10" %>
	//全角から半角へ変更(MakerTo)
	<% csToHankaku "document.frmSearch.txtMakerTo" %>
	//数値チェック(MakerTo)
	<% csIsCode "document.frmSearch.txtMakerTo" %>
	//桁数チェック
	<% csChkLength "document.frmSearch.txtMakerTo","10" %>
	//大小比較チェック(Maker)
	<% csNumcompare "document.frmSearch.txtMakerFrom","document.frmSearch.txtMakerTo" %>
	
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtName" %>
	//桁数チェック
	<% csChkLength "document.frmSearch.txtName","40" %>
	return true;
}
//表示件数セット
function asSetCookieKensu(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
//表示コードセット
function asSetCookieCd(apintHyoujiCd)
{
	parent.fraCommand.document.frmKensaku.radHyoujiCd.value=apintHyoujiCd;
	csSetCookie("DefaultHyoujiCd",apintHyoujiCd);
}
//検索処理
function afKensaku()
{
	if (afChkSearch()) {
		asSetCookieKensu(frmSearch.selHyoujiKensuList.value);
		asSetCookieCd(frmSearch.hidHyoujiCd.value);
		frmSearch.submit();
	}
}
-->
</script>
<body onload="afInitialize()">
	<center>
	<form name="frmSearch" method="post" action="list.asp" target="fraList" onsubmit="return false">
	<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup BGCOLOR="<% =MASTER_TABLE_TITLE %>" ALIGN="left" WIDTH="65px"></colgroup>
	<colgroup BGCOLOR="<% =MASTER_TABLE_FIELD %>" ALIGN="left"></colgroup>
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>" height="25px">
		<td colspan="2" ALIGN="center">
			<font color="white">検索条件</font>
		</td>
	</tr>
	<tr height="25px">
		<td NOWRAP>
			<font color="white">表示件数</font>
		</td>
		<td>
			<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
<%
	For xIdx = 5 To 25 Step 5
		Response.Write vbTab & vbTab & vbTab & vbTab
		If xIdx = agintHyoujiKensu Then
			Response.Write "<option value=""" & xIdx & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>			</select>件
		</td>
		</td>
	</tr>
	<tr height="25px">
		<td nowrap><font color="white">ﾛｸﾞｲﾝｺｰﾄﾞ</font></td>
		<td nowrap>
			<input type="text" name="txtLoginFrom" style="HEIGHT: 22px; WIDTH: 70px" maxlength="8" style="text-align:right">
			～
			<input type="text" name="txtLoginTo" style="HEIGHT: 22px; WIDTH: 70px" maxlength="8" style="text-align:right">
		</td>
	</tr>
	<tr>
		<td nowrap><font color="white">ﾒｰｶｰｺｰﾄﾞ</font></td>
		<td nowrap>
			<input type="text" name="txtMakerFrom" style="HEIGHT: 22px; WIDTH: 70px" maxlength="10" style="text-align:right">
			～
			<input type="text" name="txtMakerTo" style="HEIGHT: 22px; WIDTH: 70px" maxlength="10" style="text-align:right">
		</td>
	</tr>
	<tr>
		<td nowrap><font color="white">名称</font></td>
		<td nowrap>
			＊<input type="text" name="txtName" style="HEIGHT: 22px; WIDTH: 140px">＊
		</td>
	</tr>
	<TR height="20px">
		<td nowrap><font color="white">表示ｺｰﾄﾞ</font></td>
		<td nowrap>
		<% 
			if agintHyoujiCd = "1" then
		%>
			<input type="hidden" name="hidHyoujiCd" value="1">
			<input type="radio" name="radHyoujiCd" value="0" onclick="hidHyoujiCd.value=this.value">ﾛｸﾞｲﾝｺｰﾄﾞ
			<input type="radio" name="radHyoujiCd" value="1" checked  onclick="hidHyoujiCd.value=this.value">ﾒｰｶｰｺｰﾄﾞ
		
		
		<%
			else
		%>
			<input type="hidden" name="hidHyoujiCd" value="0">
			<input type="radio" name="radHyoujiCd" value="0" checked  onclick="hidHyoujiCd.value=this.value">ﾛｸﾞｲﾝｺｰﾄﾞ
			<input type="radio" name="radHyoujiCd" value="1" onclick="hidHyoujiCd.value=this.value">ﾒｰｶｰｺｰﾄﾞ
		
		<%
		end if
		%>
		</td>
	</tr>
	<tr>
		<td nowrap><font color="white">変更申請</font></td>
		<td nowrap>
			<input type="checkbox" name="chkShinsei" value="1">申請中のみ
		</td>
	</tr>		
	</table>
	<INPUT type="hidden" name="hidKensakuHoukou" value="0">
	<INPUT type="hidden" name="hidRcdNumber" value="0">
	<P>
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" id="btnKensaku" name="btnKensaku" onclick="afKensaku()">
	<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="btnReset" name="btnReset">
	</form>
	</center>
</body>
</html>
<%
End Sub

function afIIf(expr, truepart, falsepart)
'************************************************************************
'*  関数名      : afIIf()
'*  版数        : 001
'*  機能概要    : いわゆるIIf関数のようなもの
'*  引数        : expr:評価式
'*              : truepart:expr=Trueの場合の値
'*              : falsepart:expr=Falseの場合の値
'*  戻り値      : truepart or falsepart
'*  備考        :
'************************************************************************
	if expr = True then
		afIIf = truepart
	else
		afIIf = falsepart
	end if
end function

Sub asMakeHTML
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  版数        : 001
'*  機能概要    : HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'*  更新履歴    : 2011/05/18 Rev 11.05.18 申請項目追加 by 佐藤
'************************************************************************
Dim xPage			'現在ページ
Dim xPageMax		'総ページ数
Dim xIdx			'一時INDEX
Dim xTempURL		'一時文字列
	
	' 現在ページ
	xPage = agRcdNumber/CInt(agintHyoujiKensu)+1
	' 総ページ数
	xPageMax = (agRcdCount + agintHyoujiKensu - 1) \ agintHyoujiKensu
%>
<script Language="JavaScript">
<!--
//明細表示用
function showMeisai(apintMakerCd,apintHyoujiCd)
{

	if (apintHyoujiCd==0){
		frmMeisai.txtAspitMakerCd.value = apintMakerCd;
	}else{
		frmMeisai.txtMakerCd.value = apintMakerCd;
	}
	frmMeisai.submit();
}
//前のデータ
function movePrev() {
	frmPageMove.hidKensakuHoukou.value=2;
	frmPageMove.submit();
}
//次のデータ
function moveNext() {
	frmPageMove.hidKensakuHoukou.value=1;
	frmPageMove.submit();
}
//指定ページへ
function movePage(targetPage) {
	frmPageMove.hidKensakuHoukou.value=1;
	frmPageMove.hidRcdNumber.value=<% =agintHyoujiKensu %> * (targetPage - 2);
	frmPageMove.submit();
}
-->
</script>
<body>
	<center>
<%
	If agResultValue <> BUTTON_NONE Then
%>	<!-- ページ遷移 -->
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP height="27px" align="center" valign="top">
			<input type="button" value="前のデータ" name="button1"
			 onclick="movePrev();" <% = afIIf(agResultValue=BUTTON_NEXT,"disabled","") %>>
		</td>
		<td NOWRAP height="27px" align="center" valign="top">
			<input type="button" value="次のデータ" name="button1"
			 onclick="moveNext();" <% = afIIf(agResultValue=BUTTON_BACK,"disabled","") %>>
		</td>
	</tr>
	</table>
<%
	End If
%>	<!-- 件数 -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center">
			<font color="white">
				件数：<strong><% = agRcdCount %></strong>件（
				<select size="1" name="selPage" onchange="movePage(this.value);">
<%
	For xIdx = 1 To xPageMax
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If xIdx = xPage Then
			Response.Write "<option value=""" & xIdx & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>				</select> / <% = xPageMax %>ページ）
			</font>
		</td>
	</tr>
	</table>
	<!-- リスト -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="right" WIDTH="60px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="left" width="160px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="center" WIDTH="30px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td width="60px" ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font>
		</td>
		<td width="160px" ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">名称</font>
		</td>
		<td width="30px" ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">申請</font>
		</td>	
	</tr>
<%
	For xIdx = 0 To UBound(agResultTbl,2)
		xTempURL = "javascript:showMeisai(" & agResultTbl(0,xIdx) & "," & agintHyoujiCd & ");"
%>	<tr>
		<td>
			<a href="<% =xTempURL %>"><% =agResultTbl(0,xIdx) %></a>
		</td>
		<td>
			<a href="<% =xTempURL %>"><% =agResultTbl(1,xIdx) %></a>
		</td>
		<td>
			<font color="red"><% =agResultTbl(2,xIdx) %></font>
		</td>	

	</tr>
<%
	Next
%>	</table>
	<!--ページ遷移ボタン用フォーム-->
	<form name="frmPageMove" method="post" action="list.asp" target="fraList" onsubmit="return false">
		<input type="hidden" name="selHyoujiKensuList" value="<% =agintHyoujiKensu %>">
		<input type="hidden" name="txtLoginFrom" value="<% = aglngLoginCdFrom %>">
		<input type="hidden" name="txtLoginTo" value="<% = aglngLoginCdTo %>">
		<input type="hidden" name="txtMakerFrom" value="<% = aglngMakerCdFrom %>">
		<input type="hidden" name="txtMakerTo" value="<% = aglngMakerCdTo %>">
		<input type="hidden" name="txtName" value="<% =agstrName %>">
		<input type="hidden" name="hidRcdNumber" value="<% =agRcdNumber %>">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="radHyoujiCd" value="<% = agintHyoujiCd %>">
		<input type="hidden" name="chkShinsei" value="<% = agstrShinsei %>">
		
	</form>
	<!--明細画面遷移用フォーム-->
	<form name="frmMeisai" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="txtAspitMakerCd">  
		<input type="hidden" name="txtMakerCd">  
		<input type="hidden" name="radHyoujiCd" value="<% = agintHyoujiCd %>">

	</form>
	</center>
</body>
</html>
<%
End Sub


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
<body>
	<center>
		<p ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</p>
		<p ALIGN="center">
			<form action="list.asp" method="post" name="frmMeisai" target="fraList">
				<input type="hidden" name="hidKensakuHoukou" value="">
				<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
				<input type="submit" value="検索画面に戻る" id="btnBack" name="btnBack">
			</form>
		</p>
	</center>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End Sub
%>

