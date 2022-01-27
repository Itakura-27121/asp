<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　: GAR650:通常 , GAR653:ｽｰﾊﾟｰﾊﾞｲｻﾞｰ
'*  更新履歴　	  : 2007/09/12 Rev 7.9.12 新規作成  by 田村
'*　　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'*                : Rev 22.1.25 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by 横尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ｻﾌﾞｳｨﾝﾄﾞｳ閉じる処理
var subWin;
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

//クッキー取得、ラジオボタンセット
function asjGetCookie()
{
	var xrdoHyojiJyuni1 = csGetCookie("RdoHyojiJyuni1");
	if (xrdoHyojiJyuni1==""){xrdoHyojiJyuni1=0};
	frmKensaku.rdoHyojiJyuni1[xrdoHyojiJyuni1].checked = true;
	frmKensaku.hidHyojiJyuni1.value = xrdoHyojiJyuni1
	
	var xrdoHyojiJyuni2 = csGetCookie("RdoHyojiJyuni2");
	if (xrdoHyojiJyuni2==""){xrdoHyojiJyuni2=1};
	frmKensaku.rdoHyojiJyuni2[xrdoHyojiJyuni2].checked = true;	
	frmKensaku.hidHyojiJyuni2.value = xrdoHyojiJyuni2
	
	var xrdoSyukeiKbn = csGetCookie("RdoSyukeiKbn");
	if (xrdoSyukeiKbn==""){xrdoSyukeiKbn=1};
	frmKensaku.rdoSyukeiKbn[xrdoSyukeiKbn].checked = true;
	frmKensaku.hidSyukeiKbn.value = xrdoSyukeiKbn
	
	var xrdoUriageKingaku = csGetCookie("RdoUriageKingaku");
	if (xrdoUriageKingaku==""){xrdoUriageKingaku=1};
	frmKensaku.rdoUriageKingaku[xrdoUriageKingaku].checked = true;
	frmKensaku.hidUriageKingaku.value = xrdoUriageKingaku	
	
	var xrdoZei = csGetCookie("RdoZei");
	if (xrdoZei==""){xrdoZei=0};
	frmKensaku.rdoZei[xrdoZei].checked = true;
	frmKensaku.hidZei.value = xrdoZei	
}
//クッキー保存
function asjSetCookie()
{
	csSetCookie("RdoHyojiJyuni1",frmKensaku.hidHyojiJyuni1.value);
	csSetCookie("RdoHyojiJyuni2",frmKensaku.hidHyojiJyuni2.value);
	csSetCookie("RdoSyukeiKbn",frmKensaku.hidSyukeiKbn.value);
	csSetCookie("RdoUriageKingaku",frmKensaku.hidUriageKingaku.value);
	csSetCookie("RdoZei",frmKensaku.hidZei.value);
}

//売上金額非表示
function UriKinHiHyoji()
{
    frmKensaku.rdoUriageKingaku[0].setAttribute("disabled", true);
    frmKensaku.rdoUriageKingaku[1].setAttribute("disabled", true);
    frmKensaku.rdoZei[0].setAttribute("disabled", true);
    frmKensaku.rdoZei[1].setAttribute("disabled", true);

}
//売上金額表示
function UriKinHyoji()
{
    frmKensaku.rdoUriageKingaku[0].removeAttribute("disabled");
    frmKensaku.rdoUriageKingaku[1].removeAttribute("disabled");
    frmKensaku.rdoZei[0].removeAttribute("disabled");
    frmKensaku.rdoZei[1].removeAttribute("disabled");
}

-->
</script>

</head>

<%
'クッキー関数呼び出し
call csGetCookie
call csSetCookie

'変数宣言
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID
Dim agstrPrcID                  'プロシージャID（GAR650;通常 or GAR653;SVR）
Dim agstrUserID					'ﾕｰｻﾞID
Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim xstrYear					'年度
Dim xstrMonth					'月度
Dim agintTenpoKensu

Dim agstrAllTenpoCd

	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/09/12 Rev 7.9.12 新規作成  by 田村
'************************************************************************

	'ログイン情報から変数に格納
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrPrcID	   = Session("PROCID")
	agstrUserID	   = Session("LogonID")					
	
	
	'システム日付取得
	agstrSysDate=cfSetDatetime	
	
	'店舗有無チェック
	if not(afGetTenpoKbn) then
		exit sub
	end if
	
	if not(afGetDate()) then
		exit sub
	end if
	
	'HTML作成
	call asEditHTML
	
End Sub
%>
<%
Function afGetDate()
'************************************************************************
'*  関数名　　: Function afGetDate() 
'*  版数　　　: 001
'*  機能概要　: 対象日付の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/09/12 Rev 7.9.12 新規作成  by 田村
'************************************************************************
Dim xSql 
Dim xstrTemp()
Dim xintTemp
Dim xstrTempDay
	
	afGetDate = false
	
	'決算日・月度ﾌﾗｸﾞ取得
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ,決算月 ,年度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xSql,xintTemp,xstrTemp,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetDate(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar650")
		agintError = 99
		call asErrorHTML
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		call asErrorHTML
		exit function
	end select
	
	call csGetGetudo(agstrSysDate,xstrTemp(0,0),xstrTemp(1,0),xstrMonth)					'対象月度取得
'	xstrYear = cfGetNendo(xstrMonth,xstrTemp(2,0),xstrTemp(3,0))							'対象年度取得
	xstrYear = left(agstrSysDate,4)

	afGetDate = true
	
End Function
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/09/12 Rev 7.9.12 新規作成  by 田村
'************************************************************************	
	Dim xIdx
	Dim apintIdx
%>

<!--HTML本文開始-->
	<body onload="asjGetCookie();" onunload="asWindowClose();" >
		<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
			<table ALIGN="center" WIDTH="430px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
				<tr height="22"  colspan="4">
					<td WIDTH="70px" nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
						<font color="white">検索条件</font>
					</td>
					<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
						<input type="radio" name="rdoKensakuJyoken" value="0" checked onclick="UriKinHyoji();">売上金額
						<input type="radio" name="rdoKensakuJyoken" value="1" onclick="UriKinHiHyoji();">客数
					</td>
					<td width="100px" bgcolor="<% = SELL_TABLE_FIELD %>">
						<input type="button" value="入力リセット" name="btnReset" align="center" style="HEIGHT: 20px; WIDTH: 100px" onclick="frmKensaku.reset();UriKinHyoji();asjGetCookie();">
					</td>
				</tr>
				<tr height="22px" colspan="4">
					<td WIDTH="70px" nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
						<font color="white">対象期間</font>
						<input type="hidden" name="hidDate" value="<% =agstrSysDate %>">
						<input type="hidden" name="hidMonth" value="<% =xstrMonth %>">
						<input type="hidden" name="hidYear" value="<% =xstrYear%>">
					</td>
					<td colspan="3" nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
						<select name="selYear" size="1">
						<% for apintIdx =cint(xstrYear) - 2 to cint(xstrYear) + 1	%>
							<% if apintIdx = cint(xstrYear) then	%>
								<option value="<% =apintIdx	%>" selected><% =apintIdx %></option>
							<% else	%>
								<option value="<% =apintIdx	%>"><% =apintIdx %></option>
							<% end if	%>
						<% next	%>
						</select>年
						<select name="selMonth" size="1">
						<% for apintIdx = 1 to 12	%>
							<% if apintIdx = cint(right(xstrMonth,2)) then	%>
								<option value = "<% =apintIdx %>" selected><% =apintIdx %></option>
							<% else	%>
								<option value = "<% =apintIdx %>"><% =apintIdx %></option>
							<% end if	%>
						<% next	%>
						</select>月度
					</td>
				</tr>
				<tr height="22px" colspan="4">
					<td WIDTH="70px" nowrap bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
						<font color="white">表示順位</font>
					</td>
					<td colspan="3" nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
						<input type="radio" name="rdoHyojiJyuni1" value="0" onclick="hidHyojiJyuni1.value=this.value" checked>全国
						<input type="radio" name="rdoHyojiJyuni1" value="1" onclick="hidHyojiJyuni1.value=this.value">業態
						<input type="radio" name="rdoHyojiJyuni1" value="2" onclick="hidHyojiJyuni1.value=this.value">地区
						<input type="hidden" name="hidHyojiJyuni1" value="0">
					</td>
				</tr>
				<tr>
					<td colspan="3" nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
						<input type="radio" name="rdoHyojiJyuni2" value="0" onclick="hidHyojiJyuni2.value=this.value">ランキング
						<input type="radio" name="rdoHyojiJyuni2" value="1" onclick="hidHyojiJyuni2.value=this.value" checked>店舗
						<input type="hidden" name="hidHyojiJyuni2" value="1">
					</td>
				</tr>
				<tr>
					<td WIDTH="70px" nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
						<font color="white">集計区分</font>
					</td>
					<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
						<input type="radio" name="rdoSyukeiKbn" value="0" onclick="hidSyukeiKbn.value=this.value">月初
						<input type="radio" name="rdoSyukeiKbn" value="1" onclick="hidSyukeiKbn.value=this.value" checked>週初曜日
						<input type="hidden" name="hidSyukeiKbn" value="1">
					</td>
				</tr>
				<tr>
					<td WIDTH="70px" nowrap  bgcolor="<% = SELL_TABLE_TITLE %>">
						<font color="white">売上金額</font>
					</td>
					<td width="160px" nowrap id="UriageKingaku1" bgcolor="<% = SELL_TABLE_FIELD %>">
						<input type="radio" name="rdoUriageKingaku" value="0" onclick="hidUriageKingaku.value=this.value">総売上
						<input type="radio" name="rdoUriageKingaku" value="1" onclick="hidUriageKingaku.value=this.value" checked>純売上
						<input type="hidden" name="hidUriageKingaku" value="1">
					</td>
					<td nowrap id="UriageKingaku2" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
						<input type="radio" name="rdoZei" value="0" onclick="hidZei.value=this.value" checked>税抜
						<input type="radio" name="rdoZei" value="1" onclick="hidZei.value=this.value">税込
						<input type="hidden" name="hidZei" value="0">
					</td>
				</tr>
			</table>
			<input type="hidden" name="hidAllTenpoCd" value="<%=agstrAllTenpoCd%>">
			<input type="hidden" name="hidTenpoKensu" value="<%=agintTenpoKensu%>">
		</form>
	</body>
</html>
<%	
End Sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗有無チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/09/12 Rev 7.9.12 新規作成  by 田村
'************************************************************************
Dim xSql
Dim agintTenpoKbn()

	afGetTenpoKbn = false
	
	'店舗マスタから件数取得

	if agstrPrcID="GAR650" then
		xSql = "SELECT M_店舗.店舗CD FROM M_店舗" _
				 & " WHERE M_店舗.企業CD = " & clng(aglngKigyoCd) _
				 & " AND M_店舗.店舗区分 = 0"
	else	'ｽｰﾊﾟｰﾊﾞｲｻﾞｰ
		xSql = "SELECT M_SVR担当店舗.店舗CD FROM M_SVR担当店舗" _
				 & " LEFT JOIN M_店舗" _
				 & " ON M_SVR担当店舗.企業CD = M_店舗.企業CD"_
				 & " AND M_SVR担当店舗.店舗CD = M_店舗.店舗CD" _
				 & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd _
				 & " AND   M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & agstrUserID & "' "_ 
				 & " AND   M_店舗.店舗区分 = 0"
	end if
	
	select case cfMkArraySearchData(xSql,agintTenpoKensu,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar650")
		call asErrorHTML
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		call asErrorHTML
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpoKbn = true

	
End function

%>
<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/09/12 Rev 7.9.12 新規作成  by 田村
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