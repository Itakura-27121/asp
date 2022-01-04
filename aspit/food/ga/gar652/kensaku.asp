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
'*  備考　　　　　: FCザー用
'*  更新履歴　　　: 2007/09/12 Rev 7.9.12 新規作成  by 田村
'*              　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
	if (xrdoHyojiJyuni1==""){xrdoHyojiJyuni1=0}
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
    UriageKingaku1.setAttribute("disabled", true);
    UriageKingaku2.setAttribute("disabled", true);
}
//売上金額表示
function UriKinHyoji()
{
    UriageKingaku1.removeAttribute("disabled");
    UriageKingaku2.removeAttribute("disabled");
}

-->
</script>

</head>

<%
'クッキー関数呼び出し
call csGetCookie
call csSetCookie

'変数宣言
Dim apFcZerKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID
Dim agstrPrcID                  'プロシージャID
Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim xstrYear					'年度
Dim xstrMonth					'月度
Dim apstrKigyoData()			'企業検索結果データ
Dim aglngKigyoCnt				'企業検索データ総数
Dim apstrKigyoResult			'検索結果フラグ

Dim agstrAllKigyoCd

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
'*  更新履歴　: 2007/08/30 Rev 7.8.30 新規作成  by 田村
'************************************************************************

	'ログイン情報から変数に格納
	apFcZerKigyoCd   = Session("wk_ComCD")
	agstrPrcID	   = Session("PROCID")
	
	'システム日付取得
	agstrSysDate=cfSetDatetime	
	
	if not(afGetTenpoKbn) then
		exit sub
	end if

	if not(afGetKigyoM) then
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
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/30 Rev 7.8.30 新規作成  by 田村
'************************************************************************	
	Dim xIdx
	Dim apintIdx
%>

<!--HTML本文開始-->
	<body onload="asjGetCookie();" onunload="asWindowClose();"  >
		<form action="../gar650/crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
			<table ALIGN="center" WIDTH="430px" BORDER="1" CELLSPACING="0" CELLPADDING="1" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
				<tr height="10px"  colspan="4">
					<td WIDTH="70px" nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
						<font color="white">検索条件</font>
					</td>
					<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
						<input type="radio" name="rdoKensakuJyoken" value="0" checked onclick="UriKinHyoji();">売上金額
						<input type="radio" name="rdoKensakuJyoken" value="1" onclick="UriKinHiHyoji();">客数
						<input type="hidden" name="hidrdoKensakuJyoken" value="0">
					</td>
					<td width="100px" bgcolor="<% = SELL_TABLE_FIELD %>">
						<input type="button" value="入力リセット" name="btnReset" align="center" style="HEIGHT: 20px; WIDTH: 100px" onclick="frmKensaku.reset();UriKinHyoji();asjGetCookie();">
					</td>
				</tr>
				<tr height="10px" colspan="4">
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
				<tr height="10px">
					<td WIDTH="70px" nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
						<font color="white">企業名(E)</font>
					</td>
					<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
						<select name="selKigyoList" style="width:100%" size="1">
							<option value="NOSELECT">選択なし
						<% for apintIdx = 0 to aglngKigyoCnt-1	%>
							<option value="<%=apstrKigyoData(0,apintIdx)%>"><%=apstrKigyoData(1,apintIdx)%></option>
						<% next	%>
						</select>
					</td>
				</tr>
				<tr height="10px" colspan="4">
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
				<tr height="10px">
					<td colspan="3" nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
						<input type="radio" name="rdoHyojiJyuni2" value="0" onclick="hidHyojiJyuni2.value=this.value">ランキング
						<input type="radio" name="rdoHyojiJyuni2" value="1" onclick="hidHyojiJyuni2.value=this.value" checked>店舗
						<input type="hidden" name="hidHyojiJyuni2" value="1">
					</td>
				</tr>
				<tr height="10px">
					<td WIDTH="70px" nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
						<font color="white">集計区分</font>
					</td>
					<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
						<input type="radio" name="rdoSyukeiKbn" value="0" onclick="hidSyukeiKbn.value=this.value">月初
						<input type="radio" name="rdoSyukeiKbn" value="1" onclick="hidSyukeiKbn.value=this.value" checked>週初曜日
						<input type="hidden" name="hidSyukeiKbn" value="1">
					</td>
				</tr>
				<tr height="10px">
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
						<input type="hidden" name="hidZei" value="0" >
					</td>
				</tr>
			</table>
			<input type="hidden" name="hidAllKigyoCd" value="<%=agstrAllKigyoCd%>">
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
Dim agintTenpoKbn

	afGetTenpoKbn = false
	
	xSql = " SELECT M_店舗.店舗CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & apFcZerKigyoCd 
	xSql = xSql & " AND M_店舗.店舗区分=0"

	select case cfGetSearchData(xSql,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar652")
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

end function

function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: FCｻﾞｰ企業を検索
'*  更新履歴　  : 2007/09/12 Rev 7.9.12 新規作成  by 田村
'************************************************************************
Dim xSql 
Dim xIdx
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = "SELECT M_企業.企業CD,'(自企業)', 0 FROM M_企業" 
	xSql = xSql & " WHERE M_企業.企業CD = " & apFcZerKigyoCd
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT M_企業.企業CD, M_企業.企業略称, M_企業.企業CD FROM M_企業"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " (SELECT M_店舗.企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & apFcZerKigyoCd & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD "
	xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業略称 "
	xSql = xSql & " ORDER BY 3" 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,True)
	Select Case apstrKigyoResult
		case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			agintError = 3
			call asErrorHTML
			exit function
		case SQL_NG
			'Dbエラー時処理
			call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar652")
			agintError = 99
			call asErrorHTML
			exit function
	end select
	
	'全抽出企業格納
	for xIdx = 0 to aglngKigyoCnt-1
		if xIdx = 0 then
			agstrAllKigyoCd =  apstrKigyoData(0,xIdx)
		else
			agstrAllKigyoCd =  agstrAllKigyoCd &", "&apstrKigyoData(0,xIdx)
		end if		
	next

	afGetKigyoM = true	'戻値セット

end function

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
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ,決算月 ,年度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & apFcZerKigyoCd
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
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/30 Rev 7.8.30 新規作成  by 田村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gar650/error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub

%>