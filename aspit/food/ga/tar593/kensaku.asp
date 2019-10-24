<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数		: 001
'*  機能概要	: 検索画面を表示
'*  備考		: SVR機能
'*  更新履歴　	: 2010/02/15 Ver 001 版数を001とする  by 弓山
'*  　　　　	: 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'*				: Rev 12.5.14 店舗未選択時/ｸｯｷｰ設定のバグ修正 by 神田
'*				: Rev 14.12.24 売上金額、税区分を追加 by 内田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script Language="JavaScript">
<!--
	var apFlg;
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	var subWin;
	//ｳｲﾝﾄﾞｳを閉じる
	function asWindowChk()
	{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}
// 店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vSvrKigyoCd, vKitenbi)
{
	asWindowChk();
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', vSvrKigyoCd, vKitenbi, 0, 3, '', undefined, 12)
}
// 企業/店舗の自動選択
function asjKigyoAutoSel(){
	var i;
	var xDefTenpoCd = frmKensaku.hidDefTenpoCd.value;
	
	// 初期店舗を選択
	for (i=0; i<frmKensaku.selTenpo.length; i++) {
		if (frmKensaku.selTenpo[i].value == xDefTenpoCd) {
			frmKensaku.selTenpo[i].selected = true;
		} else {
			frmKensaku.selTenpo[i].selected = false;
		}
	}
}
// 検索条件チェック
function asCheckSearch(){
	var i;
	var tenpoCnt;
	var flgNoSelect;
	
	tenpoCnt = 0;
	flgNoSelect = false;
	// 選択店舗数を数える
	if (frmKensaku.selTenpo != undefined) {
		for (i=0; i<frmKensaku.selTenpo.length; i++) {
			if (frmKensaku.selTenpo.options[i].selected == true) {
				// 選択されている店舗
				if (frmKensaku.selTenpo.options[i].value == 'NOSELECT') {
					// 選択無しが選択されている場合
					flgNoSelect = true;
					i = frmKensaku.selTenpo.length
					tenpoCnt = frmKensaku.selTenpo.length
				} else {
					tenpoCnt = tenpoCnt + 1;
				}
			}
		}
		// 選択可能店舗数をオーバーしていないかチェック
		if (tenpoCnt > <% = P_CON_MAX_TENPO_NUM%>) {
			alert('選択可能な店舗数をオーバーしています。');
			return false;
		}
	}
	
	return true;
}	
-->
</script>
</head>

<%
'■ 定数宣言
Const P_CON_MAX_TENPO_NUM = 200
'変数宣言
Dim aglngSvrKigyoCd				'SVR企業CD(ﾛｸﾞｵﾝ企業)
Dim agstrSvrUserId				'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付

Dim agstrDefMonth				'システム日付-xTemp日(月)
Dim agstrDefDay					'システム日付-xTemp日(日)

Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月

Dim agintIndex					'ｶｳﾝﾀ

Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agstrTenpoDataCnt			'店舗保存配列・件数
Dim agstrTenpoData				'全店舗ｺｰﾄﾞ格納文字列

dim agintNendoFlg
dim agintGetudoFlg

'企業データ
dim agstrGetudo
Dim agstrKitenbi



'Dim aplngKigyoCd			'企業CD(ﾛｸﾞｲﾝ)
'Dim aplngTenpoCd			'店舗CD(ﾛｸﾞｲﾝ)
'Dim apintKbn				'店舗区分
'Dim apstrTenpoTbl()			'店舗データ
'Dim apintTenpoCnt			'店舗データ件数

'Dim apstrDefDay				'初期表示日付
'Dim apstrDefMonth			'初期表示月度

'Dim apstrKessanM			'決算月
'Dim apstrKessanD			'決算日
'Dim agintNendoFlg			'年度ﾌﾗｸﾞ
'Dim agintGetudoFlg			'月度ﾌﾗｸﾞ
	
'Dim apstrKigyoData()		'企業検索結果データ
'Dim aglngKigyoCnt			'企業検索データ総数
'Dim apstrSysDate
	
	'店舗選択ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()

	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/25 Ver 001 版数を001とする  by 山村
'*          　: 2010/03/13 Ver 002 閉店店舗非表示対応 by 弓山
'************************************************************************

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	aglngSvrKigyoCd = Session("wk_ComCD")
	agstrSvrUserId = Session("LogonId")
	
	'aplngTenpoCd = Session("wk_BrcCD")
	'apintKbn = Session("wk_ComType")

	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML(agintError)
		exit sub
	end if
	
	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
		call asErrorHTML(agintError)
		exit sub
	end if
	
'	'検索条件の日付ﾃﾞｰﾀ取得
'	if Not(afGetKigyoM) then exit sub
	
'	'検索条件の店舗ﾃﾞｰﾀ取得(本部起動時のみ)
'	if Not(afGetTenpo) then exit sub
		
	call asMakeMonth

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/15 Ver 001 版数を001とする  by 弓山
'************************************************************************
	Dim xSql			'SQL文字列
	Dim xintCnt			'SQL取得件数
	Dim xstrDataArr()	'SQL取得データ配列
	Dim xintDefDay		'初期日付
    Dim xTemp
	
	'ｼｽﾃﾑ日付取得
	agstrSysDate=cfSetDatetime()
	
	'M_企業データを取得
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業修正.売上初期日付"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & aglngSvrKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintCnt, xstrDataArr, True)
		Case SQL_NG			'☆SQLエラー
			Call csOutputLogTxt(Err.Number, "afGetHiduke(kensaku.asp):" & "【SQL】" & xSql, "Error", "tar593")
			agintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE	'☆検索データ無し
			agintError = 1
			Exit Function
			
		Case SQL_SUCCESS	'☆SQL成功
			agstrKessanD   = Right("00" & xstrDataArr(1,0),2)	'決算日
			agstrKessanM   = Right("00" & xstrDataArr(0,0),2)	'決算月
			agintNendoFlg  = xstrDataArr(2,0)					'年度ﾌﾗｸﾞ
			agintGetudoFlg = xstrDataArr(3,0)					'月度ﾌﾗｸﾞ
			xintDefDay    = xstrDataArr(4,0)					'初期日付
			
	End Select
	
	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	Call csGetGetudoDate(agstrGetudo, agstrKessanD, agintGetudoFlg, agstrKitenbi, xTemp)
	
	
	agstrDefDay = Format(DateAdd("d",-1*cint(xintDefDay),agstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(agstrDefDay,agstrKessanD,agintGetudoFlg,agstrDefMonth)

	afGetHiduke = true

End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/25 Ver 001 版数を001とする  by 山村
'*          　: 2010/03/13 Ver 002 閉店店舗非表示対応 by 弓山
'************************************************************************
Dim xSql		'SQL文
Dim xIdx
Dim aplngIndex	'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false

'-------- Del 2010/03/08 Yumiyama -S-	
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
'	xSql = " SELECT 店舗CD,店舗名称 FROM M_店舗" 
'	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd & " AND 店舗区分=0"
'	xSql = xSql & " ORDER BY 店舗CD" 
'	
'	select case cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoTbl,false)
'	case SQL_NG
'		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar590")
'		call asErrorHTML(SQL_NG)
'		exit function
'	case SQL_DATA_NONE
'	'検索ﾃﾞｰﾀ無し
'		call asErrorHTML(2)
'		exit function
'	case SQL_SUCCESS
'	end select
'-------- Del 2010/03/08 Yumiyama -E-

	'店舗配列取得
	Select Case cfGetTenpoSVR(aglngSvrKigyoCd, agstrSvrUserId, agstrKitenbi, 0, agstrTenpoDataCnt, agstrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description, "Error","tar593")
			agintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 2
			Exit Function
			
	End Select
	
'	'全取得企業CD+店舗CDのCSVを生成
'	agstrTenpoData = ""
'	For xIdx = 0 To agstrTenpoDataCnt-1
'		If agstrTenpoData <> "" Then
'			agstrTenpoData = agstrTenpoData & ","
'		End If
'		agstrTenpoData = agstrTenpoData & CStr(agstrTenpoDataTbl(0,xIdx))
'	Next

	afGetTenpo = true

End function
%>

<%
function afGetKigyoM()
'************************************************************************
'*  関数名　　: function afGetKigyoM() 
'*  版数　　　: 001
'*  機能概要　: 企業マスタ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/04/15 Ver 001 版数を001とする  by nisimura
'*            : 2008/12/05 Rev 8.12.5 初期表示日付による年月日の初期表示バグ修正
'************************************************************************
Dim xSql			'SQL文字列
Dim xSysDate		'SYSTEM日付
Dim xAryTemp()		'決算ﾃﾞｰﾀ
Dim xTemp
Dim xCnt
Dim xCol
Dim xShokiDate      '初期日付

	afGetKigyoM=false
	
	'SQL文作成
	xSql = "SELECT M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付 FROM M_企業"
	xSql = xSql & " LEFT JOIN M_企業修正" 
	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD" 
	xSql = xSql & " WHERE M_企業.企業CD = " & aglngSvrKigyoCd
	
	'検索データの取得
	select case cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,false)		
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		call asErrorHTML(99)
		exit function
	end select

	'決算日を求める
	apstrKessanM = cfZeroFmt(apstrKigyoData(2,0),2)	'決算月
	apstrKessanD = cfZeroFmt(apstrKigyoData(3,0),2)	'決算日
	agintNendoFlg = cint(apstrKigyoData(4,0))		'年度ﾌﾗｸﾞ
	agintGetudoFlg = cint(apstrKigyoData(5,0))		'月度ﾌﾗｸﾞ

	if apstrKigyoData(6,0)="" or isNull(apstrKigyoData(6,0)) then
		apstrKigyoData(6,0) = 0
	end if
	
	apstrSysDate = cfSetDatetime()
	
	If CInt(apintKbn)=3 Then
		'本部
		xShokiDate=cint(apstrKigyoData(6,0))
	Else
		'店舗
		xShokiDate=cint(apstrKigyoData(7,0))
	End If
	
	apstrDefDay = Format(DateAdd("d",-1 * xShokiDate,apstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(apstrDefDay,apstrKessanD,agintGetudoFlg,apstrDefMonth)

	afGetKigyoM = true

End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/25 Ver 001 版数を001とする  by 山村
'*			  : Rev 14.12.24 売上金額、税区分を追加 by 内田
'************************************************************************
Dim xIdx

%>
<!--HTML本文開始-->
	<body onload="afInnerHTML(1);asGetCookieKensaku();">
	<!--検索条件ヘッダ-->
	<table ALIGN="center" height="100%">
	<tr><td>
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">

		<table ALIGN="center" WIDTH="380px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		
		<tr>
			<td WIDTH="110px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">出力パターン</font></td>
			<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
				<input type="radio" name="rdoHyoKbn" value="1" onclick="hidHyoKbn.value=0;" checked>業績報告①
				<input type="radio" name="rdoHyoKbn" value="1" onclick="hidHyoKbn.value=1;">業績報告②
				<input type="hidden" name="hidHyoKbn" value="0"></td></tr>
		<tr>
			<td WIDTH="110px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">売上金額</font></td>
			<td nowrap height="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			    <input type="radio" name="rdoUriageKbn" value="<%=0 %>" onclick="hidUriageKbn.value=0;" checked />純売上
			    <input type="radio" name="rdoUriageKbn" value="<%=1 %>" onclick="hidUriageKbn.value=1;" />総売上
				<input type="hidden" name="hidUriageKbn" value="0" />
			</td>
		</tr>
		<tr>
			<td WIDTH="110px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">税区分</font></td>
			<td nowrap height="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			    <input type="radio" name="rdoZeiKbn" value="<%=0 %>" onclick="hidZeiKbn.value=0;" checked />税込
			    <input type="radio" name="rdoZeiKbn" value="<%=1 %>" onclick="hidZeiKbn.value=1;" />税抜
				<input type="hidden" name="hidZeiKbn" value="0" />
			</td>
		</tr>
		<tr>
			<td WIDTH="100px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">出力条件</font></td>
			<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="rdoOutKbn" value="1" onclick="afInnerHTML(1);hidOutKbn.value=2;" checked>業態別
			<input type="radio" name="rdoOutKbn" value="0" onclick="afInnerHTML(1);hidOutKbn.value=1;">地区別
			<input type="radio" name="rdoOutKbn" value="0" onclick="afInnerHTML(0);hidOutKbn.value=0;">店舗別
			<input type="hidden" name="hidOutKbn" value=2></td></tr>
			
		<tr height="45px"> 
			<td WIDTH="60px" nowrap bgcolor=<% = SELL_TABLE_TITLE %>><font color=white>年月日</font>
				<input type="hidden" name="hidDate1" value="<%=agstrDefDay%>">
				<input type="hidden" name="hidMonth" value="<%=agstrDefMonth%>"></td> 
			<td WIDTH="240px" nowrap bgcolor=<% = SELL_TABLE_FIELD %> id="idDate"></td>
		
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			
			<input type="button" value="入力リセット" style="WIDTH:100%" name="btnReset" onclick="reset();afInnerHTML(1);hidHyoKbn.value=0;hidOutKbn.value=2;asGetCookieKensaku();"></td></tr>

		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">店舗名</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<tr>
						<td>
							<select name="selTenpo" style="WIDTH: 200px" multiple size="3">
								<option selected value="NOSELECT">選択無し</option>
						<%
							for agintIndex=0 to agstrTenpoDataCnt-1
						%>
								<option value="<% = agstrTenpoDataTbl(0,agintIndex)%>"><% = agstrTenpoDataTbl(1,agintIndex) %></option>
						<%
							next
						%>
							</select>
						</td>
					</tr>
				</table>
			</td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
					   onclick="asOnClickSearchTenpo(<%=aglngSvrKigyoCd%>,'<%=agstrKitenbi%>')">
			</td>
		</tr>
		</table>
			<input type="hidden" name="hidDefTenpoCd"      value="<% = Trim(CStr(Request("hidTenpoCd")))%>">
			<input type="hidden" name="selKigyo"           value="0">
	</form></td></tr>
	</table>

</body>
</html>
<%
End Sub
%>

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名　　: Sub asMakeMonth() 
'*  版数　　　: 001
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIdx
Dim apDate_Fr

	Call csGetCookie()
	Call csSetCookie()
%>
<script Language="JavaScript">
<!--

function afInnerHTML(apFlg)
{
var apstrHTML;

	if (apFlg==9) {
		apstrHTML = "&nbsp;";
		idDate.innerHTML=apstrHTML;
		return;} 
	//日付範囲
	if (apFlg!=0) {
	
			apstrHTML = "<select style='HEIGHT: 22px; WIDTH: 55px' name='selYear_Fr' size='1' onclick='afGetYoubi(0)'>";
		<%	for apintIdx = cint(Datepart("yyyy",agstrDefDay)) - 2 to cint(Datepart("yyyy",agstrDefDay))
		%>	apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next
		%>	apstrHTML = apstrHTML + "</select>年";
			apstrHTML = apstrHTML + "<select style='HEIGHT: 22px; WIDTH: 40px' name='selMonth_Fr' size='1' onclick='afGetYoubi(0)'>";
		<%	for apintIdx = 1 to 12
		%>	apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next	
		%>	
		apstrHTML = apstrHTML + "</select>月";
		apstrHTML = apstrHTML + "<select style='HEIGHT: 22px; WIDTH: 40px' name='selDay_Fr' size='1' onchange='afGetYoubi(0);'>";
		<%	for apintIdx = 1 to 31
		%>	apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next
		%>	apstrHTML = apstrHTML + "</select>日&nbsp;<font id='idYoubi_Fr'></font>&nbsp;～<br>";


			apstrHTML = apstrHTML + "<select style='HEIGHT: 22px; WIDTH: 55px' name='selYear_To' size='1' onclick='afGetYoubi(1)'>";
		<%	for apintIdx = cint(Datepart("yyyy",agstrDefDay)) - 2 to cint(Datepart("yyyy",agstrDefDay))
		%>	apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next
		%>	apstrHTML = apstrHTML + "</select>年";
			apstrHTML = apstrHTML + "<select style='HEIGHT: 22px; WIDTH: 40px' name='selMonth_To' size='1' onclick='afGetYoubi(1)'>";
		<%	for apintIdx = 1 to 12
		%>	apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next	
		%>	
		apstrHTML = apstrHTML + "</select>月";
		apstrHTML = apstrHTML + "<select style='HEIGHT: 22px; WIDTH: 40px' name='selDay_To' size='1' onchange='afGetYoubi(1);'>";
		<%	for apintIdx = 1 to 31
		%>	apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next
		%>	apstrHTML = apstrHTML + "</select>日&nbsp;<font id='idYoubi_To'></font>";
	
	}
	else {
	
			apstrHTML = "<select style='HEIGHT: 22px; WIDTH: 55px' name='selYear' size='1'>";
		<%	for apintIdx = cint(mid(agstrDefMonth,1,4)) - 2 to cint(mid(agstrDefMonth,1,4))
		%>	apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next
		%>	apstrHTML = apstrHTML + "</select>年";
			apstrHTML = apstrHTML + "<select style='HEIGHT: 22px; WIDTH: 40px' name='selMonth' size='1'>";
		<%	for apintIdx = 1 to 12
		%>	apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next	
		%>	
		apstrHTML = apstrHTML + "</select>月度";
			
	}
	
	idDate.innerHTML=apstrHTML;
	if (apFlg!=0) {
		<% 'apDate_Fr = Format(DateAdd("m",-1,agstrDefDay),"yyyy/mm/dd")
		    apDate_Fr = Format(agstrDefDay,"yyyy/mm/dd") %>
		frmKensaku.selYear_Fr.value=<% = Datepart("yyyy",apDate_Fr)%>;
		frmKensaku.selMonth_Fr.selectedIndex=<% = Datepart("m",apDate_Fr)%>-1;
		frmKensaku.selDay_Fr.selectedIndex=<% = Datepart("d",apDate_Fr)%>-1;
		afGetYoubi(0);		
		frmKensaku.selYear_To.value=<% = Datepart("yyyy",agstrDefDay)%>;
		frmKensaku.selMonth_To.selectedIndex=<% = Datepart("m",agstrDefDay)%>-1;
		frmKensaku.selDay_To.selectedIndex=<% = Datepart("d",agstrDefDay)%>-1;
		afGetYoubi(1);
		}
	else{
		frmKensaku.selYear.value=<% = cint(mid(agstrDefMonth,1,4)) %>;
		frmKensaku.selMonth.selectedIndex=<% = cint(mid(agstrDefMonth,6,2)) %>-1;
	}	
}


//曜日名表示
function afGetYoubi(apIdx)
{
	if (apIdx == 0){ 
		<% csGetDayname "document.frmKensaku.selYear_Fr", _
						"document.frmKensaku.selMonth_Fr", _
						"document.frmKensaku.selDay_Fr","idYoubi_Fr" %>
	}
	
	else {
		<% csGetDayname "document.frmKensaku.selYear_To", _
						"document.frmKensaku.selMonth_To", _
						"document.frmKensaku.selDay_To","idYoubi_To" %>
	}

	return true;
}

//対象期間チェック
function afTaisyobiChk()
{
	var xDate;
	
	//店舗別
	if (frmKensaku.hidOutKbn.value == 0){ 
	
		//未来日付の入力不可
		xDate = frmKensaku.selYear.value + '/' + frmKensaku.selMonth.value;
		if (frmKensaku.hidMonth.value<xDate){
		    alert("未来日は入力できません");
			frmKensaku.selYear.focus();
			return false;}	
	}
	else {

		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmKensaku.selYear_Fr", "frmKensaku.selMonth_Fr", "frmKensaku.selDay_Fr" %>
		<% csChkDate "frmKensaku.selYear_To", "frmKensaku.selMonth_To", "frmKensaku.selDay_To" %>
					     
		//対象年月日(From,To)大小比較チェック
		<% csDatecompare "frmKensaku.selYear_Fr", "frmKensaku.selMonth_Fr", "frmKensaku.selDay_Fr", _
						 "frmKensaku.selYear_To","frmKensaku.selMonth_To","frmKensaku.selDay_To" %>
	
		//未来日付の入力不可
		xDate = frmKensaku.selYear_To.value + '/' + frmKensaku.selMonth_To.value + '/' + frmKensaku.selDay_To.value;
		if (frmKensaku.hidDate1.value<xDate){
		    alert("未来日は入力できません");
			frmKensaku.selYear_To.focus();
			return false;}	
	}
	
	//店舗必須チェックも行う
	if (document.frmKensaku.selTenpo.value == ''){
		alert('店舗を選択してください');
		return false;
	}


	//Cokkie保存
	asSetCookieKensaku();

	return true;

}


//●●Cookie関数●●

<%
'************************************************************************
'*  関数名　　: function asGetCookieKensaku()
'*  機能概要　: Cookie取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 14.12.24 売上金額、税区分を追加 by 内田
'************************************************************************
%>
function asGetCookieKensaku() {

var jValue

	//Cookie取得
	//出力パターン
	jValue = csGetCookie('rdoHyoKbn');
	if (jValue==''){jValue = 0}
	//ラジオボタンの設定
	if (jValue == 0){
		document.frmKensaku.rdoHyoKbn[0].checked = true;
	}else{
		document.frmKensaku.rdoHyoKbn[1].checked = true;
	}
	document.frmKensaku.hidHyoKbn.value = jValue;

    //売上金額
	jValue = csGetCookie('rdoUriageKbn');
	if (jValue==''){jValue = 0}
	//ラジオボタンの設定
	if (jValue == 0){
		document.frmKensaku.rdoUriageKbn[0].checked = true;
	}else{
		document.frmKensaku.rdoUriageKbn[1].checked = true;
	}
	document.frmKensaku.hidUriageKbn.value = jValue;

    //税区分
	jValue = csGetCookie('rdoZeiKbn');
	if (jValue==''){jValue = 0}
	//ラジオボタンの設定
	if (jValue == 0){
		document.frmKensaku.rdoZeiKbn[0].checked = true;
	}else{
		document.frmKensaku.rdoZeiKbn[1].checked = true;
	}
	document.frmKensaku.hidZeiKbn.value = jValue;
}

<%
'************************************************************************
'*  関数名　　: function asSetCookieKensaku()
'*  機能概要　: Cookie設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 14.12.24 売上金額、税区分を追加 by 内田
'************************************************************************
%>
function asSetCookieKensaku() {

	//ラジオボタンから値を取得
	//出力パターン
	var jValue = 0;
	if (document.frmKensaku.rdoHyoKbn[0].checked == true){
		jValue = 0;
	}else{
		jValue = 1;
	}
	//Cookie保存
	csSetCookie('rdoHyoKbn', jValue);	

    //売上金額
	if (document.frmKensaku.rdoUriageKbn[0].checked == true){
		jValue = 0;
	}else{
		jValue = 1;
	}
	//Cookie保存
	csSetCookie('rdoUriageKbn', jValue);	

    //税区分
	if (document.frmKensaku.rdoZeiKbn[0].checked == true){
		jValue = 0;
	}else{
		jValue = 1;
	}
	//Cookie保存
	csSetCookie('rdoZeiKbn', jValue);	
}

//-->
</script>
<%
end sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/25 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		//top.location.href = "../tar590/error.asp?errorCd=<% = pErr %>";
		parent.location.href = "../tar590/error.asp?errorCd=<% = pErr %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
