<%@ Language=VBScript %>
<% Option Explicit %>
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
'*  版数		: 002
'*  機能概要	: 検索画面を表示
'*  備考		: FCジー機能
'*  更新履歴	: 2009/07/14 Ver 001 新規作成  by 鈴木
'*				: 2010/02/02 Ver 002 グラフの出力日数設定機能追加 by 鈴木
'************************************************************************
	'■ 定数宣言
	Const P_CON_MAX_TENPO_NUM = 200
	
	'■ 変数宣言
	Dim aplngOwnerKigyoCd	'FCオーナー企業コード(ﾛｸﾞｲﾝ企業)
	Dim apintError			'エラーコード
	Dim apstrDefYMD			'初期年月日
	Dim apblnFlgLinked		'他PGからの遷移フラグ
	'企業データ
	Dim apstrGetudo
	Dim apstrKitenbi
	'企業選択用データ
	Dim apstrKigyoData()	'企業データ配列
	Dim aplngKigyoCnt		'企業データ件数
	'店舗選択用データ
	Dim apstrTenpoData()	'店舗データ配列
	Dim aplngTenpoCnt		'店舗データ件数
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script Language="JavaScript">
<!--

var subWin;
	
// ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();

// ｳｲﾝﾄﾞｳを閉じる
function asWindowChk(){
	if (subWin==null) {
		return true;
	}
	if (subWin.closed) {
		return true;
	} else {
		subWin.close();
	}
}

// 企業選択変更時処理
function asOnChangeSelKigyo()
{
	// ウィンドウを閉じる
	asWindowChk();
	
	// 店舗検索ボタンの使用可・不可設定
	if (frmKensaku.selKigyo.options[frmKensaku.selKigyo.selectedIndex].value == "NOSELECT") {
		// 『選択無し』が選択された場合
		frmKensaku.btnSearchTenpo.disabled = true;
	} else {
		// 企業が選択されている場合
		frmKensaku.btnSearchTenpo.disabled = false;
	}
	
	// 店舗セレクトボックスを『選択無し』のみ選択状態にする
	var i
	for (i = 0; i < frmKensaku.selTenpo.length - 1; i++) {
		if (frmKensaku.selTenpo.options[i].value == "NOSELECT") {
			frmKensaku.selTenpo.options[i].selected = true;
		} else {
			frmKensaku.selTenpo.options[i].selected = false;
		}
	}
}

// 店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vOwnerKigyoCd, vKitenbi)
{
	asWindowChk();
	var jKigyouCd = frmKensaku.selKigyo.options[frmKensaku.selKigyo.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', vOwnerKigyoCd, vKitenbi, 0, 1, jKigyouCd, undefined, 12)
}

// クッキー保存
function asjSetCookie(){
	// 表示順
	csSetCookie('Sort',frmKensaku.hidSort.value);
	// 日計・累計
	csSetCookie('Gokei',frmKensaku.hidGokei.value);
	// 売上
	csSetCookie('Uriage',frmKensaku.hidUriage.value);
	// 同日・同曜日
	csSetCookie('Day',frmKensaku.hidDay.value);
}

// クッキー保存値取得
function asjGetCookie(){

	var xSort = "";
	xSort = csGetCookie("Sort");
	if (xSort == ""){xSort = 1;}
	if (xSort == "0"){xSort = 1;}
	frmKensaku.rdoSort[parseInt(xSort-1)].checked = true;
	frmKensaku.hidSort.value = xSort;
	
	var xGokei = csGetCookie("Gokei");
	if (xGokei == ""){xGokei = 0;}
	frmKensaku.rdoGokei[parseInt(xGokei)].checked = true;
	frmKensaku.hidGokei.value = xGokei;
	
<%If Trim(CStr(Request("hidPhase"))) <> "1" then%>
	// 他PGからの遷移時以外の場合、クッキー値を取得
	var xUriage = csGetCookie("Uriage");
	if (xUriage == ""){xUriage = 0;}
	frmKensaku.rdoUriage[parseInt(xUriage)].checked = true;
	frmKensaku.hidUriage.value = xUriage;
	
	var xDay = csGetCookie("Day");
	if (xDay == ""){xDay = 0;}
	frmKensaku.rdoDay[parseInt(xDay)].checked = true;
	frmKensaku.hidDay.value = xDay;
<%End If%>
}

// 企業/店舗の自動選択
function asjKigyoAutoSel(){
	var i;
	var xDefKigyoCd = frmKensaku.hidDefKigyoCd.value;
	var xDefTenpoCd = frmKensaku.hidDefTenpoCd.value;
	
	// 初期企業を選択
	for (i=0; i<frmKensaku.selKigyo.length; i++) {
		if (frmKensaku.selKigyo[i].value == xDefKigyoCd) {
			frmKensaku.selKigyo[i].selected = true;
			break;
		}
	}
	
	// 店舗セレクトボックスを更新
	csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
	
	// 初期店舗を選択
	for (i=0; i<frmKensaku.selTenpo.length; i++) {
		if (frmKensaku.selTenpo[i].value == xDefTenpoCd) {
			frmKensaku.selTenpo[i].selected = true;
		} else {
			frmKensaku.selTenpo[i].selected = false;
		}
	}
}

//検索条件チェック
function asCheckSearch(){
	var i;
	var tenpoCnt;
	var flgNoSelect;
	
	tenpoCnt = 0;
	flgNoSelect = false;
	//選択店舗数を数える
	if (frmKensaku.selTenpo != undefined) {
		for (i=0; i<frmKensaku.selTenpo.length; i++) {
			if (frmKensaku.selTenpo.options[i].selected == true) {
				//選択されている店舗
				if (frmKensaku.selTenpo.options[i].value == 'NOSELECT') {
					//選択無しが選択されている場合
					flgNoSelect = true;
					i = frmKensaku.selTenpo.length
					tenpoCnt = frmKensaku.selTenpo.length
				} else {
					tenpoCnt = tenpoCnt + 1;
				}
			}
		}
		//選択可能店舗数をオーバーしていないかチェック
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
	'店舗選択ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	'クッキー処理
	Call csSetCookie
	Call csGetCookie
	'親子セレクトボックス
	Call csChgSecondListValue
	
	'主処理
	Call asMain()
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
'*  更新履歴  : 2009/07/14 Ver 001 版数を001とする by 鈴木
'************************************************************************
	
	'引継ぎ値を取得
	aplngOwnerKigyoCd = Session("wk_ComCD")
	apblnFlgLinked = Trim(CStr(Request("hidPhase"))) = "1"
	
	'検索条件の日付ﾃﾞｰﾀ取得
	If (afGetHiduke = False) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の企業データ取得
	If (afGetKigyo = False) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の店舗ﾃﾞｰﾀ取得
	If (afGetTenpo = False) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 成功:True 失敗:False
'*  備考　　　:
'*  更新履歴  : 2009/07/14 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xstrSysDay		'システム日付
	Dim xSql			'SQL文字列
	Dim xintCnt			'SQL取得件数
	Dim xstrDataArr()	'SQL取得データ配列
	Dim xstrKessanD		'決算日
	Dim xstrKessanM		'決算月
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintDefDay		'初期日付
    Dim xTemp
	
	afGetHiduke = False
	
	'ｼｽﾃﾑ日付取得
	xstrSysDay = cfSetDatetime()
	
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
	xSql = xSql & " WHERE M_企業.企業CD = " & aplngOwnerKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintCnt, xstrDataArr, True)
		Case SQL_NG			'☆SQLエラー
			Call csOutputLogTxt(Err.Number, "afGetHiduke(kensaku.asp):" & "【SQL】" & xSql, "Error", "gar181")
			apintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE	'☆検索データ無し
			apintError = 1
			Exit Function
			
		Case SQL_SUCCESS	'☆SQL成功
			xstrKessanD   = Right("00" & xstrDataArr(1,0),2)	'決算日
			xstrKessanM   = Right("00" & xstrDataArr(0,0),2)	'決算月
			xintNendoFlg  = xstrDataArr(2,0)					'年度ﾌﾗｸﾞ
			xintGetudoFlg = xstrDataArr(3,0)					'月度ﾌﾗｸﾞ
			xintDefDay    = xstrDataArr(4,0)					'初期日付
			
	End Select
	
	'月度を検索
	Call csGetGetudo(xstrSysDay, xstrKessanD ,xintGetudoFlg, apstrGetudo)
	'年度を検索
	Call csGetGetudoDate(apstrGetudo, xstrKessanD, xintGetudoFlg, apstrKitenbi, xTemp)
	
	'初期表示年月日を算出
	Call csGetGetudo(Format(DateAdd("d", -1 * CInt(xintDefDay), xstrSysDay), "yyyy/mm/dd"), xstrKessanD, CInt(xintGetudoFlg), apstrDefYMD)

	'正常終了
	afGetHiduke = True

End Function
%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名　　: afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功  False:失敗
'*  備考　    : FCｻﾞｰ企業を検索
'*  更新履歴  : 2009/07/14 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx
	
	afGetKigyo = False
	
	'企業配列取得
	Select Case cfGetKigyoR(aplngOwnerKigyoCd, apstrKitenbi, 0, aplngKigyoCnt, apstrKigyoData, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):企業配列取得エラー(" & err.Description & ")", "Error","gar181")
			apintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 1
			Exit Function
			
	End Select
	
	'正常終了
	afGetKigyo = True
End Function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 成功:True 失敗:False
'*  備考　　　:
'*  更新履歴  : 2009/07/14 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx

	afGetTenpo = False
	
	'店舗配列取得
	Select Case cfGetTenpoR(aplngOwnerKigyoCd, apstrKitenbi, 0, aplngTenpoCnt, apstrTenpoData, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error","gar181")
			apintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 2
			Exit Function
			
	End Select
	
	'企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"							'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm   = "txtTenpo"							'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"							'店舗リスト店舗毎カウント JAVA格納配列名
	Call csMoveArray(apstrKigyoData, cgintFirst)				'配列セット(企業)
	Call csMoveArray(apstrTenpoData, cgintSecond)				'配列セット(店舗)
	Call csMakeSecondArray(SQL_SUCCESS,aplngKigyoCnt,0,0,1,2)	'Java配列セット
	
	'正常終了
	afGetTenpo = True
End Function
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
'*  更新履歴  : 2009/07/14 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx
	Dim xstrChgTenpo
	Dim xintDfltYear	'対象年初期値
	Dim xintDfltMonth	'対象月初期値
	Dim xintUriage		'純売上か総売上か
	Dim xintDay			'同日か同曜日か
	Dim xlngDfKigyo		'初期選択企業CD
	
	If apblnFlgLinked Then
		'月別予算実績表からリンク時
		xlngDfKigyo   = CLng(Left(Trim(CStr(Request("hidTenpoCd"))), 8))
		xintDfltYear  = CInt(Left(Request("hidNendo"),4))
		xintDfltMonth = CInt(Right(Request("hidNendo"),2))
		xintUriage = 0
		If IsNumeric(Trim(CStr(Request("hidUriage")))) Then
			xintUriage = CInt(Trim(CStr(Request("hidUriage"))))
		End If
		xintDay = 0
		If IsNumeric(Trim(CStr(Request("hidDay")))) Then
			xintDay = CInt(Trim(CStr(Request("hidDay"))))
		End If
	Else
		'通常起動時
		xlngDfKigyo   = 0
		xintDfltYear  = CInt(Left(apstrDefYMD,4))
		xintDfltMonth = CInt(Right(apstrDefYMD,2))
		xintUriage    = 0
		xintDay       = 0
	End If
	
	'店舗セレクトボックスの生成処理
	xstrChgTenpo = "csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);"
	
%>
<!--HTML本文開始-->
<body onload = "<%=xstrChgTenpo%>asjGetCookie();<%If apblnFlgLinked Then Response.Write("asjKigyoAutoSel();parent.asjAutoLoad();") End If%>" onunload="asWindowChk();">
<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	
<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="450px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap width="20%" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="3">
				<font color="white">検索条件</font>
			</td>
			<td nowrap width="54%" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1">
				<input type="hidden" value="1" name="hidSort">
				<input type="radio" value="1" name="rdoSort" onclick="frmKensaku.hidSort.value=1" checked>日順
				<input type="radio" value="2" name="rdoSort" onclick="frmKensaku.hidSort.value=2">金額順
				<input type="radio" value="3" name="rdoSort" onclick="frmKensaku.hidSort.value=3">客数順
			<td nowrap width="*" bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="width:100%;" id="reset1" name="btnReset" 
					   onclick="reset();asjGetCookie();asWindowChk();<%=xstrChgTenpo%>">
			</td>
		</tr>	
		<tr>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
				<input type="hidden" value="0" name="hidGokei">
				<input type="radio" value="0" name="rdoGokei" onclick="frmKensaku.hidGokei.value=0" checked>日計
				<input type="radio" value="1" name="rdoGokei" onclick="frmKensaku.hidGokei.value=1">累計
			</td>
		</tr>
 		<tr>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1" nowrap>
				<input type="hidden" value="<%= xintUriage%>" name="hidUriage">
				<input type="radio" value="0" name="rdoUriage" onclick="frmKensaku.hidUriage.value=0" <%If xintUriage =  0 Then Response.Write("checked") End If%>>純売上
				<input type="radio" value="1" name="rdoUriage" onclick="frmKensaku.hidUriage.value=1" <%If xintUriage <> 0 Then Response.Write("checked") End If%>>総売上
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type="hidden" value="<%= xintDay%>" name="hidDay">
				<input type="radio" value="0" name="rdoDay" onclick="frmKensaku.hidDay.value=0" <%If xintDay =  0 Then Response.Write("checked") End If%>>同日
				<input type="radio" value="1" name="rdoDay" onclick="frmKensaku.hidDay.value=1" <%If xintDay <> 0 Then Response.Write("checked") End If%>>同曜日
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">対象年月</font>
			</td>
			<td nowrap height="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3" id="idTaisyo">
				<select size='1' name='TaisyoYear' style='height:20px; width:55px;'>
					<%For xIdx = CInt(left(apstrGetudo,4)) - URIAGE_YEARRANGE To CInt(left(apstrGetudo,4))%>
					<option value='<% = xIdx %>'<%If xIdx = xintDfltYear Then Response.Write(" selected")%>><%=xIdx%></option>		
					<%Next%>
				</select>&nbsp;年&nbsp;
				<select name='TaisyoMonth' size='1' style='height:20px; width:40px;'>
					<%For xIdx = 1 To 12%> 	
					<option value='<% = right("00" & xIdx,2) %>'<%If xIdx = xintDfltMonth Then Response.Write(" selected")%>><%=xIdx%></option>	
					<%Next%>
				</select>&nbsp;月度&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">企業名(R)</font>
			</td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
				<select size="1" id="KigyoCdList" name="selKigyo" style="width:100%" align="left" onchange="<%=xstrChgTenpo%>;asOnChangeSelKigyo();">
					<%Call csMakeList(apstrKigyoData,0,1,Null,False,aplngKigyoCnt)%>
				</select>
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">店舗名</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>">
				<select name="selTenpo" style="width:100%" multiple size="3">
					<option selected value="NOSELECT">選択無し</option>
				</select>
			</td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
					   onclick="asOnClickSearchTenpo(<%=aplngOwnerKigyoCd%>,'<%=apstrKitenbi%>')">
			</td>
		</tr>
		<tr>
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">グラフ表示</font>
			</td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
				１頁&nbsp;
				<select size="1" name="selDayPerPage" style="width:50px">
					<%For xIdx = 1 To 31%>
					<option value="<%=xIdx%>" <%If xIdx = 31 Then Response.Write("selected") End If%>><%=xIdx%></option>
					<%Next%>
				</select>
				行
			</td>
		</tr>
	</table>
	<input type="hidden" name="hidDefKigyoCd"      value="<% = xlngDfKigyo%>">
	<input type="hidden" name="hidDefTenpoCd"      value="<% = Trim(CStr(Request("hidTenpoCd")))%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/07/14 Ver 001 版数を001とする by 鈴木
'************************************************************************
%>

<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "../gar180/error.asp?errorCd=<% = apintError %>";
}
-->
</script>
<body onLoad="GotoError();"></body>

<%
End Sub
%>

<script Language="JavaScript">
<!--
//対象期間チェック
function afTenpoChk()
{
	//「累計」が選択されていないか？
	if (frmKensaku.rdoGokei[1].checked == true) {
		alert("グラフを選択した場合は、検索条件に「日計」を指定してください")
		return false;
	}

	return true;
}
//-->
</script>
