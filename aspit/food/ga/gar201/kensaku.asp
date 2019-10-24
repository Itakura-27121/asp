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
'*  版数		: 001
'*  機能概要	: 検索画面を表示
'*  備考		: FCジー機能
'*  更新履歴　	: 2010/02/15 Ver 001 版数を001とする  by 弓山
'*　更新履歴　　: 2011/02/10 Rev 11.2.10 総売上表示対応 by 神田
'************************************************************************
'■ 定数宣言
Const P_CON_MAX_TENPO_NUM = 200
'変数宣言
Dim aglngOwnerKigyoCd			'FCオーナー企業コード(ﾛｸﾞｲﾝ企業)
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ

Dim agstrDefMonth				'システム日付-xTemp日(月)

Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月

'企業選択用データ
Dim agstrKigyoData()			'企業データ配列
Dim aglngKigyoCnt				'企業データ件数
Dim agstrAllKigyoCd				'全抽出企業データ

'店舗選択用データ
Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agstrTenpoDataCnt			'店舗保存配列・件数
Dim agstrTenpoData				'全店舗ｺｰﾄﾞ格納文字列

'企業データ
dim agstrGetudo
Dim agstrKitenbi

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<%	
	Call csOpenTenpoSubWinS_multiChk()'店舗選択ウィンドウ
	Call csGetCookie	'クッキー取得関数の呼び出し
	Call csSetCookie	'クッキー取得関数の呼び出し
%>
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

//cookie保存値の取得
function asjGetCookie(){
var xValue;

	// 検索条件(表示順)
	xValue = csGetCookie("SortValue");
	if ((xValue == "") || (xValue == "0")) {xValue = "1";}
	frmKensaku.hidSort.value = xValue;
	frmKensaku.rdoSort[(parseInt(xValue)-1)].checked = true;

	// 検索条件(表示金額)
	xValue = csGetCookie("UriageValue");
	if ((xValue == "") || (xValue == "0")) {xValue = "1";}
	frmKensaku.hidUriage.value = xValue;
	frmKensaku.rdoUriage[(parseInt(xValue)-1)].checked = true;
}

//cookie保存
function asjSetCookie(){

	// 検索条件(表示順)
	csSetCookie("SortValue", frmKensaku.hidSort.value);
	// 検索条件(表示金額)
	csSetCookie("UriageValue", frmKensaku.hidUriage.value);
}

-->
</script>
</head>
<%

	'店舗選択ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	'親子セレクトボックス
	Call csChgSecondListValue	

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
'*  更新履歴　: 2010/02/15 Ver 001 版数を001とする  by 弓山
'************************************************************************
	
	aglngOwnerKigyoCd   = Session("wk_ComCD")

	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の企業データ取得
	If (afGetKigyo = False) Then
		Call asErrorHTML
		Exit Sub
	End If

	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
		call asErrorHTML
		exit sub
	end if
	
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
	xSql = xSql & " WHERE M_企業.企業CD = " & aglngOwnerKigyoCd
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
	Call csGetGetudo(xstrSysDay, xstrKessanD ,xintGetudoFlg, agstrGetudo)
	'年度を検索
	Call csGetGetudoDate(agstrGetudo, xstrKessanD, xintGetudoFlg, agstrKitenbi, xTemp)
	
	'初期表示年月日を算出
	Call csGetGetudo(Format(DateAdd("d", -1 * CInt(xintDefDay), xstrSysDay), "yyyy/mm/dd"), xstrKessanD, CInt(xintGetudoFlg), agstrDefMonth)

	'正常終了
	afGetHiduke = True

End function
%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名　　: afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　    : FCｻﾞｰ企業を検索
'*  更新履歴　: 2010/02/15 Ver 001 版数を001とする  by 弓山
'************************************************************************
	Dim xIdx
	
	afGetKigyo = False
	
	'企業配列取得
	Select Case cfGetKigyoR(aglngOwnerKigyoCd, agstrKitenbi, 0, aglngKigyoCnt, agstrKigyoData, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):" & err.Description, "Error","gar201")
			agintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 1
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
'*  戻り値　　: 成功 ⇒ True、失敗 ⇒ False
'*  備考　　　:
'*  更新履歴　: 2010/02/15 Ver 001 版数を001とする  by 弓山
'************************************************************************
	Dim xSql
	Dim xIdx
	
	afGetTenpo = False
	
	'店舗配列取得
	Select Case cfGetTenpoR(aglngOwnerKigyoCd, agstrKitenbi, 0, agstrTenpoDataCnt, agstrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description, "Error","gar201")
			agintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 2
			Exit Function
			
	End Select
	
	'企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"							'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm   = "txtTenpo"							'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"							'店舗リスト店舗毎カウント JAVA格納配列名
	Call csMoveArray(agstrKigyoData, cgintFirst)				'配列セット(企業)
	Call csMoveArray(agstrTenpoDataTbl, cgintSecond)				'配列セット(店舗)
	Call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,0,0,1,2)	'Java配列セット
	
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
'*  更新履歴　: 2010/02/15 Ver 001 版数を001とする  by 弓山
'************************************************************************
	Dim apintIdx
	Dim xstrChgTenpo
	
	'企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"							'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm   = "txtTenpo"							'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"							'店舗リスト店舗毎カウント JAVA格納配列名
	Call csMoveArray(agstrKigyoData, cgintFirst)				'配列セット(企業)
	Call csMoveArray(agstrTenpoDataTbl, cgintSecond)			'配列セット(店舗)
	Call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,0,0,1,2)	'Java配列セット
	Call csChgSecondListValue
	
	'店舗セレクトボックスの生成処理
	xstrChgTenpo = "csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);"
	
%>
	<!--HTML本文開始-->
	<body onload ="csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);asjGetCookie();" onunload= "asWindowChk();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<table align=center height="100%" width="100%">
	<tr><td>
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="400px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1" nowrap>
			<input type="radio" value="1" name="rdoSort" onclick="frmKensaku.hidSort.value=1;" checked>曜日順
			<input type="radio" value="2" name="rdoSort" onclick="frmKensaku.hidSort.value=2;">金額順
			<input type="radio" value="3" name="rdoSort" onclick="frmKensaku.hidSort.value=3;">客数順
			<input type="hidden" name="hidSort" value="1">
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
					onclick="reset();csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);
					asWindowChk();asjGetCookie();">
			</td>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
			<input type="radio" value="1" name="rdoUriage" onclick="frmKensaku.hidUriage.value=1;" checked>純売上
			<input type="radio" value="2" name="rdoUriage" onclick="frmKensaku.hidUriage.value=2;">総売上
			<input type="hidden" name="hidUriage" value="1">
		</td>
	</tr>	
    <tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">対象年月</font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1" id="idTaisyo">
			<select size='1' name='TaisyoYear' style='HEIGHT: 20px; WIDTH: 55px'>
			<%	for apintIdx = cint(left(agstrGetudo,4)) - URIAGE_YEARRANGE to cint(left(agstrGetudo,4)) %>
			<%		if apintIdx = cint(left(agstrDefMonth,4)) then%>
						<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
			<%		else%>	
						<option value='<% = apintIdx %>'><%=apintIdx%></option>
			<%		end if%>			
			<%	next%>
			</select>&nbsp;年&nbsp;
			<select name='TaisyoMonth' size='1' style='HEIGHT: 20px; WIDTH: 40px'>
			<%	for apintIdx = 1 to 12 
					if apintIdx = cint(right(agstrDefMonth,2)) then%>
						<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>
			<%		else%>									
						<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>
			<%		end if%>	 	
			<%	next%>
			</select>&nbsp;月度&nbsp;
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="checkbox" name="chkBHoliday">休前日集計</td>
	</tr>
	<tr>
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">企業名(R)</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<select size="1" id="KigyoCdList" name="selKigyo" style="width:100%" align="left"
				    onchange="<%=xstrChgTenpo%>;asOnChangeSelKigyo();">
				<%Call csMakeList(agstrKigyoData,0,1,Null,False,aglngKigyoCnt)%>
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
					onclick="asOnClickSearchTenpo(<%=aglngOwnerKigyoCd%>,'<%=agstrKitenbi%>')">
		</td>	
	</tr>
	
	</table>
	</td>
	</tr>
	
	</table>	
		<input type="hidden" name="hidKigyoCd" value="<% = aglngOwnerKigyoCd %>">
		<input type="hidden" name="hidTenpoCnt" value="<% = agstrTenpoDataCnt %>">
		<input type="hidden" name="hidTenpoData" value="<% = agstrTenpoData %>">
		<input type="hidden" name="hidAllKigyoCd" value="<% = agstrAllKigyoCd%>">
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
'*  更新履歴　: 2010/02/15 Ver 001 版数を001とする  by 弓山
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gar200/error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

