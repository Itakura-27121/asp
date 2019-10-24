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
'*  ファイル名	: default.asp
'*  版数		: 001
'*  機能概要	: 検索条件入力画面を表示
'*  備考		: FCｻﾞｰ機能
'*  更新履歴	: 2010/03/31 Rev 10.3.31 新規作成 by oisi
'*				: Rev 12.5.21 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*				: 2012/08/27 Rev 12.8.27 集計分類別出力機能追加　by 酒匂
'*				: 2012/12/14 Rev 12.12.14 帳票のポップアップ機能追加　by 渡邉
'************************************************************************

	'■ 変数宣言
	Dim apintErrCd				'ｴﾗｰ処理ｺｰﾄﾞ
	Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
	Dim aplngLogonTenpoCd		'ﾛｸﾞｵﾝ店舗CD
	Dim apstrKitenbi			'基点日
	Dim apstrGetsudoLastDate	'月度最終日
	Dim apblnFlgBumonExsist		'部門存在フラグ
	Dim apblnFlgSyukeiBunruiExsist		'集計分類存在ﾌﾗｸﾞ
	Dim apstrLblShiireDate		'仕入日ラベル
	'企業選択用データ
	Dim aparrKigyoDataTbl()
	Dim apintKigyoDataCnt
	'店舗選択用データ
	Dim aparrTenpoDataTbl()
	Dim apintTenpoDataCnt

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_StyleSheet %>">
<script Language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

// 店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}

// 対象日チェック(プレビューボタン押下時)
function afTaishobiChk()
{
	// 日付の妥当性チェック
	<% csChkDate "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day" %>
	<% csChkDate "document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>

	// 大小比較チェック
	<% csDatecompare "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day","document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>
	
	// 明細出力チェック
	if ((frmKensaku.hidGokei.value == 1) && (frmKensaku.hidChiku.value == 1) && (frmKensaku.hidMeisai.value==3)) {
		alert("表示単位は全て無は選択できません");
		return false;
	}
	
	return true;
}

// 曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day","YoubiFrom" %>
	return true;
}
function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day","YoubiTo" %>
	return true;
}

// 店舗セレクトボックスを『選択なし』のみ選択状態にする
function asTenpoListNoSelect()
{
	var i
	for (i = 0; i < frmKensaku.selTenpoList.length - 1; i++) {
		frmKensaku.selTenpoList.options[i].selected = (frmKensaku.selTenpoList.options[i].value == "NOSELECT");
	}
}
// リセットボタン押下時処理
function asOnClickReset()
{
	frmKensaku.reset();
	afGetYoubiFrom();
	afGetYoubiTo();
	afjWinClose();
	asTenpoListNoSelect();
	idChikukei.innerText='地区計'
}

// 店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vOwnerKigyoCd, vKitenbi)
{	
	afjWinClose();
	var jKigyouCd = frmKensaku.selKigyoList.options[frmKensaku.selKigyoList.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpoList', vOwnerKigyoCd, vKitenbi, 9, 2, jKigyouCd, undefined, 12)
}

// ポップアップ確認処理
function afPopChk()
{
	var xintPop       = frmKensaku.hidPop.value;
	// Cookieに値の設定
	csSetCookie("DefaultPop"      , xintPop);
	
	// ポップアップ確認
	if (frmKensaku.hidPop.value==1){
		return false;
	}
	return true;
}

// デフォルト値の設定
function asGetDefaultValue()
{	
	// Cookieより値の取得
	var xintPop       = csGetCookie("DefaultPop");
	
	// 規定値
	if (xintPop       == "") {xintPop = 0};
	
	// ポップアップ確認
	if (frmKensaku.chkPop != undefined) {
		if (xintPop == 0) {	
			frmKensaku.chkPop.checked = false;
			frmKensaku.chkPop.value = xintPop;
			frmKensaku.hidPop.value=0;
		} else {
			frmKensaku.chkPop.checked = true;
			frmKensaku.chkPop.value = xintPop;
			frmKensaku.hidPop.value=1;
		} 
	}
}

//-->
</script>
</head>
<%
	'店舗検索ｳｨﾝﾄﾞｳ関数の呼出
	Call csOpenTenpoSubWinS_multiChk()
	
	'親子ｾﾚｸﾄﾎﾞｯｸｽ関数の呼出
	Call csChgSecondListValue
	
	'クッキー操作関数の呼出
	Call csGetCookie
	Call csSetCookie
	
	'主処理
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名		: Sub asMain() 
'*  版数		: 001
'*  機能概要	: メイン処理
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2010/03/31 Rev 10.3.31 新規作成 by oisi
'*				: 2012/08/27 Rev 12.8.27 集計分類別出力機能追加　by 酒匂
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'セッション値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngLogonTenpoCd = CLng(Trim(CStr(Session("wk_BrcCD"))))

	'月度初日、月度最終日取得
	If Not afGet_Kessan() Then
		Call asErrorHTML()
		Exit Sub
	End If
    
    '企業情報取得	
	If Not afGetKigyoM() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'M_店舗を検索し、データを配列に格納
	If Not afGet_TenpoM() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'部門存在チェック
	If Not afGet_BumonM() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'集計分類存在チェック
	If Not afGet_SyukeiBunruiM() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'仕入日ラベル取得
	If Not afGetLblShiireDate() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'HTML作成
	Call asMakeHTML
	
End Sub


Function afGet_Kessan()
'************************************************************************
'*  関数名      : Function afGet_Kessan()
'*  版数        : 002
'*  機能概要    : 月度初日、月度最終日取得
'*  引数        : 無し
'*  戻り値      : True:成功  False:失敗
'*  備考        : 
'*  更新履歴	: 2010/03/31 Rev 10.3.31 新規作成 by oisi
'************************************************************************
	Dim xSql
	Dim xstrTemp()
	Dim xintTemp
	Dim xstrMonth
	Dim xstrSysDate
	
	afGet_Kessan = False
	
	xstrSysDate = Left(cfSetDatetime(), 10)
	
	'決算日・月度ﾌﾗｸﾞ取得
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aplngLogonKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTemp, xstrTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGet_Kessan(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr072")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			exit Function
	End Select
	
	Call csGetGetudo(xstrSysDate, xstrTemp(0,0), xstrTemp(1,0), xstrMonth)
	Call csGetGetudoDate(xstrMonth, xstrTemp(0,0), xstrTemp(1,0), apstrKitenbi, apstrGetsudoLastDate)
	
	'正常終了
	afGet_Kessan = True
	
End Function


Function afGetKigyoM()
'************************************************************************
'*  関数名　　	: Function afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True:成功  False:失敗
'*  備考　　　	: FCｼﾞｰ企業を検索
'*  更新履歴	: 2010/03/31 Rev 10.3.31 新規作成 by oisi
'************************************************************************
	
	afGetKigyoM = False
	
	'企業配列取得
	Select Case cfGetKigyoE(aplngLogonKigyoCd, apstrKitenbi, 0, apintKigyoDataCnt, aparrKigyoDataTbl, True)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr072")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 1
			Exit Function
	End Select
	
	'正常終了
	afGetKigyoM = True

End Function


Function afGet_TenpoM()
'************************************************************************
'*  関数名      : Function afGet_TenpoM()
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ取得
'*  引数        : 無し
'*  戻り値      : True:成功  False:失敗
'*  備考        : 
'*  更新履歴	: 2010/03/31 Rev 10.3.31 新規作成 by oisi
'************************************************************************
	Dim xIdx
	
	afGet_TenpoM = False
	
	'店舗配列取得
	Select Case cfGetTenpoE(aplngLogonKigyoCd, apstrKitenbi, "", apintTenpoDataCnt, aparrTenpoDataTbl, True)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number,"afGet_TenpoM(kensaku.asp):店舗配列取得エラー" & err.Description & ")", "Error", "gsr072")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 3
			Exit Function
	End Select
	
	'企業 - 店舗セレクトボックスの関連を作成	
	cgstrSecondValueNm	= "valTenpo"								'リストボックスVALUE JavaScript格納配列名
	cgstrSecondTextNm   = "txtTenpo"								'リストボックスTEXT JavaScript格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'リストカウント JavaScript格納配列名
	Call csMoveArray(aparrKigyoDataTbl,cgintFirst)					'配列セット(第１コンボボックス用：企業)
	Call csMoveArray(aparrTenpoDataTbl,cgintSecond)					'配列セット(第２コンボボックス用：店舗)
	Call csMakeSecondArray(SQL_SUCCESS,apintKigyoDataCnt,2,3,1,2)	'JavaScript配列セット
	
	'正常終了
	afGet_TenpoM = True
		
End Function


Function afGet_BumonM()
'************************************************************************
'*  関数名      : Function afGet_BumonM()
'*  版数        : 001
'*  機能概要    : 部門マスタ存在チェック
'*  引数        : 無し
'*  戻り値      : True:成功  False:失敗
'*  備考        : 
'*  更新履歴	: 2010/03/31 Rev 10.3.31 新規作成 by oisi
'************************************************************************
	Dim xSql
	Dim xTemp
	
	afGet_BumonM = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 部門CD"
	xSql = xSql & "  FROM M_部門 "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_部門.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND M_部門.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " WHERE (   M_店舗.企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "        OR FCｻﾞｰ企業CD   = " & aplngLogonKigyoCd
	xSql = xSql & "       )"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, True)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGet_BumonM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr072")
			Exit Function
		Case SQL_DATA_NONE
			apblnFlgBumonExsist = False
		Case SQL_SUCCESS
			apblnFlgBumonExsist = True
	End Select
	
	'正常終了
	afGet_BumonM = True
	
End Function

Function afGet_SyukeiBunruiM()
'************************************************************************
'*  関数名      : Function afGet_SyukeiBunruiM()
'*  版数        : 001
'*  機能概要    : 集計分類マスタ存在チェック
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴	: 2012/08/27 Rev 12.8.27 集計分類別出力機能追加　by 酒匂
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGet_SyukeiBunruiM = False
	
	'M_集計分類検索
	xSql = ""
	xSql = xSql & "SELECT 集計分類CD"
	xSql = xSql & "  FROM M_集計分類"
	xSql = xSql & " WHERE 企業CD in " 
	xSql = xSql & "   (SELECT distinct 企業CD FROM M_店舗 "
	xSql = xSql & "      WHERE 企業CD = " & aplngLogonKigyoCd & " OR FCｻﾞｰ企業CD = " & aplngLogonKigyoCd & ")"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGet_SyukeiBunruiM(list.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr070")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apblnFlgSyukeiBunruiExsist = False
		Case SQL_SUCCESS
			apblnFlgSyukeiBunruiExsist = True
	End Select
	
	'正常終了
	afGet_SyukeiBunruiM = True
	
End Function

Function afGetLblShiireDate()
'************************************************************************
'*  関数名      : Function asGetLblShiireDate()
'*  機能概要    : 仕入日ラベル取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.5.21 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblShiireDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=3"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='仕入日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblShiireDate(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr070")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apstrLblShiireDate = "仕入日"
		Case SQL_SUCCESS
			apstrLblShiireDate = xTemp
	End Select
	
	'正常終了
	afGetLblShiireDate = True
	
End Function

Sub asMakeHTML()
'************************************************************************
'*  関数名		: Sub asMakeHTML() 
'*  版数		: 001
'*  機能概要	: HTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2010/03/31 Rev 10.3.31 新規作成 by oisi
'*				: 2012/12/13 Rev 12.12.13 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
	Dim xIdx
	Dim xWidth1
	Dim xWidth2
	Dim xWidth3
	Dim xWidth4
	Dim xChgSelTenpo
	Dim xintY_Start	'選択可能年(開始)
	Dim xintY_End	'選択可能年(終了)
	Dim xintY_From	'仕入年From
	Dim xintM_From	'仕入月From
	Dim xintD_From	'仕入日From
	Dim xintY_To	'仕入年To
	Dim xintM_To	'仕入月To
	Dim xintD_To	'仕入日To

	'年算出
	xintY_Start = DatePart("yyyy", DateAdd("yyyy", -2, Now))
	xintY_End   = DatePart("yyyy", DateAdd("yyyy", 2, Now))
	xintY_From  = CInt(Left(apstrKitenbi, 4))
	xintM_From  = CInt(Mid(apstrKitenbi, 6, 2))
	xintD_From  = CInt(Right(apstrKitenbi, 2))
	xintY_To    = CInt(Left(apstrGetsudoLastDate, 4))
	xintM_To    = CInt(Mid(apstrGetsudoLastDate, 6, 2))
	xintD_To    = CInt(Right(apstrGetsudoLastDate, 2))
	
	'店舗セレクトボックスの生成処理
	xChgSelTenpo = "csChgSecondListValue(frmKensaku.selTenpoList, frmKensaku.selKigyoList.selectedIndex, null, false, true, valTenpo, txtTenpo, cntTenpo);asTenpoListNoSelect();"
	
	'表の横幅を設定
	xWidth1 = 110
	xWidth2 = 180
	xWidth3 = 70
	xWidth4 = 100
	
%>
<body onload="afGetYoubiFrom();afGetYoubiTo();asGetDefaultValue();<%= xChgSelTenpo%>" onunload="afjWinClose();">
<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	<table align="center" height="100%" width="100%">
	<tr>
		<td>
			<table align="center" width="<%= xWidth1+xWidth2+xWidth3+xWidth4%>px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
			<%'----- 仕入日 -----%>
			<tr>
				<td nowrap width="<%= xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white"><% = apstrLblShiireDate %></font>
				</td>
				<td nowrap width="<%= xWidth2+xWidth3+xWidth4%>px" colspan="3" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<select size="1" name="TaishoFrom_Year" style="height:20px; width:55px" onChange="afGetYoubiFrom()">
						<%For xIdx = xintY_Start To xintY_End%>
						<option value="<%= xIdx%>" <%If xIdx = xintY_From Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>年
					<select size="1" name="TaishoFrom_Month" style="height:20px; width:40px" onChange="afGetYoubiFrom()">
						<%For xIdx = 1 To 12%>
						<option value="<%= Right("0" & xIdx, 2)%>" <%If xIdx = xintM_From Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>月
					<select size="1" name="TaishoFrom_Day" style="height:20px; width:40px" onChange="afGetYoubiFrom()">
						<%For xIdx = 1 To 31%>
						<option value="<%= Right("0" & xIdx, 2)%>" <%If xIdx = xintD_From Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>日
					<font id="YoubiFrom"></font>&nbsp;～　<br>
					<select size="1" name="TaishoTo_Year" style="height:20px; width:55px" onChange="afGetYoubiTo()">
						<%For xIdx = xintY_Start To xintY_End%>
						<option value="<%= xIdx%>" <%If xIdx = xintY_To Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>年
					<select size="1" name="TaishoTo_Month" style="height:20px; width:40px" onChange="afGetYoubiTo()">
						<%For xIdx = 1 To 12%>
						<option value="<%= Right("0" & xIdx, 2)%>" <%If xIdx = xintM_To Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>月
					<select size="1" name="TaishoTo_Day" style="height:20px; width:40px" onChange="afGetYoubiTo()">
						<%For xIdx = 1 To 31%>
						<option value="<%= Right("0" & xIdx, 2)%>" <%If xIdx = xintD_To Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>日
					<font id="YoubiTo"></font>
				</td>
			</tr>
			<%'----- 集計単位(hidSyukeiTani = 0:大分類 1:集計分類) -----%>
			<input type="hidden" name="hidSyukeiTani" value="0">
			<%If apblnFlgSyukeiBunruiExsist Then%>
			<tr>
				<td nowrap width="<%=xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">集計単位</font>
				</td>
				<td nowrap width="<%=xWidth2+xWidth3+xWidth4%>px" colspan="3" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<label for="radSyukeiTani_0">
						<input type="radio" name="radSyukeiTani" id="radSyukeiTani_0" value="0" onclick="frmKensaku.hidSyukeiTani.value='0';" checked>大分類
					</label>
					<label for="radSyukeiTani_1">
						<input type="radio" name="radSyukeiTani" id="radSyukeiTani_1" value="1" onclick="frmKensaku.hidSyukeiTani.value='1';">集計分類
					</label>
				</td>
			</tr>
			<%End If%>		
			<%'----- 出力単位(hidTani = 0:地区計 1:業態計) -----%>
			<input type="hidden" name="hidTani" value="0">
			<tr>
				<td nowrap width="<%= xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">出力単位</font>
				</td>
				<td nowrap  width="<%= xWidth2+xWidth3%>px" colspan="2" bgcolor="<% = PURCHASE_TABLE_FIELD %>" style="border-right:none">
					<label for="radTani_0">
						<input type="radio" name="radTani" id="radTani_0" value="0" onclick="frmKensaku.hidTani.value='0';idChikukei.innerText='地区計'" checked>地区別
					</label>
					<label for="radTani_1">
						<input type="radio" name="radTani" id="radTani_1" value="1" onclick="frmKensaku.hidTani.value='1';idChikukei.innerText='業態計'">業態別
					</label>
				</td>
				<td nowrap width="<%= xWidth4%>px" align="center" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<input type="button" value="入力リセット" style="height:23px; width:100%;" onclick="asOnClickReset();<%= xChgSelTenpo%>">						
				</td>
			</tr>
			<%'----- 明細(hidMeisai = 0:店舗 1:部門 2:店舗/部門 3:無) -----%>
			<input type="hidden" name="hidMeisai" value="0">
			<tr>
				<td nowrap width="<%= xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">明細<%If apblnFlgBumonExsist Then Response.Write("単位") End If%></font>
				</td>
				<td nowrap width="<%= xWidth2+xWidth3+xWidth4%>px" colspan="3" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<label for="rdoBumon_0">
						<input type="radio" name="rdoBumon" id="rdoBumon_0" value="0" onclick="frmKensaku.hidMeisai.value=0" checked>店舗
					</label>
					<%If apblnFlgBumonExsist Then%>
					<label for="rdoBumon_1">
						<input type="radio" name="rdoBumon" id="rdoBumon_1" value="1" onclick="frmKensaku.hidMeisai.value=1">部門
					</label>
					<label for="rdoBumon_2">
						<input type="radio" name="rdoBumon" id="rdoBumon_2" value="2" onclick="frmKensaku.hidMeisai.value=2">店舗/部門
					</label>
					<%End If%>
					<label for="rdoBumon_3">
						<input type="radio" name="rdoBumon" id="rdoBumon_3" value="3" onclick="frmKensaku.hidMeisai.value=3">無
					</label>
				</td>
			</tr>
			<%'----- 地区計/総合計(hidChiku = 0:有 1:無, hidGokei = 0:有 1:無) -----%>
			<input type="hidden" name="hidChiku" value="0">
			<input type="hidden" name="hidGokei" value="0">
			<tr>
				<td nowrap width="<%= xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white" id="idChikukei">地区計</font>
				</td>
				<td nowrap width="<%= xWidth2%>px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
					<label for="rdoChiku_0">
						<input type="radio" name="rdoChiku" id="rdoChiku_0" value="0" onclick="frmKensaku.hidChiku.value=0" checked>有
					</label>
					<label for="rdoChiku_1">
						<input type="radio" name="rdoChiku" id="rdoChiku_1" value="1" onclick="frmKensaku.hidChiku.value=1">無
					</label>
				</td>
				<td nowrap width="<%= xWidth3%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">総合計</font>
				</td>
				<td nowrap width="<%= xWidth4%>px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
					<label for="rdoGokei_0">
						<input type="radio" name="rdoGokei" id="rdoGokei_0" onclick="frmKensaku.hidGokei.value='0';" value="0" checked>有
					</label>
					<label for="rdoGokei_1">
						<input type="radio" name="rdoGokei" id="rdoGokei_1" onclick="frmKensaku.hidGokei.value='1';" value="1">無
					</label>
				</td>
			</tr>
			<%'----- 科目集計(hidKamoku = 0:有(科目構成比) 1:有 2:無) -----%>		
			<input type="hidden" name="hidKamoku" value="2">
			<tr>
			    <td nowrap width="<%= xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			    	<font color="white">科目集計(構成比)</font>
			    </td>
			    <td nowrap width="<%= xWidth2+xWidth3+xWidth4%>px" colspan="3" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			    	<label for="rdoKamoku_0">
			    		<input type="radio" name="rdoKamoku" id="rdoKamoku_0" value="0" onclick="frmKensaku.hidKamoku.value=0" >有(科目構成比)
			    	</label>
			    	<label for="rdoKamoku_1">
			    		<input type="radio" name="rdoKamoku" id="rdoKamoku_1" value="1" onclick="frmKensaku.hidKamoku.value=1" >有
			    	</label>
			    	<label for="rdoKamoku_2">
			    		<input type="radio" name="rdoKamoku" id="rdoKamoku_2" value="2" onclick="frmKensaku.hidKamoku.value=2" checked>無
			    	</label>
			    </td>
			</tr>
			<%'----- 企業選択(selKigyoList = 0:選択なし それ以外:選択企業CD) -----%>
			<tr>
			    <td nowrap width="<%= xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			        <font color="white">企業名(E)</font>
			    </td>
			    <td nowrap width="<%= xWidth2+xWidth3+xWidth4%>px" colspan="3" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
				    <select size="1" id="KigyoCdList" name="selKigyoList" style="width:100%" align="left" onchange="afjWinClose();<%= xChgSelTenpo%>">
			            <%Call csMakeList(aparrKigyoDataTbl, 0, 1, Null, False, apintKigyoDataCnt)%>
			        </select>
			    </td>
			</tr>
			<%'----- 店舗選択(selTenpoList = NOSELECT:選択なし それ以外:選択店舗CD) -----%>	
			<tr>
				<td nowrap width="<%= xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">店舗名</font>
				</td>
				<td nowrap width="<%= xWidth2+xWidth3%>px" colspan="2" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<select size="3" id="TenpoCdList" name="selTenpoList" style="width:100%" align="left" multiple>
					</select>
				</td>	
				<td nowrap width="<%= xWidth4%>px" align="center" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" onclick="asOnClickSearchTenpo(<%= aplngLogonKigyoCd%>,'<%=apstrKitenbi%>');">
				</td>
			</tr>
			<%'----- 出力方法(hidPop = 0:通常 1:ポップアップ) -----%>	
			<input type="hidden" name="hidPop" value="0">
			<tr>
				<td nowrap width="<%=xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">出力方法</font>
				</td>
				<td nowrap width="<%=xWidth2+xWidth3+xWidth4%>px" colspan="3" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<label for="chkPop_0">
						<input type="checkbox" name="chkPop" id="chkPop_0" onclick="if(chkPop.checked==true){frmKensaku.hidPop.value=1}else{frmKensaku.hidPop.value=0};">ポップアップ
					</label>
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidSessionId" value="<% = Session.SessionID %>">
	<input type="hidden" name="hidUserId"    value="<% = Session("LogonID") %>">
	<input type="hidden" name="hidKigyoCd"   value="<% = aplngLogonKigyoCd %>">
	<input type="hidden" name="hidTenpoCd"   value="<% = aplngLogonTenpoCd %>">
	<input type="hidden" name="hidKitenbi"   value="<% = apstrKitenbi %>">
	<input type="hidden" name="hidTenpoKbn"  value="1">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名		: Sub asErrorHTML() 
'*  版数		: 001
'*  機能概要	: エラーHTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2010/03/31 Rev 10.3.31 新規作成 by oisi
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "../gsr070/error.asp?errorCd=<% = apintError %>";
}
-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>
