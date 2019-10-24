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
'*  ファイル名	: kensaku.asp
'*  機能概要	: 検索条件入力画面を表示
'*  備考		:
'*  更新履歴	: 2001/01/17 Ver 001 ?A???d001?A?・?e  by ?a?J
'*				: 2001/05/01 Ver 002 ?u?IO?￣A?E???I?I?X?@by ?c??
'*				: 2001/05/23 Ver 003 ?d?u?u?I?Z?o?u?@?d?C?3?@by ?a?J
'*				: 2003/10/02 Rev 3.10.2 部門別対応　By 山村
'*				: 2009/02/19 Ver 9.2.19 イートアンド対応 by 北原
'*				: 2010/03/31 Rev 10.3.31 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能対応 by oisi
'*				: Rev 12.5.21 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*				: 2012/08/27 Rev 12.8.27 集計分類別出力機能追加　by 酒匂
'*				: 2012/12/12 Rev 12.12.12 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
	
	'■ 変数宣言
	Dim apintErrCd				'エラー処理コード
	Dim aplngLogonKigyoCd		'ログオン企業コード
	Dim aplngLogonTenpoCd		'ログオン店舗コード
	Dim apstrTenpoKbn			'店舗区分(0:店舗 1:本部)
	Dim apblnFlgBumonExsist		'部門存在ﾌﾗｸﾞ
	Dim apblnFlgSyukeiBunruiExsist		'集計分類存在ﾌﾗｸﾞ
	Dim apstrKitenbi			'基点日
	Dim apstrGetsudoLastDate	'月度最終日
	Dim apstrLblShiireDate		'仕入日ラベル
	'店舗選択用変数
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
	<% csChkDate "frmKensaku.TaishoFrom_Year","frmKensaku.TaishoFrom_Month","frmKensaku.TaishoFrom_Day" %>
	<% csChkDate "frmKensaku.TaishoTo_Year","frmKensaku.TaishoTo_Month","frmKensaku.TaishoTo_Day" %>

	// 大小比較チェック
	<% csDatecompare "frmKensaku.TaishoFrom_Year","frmKensaku.TaishoFrom_Month","frmKensaku.TaishoFrom_Day","frmKensaku.TaishoTo_Year","frmKensaku.TaishoTo_Month","frmKensaku.TaishoTo_Day" %>
	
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
	<% csGetDayname "frmKensaku.TaishoFrom_Year","frmKensaku.TaishoFrom_Month","frmKensaku.TaishoFrom_Day","YoubiFrom" %>
	return true;
}
function afGetYoubiTo()
{
	<% csGetDayname "frmKensaku.TaishoTo_Year","frmKensaku.TaishoTo_Month","frmKensaku.TaishoTo_Day","YoubiTo" %>
	return true;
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


// リセットボタン押下時処理
function asOnClickReset()
{
	frmKensaku.reset();
	afGetYoubiFrom();
	afGetYoubiTo();
	afjWinClose();
	if (document.getElementById("idChikukei") != undefined) {
		idChikukei.innerText='地区計'
	}
}

//-->
</script>
</head>

<%
	'店舗検索ｳｨﾝﾄﾞｳ関数の呼出
	Call csOpenTenpoSubWinS_multiChk
	
	'クッキー操作関数の呼出
	Call csGetCookie
	Call csSetCookie
	
	'主処理
	Call asMain()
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
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
	
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngLogonTenpoCd = CLng(Trim(CStr(Session("wk_BrcCD"))))

	'店舗区分を取得
	If Not afGetTenpoKbn() Then
		Call asErrorHTML
		Exit Sub
	End If
    
    '月度初日、月度最終日取得
	If Not afGet_Kessan() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
    '検索条件の店舗データ取得
	If Not afGetTenpo() Then
		Call asErrorHTML
		Exit Sub
	End If
    
	'部門存在チェック
	If Not afGet_BumonM() Then
		Call asErrorHTML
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


Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/03/24 Ver 001 版数を001とする by 樋野
'************************************************************************
	Dim xSql

	afGetTenpoKbn = False

	'店舗ｺｰﾄﾞが本部か店舗か判断
	xSql = ""
	xSql = xSql & "SELECT 店舗区分"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "   AND 店舗CD = " & aplngLogonTenpoCd
	'SQL実行
	Select Case cfGetSearchData(xSql, apstrTenpoKbn, True)
		Case SQL_NG
			call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr070")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 3
			Exit Function
	End Select
	
	'正常終了
	afGetTenpoKbn = True

End Function


Function afGet_Kessan()
'************************************************************************
'*  関数名      : Function afGet_Kessan()
'*  版数        : 002
'*  機能概要    : 月度初日、月度最終日取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : 2010/03/24 Ver 001 版数を001とする  by 樋野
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
			Call csOutputLogTxt(err.number, "afGet_Kessan(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr070")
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


Function afGetTenpo()
'************************************************************************
'*  関数名      : Function afGetTenpo()
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴	: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*				: 2009/02/19 Ver 9.2.19 閉店店舗対応 by 北原
'************************************************************************
	
	afGetTenpo = False
	
	'本部ﾛｸﾞｵﾝ以外の場合、店舗検索を実行しない
	If apstrTenpoKbn <> "1" Then
		afGetTenpo = True
		Exit Function
	End If
	
	'店舗配列取得
	Select Case cfGetTenpo(aplngLogonKigyoCd, apstrKitenbi, "", apintTenpoDataCnt, aparrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number,"afGetTenpo(kensaku.asp):店舗配列取得エラー" & err.Description & ")", "Error", "gsr070")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE, SQL_DATA_DEL
			apintErrCd = 3
			Exit Function
	End Select
	
	'正常終了
	afGetTenpo = True
	
End Function


Function afGet_BumonM()
'************************************************************************
'*  関数名      : Function afGet_BumonM()
'*  版数        : 001
'*  機能概要    : 部門マスタ存在チェック
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : 2003/10/02 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGet_BumonM = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 部門CD"
	xSql = xSql & "  FROM M_部門"
	xSql = xSql & " WHERE 企業CD=" & aplngLogonKigyoCd
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGet_BumonM(list.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr070")
			apintErrCd = 99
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
	xSql = xSql & " WHERE 企業CD=" & aplngLogonKigyoCd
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
'*  更新履歴    : Rev 12.5.21 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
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
'*  機能概要	: HTML文作成
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*				: 2001/03/28 Ver 002 初期日付の変更 By 山村
'*				: 2009/03/09 Ver 9.2.19 イートアンド対応 by 北原
'*				: Rev 12.5.21 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*				: 2012/08/27 Rev 12.8.27 集計分類別出力機能追加　by 酒匂
'*				: 2012/12/12 Rev 12.12.12 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
	Dim xIdx
	Dim xWidth1
	Dim xWidth2
	Dim xWidth3
	Dim xWidth4
	Dim xintY_Start	'選択可能年(開始)
	Dim xintY_End	'選択可能年(終了)
	Dim xintY_From	'仕入年From
	Dim xintM_From	'仕入月From
	Dim xintD_From	'仕入日From
	Dim xintY_To	'仕入年To
	Dim xintM_To	'仕入月To
	Dim xintD_To	'仕入日To
	Dim xColspan

	'年算出
	xintY_Start = DatePart("yyyy", DateAdd("yyyy", -2, Now))
	xintY_End   = DatePart("yyyy", DateAdd("yyyy", 2, Now))
	xintY_From  = CInt(Left(apstrKitenbi, 4))
	xintM_From  = CInt(Mid(apstrKitenbi, 6, 2))
	xintD_From  = CInt(Right(apstrKitenbi, 2))
	xintY_To    = CInt(Left(apstrGetsudoLastDate, 4))
	xintM_To    = CInt(Mid(apstrGetsudoLastDate, 6, 2))
	xintD_To    = CInt(Right(apstrGetsudoLastDate, 2))
	
	'apblnFlgBumonExsist = False
	'apstrTenpoKbn = "0"
	'apblnFlgSyukeiBunruiExsist = false
	
	'表の横幅を設定
'	If (apstrTenpoKbn <> "1") And (apblnFlgBumonExsist = False) Then
'		'入力リセットボタンが表の外に表示される場合
'		xWidth1 = 110
'		xWidth2 = 180
'		xWidth3 = 20
'		xWidth4 = 50
'	Else
'		xWidth1 = 110
'		xWidth2 = 180
'		xWidth3 = 70
'		xWidth4 = 100
'	End If

	xWidth1 = 110
	xWidth2 = 180
	xWidth3 = 70
	xWidth4 = 100	
	
%>
<body onload="afGetYoubiFrom();afGetYoubiTo();asGetDefaultValue();" onunload="afjWinClose();">
<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	<table align="center" height="100%" width="100%">
	<tr>
		<td>
			<table ALIGN="center" width="<%=xWidth1+xWidth2+xWidth3+xWidth4%>px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
			<%'----- 仕入日 -----%>
			<tr>
				<td nowrap width="<%=xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
					<font color="white"><% = apstrLblShiireDate %></font>
				</td>
				<td nowrap width="<%=xWidth2+xWidth3%>px" colspan="2" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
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
				<td nowrap width="<%=xWidth4%>px" align="center" colspan="1" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<input type="button" value="入力リセット" style="height:23px; width:100%" onclick="asOnClickReset();" id=button1 name=button1>						
				</td>
			</tr>
			<%'----- 集計単位(hidSyukeiTani = 0:大分類 1:集計分類) -----%>
			<input type="hidden" name="hidSyukeiTani" value="0">
			<%If apblnFlgSyukeiBunruiExsist Then%>
			<tr>
				<td nowrap width="<%=xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">集計単位</font>
				</td>
				<td nowrap width="<%=xWidth2+xWidth3%>px" colspan="3" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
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
			<%If apstrTenpoKbn = "1" Then%>
			<tr>
				<td nowrap width="<%=xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">出力単位</font>
				</td>
				<td nowrap width="<%=xWidth2+xWidth3+xWidth4%>px" colspan="3" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<label for="radTani_0">
						<input type="radio" name="radTani" id="radTani_0" value="0" onclick="frmKensaku.hidTani.value='0';idChikukei.innerText='地区計'" checked>地区別
					</label>
					<label for="radTani_1">
						<input type="radio" name="radTani" id="radTani_1" value="1" onclick="frmKensaku.hidTani.value='1';idChikukei.innerText='業態計'">業態別
					</label>
				</td>
<!--				<td nowrap width="<%=xWidth4%>px" align="center" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<input type="button" value="入力リセット" style="height:23px; width:100%" onclick="asOnClickReset();">						
				</td>
			</tr>
-->			
			<%End If%>
			<%'----- 明細(hidMeisai = 0:店舗 1:部門 2:店舗/部門 3:無) -----%>
			<input type="hidden" name="hidMeisai" value="0">
			<%If apstrTenpoKbn = "1" Then%>
			<tr>
				<td nowrap width="<%=xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">明細<%If apblnFlgBumonExsist Then Response.Write("単位") End If%></font>
				</td>
				<td nowrap width="<%=xWidth2+xWidth3+xWidth4%>px" colspan="3" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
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
			<%ElseIf apblnFlgBumonExsist Then%>
			<tr>
			    <td nowrap width="<%=xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			    	<font color="white">明細単位</font>
			    </td>
			    <td nowrap width="<%=xWidth2+xWidth3%>px" colspan="3" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			    	<label for="rdoBumon_0">
			    		<input type="radio" name="rdoBumon" id="rdoBumon_0" value="0" onclick="frmKensaku.hidMeisai.value=0" checked>店舗
			    	</label>
			    	<label for="rdoBumon_1">
			    		<input type="radio" name="rdoBumon" id="rdoBumon_1" value="1" onclick="frmKensaku.hidMeisai.value=1">部門
			    	</label>
			    	<label for="rdoBumon_2">
			    		<input type="radio" name="rdoBumon" id="rdoBumon_2" value="2" onclick="frmKensaku.hidMeisai.value=2">店舗/部門
			    	</label>
			    </td>
<!--			    <td  nowrap width="<%=xWidth4%>px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" align="center" >
			    	<input type="button" value="入力リセット" style="height:26px; width:100%" onclick="asOnClickReset();">
			    </td>
-->
			</tr>
			<%End If%>
			<%'----- 地区計/総合計(hidChiku = 0:有 1:無, hidGokei = 0:有 1:無) -----%>
			<%If apstrTenpoKbn = "1" Then%>
			<input type="hidden" name="hidChiku" value="0">
			<input type="hidden" name="hidGokei" value="0">
			<tr>
				<td nowrap width="<%=xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white" id="idChikukei">地区計</font>
				</td>
				<td nowrap width="<%=xWidth2%>px" colspan="1" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
					<label for="rdoChiku_0">
						<input type="radio" name="rdoChiku" id="rdoChiku_0" value="0" onclick="frmKensaku.hidChiku.value=0" checked>有
					</label>
					<label for="rdoChiku_1">
						<input type="radio" name="rdoChiku" id="rdoChiku_1" value="1" onclick="frmKensaku.hidChiku.value=1">無
					</label>
				</td>
				<td nowrap width="<%=xWidth3%>px"  colspan="1" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">総合計</font>
				</td>
				<td nowrap width="<%=xWidth4%>px"  colspan="1" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
					<label for="rdoGokei_0">
						<input type="radio" name="rdoGokei" id="rdoGokei_0" value="0" onclick="frmKensaku.hidGokei.value=0" checked>有
					</label>
					<label for="rdoGokei_1">
						<input type="radio" name="rdoGokei" id="rdoGokei_1" value="1" onclick="frmKensaku.hidGokei.value=1">無
					</label>
				</td>
			</tr>
			<%Else%>
			<input type="hidden" name="hidChiku" value="1">
			<input type="hidden" name="hidGokei" value="1">
			<%End If%>
			<%'----- 科目集計(hidKamoku = 0:有(科目構成比) 1:有 2:無) -----%>
			<input type="hidden" name="hidKamoku" value="2">
			<%If apstrTenpoKbn = "1" Then%>
			<tr>
			    <td nowrap width="<%=xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			    	<font color="white">科目集計(構成比)</font>
			    </td>
			    <td nowrap width="<%=xWidth2+xWidth3+xWidth4%>px" colspan="3" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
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
			<%End If%>
			<%'----- 店舗選択(selTenpoList = NOSELECT:選択なし それ以外:選択店舗CD) -----%>	
			<%If apstrTenpoKbn = "1" Then%>
			<tr>
				<td nowrap width="<%=xWidth1%>px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">店舗名</font>
				</td>
				<td nowrap width="<%=xWidth2+xWidth3%>px" colspan="2" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<select size="3" name="selTenpoList" style="width:100%" multiple>
						<option selected value="NOSELECT">選択無し</option>
						<%For xIdx = 0 To apintTenpoDataCnt-1%>
						<option value="<% = aparrTenpoDataTbl(0,xIdx) %>"><% = aparrTenpoDataTbl(1,xIdx) %></option>
						<%Next%>
					</select>
				</td>	
				<td nowrap width="<%=xWidth4%>px" align="center" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<input type="button" name="btnTenpo" value="店舗検索" style="width:100%" onclick="afjWinClose();csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpoList',<%=aplngLogonKigyoCd%>,'<%=apstrKitenbi%>',9,0);">
				</td>
			</tr>
			<%Else%>
			<input type="hidden" name="selTenpoList" value="<% = aplngLogonTenpoCd%>">
			<%End If%>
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
		<td>
			<%If (apstrTenpoKbn <> "1") And (apblnFlgBumonExsist = False) Then%>
<!--			<table ALIGN="center" border="0" cellspacing="0" cellpadding="0"> 
			<tr>
				<input type="button" value="入力リセット" style="height:26px; width:80px" onclick="asOnClickReset();">
			</tr>
			<tr><td></td></tr>
			<tr><td></td></tr>
			</table>
-->
			<%End If%>
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidSessionId" value="<% = session.SessionID %>">
	<input type="hidden" name="hidUserId"    value="<% = Session("LogonID") %>">
	<input type="hidden" name="hidKigyoCd"   value="<% = aplngLogonKigyoCd %>">
	<input type="hidden" name="hidTenpoCd"   value="<% = aplngLogonTenpoCd %>">
	<input type="hidden" name="hidTenpoKbn"  value="<% = apstrTenpoKbn %>">
	<input type="hidden" name="selKigyoList" value="<% = aplngLogonKigyoCd %>">
	<input type="hidden" name="hidKitenbi"   value="<% = apstrKitenbi %>">
</form>
</body>
</html>
<%
End Sub


Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = apintErrCd %>";
}
-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>