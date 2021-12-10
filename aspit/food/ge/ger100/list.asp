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
'*  ファイル名  : list.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2001/12/26 Ver 001 版数を001とする  by にしむら
'*              : 2009/07/21 Rev 9.7.21 ジーザー対応、期間指定対応、閉店店舗対応、店舗検索ウィンドウ追加 By 鈴木
'*              : 2010/04/22 Rev 10.4.22 バグ修正 by tamura
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************

%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% =  GE_STYLESHEET %>">
<style>
.nodisp {
    display: none;
}
</style>
<SCRIPT Language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

// 検索
function afSearch()
{
	// クッキー保存
	asjSetCookie();
	
	frmSearch.action='keisai.asp?hidPage=' + csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	frmSearch.submit();
	frmSearch.action="javascript:void(0);";
}

// 曜日名表示
function afGetYoubi()
{
	afGetYoubi1();
	afGetYoubi2();
	afGetYoubi3();
	return true;
}
function afGetYoubi1()
{
	<% csGetDayname "document.frmSearch.Taisho_Year"    , "document.frmSearch.Taisho_Month"    , "document.frmSearch.Taisho_Day"    , "Youbi" %>
}
function afGetYoubi2()
{
	<% csGetDayname "document.frmSearch.Taisho_YearFrom", "document.frmSearch.Taisho_MonthFrom", "document.frmSearch.Taisho_DayFrom", "YoubiFrom" %>
}
function afGetYoubi3()
{
	<% csGetDayname "document.frmSearch.Taisho_YearTo"  , "document.frmSearch.Taisho_MonthTo"  , "document.frmSearch.Taisho_DayTo"  , "YoubiTo" %>
}

var subWin;
// ｳｲﾝﾄﾞｳを閉じる
function asWindowChk(){
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

// クッキー取得、ラジオボタンセット
function asjGetCookie()
{
	// 検索条件
	var xrdoSerchType = csGetCookie("ger100_rdoSearchType");
	if (xrdoSerchType == "") {
		xrdoSerchType = "0"
	}
	frmSearch.hidSearchType.value = xrdoSerchType
	frmSearch.rdoSearchType[xrdoSerchType].checked = true;
	asChgSearchType(xrdoSerchType);
}

// クッキー保存
function asjSetCookie()
{
	csSetCookie("ger100_rdoSearchType", frmSearch.hidSearchType.value);
}

// 日付表示切替
function asChgSearchType(vType)
{
	if (vType == "0") {
		document.getElementById("trDateSingle").classList.remove("nodisp");
		document.getElementById("trDateSpan").classList.add("nodisp");
	} else {
		document.getElementById("trDateSingle").classList.add("nodisp");
		document.getElementById("trDateSpan").classList.remove("nodisp");
	}
}

// リセット押下時処理
function asOnClickReset()
{
	// 検索ウィンドウを閉じる
	asWindowChk();
	// フォームリセット
	document.frmSearch.reset();
	// 曜日表示更新
	afGetYoubi();
	// クッキー値設定
	asjGetCookie();
}

// 入力チェック
function asCheckInput()
{
	//日付チェック
	if (frmSearch.hidSearchType.value == "0") {
		// ☆期間指定ではない場合
		// 日付妥当性チェック
		<% csChkDate "frmSearch.Taisho_Year"    , "frmSearch.Taisho_Month"    , "frmSearch.Taisho_Day"     %>
		//指定日 <= 本日
		var xhidDate = frmSearch.hidDate.value
		var xEndDate = frmSearch.Taisho_Year.value +"/" 
				       + ("0" + frmSearch.Taisho_Month.value).slice(-2) + "/" 
				       + ("0" + frmSearch.Taisho_Day.value).slice(-2);
		if (xEndDate > xhidDate) {
			alert("未来日付の入力はできません");
			return false;
		}
	} else {
		// ☆期間指定の場合
		// 日付妥当性チェック
		<% csChkDate "frmSearch.Taisho_YearFrom", "frmSearch.Taisho_MonthFrom", "frmSearch.Taisho_DayFrom" %>
		<% csChkDate "frmSearch.Taisho_YearTo"  , "frmSearch.Taisho_MonthTo"  , "frmSearch.Taisho_DayTo"   %>
		//開始日 <= 終了日
		<% csDatecompare "frmSearch.Taisho_YearFrom", "frmSearch.Taisho_MonthFrom", "frmSearch.Taisho_DayFrom", _
					     "frmSearch.Taisho_YearTo","frmSearch.Taisho_MonthTo","frmSearch.Taisho_DayTo" %>
		//終了日 <= 本日
		var xhidDate = frmSearch.hidDate.value
		var xEndDate = frmSearch.Taisho_YearTo.value +"/" 
				       + ("0" + frmSearch.Taisho_MonthTo.value).slice(-2) + "/" 
				       + ("0" + frmSearch.Taisho_DayTo.value).slice(-2);
		if (xEndDate > xhidDate) {
			alert("未来日付の入力はできません");
			return false;
		}
	}
	
	//日別データ時、店舗複数選択不可
	if (frmSearch.hidSearchType.value == "1") {
		// ☆期間指定の場合
		var i
		var selTenpoNum = 0;
		var xStartDate = frmSearch.Taisho_YearFrom.value + "/" 
						+ ("0" + frmSearch.Taisho_MonthFrom.value).slice(-2) + "/" 
						+ ("0" + frmSearch.Taisho_DayFrom.value).slice(-2);
		var xEndDate = frmSearch.Taisho_YearTo.value +"/" 
						+ ("0" + frmSearch.Taisho_MonthTo.value).slice(-2) + "/" 
						+ ("0" + frmSearch.Taisho_DayTo.value).slice(-2);
		if ((xStartDate != xEndDate) && (frmSearch.hidTenpoKbn.value != 0)) {
			for (i = 0; i < frmSearch.selTenpo.options.length; i++) {
				if (frmSearch.selTenpo.options[i].selected == true) {
					//if (frmSearch.selTenpo.options[i].value == "NOSELECT") {
					if (frmSearch.selTenpo.options[i].value == "0") {
						alert("期間指定の場合、複数の店舗データを出力する事は出来ません");
						return false;
					}
					selTenpoNum++;
				}
			}
		}
		if (selTenpoNum > 1) {
			alert("期間指定の場合、複数の店舗データを出力する事は出来ません");
			return false;
		}
	}
	
	return true;
}

//-->
</SCRIPT>

</HEAD>

<%
	'クッキー関数呼び出し
	Call csGetCookie
	Call csSetCookie
	
	'変数宣言
	Dim aglngKigyoCd	'企業CD
	Dim aglngTenpoCd	'店舗CD
	Dim agintTenpoCnt   '店舗数
	Dim agstrTenpoInf()	'店舗M
	Dim agintKbn		'店舗区分
	Dim agstrSysDate    'システム日付
	
	Dim agstrKitenbi	'基点日
	Dim agstrAllKigyoTenpoCd
	
	'複数店舗検索ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	
	'メイン処理
	Call Main()

Sub Main()
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'システム日付取得(yyyy/mm/dd)
	agstrSysDate = Left(cfSetDatetime(),10)

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	
	'店舗データ取得
	If Not(asGetData()) Then Exit Sub
	
	Call asEdithtml()
	
End Sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名      : Sub asEdithtml() 
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/12/26 Ver 001 版数を001とする  by にしむら
'*              : 2009/07/21 Ver 002 期間指定対応、店舗検索ウィンドウ追加 By 鈴木
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
	Dim aplngIdx
	Dim apintYear		'システム年
	Dim apintMonth		'システム月
	Dim apintDay		'システム日
	
	'(システム年・月)
	apintYear  = DatePart("yyyy",agstrSysDate)
	apintMonth = DatePart("m",agstrSysDate)
	apintDay   = DatePart("d",agstrSysDate)
	
%>
<BODY onload="asWindowChk();asjGetCookie();afGetYoubi();" onunload="asWindowChk();">
<FORM name="frmSearch" method="post" action="keisai.asp" target="main">
	<!--検索条件ヘッダ-->
	<TABLE align="center" height="100%" width="100%">
	<TR>
		<TD>		
			<TABLE align="center" style="width:570px;" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = GE_TABLE_BORDERCOLOR %> bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
			<TR height="24"> 
				<TD nowrap bgcolor=<% = GE_TABLE_TITLE %> style="width:80px;">
					<FONT color=white>検索条件</FONT>
				</TD>
				<TD nowrap bgcolor="<% = GE_TABLE_FIELD %>" style="width:390px;">
					<label><INPUT type="radio"  name="rdoSearchType" value="0" onclick="hidSearchType.value=this.value;asChgSearchType(this.value)">日付指定</label>
					<label><INPUT type="radio"  name="rdoSearchType" value="1" onclick="hidSearchType.value=this.value;asChgSearchType(this.value)">期間指定</label>
					<INPUT type="hidden" name="hidSearchType" value="0">
				</TD>
				<TD nowrap bgcolor="<% = GE_TABLE_FIELD %>" style="width:100px;">
					<input type="checkbox" name="chkSai">差異のみ
				</TD>
			</TR>
			<TR height="24" id="trDateSingle"> 
				<TD nowrap bgcolor=<% = GE_TABLE_TITLE %>>
					<FONT color=white>年月日</FONT>
				</TD>
				<TD nowrap bgcolor=<% = GE_TABLE_FIELD %>  colspan="2">
					<SELECT size="1" name="Taisho_Year" style="height:20px; width:55px" onChange="afGetYoubi();">
						<%For aplngIdx = apintYear - 2 To  apintYear + 2%>
						<OPTION value="<%=aplngIdx%>" <%If aplngIdx = apintYear Then Response.Write("selected")%>><%=aplngIdx%></option>		
						<%Next%>
					</SELECT>
					年
					<SELECT size="1" name="Taisho_Month" style="height:20px; width:40px" onChange="afGetYoubi();">
						<%For aplngIdx = 1 To 12%>
						<OPTION value="<%= right("00" & aplngIdx,2)%>" <%If aplngIdx = apintMonth Then Response.Write("selected")%>><%=aplngIdx%></option>
						<%Next%>
					</SELECT>
					月
					<SELECT size="1" name="Taisho_Day" style="height:20px; width:40px" onChange="afGetYoubi();">
						<%For aplngIdx = 1 To 31%>
						<OPTION value="<%= right("00" & aplngIdx,2)%>" <%If aplngIdx = apintDay Then Response.Write("selected")%>><%=aplngIdx%></OPTION>
						<%Next%>
					</SELECT>
					日
					<FONT id="Youbi"></FONT>
				</TD>
			</TR>
			<TR height="24" id="trDateSpan" class="nodisp">
				<TD nowrap bgcolor=<% = GE_TABLE_TITLE %>>
					<FONT color=white>対象期間</FONT>
				</TD>
				<TD nowrap bgcolor=<% = GE_TABLE_FIELD %>  colspan="2">
					<SELECT size="1" name="Taisho_YearFrom" style="height:20px; width:55px" onChange="afGetYoubi();">
						<%For aplngIdx = apintYear - 2 To  apintYear + 2%>
						<OPTION value="<%=aplngIdx%>" <%If aplngIdx = apintYear Then Response.Write("selected")%>><%=aplngIdx%></option>		
						<%Next%>
					</SELECT>
					年
					<SELECT size="1" name="Taisho_MonthFrom" style="height:20px; width:40px" onChange="afGetYoubi();">
						<%For aplngIdx = 1 To 12%>
						<OPTION value="<%= right("00" & aplngIdx,2)%>" <%If aplngIdx = apintMonth Then Response.Write("selected")%>><%=aplngIdx%></option>
						<%Next%>
					</SELECT>
					月
					<SELECT size="1" name="Taisho_DayFrom" style="height:20px; width:40px" onChange="afGetYoubi();">
						<%For aplngIdx = 1 To 31%>
						<OPTION value="<%= right("00" & aplngIdx,2)%>" <%If aplngIdx = apintDay Then Response.Write("selected")%>><%=aplngIdx%></OPTION>
						<%Next%>
					</SELECT>
					日
					<FONT id="YoubiFrom"></FONT>
					&nbsp;～&nbsp;
					<SELECT size="1" name="Taisho_YearTo" style="height:20px; width:55px" onChange="afGetYoubi();">
						<%For aplngIdx = apintYear - 2 To  apintYear + 2%>
						<OPTION value="<%=aplngIdx%>" <%If aplngIdx = apintYear Then Response.Write("selected")%>><%=aplngIdx%></option>		
						<%Next%>
					</SELECT>
					年
					<SELECT size="1" name="Taisho_MonthTo" style="height:20px; width:40px" onChange="afGetYoubi();">
						<%For aplngIdx = 1 To 12%>
						<OPTION value="<%= right("00" & aplngIdx,2)%>" <%If aplngIdx = apintMonth Then Response.Write("selected")%>><%=aplngIdx%></option>
						<%Next%>
					</SELECT>
					月
					<SELECT size="1" name="Taisho_DayTo" style="height:20px; width:40px" onChange="afGetYoubi();">
						<%For aplngIdx = 1 To 31%>
						<OPTION value="<%= right("00" & aplngIdx,2)%>" <%If aplngIdx = apintDay Then Response.Write("selected")%>><%=aplngIdx%></OPTION>
						<%Next%>
					</SELECT>
					日
					<FONT id="YoubiTo"></FONT>
				</TD>
			</TR>
			<%'店舗ログイン時、店舗選択は非表示%>
			<%If CInt(agintKbn)=1 Then%> 
			<!--店舗選択-->
			<TR>
				<TD nowrap bgcolor=<% = GE_TABLE_TITLE %>>
					<FONT color=white>店舗</FONT>
				</TD>
				<TD nowrap bgcolor="<% = GE_TABLE_FIELD %>">
					<SELECT name="selTenpo" size="3" style="width:100%" multiple>
						<OPTION selected value="0">選択無し</option>
						<%For aplngIdx = 0 To agintTenpoCnt - 1%>
						<OPTION value="<% = agstrTenpoInf(0,aplngIdx)%>"><% = agstrTenpoInf(1,aplngIdx) %></OPTION>
						<%Next%>
					</SELECT>
				</TD>
				<TD nowrap bgcolor=<% = GE_TABLE_FIELD %>>
					<INPUT type="button" value="店舗検索" style="width:100%;" name="btnSearchTenpo" 
						   onclick="asWindowChk();csOpenTenpoSubWinS_multiChk('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=agstrKitenbi%>','',0,0,undefined,12);">
				</TD>
			</TR>
			<%Else%>			
			<INPUT type="hidden" name="selTenpo" value="<%=right("00000000" & aglngKigyoCd,8) & right("0000" & aglngTenpoCd,4)%>">
			<%End If%>
			<!--従業員区分-->
			<TR height="22px">
				<TD nowrap bgcolor="<% = GE_TABLE_TITLE %>">
					<FONT color="white">従業員区分</FONT>
				</TD>
				<TD nowrap bgcolor="<% = GE_TABLE_FIELD %>">
					<INPUT type="radio"  name="cbxJugyoin" value="0" onclick="rdoJugyoin.value=this.value">社員
					<INPUT type="radio"  name="cbxJugyoin" value="1" onclick="rdoJugyoin.value=this.value">ＰＡ
					<INPUT type="radio"  name="cbxJugyoin" value="2" checked onclick="rdoJugyoin.value=this.value">全員
					<INPUT type="hidden" name="rdoJugyoin" value="2">
				</TD>
				<TD nowrap bgcolor="<% = GE_TABLE_FIELD %>">
					<INPUT align="center" type="button" style="width:100%;" value="入力リセット" name="btnReset" onclick="asOnClickReset();">
				</TD>
			</TR>
			</TABLE>
		</TD>
	</TR>
	</TABLE>
<INPUT type="hidden" name="selKigyo" value="<%=aglngKigyoCd%>">
<INPUT type="hidden" name="hidTenpoKbn" value="<%=agintKbn%>">
<INPUT type="hidden" name="hidDate" value="<%=agstrSysDate%>">
<INPUT type="hidden" name="hidAllKigyoTenpoCd" value="<%=agstrAllKigyoTenpoCd%>">
</FORM>
</BODY>
<%
End Sub
%>

<%
Function asGetData() 
'************************************************************************
'*  関数名　　: Sub asGetData() as Boolean
'*  版数　　　: 001
'*  機能概要　: 店舗マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/26 Ver 001 版数を001とする  by にしむら
'*  　　　	  : 2009/07/21 Ver 002 閉店店舗対応 By 鈴木
'************************************************************************
	Dim apIdx
	Dim apstrSQL 
	
	asGetData = False

	apstrSQL = "SELECT 店舗区分 "
	apstrSQL = apstrSQL & "FROM M_店舗 "
	apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCD  
	apstrSQL = apstrSQL & " AND 店舗CD = " & aglngTenpoCd
	
	Select Case cfGetSearchData(apstrSQL, agintKbn, True)
	Case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.number, "asGetData(list.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", "ger100")
		Call asDisplayMsg(99)
		Exit Function
	Case SQL_DATA_NONE
	'検索データ無し
		Call asDisplayMsg(1)
		Exit Function
	End Select
	
'************************* add-start Ver002 By 鈴木 閉店店舗対応
	'基点日の抽出
	Dim xTemp
	Dim xTempData()
	Dim apstrTempDay
	Dim apstrMonth
	Dim apstrDateF
	Dim apstrDateT
	'本日月度の最終日取得(決算日より求める)
	apstrSQL = ""
	apstrSQL = apstrSQL & "SELECT 決算日"
	apstrSQL = apstrSQL & "     , 月度ﾌﾗｸﾞ"
	apstrSQL = apstrSQL & "  FROM M_企業"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	Select Case cfMkArraySearchData(apstrSQL, xTemp, xTempData, True)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(Err.number, "asGetData(list.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", "ger100")
			Call asDisplayMsg(99)
			Exit Function
	End Select
	apstrTempDay = cfSetDatetime
	Call csGetGetudo(apstrTempDay,xTempData(0,0),xTempData(1,0),apstrMonth)	'月度取得
	Call csGetGetudoDate(apstrMonth,xTempData(0,0),xTempData(1,0),apstrDateF,apstrDateT) '月度開始日取得
	agstrKitenbi = apstrDateF
'************************* add-end   Ver002 By 鈴木	
	
	'店舗M検索
'************************* add-start Ver002 By 鈴木 閉店店舗対応
	apstrSQL = ""
	apstrSQL = apstrSQL & "SELECT Right('00000000' + Convert(Varchar, M_店舗.企業CD), 8)"
	apstrSQL = apstrSQL & "       + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
	apstrSQL = apstrSQL & "     , M_店舗.店舗名称"
	apstrSQL = apstrSQL & "  FROM M_店舗"
	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_店舗詳細"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_企業修正"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & " WHERE M_店舗.企業CD=" & aglngKigyoCD
	apstrSQL = apstrSQL & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	apstrSQL = apstrSQL & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & "             ELSE '9999/99/99' END) >= '" & agstrKitenbi & "'"
	'apstrSQL = apstrSQL & "   AND M_店舗.店舗区分 = 0"
	apstrSQL = apstrSQL & " ORDER BY"
	apstrSQL = apstrSQL & "       M_店舗.店舗CD"
'	apstrSQL = "SELECT 店舗CD,店舗名称"
'	apstrSQL = apstrSQL & " FROM M_店舗"
'	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCD
'	apstrSQL = apstrSQL & " ORDER BY 店舗CD"
'************************* add-end   Ver002 By 鈴木
	
	Select Case cfMkArraySearchData(apstrSQL, agintTenpoCnt, agstrTenpoInf, True)
	Case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.number, "asGetData(list.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", "ger100")
		Call asDisplayMsg(99)
		Exit Function
	Case SQL_DATA_NONE
	'検索データ無し
		Call asDisplayMsg(1)
		Exit Function
	End Select

	'店舗一覧を取得
	agstrAllKigyoTenpoCd = ""
	For apIdx = 0 To (agintTenpoCnt - 1)
		If agstrAllKigyoTenpoCd <> "" Then
			agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & ","
		End If
		agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & agstrTenpoInf(0, apIdx)
	Next
	
	'正常終了
	asGetData = True
				
End Function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/26 Ver 001 版数を001とする  by にしむら
'*  更新履歴　: 2010/04/22 Rev 10.4.22 バグ修正 by tamura
'************************************************************************
	Dim apstrMsg

	Select Case apintMsgCd
	Case 1
		apstrMsg = "店舗マスタが登録されていません"
	Case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
	
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "../ger100/error.asp?errorMsg=<% = xstrMsg %>";
}
-->
</script>
<body onLoad="GotoError();"></body>

<%
End Sub
%>

