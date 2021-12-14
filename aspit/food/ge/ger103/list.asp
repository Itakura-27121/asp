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
'*  ファイル名  : list.asp
'*  機能概要    : 初期画面を表示
'*  備考        : FCザー機能
'*  更新履歴    : 2010/04/22 Rev 10.4.22 新規作成 by tamura
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
	'■ 変数宣言
	Dim aplngKigyoCd			'企業コード(ﾛｸﾞｲﾝ企業)
	Dim apstrKitenbi			'基点日
	Dim apstrSvrUserId	'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)
	'店舗選択用データ
	Dim apstrTenpoData()		'店舗データ配列
	Dim apintTenpoCnt			'店舗データ件数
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

//店舗検索ボタン押下時処理
function asOnClickSearchTenpo(xKigyoCd, vKitenbi)
{
	asWindowChk();
	csOpenTenpoSubWinS_multiChk('frmSearch.selTenpo', xKigyoCd, vKitenbi, '', 3, '', undefined, 12)
}

// 検索
function afSearch()
{
	// クッキー保存
	asjSetCookie();
	
	frmSearch.action='../ger100/keisai.asp?hidPage=' + csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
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
	// 店舗セレクトボックスを『選択無し』のみ選択状態にする
	var i
	for (i = 0; i < frmSearch.selTenpo.length - 1; i++) {
		if (frmSearch.selTenpo.options[i].value == "NOSELECT") {
			frmSearch.selTenpo.options[i].selected = true;
		} else {
			frmSearch.selTenpo.options[i].selected = false;
		}
	}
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
		// 期間指定の場合
		var i
		var selTenpoNum = 0;
		var xStartDate = frmSearch.Taisho_YearFrom.value + "/" 
						+ ("0" + frmSearch.Taisho_MonthFrom.value).slice(-2) + "/" 
						+ ("0" + frmSearch.Taisho_DayFrom.value).slice(-2);
		var xEndDate = frmSearch.Taisho_YearTo.value +"/" 
						+ ("0" + frmSearch.Taisho_MonthTo.value).slice(-2) + "/" 
						+ ("0" + frmSearch.Taisho_DayTo.value).slice(-2);
						
		if (xStartDate != xEndDate) {
			for (i = 0; i < frmSearch.selTenpo.options.length; i++) {
				if (frmSearch.selTenpo.options[i].selected == true) {
					if (frmSearch.selTenpo.options[i].value == "NOSELECT") {
					//if (frmSearch.selTenpo.options[i].value == "0") {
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
	
	'複数店舗検索ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	
	'メイン処理
	Call Main()
%>

<%
Sub Main()
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'企業情報取得
	aplngKigyoCd = Session("wk_ComCD")		'企業CD
	'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)
	apstrSvrUserId = Session("LogonId")		'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)
		
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		exit sub
	end if

	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		exit sub
	end if
	
	Call asEdithtml()
	
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 基点日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/23 Ver 001 版数を001とする by tamura
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xTo
	Dim agstrKessanD			'決算日
	Dim apintNendoFlg			'年度ﾌﾗｸﾞ
	Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
	Dim agstrGetudo
	
	Select Case cfGetKijunbi(aplngKigyoCd,apstrKitenbi,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(list.asp):" & err.Description, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asDisplayMsg(1)
		exit function
	case SQL_SUCCESS
	end select

	afGetHiduke = true

End function
%>
<%
function afGetTenpoM()
'************************************************************************
'*  関数名　　	: afGetTenpoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　  : 2010/03/23 Ver 001 版数を001とする by tamura
'************************************************************************
	Dim xSql	
	Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	
	afGetTenpoM = false		'戻り値初期化
	
	'検索データの取得
	select case  cfGetTenpoSVR(aplngKigyoCd, apstrSvrUserId, apstrKitenbi, "", apintTenpoCnt, apstrTenpoData, True)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(list.asp):" & err.Description, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	end select

	
	afGetTenpoM = true		'戻り値セット
	
end function
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/07/21 Ver 001 版数を001とする By 鈴木
'************************************************************************
	Dim xIdx
	Dim xstrSysDate	'システム日付
	Dim xintYear		'システム年
	Dim xintMonth		'システム月
	Dim xintDay		'システム日
	
	'(システム年・月)
	xstrSysDate = Left(cfSetDatetime(),10)
	xintYear  = DatePart("yyyy",xstrSysDate)
	xintMonth = DatePart("m",xstrSysDate)
	xintDay   = DatePart("d",xstrSysDate)
	
%>
<BODY onload="asWindowChk();asjGetCookie();afGetYoubi();" onunload="asWindowChk();">
<FORM name="frmSearch" method="post" action="keisai.asp" target="main">
	<TABLE align="center" width="100%">
	<TR>
		<TD>		
			<TABLE align="center" style="width:570px;" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = GE_TABLE_BORDERCOLOR %> bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
			<!--検索条件-->
			<TR height="24"> 
				<TD nowrap bgcolor=<% = GE_TABLE_TITLE %> style="width:80px;">
					<FONT color=white>検索条件</FONT>
				</TD>
				<TD nowrap bgcolor="<% = GE_TABLE_FIELD %>" style="width:390px;">
					<INPUT type="radio"  name="rdoSearchType" value="0" onclick="hidSearchType.value=this.value;asChgSearchType(this.value)">日付指定
					<INPUT type="radio"  name="rdoSearchType" value="1" onclick="hidSearchType.value=this.value;asChgSearchType(this.value)">期間指定
					<INPUT type="hidden" name="hidSearchType" value="0">
				</TD>
				<TD nowrap bgcolor="<% = GE_TABLE_FIELD %>" style="width:100px;">
					<input type="checkbox" name="chkSai">差異のみ
				</TD>
			</TR>
			<!--日付指定-->
			<TR height="24" id="trDateSingle"> 
				<TD nowrap bgcolor=<% = GE_TABLE_TITLE %>>
					<FONT color=white>年月日</FONT>
				</TD>
				<TD nowrap bgcolor=<% = GE_TABLE_FIELD %>  colspan="2">
					<SELECT size="1" name="Taisho_Year" style="height:20px; width:55px" onChange="afGetYoubi();">
						<%For xIdx = xintYear - 2 To  xintYear + 2%>
						<OPTION value="<%=xIdx%>" <%If xIdx = xintYear Then Response.Write("selected")%>><%=xIdx%></option>		
						<%Next%>
					</SELECT>
					年
					<SELECT size="1" name="Taisho_Month" style="height:20px; width:40px" onChange="afGetYoubi();">
						<%For xIdx = 1 To 12%>
						<OPTION value="<%= right("00" & xIdx,2)%>" <%If xIdx = xintMonth Then Response.Write("selected")%>><%=xIdx%></option>
						<%Next%>
					</SELECT>
					月
					<SELECT size="1" name="Taisho_Day" style="height:20px; width:40px" onChange="afGetYoubi();">
						<%For xIdx = 1 To 31%>
						<OPTION value="<%= right("00" & xIdx,2)%>" <%If xIdx = xintDay Then Response.Write("selected")%>><%=xIdx%></OPTION>
						<%Next%>
					</SELECT>
					日
					<FONT id="Youbi"></FONT>
				</TD>
			</TR>
			<!--対象期間-->
			<TR height="24" id="trDateSpan" class="nodisp">
				<TD nowrap bgcolor=<% = GE_TABLE_TITLE %>>
					<FONT color=white>対象期間</FONT>
				</TD>
				<TD nowrap bgcolor=<% = GE_TABLE_FIELD %>  colspan="2">
					<!--From-->
					<SELECT size="1" name="Taisho_YearFrom" style="height:20px; width:55px" onChange="afGetYoubi();">
						<%For xIdx = xintYear - 2 To  xintYear + 2%>
						<OPTION value="<%=xIdx%>" <%If xIdx = xintYear Then Response.Write("selected")%>><%=xIdx%></option>		
						<%Next%>
					</SELECT>
					年
					<SELECT size="1" name="Taisho_MonthFrom" style="height:20px; width:40px" onChange="afGetYoubi();">
						<%For xIdx = 1 To 12%>
						<OPTION value="<%= right("00" & xIdx,2)%>" <%If xIdx = xintMonth Then Response.Write("selected")%>><%=xIdx%></option>
						<%Next%>
					</SELECT>
					月
					<SELECT size="1" name="Taisho_DayFrom" style="height:20px; width:40px" onChange="afGetYoubi();">
						<%For xIdx = 1 To 31%>
						<OPTION value="<%= right("00" & xIdx,2)%>" <%If xIdx = xintDay Then Response.Write("selected")%>><%=xIdx%></OPTION>
						<%Next%>
					</SELECT>
					日
					<FONT id="YoubiFrom"></FONT>
					&nbsp;～&nbsp;
					<!--To-->
					<SELECT size="1" name="Taisho_YearTo" style="height:20px; width:55px" onChange="afGetYoubi();">
						<%For xIdx = xintYear - 2 To  xintYear + 2%>
						<OPTION value="<%=xIdx%>" <%If xIdx = xintYear Then Response.Write("selected")%>><%=xIdx%></option>		
						<%Next%>
					</SELECT>
					年
					<SELECT size="1" name="Taisho_MonthTo" style="height:20px; width:40px" onChange="afGetYoubi();">
						<%For xIdx = 1 To 12%>
						<OPTION value="<%= right("00" & xIdx,2)%>" <%If xIdx = xintMonth Then Response.Write("selected")%>><%=xIdx%></option>
						<%Next%>
					</SELECT>
					月
					<SELECT size="1" name="Taisho_DayTo" style="height:20px; width:40px" onChange="afGetYoubi();">
						<%For xIdx = 1 To 31%>
						<OPTION value="<%= right("00" & xIdx,2)%>" <%If xIdx = xintDay Then Response.Write("selected")%>><%=xIdx%></OPTION>
						<%Next%>
					</SELECT>
					日
					<FONT id="YoubiTo"></FONT>
				</TD>
			</TR>
			<!--店舗選択-->
			<TR>
				<TD nowrap bgcolor=<% = GE_TABLE_TITLE %>>
					<FONT color=white>店舗</FONT>
				</TD>
				<TD bgcolor="<% = GE_TABLE_FIELD %>">
					<SELECT name="selTenpo" size="3" style="width:100%" multiple>
						<option selected value="NOSELECT">選択無し</option>
						<%For xIdx = 0 To (apintTenpoCnt - 1)%>
						<option value="<%= apstrTenpoData(0, xIdx)%>"><%= apstrTenpoData(1, xIdx)%></option>
						<%Next%>
					</SELECT>
				</TD>
				<TD nowrap bgcolor=<% = GE_TABLE_FIELD %>>
					<INPUT type="button" value="店舗検索" style="width:100%;" name="btnSearchTenpo" 
						   onclick="asOnClickSearchTenpo(<%=aplngKigyoCd%>,'<%=apstrKitenbi%>');">
				</TD>
			</TR>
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
	<INPUT type="hidden" name="hidDate" value="<%=xstrSysDate%>">
</FORM>
</BODY>
<%
End Sub
%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名　　: afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　    : FCｼﾞｰ企業を検索
'*  更新履歴　: 2009/07/21 Ver 001 版数を001とする By 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	
	afGetKigyo = False
	
	'検索データの取得
	xSql = ""
	xSql = xSql & "SELECT -99 AS ord企業CD"
	xSql = xSql & "     , '選択無し' AS 企業略称"
	xSql = xSql & "     , 0 AS 企業CD"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT 0 AS ord企業CD"
	xSql = xSql & "     , '(自企業)' AS 企業略称"
	xSql = xSql & "     , M_企業.企業CD"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " WHERE M_企業.企業CD = " & aplngZerKigyoCd
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_企業.企業CD AS ord企業CD"
	xSql = xSql & "     , M_企業.企業略称 AS 企業略称"
	xSql = xSql & "     , M_企業.企業CD"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "          FROM M_店舗"
	xSql = xSql & "         WHERE FCｻﾞｰ企業CD = " & aplngZerKigyoCd
	xSql = xSql & "       ) FC_店舗"
	xSql = xSql & "    ON M_企業.企業CD = FC_店舗.企業CD "
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       M_企業.企業略称"
	xSql = xSql & "     , M_企業.企業CD"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       ord企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngKigyoCnt, apstrKigyoData, True)
		Case SQL_NG
			'SQLエラー時処理
			Call csOutputLogTxt(Err.number, "afGetKigyo(list.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ger102")
			Call asDisplayMsg(99)
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			Call asDisplayMsg(1)
			Exit Function
			
	End Select
	
	'全抽出企業CD格納
	apstrAllKigyoCd = ""
	For xIdx = 0 To aplngKigyoCnt-1
		If CStr(apstrKigyoData(2,xIdx)) <> "0" Then
			If apstrAllKigyoCd <> "" Then
				apstrAllKigyoCd = apstrAllKigyoCd & ","
			End If
			apstrAllKigyoCd = apstrAllKigyoCd & CStr(apstrKigyoData(2,xIdx))
		End If
	Next
	
	'正常終了
	afGetKigyo = True

End Function
%>

<%
Function asGetTenpo() 
'************************************************************************
'*  関数名　　: Sub asGetTenpo() as Boolean
'*  版数　　　: 001
'*  機能概要　: 店舗マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/07/21 Ver 001 版数を001とする By 鈴木
'************************************************************************
	Dim xTemp
	Dim xTempData()
	Dim xstrTempDay
	Dim xstrMonth
	Dim xstrDateF
	Dim xstrDateT
	Dim xIdx
	Dim xSql 
	
	asGetTenpo = False
	
	'◆ 基点日の取得
	xSql = ""
	xSql = xSql & "SELECT 決算日"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " WHERE 企業CD = " & aplngZerKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempData, True)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(Err.number, "asGetTenpo(list.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ger102")
			Call asDisplayMsg(99)
			Exit Function
	End Select
	xstrTempDay = cfSetDatetime
	Call csGetGetudo(xstrTempDay,xTempData(0,0),xTempData(1,0),xstrMonth)	'月度取得
	Call csGetGetudoDate(xstrMonth,xTempData(0,0),xTempData(1,0),xstrDateF,xstrDateT) '月度開始日取得
	apstrKitenbi = xstrDateF
	
	'◆ 店舗データの取得
	xSql = ""
	xSql = xSql & "SELECT -99 AS ord企業CD"
	xSql = xSql & "     , Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , 0 AS 企業CD"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & aplngZerKigyoCd
	xSql = xSql & "            THEN 0"
	xSql = xSql & "            ELSE 1 END AS ソート順"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE (M_店舗.企業CD = " & aplngZerKigyoCd & " OR M_店舗.FCｻﾞｰ企業CD = " & aplngZerKigyoCd & ")"
	xSql = xSql & "   AND 店舗区分 = 0"
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END) >= '" & apstrKitenbi & "'"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT 0 AS ord企業CD"
	xSql = xSql & "     , Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , M_店舗.企業CD"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & aplngZerKigyoCd
	xSql = xSql & "            THEN 2"
	xSql = xSql & "            ELSE 3 END AS ソート順"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & aplngZerKigyoCd 
	xSql = xSql & "   AND 店舗区分 = 0"
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END) >= '" & apstrKitenbi & "'"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_店舗.企業CD AS ord企業CD"
	xSql = xSql & "     , Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , M_店舗.企業CD"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & aplngZerKigyoCd
	xSql = xSql & "            THEN 4"
	xSql = xSql & "            ELSE 5 END AS ソート順"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE FCｻﾞｰ企業CD = " & aplngZerKigyoCd 
	xSql = xSql & "   AND 店舗区分 = 0 "
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END) >= '" & apstrKitenbi & "'"
	xSql = xSql & " ORDER BY ソート順,ord企業CD,店舗CD "
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintTenpoCnt, apstrTenpoData, True)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(Err.number, "asGetTenpo(list.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ger102")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			'検索データ無し
			Call asDisplayMsg(2)
			Exit Function
	End Select

	'店舗一覧を取得
	apstrAllKigyoTenpoCd = ""
	For xIdx = 0 To (apintTenpoCnt - 1)
		If apstrTenpoData(0, xIdx) <> "-99" Then
			If apstrAllKigyoTenpoCd <> "" Then
				apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & ","
			End If
			apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & apstrTenpoData(1, xIdx)
		End If
	Next
	
	'正常終了
	asGetTenpo = True
				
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
'*  更新履歴　: 2010/04/22 Rev 10.4.22 新規作成 by tamura
'************************************************************************
	Dim xstrMsg

	Select Case apintMsgCd
	Case 1
		xstrMsg = "企業マスタが登録されていません"
	Case 2
		xstrMsg = "店舗マスタが登録されていません"
	Case 99
		xstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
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

