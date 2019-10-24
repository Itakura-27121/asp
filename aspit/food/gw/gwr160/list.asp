<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　	: list.asp
'*  版数　　　　	: 001
'*  機能概要　　	: 検索部表示
'*  備考　　　　	:
'*  更新履歴　　	: 2007/11/28 Ver 001 版数を001とする  by 山村
'*           　　	: 2009/06/19 Ver 002 JANコード出力に対応
'*           　　	:                    店舗検索ウィンドウを追加 by 鈴木
'*                  : 2010/04/22 Rev 10.4.22 入力チェック追加 by 田坂
'************************************************************************

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = DATA_STYLESHEET %>">

<script language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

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
	var xrdoBarCodeKbnValue = csGetCookie("gwr160_BarCodeKbn");
	
	// 未設定時、初期値セット
	if (xrdoBarCodeKbnValue == "") {
		xrdoBarCodeKbnValue = 0
	}
	
	// ﾊﾞｰｺｰﾄﾞ種類
	frmSearch.rdoBarCodeKbn[xrdoBarCodeKbnValue].checked = true
	frmSearch.hidBarCodeKbn.value = xrdoBarCodeKbnValue
}

//検索条件入力チェック
function afChkSearch()
{
    var index = frmSearch.selTable.selectedIndex;
    
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtCdFrom" %>
	<% csChkSQL "document.frmSearch.txtCdTo" %>
	<% csChkSQL "document.frmSearch.txtNm" %>
	
	//全角から半角へ変更
	<% csToHankaku "document.frmSearch.txtCdFrom" %>
	<% csToHankaku "document.frmSearch.txtCdTo" %>
	
    //コードチェック(From)
    if(frmSearch.selTable.options[index].text == "従業員" || frmSearch.selTable.options[index].text == "従業員(退職者含む)"){
        //検索条件(従業員)
	    //数値チェック(From)
	    <% csIsNumeric2 "document.frmSearch.txtCdFrom","8","0" %>
	}else{
        //検索条件(食材)
	    if (frmSearch.txtCdFrom.value != ""){
	        //食材コードチェック
	        <% csChkSyokuzaiCd "document.frmSearch.txtCdFrom","コード検索(From)" %>
	    }
	}
	
    //コードチェック(To)
    if(frmSearch.selTable.options[index].text == "従業員" || frmSearch.selTable.options[index].text == "従業員(退職者含む)"){
        //検索条件(従業員)
	    //数値チェック(To)
	    <% csIsNumeric2 "document.frmSearch.txtCdTo","8","0" %>
	}else{
        //検索条件(食材)
	    if (frmSearch.txtCdTo.value != ""){
	        //食材コードチェック
	        <% csChkSyokuzaiCd "document.frmSearch.txtCdTo","コード検索(To)" %>
	    }
	}
	
	//大小比較チェック(文字列が含まれる可能性があるのでcsNumcompareは使わない)
	if (frmSearch.txtCdFrom.value !="" && frmSearch.txtCdTo.value !="") {
	    if (frmSearch.txtCdFrom.value > frmSearch.txtCdTo.value){
	        alert("範囲指定が誤っています");
	    		frmSearch.txtCdFrom.focus();
	    	return false;
	    }
	}

	return true;
}

//バーコード種類制御
function asSetEnableBarCodeKbn()
{
    var index = frmSearch.selTable.selectedIndex;
    //社員CDはJANコードで出力しない
    if(frmSearch.selTable.options[index].text == "従業員" || frmSearch.selTable.options[index].text == "従業員(退職者含む)"){
	    frmSearch.rdoBarCodeKbn[1].disabled=true;
	    frmSearch.rdoBarCodeKbn[0].checked=true;
	}else{
	    frmSearch.rdoBarCodeKbn[1].disabled=false;
	}
}

//-->
</script>
</head>

<%
	
'◆ 変数宣言 ◆

'*********************** add-start Ver002 By 鈴木 店舗検索ウィンドウ追加
Dim aglngKigyoCd			'所属企業コード
Dim apstrKitenbi			'基点日
aglngKigyoCd   = Session("wk_ComCD")
'*********************** add-end   Ver002 By 鈴木
	
Dim apstrSysDate			'システム日付
Dim apstrDefYear			'システム日付-xTemp日(年)
Dim apstrDefMonth			'システム日付-xTemp日(月)
Dim apstrDefDay				'システム日付-xTemp日(日)
	
Dim apstrKessanM			'決算月
Dim apstrKessanD			'決算日
Dim agintNendoFlg			'年度ﾌﾗｸﾞ
Dim agintGetudoFlg			'月度ﾌﾗｸﾞ
	
Dim apstrKigyoData()		'企業検索結果データ
Dim aglngKigyoCnt			'企業検索データ総数
Dim apstrKigyoResult		'検索結果フラグ
Dim apstrTenpoData()		'店舗検索結果データ
Dim aglngTenpoCnt			'店舗検索データ総数
Dim apstrTenpoResult		'検索結果フラグ
Dim apstrBarData()		'店舗検索結果データ
Dim aglngBarCnt			'店舗検索データ総数
Dim aglngBarResult			'店舗検索データ総数

	'クッキー関数呼び出し
	Call csGetCookie
	Call csSetCookie
	
	'複数店舗検索ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	
	'メイン
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　	: Sub asMain() 
'*  版数　　　	: 001
'*  機能概要　	: メイン処理
'*  引数　　　	: 無し
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴　	: 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	'システム日付を取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	
	'DB接続
	if Not(cfConnectDatabase) then
		Call csOutputLogTxt(Err.Number, "asMain: " & Err.Description, "Error", Session("PROCID"))
		call asErrorHTML(99)
		exit sub
	end if

	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		call cfCloseDatabase
		exit sub
	end if

	'M_店舗を検索し、データを配列に格納
	if Not(afGetTable) then
		call cfCloseDatabase
		exit sub
	end if
	
	'日付HTMLセット
	call asMakeHTML()

end sub
%>
	
<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　	: asMakeHTML() 
'*  版数　　　	: 001
'*  機能概要　	: HTML作成
'*  引数　　　	: 無し
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴　	: 2004/05/18 Ver 001 版数を001とする  by 山村
'*           　	: 2009/06/19 Ver 002 JANコード出力に対応
'*           　	:                    店舗検索ウィンドウを追加 by 鈴木
'************************************************************************
	'HTML文作成
%>
<body onload="asSetEnableBarCodeKbn();asWindowChk();">

	<table style="width=100%;height=100%;">
	<tr valign="center"><td align="center">
	<form action="crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
		<table width="460px" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = DATA_TABLE_BORDERCOLOR %>" bordercolordark="<% = DATA_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = DATA_TABLE_BORDERCOLORLIGHT %>">
		<!--検索条件-->
		<tr height="23px">
			<td nowrap width="60px" bgcolor="<% = DATA_TABLE_TITLE %>">
				<font color="white">検索条件</font></td>
			<td width="270px" bgcolor="<% = DATA_TABLE_FIELD %>">
				<select size="1" id="idTable" name="selTable" style="WIDTH:100%" align="left" onchange="asSetEnableBarCodeKbn();">
				<%Call csMakeList(apstrBarData,0,1,Null,false,aglngBarCnt)%>
				</select></td>
			<!--リセットボタン-->
			<td nowrap bgcolor="<% = DATA_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH:100px" id="reset1" name="btnReset" onclick="asjGetCookie();reset();">
		<tr height="23px">
			<td bgcolor="<% = DATA_TABLE_TITLE %>" nowrap>
				<font color="white">コード検索</font></td>
			<td noWrap height="20px" bgcolor="<% = DATA_TABLE_FIELD %>" colspan="2" id="idTaisyo">
				<input type="text" name="txtCdFrom" value="" style="WIDTH:100px" maxlength="13">～
				<input type="text" name="txtCdTo" value="" style="WIDTH:100px" maxlength="13">	
			</td></tr>
		<!-- 明細表示 -->
		<tr>
			<td bgcolor="<%= DATA_TABLE_TITLE %>" nowrap>
				<font color="white">名称検索</font>
			</td>
			<td nowrap height="20px" bgcolor="<%= DATA_TABLE_FIELD %>" colspan="3">
				＊<input type="text" name="txtNm" value="" style="WIDTH:200px" maxlength="50">＊
			</td>
		</tr>
		<%If CStr(Session("Wk_ComType"))="3" Then%>
		<tr>
			<td nowrap bgcolor="<% = DATA_TABLE_TITLE %>">
				<font color="white">店舗名</font></td>
			<td nowrap bgcolor="<% = DATA_TABLE_FIELD %>">
				<select size="3" id="TenpoCdList" name="selTenpoList" style="WIDTH:100%" align="left" multiple>
				<%Call csMakeList(apstrTenpoData,0,1,"NOSELECT",True,aglngTenpoCnt)%>
				</select>
			</td>
<!--'*********************** add-start Ver002 By 鈴木 店舗検索ウィンドウ追加-->
			<TD nowrap bgcolor="<% = DATA_TABLE_FIELD %>">
				<INPUT type="button" value="店舗検索" style="WIDTH: 100px" name="btnSearchTenpo" 
				       onclick="asWindowChk();csOpenTenpoSubWinS_multiChk('frmSearch.selTenpoList',<%=aglngKigyoCd%>,'<%=apstrKitenbi%>','',0,0,undefined,4)">
			</TD>
<!--'*********************** add-end   Ver002 By 鈴木-->
		</tr>
		<%End If%>
<!--'*********************** add-start Ver002 By 鈴木 JANコード出力対応-->
		<TR>
			<TD nowrap bgcolor="<% = DATA_TABLE_TITLE %>">
				<FONT color="white">ﾊﾞｰｺｰﾄﾞ種類</FONT>
			</TD>
			<TD nowrap bgcolor="<% = DATA_TABLE_FIELD %>" colspan="2">
				<INPUT type="radio" name="rdoBarCodeKbn" value="0" onclick="hidBarCodeKbn.value=this.value" checked>CODE_128
				<INPUT type="radio" name="rdoBarCodeKbn" value="1" onclick="hidBarCodeKbn.value=this.value">JAN
				<INPUT type="hidden" name="hidBarCodeKbn" value="0" >
	<INPUT type="hidden" name="hidKjunbi" value='<%=apstrKitenbi%>' >
			</TD>
		</TR>
<!--'*********************** add-end   Ver002 By 鈴木-->
		</table>
			
	</form>
	
    </td></tr>
    </table>
    
	
</body>
</html>

	<%
end sub
%>

<%
function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　	: 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = "SELECT 0,'選択なし',決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,0 FROM M_企業 WHERE 企業CD=" & apFcOwnerKigyoCd
	xSql = xSql & " UNION SELECT M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付 FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_企業修正" 
	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD" 
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,false)		
	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(Err.Number, "afGetKigyoM: " & Err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
		if aglngKigyoCnt<2 then
			call asErrorHTML(10)
			exit function
		end if	
	end select

	'決算日を求める
	apstrKessanM = cfZeroFmt(apstrKigyoData(2,1),2)	'決算月
	apstrKessanD = cfZeroFmt(apstrKigyoData(3,1),2)	'決算日
	agintNendoFlg = cint(apstrKigyoData(4,1))		'年度ﾌﾗｸﾞ
	agintGetudoFlg = cint(apstrKigyoData(5,1))		'月度ﾌﾗｸﾞ

	if apstrKigyoData(6,1)="" or isNull(apstrKigyoData(6,1)) then
		apstrKigyoData(6,1) = 0
	end if
	apstrDefDay = Format(DateAdd("d",-1*cint(apstrKigyoData(6,1)),apstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(apstrDefDay,apstrKessanD,agintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	afGetKigyoM = true	'戻値セット
	
end function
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
'*  更新履歴	: 2004/05/18 Ver 001 版数を001とする  by 山村
'*              : 2009/06/19 Ver 002 閉店店舗対応 by 鈴木
'************************************************************************
	Dim xSql	
	Dim aplngIndex				'ループカウンタ
	
	afGetTenpoM = false		'戻り値初期化
	
'************************* add-start Ver002 By 鈴木 閉店店舗対応
	Dim xTemp
	Dim xTempData()
	Dim apstrTempDay
	Dim apstrMonth
	Dim agstrDateF
	Dim agstrDateT
	'本日月度の最終日取得(決算日より求める)
	xSql = ""
	xSql = xSql & "SELECT 決算日"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	Select Case cfMkArraySearchData(xSql, xTemp, xTempData, False)
		Case SQL_NG
			'エラー
			call csOutputLogTxt(err.number, "afGetTenpoM(list.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			agintError = 99
			Exit Function
	End Select
	apstrTempDay = cfSetDatetime
	Call csGetGetudo(apstrTempDay,xTempData(0,0),xTempData(1,0),apstrMonth)	'月度取得
	Call csGetGetudoDate(apstrMonth,xTempData(0,0),xTempData(1,0),agstrDateF,agstrDateT) '月度開始日取得
	apstrKitenbi = agstrDateF
'************************* add-end   Ver002 By 鈴木	
	
'*********************** upd-start Ver002 By 鈴木 閉店店舗対応
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT M_店舗.店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END) >= '" & agstrDateF & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_店舗.店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
'	xSql = " SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD=" & Session("wk_ComCD") 
'	xSql = xSql & " ORDER BY 1,2"
'*********************** upd-end   Ver002 By 鈴木

	'検索データの取得
	apstrTenpoResult = cfMkArraySearchData(xSql,aglngTenpoCnt,apstrTenpoData,false)		
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(Err.Number, "afGetTenpoM(list.asp): " & Err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end select
		
	afGetTenpoM = true		'戻り値セット
	
end function
%>


<%
function afGetTable()
'************************************************************************
'*  関数名　　	: afGetTable() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴	: 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xSql	
	Dim aplngIndex				'ループカウンタ
	
	afGetTable = false		'戻り値初期化
	
	'SQL文作成
	xSql = " SELECT ﾃｰﾌﾞﾙ名+','+BarCode_CD+','+BarCode_NM+','+店舗CD1+','+IsNull(店舗CD2,''),表示名 FROM M_ﾊﾞｰｺｰﾄﾞ管理"
	xSql = xSql & " ORDER BY 表示順"

	'検索データの取得
	select case cfMkArraySearchData(xSql,aglngBarCnt,apstrBarData,false)	
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(Err.Number, "afGetTable(list.asp): " & Err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end select
		
	afGetTable = true		'戻り値セット
	
end function
%>
<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名　　	: asErrorHTML() 
'*  版数　　　	: 001
'*  機能概要　	: DBエラー時のHTML文作成
'*  引数　　　	: 無し
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴		: 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成	
%>
<script language="JavaScript">
<!--
function ajSetHTML()
{
	top.location.href = "error.asp?errorCd=<% = pErrCd %>";
}
//-->
</script>

<body onload="//ajSetHTML();"></body>

</html>

<%	
end sub
%>


