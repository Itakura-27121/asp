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
'*  更新履歴　　　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'*          　　　: 2009/06/08 Rev 9.6.8  PF2次フェーズ対応 by 北原
'*          　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//クッキー取得、ラジオボタンセット
function asjGetCookie()
{
	var xrdoSearch = csGetCookie("RdoSearch");
	if (xrdoSearch==""){xrdoSearch=2}
	frmKensaku.rdoSearch[xrdoSearch].checked = true
	frmKensaku.selSearch.value = xrdoSearch
	
	afInnerHTML(xrdoSearch);
	csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo)
}
//クッキー保存
function asjSetCookie()
{
	csSetCookie("RdoSearch",frmKensaku.selSearch.value);
}
//リセット処理
function afReset()
{
	frmKensaku.reset();
	var xrdoSearch = csGetCookie("RdoSearch");
	if (xrdoSearch==""){xrdoSearch=2}
	frmKensaku.rdoSearch[xrdoSearch].checked = true
	frmKensaku.selSearch.value = xrdoSearch
	afInnerHTML(xrdoSearch);
	//frmKensaku.selTenpo.selected = false
	csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo)
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}

//企業CDのセット
function csSetKigyoCd(xIndex,xFcKubun){
	if (xIndex!=0){
		//if (xIndex==1 && xFcKubun==2){
		//	frmKensaku.hidSelectKigyoCd.value=frmKensaku.hidKigyoCd.value;
		//}else{
			frmKensaku.hidSelectKigyoCd.value=frmKensaku.selKigyo[xIndex].value;
　		//}
　		//document.frmKensaku.btnTenpo.disabled=false;
　	}else{
　		frmKensaku.hidSelectKigyoCd.value='';
　		//document.frmKensaku.btnTenpo.disabled=true;
　	}
}

// 企業選択変更時処理
function asOnChangeSelKigyo()
{
	
	// 店舗検索ボタンの使用可・不可設定
	if (frmKensaku.selKigyo.options[frmKensaku.selKigyo.selectedIndex].value == "NOSELECT") {
		// 『選択無し』が選択された場合
	    frmKensaku.btnTenpo.setAttribute("disabled", true);
	} else {
		// 企業が選択されている場合
	    frmKensaku.btnTenpo.removeAttribute("disabled");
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

-->
</script>

</head>

<%
'クッキー関数呼び出し
call csGetCookie
call csSetCookie

'変数宣言
Dim agstrJiKigyoNm				'ﾛｸﾞｲﾝ企業略称
Dim apFcZerKigyoCd				'FCｻﾞｰ企業CD(ﾛｸﾞｲﾝ企業)
Dim apFcOwnerKigyoCd			'FCｵｰﾅｰ企業CD
Dim aglngTenpoCd				'所属店舗コード

Dim apstrKigyoData()			'企業検索結果データ
Dim aglngKigyoCnt				'企業検索データ総数
Dim apstrKigyoResult			'検索結果フラグ

Dim apstrTenpoData()			'店舗検索結果データ
Dim aglngTenpoCnt				'店舗検索データ総数
Dim apstrTenpoResult			'検索結果フラグ

Dim agstrAllKigyoCd				'全対象企業CD
Dim agstrAllTenpoCd				'全対象企業CD

Dim agstrSessionID				'セッションID
Dim agstrPrcID                  'プロシージャID

Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果件数

Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim xstrYear					'年度
Dim xstrMonth					'月度
Dim xstrStartDate				'月度開始日
Dim xstrEndDate					'月度終了日
Dim agintTenpoKbn				'店舗区分（0:店舗 1:本部 2:配送部門
Dim apintFcKubun		        'FC区分
Dim apintLength		            '店舗ｺｰﾄﾞ長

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
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'*          　: 2009/06/08 Rev 9.6.8   FC区分/店舗コード長追加 by 北原
'************************************************************************
	
	'ログイン情報から変数に格納
	apFcZerKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrPrcID	   = Session("PROCID")
	
	'システム日付取得
	agstrSysDate=cfSetDatetime
	
	'FC区分
	apintFcKubun=2
	'店舗コード長
	apintLength  = 12

	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML
		exit sub
	end if

	'FCｻﾞｰ企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	'日付データ取得
	if Not (asGetDate()) then
		call asErrorHTML
		exit sub
	end if	
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	'対象日付部HTML作成
	call asMakeHizuke

	'HTML作成
	call asEditHTML
	
	'データベース接続解除
	call cfCloseDatabase
	
End Sub
%>
<%
function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: FCｻﾞｰ企業を検索
'*  更新履歴　  : 2007/10/10 Rev 7.10.10 新規作成  by 田村
'*          　  : 2009/06/08 Rev 9.6.8   企業[選択なし]時は全店舗表示する by 大庭
'************************************************************************
Dim xSql 
Dim xIdx
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = "SELECT M_企業.企業CD,'(自企業)', 0,M_企業.企業略称 FROM M_企業" 
	xSql = xSql & " WHERE M_企業.企業CD = " & apFcZerKigyoCd
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT M_企業.企業CD, M_企業.企業略称, M_企業.企業CD, M_企業.企業略称 FROM M_企業"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " (SELECT M_店舗.企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & apFcZerKigyoCd & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD "
	xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業略称 "
	xSql = xSql & " union select -99,'選択なし',-99,'' "	'企業[選択なし]	
	xSql = xSql & " ORDER BY 3" 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,false)
	Select Case apstrKigyoResult
		case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gir272")
			agintError = 3
			call asErrorHTML
			exit function
		case SQL_NG
			'Dbエラー時処理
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
	'自企業略称（ﾛｸﾞｲﾝ企業）
	agstrJiKigyoNm = apstrKigyoData(3,1)

	afGetKigyoM = true	'戻値セット

end function

function afGetTenpoM()
'************************************************************************
'*  関数名　　	: afGetTenpoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　  : 2007/10/10 Rev 7.10.10 新規作成  by 田村
'*          　  : 2009/06/08 Rev 9.6.8   閉店店舗対応、企業[選択なし]時は全店舗表示する by 北原、大庭
'************************************************************************
Dim xSql	
Dim xIdx
Dim xToday
Dim xTo
Dim xGatsudo
Dim xTemp
Dim xTempData()
	
	afGetTenpoM = false		'戻り値初期化
	
	xSql =" SELECT M_店舗.企業CD,"
    xSql = xSql & " '00000000' + right('000'+convert(varchar,M_店舗.店舗CD),4),"
	xSql = xSql & " M_店舗.店舗名称,0 FROM M_店舗 "
	xSql = xSql & " LEFT JOIN M_企業 ON M_企業.企業CD=M_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD=" & apFcZerKigyoCd
	xSql = xSql & " AND 店舗区分=0 "
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & xstrStartDate & "'"
	xSql = xSql & " UNION "
    xSql = xSql & " SELECT M_店舗.企業CD,"
    xSql = xSql & " right('0000000'+convert(varchar,M_店舗.企業CD),8) + right('000'+convert(varchar,M_店舗.店舗CD),4),"
    xSql = xSql & " M_店舗.店舗名称,M_店舗.企業CD FROM M_店舗 "
    xSql = xSql & " LEFT JOIN M_企業 ON M_企業.企業CD=M_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE FCｻﾞｰ企業CD=" & apFcZerKigyoCd 
	xSql = xSql & " AND 店舗区分=0 "
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & xstrStartDate & "'"
	'企業[選択なし]用SELECT
	xSql = xSql & " union SELECT M_店舗.企業CD,"
    xSql = xSql & " '00000000' + right('000'+convert(varchar,M_店舗.店舗CD),4),"
	xSql = xSql & " M_店舗.店舗名称,-99 FROM M_店舗 "
	xSql = xSql & " LEFT JOIN M_企業 ON M_企業.企業CD=M_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD=" & apFcZerKigyoCd
	xSql = xSql & " AND 店舗区分=0 "
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & xstrStartDate & "'"
	xSql = xSql & " UNION "
    xSql = xSql & " SELECT M_店舗.企業CD,"
    xSql = xSql & " right('0000000'+convert(varchar,M_店舗.企業CD),8) + right('000'+convert(varchar,M_店舗.店舗CD),4),"
    xSql = xSql & " M_店舗.店舗名称,-99 FROM M_店舗 "
    xSql = xSql & " LEFT JOIN M_企業 ON M_企業.企業CD=M_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE FCｻﾞｰ企業CD=" & apFcZerKigyoCd 
	xSql = xSql & " AND 店舗区分=0 "
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & xstrStartDate & "'"
	
	xSql = xSql & " ORDER BY 4,2 "
	
	'検索データの取得
	apstrTenpoResult = cfMkArraySearchData(xSql,aglngTenpoCnt,apstrTenpoData,false)		
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintError = 1
		call asErrorHTML
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gir272")
		agintError = 99
		call asErrorHTML
		exit function
	end select

	afGetTenpoM = true		'戻り値セット
	
end function
%>
<%
Function asGetDate()
'************************************************************************
'*  関数名　　: Function asGetDate() 
'*  版数　　　: 001
'*  機能概要　: 対象日付の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'************************************************************************
Dim xIdx
Dim xSql 
Dim xstrTemp()
Dim xintTemp
Dim xstrTempDay
Dim xstrNengetu
	
	asGetDate = false
	
	'決算日・月度ﾌﾗｸﾞ取得
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ,決算月 ,年度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & apFcZerKigyoCd
	select case cfMkArraySearchData(xSql,xintTemp,xstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asEditHTML(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gir270")
		agintError = 99
		call asErrorHTML
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		call asErrorHTML
		exit function
	end select
	
	call csGetGetudo(agstrSysDate,xstrTemp(0,0),xstrTemp(1,0),xstrMonth)							'対象月度取得
	call csGetGetudoDate(xstrMonth,xstrTemp(0,0),xstrTemp(1,0),xstrStartDate,xstrEndDate)			'対象日取得
	xstrYear = cfGetNendo(xstrMonth,xstrTemp(2,0),xstrTemp(3,0))									'対象年度取得

	asGetDate = true
	
End Function
	
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'*          　: 2009/06/08 Rev 9.6.8   店舗検索ウィンドウの追加 by 北原
'************************************************************************	
	Dim xIdx
	
	' 企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'仕入先リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,2,3,1,2)	'Java配列セット
	call csChgSecondListValue
	
%>

<!--HTML本文開始-->
	<body onload="asjGetCookie();" onunload="afjWinClose();">
		<form action="../gir270/crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
			<table ALIGN="center" WIDTH="470px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
				<tr height="22"  colspan="3">
					<td WIDTH="70px" bgcolor="<% = GI_TABLE_TITLE %>">
						<font color="white">検索条件</font>
					</td>
					<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
						<input type="radio" value="0" name="rdoSearch" onclick="afInnerHTML(0);selSearch.value=this.value;">年度&nbsp;
						<input type="radio" value="1" name="rdoSearch" onclick="afInnerHTML(1);selSearch.value=this.value;">月度&nbsp;
						<input type="radio" value="2" name="rdoSearch" checked onclick="afInnerHTML(2);selSearch.value=this.value;">日
						<input type="hidden" name="selSearch" value="2">			
					</td>
					<td width="100px" bgcolor="<% = GI_TABLE_FIELD %>">
						<input type="button" value="入力リセット" name="btnReset" align="center" style="HEIGHT: 20px; WIDTH: 100px" 
						onclick="afReset();afjWinClose();">
					</td>
				</tr>
				<tr height="50px" colspan="3">
					<td WIDTH="70px" nowrap bgcolor="<% = GI_TABLE_TITLE %>">
						<font color="white">対象期間</font>
						<input type="hidden" name="hidDate" value="<% =agstrSysDate %>">
						<input type="hidden" name="hidMonth" value="<% =xstrMonth %>">
						<input type="hidden" name="hidYear" value="<% =xstrYear%>">
					</td>
					<td colspan="2" nowrap bgcolor="<% = GI_TABLE_FIELD %>" id="idTaisyokikanField">
					</td>
				</tr>
				<tr>
					<td nowrap bgcolor="<% = GI_TABLE_TITLE %>">
						<font color="white">企業名(E)</font>
					</td>
					<td nowrap bgcolor="<% = GI_TABLE_FIELD %>" colspan="3">
						<select name="selKigyo" style="width:100%" size="1"
						onchange="csChgSecondListValue(frmKensaku.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
						          csSetKigyoCd(this.selectedIndex,<%=apintFcKubun%>);afjWinClose();asOnChangeSelKigyo();">
						<% call csMakeList(apstrKigyoData,0,1,null,false,aglngKigyoCnt)	%>
						</select>
					</td>
				</tr>
				<tr  colspan="3">
					<td WIDTH="70px" nowrap bgcolor="<% = GI_TABLE_TITLE %>">
						<font color="white">店舗名</font>
					</td>
					<td nowrap bgcolor="<% = GI_TABLE_FIELD %>">
						<select name="selTenpo" style="width:100%" multiple size="3">
						</select>
					</td>
					<td nowrap bgcolor="<% = GI_TABLE_FIELD %>" align ="center">
						<input align="center" type="button" name="btnTenpo" value="店舗検索" style="HEIGHT: 20px; WIDTH: 100px"
						 onclick="afjWinClose();csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=apFcZerKigyoCd%>,'<%=xstrStartDate%>',0,<%=apintFcKubun%>,frmKensaku.hidSelectKigyoCd.value,'undefined',<%=apintLength%>);" ></td></tr>
			</table>
			<input type="hidden" name="hidKigyoCd" value="<% = apFcZerKigyoCd %>">
			<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
			<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
			<input type="hidden" name="hidAllKigyoCd" value="<%=agstrAllKigyoCd%>">
			<input type="hidden" name="hidAllTenpoCd" value="<%=agstrAllTenpoCd%>">
			<input type="hidden" name="hidJiKigyoNm" value="<%=agstrJiKigyoNm%>">
			<input type="hidden" name="hidSelectKigyoCd" value='' >
		</form>
	</body>
</html>
<%
	call csOpenTenpoSubWinS_multiChk	
End Sub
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
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gir270/error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub

Sub asMakeHizuke()
'************************************************************************
'*  関数名    : Sub asMakeHizuke() 
'*  版数      : 001
'*  機能概要  : 日付HTML作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴  : 2007/10/10 Rev 7.10.10 新規作成  by 田村
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg){
var apstrHTML;
var apstrHTML_S;
var apstrHTML_E;
var apOnclick;
	if (apFlg==2) {
		apOnclick="onclick='afGetYoubi_S();afGetYoubi_E();'";
	}

//対象期間開始日付
	//年度
	if (apFlg==0){
		apstrHTML_S = "<select name='selYear_S' size='1' " + apOnclick + ">";
<%		for apintIdx = cint(xstrYear) - 2 to cint(xstrYear)
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select>年度";
	}
	//月度	
	if (apFlg==1){
		apstrHTML_S = "<select name='selYear_S' size='1' " + apOnclick + ">";
<%		for apintIdx = cint(Datepart("yyyy",xstrMonth)) - 2 to cint(Datepart("yyyy",xstrMonth))
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select>年";
		apstrHTML_S = apstrHTML_S + "<select name='selMonth_S' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select>月度";
	}
	//日
	if (apFlg==2){
		apstrHTML_S = "<select name='selYear_S' size='1' " + apOnclick + ">";
<%		for apintIdx = cint(Datepart("yyyy",agstrSysDate)) - 2 to cint(Datepart("yyyy",agstrSysDate))
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select>年";
		apstrHTML_S = apstrHTML_S + "<select name='selMonth_S' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select>月";
		apstrHTML_S = apstrHTML_S + "<select name='selDay_S' size='1' onchange='afGetYoubi_S();'>";
<%		for apintIdx = 1 to 31
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select>日&nbsp;<font id='idYoubi_S'></font>";
	}
	
//対象期間終了日付(システム日付)	
	apstrHTML_E = "<select name='selYear_E' size='1' " + apOnclick + ">";
	if (apFlg==0){
<%		for apintIdx = cint(xstrYear) - 2 to cint(xstrYear)
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select>年度";
	}
	if (apFlg==1){
<%		for apintIdx = cint(Datepart("yyyy",xstrMonth)) - 2 to cint(Datepart("yyyy",xstrMonth))
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select>年";
		apstrHTML_E = apstrHTML_E + "<select name='selMonth_E' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select>月度";
	}
	if (apFlg==2){
<%		for apintIdx = cint(Datepart("yyyy",agstrSysDate)) - 2 to cint(Datepart("yyyy",agstrSysDate))
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select>年";
		apstrHTML_E = apstrHTML_E + "<select name='selMonth_E' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>			apstrHTML_E = apstrHTML_E + "</select>月";
			apstrHTML_E = apstrHTML_E + "<select name='selDay_E' size='1' onchange='afGetYoubi_E();'>";
<%			for apintIdx = 1 to 31
%>				apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%			next
%>			apstrHTML_E = apstrHTML_E + "</select>日&nbsp;<font id='idYoubi_E'></font>";
	}
		
	apstrHTML = apstrHTML_S + "    ～ <br>" + apstrHTML_E;
	idTaisyokikanField.innerHTML=apstrHTML;

//デフォルト値セット
	//対象期間開始日付
	if (apFlg==0){
		frmKensaku.selYear_S.value=<% = xstrYear%>;
	}
	if (apFlg==1){
		frmKensaku.selYear_S.value=<% = Datepart("yyyy",xstrMonth)%>;
		frmKensaku.selMonth_S.selectedIndex=<% = Datepart("m",xstrMonth)-1%>;
	}
	if (apFlg==2){
		frmKensaku.selYear_S.value=<% = Datepart("yyyy",xstrStartDate)%>;
		frmKensaku.selMonth_S.selectedIndex=<% = Datepart("m",xstrStartDate)-1%>;
		frmKensaku.selDay_S.selectedIndex=<% = Datepart("d",xstrStartDate)-1%>;
		afGetYoubi_S();
	}
	//対象期間終了日付(システム日付)
	if (apFlg==0){
		frmKensaku.selYear_E.value=<% = xstrYear%>;
	}
	if (apFlg==1){
		frmKensaku.selYear_E.value=<% = Datepart("yyyy",xstrMonth)%>;
		frmKensaku.selMonth_E.selectedIndex=<% = Datepart("m",xstrMonth)-1%>;
	}
	if (apFlg==2){
		frmKensaku.selYear_E.value=<% = Datepart("yyyy",agstrSysDate)%>;
		frmKensaku.selMonth_E.selectedIndex=<% = Datepart("m",agstrSysDate)-1%>;
		frmKensaku.selDay_E.selectedIndex=<% = Datepart("d",agstrSysDate)-1%>;
		afGetYoubi_E();
	}
}

//曜日名表示
function afGetYoubi_S(){
	<% csGetDayname "document.frmKensaku.selYear_S", _
					"document.frmKensaku.selMonth_S", _
					"document.frmKensaku.selDay_S","idYoubi_S" %>
	return true;
}
function afGetYoubi_E(){
	<% csGetDayname "document.frmKensaku.selYear_E", _
					"document.frmKensaku.selMonth_E", _
					"document.frmKensaku.selDay_E","idYoubi_E" %>
	return true;
}


//検索
function afNengapiChk(){
var xDate_S
var xDate_E
	
	switch (Number(frmKensaku.selSearch.value)){
		case 0:
			xDate_E = frmKensaku.selYear_E.value;
			if (frmKensaku.hidYear.value<xDate_E){
				alert("未来データの入力できません");
				return;
			}
			xDate_S = frmKensaku.selYear_S.value;
			if(xDate_S>xDate_E){
				alert("日付の範囲指定が誤っています");
				return false;
			}
			break;
		case 1:
			xDate_E = frmKensaku.selYear_E.value + '/' + frmKensaku.selMonth_E.value;
			if (frmKensaku.hidMonth.value<xDate_E){
				alert("未来データの入力できません");
				return;
			}
			xDate_S = frmKensaku.selYear_S.value + '/' + frmKensaku.selMonth_S.value;
			if(xDate_S>xDate_E){
				alert("日付の範囲指定が誤っています");
				return false;
			}
			break;
		case 2:
			//日付妥当性ﾁｪｯｸ
			<% csChkDate "frmKensaku.selYear_S","frmKensaku.selMonth_S","frmKensaku.selDay_S" %>
			<% csChkDate "frmKensaku.selYear_E","frmKensaku.selMonth_E","frmKensaku.selDay_E" %>
			//未来日付ﾁｪｯｸ		
			xDate_E = frmKensaku.selYear_E.value + '/' + frmKensaku.selMonth_E.value + '/' + frmKensaku.selDay_E.value;
			if (frmKensaku.hidDate.value<xDate_E){
				alert("未来データの入力できません");
				return;
			}
			//開始日<=終了日ﾁｪｯｸ
			<% csDatecompare "frmKensaku.selYear_S","frmKensaku.selMonth_S","frmKensaku.selDay_S","frmKensaku.selYear_E","frmKensaku.selMonth_E","frmKensaku.selDay_E" %>
			break;
		default:
	}
	return true;
}

//-->
</script>
<%
end sub
%>
