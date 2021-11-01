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
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面
'*  備考        :
'*  更新履歴    : 2010/03/02 Rev 10.3.2 新規作成※[gjr200]流用 by M.Iiduka
'*              : 2010/05/13 Rev 10.5.13 業者情報の出力選択を追加 by 鈴木
'*              : Rev 12.5.24 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
	'■変数宣言
	Dim apintErrCd		'エラー処理コード
	Dim aplngShiireCd	'ログオン仕入先CD
	Dim aplngEigyoCd	'ログオン営業所CD
	'企業一覧保持変数
	Dim aparrKigyoDataTbl()
	Dim apintKigyoDataCnt
	'店舗一覧保持変数
	Dim aparrTenpoDataTbl()
	Dim apintTenpoDataCnt
	
	Dim apstrLblUriagebiDate	'売上日ラベル
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

var subWin
//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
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

//選択･入力値チェック
function afInputChk()
{
	// 開いているサブウィンドウを閉じる
	asWindowClose();
	
	if (afTaishobiChk()==false) {	//対象日チェック
		return false;
	}

	// 出力対象チェック
	if ((document.frmKensaku.chkOutput.checked == false) && (document.frmKensaku.chkOutputHikae.checked == false)) {
		alert('出力対象を一つ以上選択して下さい');
		return false;
	}
	
	return true;
}

//対象日チェック
function afTaishobiChk()
{
	//日付の妥当性チェック
	<% csChkDate "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day" %>
	<% csChkDate "document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>
	//大小比較チェック
	<% csDatecompare "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day","document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>	
	return true;
}

//SQLチェック
function csFuncChkSQL(txtBox)
{
	var xValue=txtBox.value;
	<%'シングルクォーテーションを削除%>
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	<%'ダブルクォーテーションを削除%>
	while(xValue.search('["]')!=-1){
		xValue=xValue.replace('"', '');
	}
	txtBox.value = xValue;
	return true;
}

//桁数チェック
function cfChkLength(apData, maxLength)
{
	var txt;
	var xValue=apData.value;
	var i;
	var cnt;
	txt = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｧｨｩｪｫｯｬｭｮｰ､｡｢｣ﾞﾟ･";
	cnt = 0;
	for(i=0; i<xValue.length; i++){ 
		if (escape(xValue.charAt(i)).length >= 4){
			if (txt.indexOf(xValue.charAt(i),0) == -1){
				cnt+=2; 
			}else{
				cnt++;}
		}else{ 
			cnt++;}
	}
	if (cnt > maxLength){
		alert(maxLength + "字数以内で入力してください(全角文字の文字数は２で数える)");
		if(apData.disabled == false){
			document.frmKensaku.outputCompName.focus();
		}
		return false;
	}
	return true;
}

//曜日名表示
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

//店舗検索ポップアップ画面
function asOpenTenpoSubWin(apstrTenpo,apstrKigyo,apstrEigyo,apstrTaisyoToYear,apstrTaisyoToMonth,apstrTaisyoToDay){
	var url
	var option
	var apstrTaisyoToDate = apstrTaisyoToYear + '/' + apstrTaisyoToMonth + '/' + apstrTaisyoToDay
	url = 'subwin_tenpo/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo + '&apstrEigyo=' + apstrEigyo + '&apstrBaseDate=' + apstrTaisyoToDate;
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

function afPreview()
{
	//frmReset.action='crw.asp';
	frmReset.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	frmReset.target = "RptFrame";
	frmReset.submit();
}

//クッキー取得、チェックボックスセット
function asjGetCookie()
{
	var xchk1 = csGetCookie("gjr250OutputFC");
	var xchk2 = csGetCookie("gjr250KamokuHyoji");
	var xchk3 = csGetCookie("gjr250SokeiHyoji");
	var xchk4 = csGetCookie("gjr250Order");
	var xchk5 = csGetCookie("gjr250OutputHon");
	var xchk6 = csGetCookie("gjr250OutputHikae");
	var xchk7 = csGetCookie("gjr250HikaeInfo");

	//FCｵｰﾅｰ企業名優先
	frmKensaku.chkOutputFC.checked = !(xchk1=='false')
	//科目計表示ﾌﾗｸﾞ
	frmKensaku.chkKamoku.checked = (xchk2=='true');
	//総計表示ﾌﾗｸﾞ
	frmKensaku.chkSokei.checked = (xchk3=='true');
	//出力順
	frmKensaku.selOrder[1].selected = (xchk4=='true');
	//出力対象 - 納品明細書
	frmKensaku.chkOutput.checked = !(xchk5=='false');
	//出力対象 - 納品明細書(控)
	frmKensaku.chkOutputHikae.checked = !(xchk6=='false');
	//出力情報(控)
	frmKensaku.chkHikaeInfo.checked = (xchk7=='true');
	
}

//クッキー保存
function asjSetCookie()
{
	csSetCookie("gjr250OutputFC",frmKensaku.chkOutputFC.checked);
	csSetCookie("gjr250KamokuHyoji",frmKensaku.chkKamoku.checked);
	csSetCookie("gjr250SokeiHyoji",frmKensaku.chkSokei.checked);
	csSetCookie("gjr250Order",frmKensaku.selOrder[1].selected);
	csSetCookie("gjr250OutputHon",frmKensaku.chkOutput.checked);
	csSetCookie("gjr250OutputHikae",frmKensaku.chkOutputHikae.checked);
	csSetCookie("gjr250HikaeInfo",frmKensaku.chkHikaeInfo.checked);
}

function csSetCookie(key,val){
         tmp = key+"="+escape(val)+ ";";
         tmp+= "expires=Fri, 31-Dec-2030 23:59:59;" ;
         document.cookie=tmp;
}

//-->
</script>
</head>
<%
	'クッキー値取得
	Call csGetCookie
	
	Call csChgSecondListValue()
	Call csResetSel
	
	'主処理
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名	: sub asMain()
'*  機能概要	: メイン処理
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2010/03/02 Rev 10.3.2 新規作成※[gjr200]流用 by M.Iiduka
'*				: Rev 12.5.24 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'セッション値取得
	aplngShiireCd = CLng(Trim(Session("wk_ComCD")))
	aplngEigyoCd  = CLng(Trim(Session("wk_BrcCD")))
	
	'DB接続
	If Not cfConnectDatabase() Then 
		Call csOutputLogTxt(err.number, "asMain(kensaku.asp):ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ " &  err.Description, "Error","gjr250")
		apintErrCd = 99
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の企業データ取得
	If Not afGetKigyo() Then
		Call asErrorHTML
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'検索条件の店舗データ取得
	If Not afGetTenpo() Then
		Call asErrorHTML
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'売上日ラベル取得
	If Not afGetLblUriagebiDate() Then
		Call asErrorHTML
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'HTML作成
	Call asMakeHTML
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2010/03/02 Rev 10.3.2 新規作成※[gjr200]流用 by M.Iiduka
'************************************************************************
	Dim xSql
	
	afGetKigyo = False
	
	'企業マスタからデータ取得
	xSql = ""
	xSql = xSql & "SELECT DISTINCT "
	xSql = xSql & "       M_店舗仕入先選択.企業CD"
	xSql = xSql & "     , M_企業.企業略称 "
	xSql = xSql & "  FROM M_店舗仕入先選択"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_仕入先営業所設定"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業仕入先"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_企業.企業CD "
	xSql = xSql & " WHERE M_店舗仕入先選択.仕入先CD = " & aplngShiireCd
	If aplngEigyoCd <> 0 Then
		xSql = xSql & " AND M_仕入先営業所設定.営業所CD = " & aplngEigyoCd
	end if
	xSql = xSql & " ORDER BY 1"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintKigyoDataCnt, aparrKigyoDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(crw.asp):" & err.Description & "【SQL】" & xSql  , "Error", "gjr250")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
	afGetKigyo = True
	
End Function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2010/03/02 Rev 10.3.2 新規作成※[gjr200]流用 by M.Iiduka
'*          　: Rev 11.9.28 営業所選択無しの場合、店舗営業所設定マスタが設定ありの店舗を表示しないように修正
'************************************************************************
	Dim xSql
	Dim xResult
	
	afGetTenpo = False
	
	'相手先店舗取得
	xSql = ""
	xSql = xSql & "SELECT M_店舗.企業CD"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗仕入先選択"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗仕入先選択.企業CD" 
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD" 
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM M_仕入先営業所設定"
	xSql = xSql & "         WHERE 仕入先CD = " & Session("WK_ComCd")
	xSql = xSql & "       ) M_仕入先営業所設定"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD   = M_仕入先営業所設定.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD   = M_仕入先営業所設定.店舗CD"
	xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & "  WHERE M_店舗仕入先選択.仕入先CD = " & aplngShiireCd
	xSql = xSql & "    AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "              THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111) "
	xSql = xSql & "              ELSE '9999/99/99' END"
	xSql = xSql & "        ) >= '" & format(now(),"yyyy/mm/dd") & "'"
	If aplngEigyoCd = 0 Then
		'営業所選択無しの場合、店舗営業所設定マスタが設定ありの店舗を表示しない
		xSql = xSql & "   AND M_仕入先営業所設定.仕入先CD IS NULL"
	Else
		xSql = xSql & "   AND M_仕入先営業所設定.営業所CD = " & aplngEigyoCd
	End If
	xSql = xSql & " ORDER BY 1,2"
	'SQL実行
	xResult = cfMkArraySearchData(xSql, apintTenpoDataCnt, aparrTenpoDataTbl, False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjr250")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 2
			Exit Function
	End Select
	
	
	'親子セレクトボックスの生成
	cgstrSecondValueNm	= "valTenpo"							'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtTenpo"							'店舗リストボックスTEXT  JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"							'店舗リスト企業毎カウントJAVA格納配列名
	Call csMoveArray(aparrKigyoDataTbl,cgintFirst)				'配列セット(企業)
	Call csMoveArray(aparrTenpoDataTbl,cgintSecond)				'配列セット(店舗)
	Call csMakeSecondArray(xResult,apintKigyoDataCnt,0,0,1,2)	'Java配列セット
	
	afGetTenpo = True
	
End Function

Function afGetLblUriagebiDate()
'************************************************************************
'*  関数名      : Function afGetLblUriagebiDate()
'*  機能概要    : 売上日ラベル取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.5.24 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblUriagebiDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=2"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='売上日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblUriagebiDate(kensaku.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjr250")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apstrLblUriagebiDate = "売上日"
		Case SQL_SUCCESS
			apstrLblUriagebiDate = xTemp
	End Select
	
	'正常終了
	afGetLblUriagebiDate = True
	
End Function

Sub asMakeHTML()
'************************************************************************
'*  関数名		: Sub asMakeHTML() 
'*  機能概要	: HTML文作成
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2010/03/02 Rev 10.3.2 新規作成※[gjr200]流用 by M.Iiduka
'*				: Rev 11.9.28 店舗セレクトボックスの閉店店舗対応 by 田坂
'*				: Rev 12.5.24 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xYear_First		'年始め
	Dim xYear_Last		'年終わり
	Dim xIdx			'ループカウンタ
	Dim xDay
	Dim xYear
	Dim xMonth
	
	Dim xChgSelTenpo

	'年始め、終わりセット
	xYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	xYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
	
	xYear  = DatePart("yyyy",now)
	xMonth = DatePart("m",now)
	xDay   = DatePart("d",now)
	
	'店舗セレクトボックス生成Javascript
	xChgSelTenpo = "csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,true,true,valTenpo,txtTenpo,cntTenpo);"
%>
<script Language="JavaScript">
<!--
function asOpenTenpoSubWin(apstrTenpo,apstrKigyo,apstrBaseDate){
	var url
	var option

	url = '../subwin/tenpo_heiten/tenpo_heiten.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo + '&apstrBaseDate=' + apstrBaseDate;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
-->
</script>
<body onload="asjGetCookie();frmKensaku.TaishoFrom_Year.focus();afGetYoubiFrom();afGetYoubiTo();<%= xChgSelTenpo%>">
<form action method="POST" name="frmKensaku">
	<table height="100%" width="100%" align="center">
	<tr>
		<td>
			<table width="550px" BORDER="1" CELLSPACING="1" CELLPADDING="0" align="center" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
			<%'-- 売上日 --%>
			<tr height="43px">
				<td nowrap width="100px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">&nbsp;<% = apstrLblUriagebiDate %></font>
				</td>
				<td nowrap bgcolor="<% = REFER_TABLE_FIELD %>" colspan="2">
					<select size="1" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiFrom();">
						<%For xIdx = (xYear - 1) To (xYear + 1)%>
						<option value="<%=xIdx%>" <%If xIdx = xYear Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>年				
					<select size="1" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
						<%For xIdx = 1 To  12%>
						<option value="<%=xIdx%>" <%If xIdx = xMonth Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>月
					<select size="1" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
						<%For xIdx = 1 To  31%>
						<option value="<%=xIdx%>" <%If xIdx = xDay Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>日
					<font id="YoubiFrom"></font>&nbsp;&nbsp;～<br>
					<select size="1" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
						<%For xIdx = (xYear - 1) To (xYear + 1)%>
						<option value="<%=xIdx%>" <%If xIdx = xYear Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>年
					<select size="1" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
						<%For xIdx = 1 To  12%>
						<option value="<%=xIdx%>" <%If xIdx = xMonth Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>月
					<select size="1" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
						<%For xIdx = 1 To  31%>
						<option value="<%=xIdx%>" <%If xIdx = xDay Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>日
					<font id="YoubiTo"></font>
				</td>
				<td bgcolor="<% = REFER_TABLE_FIELD %>" align="center">
					<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px;" name="btnReset" 
							onclick="asWindowClose();reset();asjGetCookie();afGetYoubiFrom();afGetYoubiTo();<%= xChgSelTenpo%>">
				</td>
			</tr>
			<%'-- 企業選択 --%>
			<tr HEIGHT="22px">
				<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
					<font color="white">&nbsp;企業名</font>
				</td>
				<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap colspan="3">
					<select name="selKigyo" style="width:290px" onchange="<%= xChgSelTenpo%>">
						<%Call csMakeList(aparrKigyoDataTbl, 0, 1, Null, True, apintKigyoDataCnt)%>
					</select>
				</td>
			</tr>
			<%'-- 店舗選択 --%>
			<tr HEIGHT="22px">
				<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
					<font color="white">&nbsp;店舗名</font>
				</td>
				<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap colspan="3">
					<select name="selTenpo" style="WIDTH:290px">
					</select>&nbsp;
					<input type="button" name="btnSearch" value="店舗名検索" style="width:80px" onclick="asOpenTenpoSubWin('frmKensaku.selTenpo',frmKensaku.selKigyo.value,'<%=Format(Now(), "yyyy/mm/dd")%>');">
				</td>
			</tr>
			<%'-- 出力区分、出力順 --%>
			<tr HEIGHT="22px">
				<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">&nbsp;出力区分</font></td>
				<td bgcolor="<% = REFER_TABLE_FIELD %>" WIDTH="200px">
					<select name="selKbn" style="WIDTH: 100px">
						<option selected value="0">確定分のみ</option>
						<option value="1">全て</option>
					</select>
				</td>
				<td bgcolor="<% = REFER_TABLE_TITLE %>" width="80px"><font color="white">&nbsp;出力順</font></td>
				<td bgcolor="<% = REFER_TABLE_FIELD %>" WIDTH="200px">
					<select name="selOrder" style="WIDTH:100%">
						<option selected value="0">伝票毎出力</option>
						<option value="1">｢本｣･｢控｣毎出力</option>
					</select>
				</td>
			</tr>
			<%'-- 出力区分、出力順 --%>
			<tr>
				<td HEIGHT="44px" bgcolor="<% = REFER_TABLE_TITLE %>" rowspan="2">
					<font color="white">&nbsp;表示条件</font>
				</td>
				<td HEIGHT="22px" bgcolor="<% = REFER_TABLE_FIELD %>">
					<label for="chkKamoku"><input type="checkbox" name="chkKamoku" id="chkKamoku">科目計出力</label>
				</td>
				<td bgcolor="<% = REFER_TABLE_TITLE %>" width="80px" rowspan="2">
					<font color="white">&nbsp;出力対象</font>
				</td>
				<td bgcolor="<% = REFER_TABLE_FIELD %>">
					<label for="chkOutput"><input type="checkbox" name="chkOutput" id="chkOutput">納品明細書</label>
				</td>
			</tr>
			<tr>
				<td HEIGHT="22px" bgcolor="<% = REFER_TABLE_FIELD %>">
					<label for="chkSokei"><input type="checkbox" name="chkSokei" id="chkSokei">総計出力</label>
				</td>
				<td bgcolor="<% = REFER_TABLE_FIELD %>">
					<label for="chkOutputHikae"><input type="checkbox" name="chkOutputHikae" id="chkOutputHikae">納品明細書(控)</label>
				</td>
			</tr>
			<%'-- 出力企業 --%>
			<tr HEIGHT="22px">
				<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
					<font color="white">&nbsp;出力企業</font>
				</td>
				<td bgcolor="<% = REFER_TABLE_FIELD %>" colspan="3">
					<label for="chkOutputFC"><input type="checkbox" name="chkOutputFC" id="chkOutputFC">FCｵｰﾅｰ企業名優先</label>
				</td>
			</tr>
			<%'-- 出力情報(控) --%>
			<tr HEIGHT="22px">
				<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
					<font color="white">&nbsp;出力情報(控)</font>
				</td>
				<td bgcolor="<% = REFER_TABLE_FIELD %>" colspan="3">
					<label for="chkHikaeInfo"><input type="checkbox" name="chkHikaeInfo" id="chkHikaeInfo">業者情報(控の商品情報に業者食材CD、業者食材名を表示)</label>
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<%'[gjr200]とあわせるため、hiddenとして値を指定%>
	<input type="hidden" name="selEigyo"       value="<%=Session("wk_BrcCD")%>">
	<input type="hidden" name="selHaisoG"      value="NOSELECT">
	<input type="hidden" name="selHaisoR"      value="NOSELECT">
	<input type="hidden" name="chkCompName"    value="">
	<input type="hidden" name="outputCompName" value="">
	<input type="hidden" name="hidHakkoKbn"    value="0">
	<input type="hidden" name="hidGyoshaCd"    value="<%=aplngShiireCd%>">
	<input type="hidden" name="hidUserId"      value="<%=Session("LogonID")%>">
	<input type="hidden" name="hidSessionId"   value="<%=session.SessionID%>">
	<input type="hidden" name="hidPage"        value="<%=request("hidPage")%>">
	<input type="hidden" name="hidDate"        value="<%=request("hidDate")%>">
	<input type="hidden" name="hidTime"        value="<%=request("hidTime")%>">
</form>
<form name="frmReset" target="" action="" method="POST">
	<input type="hidden" name="hidReset"     value="1">
	<input type="hidden" name="hidSessionId" value="<%=session.SessionID%>">
	<input type="hidden" name="hidSystime"   value="">
	<input type="hidden" name="hidHakkoKbn"  value="0">
	<input type="hidden" name="hidPage"      value="<%=request("hidPage")%>">
	<input type="hidden" name="hidDate"      value="<%=request("hidDate")%>">
	<input type="hidden" name="hidTime"      value="<%=request("hidTime")%>">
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
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/02 Rev 10.3.2 新規作成※[gjr200]流用 by M.Iiduka
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "../gjr200/error.asp?errorCd=<% = apintErrCd %>";
}
-->
</script>
<body OnLoad="GotoError();">
</body>
<%
End Sub
%>
