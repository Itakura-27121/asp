<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/24 Ver 001 版数を001とする  by 田中
'*  更新履歴　　　: 2002/02/07 Ver 002 応援先・応援元を同じフォーマットに修正  by 宮城
'*  　　　　		 : 2003/08/29 Rev 3.8.29 エラー表示時のＳＱＬ修正  by 藤田
'*                  2005/04/08 Ver 5.04.08 B_応援Fに人件費追加に伴う修正
'*                                         検索条件に"全員"が加わったことによる修正
'*                                         FC対応               by 後藤
'*                  2005/04/25 Ver 5.4.25  障害対応(No.94) エラーデータの背景をピンクで表示するように修正
'*                                                              by 後藤
'*                : 2006/01/25 Rev 7.1.25 時間給個別UP対応 by 香山
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//明細画面の値を取得
function afSendData(apstrYear,apstrMonth,apstrDay,aplngSyainCd,apstrSyainNm,aplngTenpoCd,apstrKaisi,apstrSyuryo,apMotoTenpo)
{
	document.frmMeisai.hidYear.value = apstrYear;			//年の値を取得
	document.frmMeisai.hidMonth.value = apstrMonth;			//月の値を取得
	document.frmMeisai.hidDay.value = apstrDay;				//日の値を取得
	document.frmMeisai.hidSyainCd.value = aplngSyainCd;		//社員CDの値を取得
	document.frmMeisai.hidSyainNm.value = apstrSyainNm;		//社員名の値を取得
	document.frmMeisai.hidKaisi.value = apstrKaisi;			//開始時間の値を取得
	document.frmMeisai.hidSyuryo.value = apstrSyuryo;		//終了時間の値を取得
	document.frmMeisai.hidSaki.value = aplngTenpoCd;		
	document.frmMeisai.hidMoto.value = apMotoTenpo;

	frmMeisai.action="update.asp";
	frmMeisai.target="fraUpdate";
	frmMeisai.submit();
}

//ページめくり
function afMeisaiChange(apIdx)
{
	frmMeisai.action="meisai.asp";
	frmMeisai.target="fraMeisai";
	frmMeisai.hidKensakuHoukou.value=apIdx;
	frmMeisai.submit();
}
//-->
</script>
</head>

<%
	'◆ 変数宣言 ◆
	Dim aglngKigyoCd			'引継企業CD
	Dim aglngMotoTenpoCd		'引継店舗CD(所属店舗)
	
	Dim agintKensu				'引継件数
	Dim agintHyoji				'引継表示【0:日付順 1:社員順】
	Dim agintKensakuHoukou		'引継検索方向
	Dim agintRcdNumber			'引継表示先頭位置
	Dim agintSyainKbn			'引継社員区分
	
	Dim agstrMonthS				'月初め
	Dim agstrMonthE				'月末
	Dim agstrGetudo				'月度
	Dim agintGetudoFlg			'月度ﾌﾗｸﾞ
	Dim agintShime				'締日(決算日)
	Dim agstrShimeM				'最終締月
	Dim agblnShimeFlg			'締ﾌﾗｸﾞ
	Dim agstrKirikae			'切替時刻

	Dim agstrTblData()			'検索結果データ
	Dim aglngTotalData			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim agstrDispTbl()			'表示データ用ﾃｰﾌﾞﾙ
	
	Dim aglngGyoCnt				'行番号
	Dim agintErrorFlg			'エラーﾌﾗｸﾞ
	
	Dim agintradioOuen
	
	'メイン
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'*              2005/04/08 Ver5.04.08 検索条件のラジオボタンに"全員"を追加し
'*                                    たことに伴う修正 by 後藤
'************************************************************************
Dim apstrTemp()
Dim apintTemp
Dim apstrToday

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'◆ データを変数に格納 ◆
	'引継企業CD
	'FC対応 2005/04/08 by goto 
'	aglngKigyoCd = Session("wk_ComCD")
	aglngKigyoCd = Request("hidKigyoList")

	'引継店舗CD
	aglngMotoTenpoCd = Request("hidTenpoList")
	'引継件数
	agintKensu = cint(Request("selHyoujiKensuList"))
	'引継表示【0:日付順 1:社員順】
	agintHyoji = cint(Request("hidHyoji"))
	
	'引継社員区分
	agintSyainKbn = Request("hidselSyain")
	
	'---02/01/11 miyagi
	'引継入力店舗
	agintradioOuen = cint(request("hidselOuen"))
	'---
	
	agintErrorFlg = Request("chkError")
	
	'2005/04/08 FC対応の"全員"ラジオボタン追加伴い修正。agintSyainKbn="2"を追加 by goto-----------------s
	if agintSyainKbn="0" or agintSyainKbn="" or agintSyainKbn="2" then
	'2005/04/08 FC対応の"全員"ラジオボタン追加伴い修正 by goto-----------------e
		xStr = "SELECT 締日,月度ﾌﾗｸﾞ,日付切替時刻 FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	else
		xStr = "SELECT 締日PA,月度ﾌﾗｸﾞPA,日付切替時刻 FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	end if
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		'エラーログ
		call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】:" & xStr, "Error", "GBF010")
		call asErrorHTML(99)
		exit sub
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		call asErrorHTML(2)
		exit sub
	end select

	agintShime=apstrTemp(0,0)
	agintGetudoFlg=apstrTemp(1,0)
	agstrKirikae=apstrTemp(2,0)
	agstrGetudo=Request("hidGetudo")

	'月度初/月度末を求める
    call csGetGetudoDate(agstrGetudo,agintShime,agintGetudoFlg,agstrMonthS,agstrMonthE)	

	'2005/04/08 FC対応の"全員"ラジオボタン追加伴い修正。agintSyainKbn="2"を追加 by goto-----------------s
	select case agintSyainKbn
	case "2"
		xStr = "SELECT 締年月度,締年月度PA FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD=0 "
	case "1"
		xStr = "SELECT 締年月度PA,締年月度PA FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD=0 "
	case else
		xStr = "SELECT 締年月度,締年月度 FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD=0 "
	end select

'	if agintSyainKbn="0" or agintSyainKbn="" or agintSyainKbn="2" then
	'2005/04/08 FC対応の"全員"ラジオボタン追加伴い修正 by goto-----------------e
	'2005/04/08 B_勤怠締Fに店舗CD追加対応。企業の締めファイルを検索するよう変更 by goto --------s
'		xStr = "SELECT 締年月度 FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd  & " AND 店舗CD=0"
'	else
'		xStr = "SELECT 締年月度PA FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD=0"
'	end if
	'2005/04/08 B_勤怠締Fに店舗CD追加対応。企業の締めファイルを検索するよう変更 by goto --------e
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		'エラーログ
		call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】:" & xStr, "Error", "GBF010")
		call asErrorHTML(99)
		exit sub
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		agstrShimeM="1900/01"
	case else
		if apstrTemp(0,0)>apstrTemp(1,0) then
			apstrTemp(0,0)=apstrTemp(1,0)
		end if
		agstrShimeM=apstrTemp(0,0)
	end select
	
	if agstrShimeM>=agstrGetudo then
		agblnShimeFlg=1
	else
		agblnShimeFlg=0
	end if
	
	'◆ メイン処理 ◆
	'B_応援Fよりデータを取得し、明細を表示する
	if afGetData() = false then exit sub
	
end sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData()
'*  版数　　　: 001
'*  機能概要　: B_応援Fよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'*  更新履歴　: 2001/12/04 Ver 002 店舗選択なし・エラーのみの変更  by miyagi 
'*              2005/04/08 Ver 5.04.08 労働時間の計算をしないように修正
'*                                     エラーのみ表示の表示条件変更
'*                                     "全員"ラジオボタン追加伴い修正。 by 後藤
'************************************************************************
Dim apstrDateFrom	'検索開始日
Dim apstrDateTo		'検索終了日
	
	'◆ 戻り値セット ◆
	afGetData = false
	
	'◆ データを変数に格納 ◆ 
	'検索方向
	if Request("hidKensakuHoukou")="" then
		agintKensakuHoukou=0
	else
		agintKensakuHoukou = Request("hidKensakuHoukou")
	end if
	'検索開始レコード位置
	if Request("hidRcdNumber")="" then
		agintRcdNumber=0
	else
		agintRcdNumber = Request("hidRcdNumber")
	end if
	'検索結果レコード数
	aglngTotalData = 0
	
    apstrDateFrom = Format(DateAdd("m", -1, agstrMonthS), "yyyy/mm/dd")       '入力月度の1ヶ月前月度開始日
    apstrDateTo = Format(DateAdd("m", 1, agstrMonthE), "yyyy/mm/dd")          '入力月度の1ヶ月後月度終了日
	
	
	'◆ B_応援F検索 ◆
	'2005/04/08 B_応援Fに実労働時間が追加になったので労働時間の計算をしないように修正 by goto -----s
	'SQL文作成	02/04/16 SQL改造 miyagi
	xStr = "Select B_応援F.年月日,M_社員.社員CD,M_社員.氏名,M_店舗.店舗CD,M_店舗.店舗名称,"
	xStr = xStr & "M_部署.部署CD,M_部署.部署名称,B_応援F.応援開始時間,B_応援F.応援終了時間, " 
'	xStr = xStr & "B_勤怠F.出勤時間,B_勤怠F.退勤時間,B_勤怠F.休憩1開始時間,B_勤怠F.休憩1終了時間, " 
'	xStr = xStr & "B_勤怠F.休憩2開始時間,B_勤怠F.休憩2終了時間,B_勤怠F.休憩3開始時間,B_勤怠F.休憩3終了時間,B_勤怠F.店舗CD as 元店舗,tt.店舗名称 as 元名称 " 
	xStr = xStr & "B_応援F.実労働時間,B_勤怠F.店舗CD as 元店舗,tt.店舗名称 as 元名称 " 
	xStr = xStr & "From B_応援F "
	xStr = xStr & "Inner Join M_社員 On B_応援F.企業CD=M_社員.企業CD And B_応援F.社員CD=M_社員.社員CD "
	xStr = xStr & "Inner Join M_店舗 On B_応援F.企業CD=M_店舗.企業CD And B_応援F.店舗CD=M_店舗.店舗CD "
	xStr = xStr & "Inner Join M_部署 On B_応援F.企業CD=M_部署.企業CD And B_応援F.部署CD=M_部署.部署CD "
	xStr = xStr & "Left Join B_勤怠F "
	xstr = xstr & "On B_応援F.企業CD=B_勤怠F.企業CD And B_応援F.社員CD=B_勤怠F.社員CD And B_応援F.年月日=B_勤怠F.年月日 "
	xStr = xStr & "inner join M_店舗  as tt on B_勤怠F.企業CD = tt.企業CD and B_勤怠F.店舗CD = tt.店舗CD "
	xStr = xStr & "Where (B_応援F.企業CD=" & aglngKigyoCd & ") "
	'2005/04/08 B_応援Fに実労働時間が追加になったので労働時間の計算をしないように修正 by goto -----e
	if agintErrorFlg<>"on" then
	xStr = xStr & "AND M_社員.入社年月日 <= '" & apstrDateTo & "' " 
	xStr = xStr & "AND (M_社員.退社年月日 >= '" & apstrDateFrom & "' OR M_社員.退社年月日 IS NULL OR 退社年月日='') " 
	end if
	'02/02/07	コメント miyagi	
			'miyagi 02/01/11
		'	if aglngMotoTenpoCd <> "NOSELECT" then	'店舗選択なし
		'		xStr = xStr & "And (M_社員.店舗CD=" & aglngMotoTenpoCd & " or M_社員.新店舗CD=" & aglngMotoTenpoCd & ") "
		'	end if
		'else
	if agintradioOuen = 0 then
		if aglngMotoTenpoCd <> "NOSELECT" then	'店舗選択なし
			xStr = xStr & "And (B_勤怠F.店舗CD=" & aglngMotoTenpoCd & ") "
		else
			if ccur(aglngKigyoCd)<>ccur(Session("Wk_ComCD")) then
				xStr = xStr & "And (B_勤怠F.店舗CD IN (SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND FCｵｰﾅｰ企業CD=" & Session("Wk_ComCD") & ")) "
			end if
		end if	
	else
		if aglngMotoTenpoCd <> "NOSELECT" then	'店舗選択なし
			xStr = xStr & "And (B_応援F.店舗CD=" & aglngMotoTenpoCd & ") "
		else
			if ccur(aglngKigyoCd)<>ccur(Session("Wk_ComCD")) then
				xStr = xStr & "And (B_勤怠F.店舗CD IN (SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND FCｵｰﾅｰ企業CD=" & Session("Wk_ComCD") & ")) "
			end if
		end if
	end if
		
	if agintErrorFlg<>"on" then
		xStr = xStr & "And ((B_応援F.年月日>='" & agstrMonthS & "') And (B_応援F.年月日<='" & agstrMonthE & "')) "
	end if
	if agintErrorFlg="on" then
'		xStr = xStr & "AND (not((B_勤怠F.出勤時間<>'' AND B_勤怠F.退勤時間<>'') "
'		xStr = xStr & "AND ((select case when B_勤怠F.出勤時間<= '" & agstrKirikae & "' then "
'		xStr = xStr & "rtrim(convert(char,left(B_勤怠F.出勤時間,2)+24)) + right(B_勤怠F.出勤時間,3) else B_勤怠F.出勤時間 end)<=(select case when B_応援F.応援開始時間<= '" & agstrKirikae & "' then "
'		xStr = xStr & "rtrim(convert(char,left(B_応援F.応援開始時間,2)+24)) + right(B_応援F.応援開始時間,3) "
'		xStr = xStr & "else B_応援F.応援開始時間 end) AND "
'		xStr = xStr & "(select case when B_勤怠F.退勤時間<= '" & agstrKirikae & "' then "
'		xStr = xStr & "rtrim(convert(char,left(B_勤怠F.退勤時間,2)+24)) + right(B_勤怠F.退勤時間,3) else B_勤怠F.退勤時間 end)>=(select case when B_応援F.応援終了時間<= '" & agstrKirikae & "' then "
'		xStr = xStr & "rtrim(convert(char,left(B_応援F.応援終了時間,2)+24)) + right(B_応援F.応援終了時間,3) "
'		xStr = xStr & "else B_応援F.応援終了時間 end))) "
		'2005/04/04 エラーのみ表示のエラーチェックは実労働時間のみするように修正。時間チェックは削除。 by 後藤 ----------------s
'		xStr = xStr & "AND (not(B_勤怠F.出勤時間<>'' AND B_勤怠F.退勤時間<>'' "
'		xStr = xStr & "AND (convert(varchar,replace(B_応援F.年月日,'/','')) + B_応援F.応援開始時間) "
'		xStr = xStr & "BETWEEN (convert(varchar,replace(B_勤怠F.年月日,'/','')) + B_勤怠F.出勤時間) "
'		xStr = xStr & "AND (select case when B_勤怠F.退勤時間 <= B_勤怠F.出勤時間 "
'		xStr = xStr & " THEN (convert(varchar,replace(B_応援F.年月日,'/','')+1) + B_勤怠F.退勤時間) "
'		xStr = xStr & " ELSE (convert(varchar,replace(B_応援F.年月日,'/','')) + B_勤怠F.退勤時間) end)  "
'		xStr = xStr & "AND (select case when B_応援F.応援終了時間 <= B_応援F.応援開始時間 "
'		xStr = xStr & " THEN (convert(varchar,replace(B_応援F.年月日,'/','')+1) + B_応援F.応援終了時間) "
'		xStr = xStr & " ELSE (convert(varchar,replace(B_応援F.年月日,'/','')) + B_応援F.応援終了時間) end )  "
'		xStr = xStr & "BETWEEN (convert(varchar,replace(B_勤怠F.年月日,'/','')) + B_勤怠F.出勤時間) "
'		xStr = xStr & "AND (select case when B_勤怠F.退勤時間 <= B_勤怠F.出勤時間 "
'		xStr = xStr & " THEN (convert(varchar,replace(B_応援F.年月日,'/','')+1) + B_勤怠F.退勤時間) "
'		xStr = xStr & " ELSE (convert(varchar,replace(B_応援F.年月日,'/','')) + B_勤怠F.退勤時間) end ))  "
'		xStr = xStr & "OR (B_勤怠F.出勤時間 IS NULL OR  B_勤怠F.退勤時間 IS NULL "
'		xStr = xStr & "OR B_勤怠F.出勤時間='' OR B_勤怠F.退勤時間 = '' )) "
		xStr = xStr & "AND B_応援F.実労働時間 = 0 "
		xStr = xStr & "AND B_応援F.年月日>CASE WHEN M_社員.社員区分 = 0 THEN '" & Request("hidShimeDay") & "' ELSE '" & Request("hidShimeDayPA") & "' END "
		'2005/04/04 エラーのみ表示のエラーチェックは実労働時間のみするように修正。時間チェックは削除。 by 後藤 ----------------e
	end if

	
	if agintErrorFlg<>"on" then
		'2005/04/08 FC対応の"全員"ラジオボタン追加伴い修正。agintSyainKbn<>"2"に変更 by goto-----------------s
'		if agintSyainKbn<>"" then
		if agintSyainKbn<>"2" then
		'2005/04/08 FC対応の"全員"ラジオボタン追加伴い修正。by goto-----------------e
			if agintSyainKbn="0" then
				xStr = xStr & "AND M_社員.社員区分 = 0 " 
			else
				xStr = xStr & "AND M_社員.社員区分 <> 0 " 
			end if
		end if
	end if
	
	'引継表示=「0:日付順」の場合
	if agintHyoji = 0 then
		xStr = xStr & "Order By B_応援F.年月日,M_社員.社員CD,M_店舗.店舗CD,M_部署.部署CD"
	'引継表示=「1:社員順」の場合
	else
		xStr = xStr & "Order By M_社員.社員CD,B_応援F.年月日,M_店舗.店舗CD,M_部署.部署CD"
	end if
'	Response.Write xStr	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,agintKensakuHoukou,agintKensu,agintRcdNumber,aglngTotalData,agstrTblData,true)
	
	select case agstrResultFlg	
	case SQL_DATA_NONE
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'エラー時
		'エラーログ
		call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】:" & xStr, "Error", "GBF010")
		call asErrorHTML(99)
		exit function	
	case else
	'HTML文作成
		call asEditHTML
	end select
	
	'◆ 戻り値セット ◆
	afGetData = true
	
end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'*  更新履歴　　　: 2002/02/07 Ver 002 応援先・応援元を同じフォーマットに修正  by 宮城
'*              2005/04/08 Ver 5.04.08 応援時間をSQLから取得するよう修正
'*                                     検索コマンド変更に伴う修正
'*                                     FC対応       by 後藤
'*              2005/04/25 Ver 5.4.25  障害対応(No.94) エラーデータの背景をピンクで表示するように修正
'*                                             by 後藤
'************************************************************************
Dim apintIdx		'ループカウンタ
Dim apintOuenTime	'応援時間
		
	'HTML文作成
	%>
<body>
	<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<!--ボタン・件数部-->
	<%
	'ページ判定処理
	select case agstrResultFlg
	'初回検索時,残りデータ無しの処理
	case BUTTON_NONE
	%>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%">　
					<label style="WIDTH: 75px" width="75px"></label></td>
	<%
	'最後のページのときの処理
	case BUTTON_BACK
	%>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%" align="right">　
					<input type="button" value="前のデータ" name="btnBefore" style="HEIGHT: 23px; WIDTH: 75px" width="75px" onclick="afMeisaiChange(2);"></td>
	<%
	'途中のページのときの処理
	case BUTTON_BOTH
	%>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%" align="right">　
					<input type="button" value="前のデータ" name="btnBefore" style="HEIGHT: 23px; WIDTH: 75px" width="75px" onclick="afMeisaiChange(2);"></td>
	<%
	'最初のページのときの処理
	case BUTTON_NEXT
	%>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%" align="right">　
					<label style="WIDTH: 75px" width="75px">
					</label></td>
	<%
	end select
	%>
				<td width="50%" align="center">
					<table width="200px" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
							<tr height="23px">		
							<td nowrap align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
								<font color="white">件数：</font>
								<font color="white"><strong><% = aglngTotalData %></strong></font>
								<font color="white">件（<% = agintRcdNumber/agintKensu+1%> / <% = (Clng(aglngTotalData)+agintKensu-1)\agintKensu %>ページ）</font></td></tr>	
					</table></td>
				<td width="25%" align="left">

	<%if (agstrResultFlg = BUTTON_BOTH) or (agstrResultFlg = BUTTON_NEXT) then%>
				<input type="button" value="次のデータ" name="btnAfter" style="HEIGHT: 23px; WIDTH: 75px" width="75px" onclick="afMeisaiChange(1);">
				</td></tr>
		</table>			
	<%else%>
				</td></tr>
		</table>			
	<%end if%>
	
	<table width="760px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
		<!--見出し部-->
		<tr height="20px">
			<td nowrap width="5%" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">No.</font></td>
			<td width="4%" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">日<br>付</font></td>
			<td width="4%" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">曜<br>日</font></td>
			<td nowrap width="18%" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">氏名</font></td>
			<td nowrap width="18%" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">応援元店舗名</font></td>
			<td nowrap width="18%" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">応援先店舗名</font></td>
			<td nowrap width="15%" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">応援先部署名</font></td>
			<td nowrap width="6%" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">開始<br>時刻</font></td>
			<td nowrap width="6%" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">終了<br>時刻</font></td>
			<td nowrap width="6%" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">応援<br>時間</font></td></tr>
		
		<!--明細部-->
	<%
		'ループカウンタに「0」をセット
		apintIdx = 0
		'行番号をセット
		aglngGyoCnt = agintRcdNumber + 1
		'取得レコード分繰り返す 
		Do until apintIdx > ubound(agstrTblData,2)
			'2005/04/08 応援時間はSQLから取得するように修正。少数3桁以下は切り捨て。 by goto -------s
			'apintOuenTime = afGetHour(agstrTblData(7,apintIdx),agstrTblData(8,apintIdx),agstrTblData(9,apintIdx),agstrTblData(10,apintIdx),agstrTblData(11,apintIdx),agstrTblData(12,apintIdx),agstrTblData(13,apintIdx),agstrTblData(14,apintIdx),agstrTblData(15,apintIdx),agstrTblData(16,apintIdx))
			apintOuenTime = fix ( agstrTblData(9,apintIdx) * 100 ) /100
			'2005/04/08 応援時間はSQLから取得するように修正。少数3桁以下は切り捨て。 by goto -------e
			'障害対応(No.94) エラーデータの背景をピンクで表示するように修正 2005/04/25 by goto -------------s
			if apintOuenTime = 0 then 
'			if apintOuenTime = "" then 
			'障害対応(No.94) エラーデータの背景をピンクで表示するように修正 2005/04/25 by goto -------------e
	%>
			<tr height="20px" bgcolor="LightPink"><%
			else
	%>
			<tr height="20px" bgcolor="<% = WORK_TABLE_FIELD %>"><%
			end if
	%>
				<!--No.-->
				<td nowrap align="right">
<%			if agblnShimeFlg=0 then	%>
					<a href="javascript:afSendData('<% = Datepart("yyyy",agstrTblData(0,apintIdx))  %>',
													'<% = Datepart("m",agstrTblData(0,apintIdx))  %>',
													'<% = Datepart("d",agstrTblData(0,apintIdx)) %>',
													<% = agstrTblData(1,apintIdx) %>,
													'<% = agstrTblData(2,apintIdx) %>',
													<% = agstrTblData(3,apintIdx) %>,
													'<% = agstrTblData(7,apintIdx) %>',
													'<% = agstrTblData(8,apintIdx) %>',
													<%'2005/04/08 検索コマンド修正に伴い修正 by goto ----s %>
													'<%=agstrTblData(10,apintIdx)%>');"><% = aglngGyoCnt %></a></td>
													<%'2005/04/08 検索コマンド修正に伴い修正 by goto ----e %>
<%			else	%>
				<% = aglngGyoCnt %>
<%			end if	%>
				<%IF agintErrorFlg="on" THEN	'2001/12/04	miyagi%>
				<!--日-->
					<td nowrap align="right"><% = agstrTblData(0,apintIdx) %></td>
				<%ELSE%>
					<td nowrap align="right"><% = Datepart("d",agstrTblData(0,apintIdx)) %></td>
				<%END IF%>
				<!--曜日-->
				<td nowrap align="center"><% = Format(agstrTblData(0,apintIdx),"aaa") %></td>
				<!--社員名-->
				<td align="left"><% = agstrTblData(2,apintIdx) %></td>
				<!--元店舗名-->
				<%'2005/04/08 検索コマンド修正に伴い修正 by goto ----s %>
				<td align="left"><% = agstrTblData(11,apintIdx) %></td>
				<%'2005/04/08 検索コマンド修正に伴い修正 by goto ----e %>
				<!--先店舗名-->
				<td align="left"><% = agstrTblData(4,apintIdx) %></td>
				<!--部署名-->
				<td align="left"><% = agstrTblData(6,apintIdx) %></td>
				<!--開始時間-->
				<td nowrap align="center"><% = agstrTblData(7,apintIdx) %></td>
				<!--終了時間-->
				<td nowrap align="center"><% = agstrTblData(8,apintIdx) %></td>
				<!--応援時間-->
				<%'2005/04/08 応援時間の少数3桁以下を切り捨て by goto ---------s %>
				<td nowrap align="right"><% = FormatNumber(apintOuenTime,2,-1,0,-1) %></td></tr>	
				<%'2005/04/08 応援時間の少数3桁以下を切り捨て by goto ---------e %>
			<%
			'ループカウンタ・行番号に「1」を加算	  
			apintIdx = apintIdx + 1
			aglngGyoCnt = aglngGyoCnt + 1
		Loop
	%>
	</table>
		<input type="hidden" name="hidYear">										<!--年-->
		<input type="hidden" name="hidMonth">										<!--月-->
		<input type="hidden" name="hidDay">											<!--日-->
		<input type="hidden" name="hidSyainCd">										<!--社員CD-->
		<input type="hidden" name="hidSyainNm">										<!--社員名-->
		<input type="hidden" name="hidKaisi">										<!--開始時間-->
		<input type="hidden" name="hidSyuryo">										<!--終了時間-->
		<input type="hidden" name="hidSaki">										<!--応援先店舗CD-->
		<input type="hidden" name="hidMoto">										<!--応援元店舗CD-->
		
		<input type="hidden" name="hidKensakuHoukou">								<!--検索方向-->
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNumber %>">	<!--表示先頭位置-->
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintKensu %>">	<!--表示件数-->
		<input type="hidden" name="hidHyoji" value="<% = agintHyoji %>">			<!--表示-->
		<input type="hidden" name="hidPhase" value="1">								<!--フェイズ(1：更新)-->
		<input type="hidden" name="hidExeFlg" value="99">							<!--実行フラグ(99：未実行)-->
		<input type="hidden" name="chkError" value="<% = Request("chkError") %>">	<!--エラーのみ表示-->
		
		<input type="hidden" name="hidTenpoList" value="<% = aglngMotoTenpoCd %>">	<!--所属店舗-->									<!--店舗CD-->
		<input type="hidden" name="hidShime" value="<% = agintShime %>">			<!--締日-->							<!--開始時間-->
		<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">	<!--月度ﾌﾗｸﾞ-->									<!--終了時間-->
		<input type="hidden" name="hidGetudo" value="<% = Request("hidGetudo") %>">	<!--月度-->
		<input type="hidden" name="hidselSyain" value="<% = agintSyainKbn %>">		<!--社員区分-->
		<input type="hidden" name="hidselOuen" value="<%= agintradioOuen %>">
		<input type="hidden" name="hidKbn" value="<% = request("hidKbn") %>">
		<% 'FC対応 2005/04/08 by goto -----------s %>
		<input type="hidden" name="hidKigyoList" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidFcOwnerKigyoCd" value="<%=Request("hidFcOwnerKigyoCd")%>">
		<% 'FC対応 2005/04/08 by goto -----------e %>
		<input type="hidden" name="hidShimeDay" value="<% = Request("hidShimeDay") %>">			<!--締日-->							<!--開始時間-->
		<input type="hidden" name="hidShimeDayPA" value="<% = Request("hidShimeDayPA") %>">			<!--締日-->							<!--開始時間-->
	</form>	
	</center>
</body>
</html>
	
<%
end sub
%>

<% 
function afGetHour(apstrKaisi,apstrSyuryo,apstrSyutu,apstrTaikin,apstrRest1S,_
	               apstrRest1E,apstrRest2S,apstrRest2E,apstrRest3S,apstrRest3E)
'************************************************************************
'*  関数名　　: function afGetHour(apstrKaisi,apstrSyuryo)
'*  版数　　　: 001
'*  機能概要　: 応援時間取得
'*  引数　　　: apstrKaisi : 開始時刻  apstrSyuryo : 終了時刻
'*  戻り値　　: 応援時間
'*  備考　　　:
'*  更新履歴　: 2001/09/05 Ver 001 版数を001とする  by 田中
'************************************************************************
'◆ 変数宣言 ◆
Dim aplngOuen			'応援時間
Dim apintTimeTbl(95,2)	'ﾀｲﾑﾃｰﾌﾞﾙ
Dim xIdx
Dim xCnt
		
	if apstrSyutu<>"" and apstrTaikin<>"" then 
		call cfSetTimeTbl("","",apintTimeTbl,99,0)
		call cfSetTimeTbl(apstrSyutu,apstrTaikin,apintTimeTbl,1,0)		'勤怠時間
		call cfSetTimeTbl(apstrKaisi,apstrSyuryo,apintTimeTbl,1,1)		'応援時間
		call cfSetTimeTbl(apstrRest1S,apstrRest1E,apintTimeTbl,1,2)		'休憩時間1
		call cfSetTimeTbl(apstrRest2S,apstrRest2E,apintTimeTbl,1,2)		'休憩時間2
		call cfSetTimeTbl(apstrRest3S,apstrRest3E,apintTimeTbl,1,2)		'休憩時間3
	else
		afGetHour=""
		exit function
	end if
	
	xCnt=0
	for xIdx=0 to 95
		if cint(apintTimeTbl(xIdx,0))=1 and cint(apintTimeTbl(xIdx,1))=1 and cint(apintTimeTbl(xIdx,2))=0 then
			xCnt=xCnt+1
		end if
		if cint(apintTimeTbl(xIdx,0))=0 and cint(apintTimeTbl(xIdx,1))=1 then
			afGetHour=""
			exit function
		end if
	next
	
	aplngOuen = xCnt * 15 / 60
	afGetHour = FormatNumber(aplngOuen,2,-1,0,0)
	
end function
%>

<%
Sub asErrorHTML(apintErrorCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(apintErrorCd)
'*  版数　　　: 001
'*  機能概要　: エラー表示時のHTML文作成
'*  引数　　　: apintErrorCd :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	Dim apstrMsg			'メッセージ
	
	'エラー分別
	select case apintErrorCd
		case 0
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case 1
			apstrMsg = "検索データはありませんでした"
		case 2
			apstrMsg = "勤怠基本マスタのデータが削除されています"
		case 99
			apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
	'HTML作成
%>
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>
	</body>
	</html>
	
<%
end sub
%>