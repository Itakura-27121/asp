<%@ Language=VBScript %><% Option Explicit %>


<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<%
'************************************************************************
'*	ファイル名	: meisai.asp
'*  版数			: 001
'*  機能概要		: 検索結果表示
'*  備考			:
'*  更新履歴		: 2003/03/11 Ver 001 版数を001とする  by 幸
'************************************************************************
%>

<%

	'共通変数
	Dim agintPhase			'ﾌｪｰｽﾞ
	Dim agintError							'エラー処理コード
	Dim i					'カウンタ

	'検索ﾊﾟﾗﾒｰﾀ変数
	Dim apstrSearchData()	'検索結果データ
	Dim apintRecNum			'レコードナンバー
	Dim apintRecCnt			'検索データ総数
	Dim apintSearchHoko		'検索方向
	Dim apstrKbn			'対象区分
	Dim apstrSearchDateFrom	'処理日FROM
	Dim apstrSearchDateTo	'処理日TO
	Dim apstrObjectName		'対象名
	Dim apstrTantoID		'担当ID
	Dim apstrCheckNew		'最新チェック
	Dim apstrCheckTochu		'開発中チェック
	Dim apstrCheckRelese	'本番ﾘﾘｰｽチェック
	Dim apstrCheckYotei		'本番予定チェック
	Dim apstrSearchName		
	Dim apstrSearchId		'プログラムID
	Dim apstrSearchSyori	'処理内容
		
	'ｺﾝﾎﾞﾎﾞｯｸｽ用変数
	Dim agstrKbnDataTbl()					'区分名保存配列
	Dim agstrKbnDataCnt						'区分名保存配列・件数
	Dim agstrTantoDataTbl()					'担当者名保存配列
	Dim agintTantoDataCnt					'担当者名保存配列・件数
	Dim agstrProgram()
	Dim agintProgramCnt
	Dim agstrSysDate						'システム日付

	'ﾌｨｰﾙﾄﾞ変数
	Dim agstrKbn				'対象区分
	Dim agstrObjectID			'対象名
	Dim agstrObjectName			'対象名称
	Dim aglngMeasure			'ﾒｼﾞｬｰ
	Dim aglngMinor				'ﾏｲﾅ
	Dim aglngRevision			'ﾘﾋﾞｼﾞｮﾝ
	Dim aghidMeasure			'ﾒｼﾞｬｰ
	Dim aghidMinor				'ﾏｲﾅ
	Dim aghidRevision			'ﾘﾋﾞｼﾞｮﾝ
	Dim agstrShoriStartDate		'処理開始日付
	Dim agstrShoriStartYear		'処理開始年
	Dim agstrShoriStartMonth	'処理開始月
	Dim agstrShoriStartDay		'処理開始日
	Dim agstrShoriEndDate		'処理終了日付
	Dim agstrShoriEndYear		'処理終了年
	Dim agstrShoriEndMonth		'処理終了月
	Dim agstrShoriEndDay		'処理終了日
	Dim agstrShoriNaiyo			'処理内容
	Dim agstrTantoID			'担当ID
	Dim agstrReleasePlanDate	'本番予定日付
	Dim agstrReleasePlanYear	'本番予定年
	Dim agstrReleasePlanMonth	'本番予定月
	Dim agstrReleasePlanDay		'本番予定日
	Dim agstrDemoPlanDate		'ﾃﾞﾓ予定日付
	Dim agstrDemoPlanYear		'ﾃﾞﾓ予定年
	Dim agstrDemoPlanMonth		'ﾃﾞﾓ予定月
	Dim agstrDemoPlanDay		'ﾃﾞﾓ予定日
	Dim agstrTestPlanDate		'ﾃｽﾄ予定日付
	Dim agstrTestPlanYear		'ﾃｽﾄ予定年
	Dim agstrTestPlanMonth		'ﾃｽﾄ予定月
	Dim agstrTestPlanDay		'ﾃｽﾄ予定日
	Dim agstrReleaseDate		'本番リリース日付
	Dim agstrReleaseYear		'本番リリース年
	Dim agstrReleaseMonth		'本番リリース月
	Dim agstrReleaseDay			'本番リリース日
	Dim agstrDemoDate			'ﾃﾞﾓリリース日付
	Dim agstrDemoYear			'ﾃﾞﾓリリース年
	Dim agstrDemoMonth			'ﾃﾞﾓリリース月
	Dim agstrDemoDay			'ﾃﾞﾓリリース日
	Dim agstrTestDate			'ﾃｽﾄリリース日付
	Dim agstrTestYear			'ﾃｽﾄリリース年
	Dim agstrTestMonth			'ﾃｽﾄリリース月
	Dim agstrTestDay			'ﾃｽﾄリリース日
	Dim agstrUpdateDate			'更新日
	

	'セッションの値設定
	call cfSessionSet
	'メイン
	Call Main
	'Call csChkChgVal("frmMeisai.chkSentaku")


Sub Main()
'************************************************************************
'*  関数名　　: Sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2003/03/19 Ver 001 版数を001とする  by 幸
'************************************************************************

	agintPhase = Request("hidPhase")	'フェーズ設定

	'ﾌｨｰﾙﾄﾞ項目取得
	agstrKbn = Request("selKbn")							'対象区分
	agstrObjectName = Request("txtObjectName")				'対象名
	agstrObjectID = Request("txtObjectID")					'対象名称
	aglngMeasure = Request("txtMeasure")					'ﾒｼﾞｬｰ
	aglngMinor = Request("txtMinor")						'ﾏｲﾅ
	aglngRevision = Request("txtRevision")					'ﾘﾋﾞｼﾞｮﾝ
	aghidMeasure = Request("hidMeasure")					'ﾒｼﾞｬｰ
	aghidMinor = Request("hidMinor")						'ﾏｲﾅ
	aghidRevision = Request("hidRevision")					'ﾘﾋﾞｼﾞｮﾝ
	agstrShoriNaiyo = Request("txtShoriNaiyo")				'処理内容
	agstrTantoID = Request("selTanto")						'担当ID
	If agstrTantoID = "" Then
		agstrTantoID = "0"
	End If
	agstrShoriStartYear = Request("txtShoriStartYear")		'処理開始年
	agstrShoriStartMonth = Request("selShoriStartMonth")	'処理開始月
	agstrShoriStartDay = Request("selShoriStartDay")		'処理開始日
	If agstrShoriStartYear = "" Then						'処理開始日付
		agstrShoriStartDate = ""
	Else
		agstrShoriStartDate = cfFormatDate(agstrShoriStartYear, agstrShoriStartMonth, agstrShoriStartDay)
	End If
	agstrShoriEndYear = Request("txtShoriEndYear")			'処理終了年
	agstrShoriEndMonth = Request("selShoriEndMonth")		'処理終了月
	agstrShoriEndDay = Request("selShoriEndDay")			'処理終了日
	If agstrShoriEndYear = "" Then							'処理終了日付
		agstrShoriEndDate = ""
	Else
		agstrShoriEndDate = cfFormatDate(agstrShoriEndYear, agstrShoriEndMonth, agstrShoriEndDay)
	End If
	agstrReleasePlanYear = Request("txtReleasePlanYear")	'本番予定年
	agstrReleasePlanMonth = Request("selReleasePlanMonth")	'本番予定月
	agstrReleasePlanDay = Request("selReleasePlanDay")		'本番予定日
	If agstrReleasePlanYear = "" Then					 	'本番予定日付
		agstrReleasePlanDate = ""
	Else
		agstrReleasePlanDate = cfFormatDate(agstrReleasePlanYear, agstrReleasePlanMonth, agstrReleasePlanDay)
	End If
	agstrDemoPlanYear = Request("txtDemoPlanYear")			'ﾃﾞﾓ予定年
	agstrDemoPlanMonth = Request("selDemoPlanMonth")		'ﾃﾞﾓ予定月
	agstrDemoPlanDay = Request("selDemoPlanDay")			'ﾃﾞﾓ予定日
	If agstrDemoPlanYear = "" Then							'ﾃﾞﾓ予定日付
		agstrDemoPlanDate = ""
	Else
		agstrDemoPlanDate = cfFormatDate(agstrDemoPlanYear, agstrDemoPlanMonth, agstrDemoPlanDay)
	End If
	agstrTestPlanYear = Request("txtTestPlanYear")			'ﾃｽﾄ予定年
	agstrTestPlanMonth = Request("selTestPlanMonth")		'ﾃｽﾄ予定月
	agstrTestPlanDay = Request("selTestPlanDay")			'ﾃｽﾄ予定日
	If agstrTestPlanYear = "" Then							'ﾃｽﾄ予定日付
		agstrTestPlanDate = ""
	Else
		agstrTestPlanDate = cfFormatDate(agstrTestPlanYear, agstrTestPlanMonth, agstrTestPlanDay)
	End If
	agstrReleaseYear = Request("txtReleaseYear")			'本番リリース年
	agstrReleaseMonth = Request("selReleaseMonth")			'本番リリース月
	agstrReleaseDay = Request("selReleaseDay")				'本番リリース日
	If agstrReleaseYear = "" Then							'本番リリース日付
		agstrReleaseDate = ""
	Else
		agstrReleaseDate = cfFormatDate(agstrReleaseYear, agstrReleaseMonth, agstrReleaseDay)
	End If
	agstrDemoYear = Request("txtDemoYear")					'ﾃﾞﾓリリース年
	agstrDemoMonth = Request("selDemoMonth")				'ﾃﾞﾓリリース月
	agstrDemoDay = Request("selDemoDay")					'ﾃﾞﾓリリース日
	If agstrDemoYear = "" Then								'ﾃﾞﾓリリース日付
		agstrDemoDate = ""
	Else
		agstrDemoDate = cfFormatDate(agstrDemoYear, agstrDemoMonth, agstrDemoDay)
	End If
	agstrTestYear = Request("txtTestYear")					'ﾃｽﾄリリース年
	agstrTestMonth = Request("selTestMonth")				'ﾃｽﾄリリース月
	agstrTestDay = Request("selTestDay")					'ﾃｽﾄリリース日
	If agstrTestYear = "" Then								'ﾃｽﾄリリース日付
		agstrTestDate = ""
	Else
		agstrTestDate = cfFormatDate(agstrTestYear, agstrTestMonth, agstrTestDay)
	End If
	agstrUpdateDate = Request("hidUpdateDate")				'更新日

	select Case agintPhase
		Case 0
			'明細表示
			Call asGetMeisai
		Case 1
			'更新キャンセル時表示
			Call asKensaku_MeisaiHTML
		Case 2
			'新規登録,登録キャンセル時時表示
			Call asGetShinki
		Case 5
			call asGetUpdate
		Case 7
			'データ削除終了
			Call asDelHTML
		Case 8
			'データ登録終了
			Call asTourokuHTML
		Case 9
			'データ更新終了
			Call asKoushinHTML
	End select	
	
End Sub
%>

<%
Sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai()
'*  版数　　　: 001
'*  機能概要　: MANAGE_履歴よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2003/03/19 Ver 001 版数を001とする  by 幸
'************************************************************************
	Dim xSql
	Dim xWhere
	Dim xResult

	'検索項目取得
	apstrKbn = Request("SelKbn")		'対象区分
	If Request("Search_FromYear")="" Then
		apstrSearchDateFrom = ""
	Else
		apstrSearchDateFrom = cfFormatDate(Request("Search_FromYear"),Request("Search_FromMonth"),Request("Search_FromDay"))	'処理日FROM
	End If
	If Request("Search_ToYear") = "" Then
		apstrSearchDateTo = ""
	Else
		apstrSearchDateTo = cfFormatDate(Request("Search_ToYear"),Request("Search_ToMonth"),Request("Search_ToDay"))		'処理日TO
	End If
	apstrObjectName = Trim(Request("Search_ObjectName"))	'対象名
	apstrCheckNew = Trim(Request("CheckNew"))
	apstrCheckTochu = Trim(Request("CheckTochu"))			'開発中チェック
	apstrCheckRelese = Trim(Request("CheckRelese"))			'本番ﾘﾘｰｽチェック
	apstrCheckYotei = Trim(Request("CheckYotei"))			'本番予定チェック
	apstrTantoID = Request("selTanto")						'担当ID
	apstrSearchId = Trim(Request("Search_ObjectId"))		'ＰＧＩＤ
	apstrSearchSyori = Trim(Request("Search_Syori"))		'処理内容
'	Response.Write "Kbn=" & apstrKbn & "<BR>"
'	Response.Write "SearchDateFrom=" & apstrSearchDateFrom & "<BR>"
'	Response.Write "SearchDateTo=" & apstrSearchDateTo & "<BR>"
'	Response.Write "ObjectName=" & apstrObjectName & "<BR>"
'	Response.Write "TantoID=" & apstrTantoID & "<BR>"
'	Response.Write "CheckNew=" & apstrCheckNew & "<BR>"
	
	'HeadderHTML表示
	Call asHeadderHTML

	xSql = "SELECT R.対象区分, R.対象名, V.ｵﾌﾞｼﾞｪｸﾄ名, " & _
		   "CONVERT(varchar,R.ﾒｼﾞｬｰ) + '.' + CONVERT(varchar,R.ﾏｲﾅ) + '.' + CONVERT(varchar,R.ﾘﾋﾞｼﾞｮﾝ) AS ﾊﾞｰｼﾞｮﾝ, " & _
		   "R.処理開始日, R.処理終了日, R.担当ID, T.担当者, R.本番ﾘﾘｰｽ日, " & _
		   "R.ﾒｼﾞｬｰ, R.ﾏｲﾅ, R.ﾘﾋﾞｼﾞｮﾝ,R.本番予定日 " & _
		   "FROM MANAGE_履歴 AS R INNER JOIN MANAGE_担当者 AS T ON R.担当ID=T.担当ID " & _
		   "INNER JOIN VMANAGE_対象区分 AS V ON R.対象区分=V.区分 AND R.対象名=V.ｵﾌﾞｼﾞｪｸﾄID "
	xWhere = ""
	
	'処理日選択あり
	If apstrSearchDateFrom<>"" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
'		xWhere = xWhere & "R.処理開始日>='" & apstrSearchDateFrom & "' AND " & _
'				 "( R.処理終了日 is Null OR LTrim(R.処理終了日)='' OR R.処理終了日<='" & apstrSearchDateTo & "' ) "
		xWhere = xWhere & "R.処理終了日>='" & apstrSearchDateFrom & "' AND not(R.処理終了日 is Null OR LTrim(R.処理終了日)='') "
	End If
	If apstrSearchDateTo <> "" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "R.処理終了日<='" & apstrSearchDateTo & "' AND not(R.処理終了日 is Null OR LTrim(R.処理終了日)='') "
	End If
	
	'対象区分選択あり
	If apstrKbn<>"" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "R.対象区分='" & apstrKbn & "' "
	End If
	
	'対象名あり
	If apstrObjectName <> "" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "V.ｵﾌﾞｼﾞｪｸﾄ名 LIKE '%" & apstrObjectName & "%' "
	End If

	'PGIDあり
	If apstrSearchId <> "" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "V.ｵﾌﾞｼﾞｪｸﾄID LIKE '%" & apstrSearchId & "%' "
	End If

	'処理内容あり
	If apstrSearchSyori <> "" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "R.処理内容 LIKE '%" & apstrSearchSyori & "%' "
	End If

	'対応者あり
	If apstrTantoID <> 0 Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "R.担当ID=" & apstrTantoID & " "
	End If

	'最新チェックあり
	If apstrCheckNew = "1" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "Right('00' + CONVERT(varchar,R.ﾒｼﾞｬｰ),2) + '.' + Right('00' + CONVERT(varchar,R.ﾏｲﾅ),2) + '.' + Right('00' + CONVERT(varchar,R.ﾘﾋﾞｼﾞｮﾝ),2)=" & _
				 "( SELECT Max(Right('00' + CONVERT(varchar,R2.ﾒｼﾞｬｰ),2) + '.' + Right('00' + CONVERT(varchar,R2.ﾏｲﾅ),2) + '.' + Right('00' + CONVERT(varchar,R2.ﾘﾋﾞｼﾞｮﾝ),2)) " & _
				 " FROM MANAGE_履歴 AS R2 WHERE R2.対象区分=R.対象区分 AND R2.対象名=R.対象名 ) "
	End If

	'開発中チェックあり
	If apstrCheckTochu = "1" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "(処理終了日 = '' OR 処理終了日 IS NULL) "
	End If

	'本番ﾘﾘｰｽチェックあり
	If apstrCheckRelese = "1" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "(本番ﾘﾘｰｽ日 = '' OR 本番ﾘﾘｰｽ日 IS NULL) "
	End If

	'本番予定チェックあり
	If apstrCheckYotei = "1" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "(本番ﾘﾘｰｽ日 = '' OR 本番ﾘﾘｰｽ日 IS NULL) AND (本番予定日 = '' OR 本番予定日 IS NULL) "
	End If
		
	xSQL = xSQL & xWhere
	xSQL = xSQL & "order by R.対象区分, "
	'xSQL = xSQL & "case when R.対象区分 <> 'D' "
	'xSQL = xSQL & "THEN left(R.対象名,2)+right(R.対象名,3) else R.対象名 end,"
	xSQL = xSQL & "R.対象名,"
	xSQL = xSQL & "R.ﾒｼﾞｬｰ DESC, R.ﾏｲﾅ DESC, R.ﾘﾋﾞｼﾞｮﾝ DESC"
'	Response.Write "SQL=" & xSql & "<BR>"
	
	'検索データの取得
	xResult = cfMkArraySearchData(xSql,apintRecCnt,apstrSearchData,true)
'	Response.Write "RecCnt=" & apintRecCnt & "<BR>"
	
	select case xResult
	'データ無し処理
	case SQL_DATA_NONE,SQL_DATA_DEL
		Call asMsgHTML(1,0)
	case SQL_NG
		Call asMsgHTML(99,0)
	'HTML文作成
	case else
		Call asKensaku_MeisaiHTML
	end select
	
End Sub
%>

<%
Sub asHeadderHTML()
'************************************************************************
'*  関数名　　: asHeadderHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTMLﾍｯﾀﾞｰ部作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/19 Ver 001 版数を001とする  by 幸
'************************************************************************
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MA_PURCHASE_STYLESHEET %>">

	<script Language="JavaScript">
	<!--

	//ブラウザの戻るボタンを無効化
	history.forward();
		
	//更新用画面を開く
	function asOpenUpdWindow(pgKbn,pgIdNm1,pgIdNm2,pgMe,pgMi,pgRe){	
		//RptWinは第3ｳｲﾝﾄﾞｳの名前
		Win = window.open("","updWindow","width=789,height=400,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
		document.frmUpdate.action='meisai.asp?selKbn='+ pgKbn + '&txtObjectID=' + pgIdNm2 + '&txtObjectName=' + pgIdNm1 + '&txtMeasure=' + pgMe + '&txtMinor=' + pgMi + '&txtRevision=' + pgRe + '&hidPhase=5' 
		document.frmUpdate.target = "updWindow";
		frmUpdate.submit();
	}

	//標準関数
<%
	call csFuncIsBlank
	call csFuncIsCode
	call csFuncIsNumeric
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
%>

	function ajSearch()
	{
	var i;
		i=0;
		while (i <= frmKakunin.txtObjectID.length-1){
			if (frmKakunin.txtSearch.value==frmKakunin.txtObjectID[i].value)
			{
				frmKakunin.txtObjectID[i].selected=true;
				return;
			}
			i++;
		}
		alert('対象データ無し')
	}
	//コードチェック
	function afChkCode(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apNum)
	{
		if (apblnBlk==null || apblnBlk==true){
			if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
		if (csFuncToHankaku(apCtlNm)==false){return false};					//全角⇒半角
		if (csFuncIsCode(apCtlNm,apNum)==false){return false};					//コードチェック
		if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	}

	//数値チェック
	function afChkNumber(apCtlNm,agstrMsg,aglngKeta,apblnBlk)
	{
		if (apblnBlk==null || apblnBlk==true){
			if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
		csFuncToHankaku(apCtlNm);											//全角⇒半角
		if (csFuncIsNumeric(apCtlNm)==false){return false};					//数値チェック
		if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
		
	}
	//文字チェック
	function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
	{
		if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
		csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
		if (apblnBlk==null || apblnBlk==true){
			if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
		if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
		if (apblnZen==true){
			if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
			}
	}

	//キー項目データチェック
	function afChkKey()
	{
		//対象区分チェック
		if (frmKakunin.selKbn.value=="")	
			{alert("対象区分を選択してください");
			frmKakunin.selKbn.focus();
			return false}
		//対象名チェック
//		if ((afChkStrBlk(frmKakunin.txtObjectName,'対象名',50)==false) && (afChkStrBlk(frmKakunin.txtObjectID,'プログラムID',10)==false))	
//			{return false};					
		//ﾒｼﾞｬｰチェック
		if (afChkCode(frmKakunin.txtMeasure,'バージョン(1)',2,true,0)==false)	
			{return false};
		//ﾏｲﾅチェック
		if (afChkCode(frmKakunin.txtMinor,'バージョン(2)',2,true,0)==false)	
			{return false};
		//ﾘﾋﾞｼﾞｮﾝチェック
		if (afChkCode(frmKakunin.txtRevision,'バージョン(3)',2,true,0)==false)	
			{return false};
		return true;
	}
	
	//更新データチェック
	function afChkKakunin()
	{
		//対応者チェック
		if (frmKakunin.selTanto.value=='0')	
			{alert("対応者を選択してください");
			frmKakunin.selTanto.focus();
			return false}
		//処理内容チェック
		if (afChkStrBlk(frmKakunin.txtShoriNaiyo,'処理内容',500)==false)
			{return false};					
		//処理開始日妥当チェック
		if (((frmKakunin.txtShoriStartYear.value=='')==false) || ((frmKakunin.selShoriStartMonth.value==0)==false) || (frmKakunin.selShoriStartDay.value==0)==false)
			{csFuncToHankaku(frmKakunin.txtShoriStartYear);								//全角⇒半角
			if (csFuncIsNumeric(frmKakunin.txtShoriStartYear)==false)
				{return false};		//数値チェック
			<% csChkDate "frmKakunin.txtShoriStartYear", "frmKakunin.selShoriStartMonth", "frmKakunin.selShoriStartDay" %>}
		else
			{alert("処理開始日を入力してください");
			frmKakunin.txtShoriStartYear.focus();
			return false};			
		//処理終了日妥当チェック
		if (((frmKakunin.txtShoriEndYear.value=='')==false) || ((frmKakunin.selShoriEndMonth.value==0)==false) || (frmKakunin.selShoriEndDay.value==0)==false)
			{csFuncToHankaku(frmKakunin.txtShoriEndYear);								//全角⇒半角
			if (csFuncIsNumeric(frmKakunin.txtShoriEndYear)==false)
				{return false};		//数値チェック
				<% csChkDate "frmKakunin.txtShoriEndYear", "frmKakunin.selShoriEndMonth", "frmKakunin.selShoriEndDay" %>}
		//処理日大小チェック
		if (frmKakunin.txtShoriEndYear.value!='')
			{
			<% csDatecompare "frmKakunin.txtShoriStartYear","frmKakunin.selShoriStartMonth","frmKakunin.selShoriStartDay","frmKakunin.txtShoriEndYear","frmKakunin.selShoriEndMonth","frmKakunin.selShoriEndDay" %>
			}
		//本番予定日妥当チェック
		if (((frmKakunin.txtReleasePlanYear.value=='')==false) || ((frmKakunin.selReleasePlanMonth.value==0)==false) || (frmKakunin.selReleasePlanDay.value==0)==false)
			{csFuncToHankaku(frmKakunin.txtReleasePlanYear);								//全角⇒半角
			if (csFuncIsNumeric(frmKakunin.txtReleasePlanYear)==false)
				{return false};		//数値チェック
			<% csChkDate "frmKakunin.txtReleasePlanYear", "frmKakunin.selReleasePlanMonth", "frmKakunin.selReleasePlanDay" %>}
		//本番リリース日妥当チェック
		if (((frmKakunin.txtReleaseYear.value=='')==false) || ((frmKakunin.selReleaseMonth.value==0)==false) || (frmKakunin.selReleaseDay.value==0)==false)
			{csFuncToHankaku(frmKakunin.txtReleaseYear);								//全角⇒半角
			if (csFuncIsNumeric(frmKakunin.txtReleaseYear)==false)
				{return false};		//数値チェック
				<% csChkDate "frmKakunin.txtReleaseYear", "frmKakunin.selReleaseMonth", "frmKakunin.selReleaseDay" %>}
		//本番日大小チェック
		if ((frmKakunin.txtReleasePlanYear.value!='') && (frmKakunin.txtReleaseYear.value!=''))
			{
			<% csDatecompare "frmKakunin.txtReleasePlanYear","frmKakunin.selReleasePlanMonth","frmKakunin.selReleasePlanDay","frmKakunin.txtReleaseYear","frmKakunin.selReleaseMonth","frmKakunin.selReleaseDay" %>
			}
		//デモ予定日妥当チェック
		if (((frmKakunin.txtDemoPlanYear.value=='')==false) || ((frmKakunin.selDemoPlanMonth.value==0)==false) || (frmKakunin.selDemoPlanDay.value==0)==false)
			{csFuncToHankaku(frmKakunin.txtDemoPlanYear);								//全角⇒半角
			if (csFuncIsNumeric(frmKakunin.txtDemoPlanYear)==false)
				{return false};		//数値チェック
			<% csChkDate "frmKakunin.txtDemoPlanYear", "frmKakunin.selDemoPlanMonth", "frmKakunin.selDemoPlanDay" %>}
		//デモリリース日妥当チェック
		if (((frmKakunin.txtDemoYear.value=='')==false) || ((frmKakunin.selDemoMonth.value==0)==false) || (frmKakunin.selDemoDay.value==0)==false)
			{csFuncToHankaku(frmKakunin.txtDemoYear);								//全角⇒半角
			if (csFuncIsNumeric(frmKakunin.txtDemoYear)==false)
				{return false};		//数値チェック
				<% csChkDate "frmKakunin.txtDemoYear", "frmKakunin.selDemoMonth", "frmKakunin.selDemoDay" %>}
		//デモ日大小チェック
		if ((frmKakunin.txtDemoPlanYear.value!='') && (frmKakunin.txtDemoYear.value!=''))
			{
			<% csDatecompare "frmKakunin.txtDemoPlanYear","frmKakunin.selDemoPlanMonth","frmKakunin.selDemoPlanDay","frmKakunin.txtDemoYear","frmKakunin.selDemoMonth","frmKakunin.selDemoDay" %>
			}
		//テスト予定日妥当チェック
		if (((frmKakunin.txtTestPlanYear.value=='')==false) || ((frmKakunin.selTestPlanMonth.value==0)==false) || (frmKakunin.selTestPlanDay.value==0)==false)
			{csFuncToHankaku(frmKakunin.txtTestPlanYear);								//全角⇒半角
			if (csFuncIsNumeric(frmKakunin.txtTestPlanYear)==false)
				{return false};		//数値チェック
			<% csChkDate "frmKakunin.txtTestPlanYear", "frmKakunin.selTestPlanMonth", "frmKakunin.selTestPlanDay" %>}
		//テストリリース日妥当チェック
		if (((frmKakunin.txtTestYear.value=='')==false) || ((frmKakunin.selTestMonth.value==0)==false) || (frmKakunin.selTestDay.value==0)==false)
			{csFuncToHankaku(frmKakunin.txtTestYear);								//全角⇒半角
			if (csFuncIsNumeric(frmKakunin.txtTestYear)==false)
				{return false};		//数値チェック
				<% csChkDate "frmKakunin.txtTestYear", "frmKakunin.selTestMonth", "frmKakunin.selTestDay" %>}
		//テスト日大小チェック
		if ((frmKakunin.txtTestPlanYear.value!='') && (frmKakunin.txtTestYear.value!=''))
			{
			<% csDatecompare "frmKakunin.txtTestPlanYear","frmKakunin.selTestPlanMonth","frmKakunin.selTestPlanDay","frmKakunin.txtTestYear","frmKakunin.selTestMonth","frmKakunin.selTestDay" %>
			}
		return true;
	}
		
	//新規登録データチェック
	function afChkShinki()
	{
		if (afChkKey()==false){return false;}		//キー項目チェック
		if (afChkKakunin()==false){return false;}	//その他項目チェック
		return true;
	}

	//名称取得
	function afGetName(pkbn)
	{
		if (pkbn==1){
			//対象区分名
			frmKakunin.hidKbnName.value=frmKakunin.selKbn[frmKakunin.selKbn.selectedIndex].text;
		}
		//担当者名
		frmKakunin.hidTantoName.value=frmKakunin.selTanto[frmKakunin.selTanto.selectedIndex].text;
	}
	
	//-->
	
	function ajSetDate(jYear,jMonth,jDay,jYYear,jYMonth,jYDay,jFlg)
	{
	var xjDate;
		switch (jFlg){
		case 1:
			xjDate = new Date();
			break;
		case 2:
			if (jYYear.value=='' || jYMonth.value=='' || jYDay.value==''){
				jFlg=4;}
			else{
				xjDate = new Date(jYYear.value,jYMonth.value-1,jYDay.value);}
			break;
		case 3:
			if (frmKakunin.txtShoriEndYear.value.value=='' || frmKakunin.selShoriEndMonth.value=='' || frmKakunin.selShoriEndDay.value==''){
				jFlg=4;}
			else{
				xjDate = new Date(frmKakunin.txtShoriEndYear.value,frmKakunin.selShoriEndMonth.value-1,frmKakunin.selShoriEndDay.value);}
			break;
		}
		if (jFlg==4){
			jYear.value = '';
			jMonth.value = '';
			jDay.value = '';}
		else{
			jYear.value =xjDate.getFullYear();
			jMonth.value = xjDate.getMonth()+1;
			jDay.value = xjDate.getDate();}

			
	}
	</script>
<%
	Call csGetCookie
%>

</head>
<%
End Sub
%>

<%
Sub asKensaku_MeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asKensaku_MeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2003/03/11 Ver 001 版数を001とする  by 幸
'************************************************************************
	Dim xIdx
	Dim strKbnNM
	Dim strDispNM

'R.対象区分, R.対象名, ﾊﾞｰｼﾞｮﾝ, R.処理開始日, R.処理終了日, R.担当ID, T.担当者, R.更新日付
	Const CON_KBN = 0
	Const CON_TAISHONM = 1
	Const CON_NM = 2
	Const CON_VERSION = 3
	Const CON_STARTDATE = 4
	Const CON_ENDDATE = 5
	Const CON_TANTOID = 6
	Const CON_TANTONM = 7
	Const CON_RELEASE = 8
	Const CON_VER_ME = 9
	Const CON_VER_MI = 10
	Const CON_VER_RE = 11
	Const CON_YOTEI = 12
	
	'HTML作成
%>

	<body>
		
	<!--見出し・明細部-->
	<form action="meisai.asp" method="post" name="frmUpdate" target="updWindow" onsubmit="return false">
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<td width="90px" height="14px" align="center">
				<font color="white">対象区分</font></td>
			<td width="220px" height="14px" align="center">
				<font color="white">対象名</font></td>
			<td width="70px" height="14px" align="center">
				<font color="white">バージョン</font></td>
			<td width="180px" height="14px" align="center">
				<font color="white">処理日</font></td>
			<td width="40px" height="14px" align="center">
				<font color="white">担当</font></td>
			<td width="90px" height="14px" align="center">
				<font color="white">本番ﾘﾘｰｽ日付</font></td>
			<td width="90px" height="14px" align="center">
				<font color="white">本番予定日付</font></td>
		</tr>
			
			<%
			for xIdx=0 to ubound(apstrSearchData,2)
				strDispNM=apstrSearchData(CON_NM,xIdx)
			%>
		<tr height="10px" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<!--対象区分-->
		<%	Select Case apstrSearchData(CON_KBN,xIdx)
				Case "T"	
					strKbnNM="Table"
				Case "F"
					strKbnNM="Function"
				Case "V"
					strKbnNM="View"
				Case "TR"
					strKbnNM="Trigger"
				Case "P"
					strKbnNM="Procedure"
				Case "I"
					strKbnNM="Index"
				Case "D"
					strKbnNM="DLL"
					strDispNM=apstrSearchData(CON_NM,xIdx) & "(" & apstrSearchData(CON_TAISHONM,xIdx) & "r" & _
					          apstrSearchData(CON_VER_ME,xIdx) & apstrSearchData(CON_VER_MI,xIdx) & apstrSearchData(CON_VER_RE,xIdx) & ")"
				Case "A"
					strKbnNM="ASP"
					strDispNM=apstrSearchData(CON_NM,xIdx) & "(" & apstrSearchData(CON_TAISHONM,xIdx) & ")"
				Case "VS"
					strKbnNM="VB(Server)"
					strDispNM=apstrSearchData(CON_NM,xIdx) & "(" & apstrSearchData(CON_TAISHONM,xIdx) & ")"
				Case "VL"
					strKbnNM="VB(Local)"
					strDispNM=apstrSearchData(CON_NM,xIdx) & "(" & apstrSearchData(CON_TAISHONM,xIdx) & ")"
			End Select	%>
			<td align="left">&nbsp;<%= strKbnNM %></td>
			<!--対象名-->
			<td align="left">&nbsp;
				<a href="javascript:asOpenUpdWindow('<%=  apstrSearchData(CON_KBN,xIdx) %>','<%= apstrSearchData(CON_NM,xIdx) %>','<%= apstrSearchData(CON_TAISHONM,xIdx) %>','<%= apstrSearchData(CON_VER_ME,xIdx) %>','<%= apstrSearchData(CON_VER_MI,xIdx) %>','<%= apstrSearchData(CON_VER_RE,xIdx) %>')"><%= strDispNM %></a></td>
			<!--バージョン-->
			<td align="left">&nbsp;<%= apstrSearchData(CON_VERSION,xIdx) %></td>
			<!--処理日-->
			<td align="left">&nbsp;<%= cfSetSpace(apstrSearchData(CON_STARTDATE,xIdx)) %>&nbsp;～&nbsp;<%= cfSetSpace(apstrSearchData(CON_ENDDATE,xIdx)) %></td>
			<!--担当-->
			<td align="left">&nbsp;<%= cfSetSpace(apstrSearchData(CON_TANTONM,xIdx)) %></td>
			<!--リリース日-->
			<td align="left">&nbsp;<%= cfSetSpace(apstrSearchData(CON_RELEASE,xIdx)) %></td>
			<!--予定日-->
			<td align="left">&nbsp;<%= cfSetSpace(apstrSearchData(CON_YOTEI,xIdx)) %></td>
		</tr>
		<%
		next
		%>
	</table>
	</form>
	</center>

</body>
</html>

<%
	
End Sub
%>

<%
Sub asGetShinki()
'************************************************************************
'*  関数名　　: Sub asGetShinki() 
'*  版数　　　: 001
'*  機能概要　: 新規登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by 幸
'************************************************************************
'HTML作成
%>
<%

	if agstrShoriStartDate="" then
		agstrShoriStartDate = format(now,"yyyy/mm/dd")		'処理開始日
			agstrShoriStartYear = DatePart("yyyy",agstrShoriStartDate)	
			agstrShoriStartMonth = DatePart("m",agstrShoriStartDate)	
			agstrShoriStartDay = DatePart("d",agstrShoriStartDate)	
	end if
	
	'HeadderHTML表示
	Call asHeadderHTML
	
	'検索条件の区分データ取得
	if not (afGetKbn()) then
		call asMsgHTML(99,1)
		exit sub
	end if
	
	'検索条件の担当者データ取得
	if not (afGetTanto()) then
		call asMsgHTML(99,1)
		exit sub
	end if
	
	if agstrKbn = "" then
		agstrKbn = "A"
	end if
	
	'検索条件の担当者データ取得
	if not (afGetProgram()) then
		call asMsgHTML(99,1)
		exit sub
	end if

%>
	<body OnLoad="frmKakunin.selKbn.focus();">

		<center>
		<form action="meisai.asp" method="post" name="frmKakunin" target="updWindow" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table WIDTH="750px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<%=PURCHASE_TABLE_BORDERCOLOR%>" bordercolordark="<%=PURCHASE_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=PURCHASE_TABLE_BORDERCOLORLIGHT%>">
			<tr>
				<td width="120px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">対象区分</font></td>
				<td colspan="4" noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<select name="selKbn" style="WIDTH: 177px" onchange="frmKakunin.hidPhase.value=2;frmKakunin.submit();">
					<%	for i=0 to agstrKbnDataCnt-1
							If agstrKbnDataTbl(0,i) = agstrKbn Then	%>
								<option selected value="<% = agstrKbnDataTbl(0,i) %>"><% = agstrKbnDataTbl(1,i) %></option>
					<%		Else	%>
								<option value="<% = agstrKbnDataTbl(0,i) %>"><% = agstrKbnDataTbl(1,i) %></option>
					<%		End If
						next
					%>
					</select>
					<input type="hidden" name="hidKbnName">
					<img src="../../food/common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
			<tr>
				<td width="120px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">対象名</font></td>
				<td colspan="4"noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<select name="txtObjectID" style="HEIGHT: 20px; WIDTH: 270px" >
					<%
					call csMakeList(agstrProgram,0,1,agstrObjectID,false,agintProgramCnt)
					%>
					</select><img src="../../food/common/images/necessary.gif" WIDTH="41" HEIGHT="17">
					<input type="hidden" name="txtObjectName" value="<%=agstrObjectName%>">&nbsp;<%=apstrSearchName%>検索：
					<input type="text" name="txtSearch"  style="HEIGHT: 20px; WIDTH: 150px">
					<input type="button" name="btnSearch" value="Search" onclick="ajSearch();">
					</td></tr> 
			<tr>
				<td width="120px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">バージョン</font></td>
				<td colspan="4"noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<input name="txtMeasure" style="HEIGHT: 20px; WIDTH: 20px; text-align:right" value="<%=aglngMeasure%>" maxlength="2">
					<font color="black">．</font>
					<input name="txtMinor" style="HEIGHT: 20px; WIDTH: 20px; text-align:right" value="<%=aglngMinor%>" maxlength="2">
					<font color="black">．</font>
					<input name="txtRevision" style="HEIGHT: 20px; WIDTH: 20px; text-align:right" value="<%=aglngRevision%>" maxlength="2">
					<img src="../../food/common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<% call asFieldHTML %>
			</table>
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
			<tr align="center">
				<td>
					<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" 
					 onclick="frmKakunin.hidPhase.value=8;if (afChkShinki()){afGetName(1);frmKakunin.submit();}" id="button1" name="button1"></td>
				<td>
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
					 onclick="reset();"></td>
				<td>
					<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
					 onclick="top.window.close();"></td>
			</tr>				
			</table>
		</form></center>
	</table>
	</body>
	</html>
<%
End Sub
%>

<%
Sub asGetUpdate()
'************************************************************************
'*  関数名　　: Sub asGetUpdate() 
'*  版数　　　: 001
'*  機能概要　: 更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/25 Ver 001 版数を001とする  by 山村
'************************************************************************

	Dim apstrSql		'SQL文
	Dim apstrRireki()	'検索結果
	Dim Temp			'temp
	
	apstrSql = " SELECT 処理開始日,処理終了日,処理内容,担当ID," & _
			   "        本番予定日,DEMO予定日,TEST予定日," & _
			   "        本番ﾘﾘｰｽ日,DEMOﾘﾘｰｽ日,TESTﾘﾘｰｽ日" & _
	           " FROM MANAGE_履歴 " & _
	           " WHERE 対象区分 = '" & agstrKbn & "'" & _
		       "  AND  対象名 = '" & agstrObjectID & "'" & _
		       "  AND ﾒｼﾞｬｰ = " & aglngMeasure & " AND ﾏｲﾅ = " & aglngMinor & " AND ﾘﾋﾞｼﾞｮﾝ = " & aglngRevision   
	select case cfMkArraySearchData(apstrSql,Temp,apstrRireki,True)
	case SQL_NG
		'エラー
		call asMsgHTML(99,1)
		exit sub
	case SQL_DATA_NONE
		'検索データ無し
		call asMsgHTML(90,1)
		exit sub
	end select

	agstrShoriStartDate = apstrRireki(0,0)		'処理開始日
		if agstrShoriStartDate="" or isnull(agstrShoriStartDate) then
			agstrShoriStartYear = ""				
			agstrShoriStartMonth = 0				
			agstrShoriStartDay = 0					
		else
			agstrShoriStartYear = DatePart("yyyy",agstrShoriStartDate)	
			agstrShoriStartMonth = DatePart("m",agstrShoriStartDate)	
			agstrShoriStartDay = DatePart("d",agstrShoriStartDate)	
		end if		
	agstrShoriEndDate = apstrRireki(1,0)		'処理終了日
		if agstrShoriEndDate="" or isnull(agstrShoriEndDate) then
			agstrShoriEndYear = ""					
			agstrShoriEndMonth = 0					
			agstrShoriEndDay = 0					
		else
			agstrShoriEndYear = DatePart("yyyy",agstrShoriEndDate)		
			agstrShoriEndMonth = DatePart("m",agstrShoriEndDate)		
			agstrShoriEndDay = DatePart("d",agstrShoriEndDate)		
		end if		
	agstrShoriNaiyo = apstrRireki(2,0)			'処理内容
	agstrTantoID = apstrRireki(3,0)				'担当ID
	agstrReleasePlanDate = apstrRireki(4,0)		'本番予定日
		if agstrReleasePlanDate="" or isnull(agstrReleasePlanDate) then
			agstrReleasePlanYear = ""				
			agstrReleasePlanMonth = 0			
			agstrReleasePlanDay = 0					
		else
			agstrReleasePlanYear = DatePart("yyyy",agstrReleasePlanDate)		
			agstrReleasePlanMonth = DatePart("m",agstrReleasePlanDate)	
			agstrReleasePlanDay = DatePart("d",agstrReleasePlanDate)		
		end if		
	agstrDemoPlanDate = apstrRireki(5,0)		'ﾃﾞﾓ予定年
		if agstrDemoPlanDate="" or isnull(agstrDemoPlanDate) then
			agstrDemoPlanYear = ""				
			agstrDemoPlanMonth = 0			
			agstrDemoPlanDay = 0					
		else
			agstrDemoPlanYear = DatePart("yyyy",agstrDemoPlanDate)		
			agstrDemoPlanMonth = DatePart("m",agstrDemoPlanDate)	
			agstrDemoPlanDay = DatePart("d",agstrDemoPlanDate)		
		end if		
	agstrTestPlanDate = apstrRireki(6,0)		'ﾃｽﾄ予定年
		if agstrTestPlanDate="" or isnull(agstrTestPlanDate) then
			agstrTestPlanYear = ""				
			agstrTestPlanMonth = 0			
			agstrTestPlanDay = 0					
		else
			agstrTestPlanYear = DatePart("yyyy",agstrTestPlanDate)		
			agstrTestPlanMonth = DatePart("m",agstrTestPlanDate)	
			agstrTestPlanDay = DatePart("d",agstrTestPlanDate)		
		end if		
	agstrReleaseDate = apstrRireki(7,0)		'本番リリース日
		if agstrReleaseDate="" or isnull(agstrReleaseDate) then
			agstrReleaseYear = ""				
			agstrReleaseMonth = 0			
			agstrReleaseDay = 0					
		else
			agstrReleaseYear = DatePart("yyyy",agstrReleaseDate)		
			agstrReleaseMonth = DatePart("m",agstrReleaseDate)	
			agstrReleaseDay = DatePart("d",agstrReleaseDate)		
		end if		
	agstrDemoDate = apstrRireki(8,0)		'ﾃﾞﾓリリース年
		if agstrDemoDate="" or isnull(agstrDemoDate) then
			agstrDemoYear = ""				
			agstrDemoMonth = 0			
			agstrDemoDay = 0					
		else
			agstrDemoYear = DatePart("yyyy",agstrDemoDate)		
			agstrDemoMonth = DatePart("m",agstrDemoDate)	
			agstrDemoDay = DatePart("d",agstrDemoDate)		
		end if		
	agstrTestDate = apstrRireki(9,0)		'ﾃｽﾄリリース年
		if agstrTestDate="" or isnull(agstrTestDate) then
			agstrTestYear = ""				
			agstrTestMonth = 0			
			agstrTestDay = 0					
		else
			agstrTestYear = DatePart("yyyy",agstrTestDate)		
			agstrTestMonth = DatePart("m",agstrTestDate)	
			agstrTestDay = DatePart("d",agstrTestDate)		
		end if		
	
'HTML作成

	'HeadderHTML表示
	Call asHeadderHTML
	
	'検索条件の区分データ取得
	if not (afGetKbn()) then
		call asMsgHTML(99,1)
		exit sub
	end if

	'検索条件の担当者データ取得
	if not (afGetTanto()) then
		call asMsgHTML(99,1)
		exit sub
	end if
	
%>
	<body OnLoad="frmKakunin.selTanto.focus();">

		<center>
		<form action="meisai.asp" method="post" name="frmKakunin" target="updWindow" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table WIDTH="750px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<%=PURCHASE_TABLE_BORDERCOLOR%>" bordercolordark="<%=PURCHASE_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=PURCHASE_TABLE_BORDERCOLORLIGHT%>">
			<tr height="20px">
				<td width="100px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">対象区分</font></td>
				<td colspan="4" noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
				<%	for i=0 to agstrKbnDataCnt-1
						If agstrKbnDataTbl(0,i) = agstrKbn Then	%>
							<% = agstrKbnDataTbl(1,i) %>
							<input type="hidden" name="selKbn" value="<%=agstrKbnDataTbl(0,i)%>">
							<input type="hidden" name="hidKbnName" value="<% = agstrKbnDataTbl(1,i) %>"></td></tr> 
				<%			
						End If
					next
				%>
			<tr height="20px">
				<td width="120px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">対象名:プログラムID</font></td>
				<td colspan="4"noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>"><%=agstrObjectName%>
			<%	select case agstrKbn
				case "VS","VL","A"
			%> ：<%=agstrObjectID%><%
				end select
			%>
					<input type="hidden" name="txtObjectName" value="<%=agstrObjectName%>">
					<input type="hidden" name="txtObjectID" value="<%=agstrObjectID%>"></td></tr> 
			<tr height="20px">
				<td width="120px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">バージョン</font></td>
				<td colspan="4"noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>"><%=aglngMeasure%>.<%=aglngMinor%>.<%=aglngRevision%>&nbsp;→&nbsp;
					<input type="text" name="txtMeasure" value="<%=aglngMeasure%>" style="HEIGHT: 20px; WIDTH: 20px; text-align:right">．
					<input type="text" name="txtMinor" value="<%=aglngMinor%>" style="HEIGHT: 20px; WIDTH: 20px; text-align:right">．
					<input type="text" name="txtRevision" value="<%=aglngRevision%>" style="HEIGHT: 20px; WIDTH: 20px; text-align:right"></td></tr> 
					<input type="hidden" name="hidMeasure" value="<%=aglngMeasure%>" >
					<input type="hidden" name="hidMinor" value="<%=aglngMinor%>">
					<input type="hidden" name="hidRevision" value="<%=aglngRevision%>"></td></tr> 
				<% call asFieldHTML %>
			</table>
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
			<tr align="center">
				<td>
					<input type="button" value="更新" style="HEIGHT: 25px; WIDTH: 110px" 
					 onclick="frmKakunin.hidPhase.value=9;if (afChkKakunin()){afGetName(0);frmKakunin.submit();}" id="button1" name="button1"></td>
				<td>
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
					 onclick="reset();"></td>
				<td>
					<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
					 onclick="top.window.close();"></td>
				<td>
					<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" 
					 onclick="frmKakunin.hidPhase.value=2;frmKakunin.submit();"id="button3" name="button3"></td>
				<td>
					<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" 
					 onclick="frmKakunin.hidPhase.value=7;frmKakunin.submit();"id="button3" name="button3"></td>
			</tr>				
			</table>
		</form></center>
	</table>
	</body>
	</html>
<%
End Sub
%>

<%
Sub asFieldHTML()
'************************************************************************
'*  関数名　　: asFieldHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細部共通HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/13 Ver 001 版数を001とする  by 幸
'************************************************************************
	Dim xDisable
%>
	<tr>
		<td width="120px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">対応者</font></td>
		<td colspan="4" noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<select name="selTanto" style="WIDTH: 177px">
			<%	for i=0 to agintTantoDataCnt-1
					If Cstr(agstrTantoDataTbl(0,i)) = Cstr(agstrTantoID) Then	%>
						<option selected value="<% = agstrTantoDataTbl(0,i) %>"><% = agstrTantoDataTbl(1,i) %></option>
			<%		Else	%>
						<option value="<% = agstrTantoDataTbl(0,i) %>"><% = agstrTantoDataTbl(1,i) %></option>
			<%		End If
				next	%>
			</select>
			<input type="hidden" name="hidTantoName">
			<img src="../../food/common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<tr>
		<td width="120px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">処理内容</font></td>
		<td colspan="4"noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<textarea name="txtShoriNaiyo" cols="75" rows="6" style="ime-mode:active"><%=agstrShoriNaiyo%></textarea> 
			<img src="../../food/common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<tr>
		<td width="120px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">処理</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<font color="black">開始日</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<input name="txtShoriStartYear" style="HEIGHT: 20px; WIDTH: 40px;  text-align:right" value="<%=agstrShoriStartYear%>" maxlength="4">
			<font color="black">年</font>
			<input name="selShoriStartMonth" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrShoriStartMonth%>" maxlength="2">
			<font color="black">月</font>
			<input name="selShoriStartDay" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrShoriStartDay%>" maxlength="2">
			<font color="black">日</font><img src="../../food/common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<font color="black">終了日</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<input name="txtShoriEndYear" style="HEIGHT: 20px; WIDTH: 40px;  text-align:right" value="<%=agstrShoriEndYear%>" maxlength="4">
			<font color="black">年</font>
			<input name="selShoriEndMonth" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrShoriEndMonth%>" maxlength="2">
			<font color="black">月</font>
			<input name="selShoriEndDay" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrShoriEndDay%>" maxlength="2">
			<font color="black">日</font>&nbsp;&nbsp;&nbsp;
			<a href="javascript:ajSetDate(frmKakunin.txtShoriEndYear,frmKakunin.selShoriEndMonth,frmKakunin.selShoriEndDay,'','','',1);">現</a>・
			<a href="javascript:ajSetDate(frmKakunin.txtShoriEndYear,frmKakunin.selShoriEndMonth,frmKakunin.selShoriEndDay,frmKakunin.txtShoriStartYear,frmKakunin.selShoriStartMonth,frmKakunin.selShoriStartDay,2);">始</a>・
			<a href="javascript:ajSetDate(frmKakunin.txtShoriEndYear,frmKakunin.selShoriEndMonth,frmKakunin.selShoriEndDay,'','','',4);">削</a></td>
	</tr>
	<tr>
		<td width="120px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">本番</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<font color="black">予定日</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<input name="txtReleasePlanYear" style="HEIGHT: 20px; WIDTH: 40px;  text-align:right" value="<%=agstrReleasePlanYear%>" maxlength="4">
			<font color="black">年</font>
			<input name="selReleasePlanMonth" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrReleasePlanMonth%>" maxlength="2">
			<font color="black">月</font>
			<input name="selReleasePlanDay" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrReleasePlanDay%>" maxlength="2">
			<font color="black">日</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<font color="black">リリース日</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<input name="txtReleaseYear" style="HEIGHT: 20px; WIDTH: 40px;  text-align:right" value="<%=agstrReleaseYear%>" maxlength="4">
			<font color="black">年</font>
			<input name="selReleaseMonth" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrReleaseMonth%>" maxlength="2">
			<font color="black">月</font>
			<input name="selReleaseDay" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrReleaseDay%>" maxlength="2">
			<font color="black">日</font>&nbsp;&nbsp;&nbsp;
			<a href="javascript:ajSetDate(frmKakunin.txtReleaseYear,frmKakunin.selReleaseMonth,frmKakunin.selReleaseDay,'','','',1);">現</a>・
			<a href="javascript:ajSetDate(frmKakunin.txtReleaseYear,frmKakunin.selReleaseMonth,frmKakunin.selReleaseDay,frmKakunin.txtReleasePlanYear,frmKakunin.selReleasePlanMonth,frmKakunin.selReleasePlanDay,2);">予</a>・
			<a href="javascript:ajSetDate(frmKakunin.txtReleaseYear,frmKakunin.selReleaseMonth,frmKakunin.selReleaseDay,'','','',3);">終</a>・
			<a href="javascript:ajSetDate(frmKakunin.txtReleaseYear,frmKakunin.selReleaseMonth,frmKakunin.selReleaseDay,'','','',4);">削</a></td>
	</tr>
	<tr>
		<td width="120px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">デモ</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<font color="black">予定日</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<input name="txtDemoPlanYear" style="HEIGHT: 20px; WIDTH: 40px;  text-align:right" value="<%=agstrDemoPlanYear%>" maxlength="4">
			<font color="black">年</font>
			<input name="selDemoPlanMonth" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrDemoPlanMonth%>" maxlength="2">
			<font color="black">月</font>
			<input name="selDemoPlanDay" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrDemoPlanDay%>" maxlength="2">
			<font color="black">日</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<font color="black">リリース日</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<input name="txtDemoYear" style="HEIGHT: 20px; WIDTH: 40px;  text-align:right" value="<%=agstrDemoYear%>" maxlength="4">
			<font color="black">年</font>
			<input name="selDemoMonth" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrDemoMonth%>" maxlength="2">
			<font color="black">月</font>
			<input name="selDemoDay" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrDemoDay%>" maxlength="2">
			<font color="black">日</font>&nbsp;&nbsp;&nbsp;
			<a href="javascript:ajSetDate(frmKakunin.txtDemoYear,frmKakunin.selDemoMonth,frmKakunin.selDemoDay,'','','',1);">現</a>・
			<a href="javascript:ajSetDate(frmKakunin.txtDemoYear,frmKakunin.selDemoMonth,frmKakunin.selDemoDay,frmKakunin.txtDemoPlanYear,frmKakunin.selDemoPlanMonth,frmKakunin.selDemoPlanDay,2);">予</a>・
			<a href="javascript:ajSetDate(frmKakunin.txtDemoYear,frmKakunin.selDemoMonth,frmKakunin.selDemoDay,'','','',3);">終</a>・
			<a href="javascript:ajSetDate(frmKakunin.txtDemoYear,frmKakunin.selDemoMonth,frmKakunin.selDemoDay,'','','',4);">削</a></td>
	</tr>
	<tr>
		<td width="120px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">テスト</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<font color="black">予定日</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<input name="txtTestPlanYear" style="HEIGHT: 20px; WIDTH: 40px;  text-align:right" value="<%=agstrTestPlanYear%>" maxlength="4">
			<font color="black">年</font>
			<input name="selTestPlanMonth" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrTestPlanMonth%>" maxlength="2">
			<font color="black">月</font>
			<input name="selTestPlanDay" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrTestPlanDay%>" maxlength="2">
			<font color="black">日</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<font color="black">リリース日</font></td>
		<td noWrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<input name="txtTestYear" style="HEIGHT: 20px; WIDTH: 40px;  text-align:right" value="<%=agstrTestYear%>" maxlength="4">
			<font color="black">年</font>
			<input name="selTestMonth" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrTestMonth%>" maxlength="2">
			<font color="black">月</font>
			<input name="selTestDay" style="HEIGHT: 20px; WIDTH: 30px;  text-align:right" value="<%=agstrTestDay%>" maxlength="2">
			<font color="black">日</font>&nbsp;&nbsp;&nbsp;
			<a href="javascript:ajSetDate(frmKakunin.txtTestYear,frmKakunin.selTestMonth,frmKakunin.selTestDay,'','','',1);">現</a>・
			<a href="javascript:ajSetDate(frmKakunin.txtTestYear,frmKakunin.selTestMonth,frmKakunin.selTestDay,frmKakunin.txtTestPlanYear,frmKakunin.selTestPlanMonth,frmKakunin.selTestPlanDay,2);">予</a>・
			<a href="javascript:ajSetDate(frmKakunin.txtTestYear,frmKakunin.selTestMonth,frmKakunin.selTestDay,'','','',3);">終</a>・
			<a href="javascript:ajSetDate(frmKakunin.txtTestYear,frmKakunin.selTestMonth,frmKakunin.selTestDay,'','','',4);">削</a></td>
	</tr>
<%
End Sub
%>

<%
function afGetKbn()
'************************************************************************
'*  関数名　　: function afGetKbn() 
'*  版数　　　: 001
'*  機能概要　: 対象区分リストボックスの内容設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by 幸
'************************************************************************

	afGetKbn = false
	
	'オブジェクト区分セット

	agstrKbnDataCnt = 10
	Redim agstrKbnDataTbl(1, agstrKbnDataCnt-1)
	agstrKbnDataTbl(0,0) = "T"
	agstrKbnDataTbl(1,0) = "Table"
	agstrKbnDataTbl(0,1) = "F"
	agstrKbnDataTbl(1,1) = "Function"
	agstrKbnDataTbl(0,2) = "V"
	agstrKbnDataTbl(1,2) = "View"
	agstrKbnDataTbl(0,3) = "TR"
	agstrKbnDataTbl(1,3) = "Trigger"
	agstrKbnDataTbl(0,4) = "P"
	agstrKbnDataTbl(1,4) = "Procedure"
	agstrKbnDataTbl(0,5) = "I"
	agstrKbnDataTbl(1,5) = "Index"
	agstrKbnDataTbl(0,6) = "A"
	agstrKbnDataTbl(1,6) = "ASP"
	agstrKbnDataTbl(0,7) = "VS"
	agstrKbnDataTbl(1,7) = "VB(Sever)"
	agstrKbnDataTbl(0,8) = "VL"
	agstrKbnDataTbl(1,8) = "VB(Local)"
	agstrKbnDataTbl(0,9) = "D"
	agstrKbnDataTbl(1,9) = "DLL"
	
	afGetKbn = true
	
End function
%>

<%
function afGetTanto()
'************************************************************************
'*  関数名　　: function afGetTanto() 
'*  版数　　　: 001
'*  機能概要　: 担当者リストボックスの内容設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by 幸
'************************************************************************
	Dim apstrSql	'SQL文

	afGetTanto = false
	
	'担当者マスタからデータ取得
	apstrSql =	"SELECT " & _
				"MANAGE_担当者.担当ID, MANAGE_担当者.担当者 " & _ 
				"FROM MANAGE_担当者 " & _
				"ORDER BY 優先順位,担当ID"

'--------------------------e
	select case cfMkArraySearchData(apstrSql,agintTantoDataCnt,agstrTantoDataTbl,True)
		case SQL_NG
			'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE
			'検索データ無し
			agintError = 1
			exit function
		case SQL_SUCCESS

	end select
	
	afGetTanto = true
	
End function
%>

<%
Sub asMakeMonth(asMonthValue,pFlg)
'************************************************************************
'*  関数名　　: Sub asMakeMonth() 
'*  版数　　　: 1.0.0
'*  機能概要　: 月リストボックスの内容設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/19 Rev 1.0.0 新規作成 By 幸
'************************************************************************
%>
<%
	Dim asIndex

	For asIndex=pFlg to 12
%>
		<% if cint(asMonthValue) = cint(asIndex) Then%>
			<option value=<%=asIndex%> selected><%
				if asIndex = 0 then
					Response.Write ""
				else
					Response.Write asIndex
				end if%></option>
		<%else%>
			<option value=<%=asIndex%>><%
				if asIndex = 0 then
					Response.Write ""
				else
					Response.Write asIndex
				end if%></option>
		<%end if%>
<%
	Next
%>

<%
End Sub
%>

<%
Sub asMakeDay(asDayValue,pFlg)
'************************************************************************
'*  関数名　　: Sub asMakeDay() 
'*  版数　　　: 1.0.0
'*  機能概要　: 日リストボックスの内容設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/19 Rev 1.0.0 新規作成 By 幸
'************************************************************************
%>
<%
	Dim asIndex

	For asIndex=pFlg to 31
%>
		<% if cint(asDayValue) = cint(asIndex) Then%>
			<option value=<%=asIndex%> selected><%
				if asIndex = 0 then
					Response.Write ""
				else
					Response.Write asIndex
				end if%></option>
		<%else%>
			<option value=<%=asIndex%>><%
				if asIndex = 0 then
					Response.Write ""
				else
					Response.Write asIndex
				end if%></option>
		<%end if%>
<%
	Next
%>

<%
End Sub
%>

<%
function afGetProgram()
'************************************************************************
'*  関数名　　: function afGetProgram() 
'*  版数　　　: 1.0.0
'*  機能概要　: 対象リストボックスの内容設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/28 Rev 1.0.0 新規作成 By 山村
'************************************************************************
	Dim xSql

	afGetProgram = false
		
	select case agstrKbn
	case "D","A","VS","VL"
		xSql = "SELECT ﾌﾟﾛｸﾞﾗﾑID,ﾌﾟﾛｸﾞﾗﾑ名 FROM MANAGE_ﾌﾟﾛｸﾞﾗﾑ WHERE ﾌﾟﾛｸﾞﾗﾑ区分 = '" & agstrKbn & "'"
		xSql = xSql & "order by case when ﾌﾟﾛｸﾞﾗﾑID <> 'D' "
		xSql = xSql & "THEN left(ﾌﾟﾛｸﾞﾗﾑID,2)+right(ﾌﾟﾛｸﾞﾗﾑID,3) else ﾌﾟﾛｸﾞﾗﾑID end"
		apstrSearchName = "ID"
	case else
		xSql = "SELECT ｵﾌﾞｼﾞｪｸﾄ名,ｵﾌﾞｼﾞｪｸﾄ名 ｵﾌﾞｼﾞｪｸﾄ名2 FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄ WHERE ｵﾌﾞｼﾞｪｸﾄ区分 = '" & agstrKbn & "'"
		xSql = xSql & "order by ｵﾌﾞｼﾞｪｸﾄ名 "
		apstrSearchName = "対象名"
	end select

'	Response.Write xSql
	select case cfMkArraySearchData(xSql,agintProgramCnt,agstrProgram,True)
	case SQL_NG
		'エラー
		exit function
	case else
	end select
	afGetProgram = true

End function
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/04/02 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xStr

on error resume next
	
	'データベース接続
	if cfConnectDatabase=false then
		call asMsgHTML(99,1)
		exit sub
	end if
		
	'データ登録
	xStr = "DELETE FROM MANAGE_履歴 "
	xStr = xStr & " WHERE 対象区分='" & agstrKbn & "' AND 対象名='" & agstrObjectID & "'" 
	xStr = xStr & " AND ﾒｼﾞｬｰ=" & aghidMeasure & " AND ﾏｲﾅ=" & aghidMinor & " AND ﾘﾋﾞｼﾞｮﾝ=" & aghidRevision
	
	objConn.EXECUTE xStr

	
	if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		call asMsgHTML(99,1)
	else
		'ﾒｯｾｰｼﾞ表示
		call asMsgHTML(5,1)
	end if
	
	'データベース接続解除
	call cfCloseDatabase

end sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/14 Ver 001 版数を001とする  by 幸
'************************************************************************
	Dim xTemp
	Dim apintRecCont	'更新レコード件数
	Dim apstrClose

on error resume next

	'更新日セット
	agstrUpdateDate = cfSetDatetime()

	if agstrObjectID = "" then
		'ｵﾌﾞｼﾞｪｸﾄ存在チェック
		If agstrKbn="A" or agstrKbn="VS" or agstrKbn="VL" or agstrKbn="D" Then
			'ﾌﾟﾛｸﾞﾗﾑチェック
			xStr ="select ﾌﾟﾛｸﾞﾗﾑID from MANAGE_ﾌﾟﾛｸﾞﾗﾑ " 
			xStr = xStr & "where ﾌﾟﾛｸﾞﾗﾑ区分='" & agstrKbn & "' and ﾌﾟﾛｸﾞﾗﾑ名='" & agstrObjectName & "' "
		Else
			agstrObjectID=agstrObjectName
			'ｵﾌﾞｼﾞｪｸﾄチェック
			xStr ="select ｵﾌﾞｼﾞｪｸﾄ名 from MANAGE_ｵﾌﾞｼﾞｪｸﾄ " 
			xStr = xStr & "where ｵﾌﾞｼﾞｪｸﾄ区分='" & agstrKbn & "' and ｵﾌﾞｼﾞｪｸﾄ名='" & agstrObjectID & "' "
		End If
		if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
			call asMsgHTML(80,1)
			exit sub
		end if
	else
		'ｵﾌﾞｼﾞｪｸﾄ存在チェック
		If agstrKbn="A" or agstrKbn="VS" or agstrKbn="VL" or agstrKbn="D" Then
			'ﾌﾟﾛｸﾞﾗﾑチェック
			xStr ="select ﾌﾟﾛｸﾞﾗﾑID from MANAGE_ﾌﾟﾛｸﾞﾗﾑ " 
			xStr = xStr & "where ﾌﾟﾛｸﾞﾗﾑ区分='" & agstrKbn & "' and ﾌﾟﾛｸﾞﾗﾑID='" & agstrObjectID & "' "
		Else
			'ｵﾌﾞｼﾞｪｸﾄチェック
			xStr ="select ｵﾌﾞｼﾞｪｸﾄ名 from MANAGE_ｵﾌﾞｼﾞｪｸﾄ " 
			xStr = xStr & "where ｵﾌﾞｼﾞｪｸﾄ区分='" & agstrKbn & "' and ｵﾌﾞｼﾞｪｸﾄ名='" & agstrObjectID & "' "
		End If
		if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
			call asMsgHTML(80,1)
			exit sub
		end if
	end if
	agstrObjectID = xTemp
	'データベース接続
	if cfConnectDatabase=false then
		call asMsgHTML(99,1)
		exit sub
	end if
	
	'データ重複チェック
	xStr ="select 対象名 from MANAGE_履歴 " 
	xStr = xStr & "where 対象区分='" & agstrKbn & "' and 対象名='" & agstrObjectID & "' and ﾒｼﾞｬｰ=" & aglngMeasure & _
		   "and ﾏｲﾅ=" & aglngMinor & " and ﾘﾋﾞｼﾞｮﾝ=" & aglngRevision
	objRS.Open xStr,objConn
	
	if objRS.EOF=false then
		'ﾒｯｾｰｼﾞ表示
		call asMsgHTML(7,1)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if

	objRS.Close
	
	'データ登録
	xStr = "INSERT INTO MANAGE_履歴 ("
	xStr = xStr & "対象区分, 対象名, ﾒｼﾞｬｰ, ﾏｲﾅ, ﾘﾋﾞｼﾞｮﾝ, 処理開始日, 処理終了日, "
	xStr = xStr & "処理内容, 担当ID, 本番予定日, DEMO予定日, TEST予定日, 本番ﾘﾘｰｽ日, "
	xStr = xStr & "DEMOﾘﾘｰｽ日, TESTﾘﾘｰｽ日, 更新日付 "
	xStr = xStr & ") VALUES ("
	xStr = xStr & "'" & agstrKbn & "', "
	xStr = xStr & "'" & agstrObjectID	& "', "
	xStr = xStr & aglngMeasure & ", "
	xStr = xStr & aglngMinor & ", "
	xStr = xStr & aglngRevision & ", "
	xStr = xStr & "'" & agstrShoriStartDate & "', "
	xStr = xStr & "'" & agstrShoriEndDate & "', "
	xStr = xStr & "'" & agstrShoriNaiyo & "', "
	xStr = xStr & agstrTantoID & ", "
	xStr = xStr & "'" & agstrReleasePlanDate & "', "
	xStr = xStr & "'" & agstrDemoPlanDate & "', "
	xStr = xStr & "'" & agstrTestPlanDate & "', "
	xStr = xStr & "'" & agstrReleaseDate & "', "
	xStr = xStr & "'" & agstrDemoDate & "', "
	xStr = xStr & "'" & agstrTestDate & "', "
	xStr = xStr & "'" & agstrUpdateDate	 & "' ) "

	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		call asMsgHTML(99,1)
	else
		'ﾒｯｾｰｼﾞ表示
		call asMsgHTML(4,1)
	end if
	
	'データベース接続解除
	call cfCloseDatabase

End sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/25 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xTemp
	Dim apintRecCont	'更新レコード件数
	Dim apstrClose

on error resume next

	'更新日セット
	agstrUpdateDate = cfSetDatetime()

	'ｵﾌﾞｼﾞｪｸﾄ存在チェック
	If agstrKbn="A" or agstrKbn="VS" or agstrKbn="VL" or agstrKbn="D" Then
		'ﾌﾟﾛｸﾞﾗﾑチェック
		xStr ="select ﾌﾟﾛｸﾞﾗﾑID from MANAGE_ﾌﾟﾛｸﾞﾗﾑ " 
		xStr = xStr & "where ﾌﾟﾛｸﾞﾗﾑ区分='" & agstrKbn & "' and ﾌﾟﾛｸﾞﾗﾑID='" & agstrObjectID & "' "
	Else
		'ｵﾌﾞｼﾞｪｸﾄチェック
		xStr ="select ｵﾌﾞｼﾞｪｸﾄ名 from MANAGE_ｵﾌﾞｼﾞｪｸﾄ " 
		xStr = xStr & "where ｵﾌﾞｼﾞｪｸﾄ区分='" & agstrKbn & "' and ｵﾌﾞｼﾞｪｸﾄ名='" & agstrObjectID & "' "
	End If
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		call asMsgHTML(80,1)
		exit sub
	end if
	
	'データベース接続
	if cfConnectDatabase=false then
		call asMsgHTML(99,1)
		exit sub
	end if
		
	'データ登録
	xStr = "UPDATE MANAGE_履歴 SET "
	xStr = xStr & " ﾒｼﾞｬｰ = " & aglngMeasure 
	xStr = xStr & ",ﾏｲﾅ = " & aglngMinor 
	xStr = xStr & ",ﾘﾋﾞｼﾞｮﾝ = " & aglngRevision 
	xStr = xStr & ",処理開始日 = '" & agstrShoriStartDate & "'"
	xStr = xStr & ",処理終了日 = '" & agstrShoriEndDate & "'"
	xStr = xStr & ",処理内容 = '" & agstrShoriNaiyo & "'"
	xStr = xStr & ",担当ID = " & agstrTantoID 
	xStr = xStr & ",本番予定日 = '" & agstrReleasePlanDate & "'"
	xStr = xStr & ",DEMO予定日 = '" & agstrDemoPlanDate & "'"
	xStr = xStr & ",TEST予定日 = '" & agstrTestPlanDate & "'"
	xStr = xStr & ",本番ﾘﾘｰｽ日 = '" & agstrReleaseDate & "'"
	xStr = xStr & ",DEMOﾘﾘｰｽ日 = '" & agstrDemoDate & "'"
	xStr = xStr & ",TESTﾘﾘｰｽ日 = '" & agstrTestDate & "'"
	xStr = xStr & ",更新日付 = '" & agstrUpdateDate & "'"
	xStr = xStr & " WHERE 対象区分='" & agstrKbn & "' AND 対象名='" & agstrObjectID & "'" 
	xStr = xStr & " AND ﾒｼﾞｬｰ=" & aghidMeasure & " AND ﾏｲﾅ=" & aghidMinor & " AND ﾘﾋﾞｼﾞｮﾝ=" & aghidRevision
	
	objConn.EXECUTE xStr,apintRecCont

	
	if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		call asMsgHTML(99,1)
	else
		'ﾒｯｾｰｼﾞ表示
		if apintRecCont=0 then
			call asMsgHTML(90,1)
		else
			call asMsgHTML(6,1)
		end if
	end if
	
	'データベース接続解除
	call cfCloseDatabase

End sub
%>

<%
Sub asMsgHTML(pMsgCd,pFlg)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2003/03/19 Ver 001 版数を001とする  by 幸
'************************************************************************
	Dim xMsg

	select case pMsgCd
	case 1
		xMsg = "検索データがありませんでした"
	case 4
		xMsg = "登録が終了しました"
	case 5
		xMsg = "削除が終了しました"
	case 6
		xMsg = "更新が終了しました"
	case 7
		xMsg = "データはすでに存在します"
	case 80
		xMsg = "オブジェクト又はプログラムがマスタに登録されていません。"
	case 90
		xMsg = "データが削除されています。"
	case 99
		xMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
	'HTML作成
	%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MA_PURCHASE_STYLESHEET %>">
</head>

	<script Language="JavaScript">
	<!--

	//ブラウザの戻るボタンを無効化
	history.forward();
	//-->
	</script>
	
	<body>
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center><font color="red">
				<strong><%=xMsg%></strong></font><br><br>
<%			if cint(pFlg)=1 then	%>
				<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="top.window.close();">
<%			end if%>
			</center>
			</td>
		</tr>
	</table>
	</center>
	</body>
	</html>

<%
End Sub
%>

