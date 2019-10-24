<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 営業日報のプレビュー画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2008/05/09 Ver 001 新規作成  by 山内
'*  更新履歴	  : 2010/03/12 Rev 10.3.12 企業・店舗取得共通化(閉店店舗含む)・SVF対応 by tamura
'*  更新履歴	  : 2010/11/01 Rev 10.11.1 時間帯別内訳のバグ修正 by M.Iiduka
'*  更新履歴	  : 2011/10/04 Rev 11.10.4 新売上の影響によるバグ修正(ﾃｰﾌﾞﾙ項目名の曖昧対応) by 土井
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script language="javascript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

-->
</script>
</head>

<%
	
'◆ 変数宣言 ◆
Dim apstrNow					'ﾌﾟﾚﾋﾞｭｰ押下時間
Dim apFcOwnerKigyoCd			'ﾛｸﾞｲﾝ企業CD(FCｵｰﾅｰ企業)
Dim apFcOwnerKigyoNm			'ﾛｸﾞｲﾝ企業名(FCｵｰﾅｰ企業)
Dim apstrSelKigyoCd				'選択企業コード
Dim aplngSelKigyoCd				'検索対象企業CD
Dim apstrSelKigyoNm				'選択企業名称
Dim apintHasuuKbn				'端数値引区分(0:オフ,1:オン)
dim aplngGyotaiCd				'業態CD
dim apintJikanKbn

Dim aglngKigyoCd				'引継企業CD
Dim agintJyoken					'引継検索条件【1:年度 2:月度 3:日】
	
Dim apstrTenpoData				'選択店舗データ
Dim agstrMeisaiData				'選択店舗CD(カンマ区切り)

Dim apintGokeiFlg				'総合計フラグ
Dim agintRuikeiFlg				'累計表示フラグ

Dim agintUrikbnFlg				'売上区分マスタの支払項目判定フラグ(0:データなし,1:企業1本,2:店舗設定あり)

Dim agintYearF					'対象年FROM
Dim agintMonthF					'対象月FROM
Dim agintDateF					'対象日FROM
Dim agintYearT					'対象年TO
Dim agintMonthT					'対象月TO
Dim agintDateT					'対象日TO

Dim agstrDateF					'明細対象期間FROM
Dim agstrDateT					'明細対象期間TO
Dim agstrRuikeiDateF			'累計対象期間FROM
Dim agstrRuikeiDateT			'累計対象期間TO
Dim apstrDateF_F				'明細対象期間FROM(日付)
Dim apstrDateF_T				'明細対象期間FROM_To(日付)
Dim apstrDateT_F				'明細対象期間TO_From(日付)
Dim apstrDateT_T				'明細対象期間TO(日付)

Dim agstrHeader					'対象期間ヘッダ
Dim agstrKessanM				'決算月
Dim agstrKessanD				'決算日
Dim agintNendoFlg				'年度ﾌﾗｸﾞ
Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
Dim agstrTaishoF
Dim agstrTaishoT

Dim aglngMeisaiHyouji			' 明細表示(1: チケット優先 2:クレジット優先)

Dim agstrSql					'SQL文
Dim agstrSql2					'SQL文

Dim agstrSqlG					'SQL文(WA_営業日報_G)
Dim agstrSqlJ					'SQL文(WA_営業日報_J)
Dim agstrSqlK					'SQL文(WA_営業日報_K)
	
	'メイン
	call asMain

'☆☆☆　Satus表示　☆☆☆☆
	call csClsPGSTATUS()	'異常終了時対応
'☆☆☆　Satus表示　☆☆☆☆

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/05/09 Ver 001 版数を001とする  by 山内
'************************************************************************
	Dim apintRecCont		'ｶｳﾝﾄ
	Dim xSql				'SQL
	Dim xResult				'検索結果
	Dim xCnt				'検索結果件数
	Dim xTaisyoKigyo()		'対象企業(FCｻﾞｰ)
	Dim xIdx				'ｲﾝﾃﾞｯｸｽ
	Dim xStatus				'ｽﾃｰﾀｽ表示回数(ｶｳﾝﾄﾀﾞｳﾝ)
	Dim xDataFlg			'ﾃﾞｰﾀ有無ﾌﾗｸﾞ

	'On Error Resume Next
	
	'セッションチェック
	if not cfSessionChk then exit sub

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆

	'DB接続
	if Not(cfConnectDatabase) then
		Call csOutputLogTxt(Err.Number, "asMain: " & Err.Description, "Error", Session("PROCID"))
		call asErrorHTML(99)
		exit sub
	end if
	apstrNow=Format(now(),"yyyy/mm/dd") & " " & Format(now(),"hh:nn:ss")	

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrNow)
	end if

	'◆ 引継データセット ◆
	'引継企業CD
	apFcOwnerKigyoCd = Session("Wk_ComCd")			'FCジー企業CD
	apFcOwnerKigyoNm = Session("WK_ComName")		'FCジー企業名

	'引継検索条件【1:年度 2:月度 3:日】
	agintJyoken = cint(Request("rdoJyoken"))

	'引継選択企業CD
	apstrSelKigyoCd	 = Request("selKigyoList")		'企業CD
	if apstrSelKigyoCd="" then		'空白の場合は通常版
		apstrSelKigyoCd=Session("Wk_ComCd")
		apFcOwnerKigyoCd =""
		apFcOwnerKigyoNm =""
	end if

	'引継選択店舗CD
	agstrMeisaiData = Request("selTenpo")
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(agstrMeisaiData, "NOSELECT") <> 0 Then
		If Not cfGetTenpoCSV(apstrSelKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), agstrMeisaiData, True, True, "", false) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
			Call asErrorHTML(99)
			Exit sub
		End If
		
		'総合計出力ﾌﾗｸﾞ
		apintGokeiFlg = 1	
	Else
		'各コードをｼﾝｸﾞﾙｸｫｰﾄで囲う(SQL実行時のｵｰﾊﾞｰﾌﾛｰ回避のため)
		agstrMeisaiData = "'" & Replace(agstrMeisaiData, ",", "','") & "'"
		
		'総合計出力ﾌﾗｸﾞ
		apintGokeiFlg = 0
	End If
		
	'FROM（年月日）
	agintYearF = Request("TaisyoFrom_Year")						'年
	agintMonthF = Right("00" & Request("TaisyoFrom_Month"),2)	'月
	agintDateF = Right("00" & Request("TaisyoFrom_Day"),2)		'日
	'TO  （年月日）


	' 明細表示
	aglngMeisaiHyouji = Request("rdoMeisaiHyouji")
	If aglngMeisaiHyouji = "" Then
		' 値が取得できていなかった場合は「ﾁｹｯﾄ優先」を設定
		aglngMeisaiHyouji = 1
	End If


	'変数初期化
	xDataFlg = false	
	apstrDateF_F = ""
	apstrDateT_T = ""


	'表示対象企業取得(企業単位)
	xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,IsNull(端数値引区分,0),出力時間区分"
	xSql = xSql & " FROM M_企業"
    xSql = xSql & " LEFT JOIN M_売上基本"
    xSql = xSql & " ON M_企業.企業CD=M_売上基本.企業CD"
    if apFcOwnerKigyoCd<>"" then
		xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
		xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & agstrMeisaiData & ")"
		if apstrSelKigyoCd<>"0" then
		'選択企業あり
			xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
		end if
		xSql = xSql & " GROUP BY 企業CD) M_店舗 "
		xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
	end if
	if apstrSelKigyoCd<>"0" then
	'選択企業あり
		xSql = xSql & " WHERE M_企業.企業CD=" & apstrSelKigyoCd
	end if
	xSql = xSql & " ORDER BY M_企業.企業CD"

	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(0)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(Err.Number, "asMain: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit sub
	end select
	
	'出力時間区分がNULLならば（M_売上基本が未設定）、エラーでEXIT
	if isnull(xTaisyoKigyo(7,0)) then
		Call csOutputLogTxt(Err.Number, "asMain: " & Err.Description & ": M_売上基本が未設定" , "Error", Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit sub
	end if
	
	
	'取得した企業分繰り返す
	for xIdx=0 to xCnt-1
		agstrKessanD = cint(xTaisyoKigyo(1,xIdx))	'決算日
		agstrKessanM = cint(xTaisyoKigyo(2,xIdx))	'決算月
		agintGetudoFlg = cint(xTaisyoKigyo(3,xIdx))	'月度ﾌﾗｸﾞ
		agintNendoFlg = cint(xTaisyoKigyo(4,xIdx))	'年度ﾌﾗｸﾞ
		aplngSelKigyoCd = xTaisyoKigyo(0,xIdx)		'企業CD
		apstrSelKigyoNm = xTaisyoKigyo(5,xIdx)		'企業名称
		apintHasuuKbn = cint(xTaisyoKigyo(6,xIdx))	'端数値引区分(0:オフ,1:オン)
		apintJikanKbn= cint(xTaisyoKigyo(7,xIdx))	'出力時間区分
		
		'対象日付・累積日付を取得
		call afGetHiduke()

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'SQL文作成：ワークデータ作成
		if Not(afMakeSQL(apstrNow)) then exit sub


	next
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆


	
	'レポート表示
	if afOpenRpt() = false then exit sub

	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase

end sub
%>

<%
sub afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付を取得
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2008/05/09 Ver 001 版数を001とする  by 山内
'************************************************************************
	
Dim xKessanM				'決算月

Dim apstrChkFrom				'月度（年度）チェック用日付FROM
Dim apstrChkTo					'月度（年度）チェック用日付TO

Dim xDateF_F				'明細対象期間FROM(日付)
Dim xDateF_T				'明細対象期間FROM_To(日付)
Dim xDateT_F				'明細対象期間TO_From(日付)
Dim xDateT_T				'明細対象期間TO(日付)

Dim apintF
Dim apintT
	
	'◇ 対象期間を設定する ◇

		'①明細対象期間FROM
		agstrDateF = agintYearF & "/" & agintMonthF & "/" & agintDateF
		'②明細対象期間TO
'		agstrDateT = agintYearT & "/" & agintMonthT & "/" & agintDateT

		apstrChkFrom = cfChangeNengetudo(agstrDateF,cint(agstrKessanM), _
							cint(agstrKessanD),cint(agintNendoFlg),cint(agintGetudoFlg))
		
		if (apstrChkFrom = apstrChkTo) then
			'＜累計表示あり＞
			agintRuikeiFlg = 1
		else
			'＜累計表示なし＞
			agintRuikeiFlg = 0
		end if

		'③累計対象日FROM
		if (agstrKessanD = 99) then
			agstrRuikeiDateF = left(agstrDateF,8) & "01"
		else
			if (right(agstrDateF,2) > right("00" & agstrKessanD,2)) then
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & agstrKessanD,2)
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & datepart("d",dateadd("d",1,agstrRuikeiDateF)),2)
			else
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & agstrKessanD,2)
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & datepart("d",dateadd("d",1,agstrRuikeiDateF)),2)
				agstrRuikeiDateF = datepart("yyyy",dateadd("m",-1,agstrRuikeiDateF)) & "/" & right("00" & datepart("m",dateadd("m",-1,agstrRuikeiDateF)),2) & "/" & right(agstrRuikeiDateF,2)
			end if
		end if
		
		'④累計対象日TO
		agstrRuikeiDateT = agintYearF & "/" & agintMonthF & "/" & agintDateF

		'対象期間ヘッダ
		'FROM～TOが同じ日は、天候も表示する
		if agstrDateF = agstrDateT then
			agstrHeader = Left(agstrDateF,4) & "年" & _
						  Mid(agstrDateF,6,2) & "月" & _
						  Right(agstrDateF,2) & "日" & _
						  " " & _
						  afGetWeekDay(agstrDateF)
		else
			agstrHeader = Left(agstrDateF,4) & "年" & _
						  Mid(agstrDateF,6,2) & "月" & _
						  Right(agstrDateF,2) & "日" & _
						  " ～ " & _
						  Left(agstrDateT,4) & "年" & _
						  Mid(agstrDateT,6,2) & "月" & _
						  Right(agstrDateT,2) & "日"
		end if
	
	if xDateF_F <> apstrDateF_F and apstrDateF_F <> "" then
		apintGokeiFlg=0
	end if
	if xDateT_T <> apstrDateT_T and apstrDateT_T <> "" then
		apintGokeiFlg=0
	end if

	apstrDateF_F = xDateF_F
	apstrDateF_T = xDateF_T
	apstrDateT_F = xDateT_F
	apstrDateT_T = xDateT_T

end sub
%>
<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2008/05/09 Ver 001 版数を001とする  by 山内
'************************************************************************
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

Dim apvalTblData()		'検索結果データ
Dim apvalTblCnt			'検索結果データ
Dim xobjSvf			'帳票エンジン
	
	agstrSql = " SELECT SVA_営業日報_UGJK.*, "
	agstrSql = agstrSql & " RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー, "
	agstrSql = agstrSql & " SVA_営業日報_UGJK.ｸﾞﾙｰﾌﾟ別内訳出力ﾌﾗｸﾞ AS ｸﾞﾙｰﾌﾟ別内訳出力ﾌﾗｸﾞ_ﾌｯﾀｰ, "
	agstrSql = agstrSql & " SVA_営業日報_UGJK.時間帯別内訳出力ﾌﾗｸﾞ AS 時間帯別内訳出力ﾌﾗｸﾞ_ﾌｯﾀｰ, "
	agstrSql = agstrSql & " SVA_営業日報_UGJK.勤怠内訳出力ﾌﾗｸﾞ AS 勤怠内訳出力ﾌﾗｸﾞ_ﾌｯﾀｰ, "
	agstrSql = agstrSql & " (CASE WHEN SVA_営業日報_UGJK.勤怠社員フラグ = 2 THEN 1 ELSE 0 END) AS 勤怠社員表示ﾌﾗｸﾞ_ﾍｯﾀｰ, "
	agstrSql = agstrSql & " (CASE WHEN SVA_営業日報_UGJK.勤怠社員フラグ = 2 THEN 1 ELSE 0 END) AS 勤怠社員表示ﾌﾗｸﾞ_ﾌｯﾀｰ, "
	agstrSql = agstrSql & " (CASE WHEN SVA_営業日報_UGJK.勤怠社員フラグ = 1 THEN 1 ELSE 0 END) AS 勤怠ﾊﾟｰﾄ表示ﾌﾗｸﾞ_ﾍｯﾀｰ, "
	agstrSql = agstrSql & " (CASE WHEN SVA_営業日報_UGJK.勤怠社員フラグ = 1 THEN 1 ELSE 0 END) AS 勤怠ﾊﾟｰﾄ表示ﾌﾗｸﾞ_ﾌｯﾀｰ "
	agstrSql = agstrSql & " FROM SVA_営業日報_UGJK "
	agstrSql = agstrSql & "WHERE SVA_営業日報_UGJK.作成日時 = '" & apstrNow & "' "
	agstrSql = agstrSql & "AND SVA_営業日報_UGJK.SESSIONID = '" & SESSION.SessionID & "'"
	agstrSql = agstrSql & " ORDER BY SVA_営業日報_UGJK.企業CD,SVA_営業日報_UGJK.店舗CD,"
	agstrSql = agstrSql & " SVA_営業日報_UGJK.印字区分,SVA_営業日報_UGJK.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,SVA_営業日報_UGJK.時間帯出力順,SVA_営業日報_UGJK.勤怠社員ﾌﾗｸﾞ DESC,SVA_営業日報_UGJK.勤怠部署CD "

	select case cfMkArraySearchData(agstrSql,apvalTblCnt,apvalTblData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & agstrSql, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end select	

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar700.xml"
	'データ抽出SQL
	xobjSvf.pSql = agstrSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSystemDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenRpt = True
	
end function
%>


<%
Function afMakeSQL(pNow)
'************************************************************************
'*  関数名　　: Function afMakeSQL(pNow) 
'*  版数　　　: 001
'*  機能概要　: SQL文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/05/09 Ver 001 版数を001とする  by 山内
'*  更新履歴　: 2008/07/28 Ver 002 0除算の修正  by 山村
'*  更新履歴  : 2010/11/01 Rev 10.11.1 時間帯別内訳のバグ修正 by M.Iiduka
'************************************************************************
	
'◆ 変数宣言 ◆
Dim apstrUriageF		'売上ファイル
Dim apstrUriageMF		'売上支払明細ファイル
dim apstrUriageMenuF
dim apstrUriageJikanF
dim apstrKintaiF
Dim apstrYosanF			'売上予算ファイル
Dim apstrYosanGF		'月別売上予算ファイル
Dim apstrUriNM			'売上ファイル・売上予算ファイルのフィールド名
Dim apstrDateNM			'実働時間ファイルのフィールド名

Dim apstrUriagebiF		'対象日付FROM
Dim apstrUriagebiT		'対象日付TO
Dim apstrRuikeibiF		'累計日付FROM
Dim apstrRuikeibiT		'累計日付TO

Dim apstrWhereDateU		'SQL文の日付部分（売上F）
dim apstrWhereDateUMenu
dim apstrWhereDateJMenu
dim apstrWhereDateKintai
dim apstrWhereDateZU

Dim apstrWhereDateRU	'SQL文の累計日付部分（売上F）
Dim apstrWhereDateRY	'SQL文の累計日付部分（予算F）
Dim apstrWhereDateRJ	'SQL文の累計日付部分（実働F）


Dim xCnt				'検索結果件数
	
Dim xTenpoMSQL			'絞込み店舗マスタSQL

dim xcSQL 
dim xNissu				'○○○○年○○月が何日あるか

'帳票表示設定用-sta
Dim xstrJoinSql				
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoCD_R
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
'帳票表示設定用-end

On error resume next

	afMakeSQL=false

	'◆ 使用するファイル名・フィールド名・対象日付・累計日付を取得 ◆
	'日指定の場合
		apstrUriageF = "A_日別売上F"
		apstrUriageMF = "A_日別売上支払明細F"
		apstrYosanF = "A_日別売上予算F"
		apstrYosanGF = "A_月別売上予算F"
		apstrUriageMenuF = "A_日別ﾒﾆｭｰF"
		apstrUriageJikanF = "A_日別時間売上F"
		apstrKintaiF = "B_ディプロ勤怠連携F"
		
        
        apstrUriNM = "売上日"
        apstrDateNM = "年月日"
        
        apstrUriagebiF = agstrDateF
        apstrUriagebiT = agstrDateT
        
        apstrRuikeibiF = agstrRuikeiDateF
        apstrRuikeibiT = agstrRuikeiDateT
		
		'（日計）売上F    
        apstrWhereDateU = "AND " & apstrUriageF & "." & apstrUriNM & " = '" & apstrUriagebiF & "' "
        apstrWhereDateUMenu = "AND " & apstrUriageMenuF & "." & apstrUriNM & " = '" & apstrUriagebiF & "' "
        apstrWhereDateJMenu = "AND " & apstrUriageJikanF & "." & apstrUriNM & " = '" & apstrUriagebiF & "' "
        apstrWhereDateKintai = "AND " & apstrKintaiF & "." & apstrDateNM & " = '" & apstrUriagebiF & "' "
		
		
        '（累計）売上F
        apstrWhereDateRU = "AND " & apstrUriageF & "." & apstrUriNM & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "
		'予算F
        apstrWhereDateRY = "AND " & apstrYosanF & "." & apstrUriNM & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "
 		'実働F
        apstrWhereDateRJ = "AND " & apstrKintaiF & "." & apstrDateNM & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "
		
       '前年実績用
        apstrWhereDateZU= "AND " & apstrUriageF & "." & apstrUriNM & " BETWEEN '" & dateadd("yyyy",-1,apstrRuikeibiF) & "' AND '" & dateadd("yyyy",-1,apstrRuikeibiT) & "' "

	   '該当月が何日あるか
	   xNissu=day(DateAdd("D", -1, DateSerial(cint(agintYearF), cint(agintMonthF) + 1, 1)))
	   
	   
dim xTaishoBi
	   
	xTaishoBi = format(apstrUriagebiF,"YYYY年MM月DD日") & "(" & format(apstrUriagebiF,"aaa") & ")"  	

	'店舗指定
	if trim(apFcOwnerKigyoCd)="" then		'通常時は選択店舗のみ
		xTenpoMSQL = " (SELECT * FROM M_店舗 WHERE 企業CD=" & aplngSelKigyoCd & ""
		xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & agstrMeisaiData & ")"
		xTenpoMSQL = xTenpoMSQL & ") M_店舗 "
	else									'FC時はオーナー企業で且つ選択店舗のみ
		xTenpoMSQL = " (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
		xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8) "
		xTenpoMSQL = xTenpoMSQL & "+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & agstrMeisaiData & ")"
		xTenpoMSQL = xTenpoMSQL & " AND 企業CD=" & aplngSelKigyoCd & ") M_店舗 "
	end if
    
    
    '該当日のA_日別売上F と B_ディプロ勤怠連携F が両方存在しなければ、表示しない
    xcSQL = " select * from A_日別売上F "
    xcSQL = xcSQL & "WHERE A_日別売上F.企業CD=" & aplngSelKigyoCd & " " 
	xcSQL = xcSQL & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrUriageF & ".店舗CD),4)) "
	xcSQL = xcSQL & "IN (" & agstrMeisaiData & ") " 
	xcSQL = xcSQL & apstrWhereDateU & " " 
      
  	xCnt=0
	objConn.EXECUTE xcSQL,xCnt

	if err<>0 then
		Call csOutputLogTxt(Err.Number, "afMakeSQL: " & Err.Description & ": " & xcSQL, "Error", Session("PROCID"))
		call asErrorHTML(99)
		'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
		call cfCloseDatabase
		exit function
	end if

	if xCnt=0 then	'該当日のA_日別売上Fが無ければ、B_ディプロ勤怠連携F をチェック
	
		xcSQL = " select * from B_ディプロ勤怠連携F "
		xcSQL = xcSQL & "WHERE B_ディプロ勤怠連携F.企業CD=" & aplngSelKigyoCd & " " 
		xcSQL = xcSQL & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrKintaiF & ".店舗CD),4)) "
		xcSQL = xcSQL & "IN (" & agstrMeisaiData & ") " 
		xcSQL = xcSQL & apstrWhereDateKintai & " "    
    
  		xCnt=0
		objConn.EXECUTE xcSQL,xCnt
	
		if err<>0 then
			Call csOutputLogTxt(Err.Number, "afMakeSQL: " & Err.Description & ": " & xcSQL, "Error", Session("PROCID"))
			call asErrorHTML(99)
			'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
			call cfCloseDatabase
			exit function
		end if
	
		if xCnt=0 then	'該当日のB_ディプロ勤怠連携Fも無ければ、EXIT

			call asErrorHTML(0)
			exit Function
		
		end if
	end if  
    
    
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		Exit Function
	End If
    

	'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
    
    '◆ SQL文作成 ◆
    '◇ 抽出項目 ◇
    '売上ファイルより抽出
    agstrSql = "INSERT INTO SVA_営業日報_UGJK " 
	agstrSql = agstrSql & "(SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,対象日,FC企業CD,FC企業名称, " 
	agstrSql = agstrSql & " 印字区分,"
	agstrSql = agstrSql & " 総売上金額日計,総売上金額累計,消費税金額日計,消費税金額累計,値引金額日計,値引金額累計, " 
	agstrSql = agstrSql & " 値引金額当月予算,値引金額予算比,値引金額前年実績,値引金額前年比,純売上金額日計, " 
	agstrSql = agstrSql & " 純売上金額累計,純売上金額当月予算,純売上金額予算比,純売上金額前年実績,純売上金額前年比, " 
	agstrSql = agstrSql & " 現金金額日計,現金金額累計,現金件数日計,現金件数累計,現金前年実績,現金前年比, " 
	agstrSql = agstrSql & " クレジット金額日計,クレジット金額累計,クレジット件数日計,クレジット件数累計,クレジット前年実績, " 
	agstrSql = agstrSql & " クレジット前年比,金券金額日計,金券金額累計,金券件数日計,金券件数累計,金券前年実績, " 
	agstrSql = agstrSql & " 金券前年比,クーポン釣銭あり金額日計,クーポン釣銭あり金額累計,クーポン釣銭あり件数日計, " 
	agstrSql = agstrSql & " クーポン釣銭あり件数累計,クーポン釣銭あり前年実績,クーポン釣銭あり前年比,クーポン釣銭なし金額日計, " 
	agstrSql = agstrSql & " クーポン釣銭なし金額累計,クーポン釣銭なし件数日計,クーポン釣銭なし件数累計,クーポン釣銭なし前年実績, " 
	agstrSql = agstrSql & " クーポン釣銭なし前年比,クーポン差額金額日計,クーポン差額金額累計,クーポン差額前年実績, " 
	agstrSql = agstrSql & " クーポン差額前年比,掛売金額日計,掛売金額累計,掛売件数日計,掛売件数累計,掛売前年実績, " 
	agstrSql = agstrSql & " 掛売前年比,その他金額日計,その他金額累計,その他件数日計,その他件数累計,その他前年実績, " 
	agstrSql = agstrSql & " その他前年比,端数値引金額日計,端数値引金額累計,端数値引件数日計,端数値引件数累計, " 
	agstrSql = agstrSql & " 端数値引前年実績,端数値引前年比 " 	
	agstrSql = agstrSql & ") " 

	agstrSql = agstrSql & "SELECT SESSIONID,作成日時," 
	agstrSql = agstrSql & "WK_TBL.企業CD,"
	agstrSql = agstrSql & xstrItemKigyoCD_L & " AS 企業CDL,"
	agstrSql = agstrSql & xstrItemKigyoNM_L & " AS 企業名称L,"
	agstrSql = agstrSql & "WK_TBL.店舗CD,"
	agstrSql = agstrSql & xstrItemTenpoNM   & " AS 店舗名称,"
	
	agstrSql = agstrSql & " 対象日,FC企業CD,FC企業名称,"
	agstrSql = agstrSql & " 1 AS 印字区分,"
	agstrSql = agstrSql & " 総売上金額日計,総売上金額累計,消費税金額日計,消費税金額累計,値引金額日計,値引金額累計, " 
	agstrSql = agstrSql & " 値引金額当月予算,値引金額予算比,値引金額前年実績,値引金額前年比,純売上金額日計, " 
	agstrSql = agstrSql & " 純売上金額累計,純売上金額当月予算,純売上金額予算比,純売上金額前年実績,純売上金額前年比, " 
	agstrSql = agstrSql & " 現金金額日計,現金金額累計,現金件数日計,現金件数累計,現金前年実績,現金前年比, " 
	agstrSql = agstrSql & " クレジット金額日計,クレジット金額累計,クレジット件数日計,クレジット件数累計,クレジット前年実績, " 
	agstrSql = agstrSql & " クレジット前年比,金券金額日計,金券金額累計,金券件数日計,金券件数累計,金券前年実績, " 
	agstrSql = agstrSql & " 金券前年比,クーポン釣銭あり金額日計,クーポン釣銭あり金額累計,クーポン釣銭あり件数日計, " 
	agstrSql = agstrSql & " クーポン釣銭あり件数累計,クーポン釣銭あり前年実績,クーポン釣銭あり前年比,クーポン釣銭なし金額日計, " 
	agstrSql = agstrSql & " クーポン釣銭なし金額累計,クーポン釣銭なし件数日計,クーポン釣銭なし件数累計,クーポン釣銭なし前年実績, " 
	agstrSql = agstrSql & " クーポン釣銭なし前年比,クーポン差額金額日計,クーポン差額金額累計,クーポン差額前年実績, " 
	agstrSql = agstrSql & " クーポン差額前年比,掛売金額日計,掛売金額累計,掛売件数日計,掛売件数累計,掛売前年実績, " 
	agstrSql = agstrSql & " 掛売前年比,その他金額日計,その他金額累計,その他件数日計,その他件数累計,その他前年実績, " 
	agstrSql = agstrSql & " その他前年比,端数値引金額日計,端数値引金額累計,端数値引件数日計,端数値引件数累計, " 
	agstrSql = agstrSql & " 端数値引前年実績,端数値引前年比 "
	
	
	agstrSql = agstrSql & " FROM "
	agstrSql = agstrSql & "(SELECT DISTINCT '" & SESSION.SessionID & "' AS SESSIONID,'" & pNow & "' AS 作成日時," 
	agstrSql = agstrSql & "" & aplngSelKigyoCd & " AS 企業CD,"
    agstrSql = agstrSql & "'" & apstrSelKigyoNm & "' AS 企業名称,"
	agstrSql = agstrSql & "WA_R売上F.店舗CD,"
    
    'M_店舗より抽出
    agstrSql = agstrSql & "M_店舗.店舗名称,"
 
   
'   agstrSql = agstrSql & "CONVERT(VARCHAR," & agintYearF & ") + '年' + CONVERT(VARCHAR," & agintMonthF & ") + '月度', " 
    agstrSql = agstrSql & "'" & xTaishoBi & "' AS 対象日," 
    agstrSql = agstrSql & "0 AS FC企業CD,'' AS FC企業名称," 
 				
	'日計を抽出			
	agstrSql = agstrSql & "WA_売上F.総売上 AS 総売上金額日計,"					 
    agstrSql = agstrSql & "WA_R売上F.R総売上 AS 総売上金額累計,"						
	agstrSql = agstrSql & "WA_売上F.消費税 AS 消費税金額日計," 
	agstrSql = agstrSql & "WA_R売上F.R消費税 AS 消費税金額累計," 
	agstrSql = agstrSql & "WA_売上F.値引金額 AS 値引金額日計," 
	agstrSql = agstrSql & "WA_R売上F.R値引金額 AS 値引金額累計,"
	agstrSql = agstrSql & "WA_GR売上予算F.GR値引予算 AS 値引金額当月予算,"
	agstrSql = agstrSql & "(case when WA_GR売上予算F.GR値引予算 = 0 then 0 else round((WA_売上F.値引金額 / WA_GR売上予算F.GR値引予算) * 100,2) end) AS 値引金額予算比,"
	agstrSql = agstrSql & "WZ_R売上F.Z値引金額 AS 値引金額前年実績,"
	agstrSql = agstrSql & "(case when WZ_R売上F.Z値引金額 = 0 then 0 else round(WA_R売上F.R値引金額 / WZ_R売上F.Z値引金額 * 100,2) end) AS 値引金額前年比,"
	agstrSql = agstrSql & "WA_売上F.純売上 AS 純売上金額日計,"
	agstrSql = agstrSql & "WA_R売上F.R純売上 AS 純売上金額累計,"
	agstrSql = agstrSql & "WA_GR売上予算F.GR売上予算 AS 純売上金額当月予算,"
	agstrSql = agstrSql & "(case when WA_GR売上予算F.GR売上予算 = 0 then 0 else round(WA_売上F.純売上 / WA_GR売上予算F.GR売上予算 * 100,2) end) AS 純売上金額予算比,"
	agstrSql = agstrSql & "WZ_R売上F.Z純売上 AS 純売上金額前年実績,"
	agstrSql = agstrSql & "(case when WZ_R売上F.Z純売上 = 0 then 0 else round(WA_R売上F.R純売上 / WZ_R売上F.Z純売上 * 100,2) end) AS 純売上金額前年比,"
	agstrSql = agstrSql & "WA_売上F.現金売上金額 AS 現金金額日計,"
	agstrSql = agstrSql & "WA_R売上F.R現金売上金額 AS 現金金額累計,"
	agstrSql = agstrSql & "WA_売上F.現金売上件数 AS 現金件数日計,"
	agstrSql = agstrSql & "WA_R売上F.R現金売上件数 AS 現金件数累計,"
	agstrSql = agstrSql & "WZ_R売上F.Z現金売上金額 AS 現金前年実績,"
	agstrSql = agstrSql & "(case when WZ_R売上F.Z現金売上金額 = 0 then 0 else round(WA_R売上F.R現金売上金額 / WZ_R売上F.Z現金売上金額 * 100,2) end) AS 現金前年比,"
	agstrSql = agstrSql & "WA_売上F.ｸﾚｼﾞｯﾄ売上金額 AS クレジット金額日計,"
	agstrSql = agstrSql & "WA_R売上F.Rｸﾚｼﾞｯﾄ売上金額 AS クレジット金額累計,"
	agstrSql = agstrSql & "WA_売上F.ｸﾚｼﾞｯﾄ売上件数 AS クレジット件数日計,"
	agstrSql = agstrSql & "WA_R売上F.Rｸﾚｼﾞｯﾄ売上件数 AS クレジット件数累計,"
	agstrSql = agstrSql & "WZ_R売上F.Zｸﾚｼﾞｯﾄ売上金額 AS クレジット前年実績,"
	agstrSql = agstrSql & "(case when WZ_R売上F.Zｸﾚｼﾞｯﾄ売上金額 = 0 then 0 else round(WA_R売上F.Rｸﾚｼﾞｯﾄ売上金額 / WZ_R売上F.Zｸﾚｼﾞｯﾄ売上金額 * 100,2) end) AS クレジット前年比,"
	agstrSql = agstrSql & "WA_売上F.金券売上金額 AS 金券金額日計,"
	agstrSql = agstrSql & "WA_R売上F.R金券売上金額 AS 金券金額累計,"
	agstrSql = agstrSql & "WA_売上F.金券売上件数 AS 金券件数日計,"
	agstrSql = agstrSql & "WA_R売上F.R金券売上件数 AS 金券件数累計,"
	agstrSql = agstrSql & "WZ_R売上F.Z金券売上金額 AS 金券前年実績,"
	agstrSql = agstrSql & "(case when WZ_R売上F.Z金券売上金額 = 0 then 0 else round(WA_R売上F.R金券売上金額 / WZ_R売上F.Z金券売上金額 * 100,2) end) AS 金券前年比,"
	agstrSql = agstrSql & "WA_売上F.ｸｰﾎﾟﾝ売上釣銭あり金額 AS クーポン釣銭あり金額日計,"
	agstrSql = agstrSql & "WA_R売上F.Rｸｰﾎﾟﾝ売上釣銭あり金額 AS クーポン釣銭あり金額累計,"
	agstrSql = agstrSql & "WA_売上F.ｸｰﾎﾟﾝ売上釣銭あり件数 AS クーポン釣銭あり件数日計,"
	agstrSql = agstrSql & "WA_R売上F.Rｸｰﾎﾟﾝ売上釣銭あり件数 AS クーポン釣銭あり件数累計,"
	agstrSql = agstrSql & "WZ_R売上F.Zｸｰﾎﾟﾝ売上釣銭あり金額 AS クーポン釣銭あり前年実績,"
	agstrSql = agstrSql & "(case when WZ_R売上F.Zｸｰﾎﾟﾝ売上釣銭あり金額 = 0 then 0 else round(WA_R売上F.Rｸｰﾎﾟﾝ売上釣銭あり金額 / WZ_R売上F.Zｸｰﾎﾟﾝ売上釣銭あり金額 * 100,2) end) AS クーポン釣銭あり前年比,"
	agstrSql = agstrSql & "WA_売上F.ｸｰﾎﾟﾝ売上釣銭なし金額 AS クーポン釣銭なし金額日計,"
	agstrSql = agstrSql & "WA_R売上F.Rｸｰﾎﾟﾝ売上釣銭なし金額 AS クーポン釣銭なし金額累計,"
	agstrSql = agstrSql & "WA_売上F.ｸｰﾎﾟﾝ売上釣銭なし件数 AS クーポン釣銭なし件数日計,"
	agstrSql = agstrSql & "WA_R売上F.Rｸｰﾎﾟﾝ売上釣銭なし件数 AS クーポン釣銭なし件数累計,"
	agstrSql = agstrSql & "WZ_R売上F.Zｸｰﾎﾟﾝ売上釣銭なし金額 AS クーポン釣銭なし前年実績,"
	agstrSql = agstrSql & "(case when WZ_R売上F.Zｸｰﾎﾟﾝ売上釣銭なし金額 = 0 then 0 else round(WA_R売上F.Rｸｰﾎﾟﾝ売上釣銭なし金額 / WZ_R売上F.Zｸｰﾎﾟﾝ売上釣銭なし金額 * 100,2) end) AS クーポン釣銭なし前年比,"
	agstrSql = agstrSql & "WA_売上F.ｸｰﾎﾟﾝ差額金額 AS クーポン差額金額日計,"
	agstrSql = agstrSql & "WA_R売上F.Rｸｰﾎﾟﾝ差額金額 AS クーポン差額金額累計,"
	agstrSql = agstrSql & "WZ_R売上F.Zｸｰﾎﾟﾝ差額金額 AS クーポン差額前年実績,"
	agstrSql = agstrSql & "(case when WZ_R売上F.Zｸｰﾎﾟﾝ差額金額 = 0 then 0 else round(WA_R売上F.Rｸｰﾎﾟﾝ差額金額 / WZ_R売上F.Zｸｰﾎﾟﾝ差額金額 * 100,2) end) AS クーポン差額前年比,"
	agstrSql = agstrSql & "WA_売上F.掛売売上金額 AS 掛売金額日計,"
	agstrSql = agstrSql & "WA_R売上F.R掛売売上金額 AS 掛売金額累計,"
	agstrSql = agstrSql & "WA_売上F.掛売売上件数 AS 掛売件数日計,"
	agstrSql = agstrSql & "WA_R売上F.R掛売売上件数 AS 掛売件数累計,"
	agstrSql = agstrSql & "WZ_R売上F.Z掛売売上金額 AS 掛売前年実績,"
	agstrSql = agstrSql & "(case when WZ_R売上F.Z掛売売上金額 = 0 then 0 else round(WA_R売上F.R掛売売上金額 / WZ_R売上F.Z掛売売上金額 * 100,2) end) AS 掛売前年比,"
	agstrSql = agstrSql & "WA_売上F.その他金額 AS その他金額日計,"
	agstrSql = agstrSql & "WA_R売上F.Rその他金額 AS その他金額累計,"
	agstrSql = agstrSql & "WA_売上F.その他件数 AS その他件数日計,"
	agstrSql = agstrSql & "WA_R売上F.Rその他件数 AS その他件数累計,"
	agstrSql = agstrSql & "WZ_R売上F.Zその他金額 AS その他前年実績,"
	agstrSql = agstrSql & "(case when WZ_R売上F.Zその他金額 = 0 then 0 else round(WA_R売上F.Rその他金額 / WZ_R売上F.Zその他金額 * 100,2) end) AS その他前年比,"
	agstrSql = agstrSql & "WA_売上F.端数値引金額 AS 端数値引金額日計,"
	agstrSql = agstrSql & "WA_R売上F.R端数値引金額 AS 端数値引金額累計,"
	agstrSql = agstrSql & "WA_売上F.端数値引件数 AS 端数値引件数日計,"
	agstrSql = agstrSql & "WA_R売上F.R端数値引件数 AS 端数値引件数累計,"
	agstrSql = agstrSql & "WZ_R売上F.Z端数値引金額 AS 端数値引前年実績,"
	agstrSql = agstrSql & "(case when WZ_R売上F.Z端数値引金額 = 0 then 0 else round(WA_R売上F.R端数値引金額 / WZ_R売上F.Z端数値引金額 * 100,2) end) AS 端数値引前年比 "

	'◇ 抽出ファイル ◇
	'売上ファイル
	agstrSql = agstrSql & "FROM " & apstrUriageF & " " 
	agstrSql = agstrSql & "INNER JOIN " & xTenpoMSQL
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=M_店舗.企業CD " 
	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=M_店舗.店舗CD "
				

	'----- 累計 -----
	'売上ファイル
    agstrSql = agstrSql & "inner JOIN " 
    agstrSql = agstrSql & "(SELECT " & apstrUriageF & ".企業CD ," 
    agstrSql = agstrSql & "" & apstrUriageF & ".店舗CD ,"
    agstrSql = agstrSql & "M_店舗.店舗名称,"  
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".総売上) AS R総売上," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".消費税) AS R消費税," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".値引金額) AS R値引金額," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".純売上) AS R純売上," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".現金売上件数) AS R現金売上件数," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".現金売上金額) AS R現金売上金額," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸﾚｼﾞｯﾄ売上件数) AS Rｸﾚｼﾞｯﾄ売上件数," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸﾚｼﾞｯﾄ売上金額) AS Rｸﾚｼﾞｯﾄ売上金額," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".金券売上件数) AS R金券売上件数," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".金券売上金額) AS R金券売上金額," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭あり件数) AS Rｸｰﾎﾟﾝ売上釣銭あり件数," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭あり金額) AS Rｸｰﾎﾟﾝ売上釣銭あり金額," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭なし件数) AS Rｸｰﾎﾟﾝ売上釣銭なし件数," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭なし金額) AS Rｸｰﾎﾟﾝ売上釣銭なし金額,"
	agstrSql = agstrSql & "(CASE WHEN " & apintHasuuKbn & " = 1 " 
	agstrSql = agstrSql & "THEN SUM([純売上]+[消費税]-[現金売上金額]-[ｸﾚｼﾞｯﾄ売上金額]-[金券売上金額]-[ｸｰﾎﾟﾝ売上釣銭あり金額] "
	agstrSql = agstrSql & " -[ｸｰﾎﾟﾝ売上釣銭なし金額]-[掛売売上金額]-[端数値引金額]) " 
	agstrSql = agstrSql & "ELSE SUM([純売上]+[消費税]-[現金売上金額]-[ｸﾚｼﾞｯﾄ売上金額]-[金券売上金額]-[ｸｰﾎﾟﾝ売上釣銭あり金額] "
	agstrSql = agstrSql & " -[ｸｰﾎﾟﾝ売上釣銭なし金額]-[掛売売上金額]) END) AS Rｸｰﾎﾟﾝ差額金額,"      
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".掛売売上件数) AS R掛売売上件数," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".掛売売上金額) AS R掛売売上金額,"
	agstrSql = agstrSql & "SUM(CASE WHEN 計1回数 IS NULL THEN 0 ELSE 計1回数 END) + SUM(CASE WHEN 計2回数 IS NULL THEN 0 ELSE 計2回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計3回数 IS NULL THEN 0 ELSE 計3回数 END) + SUM(CASE WHEN 計4回数 IS NULL THEN 0 ELSE 計4回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計5回数 IS NULL THEN 0 ELSE 計5回数 END) + SUM(CASE WHEN 計6回数 IS NULL THEN 0 ELSE 計6回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計7回数 IS NULL THEN 0 ELSE 計7回数 END) + SUM(CASE WHEN 計8回数 IS NULL THEN 0 ELSE 計8回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計9回数 IS NULL THEN 0 ELSE 計9回数 END) + SUM(CASE WHEN 計10回数 IS NULL THEN 0 ELSE 計10回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計11回数 IS NULL THEN 0 ELSE 計11回数 END) + SUM(CASE WHEN 計12回数 IS NULL THEN 0 ELSE 計12回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計13回数 IS NULL THEN 0 ELSE 計13回数 END) + SUM(CASE WHEN 計14回数 IS NULL THEN 0 ELSE 計14回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計15回数 IS NULL THEN 0 ELSE 計15回数 END) + SUM(CASE WHEN 計16回数 IS NULL THEN 0 ELSE 計16回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計17回数 IS NULL THEN 0 ELSE 計17回数 END) + SUM(CASE WHEN 計18回数 IS NULL THEN 0 ELSE 計18回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計19回数 IS NULL THEN 0 ELSE 計19回数 END) + SUM(CASE WHEN 計20回数 IS NULL THEN 0 ELSE 計20回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計21回数 IS NULL THEN 0 ELSE 計21回数 END) AS Rその他件数, "	
	agstrSql = agstrSql & "SUM(CASE WHEN 計1金額 IS NULL THEN 0 ELSE 計1金額 END) + SUM(CASE WHEN 計2金額 IS NULL THEN 0 ELSE 計2金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計3金額 IS NULL THEN 0 ELSE 計3金額 END) + SUM(CASE WHEN 計4金額 IS NULL THEN 0 ELSE 計4金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計5金額 IS NULL THEN 0 ELSE 計5金額 END) + SUM(CASE WHEN 計6金額 IS NULL THEN 0 ELSE 計6金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計7金額 IS NULL THEN 0 ELSE 計7金額 END) + SUM(CASE WHEN 計8金額 IS NULL THEN 0 ELSE 計8金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計9金額 IS NULL THEN 0 ELSE 計9金額 END) + SUM(CASE WHEN 計10金額 IS NULL THEN 0 ELSE 計10金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計11金額 IS NULL THEN 0 ELSE 計11金額 END) + SUM(CASE WHEN 計12金額 IS NULL THEN 0 ELSE 計12金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計13金額 IS NULL THEN 0 ELSE 計13金額 END) + SUM(CASE WHEN 計14金額 IS NULL THEN 0 ELSE 計14金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計15金額 IS NULL THEN 0 ELSE 計15金額 END) + SUM(CASE WHEN 計16金額 IS NULL THEN 0 ELSE 計16金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計17金額 IS NULL THEN 0 ELSE 計17金額 END) + SUM(CASE WHEN 計18金額 IS NULL THEN 0 ELSE 計18金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計19金額 IS NULL THEN 0 ELSE 計19金額 END) + SUM(CASE WHEN 計20金額 IS NULL THEN 0 ELSE 計20金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計21金額 IS NULL THEN 0 ELSE 計21金額 END) AS Rその他金額, "	     
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".端数値引件数) AS R端数値引件数," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".端数値引金額) AS R端数値引金額 " 
				
				
	agstrSql = agstrSql & "FROM " & apstrUriageF & " " 
	agstrSql = agstrSql & "LEFT JOIN " & apstrUriageMF & " "
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD = " & apstrUriageMF & ".企業CD "  
	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD = " & apstrUriageMF & ".店舗CD " 
	agstrSql = agstrSql & "AND " & apstrUriageF & ".売上日 = " & apstrUriageMF & ".売上日 " 

	agstrSql = agstrSql & "INNER JOIN " & xTenpoMSQL
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=M_店舗.企業CD " 
	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=M_店舗.店舗CD " 

	agstrSql = agstrSql & "WHERE " & apstrUriageF & ".企業CD=" & aplngSelKigyoCd & " " 
	agstrSql = agstrSql & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrUriageF & ".店舗CD),4)) "
	agstrSql = agstrSql & "IN (" & agstrMeisaiData & ") " 

	agstrSql = agstrSql & "" & apstrWhereDateRU & " " 
	agstrSql = agstrSql & "GROUP BY " & apstrUriageF & ".企業CD," & apstrUriageF & ".店舗CD,M_店舗.店舗名称) " 
	agstrSql = agstrSql & "AS WA_R売上F " 
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=WA_R売上F.企業CD " 
	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=WA_R売上F.店舗CD "

	'売上予算ファイル
    agstrSql = agstrSql & "LEFT JOIN " 
    agstrSql = agstrSql & "(SELECT " & apstrYosanF & ".企業CD," 
    agstrSql = agstrSql & "" & apstrYosanF & ".店舗CD," 
    agstrSql = agstrSql & "SUM(case when " & apstrYosanF & ".値引金額 is null then 0 else " & apstrYosanF & ".値引金額 end) AS R値引予算," 
    agstrSql = agstrSql & "SUM(case when " & apstrYosanF & ".金額 is null then 0 else " & apstrYosanF & ".金額 end) AS R売上予算 " 
    agstrSql = agstrSql & "FROM " & apstrYosanF & " " 

	agstrSql = agstrSql & "WHERE " & apstrYosanF & ".企業CD=" & aplngSelKigyoCd & " " 
	agstrSql = agstrSql & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrYosanF & ".店舗CD),4)) "
	agstrSql = agstrSql & "IN (" & agstrMeisaiData & ") " 

    agstrSql = agstrSql & "" & apstrWhereDateRY & " " 
    agstrSql = agstrSql & "GROUP BY " & apstrYosanF & ".企業CD," & apstrYosanF & ".店舗CD) " 
    agstrSql = agstrSql & "AS WA_R売上予算F " 
    agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=WA_R売上予算F.企業CD " 
    agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=WA_R売上予算F.店舗CD "
	
	'月別売上予算ファイル
    agstrSql = agstrSql & "LEFT JOIN " 
    agstrSql = agstrSql & "(SELECT " & apstrYosanGF & ".企業CD," 
    agstrSql = agstrSql & "" & apstrYosanGF & ".店舗CD," 
    agstrSql = agstrSql & "(case when " & apstrYosanGF & ".値引金額 = 0 then 0 else round(" & apstrYosanGF & ".値引金額 / " & xNissu & ",0) end)  AS GR値引予算, " 
    agstrSql = agstrSql & "(case when " & apstrYosanGF & ".金額 = 0 then 0 else round(" & apstrYosanGF & ".金額 / " & xNissu & ",0) end)  AS GR売上予算 " 
    agstrSql = agstrSql & "FROM " & apstrYosanGF & " " 

	agstrSql = agstrSql & "WHERE " & apstrYosanGF & ".企業CD=" & aplngSelKigyoCd & " " 
	agstrSql = agstrSql & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrYosanGF & ".店舗CD),4)) "
	agstrSql = agstrSql & "IN (" & agstrMeisaiData & ") " 

	agstrSql = agstrSql & " AND A_月別売上予算F.売上年月 = CONVERT(VARCHAR,'" & agintYearF & "') + '/' + CONVERT(VARCHAR,'" & agintMonthF & "') "
	agstrSql = agstrSql & ")"
					
    agstrSql = agstrSql & "AS WA_GR売上予算F " 
    agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=WA_GR売上予算F.企業CD " 
    agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=WA_GR売上予算F.店舗CD "
    
    
    '----- 日計 -----
    '売上ファイル
    agstrSql = agstrSql & "left JOIN " 
	agstrSql = agstrSql & "(SELECT " & apstrUriageF & ".企業CD," 
	agstrSql = agstrSql & "" & apstrUriageF & ".店舗CD,"
								
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".総売上) AS 総売上," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".消費税) AS 消費税," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".値引金額) AS 値引金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".純売上) AS 純売上," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".現金売上件数) AS 現金売上件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".現金売上金額) AS 現金売上金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸﾚｼﾞｯﾄ売上件数) AS ｸﾚｼﾞｯﾄ売上件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸﾚｼﾞｯﾄ売上金額) AS ｸﾚｼﾞｯﾄ売上金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".金券売上件数) AS 金券売上件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".金券売上金額) AS 金券売上金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭あり件数) AS ｸｰﾎﾟﾝ売上釣銭あり件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭あり金額) AS ｸｰﾎﾟﾝ売上釣銭あり金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭なし件数) AS ｸｰﾎﾟﾝ売上釣銭なし件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭なし金額) AS ｸｰﾎﾟﾝ売上釣銭なし金額,"
	agstrSql = agstrSql & "(CASE WHEN " & apintHasuuKbn & " = 1 " 
	agstrSql = agstrSql & "THEN SUM([純売上]+[消費税]-[現金売上金額]-[ｸﾚｼﾞｯﾄ売上金額]-[金券売上金額]-[ｸｰﾎﾟﾝ売上釣銭あり金額] "
	agstrSql = agstrSql & " -[ｸｰﾎﾟﾝ売上釣銭なし金額]-[掛売売上金額]-[端数値引金額]) " 
	agstrSql = agstrSql & "ELSE SUM([純売上]+[消費税]-[現金売上金額]-[ｸﾚｼﾞｯﾄ売上金額]-[金券売上金額]-[ｸｰﾎﾟﾝ売上釣銭あり金額] "
	agstrSql = agstrSql & " -[ｸｰﾎﾟﾝ売上釣銭なし金額]-[掛売売上金額]) END) AS ｸｰﾎﾟﾝ差額金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".掛売売上件数) AS 掛売売上件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".掛売売上金額) AS 掛売売上金額,"
	agstrSql = agstrSql & "SUM(CASE WHEN 計1回数 IS NULL THEN 0 ELSE 計1回数 END) + SUM(CASE WHEN 計2回数 IS NULL THEN 0 ELSE 計2回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計3回数 IS NULL THEN 0 ELSE 計3回数 END) + SUM(CASE WHEN 計4回数 IS NULL THEN 0 ELSE 計4回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計5回数 IS NULL THEN 0 ELSE 計5回数 END) + SUM(CASE WHEN 計6回数 IS NULL THEN 0 ELSE 計6回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計7回数 IS NULL THEN 0 ELSE 計7回数 END) + SUM(CASE WHEN 計8回数 IS NULL THEN 0 ELSE 計8回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計9回数 IS NULL THEN 0 ELSE 計9回数 END) + SUM(CASE WHEN 計10回数 IS NULL THEN 0 ELSE 計10回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計11回数 IS NULL THEN 0 ELSE 計11回数 END) + SUM(CASE WHEN 計12回数 IS NULL THEN 0 ELSE 計12回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計13回数 IS NULL THEN 0 ELSE 計13回数 END) + SUM(CASE WHEN 計14回数 IS NULL THEN 0 ELSE 計14回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計15回数 IS NULL THEN 0 ELSE 計15回数 END) + SUM(CASE WHEN 計16回数 IS NULL THEN 0 ELSE 計16回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計17回数 IS NULL THEN 0 ELSE 計17回数 END) + SUM(CASE WHEN 計18回数 IS NULL THEN 0 ELSE 計18回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計19回数 IS NULL THEN 0 ELSE 計19回数 END) + SUM(CASE WHEN 計20回数 IS NULL THEN 0 ELSE 計20回数 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計21回数 IS NULL THEN 0 ELSE 計21回数 END) AS その他件数, "	
	agstrSql = agstrSql & "SUM(CASE WHEN 計1金額 IS NULL THEN 0 ELSE 計1金額 END) + SUM(CASE WHEN 計2金額 IS NULL THEN 0 ELSE 計2金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計3金額 IS NULL THEN 0 ELSE 計3金額 END) + SUM(CASE WHEN 計4金額 IS NULL THEN 0 ELSE 計4金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計5金額 IS NULL THEN 0 ELSE 計5金額 END) + SUM(CASE WHEN 計6金額 IS NULL THEN 0 ELSE 計6金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計7金額 IS NULL THEN 0 ELSE 計7金額 END) + SUM(CASE WHEN 計8金額 IS NULL THEN 0 ELSE 計8金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計9金額 IS NULL THEN 0 ELSE 計9金額 END) + SUM(CASE WHEN 計10金額 IS NULL THEN 0 ELSE 計10金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計11金額 IS NULL THEN 0 ELSE 計11金額 END) + SUM(CASE WHEN 計12金額 IS NULL THEN 0 ELSE 計12金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計13金額 IS NULL THEN 0 ELSE 計13金額 END) + SUM(CASE WHEN 計14金額 IS NULL THEN 0 ELSE 計14金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計15金額 IS NULL THEN 0 ELSE 計15金額 END) + SUM(CASE WHEN 計16金額 IS NULL THEN 0 ELSE 計16金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計17金額 IS NULL THEN 0 ELSE 計17金額 END) + SUM(CASE WHEN 計18金額 IS NULL THEN 0 ELSE 計18金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計19金額 IS NULL THEN 0 ELSE 計19金額 END) + SUM(CASE WHEN 計20金額 IS NULL THEN 0 ELSE 計20金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計21金額 IS NULL THEN 0 ELSE 計21金額 END) AS その他金額, "	
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".端数値引件数) AS 端数値引件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".端数値引金額) AS 端数値引金額 " 
	
	agstrSql = agstrSql & "FROM " & apstrUriageF & " " 
	agstrSql = agstrSql & "LEFT JOIN " & apstrUriageMF & " " 
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD = " & apstrUriageMF & ".企業CD " 
	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD = " & apstrUriageMF & ".店舗CD " 
	agstrSql = agstrSql & "AND " & apstrUriageF & ".売上日 = " & apstrUriageMF & ".売上日 " 

	agstrSql = agstrSql & "INNER JOIN " & xTenpoMSQL
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=M_店舗.企業CD " 
	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=M_店舗.店舗CD "
		
	agstrSql = agstrSql & "WHERE " & apstrUriageF & ".企業CD=" & aplngSelKigyoCd & " " 
	agstrSql = agstrSql & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrUriageF & ".店舗CD),4)) "
	agstrSql = agstrSql & "IN (" & agstrMeisaiData & ") " 

	agstrSql = agstrSql & apstrWhereDateU & " " 
	agstrSql = agstrSql & "GROUP BY " & apstrUriageF & ".企業CD," & apstrUriageF & ".店舗CD "

	agstrSql = agstrSql & ")"
				
	agstrSql = agstrSql & "AS WA_売上F " 
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=WA_売上F.企業CD " 
	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=WA_売上F.店舗CD "
    



	'----- 前年実績 -----
    agstrSql = agstrSql & "LEFT JOIN " 
    agstrSql = agstrSql & "(SELECT " & apstrUriageF & ".企業CD," 
    agstrSql = agstrSql & "" & apstrUriageF & ".店舗CD," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".値引金額) AS Z値引金額," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".純売上) AS Z純売上," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".現金売上金額) AS Z現金売上金額," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸﾚｼﾞｯﾄ売上金額) AS Zｸﾚｼﾞｯﾄ売上金額," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".金券売上金額) AS Z金券売上金額," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭あり金額) AS Zｸｰﾎﾟﾝ売上釣銭あり金額," 
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭なし金額) AS Zｸｰﾎﾟﾝ売上釣銭なし金額,"
 	agstrSql = agstrSql & "(CASE WHEN " & apintHasuuKbn & " = 1 " 
	agstrSql = agstrSql & "THEN SUM([純売上]+[消費税]-[現金売上金額]-[ｸﾚｼﾞｯﾄ売上金額]-[金券売上金額]-[ｸｰﾎﾟﾝ売上釣銭あり金額] "
	agstrSql = agstrSql & " -[ｸｰﾎﾟﾝ売上釣銭なし金額]-[掛売売上金額]-[端数値引金額]) " 
	agstrSql = agstrSql & "ELSE SUM([純売上]+[消費税]-[現金売上金額]-[ｸﾚｼﾞｯﾄ売上金額]-[金券売上金額]-[ｸｰﾎﾟﾝ売上釣銭あり金額] "
	agstrSql = agstrSql & " -[ｸｰﾎﾟﾝ売上釣銭なし金額]-[掛売売上金額]) END) AS Zｸｰﾎﾟﾝ差額金額,"      
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".掛売売上金額) AS Z掛売売上金額," 
	agstrSql = agstrSql & "SUM(CASE WHEN 計1金額 IS NULL THEN 0 ELSE 計1金額 END) + SUM(CASE WHEN 計2金額 IS NULL THEN 0 ELSE 計2金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計3金額 IS NULL THEN 0 ELSE 計3金額 END) + SUM(CASE WHEN 計4金額 IS NULL THEN 0 ELSE 計4金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計5金額 IS NULL THEN 0 ELSE 計5金額 END) + SUM(CASE WHEN 計6金額 IS NULL THEN 0 ELSE 計6金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計7金額 IS NULL THEN 0 ELSE 計7金額 END) + SUM(CASE WHEN 計8金額 IS NULL THEN 0 ELSE 計8金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計9金額 IS NULL THEN 0 ELSE 計9金額 END) + SUM(CASE WHEN 計10金額 IS NULL THEN 0 ELSE 計10金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計11金額 IS NULL THEN 0 ELSE 計11金額 END) + SUM(CASE WHEN 計12金額 IS NULL THEN 0 ELSE 計12金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計13金額 IS NULL THEN 0 ELSE 計13金額 END) + SUM(CASE WHEN 計14金額 IS NULL THEN 0 ELSE 計14金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計15金額 IS NULL THEN 0 ELSE 計15金額 END) + SUM(CASE WHEN 計16金額 IS NULL THEN 0 ELSE 計16金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計17金額 IS NULL THEN 0 ELSE 計17金額 END) + SUM(CASE WHEN 計18金額 IS NULL THEN 0 ELSE 計18金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計19金額 IS NULL THEN 0 ELSE 計19金額 END) + SUM(CASE WHEN 計20金額 IS NULL THEN 0 ELSE 計20金額 END) "
	agstrSql = agstrSql & "+ SUM(CASE WHEN 計21金額 IS NULL THEN 0 ELSE 計21金額 END) AS Zその他金額, "
	
    agstrSql = agstrSql & "SUM(" & apstrUriageF & ".端数値引金額) AS Z端数値引金額 " 
								
	agstrSql = agstrSql & "FROM " & apstrUriageF & " " 
	agstrSql = agstrSql & "LEFT JOIN " & apstrUriageMF & " "
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD = " & apstrUriageMF & ".企業CD "  
	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD = " & apstrUriageMF & ".店舗CD " 

		agstrSql = agstrSql & "AND " & apstrUriageF & ".売上日 = " & apstrUriageMF & ".売上日 " 

	if agintJyoken = 3 then
		agstrSql = agstrSql & "INNER JOIN " & xTenpoMSQL
		agstrSql = agstrSql & "ON A_日別売上F.企業CD=M_店舗.企業CD " 
		agstrSql = agstrSql & "AND A_日別売上F.店舗CD=M_店舗.店舗CD " 
	end if			

	agstrSql = agstrSql & "WHERE " & apstrUriageF & ".企業CD=" & aplngSelKigyoCd & " " 
	agstrSql = agstrSql & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrUriageF & ".店舗CD),4)) "
	agstrSql = agstrSql & "IN (" & agstrMeisaiData & ") " 

	agstrSql = agstrSql & "" & apstrWhereDateZU & " " 
	agstrSql = agstrSql & "GROUP BY " & apstrUriageF & ".企業CD," & apstrUriageF & ".店舗CD) " 
	agstrSql = agstrSql & "AS WZ_R売上F " 
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=WZ_R売上F.企業CD " 
	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=WZ_R売上F.店舗CD "
	
	agstrSql = agstrSql & ") WK_TBL "
	'帳票表示用名称
	agstrSql = agstrSql & xstrJoinSql



'	'◇ 昇順 ◇
'	agstrSql = agstrSql & " ORDER BY 店舗CD"


	xCnt=0
'	objConn.commandtimeout = 120
'	Server.ScriptTimeout = 120
	objConn.EXECUTE agstrSql,xCnt

	if err<>0 then
		Call csOutputLogTxt(Err.Number, "afMakeSQL: " & Err.Description & ": " & agstrSql, "Error", Session("PROCID"))
		call asErrorHTML(99)
		'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
		call cfCloseDatabase
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆


'WA_営業日報_G
    agstrSqlG = "INSERT INTO SVA_営業日報_UGJK " 
	agstrSqlG = agstrSqlG & "(SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,対象日,FC企業CD,FC企業名称, " 
	agstrSqlG = agstrSqlG & " 印字区分,ｸﾞﾙｰﾌﾟ別内訳出力ﾌﾗｸﾞ,"
	agstrSqlG = agstrSqlG & " ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ｸﾞﾙｰﾌﾟ売上金額,ｸﾞﾙｰﾌﾟ構成比 " 
	agstrSqlG = agstrSqlG & ") " 

	agstrSqlG = agstrSqlG & " SELECT SVA_営業日報_UGJK.SESSIONID,SVA_営業日報_UGJK.作成日時,SVA_営業日報_UGJK.企業CD,"
	agstrSqlG = agstrSqlG & " SVA_営業日報_UGJK.企業CDL,SVA_営業日報_UGJK.企業名称L,"
	agstrSqlG = agstrSqlG & " SVA_営業日報_UGJK.店舗CD,SVA_営業日報_UGJK.店舗名称,"
	agstrSqlG = agstrSqlG & " SVA_営業日報_UGJK.対象日,SVA_営業日報_UGJK.FC企業CD,SVA_営業日報_UGJK.FC企業名称,"
	agstrSqlG = agstrSqlG & " 2 AS 印字区分,1 AS ｸﾞﾙｰﾌﾟ別内訳出力ﾌﾗｸﾞ,"
	agstrSqlG = agstrSqlG & " WK_G.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,WK_G.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,WK_G.売上金額,WK_G.構成比 "
	
	agstrSqlG = agstrSqlG & " FROM "
	agstrSqlG = agstrSqlG & " (SELECT SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,対象日,FC企業CD,FC企業名称 "
	agstrSqlG = agstrSqlG & " FROM SVA_営業日報_UGJK "
	agstrSqlG = agstrSqlG & " WHERE SESSIONID = '" & SESSION.SessionID & "' "
	agstrSqlG = agstrSqlG & " AND 作成日時 = '" & pNow & "' "
	agstrSqlG = agstrSqlG & " GROUP BY SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,対象日,FC企業CD,FC企業名称 "
	agstrSqlG = agstrSqlG & " ) SVA_営業日報_UGJK "
	agstrSqlG = agstrSqlG & " LEFT JOIN "
	agstrSqlG = agstrSqlG & "(SELECT DISTINCT " & aplngSelKigyoCd & " AS 企業CD,"
	agstrSqlG = agstrSqlG & "" & apstrUriageMenuF & ".店舗CD,"
    
    'M_店舗より抽出
    agstrSqlG = agstrSqlG & "M_店舗.店舗名称,"

    agstrSqlG = agstrSqlG & "WA_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, "
    agstrSqlG = agstrSqlG & "WA_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, "
    agstrSqlG = agstrSqlG & "WA_日別ﾒﾆｭｰF.売上金額, "
    agstrSqlG = agstrSqlG & "round((WA_日別ﾒﾆｭｰF.売上金額 / WG_日別ﾒﾆｭｰF.総売上金額) * 100,2) AS 構成比 "    
 	agstrSqlG = agstrSqlG & "FROM " & apstrUriageMenuF & " " 
	agstrSqlG = agstrSqlG & "INNER JOIN " & xTenpoMSQL
	agstrSqlG = agstrSqlG & "ON " & apstrUriageMenuF & ".企業CD=M_店舗.企業CD " 
	agstrSqlG = agstrSqlG & "AND " & apstrUriageMenuF & ".店舗CD=M_店舗.店舗CD "
				
    
    'A_日別ﾒﾆｭｰF(ﾒﾆｭｰｸﾞﾙｰﾌﾟごと)
    agstrSqlG = agstrSqlG & "INNER JOIN " 
	agstrSqlG = agstrSqlG & "(SELECT " & apstrUriageMenuF & ".企業CD," 
	agstrSqlG = agstrSqlG & "" & apstrUriageMenuF & ".店舗CD,"
	agstrSqlG = agstrSqlG & "ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"  		
	agstrSqlG = agstrSqlG & "ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,"  		
	agstrSqlG = agstrSqlG & "SUM(" & apstrUriageMenuF & ".売価金額) AS 売上金額 " 
	agstrSqlG = agstrSqlG & "FROM " & apstrUriageMenuF & " " 

	agstrSqlG = agstrSqlG & "INNER JOIN " & xTenpoMSQL
	agstrSqlG = agstrSqlG & "ON " & apstrUriageMenuF & ".企業CD=M_店舗.企業CD " 
	agstrSqlG = agstrSqlG & "AND " & apstrUriageMenuF & ".店舗CD=M_店舗.店舗CD "
		
	agstrSqlG = agstrSqlG & "WHERE " & apstrUriageMenuF & ".企業CD=" & aplngSelKigyoCd & " " 
	agstrSqlG = agstrSqlG & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrUriageMenuF & ".店舗CD),4)) "
	agstrSqlG = agstrSqlG & "IN (" & agstrMeisaiData & ") " 
	agstrSqlG = agstrSqlG & apstrWhereDateUMenu & " " 
	agstrSqlG = agstrSqlG & "GROUP BY " & apstrUriageMenuF & ".企業CD," & apstrUriageMenuF & ".店舗CD," & apstrUriageMenuF & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & apstrUriageMenuF & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "

	agstrSqlG = agstrSqlG & ")"
 
 	agstrSqlG = agstrSqlG & "AS WA_日別ﾒﾆｭｰF " 
	agstrSqlG = agstrSqlG & "ON " & apstrUriageMenuF & ".企業CD=WA_日別ﾒﾆｭｰF.企業CD " 
	agstrSqlG = agstrSqlG & "AND " & apstrUriageMenuF & ".店舗CD=WA_日別ﾒﾆｭｰF.店舗CD "

    'A_日別ﾒﾆｭｰF(合計)
    agstrSqlG = agstrSqlG & "INNER JOIN " 
	agstrSqlG = agstrSqlG & "(SELECT " & apstrUriageMenuF & ".企業CD," 
	agstrSqlG = agstrSqlG & "" & apstrUriageMenuF & ".店舗CD,"
	agstrSqlG = agstrSqlG & "SUM(" & apstrUriageMenuF & ".売価金額) AS 総売上金額 " 
	agstrSqlG = agstrSqlG & "FROM " & apstrUriageMenuF & " " 

	agstrSqlG = agstrSqlG & "INNER JOIN " & xTenpoMSQL
	agstrSqlG = agstrSqlG & "ON " & apstrUriageMenuF & ".企業CD=M_店舗.企業CD " 
	agstrSqlG = agstrSqlG & "AND " & apstrUriageMenuF & ".店舗CD=M_店舗.店舗CD "
		
	agstrSqlG = agstrSqlG & "WHERE " & apstrUriageMenuF & ".企業CD=" & aplngSelKigyoCd & " " 
	agstrSqlG = agstrSqlG & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrUriageMenuF & ".店舗CD),4)) "
	agstrSqlG = agstrSqlG & "IN (" & agstrMeisaiData & ") " 
	agstrSqlG = agstrSqlG & apstrWhereDateUMenu & " " 
	agstrSqlG = agstrSqlG & "GROUP BY " & apstrUriageMenuF & ".企業CD," & apstrUriageMenuF & ".店舗CD "
	agstrSqlG = agstrSqlG & ")"
 
 	agstrSqlG = agstrSqlG & "AS WG_日別ﾒﾆｭｰF " 
	agstrSqlG = agstrSqlG & "ON " & apstrUriageMenuF & ".企業CD=WG_日別ﾒﾆｭｰF.企業CD " 
	agstrSqlG = agstrSqlG & "AND " & apstrUriageMenuF & ".店舗CD=WG_日別ﾒﾆｭｰF.店舗CD "
	agstrSqlG = agstrSqlG & ") WK_G "
	
	agstrSqlG = agstrSqlG & " ON SVA_営業日報_UGJK.企業CD = WK_G.企業CD "
	agstrSqlG = agstrSqlG & " AND SVA_営業日報_UGJK.店舗CD = WK_G.店舗CD "
	agstrSqlG = agstrSqlG & " WHERE WK_G.店舗CD IS NOT NULL "
 
	'◇ 昇順 ◇
	'agstrSqlG = agstrSqlG & "ORDER BY " & apstrUriageMenuF & ".店舗CD "
				
	objConn.execute agstrSqlG

	if err<>0 then
		Call csOutputLogTxt(Err.Number, "afMakeSQL: " & Err.Description & ": " & agstrSqlG, "Error", Session("PROCID"))
		call asErrorHTML(99)
		exit Function
	end if


	'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(2)
	'☆☆☆　Satus表示　☆☆☆☆
	
	
'WA_営業日報_J 下準備
Dim xSql
Dim xResult
Dim xResult2
Dim xJikantaiTbl()
Dim xGyotaiTbl()
Dim xJiCnt
Dim xGyotaiCnt
Dim xDataCnt
Dim xDataCnt2
Dim jiTenpoCD
Dim xJiTenpoMSQL			'絞込み店舗マスタSQL
Dim xIntJikankubun
Dim xIndex

	xSql = " select 業態CD,店舗CD from M_店舗 where 企業CD=" & aplngSelKigyoCd & " " 	
	xSql = xSql & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) "
	xSql = xSql & "IN (" & agstrMeisaiData & ") " 

	xResult = cfMkArraySearchData(xSql,xDataCnt,xGyotaiTbl,false)		
	select case xResult
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(Err.Number, "afMakeSQL: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))	
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		call asErrorHTML(0)
		exit function
		
	case SQL_SUCCESS
		if isNull(xGyotaiTbl(0,0)) then
			erase xGyotaiTbl
			xDataCnt=0
		end if
	end select

	if xDataCnt <> 0 then

		xIndex = round(ubound(xGyotaiTbl,2)/2,0)	'プログレスバー設定用
		
		for xGyotaiCnt = 0 to ubound(xGyotaiTbl,2)

			aplngGyotaiCd = xGyotaiTbl(0,xGyotaiCnt)

			xJiTenpoMSQL = " (SELECT * FROM M_店舗 WHERE 企業CD=" & aplngSelKigyoCd & ""
			xJiTenpoMSQL = xJiTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & xGyotaiTbl(1,xGyotaiCnt) & ")"
			xJiTenpoMSQL = xJiTenpoMSQL & ") M_店舗 "

			'業態別時間帯取得
			xSql = " SELECT 出力順,M_時間帯業態.開始時間,M_時間帯業態.開始分,M_時間帯業態.終了時間,M_時間帯業態.終了分,M_時間帯業態.時間帯名称,出力時間区分 "
			xSql = xSql & " FROM M_売上業態基本 LEFT JOIN M_時間帯業態"
			xSql = xSql & " ON M_売上業態基本.企業CD=M_時間帯業態.企業CD"
			xSql = xSql & " AND M_売上業態基本.業態CD=M_時間帯業態.業態CD"
			xSql = xSql & " WHERE M_売上業態基本.企業CD=" & aplngSelKigyoCd
			xSql = xSql & "   AND M_売上業態基本.業態CD=" & aplngGyotaiCd
			xSql = xSql & " ORDER BY 出力順"
			
			erase xJikantaiTbl
			
			xResult2 = cfMkArraySearchData(xSql,xDataCnt2,xJikantaiTbl,false)		
			select case xResult2
			case SQL_NG
			'Dbエラー時処理
				Call csOutputLogTxt(Err.Number, "afMakeSQL: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))	
				call asErrorHTML(99)
				exit function
			case SQL_DATA_NONE
			
				'M_売上業態基本に出力時間区分が無い場合、M_売上基本の出力時間区分を使う
				xIntJikankubun = apintJikanKbn	
				
				'企業別時間帯取得
				xSql = " SELECT 出力順,開始時間,開始分,終了時間,終了分,時間帯名称 "
				xSql = xSql & " FROM M_時間帯 WHERE 企業CD=" & aplngSelKigyoCd
				xSql = xSql & " ORDER BY 出力順"
				xResult2 = cfMkArraySearchData(xSql,xDataCnt2,xJikantaiTbl,false)		
				select case xResult2
				case SQL_NG
				'Dbエラー時処理
					Call csOutputLogTxt(Err.Number, "afMakeSQL: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))	
					call asErrorHTML(99)
					exit function
				end select
				
				
			case SQL_SUCCESS
				if isNull(xJikantaiTbl(0,0)) then
					erase xJikantaiTbl
					xDataCnt2=0
				end if
				
				xIntJikankubun = CINT(xJikantaiTbl(6,0))
				
			end select
			
			
		'WA_営業日報_J

			if xDataCnt2 <> 0 then

				for xJiCnt = 0 to ubound(xJikantaiTbl,2)

					agstrSqlJ = "INSERT INTO SVA_営業日報_UGJK " 
					agstrSqlJ = agstrSqlJ & "(SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,対象日,FC企業CD,FC企業名称, " 
					agstrSqlJ = agstrSqlJ & " 印字区分,時間帯別内訳出力ﾌﾗｸﾞ,"
					agstrSqlJ = agstrSqlJ & " 時間帯出力順,時間帯名称,時間帯売上金額,時間帯売上構成比,時間帯客数,時間帯客数構成比,時間帯客単価,時間帯組数,時間帯組数構成比,時間帯組単価 " 
					agstrSqlJ = agstrSqlJ & ") " 

					agstrSqlJ = agstrSqlJ & " SELECT SVA_営業日報_UGJK.SESSIONID,SVA_営業日報_UGJK.作成日時,SVA_営業日報_UGJK.企業CD,"
					agstrSqlJ = agstrSqlJ & " SVA_営業日報_UGJK.企業CDL,SVA_営業日報_UGJK.企業名称L,"
					agstrSqlJ = agstrSqlJ & " SVA_営業日報_UGJK.店舗CD,SVA_営業日報_UGJK.店舗名称,"
					agstrSqlJ = agstrSqlJ & " SVA_営業日報_UGJK.対象日,SVA_営業日報_UGJK.FC企業CD,SVA_営業日報_UGJK.FC企業名称,"
					agstrSqlJ = agstrSqlJ & " 3 AS 印字区分,1 AS 時間帯別内訳出力ﾌﾗｸﾞ,"
					agstrSqlJ = agstrSqlJ & " WK_J.出力順,WK_J.時間帯名称,WK_J.売上金額,WK_J.売上構成比,WK_J.客数,WK_J.客数構成比,WK_J.客単価,"
					agstrSqlJ = agstrSqlJ & " WK_J.組数,WK_J.組数構成比,WK_J.組単価 "
					
					agstrSqlJ = agstrSqlJ & " FROM "
					agstrSqlJ = agstrSqlJ & " (SELECT SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,対象日,FC企業CD,FC企業名称 "
					agstrSqlJ = agstrSqlJ & " FROM SVA_営業日報_UGJK "
					agstrSqlJ = agstrSqlJ & " WHERE SESSIONID = '" & SESSION.SessionID & "' "
					agstrSqlJ = agstrSqlJ & " AND 作成日時 = '" & pNow & "' "
					agstrSqlJ = agstrSqlJ & " GROUP BY SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,対象日,FC企業CD,FC企業名称 "
					agstrSqlJ = agstrSqlJ & " ) SVA_営業日報_UGJK "
					
					agstrSqlJ = agstrSqlJ & " LEFT JOIN "
					agstrSqlJ = agstrSqlJ & "(SELECT DISTINCT '" & SESSION.SessionID & "' AS SESSIONID,'" & pNow & "' AS 作成日時," 
					agstrSqlJ = agstrSqlJ & "" & aplngSelKigyoCd & " AS 企業CD,"
					agstrSqlJ = agstrSqlJ & "" & apstrUriageJikanF & ".店舗CD,"

					agstrSqlJ = agstrSqlJ & "" & xJikantaiTbl(0,xJiCnt) & " AS 出力順,"
					agstrSqlJ = agstrSqlJ & "'" & xJikantaiTbl(5,xJiCnt) & "' AS 時間帯名称,"

					if xIntJikankubun = 0 then
						agstrSqlJ = agstrSqlJ & "WJ_日別時間F.S金額計 AS 売上金額, "
						agstrSqlJ = agstrSqlJ & "case when WG_日別時間F.S金額計=0 then 0 else round((WJ_日別時間F.S金額計 / WG_日別時間F.S金額計) * 100,2) end AS 売上構成比, "    
						agstrSqlJ = agstrSqlJ & "WJ_日別時間F.S客数計 AS 客数, "
						agstrSqlJ = agstrSqlJ & "case when WG_日別時間F.S客数計=0 then 0 else round((WJ_日別時間F.S客数計 / WG_日別時間F.S客数計) * 100,2) end AS 客数構成比, "    
						agstrSqlJ = agstrSqlJ & "case when WJ_日別時間F.S客数計=0 then 0 else round((WJ_日別時間F.S金額計 / WJ_日別時間F.S客数計),0) end AS 客単価, "    
						agstrSqlJ = agstrSqlJ & "WJ_日別時間F.S組数計 AS 組数, "
						agstrSqlJ = agstrSqlJ & "case when WG_日別時間F.S組数計=0 then 0 else round((WJ_日別時間F.S組数計 / WG_日別時間F.S組数計) * 100,2) end AS 組数構成比, "    
						agstrSqlJ = agstrSqlJ & "case when WJ_日別時間F.S組数計=0 then 0 else round((WJ_日別時間F.S金額計 / WJ_日別時間F.S組数計),0) end AS 組単価 "   					
					else
						agstrSqlJ = agstrSqlJ & "WJ_日別時間F.O金額計 AS 売上金額, "
						agstrSqlJ = agstrSqlJ & "case when WG_日別時間F.O金額計=0 then 0 else round((WJ_日別時間F.O金額計 / WG_日別時間F.O金額計) * 100,2) end AS 売上構成比, "    
						agstrSqlJ = agstrSqlJ & "WJ_日別時間F.O客数計 AS 客数, "
						agstrSqlJ = agstrSqlJ & "case when WG_日別時間F.O客数計=0 then 0 else round((WJ_日別時間F.O客数計 / WG_日別時間F.O客数計) * 100,2) end AS 客数構成比, "    
						agstrSqlJ = agstrSqlJ & "case when WJ_日別時間F.O客数計=0 then 0 else round((WJ_日別時間F.O金額計 / WJ_日別時間F.O客数計),0) end AS 客単価, "    
						agstrSqlJ = agstrSqlJ & "WJ_日別時間F.O組数計 AS 組数, "
						agstrSqlJ = agstrSqlJ & "case when WG_日別時間F.O組数計=0 then 0 else round((WJ_日別時間F.O組数計 / WG_日別時間F.O組数計) * 100,2) end AS 組数構成比, "    
						agstrSqlJ = agstrSqlJ & "case when WJ_日別時間F.O組数計=0 then 0 else round((WJ_日別時間F.O金額計 / WJ_日別時間F.O組数計),0) end AS 組単価 "     
					end if


					agstrSqlJ = agstrSqlJ & "FROM " & apstrUriageJikanF & " " 

'					agstrSqlJ = agstrSqlJ & "INNER JOIN " & xTenpoMSQL
					agstrSqlJ = agstrSqlJ & "INNER JOIN " & xJiTenpoMSQL
					agstrSqlJ = agstrSqlJ & "ON " & apstrUriageJikanF & ".企業CD=M_店舗.企業CD " 
					agstrSqlJ = agstrSqlJ & "AND " & apstrUriageJikanF & ".店舗CD=M_店舗.店舗CD "
								
			    
					'A_日別時間売上F(時間帯ごと)
					agstrSqlJ = agstrSqlJ & "INNER JOIN " 
					agstrSqlJ = agstrSqlJ & "(SELECT " & apstrUriageJikanF & ".企業CD," 
					agstrSqlJ = agstrSqlJ & "" & apstrUriageJikanF & ".店舗CD,"
					
					
					agstrSqlJ = agstrSqlJ & "SUM(" & apstrUriageJikanF & ".O組数) AS O組数計, " 
					agstrSqlJ = agstrSqlJ & "SUM(" & apstrUriageJikanF & ".O客数) AS O客数計, " 
					agstrSqlJ = agstrSqlJ & "SUM(" & apstrUriageJikanF & ".O金額) AS O金額計, " 
					agstrSqlJ = agstrSqlJ & "SUM(" & apstrUriageJikanF & ".S組数) AS S組数計, " 
					agstrSqlJ = agstrSqlJ & "SUM(" & apstrUriageJikanF & ".S客数) AS S客数計, " 
					agstrSqlJ = agstrSqlJ & "SUM(" & apstrUriageJikanF & ".S金額) AS S金額計 " 
					agstrSqlJ = agstrSqlJ & "FROM " & apstrUriageJikanF & " " 

'					agstrSqlJ = agstrSqlJ & "INNER JOIN " & xTenpoMSQL
					agstrSqlJ = agstrSqlJ & "INNER JOIN " & xJiTenpoMSQL
					agstrSqlJ = agstrSqlJ & "ON " & apstrUriageJikanF & ".企業CD=M_店舗.企業CD " 
					agstrSqlJ = agstrSqlJ & "AND " & apstrUriageJikanF & ".店舗CD=M_店舗.店舗CD "
						
					agstrSqlJ = agstrSqlJ & "WHERE " & apstrUriageJikanF & ".企業CD=" & aplngSelKigyoCd & " " 
					agstrSqlJ = agstrSqlJ & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrUriageJikanF & ".店舗CD),4)) "
					agstrSqlJ = agstrSqlJ & "IN (" & xGyotaiTbl(1,xGyotaiCnt) & ") " 
					agstrSqlJ = agstrSqlJ & apstrWhereDateJMenu & " "
					
						if RIGHT("00" & xJikantaiTbl(1,xJiCnt),2)>RIGHT("00" & xJikantaiTbl(3,xJiCnt),2) then	'開始時間が終了時間より大きかったら

							agstrSqlJ = agstrSqlJ & " AND (CONVERT(NUMERIC,(RIGHT('00' + CONVERT(VARCHAR," & xJikantaiTbl(1,xJiCnt) & "),2) + RIGHT('00' + CONVERT(VARCHAR," & xJikantaiTbl(2,xJiCnt) & "),2))) <= CONVERT(NUMERIC,(RIGHT('00' + CONVERT(VARCHAR," & apstrUriageJikanF & ".時間),2) + RIGHT('00' + CONVERT(VARCHAR," & apstrUriageJikanF & ".分),2))) "
							agstrSqlJ = agstrSqlJ & " or CONVERT(NUMERIC,(RIGHT('00' + CONVERT(VARCHAR," & xJikantaiTbl(3,xJiCnt) & "),2) + RIGHT('00' + CONVERT(VARCHAR," & xJikantaiTbl(4,xJiCnt) & "),2))) > CONVERT(NUMERIC,(RIGHT('00' + CONVERT(VARCHAR," & apstrUriageJikanF & ".時間),2) + RIGHT('00' + CONVERT(VARCHAR," & apstrUriageJikanF & ".分),2)))) "	 

						else		'終了時間が開始時間より大きかったら
							
							agstrSqlJ = agstrSqlJ & " AND (CONVERT(NUMERIC,(RIGHT('00' + CONVERT(VARCHAR," & xJikantaiTbl(1,xJiCnt) & "),2) + RIGHT('00' + CONVERT(VARCHAR," & xJikantaiTbl(2,xJiCnt) & "),2))) <= CONVERT(NUMERIC,(RIGHT('00' + CONVERT(VARCHAR," & apstrUriageJikanF & ".時間),2) + RIGHT('00' + CONVERT(VARCHAR," & apstrUriageJikanF & ".分),2))) "
							agstrSqlJ = agstrSqlJ & " And CONVERT(NUMERIC,(RIGHT('00' + CONVERT(VARCHAR," & xJikantaiTbl(3,xJiCnt) & "),2) + RIGHT('00' + CONVERT(VARCHAR," & xJikantaiTbl(4,xJiCnt) & "),2))) > CONVERT(NUMERIC,(RIGHT('00' + CONVERT(VARCHAR," & apstrUriageJikanF & ".時間),2) + RIGHT('00' + CONVERT(VARCHAR," & apstrUriageJikanF & ".分),2)))) "	 
							
						end if
						
					agstrSqlJ = agstrSqlJ & "GROUP BY " & apstrUriageJikanF & ".企業CD," & apstrUriageJikanF & ".店舗CD "

					agstrSqlJ = agstrSqlJ & ")"	
			 
			 		agstrSqlJ = agstrSqlJ & "AS WJ_日別時間F " 
					agstrSqlJ = agstrSqlJ & "ON " & apstrUriageJikanF & ".企業CD=WJ_日別時間F.企業CD " 
					agstrSqlJ = agstrSqlJ & "AND " & apstrUriageJikanF & ".店舗CD=WJ_日別時間F.店舗CD "

					'A_日別時間売上F(合計)
					agstrSqlJ = agstrSqlJ & "INNER JOIN " 
					agstrSqlJ = agstrSqlJ & "(SELECT " & apstrUriageJikanF & ".企業CD," 
					agstrSqlJ = agstrSqlJ & "" & apstrUriageJikanF & ".店舗CD,"
					agstrSqlJ = agstrSqlJ & "SUM(" & apstrUriageJikanF & ".O組数) AS O組数計, " 
					agstrSqlJ = agstrSqlJ & "SUM(" & apstrUriageJikanF & ".O客数) AS O客数計, " 
					agstrSqlJ = agstrSqlJ & "SUM(" & apstrUriageJikanF & ".O金額) AS O金額計, " 
					agstrSqlJ = agstrSqlJ & "SUM(" & apstrUriageJikanF & ".S組数) AS S組数計, " 
					agstrSqlJ = agstrSqlJ & "SUM(" & apstrUriageJikanF & ".S客数) AS S客数計, " 
					agstrSqlJ = agstrSqlJ & "SUM(" & apstrUriageJikanF & ".S金額) AS S金額計 " 
					agstrSqlJ = agstrSqlJ & "FROM " & apstrUriageJikanF & " " 

'					agstrSqlJ = agstrSqlJ & "INNER JOIN " & xTenpoMSQL
					agstrSqlJ = agstrSqlJ & "INNER JOIN " & xJiTenpoMSQL
					agstrSqlJ = agstrSqlJ & "ON " & apstrUriageJikanF & ".企業CD=M_店舗.企業CD " 
					agstrSqlJ = agstrSqlJ & "AND " & apstrUriageJikanF & ".店舗CD=M_店舗.店舗CD "
						
					agstrSqlJ = agstrSqlJ & "WHERE " & apstrUriageJikanF & ".企業CD=" & aplngSelKigyoCd & " " 
					agstrSqlJ = agstrSqlJ & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrUriageJikanF & ".店舗CD),4)) "
					agstrSqlJ = agstrSqlJ & "IN (" & xGyotaiTbl(1,xGyotaiCnt) & ") " 
					agstrSqlJ = agstrSqlJ & apstrWhereDateJMenu & " "
						
					agstrSqlJ = agstrSqlJ & "GROUP BY " & apstrUriageJikanF & ".企業CD," & apstrUriageJikanF & ".店舗CD "

					agstrSqlJ = agstrSqlJ & ")"	
			 
			 		agstrSqlJ = agstrSqlJ & "AS WG_日別時間F " 
					agstrSqlJ = agstrSqlJ & "ON " & apstrUriageJikanF & ".企業CD=WG_日別時間F.企業CD " 
					agstrSqlJ = agstrSqlJ & "AND " & apstrUriageJikanF & ".店舗CD=WG_日別時間F.店舗CD "

					agstrSqlJ = agstrSqlJ & " ) WK_J "
					agstrSqlJ = agstrSqlJ & " ON SVA_営業日報_UGJK.企業CD = WK_J.企業CD "
					agstrSqlJ = agstrSqlJ & " AND SVA_営業日報_UGJK.店舗CD = WK_J.店舗CD "
					agstrSqlJ = agstrSqlJ & " WHERE WK_J.店舗CD IS NOT NULL "
					
					'◇ 昇順 ◇
					'agstrSqlJ = agstrSqlJ & "ORDER BY " & apstrUriageJikanF & ".店舗CD"

					objConn.execute agstrSqlJ
						
					if err<>0 then
						Call csOutputLogTxt(Err.Number, "afMakeSQL: " & Err.Description & ": " & agstrSqlJ, "Error", Session("PROCID"))
						call asErrorHTML(99)
						exit Function
					end if
					
				next

			end if
			
			if xIndex = xGyotaiCnt then
				'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(3)
				'☆☆☆　Satus表示　☆☆☆☆
				
				xIndex = ubound(xGyotaiTbl,2)
			end if
		next
		
	end if	
	

'WA_営業日報_K


	    agstrSqlK = "INSERT INTO SVA_営業日報_UGJK " 
		agstrSqlK = agstrSqlK & "(SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,対象日,FC企業CD,FC企業名称, " 
		agstrSqlK = agstrSqlK & " 印字区分,勤怠内訳出力ﾌﾗｸﾞ,"
		agstrSqlK = agstrSqlK & " 勤怠社員フラグ,勤怠部署CD,勤怠部署名称,勤怠人数,勤怠労働時間計,勤怠予算時間計,勤怠単価平均額,勤怠当日人件費計, "
		agstrSqlK = agstrSqlK & " 勤怠当日人件費計率,勤怠当月人件費計,勤怠当月人件費計率,勤怠予算人件費計,勤怠予算人件費計率 " 
		agstrSqlK = agstrSqlK & ") " 

		agstrSqlK = agstrSqlK & " SELECT SVA_営業日報_UGJK.SESSIONID,SVA_営業日報_UGJK.作成日時,SVA_営業日報_UGJK.企業CD,SVA_営業日報_UGJK.企業CDL,SVA_営業日報_UGJK.企業名称L,"
		agstrSqlK = agstrSqlK & " SVA_営業日報_UGJK.店舗CD,SVA_営業日報_UGJK.店舗名称,SVA_営業日報_UGJK.対象日,SVA_営業日報_UGJK.FC企業CD,SVA_営業日報_UGJK.FC企業名称,"
		agstrSqlK = agstrSqlK & " 4 AS 印字区分,1 AS 勤怠内訳出力ﾌﾗｸﾞ,"
		'社員フラグをSVF対応のため(社員フラグ=0:パート／アルバイト、1:社員　→ +1して　1:パート／アルバイト、2:社員　にしている）
		agstrSqlK = agstrSqlK & " (WK_K.社員フラグ +1) AS 社員フラグ,WK_K.部署CD,WK_K.部署名称,WK_K.人数,WK_K.実労働時間,WK_K.予算時間計,WK_K.平均単価,"
		agstrSqlK = agstrSqlK & " WK_K.実人件費,WK_K.当日人件費計率,WK_K.R実人件費,WK_K.当月人件費計率,WK_K.予算人件費計,WK_K.予算人件費計率 "
		
		agstrSqlK = agstrSqlK & " FROM "		
		agstrSqlK = agstrSqlK & " (SELECT SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,対象日,FC企業CD,FC企業名称 "
		agstrSqlK = agstrSqlK & " FROM SVA_営業日報_UGJK "
		agstrSqlK = agstrSqlK & " WHERE SESSIONID = '" & SESSION.SessionID & "' "
		agstrSqlK = agstrSqlK & " AND 作成日時 = '" & pNow & "' "
		agstrSqlK = agstrSqlK & " GROUP BY SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,対象日,FC企業CD,FC企業名称 "
		agstrSqlK = agstrSqlK & " ) SVA_営業日報_UGJK "

		agstrSqlK = agstrSqlK & " LEFT JOIN  "
		agstrSqlK = agstrSqlK & "(SELECT W_店舗部署.企業CD,"
		agstrSqlK = agstrSqlK & " W_店舗部署.店舗CD,"
	    agstrSqlK = agstrSqlK & "W_店舗部署.店舗名称,"
'	    agstrSqlK = agstrSqlK & "CONVERT(VARCHAR," & agintYearF & ") + '年' + CONVERT(VARCHAR," & agintMonthF & ") + '月度',"
		agstrSqlK = agstrSqlK & "(case when W_店舗部署.社員区分 = 0 then 1 else 0 end) AS 社員フラグ,"
		agstrSqlK = agstrSqlK & "W_店舗部署.部署CD,"
		agstrSqlK = agstrSqlK & "W_店舗部署.部署名称,"
		agstrSqlK = agstrSqlK & "WA_勤怠F.人数,"
		agstrSqlK = agstrSqlK & "WA_勤怠F.実労働時間,"
		agstrSqlK = agstrSqlK & "(case when W_店舗部署.社員区分 = 0 then 0 else (case when WA_平均単価F.平均単価 = 0 then 0 else WA_月別予算F.PA予算 / WA_平均単価F.平均単価 / " & xNissu & " end) end) AS 予算時間計,"
		agstrSqlK = agstrSqlK & "WA_平均単価F.平均単価,"
		agstrSqlK = agstrSqlK & "WA_勤怠F.実人件費, "
		agstrSqlK = agstrSqlK & "(case when WA_T勤怠F.実人件費 = 0 then 0 else round((CONVERT(NUMERIC,WA_勤怠F.実人件費) / CONVERT(NUMERIC,WA_T勤怠F.実人件費)) * 100,2) end) AS 当日人件費計率, "    
		agstrSqlK = agstrSqlK & "WA_R勤怠F.R実人件費, "
		agstrSqlK = agstrSqlK & "(case when WA_RT勤怠F.RT実人件費 = 0 then 0 else round((CONVERT(NUMERIC,WA_R勤怠F.R実人件費) / CONVERT(NUMERIC,WA_RT勤怠F.RT実人件費)) * 100,2) end) AS 当月人件費計率, "    
		agstrSqlK = agstrSqlK & "(case when W_店舗部署.社員区分 = 0 then WA_月別予算F.社員予算 else WA_月別予算F.PA予算 end) AS 予算人件費計, "
		agstrSqlK = agstrSqlK & "(case when (case when W_店舗部署.社員区分 = 0 then WA_T月別予算F.社員予算 else WA_T月別予算F.PA予算 end) = 0 then 0 else round((case when W_店舗部署.社員区分 = 0 then WA_月別予算F.社員予算 else WA_月別予算F.PA予算 end) / (case when W_店舗部署.社員区分 = 0 then WA_T月別予算F.社員予算 else WA_T月別予算F.PA予算 end) * 100,2) end) AS 予算人件費計率 "
					
		
		agstrSqlK = agstrSqlK & "FROM (select W_部署.企業CD,店舗CD,店舗名称,社員区分,部署CD,部署名称 from (select 企業CD,部署CD,部署名称,0 as 社員区分 from M_部署 where 企業CD = " & aplngSelKigyoCd & " " 	
		agstrSqlK = agstrSqlK & " union select 企業CD,部署CD,部署名称,1 as 社員区分 from M_部署 where 企業CD = " & aplngSelKigyoCd & ") W_部署 "
		agstrSqlK = agstrSqlK & " left join " & xTenpoMSQL 
		agstrSqlK = agstrSqlK & " on W_部署.企業CD = M_店舗.企業CD) as W_店舗部署 "

					
		'----- 累計(部署別) -----
	    agstrSqlK = agstrSqlK & "left JOIN " 
		agstrSqlK = agstrSqlK & "(SELECT " & apstrKintaiF & ".企業CD as R企業CD," 
		agstrSqlK = agstrSqlK & "" & apstrKintaiF & ".店舗CD as R店舗CD,"
		agstrSqlK = agstrSqlK & "" & apstrKintaiF & ".部署CD AS R部署CD,"
		agstrSqlK = agstrSqlK & " M_部署.部署名称 AS R部署名称,"
		agstrSqlK = agstrSqlK & "" & apstrKintaiF & ".社員区分 as R社員区分,"
		agstrSqlK = agstrSqlK & "count(" & apstrKintaiF & ".社員CD) AS R社員CD," 
		agstrSqlK = agstrSqlK & "SUM(" & apstrKintaiF & ".実労働時間) AS R実労働時間," 
		agstrSqlK = agstrSqlK & "SUM(" & apstrKintaiF & ".実人件費) AS R実人件費 " 
		agstrSqlK = agstrSqlK & "FROM " & apstrKintaiF & " " 

		agstrSqlK = agstrSqlK & "INNER JOIN M_部署 "
		agstrSqlK = agstrSqlK & "ON " & apstrKintaiF & ".企業CD=M_部署.企業CD " 
		agstrSqlK = agstrSqlK & "AND " & apstrKintaiF & ".部署CD=M_部署.部署CD "
			
		agstrSqlK = agstrSqlK & "WHERE " & apstrKintaiF & ".企業CD=" & aplngSelKigyoCd & " " 
		agstrSqlK = agstrSqlK & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrKintaiF & ".店舗CD),4)) "
		agstrSqlK = agstrSqlK & "IN (" & agstrMeisaiData & ") " 

		agstrSqlK = agstrSqlK & apstrWhereDateRJ & " " 
		agstrSqlK = agstrSqlK & "GROUP BY " & apstrKintaiF & ".企業CD," & apstrKintaiF & ".店舗CD," & apstrKintaiF & ".部署CD, M_部署.部署名称, "
		agstrSqlK = agstrSqlK & "" & apstrKintaiF & ".社員区分 "
		agstrSqlK = agstrSqlK & ")"
					
		agstrSqlK = agstrSqlK & "AS WA_R勤怠F " 
		agstrSqlK = agstrSqlK & "ON W_店舗部署.企業CD=WA_R勤怠F.R企業CD " 
		agstrSqlK = agstrSqlK & "AND W_店舗部署.店舗CD=WA_R勤怠F.R店舗CD "
		agstrSqlK = agstrSqlK & "AND W_店舗部署.部署CD=WA_R勤怠F.R部署CD "
		agstrSqlK = agstrSqlK & "AND W_店舗部署.社員区分=WA_R勤怠F.R社員区分 "
		
	    '----- 日計(部署別) -----
	    'B_ディプロ勤怠連携F
	    agstrSqlK = agstrSqlK & "left JOIN " 
		agstrSqlK = agstrSqlK & "(SELECT " & apstrKintaiF & ".企業CD," 
		agstrSqlK = agstrSqlK & "" & apstrKintaiF & ".店舗CD,"
		agstrSqlK = agstrSqlK & "" & apstrKintaiF & ".部署CD AS 部署CD,"
		agstrSqlK = agstrSqlK & " M_部署.部署名称 AS 部署名称," 
		agstrSqlK = agstrSqlK & "" & apstrKintaiF & ".社員区分,"
		agstrSqlK = agstrSqlK & "count(" & apstrKintaiF & ".社員CD) AS 人数," 
		agstrSqlK = agstrSqlK & "SUM(" & apstrKintaiF & ".実労働時間) AS 実労働時間," 
		agstrSqlK = agstrSqlK & "SUM(" & apstrKintaiF & ".予定労働時間) AS 予定労働時間," 
		agstrSqlK = agstrSqlK & "SUM(" & apstrKintaiF & ".実人件費) AS 実人件費 " 
		agstrSqlK = agstrSqlK & "FROM " & apstrKintaiF & " " 

		agstrSqlK = agstrSqlK & "INNER JOIN M_部署 "
		agstrSqlK = agstrSqlK & "ON " & apstrKintaiF & ".企業CD=M_部署.企業CD " 
		agstrSqlK = agstrSqlK & "AND " & apstrKintaiF & ".部署CD=M_部署.部署CD "
			
		agstrSqlK = agstrSqlK & "WHERE " & apstrKintaiF & ".企業CD=" & aplngSelKigyoCd & " " 
		agstrSqlK = agstrSqlK & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrKintaiF & ".店舗CD),4)) "
		agstrSqlK = agstrSqlK & "IN (" & agstrMeisaiData & ") " 

		agstrSqlK = agstrSqlK & apstrWhereDateKintai & " " 
		agstrSqlK = agstrSqlK & "GROUP BY " & apstrKintaiF & ".企業CD," & apstrKintaiF & ".店舗CD," & apstrKintaiF & ".部署CD, M_部署.部署名称, "
		agstrSqlK = agstrSqlK & "" & apstrKintaiF & ".社員区分 "
		agstrSqlK = agstrSqlK & ")"
					
		agstrSqlK = agstrSqlK & "AS WA_勤怠F " 
		agstrSqlK = agstrSqlK & "ON W_店舗部署.企業CD=WA_勤怠F.企業CD " 
		agstrSqlK = agstrSqlK & "AND W_店舗部署.店舗CD=WA_勤怠F.店舗CD "
		agstrSqlK = agstrSqlK & "AND W_店舗部署.部署CD=WA_勤怠F.部署CD "
		agstrSqlK = agstrSqlK & "AND W_店舗部署.社員区分=WA_勤怠F.社員区分 "
		

		'----- 累計(社員区分ごとに合計) -----
	    agstrSqlK = agstrSqlK & "left JOIN " 
		agstrSqlK = agstrSqlK & "(SELECT " & apstrKintaiF & ".企業CD," 
		agstrSqlK = agstrSqlK & "" & apstrKintaiF & ".店舗CD ,"
		agstrSqlK = agstrSqlK & "" & apstrKintaiF & ".社員区分 as RT社員区分,"
		agstrSqlK = agstrSqlK & "count(" & apstrKintaiF & ".社員CD) AS RT社員CD," 
		agstrSqlK = agstrSqlK & "SUM(" & apstrKintaiF & ".実労働時間) AS RT実労働時間," 
		agstrSqlK = agstrSqlK & "SUM(" & apstrKintaiF & ".実人件費) AS RT実人件費 " 
		agstrSqlK = agstrSqlK & "FROM " & apstrKintaiF & " " 
			
		agstrSqlK = agstrSqlK & "WHERE " & apstrKintaiF & ".企業CD=" & aplngSelKigyoCd & " " 
		agstrSqlK = agstrSqlK & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrKintaiF & ".店舗CD),4)) "
		agstrSqlK = agstrSqlK & "IN (" & agstrMeisaiData & ") " 

		agstrSqlK = agstrSqlK & apstrWhereDateRJ & " " 
		agstrSqlK = agstrSqlK & "GROUP BY " & apstrKintaiF & ".企業CD," & apstrKintaiF & ".店舗CD, "
		agstrSqlK = agstrSqlK & "" & apstrKintaiF & ".社員区分 "
		agstrSqlK = agstrSqlK & ")"
					
		agstrSqlK = agstrSqlK & "AS WA_RT勤怠F " 
		agstrSqlK = agstrSqlK & "ON W_店舗部署.企業CD=WA_RT勤怠F.企業CD " 
		agstrSqlK = agstrSqlK & "AND W_店舗部署.店舗CD=WA_RT勤怠F.店舗CD "
		agstrSqlK = agstrSqlK & "AND W_店舗部署.社員区分=WA_RT勤怠F.RT社員区分 "
		
		
	    '----- 日計(社員区分ごとに合計) -----
	    'B_ディプロ勤怠連携F
	    agstrSqlK = agstrSqlK & "left JOIN " 
		agstrSqlK = agstrSqlK & "(SELECT " & apstrKintaiF & ".企業CD," 
		agstrSqlK = agstrSqlK & "" & apstrKintaiF & ".店舗CD,"
		agstrSqlK = agstrSqlK & "" & apstrKintaiF & ".社員区分,"
		agstrSqlK = agstrSqlK & "count(" & apstrKintaiF & ".社員CD) AS 人数," 
		agstrSqlK = agstrSqlK & "SUM(" & apstrKintaiF & ".実労働時間) AS 実労働時間," 
		agstrSqlK = agstrSqlK & "SUM(" & apstrKintaiF & ".予定労働時間) AS 予定労働時間," 
		agstrSqlK = agstrSqlK & "SUM(" & apstrKintaiF & ".実人件費) AS 実人件費 " 
		agstrSqlK = agstrSqlK & "FROM " & apstrKintaiF & " " 
			
		agstrSqlK = agstrSqlK & "WHERE " & apstrKintaiF & ".企業CD=" & aplngSelKigyoCd & " " 
		agstrSqlK = agstrSqlK & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR," & apstrKintaiF & ".店舗CD),4)) "
		agstrSqlK = agstrSqlK & "IN (" & agstrMeisaiData & ") " 

		agstrSqlK = agstrSqlK & apstrWhereDateKintai & " " 
		agstrSqlK = agstrSqlK & "GROUP BY " & apstrKintaiF & ".企業CD," & apstrKintaiF & ".店舗CD, "
		agstrSqlK = agstrSqlK & "" & apstrKintaiF & ".社員区分 "
		agstrSqlK = agstrSqlK & ")"
					
		agstrSqlK = agstrSqlK & "AS WA_T勤怠F " 
		agstrSqlK = agstrSqlK & "ON W_店舗部署.企業CD=WA_T勤怠F.企業CD " 
		agstrSqlK = agstrSqlK & "AND W_店舗部署.店舗CD=WA_T勤怠F.店舗CD "
		agstrSqlK = agstrSqlK & "AND W_店舗部署.社員区分=WA_T勤怠F.社員区分 "	
	
	
	    '----- A_平均単価Fより、単価平均額 -----
	    agstrSqlK = agstrSqlK & "left JOIN " 
		agstrSqlK = agstrSqlK & "(SELECT A_平均単価F.企業CD," 
		agstrSqlK = agstrSqlK & "A_平均単価F.店舗CD,"
		agstrSqlK = agstrSqlK & "A_平均単価F.部署CD,"
		agstrSqlK = agstrSqlK & "M_部署.部署名称," 
		agstrSqlK = agstrSqlK & "(case when A_平均単価F.社員ﾌﾗｸﾞ = 0 then 1 else 0 end) as 社員ﾌﾗｸﾞ,"
		agstrSqlK = agstrSqlK & "(case when A_平均単価F.新平均単価開始日 > '" & agstrDateF & "' then A_平均単価F.平均単価 else A_平均単価F.新平均単価 end) as 平均単価 "    		
		agstrSqlK = agstrSqlK & "FROM A_平均単価F " 
		agstrSqlK = agstrSqlK & "INNER JOIN M_部署 "
		agstrSqlK = agstrSqlK & "ON A_平均単価F.企業CD=M_部署.企業CD " 
		agstrSqlK = agstrSqlK & "AND A_平均単価F.部署CD=M_部署.部署CD "
			
		agstrSqlK = agstrSqlK & "WHERE A_平均単価F.企業CD=" & aplngSelKigyoCd & " " 
		agstrSqlK = agstrSqlK & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,A_平均単価F.店舗CD),4)) "
		agstrSqlK = agstrSqlK & "IN (" & agstrMeisaiData & ") " 
		agstrSqlK = agstrSqlK & ")"
					
		agstrSqlK = agstrSqlK & "AS WA_平均単価F " 
		agstrSqlK = agstrSqlK & "ON W_店舗部署.企業CD=WA_平均単価F.企業CD " 
		agstrSqlK = agstrSqlK & "AND W_店舗部署.店舗CD=WA_平均単価F.店舗CD "
		agstrSqlK = agstrSqlK & "AND W_店舗部署.部署CD=WA_平均単価F.部署CD "
		agstrSqlK = agstrSqlK & "AND W_店舗部署.社員区分=WA_平均単価F.社員ﾌﾗｸﾞ "	
	
	
	    '----- A_月別予算人件費Fより、予算人件費 -----
	    agstrSqlK = agstrSqlK & "left JOIN " 
		agstrSqlK = agstrSqlK & "(SELECT A_月別予算人件費F.企業CD," 
		agstrSqlK = agstrSqlK & "A_月別予算人件費F.店舗CD,"
		agstrSqlK = agstrSqlK & "A_月別予算人件費F.部署CD,"
		agstrSqlK = agstrSqlK & "M_部署.部署名称 AS 部署名称," 
		agstrSqlK = agstrSqlK & "A_月別予算人件費F.社員予算 as 社員予算, "
		agstrSqlK = agstrSqlK & "A_月別予算人件費F.PA予算 as PA予算 "
		agstrSqlK = agstrSqlK & "FROM A_月別予算人件費F " 

		agstrSqlK = agstrSqlK & "INNER JOIN M_部署 "
		agstrSqlK = agstrSqlK & "ON A_月別予算人件費F.企業CD=M_部署.企業CD " 
		agstrSqlK = agstrSqlK & "AND A_月別予算人件費F.部署CD=M_部署.部署CD "
			
		agstrSqlK = agstrSqlK & "WHERE A_月別予算人件費F.企業CD=" & aplngSelKigyoCd & " " 
		agstrSqlK = agstrSqlK & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,A_月別予算人件費F.店舗CD),4)) "
		agstrSqlK = agstrSqlK & "IN (" & agstrMeisaiData & ") " 

	    agstrSqlK = agstrSqlK & " AND A_月別予算人件費F.年月 = CONVERT(VARCHAR,'" & agintYearF & "') + '/' + CONVERT(VARCHAR,'" & agintMonthF & "') "
		agstrSqlK = agstrSqlK & ")"
					
		agstrSqlK = agstrSqlK & "AS WA_月別予算F " 
		agstrSqlK = agstrSqlK & "ON W_店舗部署.企業CD=WA_月別予算F.企業CD " 
		agstrSqlK = agstrSqlK & "AND W_店舗部署.店舗CD=WA_月別予算F.店舗CD "
		agstrSqlK = agstrSqlK & "AND W_店舗部署.部署CD=WA_月別予算F.部署CD "
	    
	    
		'----- A_月別予算人件費Fより、予算人件費（社員区分ごとに合計） -----
	    agstrSqlK = agstrSqlK & "left JOIN " 
		agstrSqlK = agstrSqlK & "(SELECT A_月別予算人件費F.企業CD," 
		agstrSqlK = agstrSqlK & "A_月別予算人件費F.店舗CD,"
		agstrSqlK = agstrSqlK & "sum(A_月別予算人件費F.社員予算) as 社員予算, "
		agstrSqlK = agstrSqlK & "sum(A_月別予算人件費F.PA予算) as PA予算 "
		agstrSqlK = agstrSqlK & "FROM A_月別予算人件費F " 

			
		agstrSqlK = agstrSqlK & "WHERE A_月別予算人件費F.企業CD=" & aplngSelKigyoCd & " " 
		agstrSqlK = agstrSqlK & "AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,A_月別予算人件費F.店舗CD),4)) "
		agstrSqlK = agstrSqlK & "IN (" & agstrMeisaiData & ") " 

	    agstrSqlK = agstrSqlK & " AND A_月別予算人件費F.年月 = CONVERT(VARCHAR,'" & agintYearF & "') + '/' + CONVERT(VARCHAR,'" & agintMonthF & "') "
		agstrSqlK = agstrSqlK & " GROUP BY A_月別予算人件費F.企業CD,A_月別予算人件費F.店舗CD "
		agstrSqlK = agstrSqlK & ")"
					
		agstrSqlK = agstrSqlK & "AS WA_T月別予算F " 
		agstrSqlK = agstrSqlK & "ON W_店舗部署.企業CD=WA_T月別予算F.企業CD " 
		agstrSqlK = agstrSqlK & "AND W_店舗部署.店舗CD=WA_T月別予算F.店舗CD "
		
		agstrSqlK = agstrSqlK & ") WK_K "
		agstrSqlK = agstrSqlK & "ON SVA_営業日報_UGJK.企業CD=WK_K.企業CD " 
		agstrSqlK = agstrSqlK & "AND SVA_営業日報_UGJK.店舗CD=WK_K.店舗CD "
	 
		'◇ 昇順 ◇
'		agstrSqlK = agstrSqlK & "ORDER BY W_店舗部署.店舗CD "

	    





	
	objConn.execute agstrSqlK
	
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "afMakeSQL: " & Err.Description & ": " & agstrSqlK, "Error", Session("PROCID"))
		call asErrorHTML(99)
		exit Function
	end if

			
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

	afMakeSQL=true
   
	exit function


end function
%>










<%
function afGetWeekDay(apstrDate)
'************************************************************************
'*  関数名　　: function afGetWeekDay(apstrDate) 
'*  版数　　　: 001
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	select case WeekDay(apstrDate)
	case 1
		afGetWeekDay = "(日)"
	case 2
		afGetWeekDay = "(月)"
	case 3
		afGetWeekDay = "(火)"
	case 4
		afGetWeekDay = "(水)"
	case 5
		afGetWeekDay = "(木)"
	case 6
		afGetWeekDay = "(金)"
	case 7
		afGetWeekDay = "(土)"
	end select		

end function
%>

<%
Sub asErrorHTML(apintErrorCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(apintErrorCd) 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: apintErrorCd :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/05/09 新規作成  by 山内
'************************************************************************

	Dim apstrMsg  'エラーメッセージ

	if cint(apintErrorCd)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrNow)
		end if
	end if
	
	'エラー分別
	select case apintErrorCd
	case 0
		apstrMsg = "検索データはありませんでした"
	case else
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>

	<body onload="ajPrevOn();">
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
