<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
Response.Buffer = TRUE
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
Dim SyainNM

'************************************************************************
'*  ファイル名  : keisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2001/12/26 Ver 001 版数を001とする  by にしむら
'*              : 2009/07/21 Rev 9.7.21 ジーザー対応、期間指定対応 By 鈴木
'*              : 2010/04/22 Rev 10.4.22 SVR、SVF対応 by tamura 
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% =  GE_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src = "../images/preview.gif";
}
//-->
-->
</SCRIPT>
</HEAD>

<%
	'■定数宣言
	Const WORK_SET_ERR = -500	'Work作成時のエラー
	
	'■変数宣言
	Dim agstrSessionID		'SESSIONID
	Dim agstrSystemDate		'システム日付
	Dim aglngKigyoCd		'ログイン企業CD
	Dim agstrNengetu		'指定年月
	Dim agstrNengetuFrom	'対象期間開始年月 
	Dim agstrNengetuTo		'対象期間終了年月 
	
	Dim agInsData()         'ワークテーブル登録用データ◆◆◆
	Dim agintHasuSyoriKbn	'金額計算端数
	Dim agstrKaisiTime		'企業開始時間(HH)
	Dim xKaisiTime			'勤怠開始時間(HHNN)(判断用)
	Dim agstrUriageKaisiTime'売上開始時間
	Dim agintBunsekiJikanKbn'分析時間単位
	Dim agintSyuturyokuJikanKbn	'出力時間区分(0:精算,1:オーダー)
	Dim aglngTotalData		'検索データ総数
	Dim agstrTblData()		'検索データ
	Dim agstrResultFlg		'検索結果フラグ
	Dim agintDataFlg		'データ存在フラグ
	Dim agKintaiFromTbl()	'勤怠登録Fromﾃﾞｰﾀ一時配列
	Dim agKintaiToTbl()		'勤怠登録Toﾃﾞｰﾀ一時配列
	Dim agKintaiSortFromTbl()	'勤怠登録Fromﾃﾞｰﾀ並び替え後一時配列 (差異ﾃﾞｰﾀ用)
	Dim agKintaiSortToTbl()		'勤怠登録Toﾃﾞｰﾀ並び替え後一時配列 (差異ﾃﾞｰﾀ用)
	Dim agKintaiDelTbl()	'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ(redim preserveで途中の値を変更するとエラーとなるため)
	Dim agKintaiDelIndex
	Dim agOenFromTbl()
	Dim agOenToTbl()
	Dim agOenFromSortTbl()
	Dim agOenToSortTbl()
	'帳票表示設定用-sta
	Dim xstrJoinSql				
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoCD_R
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	'帳票表示設定用-end
	Dim kintaiMZentaiSonzaiFlg	'勤怠基本マスタ全体で存在ﾌﾗｸﾞ(false 無 ,true 有)
	Dim kintaiMKigyoSonzaiFlg	'勤怠基本マスタ企業毎存在ﾌﾗｸﾞ(false 無 ,true 有)
	Dim aparrKigyoCdLoopTbl		
	Dim apstrTempTenpoCd

	'メイン処理
	Call asMain
	
Sub asMain()
	Dim aparrTemp
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'■ 引継ぎ値取得 ■
	agstrSessionID  = Session.SessionID		'セッションID
	agstrSystemDate = cfSetDatetime()		'システム日付
	aglngKigyoCd    = Session("wk_ComCD")	'ログイン企業CD
	'日付
	If CStr(Request("hidSearchType")) = "0" Then
		'日付指定の場合
		agstrNengetu     = Request("Taisho_Year") _
							& "/" & Right("0" & Request("Taisho_Month"), 2) _
							& "/" & Right("0" & Request("Taisho_Day"), 2)
		agstrNengetuFrom = ""
		agstrNengetuTo   = ""
	Else
		'期間指定の場合
		agstrNengetu     = ""
		agstrNengetuFrom = Request("Taisho_YearFrom") _
							& "/" & Right("0" & Request("Taisho_MonthFrom"), 2) _
							& "/" & Right("0" & Request("Taisho_DayFrom"), 2)
		agstrNengetuTo   = Request("Taisho_YearTo") _
							& "/" & Right("0" & Request("Taisho_MonthTo"), 2) _
							& "/" & Right("0" & Request("Taisho_DayTo"), 2)
	End If
	
	agintDataFlg = false
	
	' 操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(True, agstrSystemDate)
	End If
	
	'■ワークデータ作成■
	If Not afCreateWorkData Then
		Exit Sub
	End If
	
	'勤怠基本マスタ存在ﾁｪｯｸ
	if kintaiMZentaiSonzaiFlg = false then
		Call asErrorHTML(2)
		exit sub
	end if
		
	'■レポート表示■
	if agintDataFlg = true then
		'シフト予定実績表
		Call asOpenRptShift
	else
		'ﾃﾞｰﾀなし
		call asErrorHTML(SQL_DATA_NONE)
	end if
	
End Sub
%>

<%
Function afCreateWorkData()
'************************************************************************
'*  関数名　　: afCreateWorkData() 
'*  版数　　　: 001
'*  機能概要　: ワークデータを作成する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴  : 2009/07/21 Ver 001 版数を001とする By 鈴木
'*			　: 2010/04/22 Rev 10.4.22 SVR、SVF対応 by tamura 
'************************************************************************
	Dim apstrSQL
	'企業ループ
	Dim aplngKigyoLoopIdx
	Dim apstrKigyoCdCsv
	Dim apstrKigyoCd
	Dim agstrKaisiTime		'開始時間◆◆◆
	Dim agintBunseki		'分析時間単位◆◆◆
	
	'店舗ループ
	Dim aplngKigyoTenpoLoopIdx
	Dim aplngTenpoLoopNum
	Dim apstrTenpoCd
	Dim xstrTempTenpo
	Dim apstrTempKigyo
	Dim apstrTempKigyoTenpo
	
	
	afCreateWorkData = False
	
	'データベース接続
	call cfConnectDatabase
	
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_H()
	apcntStatus = 20
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	

	'☆☆☆☆　Status表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(2)
	'☆☆☆☆　Status表示　☆☆☆☆
	
	apstrKigyoCdCsv = request("selKigyo")
	apstrTempKigyo = split(apstrKigyoCdCsv, ",")
	
	'店舗ループの情報を取得
	If Trim(request("selTenpo")) = "" Then
		'コンボボックスが選択されていない場合処理を抜ける
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End If
	If ((Request("selTenpo") = "0") Or (InStr(Request("selTenpo") , "NOSELECT") <> 0)) Then
		'店舗選択で『選択無し』が含まれる場合、全ての店舗が対象
		If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), "", Right(Session("PROCID"),1), apstrTempTenpoCd, false, True, "", false) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit function
		End If
	Else
		'店舗選択で『選択無し』が含まれない場合、選択店舗が対象
		apstrTempTenpoCd = request("selTenpo")
	End If
	
	'☆☆☆☆　Status表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(2)
	'☆☆☆☆　Status表示　☆☆☆☆
	
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "WK_社員", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function
	End If
	
	apstrTempKigyoTenpo = Split(apstrTempTenpoCd, ",")
	
	'通常ログイン時店舗CDに企業CDも付与
	if Right(Session("PROCID"),1) = "0" then
		Dim xxxIndex
		for	xxxIndex = 0 to ubound(apstrTempKigyoTenpo)
			apstrTempKigyoTenpo(xxxIndex) = right("00000000" & Session("wk_ComCD"),8) & right("0000" & apstrTempKigyoTenpo(xxxIndex),4)
		next
	end if
	apstrTenpoCd = ""
	kintaiMZentaiSonzaiFlg = false	'勤怠基本マスタ全体での存在ﾌﾗｸﾞ
	
	'ループ企業セット
	call asSetOutputKigyo
	
	'▼▼▼ 企業CDループ開始 ▼▼▼
	for aplngKigyoLoopIdx = 0 to ubound(aparrKigyoCdLoopTbl)
		apstrKigyoCd = aparrKigyoCdLoopTbl(aplngKigyoLoopIdx)
		apstrTenpoCd = ""
		'▼▼▼ 企業店舗CDループ開始 ▼▼▼
		For aplngKigyoTenpoLoopIdx = 0 To UBound(apstrTempKigyoTenpo)
			
			if clng(apstrKigyoCd) = clng(left(trim(apstrTempKigyoTenpo(aplngKigyoTenpoLoopIdx)),8)) then
				if apstrTenpoCd = "" then
					apstrTenpoCd = right(apstrTempKigyoTenpo(aplngKigyoTenpoLoopIdx),4)
				else
					apstrTenpoCd = apstrTenpoCd & "," & right(apstrTempKigyoTenpo(aplngKigyoTenpoLoopIdx),4)
				end if
			end if
		next
		'▲▲▲ 企業店舗CDループ開始 ▲▲▲
		
		'対象店舗が1つ以上ある場合、ワーク作成処理を行う
		If apstrTenpoCd <> "" Then
		
			kintaiMKigyoSonzaiFlg = false
			
			'シフト基本マスタ存在チェック
			If Not afGetStartTime(apstrKigyoCd) Then
				Exit Function
			End If
			
			'勤怠基本マスタがあるときのみワーク作成
			if kintaiMKigyoSonzaiFlg = true then
				'ワークデータ作成
				If Not afMkWkTbl(apstrKigyoCd,apstrTenpoCd) Then
					Exit Function
				End If
			end if
		end if
	next
	'▲▲▲ 企業CDループ開始 ▲▲▲
	
	'☆☆☆☆　Status表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(2)
	'☆☆☆☆　Status表示　☆☆☆☆
	
	'正常終了
	afCreateWorkData = True
	
End Function
%>

<%
Function afGetStartTime(vstrKigyoCd)
'************************************************************************
'*  関数名　　: afGetStartTime() 
'*  版数　　　: 001
'*  機能概要　: M_ｼﾌﾄ基本より開始時間取得
'*  引数　　　: vstrKigyoCd : 企業CD
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/26 Ver 001 版数を001とする  by にしむら
'*  　　　	  : 2009/07/21 Ver 002 ジーザー対応、期間指定対応 By 鈴木
'*			　: 2010/04/22 Rev 10.4.22 SVR、SVF対応 by tamura 
'************************************************************************
	Dim apstrSql
	
	afGetStartTime = False
	
	agstrKaisiTime = 0
	
	'■□ M_ｼﾌﾄ基本取得 □■
	apstrSql = "SELECT 金額計算端数,開始時間,分析時間単位,出力時間区分 FROM M_勤怠基本"
	apstrSql = apstrSql & " INNER JOIN M_ｼﾌﾄ基本  "
	apstrSql = apstrSql & " ON M_ｼﾌﾄ基本.企業CD = M_勤怠基本.企業CD   "
	apstrSql = apstrSql & " WHERE M_勤怠基本.企業CD = " & vstrKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,True)
	Case SQL_DATA_NONE	'該当データ無し時
		afGetStartTime = True
		Exit Function
		
	Case SQL_DATA_DEL	'他ユーザからのデータ削除時
		Call asErrorHTML(SQL_DATA_DEL)
		Exit Function
		
	Case SQL_NG			'エラー時
		Call csOutputLogTxt(Err.number, "afGetStartTime(keisai.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", "ger100")
		Call asErrorHTML(SQL_NG)
		Exit Function
		
	Case SQL_SUCCESS
		kintaiMKigyoSonzaiFlg = true '勤怠基本マスタ企業毎存在あり設定
		kintaiMZentaiSonzaiFlg = true	'勤怠基本マスタ全体での存在あり設定
		If IsNull(agstrTblData(1,0)) Or agstrTblData(1,0) = "" Then
			'開始時間が設定されてない時
			Call asErrorHTML(2)
			Exit Function	
		End If 
		
	End Select
	
	'企業の金額計算端数、開始時間分析時間単位、出力時間区分を設定
	agintHasuSyoriKbn = agstrTblData(0,0)
	agstrKaisiTime = CInt(Left(CStr(agstrTblData(1,0)),2))
	xKaisiTime = right("0000" & cint(agstrKaisiTime) * 100,4)
	agintBunsekiJikanKbn = agstrTblData(2,0)
	agintSyuturyokuJikanKbn = agstrTblData(3,0)

	'正常終了
	afGetStartTime = True
	
End Function
%>

<%
Function afGetUriageStartTime(vstrKigyoCd)
'************************************************************************
'*  関数名　　: afGetUriageStartTime() 
'*  版数　　　: 001
'*  機能概要　: M_売上基本より開始時間取得
'*  引数　　　: vstrKigyoCd : 企業CD
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/04/22 Rev 10.4.22 新規作成 by tamura 
'************************************************************************
	Dim xStr
	Dim i
	Dim agstrUriKihonM()
	Dim agintUriCnt
	Dim apblnResultFlg
	Dim agintKaishihour
	Dim agintKaishimin
	Dim xIdx
	
	afGetUriageStartTime = False
	
	agstrUriageKaisiTime = "00"
	
	'M_売上基本
	'SQL文
	xStr = "SELECT "
	For xIdx = 0 To 47
		xStr = xStr & "IsNull(M_売上業態基本.出力順" & xIdx & ",M_売上基本.出力順" & xIdx & "),"
	Next
	xStr = xStr & " M_売上基本.企業CD " 
	xStr = xStr & " FROM M_売上基本 "

	xStr = xStr & " LEFT JOIN M_売上業態基本"
	xStr = xStr & " ON M_売上基本.企業CD=M_売上業態基本.企業CD"
	xStr = xStr & " AND M_売上業態基本.業態CD = 0" 
	xStr = xStr & " WHERE M_売上基本.企業CD = " & vstrKigyoCd 

	'検索データの取得
	apblnResultFlg = cfMkArraySearchData(xStr,agintUriCnt,agstrUriKihonM,true)
	select case apblnResultFlg
	Case SQL_DATA_NONE	'該当データ無し時
		agstrUriageKaisiTime = "00"
		
	Case SQL_DATA_DEL	'他ユーザからのデータ削除時
		Call asErrorHTML(SQL_DATA_DEL)
		Exit Function
		
	Case SQL_NG			'エラー時
		Call csOutputLogTxt(Err.number, "afGetUriageStartTime(keisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "ger100")
		Call asErrorHTML(SQL_NG)
		Exit Function
		
	Case SQL_SUCCESS
		'開始時間設定
		for i=0 to 47
			if agstrUriKihonM(i,0) = "1" then
			'開始時間
				select case i
				case 0
					agintKaishihour = 0
					agintKaishimin = 0
				case 1
					agintKaishihour = 0
					agintKaishimin = 30
				case else
					agintKaishihour = i \ 2
					if cint(i) mod 2 <> 0 then
						agintKaishimin = 30
					else
						agintKaishimin = 0
					end if
				end select
			end if
		next
		
		agstrUriageKaisiTime = right("00" & agintKaishihour,2)
	end select

	'正常終了
	afGetUriageStartTime = True
	
End Function
%>
<%
Sub asOpenRptShift()
'************************************************************************
'*  関数名　　: asOpenRptShift
'*  版数　　　: 001
'*  機能概要　: レポート表示(ｼﾌﾄ予定実績表)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/26 Ver 001 版数を001とする  by にしむら
'*  　　　	  : 2009/07/21 Ver 002 ジーザー対応、期間指定対応 By 鈴木
'*			　: 2010/04/22 Rev 10.4.22 SVR、SVF対応 by tamura 
'************************************************************************
	Dim apstrSQL
	Dim apTemp
	Dim apKigyoName
	Dim xobjSvf			'帳票エンジン
	Dim xTotalData
	Dim agstrTbl()
	
	'■検索結果ﾌﾟﾚﾋﾞｭｰ■
	
	'☆☆☆☆　Status表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(2)
	'☆☆☆☆　Status表示　☆☆☆☆
	
	Call cfConnectDatabase
	
	apstrSQL = "SELECT * "
	apstrSQL = apstrSQL & " ,RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー "
	apstrSQL = apstrSQL & " ,開始時間 AS ﾌｯﾀｰ用開始時間 "
	apstrSQL = apstrSQL & " ,(CASE WHEN 企業CD = " & aglngKigyoCd & " THEN 0 ELSE 企業CD END) AS 並び順企業CD "
	apstrSQL = apstrSQL & " FROM SVE_ｼﾌﾄ予定実績表 "
	apstrSQL = apstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
	apstrSQL = apstrSQL & " AND 作成日時 = '" & agstrSystemdate & "'"
	apstrSQL = apstrSQL & " ORDER BY 並び順企業CD,店舗CD,年月日,部署CD,社員区分,社員CD"
	
	agstrResultFlg = cfMkArraySearchData(apstrSQL,xTotalData,agstrTbl,false)
	
	select case agstrResultFlg	
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit sub
	case SQL_DATA_NONE
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	end select
	
	'☆☆☆☆　Status表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(2)
	'☆☆☆☆　Status表示　☆☆☆☆

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "ger100.xml"
	'データ抽出SQL
	xobjSvf.pSql = apstrSQL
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
		Call cfSrchWriteEndLog(True, agstrSystemDate)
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
%>

</BODY>
</HTML>
<%	
end sub
%>	

<%
function afMkWkTbl(vstrKigyoCd, vstrTenpoCd)
'************************************************************************
'*  関数名　　: function afMkWkTbl() 
'*  版数　　　: 001
'*  機能概要　: WKﾃｰﾌﾞﾙ作成
'*  引数　　　: vstrKigyoCd : 企業CD
'*      　　　: vstrTenpoCd : 店舗CD(9999,9999,…)
'*  戻り値　　: True⇒成功, False⇒失敗
'*  備考　　　:
'*  更新履歴　: 2010/04/22 Ver 001 新規作成 by tamura
'************************************************************************
	Dim apintErr				'ｴﾗｰｺｰﾄﾞ
	Dim apobjCommand			'ｺﾏﾝﾄﾞ
	Dim xStr
	
	Dim aglngTotalData      '検索データ総数◆◆◆
	Dim agstrJugyoinData()	'対象社員データ◆◆◆
	Dim aglngShiftTotalCnt
	Dim agstrShiftData()
	Dim aglngKintaiTotalCnt
	Dim agstrKintaiData()
	Dim aglngOenTotalCnt
	Dim agstrOenData()
	
	Dim xJugyoinIndex
	Dim xShiftIndex
	Dim xKintaiIndex
	Dim xOenIndex
	Dim xKigyo
	Dim xTenpo
	Dim xBusyo
	Dim xShain
	Dim xDate
	Dim xSetFromTime	'出勤時間-開始時間 (HHNN)(配列セット用)
	Dim xSetToTime		'退勤時間-開始時間 (HHNN)(配列セット用)
	Dim xKFromTime1		'休憩1開始時間-開始時間 (HHNN)(配列セット用)
	Dim xKToTime1		'休憩1終了時間-開始時間 (HHNN)(配列セット用)
	Dim xKFromTime2		'休憩2開始時間-開始時間 (HHNN)(配列セット用)
	Dim xKToTime2		'休憩2終了時間-開始時間 (HHNN)(配列セット用)
	Dim xKFromTime3		'休憩3開始時間-開始時間 (HHNN)(配列セット用)
	Dim xKToTime3		'休憩3終了時間-開始時間 (HHNN)(配列セット用)
	Dim xCnt			'カウント同企業・店舗・社員が同じ場合カウントされる(同年月日、複数シフト有時用)
	Dim xShiftJikanKei	'シフト時間計
	Dim xKariFrom		'一時使用変数(From) agKintaiFromTbl(xTaisyoCnt)を引数で渡し、関数の中でredimするとエラーとなるため
	Dim xKariTo			'一時使用変数(To) agKintaiFromTbl(xTaisyoCnt)を引数で渡し、関数の中でredimするとエラーとなるため
	
	Dim shiftDataSonyuSumiFlg	'ﾚｽﾎﾟﾝｽのため一度trueとなった後ﾌﾞﾚｲｸするとexit forする
	Dim oenDataSonyuSumiFlg		'ﾚｽﾎﾟﾝｽのため一度trueとなった後ﾌﾞﾚｲｸするとexit forする
	Dim xUriageKaisiTime '売上開始時間(勤怠開始時間も加味)
	Dim xTaisyoCnt

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	afMkWkTbl = False

	'DB接続
	Call cfConnectDatabase
	
	xStr = "SELECT WK_社員.企業CD," & xstrItemKigyoCD_L & " AS 企業CDL," & xstrItemKigyoNM_L & " AS 企業名称L," & xstrItemKigyoDisp_R & " AS 企業名称R "
	xStr = xStr & ",WK_社員.店舗CD," & xstrItemTenpoNM & " AS 店舗名称"
	xStr = xStr & ",WK_社員.部署CD,部署名称"
	xStr = xStr & ",WK_社員.社員CD,M_社員.氏名 AS 社員名称,社員区分,WK_社員.勤務区分 "
	xStr = xStr & ",SUM(ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ) AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ "
	xStr = xStr & ",SUM(勤怠ﾃﾞｰﾀﾌﾗｸﾞ) AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ "
	xStr = xStr & ",SUM(応援ﾃﾞｰﾀﾌﾗｸﾞ) AS 応援ﾃﾞｰﾀﾌﾗｸﾞ "
	xStr = xStr & ",SUM(勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ) AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ "
	xStr = xStr & ",WK_社員.年月日 "
	xStr = xStr & " FROM ( "
	'ｼﾌﾄﾃﾞｰﾀ
	xStr = xStr & " SELECT E_人員配置F.企業CD, "
	xStr = xStr & " E_人員配置F.店舗CD, "
	xStr = xStr & " E_人員配置F.部署CD, "
	xStr = xStr & " E_人員配置F.社員CD, "
	xStr = xStr & " 1 AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ,"
	xStr = xStr & " 0 AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ,"
	xStr = xStr & " 0 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ,"
	xStr = xStr & " 0 AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ,"
	xStr = xStr & " 0 AS 勤務区分, "	'仮 必要なし
	xStr = xStr & " 年月日 "
	xStr = xStr & " FROM E_人員配置F "
	xStr = xStr & " WHERE E_人員配置F.企業CD = " & vstrKigyoCd
	xStr = xStr & " AND E_人員配置F.店舗CD IN (" & vstrTenpoCd & ")"
	If CStr(Request("hidSearchType")) = "0" Then
		xStr = xStr & " AND E_人員配置F.年月日 = '" & agstrNengetu & "'"
	else
		xStr = xStr & " AND E_人員配置F.年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
	end if

	xStr = xStr & " UNION "
	'勤怠ﾃﾞｰﾀ
	xStr = xStr & "SELECT B_勤怠F.企業CD, "
	xStr = xStr & "B_勤怠F.店舗CD, "
	xStr = xStr & "B_勤怠F.部署CD, "
	xStr = xStr & "B_勤怠F.社員CD, "
	xStr = xStr & " 0 AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ,"
	xStr = xStr & " 1 AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ,"
	xStr = xStr & " 0 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ,"
	xStr = xStr & " (CASE WHEN B_応援F.企業CD IS NULL THEN 0 ELSE 1 END) AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ,"
	xStr = xStr & " 0 AS 勤務区分, "	'仮 必要なし
	xStr = xStr & " B_勤怠F.年月日 "
	xStr = xStr & " FROM B_勤怠F "
	xStr = xStr & " LEFT JOIN (SELECT 企業CD,社員CD,年月日 FROM B_応援F "
	xStr = xStr & " WHERE B_応援F.企業CD = " & vstrKigyoCd
	If CStr(Request("hidSearchType")) = "0" Then
		xStr = xStr & "AND B_応援F.年月日 = '" & agstrNengetu & "'"
	else
		xStr = xStr & " AND B_応援F.年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
	end if
	xStr = xStr & " GROUP BY 企業CD,社員CD,年月日 "
	xStr = xStr & " ) B_応援F "
	xStr = xStr & " ON B_勤怠F.企業CD=B_応援F.企業CD "
	xStr = xStr & " AND  B_勤怠F.社員CD=B_応援F.社員CD "
	xStr = xStr & " AND  B_勤怠F.年月日=B_応援F.年月日 "
	xStr = xStr & " WHERE B_勤怠F.企業CD = " & vstrKigyoCd
	xStr = xStr & " AND B_勤怠F.店舗CD IN (" & vstrTenpoCd & ")"	
	xStr = xStr & " AND B_勤怠F.実労働時間 > 0 "
	If CStr(Request("hidSearchType")) = "0" Then
		xStr = xStr & "AND B_勤怠F.年月日 = '" & agstrNengetu & "'"
	else
		xStr = xStr & " AND B_勤怠F.年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
	end if
	
	xStr = xStr & "UNION "
	'応援ﾃﾞｰﾀ
	xStr = xStr & "SELECT B_応援F.企業CD, "
	xStr = xStr & "B_応援F.店舗CD, "
	xStr = xStr & "B_応援F.部署CD, "
	xStr = xStr & "B_応援F.社員CD, "
	xStr = xStr & " 0 AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ,"
	xStr = xStr & " 0 AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ,"
	xStr = xStr & " 1 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ,"
	xStr = xStr & " 0 AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ,"
	xStr = xStr & " 0 AS 勤務区分, "	'仮 必要なし
	xStr = xStr & " B_応援F.年月日 "
	xStr = xStr & "FROM B_応援F "
	xStr = xStr & " INNER JOIN (SELECT 企業CD,社員CD,休憩1開始時間,休憩1終了時間,休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間,年月日 FROM B_勤怠F "
	xStr = xStr & " WHERE B_勤怠F.企業CD = " & vstrKigyoCd
'	xStr = xStr & " AND B_勤怠F.店舗CD IN (" & vstrTenpoCd & ")"
	xStr = xStr & " AND B_勤怠F.実労働時間 > 0 "
	If CStr(Request("hidSearchType")) = "0" Then
		xStr = xStr & "AND B_勤怠F.年月日 = '" & agstrNengetu & "'"
	else
		xStr = xStr & " AND B_勤怠F.年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
	end if
	xStr = xStr & " ) B_勤怠F "
	xStr = xStr & " ON B_勤怠F.企業CD=B_応援F.企業CD "
	xStr = xStr & " AND  B_勤怠F.社員CD=B_応援F.社員CD "
	xStr = xStr & " AND  B_勤怠F.年月日=B_応援F.年月日 "
	xStr = xStr & " WHERE B_応援F.企業CD = " & vstrKigyoCd
	xStr = xStr & " AND B_応援F.店舗CD IN (" & vstrTenpoCd & ")"
	If CStr(Request("hidSearchType")) = "0" Then
		xStr = xStr & "AND B_応援F.年月日 = '" & agstrNengetu & "'"
	else
		xStr = xStr & " AND B_応援F.年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
	end if
	xStr = xStr & ") WK_社員 "
	xStr = xStr & "LEFT JOIN M_社員  "
	xStr = xStr & "ON WK_社員.企業CD = M_社員.企業CD "
	xStr = xStr & "AND WK_社員.社員CD = M_社員.社員CD  "
	xStr = xStr & "LEFT JOIN M_部署  "
	xStr = xStr & "ON WK_社員.企業CD = M_部署.企業CD  "
	xStr = xStr & "AND WK_社員.部署CD = M_部署.部署CD  "
	xStr = xStr & "INNER JOIN M_勤怠基本   "
	xStr = xStr & "ON WK_社員.企業CD = M_勤怠基本.企業CD   "
	xStr = xStr & "INNER JOIN M_ｼﾌﾄ基本   "
	xStr = xStr & "ON WK_社員.企業CD = M_ｼﾌﾄ基本.企業CD "
	xStr = xStr & xstrJoinSql

	'社員区分の指定
	if cint(Request("rdoJugyoin")) <> 2 Then
		if CInt(Request("rdoJugyoin")) = 0 Then
			xStr = xStr & " WHERE M_社員.社員区分 = " & Request("rdoJugyoin")
		else
			xStr = xStr & " WHERE M_社員.社員区分 <> 0 "
		end if
	end if

	xStr = xStr & " GROUP BY WK_社員.年月日,WK_社員.企業CD,WK_社員.店舗CD,WK_社員.部署CD,WK_社員.社員CD,部署名称,M_社員.氏名,社員区分,WK_社員.勤務区分 "
	xStr = xStr & " ,WK_企業_L.企業CD,WK_企業_L.企業名称,WK_企業_L.企業略称,WK_店舗.店舗名称,WK_企業_R.企業CD,WK_企業_R.企業名称,WK_企業_R.企業略称 "
	xStr = xStr & " ORDER BY WK_社員.企業CD,WK_社員.店舗CD,WK_社員.年月日,WK_社員.部署CD,WK_社員.社員CD "
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

	agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrJugyoinData,false)
	
	select case agstrResultFlg	
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function
	case SQL_DATA_NONE
		afMkWkTbl = true
		exit function
	end select
	
	agintDataFlg = true
	
	'シフトデータ抽出	
	xStr = "SELECT  "
	xStr = xStr & "   E_人員配置F.企業CD AS 企業CD, "
	xStr = xStr & "   E_人員配置F.店舗CD AS 配置店舗CD, "
	xStr = xStr & "   E_人員配置F.部署CD AS 配置部署CD, "
	xStr = xStr & "   E_人員配置F.社員CD AS 社員CD, "
	xStr = xStr & "   E_人員配置F.年月日 AS 年月日, "
	xStr = xStr & "   E_人員配置F.勤務区分 AS 勤務区分, "
	xStr = xStr & "   E_人員配置F.出勤時間 AS 出勤時間, "
	xStr = xStr & "   E_人員配置F.退勤時間 AS 退勤時間, "
	xStr = xStr & "   E_人員配置F.労働時間 AS 労働時間, "
	xStr = xStr & "   E_人員配置F.人件費 AS 人件費, "
	xStr = xStr & "   E_人員配置F.年月日 AS 年月日 "
	xStr = xStr & " FROM E_人員配置F "
	if cint(Request("rdoJugyoin")) <> 2 Then
		xStr = xStr & "LEFT JOIN M_社員  "
		xStr = xStr & "ON E_人員配置F.企業CD = M_社員.企業CD "
		xStr = xStr & "AND E_人員配置F.社員CD = M_社員.社員CD  "
	end if
	xStr = xStr & " WHERE E_人員配置F.企業CD = " & vstrKigyoCd
	xStr = xStr & " AND E_人員配置F.店舗CD IN (" & vstrTenpoCd & ")"
	If CStr(Request("hidSearchType")) = "0" Then
		xStr = xStr & " AND E_人員配置F.年月日 = '" & agstrNengetu & "'"
	else
		xStr = xStr & " AND E_人員配置F.年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
	end if
	'社員区分の指定
	if cint(Request("rdoJugyoin")) <> 2 Then
		if CInt(Request("rdoJugyoin")) = 0 Then
			xStr = xStr & " AND M_社員.社員区分 = " & Request("rdoJugyoin")
		else
			xStr = xStr & " AND M_社員.社員区分 <> 0 "
		end if
	end if
	
	xStr = xStr & "ORDER BY E_人員配置F.企業CD,E_人員配置F.店舗CD,E_人員配置F.年月日,E_人員配置F.部署CD,E_人員配置F.社員CD,E_人員配置F.出勤時間 "
	
	agstrResultFlg = cfMkArraySearchData(xStr,aglngShiftTotalCnt,agstrShiftData,false)
	
	select case agstrResultFlg	
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function
	end select

	'勤怠データ抽出	
	xStr = "SELECT B_勤怠F.企業CD, "
	xStr = xStr & "B_勤怠F.店舗CD, "
	xStr = xStr & "B_勤怠F.部署CD, "
	xStr = xStr & "B_勤怠F.社員CD, "
	xStr = xStr & "B_勤怠F.年月日 AS 年月日, "
	xStr = xStr & "B_勤怠F.勤務区分, "
	xStr = xStr & "B_勤怠F.出勤時間, "
	xStr = xStr & "B_勤怠F.退勤時間, "
	xStr = xStr & "B_勤怠F.休憩1開始時間, "
	xStr = xStr & "B_勤怠F.休憩1終了時間, "
	xStr = xStr & "B_勤怠F.休憩2開始時間, "
	xStr = xStr & "B_勤怠F.休憩2終了時間, "
	xStr = xStr & "B_勤怠F.休憩3開始時間, "
	xStr = xStr & "B_勤怠F.休憩3終了時間 "
	xStr = xStr & " "
	xStr = xStr & " FROM B_勤怠F "
	if cint(Request("rdoJugyoin")) <> 2 Then
		xStr = xStr & "LEFT JOIN M_社員  "
		xStr = xStr & "ON B_勤怠F.企業CD = M_社員.企業CD "
		xStr = xStr & "AND B_勤怠F.社員CD = M_社員.社員CD  "
	end if
	xStr = xStr & " WHERE B_勤怠F.企業CD = " & vstrKigyoCd
	xStr = xStr & " AND B_勤怠F.店舗CD IN (" & vstrTenpoCd & ")"
	If CStr(Request("hidSearchType")) = "0" Then
		xStr = xStr & " AND B_勤怠F.年月日 = '" & agstrNengetu & "'"
	else
		xStr = xStr & " AND B_勤怠F.年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
	end if
	'社員区分の指定
	if cint(Request("rdoJugyoin")) <> 2 Then
		if CInt(Request("rdoJugyoin")) = 0 Then
			xStr = xStr & " AND M_社員.社員区分 = " & Request("rdoJugyoin")
		else
			xStr = xStr & " AND M_社員.社員区分 <> 0 "
		end if
	end if
	
	xStr = xStr & " ORDER BY B_勤怠F.企業CD,B_勤怠F.店舗CD,B_勤怠F.年月日,B_勤怠F.部署CD,B_勤怠F.社員CD "

	agstrResultFlg = cfMkArraySearchData(xStr,aglngKintaiTotalCnt,agstrKintaiData,false)
	
	select case agstrResultFlg	
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function
	end select	

	'応援データ抽出	
	xStr = " SELECT B_応援F.企業CD, "
	xStr = xStr & " B_応援F.店舗CD, "
	xStr = xStr & " B_応援F.部署CD, "
	xStr = xStr & " B_応援F.社員CD, "
	xStr = xStr & " B_応援F.年月日, "
	xStr = xStr & " B_応援F.応援開始時間, "
	xStr = xStr & " B_応援F.応援終了時間, "
	xStr = xStr & " ISNULL(B_勤怠F.休憩1開始時間,'') AS 休憩1開始時間, "
	xStr = xStr & " ISNULL(B_勤怠F.休憩1終了時間,'') AS 休憩1終了時間, "
	xStr = xStr & " ISNULL(B_勤怠F.休憩2開始時間,'') AS 休憩2開始時間, "
	xStr = xStr & " ISNULL(B_勤怠F.休憩2終了時間,'') AS 休憩2終了時間, "
	xStr = xStr & " ISNULL(B_勤怠F.休憩3開始時間,'') AS 休憩3開始時間, "
	xStr = xStr & " ISNULL(B_勤怠F.休憩3終了時間,'') AS 休憩3終了時間 "
	xStr = xStr & " "
	xStr = xStr & " FROM B_応援F "
	
	if cint(Request("rdoJugyoin")) <> 2 Then
		xStr = xStr & "LEFT JOIN M_社員  "
		xStr = xStr & "ON B_応援F.企業CD = M_社員.企業CD "
		xStr = xStr & "AND B_応援F.社員CD = M_社員.社員CD  "
	end if
	
	xStr = xStr & " INNER JOIN (SELECT 企業CD,社員CD,休憩1開始時間,休憩1終了時間,休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間,年月日 FROM B_勤怠F "
	xStr = xStr & " WHERE B_勤怠F.企業CD = " & vstrKigyoCd
'	xStr = xStr & " AND B_勤怠F.店舗CD IN (" & vstrTenpoCd & ")"
	xStr = xStr & " AND B_勤怠F.実労働時間 > 0 "
	If CStr(Request("hidSearchType")) = "0" Then
		xStr = xStr & "AND B_勤怠F.年月日 = '" & agstrNengetu & "'"
	else
		xStr = xStr & " AND B_勤怠F.年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
	end if
	xStr = xStr & " ) B_勤怠F "
	xStr = xStr & " ON B_勤怠F.企業CD=B_応援F.企業CD "
	xStr = xStr & " AND B_勤怠F.社員CD=B_応援F.社員CD "
	xStr = xStr & " AND B_勤怠F.年月日=B_応援F.年月日 "
	xStr = xStr & " WHERE B_応援F.企業CD = " & vstrKigyoCd
	If CStr(Request("hidSearchType")) = "0" Then
		xStr = xStr & " AND B_応援F.年月日 = '" & agstrNengetu & "'"
	else
		xStr = xStr & " AND B_応援F.年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
	end if
	'社員区分の指定
	if cint(Request("rdoJugyoin")) <> 2 Then
		if CInt(Request("rdoJugyoin")) = 0 Then
			xStr = xStr & " AND M_社員.社員区分 = " & Request("rdoJugyoin")
		else
			xStr = xStr & " AND M_社員.社員区分 <> 0 "
		end if
	end if
	xStr = xStr & " ORDER BY B_応援F.企業CD, B_応援F.店舗CD,B_応援F.年月日,B_応援F.部署CD,B_応援F.社員CD"

	agstrResultFlg = cfMkArraySearchData(xStr,aglngOenTotalCnt,agstrOenData,false)
	
	select case agstrResultFlg	
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function
	end select	
	
	redim agInsData(100,0)
	
	for xJugyoinIndex = 0 to ubound(agstrJugyoinData,2)
	
		xKigyo=agstrJugyoinData(0,xJugyoinIndex)
		xTenpo=agstrJugyoinData(4,xJugyoinIndex)
		xBusyo=agstrJugyoinData(6,xJugyoinIndex)
		xShain=agstrJugyoinData(8,xJugyoinIndex)
		xDate=agstrJugyoinData(16,xJugyoinIndex)

		'企業毎にフッター部のデータセット (今回は企業毎ループしているので実際には通らない)
		if xJugyoinIndex > 0 then
			if CLng(agstrJugyoinData(0,xJugyoinIndex -1)) <> CLng(xKigyo) then

				'来客人数・売上実績(千円)データセット
				if afSetFotJikanbetuSumData(cint(left(xKaisiTime,2)),CLng(agstrJugyoinData(0,xJugyoinIndex -1))) = false then	
					exit function
				end if
				
			end if
		end if
		
		xCnt = 0
		xShiftJikanKei = 0

		agInsData(0,0) = agstrJugyoinData(0,xJugyoinIndex) '企業CD
		agInsData(1,0) = agstrJugyoinData(1,xJugyoinIndex)'企業CDL
		agInsData(2,0) = agstrJugyoinData(2,xJugyoinIndex)'企業名称L
		agInsData(3,0) = agstrJugyoinData(3,xJugyoinIndex)'企業名称R
		agInsData(4,0) = agstrJugyoinData(4,xJugyoinIndex) '店舗CD
		agInsData(5,0) = agstrJugyoinData(5,xJugyoinIndex) '店舗名称
		agInsData(6,0) = agstrJugyoinData(6,xJugyoinIndex) '部署CD
		agInsData(7,0) = agstrJugyoinData(7,xJugyoinIndex) '部署名称
		agInsData(8,0) = agstrJugyoinData(8,xJugyoinIndex) '社員CD
		agInsData(9,0) = agstrJugyoinData(9,xJugyoinIndex) '社員名称
		if agstrJugyoinData(10,xJugyoinIndex) <> "" then
		'社員区分
			agInsData(10,0) = agstrJugyoinData(10,xJugyoinIndex)
		else
			agInsData(10,0) = -1	'データはあるがM_社員にいない人対応のため 並び順も旧プログラムと合わせるため -1 としている
		end if
		agInsData(11,0) = agstrJugyoinData(11,xJugyoinIndex) '勤務区分
		
		if agstrJugyoinData(12,xJugyoinIndex) = "1" then
			'ﾃﾞｰﾀ分別処理
						
			shiftDataSonyuSumiFlg = false
			
			'配列：agstrShiftData
			for xShiftIndex = 0 to ubound(agstrShiftData,2)
				'企業・店舗・部署・社員が一致した場合
				if CLng(agstrShiftData(0,xShiftIndex)) = CLng(xKigyo) and _
					 CInt(agstrShiftData(1,xShiftIndex)) = CInt(xTenpo) and _
					   CLng(agstrShiftData(3,xShiftIndex)) = CLng(xShain) and _
						CInt(agstrShiftData(2,xShiftIndex)) = CInt(xBusyo) and _
						 CStr(agstrShiftData(10,xShiftIndex)) = CStr(xDate) then
					'値セット
						
					xSetFromTime = afGetTime(agstrShiftData(6,xShiftIndex),xKaisiTime,true)
					xSetToTime = afGetTime(agstrShiftData(7,xShiftIndex),xKaisiTime,false)
								
					'ｼﾌﾄ出勤時間1 ,ｼﾌﾄ退勤時間1
					if xSetFromTime < xSetToTime then
						if xCnt > 8 then
							agInsData(48,0) = 1 '表示不可
						else
							agInsData(12 + xCnt*4,0) = xSetFromTime
							agInsData(13 + xCnt*4,0) = xSetToTime
						end if
					else
						if xCnt > 8 then
							agInsData(48,0) = 1 '表示不可
						else
							agInsData(12 + xCnt*4,0) = xSetFromTime
							agInsData(13 + xCnt*4,0) = afGetTime(xKaisiTime,xKaisiTime,false)
						end if
							
						xCnt = xCnt + 1
						if xCnt > 8 then
							agInsData(48,0) = 1 '表示不可
						else
							agInsData(12 + xCnt*4,0) = afGetTime(xKaisiTime,xKaisiTime,true)
							agInsData(13 + xCnt*4,0) = xSetToTime
						end if
					end if
						
					'シフト時間集計
					xShiftJikanKei = xShiftJikanKei + ccur(agstrShiftData(8,xShiftIndex))
						
					xCnt = xCnt +1
					shiftDataSonyuSumiFlg = true
				else
					if shiftDataSonyuSumiFlg = true then
						exit for
					end if
				end if
				
				
			next
			
			agInsData(50,0) = ccur(xShiftJikanKei)  'シフト時間
	
		end if
	
		xCnt = 0
		Redim agKintaiFromTbl(0)
		Redim agKintaiToTbl(0)
		Redim agKintaiDelTbl(0)
		Redim agKintaiSortFromTbl(0)
		Redim agKintaiSortToTbl(0)
		agKintaiDelIndex = 0
		
		'勤怠ﾃﾞｰﾀ
		if agstrJugyoinData(13,xJugyoinIndex) = "1" then				
		
			'勤怠ﾃﾞｰﾀ分別
			for xKintaiIndex = 0 to ubound(agstrKintaiData,2)
				'企業・店舗・部署・社員が一致した場合
				if CLng(agstrKintaiData(0,xKintaiIndex)) = CLng(xKigyo) and _
					 CInt(agstrKintaiData(1,xKintaiIndex)) = CInt(xTenpo) and _
					   CLng(agstrKintaiData(3,xKintaiIndex)) = CLng(xShain) and _
						CInt(agstrKintaiData(2,xKintaiIndex)) = CInt(xBusyo) and _
						 CStr(agstrKintaiData(4,xKintaiIndex)) = CStr(xDate) then
					'値セット
					'出退勤時間
					xSetFromTime = afGetTime(agstrKintaiData(6,xKintaiIndex),xKaisiTime,true)
					xSetToTime = afGetTime(agstrKintaiData(7,xKintaiIndex),xKaisiTime,false)
					'休憩1時間
					if agstrKintaiData(8,xKintaiIndex) <> "" then
						xKFromTime1 = afGetTime(agstrKintaiData(8,xKintaiIndex),xKaisiTime,true)
						xKToTime1 = afGetTime(agstrKintaiData(9,xKintaiIndex),xKaisiTime,false)
					else
						xKFromTime1 = ""
						xKToTime1 = ""
					end if
					'休憩2時間		
					if agstrKintaiData(10,xKintaiIndex) <> "" then
						xKFromTime2 = afGetTime(agstrKintaiData(10,xKintaiIndex),xKaisiTime,true)
						xKToTime2 = afGetTime(agstrKintaiData(11,xKintaiIndex),xKaisiTime,false)
					else
						xKFromTime2 = ""
						xKToTime2 = ""
					end if
					'休憩3時間
					if agstrKintaiData(12,xKintaiIndex) <> "" then
						xKFromTime3 = afGetTime(agstrKintaiData(12,xKintaiIndex),xKaisiTime,true)
						xKToTime3 = afGetTime(agstrKintaiData(13,xKintaiIndex),xKaisiTime,false)
					else
						xKFromTime3 = ""
						xKToTime3 = ""
					end if
					
					xTaisyoCnt = 0
					
					if xKFromTime1 = "" and xKFromTime2 = "" and xKFromTime3 = "" then
						if xSetFromTime <= xSetToTime then
							agKintaiFromTbl(xCnt) = xSetFromTime
							agKintaiToTbl(xCnt) = xSetToTime
						else
							agKintaiFromTbl(xCnt) = xSetFromTime
							agKintaiToTbl(xCnt) = 2400
							
							xCnt = xCnt +1
							Redim Preserve agKintaiFromTbl(xCnt)
							Redim Preserve agKintaiToTbl(xCnt)
							agKintaiFromTbl(xCnt) = 0000
							agKintaiToTbl(xCnt) = xSetToTime
						end if
					end if
					
				'---休憩1処理(始)---
					if xKFromTime1 <> "" then
						if xKFromTime1 <= xKToTime1 then
						
							call afSetKintaiTime(xSetFromTime,xSetToTime,xKFromTime1,xKToTime1,xCnt)
															
						else
						'休憩1が日またぎの場合 休憩1開始～24 ,0～休憩1終了 二つのｲﾒｰｼﾞで分別
							
							'休憩1開始部分									
							call afSetKintaiTime(xSetFromTime,xSetToTime,xKFromTime1,2400,xCnt)
									
							call afGetTaisyoTime(xCnt,"0000",xKToTime1,xTaisyoCnt)
							
							'休憩1終了部分
							xCnt = xCnt +1
							Redim Preserve agKintaiFromTbl(xCnt)
							Redim Preserve agKintaiToTbl(xCnt)
							agKintaiFromTbl(xCnt) = xKToTime1
							agKintaiToTbl(xCnt) = xSetToTime
							'call afSetKintaiTime("0000",xSetToTime,"0000",xKToTime1,xCnt)							
						end if
					end if
				'---休憩1処理(終)---	
						
				'---休憩2処理(始)---
					if xKFromTime2 <> "" then
						if xKFromTime2 <= xKToTime2 then
							call afGetTaisyoTime(xCnt,xKFromTime2,xKToTime2,xTaisyoCnt)
							
							xKariFrom = agKintaiFromTbl(xTaisyoCnt)
							xKariTo = agKintaiToTbl(xTaisyoCnt)
							call afSetKintaiTime(xKariFrom,xKariTo,xKFromTime2,xKToTime2,xCnt)
									
						else
						'休憩2が日またぎの場合 休憩2開始～24 ,0～休憩2終了 二つのｲﾒｰｼﾞで分別
							'休憩2開始部分
							call afGetTaisyoTime(xCnt,xKFromTime2,2400,xTaisyoCnt)
									
							xKariFrom = agKintaiFromTbl(xTaisyoCnt)
							xKariTo = agKintaiToTbl(xTaisyoCnt)
							call afSetKintaiTime(xKariFrom,xKariTo,xKFromTime2,2400,xCnt)
									
							'休憩2終了部分
							call afGetTaisyoTime(xCnt,0000,xKToTime2,xTaisyoCnt)
							
							xKariFrom = agKintaiFromTbl(xTaisyoCnt)
							xKariTo = agKintaiToTbl(xTaisyoCnt)
							call afSetKintaiTime(xKariFrom,xKariTo,0000,xKToTime2,xCnt)
						end if
					end if
				'---休憩2処理(終)---
				
				'---休憩3処理(始)---
					if xKFromTime3 <> "" then
						if xKFromTime3 <= xKToTime3 then
							call afGetTaisyoTime(xCnt,xKFromTime3,xKToTime3,xTaisyoCnt)
							
							xKariFrom = agKintaiFromTbl(xTaisyoCnt)
							xKariTo = agKintaiToTbl(xTaisyoCnt)
							call afSetKintaiTime(xKariFrom,xKariTo,xKFromTime3,xKToTime3,xCnt)
									
						else
						'休憩3が日またぎの場合 休憩2開始～24 ,0～休憩2終了 二つのｲﾒｰｼﾞで分別
							'休憩3開始部分
							call afGetTaisyoTime(xCnt,xKFromTime3,2400,xTaisyoCnt)
							
							xKariFrom = agKintaiFromTbl(xTaisyoCnt)
							xKariTo = agKintaiToTbl(xTaisyoCnt)
							call afSetKintaiTime(xKariFrom,xKariTo,xKFromTime3,2400,xCnt)
									
							'休憩3終了部分
							call afGetTaisyoTime(xCnt,0000,xKToTime3,xTaisyoCnt)
							
							xKariFrom = agKintaiFromTbl(xTaisyoCnt)
							xKariTo = agKintaiToTbl(xTaisyoCnt)
							call afSetKintaiTime(xKariFrom,xKariTo,0000,xKToTime3,xCnt)
						end if
					end if
				'---休憩3処理(終)---

				'---勤怠削除ﾃﾞｰﾀ(応援ﾃﾞｰﾀ)(始)---
					if agstrJugyoinData(15,xJugyoinIndex) = "1" then
						oenDataSonyuSumiFlg = false
						for xOenIndex = 0 to aglngOenTotalCnt -1
							if CLng(agstrOenData(0,xOenIndex)) = CLng(xKigyo) and _
								CLng(agstrOenData(3,xOenIndex)) = CLng(xShain) and _
									CStr(agstrOenData(4,xOenIndex)) = CStr(xDate) then
									
								xSetFromTime = afGetTime(agstrOenData(5,xOenIndex),xKaisiTime,true)
								xSetToTime = afGetTime(agstrOenData(6,xOenIndex),xKaisiTime,false)
								
								if xSetFromTime <= xSetToTime then
									call afSetOenDelData(xSetFromTime,xSetToTime,xCnt)
								else
								'応援ﾃﾞｰﾀが日またぎの場合 応援ﾃﾞｰﾀ開始～24 ,0～応援ﾃﾞｰﾀ終了 二つのｲﾒｰｼﾞで分別
									call afSetOenDelData(xSetFromTime,"2400",xCnt)
									
									call afSetOenDelData("0000",xSetToTime,xCnt)
								end if
								oenDataSonyuSumiFlg = true
							else
								if oenDataSonyuSumiFlg = true then
									exit for
								end if
							end if
						next
					end if
				'---応援ﾃﾞｰﾀ(終)---
					exit for
				end if
				
				
			next
		
			'差異チェック有時　
			if request("chkSai") = "on" then
				'勤怠ﾃﾞｰﾀ配列並び替え
				call afGetKintaiSortData
			end if
			
			'agInsDataに勤怠登録ﾃﾞｰﾀをｾｯﾄする
			call afSetKintaiDataToagInsData()
			
		end if
		
		'応援ﾃﾞｰﾀ
		if agstrJugyoinData(14,xJugyoinIndex) = "1" then
			xCnt = 0
			oenDataSonyuSumiFlg = false
			
			'配列：agstrOenData
			for xOenIndex = 0 to aglngOenTotalCnt -1
			
				'企業・店舗・部署・社員が一致した場合
				if CLng(agstrOenData(0,xOenIndex)) = CLng(xKigyo) and _
					 CInt(agstrOenData(1,xOenIndex)) = CInt(xTenpo) and _
					   CLng(agstrOenData(3,xOenIndex)) = CLng(xShain) and _
						CInt(agstrOenData(2,xOenIndex)) = CInt(xBusyo) and _
						 CStr(agstrOenData(4,xOenIndex)) = CStr(xDate) then
					'値セット
					xSetFromTime = afGetTime(agstrOenData(5,xOenIndex),xKaisiTime,true)
					xSetToTime = afGetTime(agstrOenData(6,xOenIndex),xKaisiTime,false)
									
					'応援出勤時間1 ,応援退勤時間1
					if xSetFromTime < xSetToTime then
						if xCnt > 8 then
							'agInsData(49,0) = 1 '表示不可
						else
							Redim Preserve agKintaiFromTbl(xCnt)
							Redim Preserve agKintaiToTbl(xCnt)
							agKintaiFromTbl(xCnt) = xSetFromTime
							agKintaiToTbl(xCnt) = xSetToTime
						end if
					else
						if xCnt > 8 then
							'agInsData(49,0) = 1 '表示不可
						else
							Redim Preserve agKintaiFromTbl(xCnt)
							Redim Preserve agKintaiToTbl(xCnt)
							agKintaiFromTbl(xCnt) = xSetFromTime
							agKintaiToTbl(xCnt) = afGetTime(xKaisiTime,xKaisiTime,false)
						end if
								
						xCnt = xCnt + 1
						if xCnt > 8 then
							'agInsData(49,0) = 1 '表示不可
						else
							Redim Preserve agKintaiFromTbl(xCnt)
							Redim Preserve agKintaiToTbl(xCnt)
							agKintaiFromTbl(xCnt) = afGetTime(xKaisiTime,xKaisiTime,true)
							agKintaiToTbl(xCnt) = xSetToTime
						end if
					end if
							
					'応援時間集計
					xCnt = xCnt +1
					oenDataSonyuSumiFlg = true
				else
					if oenDataSonyuSumiFlg = true then
						exit for
					end if
				end if
			next
			
			'xCnt最後に余計に足しているので -1
			if xCnt > 0 then
				xCnt = xCnt -1
			end if
			
			
		'休憩時間排除
			oenDataSonyuSumiFlg = false
			'配列：agstrOenData
			for xOenIndex = 0 to aglngOenTotalCnt -1
			
				'企業・店舗・部署・社員が一致した場合
				if CLng(agstrOenData(0,xOenIndex)) = CLng(xKigyo) and _
					 CInt(agstrOenData(1,xOenIndex)) = CInt(xTenpo) and _
					   CLng(agstrOenData(3,xOenIndex)) = CLng(xShain) and _
						CInt(agstrOenData(2,xOenIndex)) = CInt(xBusyo) and _
						 CStr(agstrOenData(4,xOenIndex)) = CStr(xDate) then
						 
					'休憩1時間
					if agstrOenData(7,xOenIndex) <> "" then
						xKFromTime1 = afGetTime(agstrOenData(7,xOenIndex),xKaisiTime,true)
						xKToTime1 = afGetTime(agstrOenData(8,xOenIndex),xKaisiTime,false)
					else
						xKFromTime1 = ""
						xKToTime1 = ""
					end if
					'休憩2時間		
					if agstrOenData(9,xOenIndex) <> "" then
						xKFromTime2 = afGetTime(agstrOenData(9,xOenIndex),xKaisiTime,true)
						xKToTime2 = afGetTime(agstrOenData(10,xOenIndex),xKaisiTime,false)
					else
						xKFromTime2 = ""
						xKToTime2 = ""
					end if
					'休憩3時間
					if agstrOenData(11,xOenIndex) <> "" then
						xKFromTime3 = afGetTime(agstrOenData(11,xOenIndex),xKaisiTime,true)
						xKToTime3 = afGetTime(agstrOenData(12,xOenIndex),xKaisiTime,false)
					else
						xKFromTime3 = ""
						xKToTime3 = ""
					end if
							
					xTaisyoCnt = 0
							
				'---休憩1処理(始)---
					if xKFromTime1 <> "" then				
						if xKFromTime1 <= xKToTime1 then
							call afSetOenDelData(xKFromTime1,xKToTime1,xCnt)
						else
						'休憩1が日またぎの場合 休憩1開始～24 ,0～休憩1終了 二つのｲﾒｰｼﾞで分別
							'休憩1開始部分
							call afSetOenDelData(xKFromTime1,"2400",xCnt)
							'休憩1終了部分
							call afSetOenDelData("0000",xKToTime1,xCnt)
						end if
					end if
				'---休憩1処理(終)---	
									
				'---休憩2処理(始)---
					if xKFromTime2 <> "" then
						if xKFromTime2 <= xKToTime2 then
							call afSetOenDelData(xKFromTime2,xKToTime2,xCnt)
						else
						'休憩2が日またぎの場合 休憩2開始～24 ,0～休憩2終了 二つのｲﾒｰｼﾞで分別
							'休憩2開始部分
							call afSetOenDelData(xKFromTime2,"2400",xCnt)
							'休憩2終了部分
							call afSetOenDelData("0000",xKToTime2,xCnt)
						end if
					end if
				'---休憩2処理(終)---
							
				'---休憩3処理(始)---
					if xKFromTime3 <> "" then
						if xKFromTime3 <= xKToTime3 then
							call afSetOenDelData(xKFromTime3,xKToTime3,xCnt)
						else
						'休憩3が日またぎの場合 休憩3開始～24 ,0～休憩3終了 二つのｲﾒｰｼﾞで分別
							'休憩3開始部分
							call afSetOenDelData(xKFromTime3,"2400",xCnt)
							'休憩3終了部分
							call afSetOenDelData("0000",xKToTime3,xCnt)
						end if
					end if
				'---休憩3処理(終)---
			
				else
					if oenDataSonyuSumiFlg = true then
						exit for
					end if
				end if
			next
				
			'差異チェック有時　
			if request("chkSai") = "on" then
				'勤怠ﾃﾞｰﾀ配列並び替え
				call afGetKintaiSortData
			end if
			
			'agInsDataに勤怠登録ﾃﾞｰﾀをｾｯﾄする
			call afSetKintaiDataToagInsData()
			
		end if
		
		If CStr(Request("hidSearchType")) = "0" Then
			agInsData(100,0) = left(agstrNengetu,4) & "年" & mid(agstrNengetu,6,2) & "月" & mid(agstrNengetu,9,2) & "日(" & Format(agstrNengetu, "AAA")  & ")"
		else
			agInsData(100,0) = left(xDate,4) & "年" & mid(xDate,6,2) & "月" & mid(xDate,9,2) & "日(" & Format(xDate, "AAA")  & ")"
		end if
		
		'insert関数を呼ぶ
		if Not(afInsDataHibetu()) then exit function 
		
		'配列の初期化
		redim agInsData(100,0)
	next
	
	'差異チェック有時　
	if request("chkSai") = "on" then
		'差異ﾃﾞｰﾀ以外を削除
		if afDelKintaiShiftSameData = false then
			exit function
		end if
	end if
	
	'シフト時間0 かつ 実績時間0のデータは削除
	if afDelKintaiShiftTimeZeroData = false then
		exit function
	end if
	
	'来客人数・売上実績(千円)データセット
	if afSetFotJikanbetuSumData(cint(left(xKaisiTime,2)),xKigyo) = false then	
		exit function
	end if
		
	afMkWkTbl = true
	
End Function
%>	

<%
function afInsDataHibetu()
'************************************************************************
'*  関数名　　: afInsDataHibetu()
'*  版数　　　: 001
'*  機能概要　: 登録
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*			　: 2010/04/22 Rev 10.4.22 SVR、SVF対応 by tamura 
'************************************************************************
Dim xStr
Dim xRow			'行番号
Dim xIdx0
Dim xIndex

on error resume next

	afInsDataHibetu = false	'戻値初期化

	'データ件数分繰り返す
	for xRow = 0 to cfArrayCount(agInsData,2) - 1
		xStr = "INSERT INTO SVE_ｼﾌﾄ予定実績表 "
		xStr = xStr & "(SESSIONID,作成日時,対象日,企業CD,"
		if agInsData(1,xRow) <> "" then
			xStr = xStr & "企業CDL,"
		end if
		xStr = xStr & "企業名称L,店舗CD,店舗名称,企業名称R,"
		xStr = xStr & "部署CD,部署名称,社員CD,社員名称,"
		xStr = xStr & "社員区分,"
		xStr = xStr & "年月日,勤務区分,"
		for xIndex = 0 to 8
			if agInsData(12 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "ｼﾌﾄ出勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(13 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "ｼﾌﾄ退勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(14 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "実績出勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(15 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "実績退勤時間" & (xIndex + 1) & ","
			end if
		next
		xStr = xStr & "ｼﾌﾄ表示不可ﾌﾗｸﾞ,実績表示不可ﾌﾗｸﾞ,"
		if agInsData(50,xRow) <> "" then
			xStr = xStr & "ｼﾌﾄ時間, "
		end if
		if agInsData(51,xRow) <> "" then
			xStr = xStr & "実績時間,"
		end if
		xStr = xStr & "開始時間 "
		
		xStr = xStr & ")VALUES("
		xStr = xStr & "'" & agstrSessionID & "',"      'セッション
		xStr = xStr & "'" & agstrSystemdate & "',"     '作成日時
		xStr = xStr & "'" & agInsData(100,xRow) & "'," '対象日
		xStr = xStr & agInsData(0,xRow) & ","          '企業CD
		if agInsData(1,xRow) <> "" then
			xStr = xStr & agInsData(1,xRow) & ","         '企業CDL
		end if
		xStr = xStr & "'" & agInsData(2,xRow) & "',"  '企業名称L
		xStr = xStr & agInsData(4,xRow) & ","          '店舗CD
		xStr = xStr & "'" & agInsData(5,xRow) & "',"   '店舗名称
		xStr = xStr & "'" & agInsData(3,xRow) & "',"  '企業名称R
		xStr = xStr & agInsData(6,xRow) & ","          '部署CD
		xStr = xStr & "'" & agInsData(7,xRow) & "',"   '部署名称
		xStr = xStr & agInsData(8,xRow) & ","          '社員CD
		xStr = xStr & "'" & agInsData(9,xRow) & "',"   '社員名称
		xStr = xStr & agInsData(10,xRow) & ","          '社員区分
		xStr = xStr & "'" & left(agInsData(100,xRow),4) & mid(agInsData(100,xRow),6,2) & mid(agInsData(100,xRow),9,2) & "',"   '年月日
		xStr = xStr & agInsData(11,xRow) & ","          '勤務区分
		for xIndex = 0 to 8
			if agInsData(12 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "'" & agInsData(12 + xIndex * 4,xRow) & "',"          'ｼﾌﾄ出勤時間1
			end if
			if agInsData(13 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "'" & agInsData(13 + xIndex * 4,xRow) & "',"          'ｼﾌﾄ退勤時間1
			end if
			if agInsData(14 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "'" & agInsData(14+ xIndex * 4,xRow) & "',"          '実績出勤時間1
			end if
			if agInsData(15 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "'" & agInsData(15 + xIndex * 4,xRow) & "',"          '実績退勤時間1
			end if
		next
		if agInsData(48,xRow) = "" then
			xStr = xStr & "0,"
		else
			xStr = xStr & agInsData(48,xRow) & ","        'ｼﾌﾄ表示不可ﾌﾗｸﾞ
		end if
		if agInsData(49,xRow) = "" then
			xStr = xStr & "0,"
		else
			xStr = xStr & agInsData(49,xRow) & ","        '実績表示不可ﾌﾗｸﾞ
		end if
		if agInsData(50,xRow) <> "" then
			xStr = xStr & agInsData(50,xRow) & ","        'ｼﾌﾄ時間
		end if
		if agInsData(51,xRow) <> "" then
			xStr = xStr & agInsData(51,xRow) & ","        '実績時間
		end if
		xStr = xStr & agstrKaisiTime '開始時間
		xStr = xStr & ")"
		
		objConn.EXECUTE xStr

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		    call csOutputLogTxt(err.number, "afInsDataHibetu(keisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			call asErrorHTML(99)
			exit function
		end if
	next
		
	afInsDataHibetu = true	'戻値セット
	
end function
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/26 Ver 001 版数を001とする  by にしむら
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(True, agstrSystemDate)
	End If
		
	'☆☆☆　Satus表示　☆☆☆☆
	'Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	'☆☆☆　Satus表示　☆☆☆☆
	
	select case apintError
	case 2,3
		apstrMsg = "勤怠基本マスタが登録されていません"
	case SQL_DATA_NONE
		apstrMsg = "検索データはありませんでした"
	case SQL_NG,WORK_SET_ERR
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case SQL_DATA_DEL
		apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	case else
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
	'HTML作成
	%>
	<!--<body onload="frmCommand.submit();setTimeout('csClrRPTSTATUS()',3000);">-->
	<body onload="frmCommand.submit();">
	<table width=100% height=100%>
	<form action="command.asp" method="post" name="frmCommand" target="fraCommand"></form>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>
</html>
	
<%
end sub
%>
<%
function afGetTime(byval xMotoTime,byval xTasiTime,byval xFromFlg)
'************************************************************************
'*  関数名　　: Public Function afGetTime()
'*  版数　　　: 001
'*  機能概要　: 時間(hh:nn)からﾀｲﾑﾃｰﾌﾞﾙの列を求める
'*  引数　　　: xMotoTime:元時間(hh:nn),xTasiTime:足す時間(hh:nn or hhnn)
'*  戻り値　　: xTime:求める時間(hhnn)
'*  備考　　　: 
'*  更新履歴　: 2010/04/22 Rev 10.4.22 新規作成 by tamura
'************************************************************************
Dim xRightTime
Dim xLeftTime
Dim xKurisage
	
	xRightTime = 0
	xLeftTime = 0
	xKurisage = 0
	
	xRightTime = cint(right(xMotoTime,2)) - cint(right(xTasiTime,2))
	if cint(xRightTime) < 0 then
		xKurisage = 1
		xRightTime = 100 + xRightTime
	end if
	xLeftTime = cint(left(xMotoTime,2)) - cint(left(xTasiTime,2)) - cint(xKurisage)
	
	if xLeftTime < 0 then
		xLeftTime = 24 + cint(xLeftTime)
	end if	
	
	if cint(xLeftTime) = 0 and cint(xRightTime) = 0 then
		if xFromFlg = true then
			afGetTime = right("00" & xLeftTime,2) & right("00" & xRightTime,2)
		else
			afGetTime = "2400"
		end if
	else
		afGetTime = right("00" & xLeftTime,2) & right("00" & xRightTime,2)
	end if
    
End function
%>

<%
function afSetKintaiTime(byval xHikakuMotoFromTime,byval xHikakuMotoToTime,byval xHikakuSakiFromTime,byval xHikakuSakiToTime,byref xCnt)
'************************************************************************
'*  関数名　　: Public Function afSetKintaiTime()
'*  版数　　　: 001
'*  機能概要　: 勤怠登録ﾃﾞｰﾀを一時配列に挿入する
'*  引数　　　: xHikakuMotoFromTime 分割元のFrom ,xHikakuMotoToTime 分割元のTo ,xHikakuSakiFromTime 分割する休憩時間のFrom ,xHikakuSakiToTime 分割する休憩時間のTo
'*  戻り値　　: xCnt:現在の配列Maxｲﾝﾃﾞｯｸｽ
'*  備考　　　: 
'*  更新履歴　: 2010/04/22 Rev 10.4.22 新規作成 by tamura
'************************************************************************
Dim xRightTime
Dim xLeftTime
Dim xKurisage
	
	if xCnt <> 0 then
		xCnt = xCnt + 1
		Redim Preserve agKintaiFromTbl(xCnt)
		Redim Preserve agKintaiToTbl(xCnt)
	end if
	
	if cint(xHikakuMotoFromTime) <> cint(xHikakuMotoToTime) then
		if xHikakuMotoFromTime < xHikakuMotoToTime then	'出勤 9:00 退勤 18:00 休憩1開始 12:00 休憩1終了 13:00 の場合
			if cint(xHikakuMotoFromTime) <> cint(xHikakuSakiFromTime) then
				agKintaiFromTbl(xCnt) = xHikakuMotoFromTime
				agKintaiToTbl(xCnt) = xHikakuSakiFromTime
			end if
			xCnt = xCnt + 1
			Redim Preserve agKintaiFromTbl(xCnt)
			Redim Preserve agKintaiToTbl(xCnt)
			agKintaiFromTbl(xCnt) = xHikakuSakiToTime
			agKintaiToTbl(xCnt) = xHikakuMotoToTime
		else '出勤 22:00 退勤 09:00 の場合 (日またぎ)
			if cint(xHikakuMotoFromTime) < cint(xHikakuSakiFromTime) and 2400 >= cint(xHikakuSakiFromTime) then 
			'休憩1開始が出勤日と同じ場合
				if xHikakuMotoFromTime <> xHikakuSakiFromTime then
				'比較元と休憩開始が違う場合
					agKintaiFromTbl(xCnt) = xHikakuMotoFromTime
					agKintaiToTbl(xCnt) = xHikakuSakiFromTime
				
					if 2400 = cint(xHikakuSakiToTime) then
						xCnt = xCnt + 1
						Redim Preserve agKintaiFromTbl(xCnt)
						Redim Preserve agKintaiToTbl(xCnt)
						agKintaiFromTbl(xCnt) = "0000"
						agKintaiToTbl(xCnt) = xHikakuMotoToTime
					else
						xCnt = xCnt + 1
						Redim Preserve agKintaiFromTbl(xCnt)
						Redim Preserve agKintaiToTbl(xCnt)
						agKintaiFromTbl(xCnt) = xHikakuSakiToTime
						'if 2400 >= xHikakuSakiToTime then
						if 2400 > xHikakuSakiToTime then
							agKintaiToTbl(xCnt) = "2400"
											
							xCnt = xCnt + 1
							Redim Preserve agKintaiFromTbl(xCnt)
							Redim Preserve agKintaiToTbl(xCnt)
							agKintaiFromTbl(xCnt) = "0000"
							agKintaiToTbl(xCnt) = xHikakuMotoToTime
						else
							agKintaiToTbl(xCnt) = xHikakuMotoToTime
						end if
					end if
				else
				'比較元と休憩開始が一緒の場合
					xCnt = xCnt + 1
					Redim Preserve agKintaiFromTbl(xCnt)
					Redim Preserve agKintaiToTbl(xCnt)
					agKintaiFromTbl(xCnt) = "0000"
					agKintaiToTbl(xCnt) = xHikakuMotoToTime
				end if
			else
			'休憩1開始が出勤日の翌日の場合
				agKintaiFromTbl(xCnt) = xHikakuMotoFromTime
				agKintaiToTbl(xCnt) = "2400"
								
				xCnt = xCnt + 1
				Redim Preserve agKintaiFromTbl(xCnt)
				Redim Preserve agKintaiToTbl(xCnt)
				if cint(xHikakuSakiFromTime) = 0 then
				'休憩1開始が0の場合
					agKintaiFromTbl(xCnt) = xHikakuSakiToTime
					agKintaiToTbl(xCnt) = xHikakuMotoToTime
				else
					agKintaiFromTbl(xCnt) = "0000"
					agKintaiToTbl(xCnt) = xHikakuSakiFromTime
					if cint(xHikakuSakiToTime) < cint(xHikakuMotoToTime) then
					'休憩1終了が退勤時間と違う場合 (一緒の場合はなし)
						xCnt = xCnt + 1
						Redim Preserve agKintaiFromTbl(xCnt)
						Redim Preserve agKintaiToTbl(xCnt)
						agKintaiFromTbl(xCnt) = xHikakuSakiToTime
						agKintaiToTbl(xCnt) = xHikakuMotoToTime
					end if
				end if
			end if
		end if
	else
	'出勤時間と退勤時間が一緒の場合
		agKintaiFromTbl(xCnt) = 0
		agKintaiToTbl(xCnt) = xHikakuSakiFromTime
							
		xCnt = xCnt + 1
		Redim Preserve agKintaiFromTbl(xCnt)
		Redim Preserve agKintaiToTbl(xCnt)
		agKintaiFromTbl(xCnt) = xHikakuSakiToTime
		agKintaiToTbl(xCnt) = 2400
	end if
    
End function
%>
<%
function afGetTaisyoTime(byval xCount,byval xHikakuSakiFromTime,byval xHikakuSakiToTime,byref xTaisyoCnt)
'************************************************************************
'*  関数名　　: Public Function afGetTaisyoTime()
'*  版数　　　: 001
'*  機能概要　: 分割ﾃﾞｰﾀの分割対象となるｲﾝﾃﾞｯｸｽを求める (勤怠登録一時ﾃﾞｰﾀの使用しないｲﾝﾃﾞｯｸｽ)
'*  引数　　　: xCount 勤怠登録一時ﾃﾞｰﾀの現在Maxｲﾝﾃﾞｯｸｽ , xHikakuSakiFromTime 分割対象の休憩時間From , xHikakuSakiToTime 分割対象の休憩時間To
'*  戻り値　　: xTaisyoCnt:求める分割対象ｲﾝﾃﾞｯｸｽ
'*  備考　　　: 
'*  更新履歴　: 2010/04/22 Rev 10.4.22 新規作成 by tamura
'************************************************************************
Dim xRightTime
Dim xLeftTime
Dim xKurisage
Dim xxIndex	
Dim xxKintaiDelIndex
Dim xxKintaiDelFlg
	
	for xxIndex = 0 to xCount
		xxKintaiDelFlg = false
		if agKintaiDelTbl(0) <> "" then
			for xxKintaiDelIndex = 0 to Ubound(agKintaiDelTbl,1)
			'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ確認
				if cint(agKintaiDelTbl(xxKintaiDelIndex)) = xxIndex then
					xxKintaiDelFlg = true
					exit for
				end if
			next
		end if
		if xxKintaiDelFlg = false then
			if cint(agKintaiFromTbl(xxIndex)) <= cint(xHikakuSakiFromTime) and cint(agKintaiToTbl(xxIndex)) >= cint(xHikakuSakiFromTime) and cint(agKintaiFromTbl(xxIndex)) <= cint(xHikakuSakiToTime) and cint(agKintaiToTbl(xxIndex)) >= cint(xHikakuSakiToTime) then
				xTaisyoCnt = xxIndex
				exit for
			end if
		end if
	next
	
	redim preserve agKintaiDelTbl(agKintaiDelIndex)
	agKintaiDelTbl(agKintaiDelIndex) = xTaisyoCnt
	agKintaiDelIndex = agKintaiDelIndex + 1
	
End function
%>

<%
function afGetKintaiSortData()
'************************************************************************
'*  関数名　　: Public Function afGetKintaiSortData()
'*  版数　　　: 001
'*  機能概要　: 勤怠登録ﾃﾞｰﾀの並び替えを行う
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　: 差異のみ用
'*  更新履歴　: 2010/04/22 Rev 10.4.22 新規作成 by tamura
'************************************************************************
Dim xSortIndex		'勤怠登録一時ﾃﾞｰﾀ並び替え後のｲﾝﾃﾞｯｸｽ
Dim xZenTorokuFrom	'前配列ｾｯﾄﾃﾞｰﾀ(並び替え用)
Dim xIdx
Dim xIdx2
Dim xHikakuFrom		'比較From(並び替え用)
Dim xHikakuIndex
Dim xxIndex	
Dim xxKintaiDelIndex
Dim xxKintaiDelFlg

Dim xFlg			'true データ有、 false データ無 (全て削除時用)
	
	redim agKintaiSortFromTbl(0)
	redim agKintaiSortToTbl(0)
	xSortIndex = 0
	xZenTorokuFrom = -1
	xFlg = false
	'シフトデータに合わせ、To時間が2400のものをワークの実績出勤時間1に登録する
	for xIdx = 0 to Ubound(agKintaiFromTbl,1)
		xxKintaiDelFlg = false
		if agKintaiDelTbl(0) <> "" then
			for xxKintaiDelIndex = 0 to Ubound(agKintaiDelTbl,1)
			'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ確認
				if cint(agKintaiDelTbl(xxKintaiDelIndex)) = xIdx then
					xxKintaiDelFlg = true
					exit for
				end if
			next
		end if
		if xxKintaiDelFlg = false then
			xFlg = true
			if cint(agKintaiToTbl(xIdx)) = 2400 then
				agKintaiSortFromTbl(0) = agKintaiFromTbl(xIdx)
				agKintaiSortToTbl(0) = agKintaiToTbl(xIdx)
				xSortIndex = xSortIndex +1
				exit for
			end if
		end if
	next
	
	'並び替え
	for xIdx = 0 to Ubound(agKintaiFromTbl,1)
		xHikakuFrom = "9999"
		for xIdx2 = 0 to Ubound(agKintaiFromTbl,1)
			xxKintaiDelFlg = false
			if agKintaiDelTbl(0) <> "" then
				for xxKintaiDelIndex = 0 to Ubound(agKintaiDelTbl,1)
				'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ確認
					if cint(agKintaiDelTbl(xxKintaiDelIndex)) = xIdx2 then
						xxKintaiDelFlg = true
						exit for
					end if
				next
			end if
			if xxKintaiDelFlg = false then
				if (cint(agKintaiFromTbl(xIdx2)) < cint(xHikakuFrom)) and (cint(agKintaiFromTbl(xIdx2)) > cint(xZenTorokuFrom)) then
					xHikakuFrom = agKintaiFromTbl(xIdx2)
					xHikakuIndex = xIdx2
				end if
			end if
		next
		if xFlg = true then	'データがある場合(全て削除されている場合考慮)のみ
			if (agKintaiSortFromTbl(0) = "" or cint(agKintaiSortFromTbl(0))) <> cint(agKintaiFromTbl(xHikakuIndex)) and cint(agKintaiFromTbl(xHikakuIndex)) > cint(xZenTorokuFrom) then
				redim preserve agKintaiSortFromTbl(xSortIndex)
				redim preserve agKintaiSortToTbl(xSortIndex)
				agKintaiSortFromTbl(xSortIndex) = agKintaiFromTbl(xHikakuIndex)
				agKintaiSortToTbl(xSortIndex) = agKintaiToTbl(xHikakuIndex)
				xSortIndex = xSortIndex +1
				xZenTorokuFrom = agKintaiFromTbl(xHikakuIndex)
			end if
		end if
	next
	
	if Ubound(agKintaiFromTbl,1) = 0 then
		agKintaiSortFromTbl(0) = agKintaiFromTbl(0)
		agKintaiSortToTbl(0) = agKintaiToTbl(0)
	end if
	
End function
%>
<%
function afSetKintaiDataToagInsData()
'************************************************************************
'*  関数名　　: Public Function afSetKintaiDataToagInsData()
'*  版数　　　: 001
'*  機能概要　: 勤怠登録一時ﾃﾞｰﾀをagInsDataの配列にｾｯﾄする
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　: 
'*  更新履歴　: 2010/04/22 Rev 10.4.22 新規作成 by tamura
'************************************************************************
'勤怠ﾃﾞｰﾀ配列(agKintaiFromTbl())を 登録配列(agInsData())に挿入
Dim xKintaiDataIndex	'勤怠登録ﾃﾞｰﾀ配列ループのインデックス
Dim xKintaiDelIndex		'勤怠登録ﾃﾞｰﾀ使用しないインデックス配列ループのインデックス
Dim xKintaiDelFlg		'勤怠登録ﾃﾞｰﾀ使用しないインデックス可否
Dim xKintaiInsIndex		'勤怠登録ﾃﾞｰﾀ実数
Dim xKeisan1			'一時計算用
Dim xKeisan2			'一時計算用
Dim xKeisan3			'一時計算用
Dim xYoteiKei
	
	xKintaiInsIndex = 0
	xKeisan1 = 0
	xKeisan2 = 0
	xKeisan3 = 0
	xYoteiKei = 0
	
	if request("chkSai") = "on" then
		for xKintaiDataIndex = 0 to Ubound(agKintaiSortFromTbl,1)
		'勤怠登録ﾃﾞｰﾀ並び替え後配列(不要なﾃﾞｰﾀは省いてある)ループ
			'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽでない場合登録
'			if xKintaiInsIndex < 9 then
'				xKintaiDelFlg = false
'				if agKintaiDelTbl(0) <> "" then
'					for xKintaiDelIndex = 0 to Ubound(agKintaiDelTbl,1)
'					'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ確認
'						if agKintaiDelTbl(xKintaiDelIndex) = xKintaiDataIndex then
'							xKintaiDelFlg = true
'							'exit for
'						end if
'					next
'				end if
'				if xKintaiDelFlg = false then
					if xKintaiInsIndex < 9 then
						agInsData(14 + xKintaiInsIndex*4,0) = agKintaiSortFromTbl(xKintaiDataIndex)
						agInsData(15 + xKintaiInsIndex*4,0) = agKintaiSortToTbl(xKintaiDataIndex)
						xKintaiInsIndex = xKintaiInsIndex + 1
				
						'実績時間集計
						xKeisan1 = cint(right(agKintaiSortToTbl(xKintaiDataIndex),2)) - cint(right(agKintaiSortFromTbl(xKintaiDataIndex),2))
						xKeisan2 = cint(left(agKintaiSortToTbl(xKintaiDataIndex),2)) - cint(left(agKintaiSortFromTbl(xKintaiDataIndex),2))
						if xKeisan1 < 0 then
							xKeisan3 = 1
							xKeisan1 = 60 + xKeisan1
						else
							xKeisan3 = 0
						end if
										
						xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) 
					else
						agInsData(49,0) = 1	'実績ﾃﾞｰﾀ表示不可
					end if
'				end if
'			end if
		next
	else
		for xKintaiDataIndex = 0 to Ubound(agKintaiFromTbl,1)
		'勤怠登録ﾃﾞｰﾀ配列ループ
			if xKintaiInsIndex < 9 then
				xKintaiDelFlg = false
				if agKintaiDelTbl(0) <> "" then
					for xKintaiDelIndex = 0 to Ubound(agKintaiDelTbl,1)
					'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ確認
						if agKintaiDelTbl(xKintaiDelIndex) = xKintaiDataIndex then
							xKintaiDelFlg = true
							'exit for
						end if
					next
				end if
				if xKintaiDelFlg = false then
				'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽでない場合登録
					agInsData(14 + xKintaiInsIndex*4,0) = agKintaiFromTbl(xKintaiDataIndex)
					agInsData(15 + xKintaiInsIndex*4,0) = agKintaiToTbl(xKintaiDataIndex)
					xKintaiInsIndex = xKintaiInsIndex + 1
					
					'実績時間集計
					xKeisan1 = cint(right(agKintaiToTbl(xKintaiDataIndex),2)) - cint(right(agKintaiFromTbl(xKintaiDataIndex),2))
					xKeisan2 = cint(left(agKintaiToTbl(xKintaiDataIndex),2)) - cint(left(agKintaiFromTbl(xKintaiDataIndex),2))
					if xKeisan1 < 0 then
						xKeisan3 = 1
						xKeisan1 = 60 + xKeisan1
					else
						xKeisan3 = 0
					end if
					
					xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) 			
					'xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) + (ccur(cint(left(agKintaiToTbl(xKintaiDataIndex),2)) * 60 + cint(right(agKintaiToTbl(xKintaiDataIndex),2))) / 60)
					
				end if
			else
				agInsData(49,0) = 1	'実績ﾃﾞｰﾀ表示不可
			end if
		next
	end if
	
	agInsData(51,0) = xYoteiKei
	
End function
%>
<%
function afDelKintaiShiftSameData()
'************************************************************************
'*  関数名　　: Public Function afDelKintaiShiftSameData()
'*  版数　　　: 001
'*  機能概要　: 差異ﾃﾞｰﾀ以外を削除
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　: 
'*  更新履歴　: 2010/04/22 Rev 10.4.22 新規作成 by tamura
'************************************************************************
	'勤怠ﾃﾞｰﾀ配列(agKintaiFromTbl())を 登録配列(agInsData())に挿入
	Dim xStr	
	Dim xIdex
	
On Error Resume Next

	afDelKintaiShiftSameData = false
	
	xStr = "DELETE FROM SVE_ｼﾌﾄ予定実績表"
	xStr = xStr & " FROM SVE_ｼﾌﾄ予定実績表"
	xStr = xStr & " INNER JOIN SVE_ｼﾌﾄ予定実績表 AS SVE_ｼﾌﾄ予定実績表2 "
	xStr = xStr & " ON SVE_ｼﾌﾄ予定実績表.SESSIONID = SVE_ｼﾌﾄ予定実績表2.SESSIONID "
	xStr = xStr & " AND SVE_ｼﾌﾄ予定実績表.作成日時 = SVE_ｼﾌﾄ予定実績表2.作成日時 "
	xStr = xStr & " AND SVE_ｼﾌﾄ予定実績表.企業CD = SVE_ｼﾌﾄ予定実績表2.企業CD "
	xStr = xStr & " AND SVE_ｼﾌﾄ予定実績表.店舗CD = SVE_ｼﾌﾄ予定実績表2.店舗CD "
	xStr = xStr & " AND SVE_ｼﾌﾄ予定実績表.部署CD = SVE_ｼﾌﾄ予定実績表2.部署CD "
	xStr = xStr & " AND SVE_ｼﾌﾄ予定実績表.社員CD = SVE_ｼﾌﾄ予定実績表2.社員CD "
	xStr = xStr & " AND SVE_ｼﾌﾄ予定実績表.年月日 = SVE_ｼﾌﾄ予定実績表2.年月日 "
	for xIdex = 1 to 9
		xStr = xStr & " AND SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ出勤時間" & xIdex & " = SVE_ｼﾌﾄ予定実績表2.実績出勤時間" & xIdex & " "
		xStr = xStr & " AND SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ退勤時間" & xIdex & " = SVE_ｼﾌﾄ予定実績表2.実績退勤時間" & xIdex & " "
	next
	xStr = xStr & " WHERE  SVE_ｼﾌﾄ予定実績表.SESSIONID ='" & agstrSessionID & "'"
	xStr = xStr & " AND  SVE_ｼﾌﾄ予定実績表.作成日時 ='" & agstrSystemdate & "'"
	
	objConn.EXECUTE xStr

	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
	    call csOutputLogTxt(err.number, "afDelKintaiShiftSameData(keisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end if
	
	afDelKintaiShiftSameData = true
	
End function
%>

<%
function afSetOenDelData(byval xHikakuSakiFromTime,byval xHikakuSakiToTime,byref xCnt)
'************************************************************************
'*  関数名　　: Public Function afSetOenDelData()
'*  版数　　　: 001
'*  機能概要　: 勤怠ﾃﾞｰﾀから応援ﾃﾞｰﾀの分を省く
'*  引数　　　: xHikakuSakiFromTime 応援ﾃﾞｰﾀFrom , xHikakuSakiToTime 応援ﾃﾞｰﾀTo 
'*  戻り値　　: xCnt:分割対象ｲﾝﾃﾞｯｸｽ
'*  備考　　　: 
'*  更新履歴　: 2010/04/22 Rev 10.4.22 新規作成 by tamura
'************************************************************************
Dim xxIndex	
Dim xxKintaiDelIndex
Dim xxKintaiDelFlg

Dim xxKariFrom
Dim xxKariTo
	
	for xxIndex = 0 to ubound(agKintaiFromTbl,1)
		xxKintaiDelFlg = false
		if agKintaiDelTbl(0) <> "" then
			for xxKintaiDelIndex = 0 to Ubound(agKintaiDelTbl,1)
			'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ確認
				if agKintaiDelTbl(xxKintaiDelIndex) = xxIndex then
					xxKintaiDelFlg = true
					exit for
				end if
			next
		end if
		
		if xxKintaiDelFlg = false then
			xxKariFrom = agKintaiFromTbl(xxIndex)
			xxKariTo = agKintaiToTbl(xxIndex)
	
			if cint(xxKariFrom) <= cint(xHikakuSakiFromTime) and cint(xxKariTo) >= cint(xHikakuSakiFromTime) then
				redim preserve agKintaiDelTbl(agKintaiDelIndex)
				agKintaiDelTbl(agKintaiDelIndex) = xxIndex
				agKintaiDelIndex = agKintaiDelIndex + 1
				if xxKariTo >= xHikakuSakiToTime then
					if (cint(xxKariFrom) = cint(xHikakuSakiFromTime) and cint(xxKariTo) = cint(xHikakuSakiToTime)) then
					else
						if (cint(xxKariFrom) = cint(xHikakuSakiFromTime) or cint(xxKariTo) = cint(xHikakuSakiToTime)) then
							if xxKariFrom = xHikakuSakiFromTime then
								xCnt = xCnt + 1
								Redim Preserve agKintaiFromTbl(xCnt)
								Redim Preserve agKintaiToTbl(xCnt)
								agKintaiFromTbl(xCnt) = xHikakuSakiToTime
								agKintaiToTbl(xCnt) = xxKariTo
							else
								xCnt = xCnt + 1
								Redim Preserve agKintaiFromTbl(xCnt)
								Redim Preserve agKintaiToTbl(xCnt)
								agKintaiFromTbl(xCnt) = xxKariFrom
								agKintaiToTbl(xCnt) = xHikakuSakiFromTime
							end if
						else
							xCnt = xCnt + 1
							Redim Preserve agKintaiFromTbl(xCnt)
							Redim Preserve agKintaiToTbl(xCnt)
							agKintaiFromTbl(xCnt) = xxKariFrom
							agKintaiToTbl(xCnt) = xHikakuSakiFromTime
						
							xCnt = xCnt + 1
							Redim Preserve agKintaiFromTbl(xCnt)
							Redim Preserve agKintaiToTbl(xCnt)
							agKintaiFromTbl(xCnt) = xHikakuSakiToTime
							agKintaiToTbl(xCnt) = xxKariTo
						end if
					end if
				else
					if cint(xxKariFrom) <> cint(xHikakuSakiFromTime) then
						xCnt = xCnt + 1
						Redim Preserve agKintaiFromTbl(xCnt)
						Redim Preserve agKintaiToTbl(xCnt)
						agKintaiFromTbl(xCnt) = xxKariFrom
						agKintaiToTbl(xCnt) = xHikakuSakiFromTime
					end if
				end if
			elseif cint(xxKariFrom) <= cint(xHikakuSakiToTime) and cint(xxKariTo) >= cint(xHikakuSakiToTime) then
				redim preserve agKintaiDelTbl(agKintaiDelIndex)
				agKintaiDelTbl(agKintaiDelIndex) = xxIndex
				agKintaiDelIndex = agKintaiDelIndex + 1
				if cint(xxKariFrom) <= cint(xHikakuSakiFromTime) then
				'実質入ってこない 上部分で処理
					xCnt = xCnt + 1
					Redim Preserve agKintaiFromTbl(xCnt)
					Redim Preserve agKintaiToTbl(xCnt)
					agKintaiFromTbl(xCnt) = xxKariFrom
					agKintaiToTbl(xCnt) = xHikakuSakiFromTime
					
					xCnt = xCnt + 1
					Redim Preserve agKintaiFromTbl(xCnt)
					Redim Preserve agKintaiToTbl(xCnt)
					agKintaiFromTbl(xCnt) = xHikakuSakiToTime
					agKintaiToTbl(xCnt) = xxKariTo
				else
					if cint(xxKariTo) <> cint(xHikakuSakiToTime) then
						xCnt = xCnt + 1
						Redim Preserve agKintaiFromTbl(xCnt)
						Redim Preserve agKintaiToTbl(xCnt)
						agKintaiFromTbl(xCnt) = xHikakuSakiToTime
						agKintaiToTbl(xCnt) = xxKariTo
					end if
				end if
			elseif cint(xxKariFrom) > cint(xHikakuSakiFromTime) and cint(xxKariTo) < cint(xHikakuSakiToTime) then
				redim preserve agKintaiDelTbl(agKintaiDelIndex)
				agKintaiDelTbl(agKintaiDelIndex) = xxIndex
				agKintaiDelIndex = agKintaiDelIndex + 1
			end if
		end if
	next
		
End function
%>

<%
function afSetFotJikanbetuSumData(apstrKaisiTime,aplngNinjiKigyoCd)
'************************************************************************
'*  関数名　　: afSetFotJikanbetuSumData() 
'*  版数　　　: 001
'*  機能概要　: 合計ﾌｯﾀｰ(来客予定人数・売上予算(千円))データセット
'*  引数　　　: apstrKaisiTime 開始時間
'*  戻り値　　: True:適切,False:不適切
'*  備考　　　: 
'*  更新履歴　: 2010/04/22 Rev 10.4.22 新規作成 by tamura
'************************************************************************
	Dim agstrSQL				'検索SQL文
	Dim xLoopIndex
	Dim xJinjiIndex
	
	afSetFotJikanbetuSumData = false
	
	On Error Resume Next

	xLoopIndex = 0
	xJinjiIndex = 0
	agstrSQL = " UPDATE SVE_ｼﾌﾄ予定実績表 SET "
	for xLoopIndex = 0 to 23
		if xLoopIndex + cint(apstrKaisiTime) > 23 then
			xJinjiIndex = xLoopIndex + cint(apstrKaisiTime) - 24
		else
			xJinjiIndex = xLoopIndex + cint(apstrKaisiTime)
		end if
		if xLoopIndex = 0 then
			agstrSQL = agstrSQL & " 来客人数_時間別" & xLoopIndex & " = ISNULL(A_日別時間売上F_" & xJinjiIndex & ".客数,0) "
		else
			agstrSQL = agstrSQL & "," & " 来客人数_時間別" & xLoopIndex & " = ISNULL(A_日別時間売上F_" & xJinjiIndex & ".客数,0) "
		end if	
		agstrSQL = agstrSQL & "," & " 売上実績_時間別" & xLoopIndex & " = ISNULL(A_日別時間売上F_" & xJinjiIndex & ".金額,0) "
	next
	agstrSQL = agstrSQL & " FROM SVE_ｼﾌﾄ予定実績表 "
	for xLoopIndex = 0 to 23
		if xLoopIndex + cint(apstrKaisiTime) > 23 then
			xJinjiIndex = xLoopIndex + cint(apstrKaisiTime) - 24
		else
			xJinjiIndex = xLoopIndex + cint(apstrKaisiTime)
		end if
		agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,店舗CD,MAX(客数) 客数,MAX(金額) 金額,年月日 FROM "
		agstrSQL = agstrSQL & " (SELECT 企業CD,店舗CD,"
		if agintSyuturyokuJikanKbn = "0" then
		'精算時間
			agstrSQL = agstrSQL & " SUM(S客数) 客数,SUM(S金額) 金額 "
		else
		'オーダー時間
			agstrSQL = agstrSQL & " SUM(O客数) 客数,SUM(O金額) 金額 "
		end if
		agstrSQL = agstrSQL & " ,時間,売上日 AS 年月日 "
		agstrSQL = agstrSQL & " FROM A_日別時間売上F "
		agstrSQL = agstrSQL & " WHERE 時間 = " & (xJinjiIndex)
		agstrSQL = agstrSQL & " AND 企業CD = " & aplngNinjiKigyoCd 
		If CStr(Request("hidSearchType")) = "0" Then
			agstrSQL = agstrSQL & " AND 売上日 = '" & agstrNengetu & "'"
		else
			agstrSQL = agstrSQL & " AND 売上日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
		end if
		agstrSQL = agstrSQL & " GROUP BY 企業CD,店舗CD,時間,売上日) A_日別時間売上F "
		agstrSQL = agstrSQL & " WHERE 時間 = " & (xJinjiIndex)
		agstrSQL = agstrSQL & " AND 企業CD = " & aplngNinjiKigyoCd 
		If CStr(Request("hidSearchType")) = "0" Then
			agstrSQL = agstrSQL & " AND 年月日 = '" & agstrNengetu & "'"
		else
			agstrSQL = agstrSQL & " AND 年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
		end if
		agstrSQL = agstrSQL & " GROUP BY 企業CD,店舗CD,年月日 ) A_日別時間売上F_" & xJinjiIndex
		agstrSQL = agstrSQL & " ON SVE_ｼﾌﾄ予定実績表.企業CD = A_日別時間売上F_" & xJinjiIndex & ".企業CD "
		agstrSQL = agstrSQL & " AND SVE_ｼﾌﾄ予定実績表.店舗CD = A_日別時間売上F_" & xJinjiIndex & ".店舗CD "
		agstrSQL = agstrSQL & " AND SVE_ｼﾌﾄ予定実績表.年月日 = SUBSTRING(A_日別時間売上F_" & xJinjiIndex & ".年月日,1,4) + SUBSTRING(A_日別時間売上F_" & xJinjiIndex & ".年月日,6,2) + SUBSTRING(A_日別時間売上F_" & xJinjiIndex & ".年月日,9,2) "
	next
	agstrSQL = agstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "' "
	agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSystemdate & "' "
	agstrSQL = agstrSQL & " AND SVE_ｼﾌﾄ予定実績表.企業CD = " & aplngNinjiKigyoCd 
	
	
	objConn.EXECUTE agstrSQL
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
	    call csOutputLogTxt(err.number, "afSetFotJikanbetuSumData(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end if

	afSetFotJikanbetuSumData = true
	
end function
%>
<%
Sub asSetOutputKigyo()
'************************************************************************
'*  関数名　　: Sub asSetOutputKigyo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業の設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/22 Ver 001 新規作成 by tamura
'************************************************************************
Dim xKigyoCd 
Dim xIndex
Dim xTenpoTbl
Dim apstrKigyoCdCsv

	xKigyoCd = ""
	xIndex = 0

	if Session("PROCID") <> "GER100" then
		if Request("selKigyo") = "" or Request("selKigyo") = 0 then
		'企業選択なし
			If ((Request("selTenpo") = "0") Or (InStr(Request("selTenpo") , "NOSELECT") <> 0)) Then
			'店舗選択なし
				xTenpoTbl = split(replace(apstrTempTenpoCd,"'",""),",")
			else
			'店舗選択あり
				xTenpoTbl = split(request("selTenpo"),",")
			end if
			for xIndex = 0 to ubound(xTenpoTbl)
				if xKigyoCd <> left(Trim(xTenpoTbl(xIndex)),8) then
					xKigyoCd = left(Trim(xTenpoTbl(xIndex)),8)
					if apstrKigyoCdCsv <> "" then
						'企業選択なしの場合 0→""に変換
						if apstrKigyoCdCsv = "0" then
							apstrKigyoCdCsv = ""
						else		
							apstrKigyoCdCsv = apstrKigyoCdCsv & ","
						end if			
					end if
					apstrKigyoCdCsv = apstrKigyoCdCsv & xKigyoCd
				end if
			next
			aparrKigyoCdLoopTbl = Split(cstr(apstrKigyoCdCsv),",")	
		else
		'企業選択あり
			aparrKigyoCdLoopTbl = split(Request("selKigyo"),",")
		end if
	else
		aparrKigyoCdLoopTbl = Split(aglngKigyoCd,",")
	end if
	
End Sub
%>

<%
function afDelKintaiShiftTimeZeroData()
'************************************************************************
'*  関数名　　: Public Function afDelKintaiShiftTimeZeroData()
'*  版数　　　: 001
'*  機能概要　: ｼﾌﾄ時間 0 かつ 実績時間 0 のデータ削除
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　: 
'*  更新履歴　: 2010/04/22 Rev 10.4.22 新規作成 by tamura
'************************************************************************
	Dim xStr	
	Dim xIdex
	
On Error Resume Next

	afDelKintaiShiftTimeZeroData = false
	
	xStr = "DELETE FROM SVE_ｼﾌﾄ予定実績表"
	xStr = xStr & " FROM SVE_ｼﾌﾄ予定実績表"
	xStr = xStr & " WHERE  SVE_ｼﾌﾄ予定実績表.SESSIONID ='" & agstrSessionID & "'"
	xStr = xStr & " AND  SVE_ｼﾌﾄ予定実績表.作成日時 ='" & agstrSystemdate & "'"
	xStr = xStr & " AND  SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ時間 = 0 " 
	xStr = xStr & " AND  SVE_ｼﾌﾄ予定実績表.実績時間 = 0 "
	
	objConn.EXECUTE xStr

	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
	    call csOutputLogTxt(err.number, "afDelKintaiShiftTimeZeroData(keisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end if
	
	afDelKintaiShiftTimeZeroData = true
	
End function
%>
