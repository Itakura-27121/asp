<%@ Language=VBScript %>
<% option explicit%>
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
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : レポート表示
'*  備考        :
'*  更新履歴    : 2001/10/18 Ver 001 版数を001とする  by 宮城
'*              : 2010/03/24 Rev10.3.24 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能対応 by oisi
'*              : 2010/08/25 Rev 10.8.25 金額表示区分追加 by 樋野
'*              : 2011/04/25 Rev 11.4.25 金額赤字表示機能・ｶﾚﾝﾀﾞｰを追加 by 神田
'*              : Rev 12.12.21 検索条件項目追加（交通費、ｶｳﾝﾄ金額表示）
'*              :              金額表示項目の分析金額(売上基本)考慮
'*              :              仕入伝票の経費科目データを経費欄に表示
'*              :              プログラムIDチェック追加                by 高木
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
Dim agintErrorType
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgKensaku.removeAttribute("disabled");;
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}
-->
</script>
<%

Dim agvalTblData()		'検索結果データ
Dim agvalTblCnt			'検索結果データ
Dim agKigyoData()       '企業データ
Dim agKigyoCnt          '企業数

Dim agstrSessionID		'ｾｯｼｮﾝID
Dim agPROCID
Dim agstrWkTime			'作成日時
Dim agstrUserID			'ﾕｰｻﾞｰID
Dim agintKigyoCd		'企業CD
Dim agintTenpoKbn		'店舗区分（0：店舗 1:本部）
Dim agintLogonKigyoCd   'ﾛｸﾞｵﾝ企業
Dim apintError			'ｴﾗｰｺｰﾄﾞ

Dim apstrDefYear			    '初期表示年度
Dim apstrDefMonth			    '初期表示年月度
Dim apstrDefDay				    '初期表示年月日
Dim apstrKitenbi			    '基点日
Dim apstrLoopTenpoCdCSV			'ﾙｰﾌﾟ処理内店舗CDCSV

Dim agstrNengetu		'年月
Dim agstrDateF			'日付FROM
Dim agstrDateT			'日付TO
Dim agstrMonth			'対象月度
Dim agstrSQL			'SQL文
Dim agstrSysDate		'ｼｽﾃﾑ日付
Dim agstrShimebi()		'締め日
Dim aglngHasu			'端数処理
Dim agintBetu           '検索条件(0:業態別 1:地区別)
Dim agintKeihiHyoujiKbn	'経費表示区分(0:予算 1:実績)
Dim agintJinkenhiHyoujiKbn '人件費表示区分(0:勤怠 1:経費)
Dim agintMarumeKubun	' 丸め区分(0:四捨五入 1:切り上げ 2:切捨て)
Dim agintKingakuKbn		'金額表示区分(0:本部 1:店舗)
Dim apintKoutuuhi		'交通費表示(0:人件費に含む 1:表示しない)
Dim apintCountMoney		'ｶｳﾝﾄ金額(0:人件費に含む 1:表示しない)
Dim apstrMinusDispKbn	'帳票ﾏｲﾅｽ表示区分(0:-黒字 1:▲赤字)

'■ 定数宣言
Const P_CON_PROGRAMCHKID = "gfr03"	'プログラムIDチェック用文字列

	call Main


Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by 宮城
'*            : 2010/08/25 Rev 10.8.25 金額表示区分追加 by 樋野
'*			  : Rev 12.12.21 検索条件項目追加（交通費、ｶｳﾝﾄ金額表示）
'*			  :				 プログラムIDチェック追加				 by 高木
'************************************************************************
    Dim Idx

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus = 20
	Call csSetPGSTATUS_H()
	Call csSetPGSTATUS_Bar(2)
	'☆☆☆　Satus表示　☆☆☆☆

	'プログラムIDチェック
	If Not afProgramIDChk Then Exit Sub
	
	apcntStatus = 20

	agstrSysDate   = Left(cfSetDatetime(),10)   'ｼｽﾃﾑ日付
	agstrSessionID	= Request("hidSessionId")	'ｾｯｼｮﾝID
	agstrWkTime		= Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	agstrUserID		= Request("hidUserId")		'ﾕｰｻﾞｰID
	agintTenpoKbn	= Request("hidTenpoKbn")	'店舗区分
	agstrNengetu	= Request("Taisho_Year") & "/" & Request("Taisho_Month") & "/" & Request("Taisho_Day")
	agintBetu       = Request("hidBetu")		'検索条件
	agPROCID        = Right(Session("PROCID"),1)
	agintKeihiHyoujiKbn     = Request("hidKeihiHyoujiKbn")
	agintJinkenhiHyoujiKbn  = Request("hidJinkenhiHyoujiKbn")
	agintLogonKigyoCd       = Request("hidKigyoCd")   'ﾛｸﾞｵﾝ企業
	agvalTblCnt = 0
	'金額表示
	If CStr(Request("hidKingakuKbn")) = "1" Then
		agintKingakuKbn = 1
	Else
		agintKingakuKbn = 0
	End If
	'交通費表示
	If Cstr(Request("hidKoutuuhi")) = "1" Then
		apintKoutuuhi = 1
	Else
		apintKoutuuhi = 0
	End If
	'ｶｳﾝﾄ金額
	If Cstr(Request("hidCountMoney")) = "1" Then
		apintCountMoney = 1
	Else
		apintCountMoney = 0
	End If
	
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):DB接続ｴﾗｰ", "Error", "gar020")
		Call asErrorHTML(99)
		Exit Sub
	End If
	
	Call csSetPGSTATUS_Bar(3)
	
	If PG_KANSHI = "ON" Then
		' 操作監視履歴に開始を記録
		Call cfSrchWriteLog(False, agstrWkTime)
	End If
	
	Call csSetPGSTATUS_Bar(3)
	
	'検索条件の日付ﾃﾞｰﾀ取得
	If Not afGetHiduke Then
		Call asErrorHTML(apintError)
		Call cfCloseDatabase
		Exit Sub
	End If
	
	Call csSetPGSTATUS_Bar(3)
	
	'表示対象企業データ取得
	If Not afGetDispKigyoInfo() Then
		Call asErrorHTML(apintError)
		Call cfCloseDatabase
		Exit Sub
	End If

	'帳票ﾏｲﾅｽ表示区分取得
	If Not afGetMinusDisplayKbn() Then
		Call asErrorHTML(apintError)
		Call cfCloseDatabase
		Exit Sub
	End If

	Call csSetPGSTATUS_Bar(3)
	
    For idx = 0 to UBound(agKigyoData,2)
		agintKigyoCd = agKigyoData(0,idx)		'選択企業
		
	    '締日取得
	    if not afGetShimebi then
			Call asErrorHTML(apintError)
	        Call cfCloseDatabase
	        exit sub
	    End If
		
	    '丸め区分を取得
	    If Not afGetSonekiKihon Then
			Call asErrorHTML(apintError)
	        Call cfCloseDatabase
	        exit sub
	    End If
	    
	    If Not afGetData  Then
			Call asErrorHTML(apintError)
	        Call cfCloseDatabase
	        exit sub
	    End If
		
    Next
    
	Call csSetPGSTATUS_Bar(3)
    
    '企業CDL,企業名称L,企業名称R更新
	If Not afUpdateWorkDataDisplayName Then
		Call asErrorHTML(apintError)
	    Call cfCloseDatabase
	    exit sub
	End If
	
	If agvalTblCnt = 0 Then
		agintErrorType = 0
		Call asMsgHTML("検索データはありませんでした","")
	    Call cfCloseDatabase
	    ' ステータス表示
	    Call csClsPGSTATUS()
	    exit sub
	End If
    
	Call csSetPGSTATUS_Bar(3)
	
	Call afOpenRpt
	
	'DB接続解除
	Call cfCloseDatabase
	
end sub
%>

<%
function afProgramIDChk()
'************************************************************************
'*  関数名		: function afProgramIDChk()
'*  機能概要	: プログラムIDチェック
'*  引数		: 無し
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: Rev 12.12.21 新規作成 by 高木 
'************************************************************************

	afProgramIDChk = false

	if left(Session("PROCID"),5) <> P_CON_PROGRAMCHKID then
		Call asErrorHTML(2)
		exit Function
	end if
	
	afProgramIDChk = true
		
End function
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴  : 2010/02/10 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempData()
	Dim xstrKessanM		'決算月
	Dim xstrKessanD		'決算日
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintDefDay		'初期日付
	Dim xintGetsudo
    Dim xTemp
	
On Error Resume Next
	
	afGetHiduke = False
	
	'企業データを取得
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , ISNULL(M_企業修正.売上初期日付, 0)"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & agintLogonKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetHiduke(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			apintError = 1
			Exit Function
	End Select
	
	'取得企業情報をセット
	xstrKessanD   = Right("00" & xarrTempData(1,0),2)	'決算日
	xstrKessanM   = Right("00" & xarrTempData(0,0),2)	'決算月
	xintNendoFlg  = CInt(xarrTempData(2,0))				'年度ﾌﾗｸﾞ
	xintGetudoFlg = CInt(xarrTempData(3,0))				'月度ﾌﾗｸﾞ
	xintDefDay    = CInt(xarrTempData(4,0))				'初期日付
	
	'基点日の算出
	Call csGetGetudo(agstrSysDate, xstrKessanD ,xintGetudoFlg, xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, xstrKessanD, xintGetudoFlg, apstrKitenbi, xTemp)
	
	'初期表示年月日を算出
	apstrDefDay = Format(DateAdd("d", (-1 * xintDefDay), agstrSysDate), "yyyy/mm/dd")
	'初期表示月度を算出
	Call csGetGetudo(apstrDefDay, xstrKessanD, xintGetudoFlg, apstrDefMonth)
	'初期表示年度を算出
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
	
	'正常終了
	afGetHiduke = True
End Function
%>

<%
Function afGetDispKigyoInfo()
'************************************************************************
'*  関数名　　: Function afGetKigyoInfo() 
'*  版数　　　: 001
'*  機能概要　: 表示対象企業情報配列の取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/02/10 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim aplngTenpoCnt
	Dim apstrTenpoData()
	Dim TenpoCSV
	
On Error Resume Next
	
	afGetDispKigyoInfo = False
	ReDim agKigyoData(1,0)
	
	'企業配列取得
	Select Case Session("PROCID")
		Case "gfr030"		'★通常
			'企業CD
			agKigyoData(0,0) = agintLogonKigyoCd
			
		Case "gfr031"		'★ｼﾞｰ機能
			If Request("selKigyoList") <> "0" Then
				'選択企業がある場合
				agKigyoData(0,0) = Request("selKigyoList")
			Else
				'選択企業がない場合
				Select Case cfGetKigyoR(agintLogonKigyoCd, apstrKitenbi, agintTenpoKbn, xintTempCnt, xarrTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afGetKigyo(crw.asp):企業配列取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
						apintError = SQL_NG
						Exit Function
					Case SQL_DATA_NONE,SQL_DATA_DEL
						apintError = 1
						Exit Function
				End Select
			
				For xIdx = 1 To xintTempCnt - 1
					Redim Preserve agKigyoData(1,xIdx-1)
					agKigyoData(0,xIdx-1) = xarrTempTbl(0,xIdx)
				Next
			End If
			
		Case "gfr032"		'★ｻﾞｰ機能
			If Request("selKigyoList") <> "0" Then
				'選択企業がある場合
				agKigyoData(0,0) = Request("selKigyoList")
			Else
				Select Case cfGetKigyoE(agintLogonKigyoCd, apstrKitenbi, agintTenpoKbn, xintTempCnt, xarrTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afGetKigyo(crw.asp):企業配列取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
						apintError = SQL_NG
						Exit Function
					Case SQL_DATA_NONE,SQL_DATA_DEL
						apintError = 1
						Exit Function
				End Select
				
				For xIdx = 1 To xintTempCnt - 1
					Redim Preserve agKigyoData(1,xIdx-1)
					agKigyoData(0,xIdx-1) = xarrTempTbl(0,xIdx)
				Next
			End If
			
		Case "gfr033"		'★SVR
			xSql = " SELECT DISTINCT M_店舗.企業CD FROM M_店舗, M_SVR担当店舗"
			xSql = xSql & " WHERE M_店舗.企業CD = M_SVR担当店舗.企業CD"
			xSql = xSql & " and M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
			xSql = xSql & " and M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = '" & agintLogonKigyoCd & "'"
			xSql = xSql & " and M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & agstrUserID & "'"
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(Err.Number, "afGetHiduke(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
					apintError = SQL_NG
					Exit Function
				Case SQL_DATA_NONE
					apintError = 1
					Exit Function
			End Select
			
			For xIdx = 0 To xintTempCnt - 1
				Redim Preserve agKigyoData(1,xIdx)
				agKigyoData(0,xIdx) = xarrTempTbl(0,xIdx)
			Next
			
	End Select
	
	'店舗配列取得
	TenpoCSV = ""
	Select Case cfGetTenpoCSV(agintLogonKigyoCd, agstrUserID, agintTenpoKbn, agPROCID, TenpoCSV, True, True, apstrKitenbi, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoM(crw.asp):店舗配列取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 1
			Exit Function
	End Select
	If TenpoCSV = "" Then
		apstrLoopTenpoCdCSV = 0
	Else
		apstrLoopTenpoCdCSV = TenpoCSV
	End If
	
	'正常終了
	afGetDispKigyoInfo = True
	
End Function
%>

<%
Function afGetMinusDisplayKbn()
'************************************************************************
'*  関数名　　: Function afGetMinusDisplayKbn() 
'*  版数　　　: 001
'*  機能概要　: 帳票ﾏｲﾅｽ表示区分の取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴  : 2011/04/25 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
	
	afGetMinusDisplayKbn = False
	
	xSql = ""
	xSql = xSql & "SELECT 帳票ﾏｲﾅｽ表示区分"
	xSql = xSql & "  FROM M_損益基本"
	xSql = xSql & " WHERE 企業CD = " & agintLogonKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetMinusDisplayKbn(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			apintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE
			apstrMinusDispKbn = "0"
			
		Case SQL_SUCCESS
			apstrMinusDispKbn = Cstr(xData(0,0))
			
	End Select

	afGetMinusDisplayKbn = True

End Function
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData()
'*  版数　　　: 001
'*  機能概要　: SQL分作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 宮城
'*            : 2006/03/26 Rev 6.3.28 帳票レイアウト変更に対応 by 安倍
'*            : 2010/08/25 Rev 10.8.25 金額表示区分追加 by 樋野
'*			  : Rev 12.12.21 検索条件項目追加（交通費、ｶｳﾝﾄ金額表示）
'*			  :				 金額表示項目の分析金額(売上基本)考慮
'*			  :				 仕入伝票の経費科目データを経費欄に表示   by 高木
'************************************************************************
	Dim apintidx
	Dim xCnt
	Dim apstrDateDiff

	afGetData = False
	xCnt=0

	on error resume next

	' 対象日数を取得
	apstrDateDiff = CLng(DateDiff("d", agstrDateF, agstrDateT)) + 1

	agstrSQL = "insert into SVF_日次損益表 "
	agstrSQL = agstrSQL & "     ( SESSIONID "
    agstrSQL = agstrSQL & " 	, 作成日時 "
    agstrSQL = agstrSQL & " 	, 企業CD "
    agstrSQL = agstrSQL & " 	, 企業CDL "
    agstrSQL = agstrSQL & " 	, 企業名称L "
    agstrSQL = agstrSQL & " 	, 企業名称R "
    agstrSQL = agstrSQL & " 	, 店舗CD "
    agstrSQL = agstrSQL & " 	, 店舗名称 "
    agstrSQL = agstrSQL & " 	, 業態地区CD "
    agstrSQL = agstrSQL & " 	, 業態地区名称 "
    agstrSQL = agstrSQL & " 	, 対象年月 "
    agstrSQL = agstrSQL & " 	, 年月日 "
    agstrSQL = agstrSQL & " 	, 純売上 "
    agstrSQL = agstrSQL & " 	, 純売上累計 "
    agstrSQL = agstrSQL & " 	, 伝票合計金額 "
    agstrSQL = agstrSQL & " 	, 伝票合計金額累計 "
    agstrSQL = agstrSQL & " 	, 人件費 "
    agstrSQL = agstrSQL & " 	, 人件費累計 "
    agstrSQL = agstrSQL & " 	, 予算金額 "
    agstrSQL = agstrSQL & " 	, 予算金額累計 "
    agstrSQL = agstrSQL & " 	, 週計区分 ) "
	'' 基本データ
	agstrSQL = agstrSQL & " select "
	agstrSQL = agstrSQL & " 	  W_基本.SESSIONID, W_基本.作成日時, W_基本.企業CD "
	agstrSQL = agstrSQL & " 	, 0 as 企業CDL, '' as 企業名称L, '' as 企業名称R "
	agstrSQL = agstrSQL & " 	, W_基本.店舗CD, W_基本.店舗名称, W_基本.業態地区CD, W_基本.業態地区名称 "
	agstrSQL = agstrSQL & " 	, W_基本.対象年月, W_基本.年月日 "
	agstrSQL = agstrSQL & "     , CASE W_基本.分析金額 "
	agstrSQL = agstrSQL & "			WHEN 0 THEN IsNull(W_売上.総売上, 0) + IsNull(W_売上.消費税, 0) "
	agstrSQL = agstrSQL & "     	WHEN 1 THEN IsNull(W_売上.総売上, 0) "
	agstrSQL = agstrSQL & "			WHEN 2 THEN IsNull(W_売上.純売上, 0) + IsNull(W_売上.消費税, 0) "
	agstrSQL = agstrSQL & "     	WHEN 3 THEN IsNull(W_売上.純売上, 0) "
	agstrSQL = agstrSQL & "     	ELSE IsNull(W_売上.総売上, 0) "
	agstrSQL = agstrSQL & "       END 純売上"
	agstrSQL = agstrSQL & "     , CASE W_基本.分析金額 "
	agstrSQL = agstrSQL & "			WHEN 0 THEN IsNull(W_売上累計.総売上累計, 0) + IsNull(W_売上累計.消費税累計, 0) "
	agstrSQL = agstrSQL & "     	WHEN 1 THEN IsNull(W_売上累計.総売上累計, 0) "
	agstrSQL = agstrSQL & "			WHEN 2 THEN IsNull(W_売上累計.純売上累計, 0) + IsNull(W_売上累計.消費税累計, 0) "
	agstrSQL = agstrSQL & "     	WHEN 3 THEN IsNull(W_売上累計.純売上累計, 0) "
	agstrSQL = agstrSQL & "     	ELSE IsNull(W_売上累計.総売上累計, 0) "
	agstrSQL = agstrSQL & "       END 純売上累計"
	agstrSQL = agstrSQL & "     , CASE WHEN (W_基本.分析金額 = 0 OR W_基本.分析金額 = 2) THEN "
	agstrSQL = agstrSQL & "     		IsNull(W_仕入.伝票合計金額, 0) + IsNull(W_仕入.伝票外税消費税金額, 0) "
	agstrSQL = agstrSQL & "     	ELSE "
	agstrSQL = agstrSQL & "     		IsNull(W_仕入.伝票合計金額, 0) "
	agstrSQL = agstrSQL & "       END 伝票合計金額 "
	agstrSQL = agstrSQL & "     , CASE WHEN (W_基本.分析金額 = 0 OR W_基本.分析金額 = 2) THEN "
	agstrSQL = agstrSQL & "     		IsNull(W_仕入累計.伝票合計金額累計, 0) + IsNull(W_仕入累計.伝票外税消費税金額累計, 0) "
	agstrSQL = agstrSQL & "     	ELSE "
	agstrSQL = agstrSQL & "     		IsNull(W_仕入累計.伝票合計金額累計, 0) "
	agstrSQL = agstrSQL & "       END 伝票合計金額累計 "
	agstrSQL = agstrSQL & " 	, isnull(W_人件費.人件費, 0) as 人件費 "
	agstrSQL = agstrSQL & " 	, isnull(W_人件費累計.人件費累計, 0) as 人件費累計 "
	agstrSQL = agstrSQL & " 	, isnull(W_経費.予算金額, 0) as 予算金額 "
	agstrSQL = agstrSQL & " 	, isnull(W_経費累計.予算金額累計, 0) as 予算金額累計 "
	agstrSQL = agstrSQL & " 	, W_基本.週計区分 "
	agstrSQL = agstrSQL & " from "
	agstrSQL = agstrSQL & " ( "
	agstrSQL = agstrSQL & " 	select '" & agstrSessionID & "' as SESSIONID, '" & agstrWkTime & "' as 作成日時, M_店舗.企業CD "
	agstrSQL = agstrSQL & " 		, 0 as 企業CDL, '' as 企業名称L, '' as 企業名称R "
	agstrSQL = agstrSQL & " 		, M_店舗.店舗CD, M_店舗.店舗名称 "
	agstrSQL = agstrSQL & "         , IsNull(M_売上基本.分析金額, 1) 分析金額"
	If CLng(agintBetu) = 0 Then
		' 検索条件に「業態別」が設定されている場合
		agstrSQL = agstrSQL & "		, M_業態.業態CD as 業態地区CD, M_業態.業態名称 as 業態地区名称 "
	Else
		' 検索条件に「地区別」が設定されている場合
		agstrSQL = agstrSQL & "		, M_地区.地区CD as 業態地区CD, M_地区.地区名称 as 業態地区名称 "
	End If
	agstrSQL = agstrSQL & " 		, '" & agstrMonth & "' as 対象年月 "
	agstrSQL = agstrSQL & " 		, '" & agstrNengetu & "' as 年月日, " & agintBetu & " as 週計区分 "
	agstrSQL = agstrSQL & " 	from M_企業 left join (select M_店舗.* "
	agstrSQL = agstrSQL & "     from M_店舗 "
	agstrSQL = agstrSQL & "	   WHERE 1 = 1 "
	Select Case Session("PROCID")
		Case "gfr030"		'★通常機能
			agstrSQL = agstrSQL & "  AND M_店舗.企業CD = " & agintKigyoCd
			agstrSQL = agstrSQL & "  AND M_店舗.店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
		Case "gfr031","gfr032"	'★ｼﾞｰ/ｻﾞｰ機能
			If Request("selKigyoList") <> "0" Then
				'企業選択が有る場合
				agstrSQL = agstrSQL & "  AND M_店舗.企業CD = " & agintKigyoCd
			End If
			agstrSQL = agstrSQL & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			agstrSQL = agstrSQL & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN ( " & apstrLoopTenpoCdCSV & ")"
		Case "gfr033"		'★SVR機能
			agstrSQL = agstrSQL & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			agstrSQL = agstrSQL & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN ( " & apstrLoopTenpoCdCSV & ")"
	End Select
	agstrSQL = agstrSQL & " 		AND M_店舗.店舗区分 = 0 ) as M_店舗 on "
	agstrSQL = agstrSQL & " 		M_企業.企業CD = M_店舗.企業CD "
	agstrSQL = agstrSQL & "         LEFT JOIN"
	agstrSQL = agstrSQL & "              (SELECT 企業CD, 分析金額"
	agstrSQL = agstrSQL & "                 FROM M_売上基本"
	agstrSQL = agstrSQL & "                 WHERE 企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " 	          ) M_売上基本"
	agstrSQL = agstrSQL & " 		   ON M_企業.企業CD = M_売上基本.企業CD"
	If CLng(agintBetu) = 0 Then
		' 検索条件に「業態別」が設定されている場合
		agstrSQL = agstrSQL & "	left join M_業態 on "
		agstrSQL = agstrSQL & "		M_店舗.企業CD = M_業態.企業CD and M_店舗.業態CD = M_業態.業態CD "
	Else
		' 検索条件に「地区別」が設定されている場合
		agstrSQL = agstrSQL & "	left join M_地区 on "
		agstrSQL = agstrSQL & "		M_店舗.企業CD = M_地区.企業CD and M_店舗.地区CD = M_地区.地区CD "
	End If
	agstrSQL = agstrSQL & " 	where	M_企業.企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " ) as W_基本 "
	agstrSQL = agstrSQL & " left join "
	'' 売上データ
	agstrSQL = agstrSQL & " ( "
	agstrSQL = agstrSQL & " 	select	A_日別売上F.企業CD, A_日別売上F.店舗CD, A_日別売上F.売上日, A_日別売上F.天候 "
	agstrSQL = agstrSQL & "             , A_日別売上F.総売上, A_日別売上F.純売上, A_日別売上F.消費税 "
	agstrSQL = agstrSQL & " 	from	A_日別売上F "
	agstrSQL = agstrSQL & " 	where 企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " 	and 売上日 = '" & agstrNengetu & "' "
	agstrSQL = agstrSQL & " ) as W_売上 on "
	agstrSQL = agstrSQL & " 	W_基本.企業CD = W_売上.企業CD and "
	agstrSQL = agstrSQL & " 	W_基本.店舗CD = W_売上.店舗CD and "
	agstrSQL = agstrSQL & " 	W_基本.年月日 = W_売上.売上日 "
	agstrSQL = agstrSQL & " left join "
	'' 売上累計データ
	agstrSQL = agstrSQL & " ( "
	agstrSQL = agstrSQL & " 	select A_日別売上F.企業CD, A_日別売上F.店舗CD"
	agstrSQL = agstrSQL & " 		   , sum(A_日別売上F.総売上) as 総売上累計 "
	agstrSQL = agstrSQL & " 		   , sum(A_日別売上F.純売上) as 純売上累計 "
	agstrSQL = agstrSQL & " 		   , sum(A_日別売上F.消費税) as 消費税累計 "
	agstrSQL = agstrSQL & " 	from A_日別売上F "
	agstrSQL = agstrSQL & " 	where A_日別売上F.企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " 	and A_日別売上F.売上日 between '" & agstrDateF & "' and '" & agstrNengetu & "' "
	agstrSQL = agstrSQL & " 	group by A_日別売上F.企業CD, A_日別売上F.店舗CD "
	agstrSQL = agstrSQL & " ) as W_売上累計 on "
	agstrSQL = agstrSQL & " 	W_基本.企業CD = W_売上累計.企業CD and W_基本.店舗CD = W_売上累計.店舗CD "
	agstrSQL = agstrSQL & " left join "
	'' 仕入データ
	agstrSQL = agstrSQL & " ( "
	agstrSQL = agstrSQL & " 	select	S_仕入伝票HF.企業CD, S_仕入伝票HF.店舗CD, S_仕入伝票HF.精算仕入日 "
	agstrSQL = agstrSQL & " 		, sum(case when S_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
	If agintKingakuKbn = 0 Then '本部金額
		agstrSQL = agstrSQL & " S_仕入伝票HF.伝票合計金額) as 伝票合計金額 "
	Else						'店舗金額
		agstrSQL = agstrSQL & " S_仕入伝票HF.店舗伝票合計金額) as 伝票合計金額 "
	End If
	agstrSQL = agstrSQL & " 		, Sum(case when S_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
	If agintKingakuKbn = 0	 Then		'本部金額
		agstrSQL = agstrSQL & "			S_仕入伝票HF.伝票外税消費税金額) as 伝票外税消費税金額 "
	Else								'店舗金額
		agstrSQL = agstrSQL & "			S_仕入伝票HF.店舗伝票外税消費税金額) as 伝票外税消費税金額 "
	End If
	agstrSQL = agstrSQL & " 	from	S_仕入伝票HF inner join ( "
	agstrSQL = agstrSQL & " 		select * from M_科目 where 企業CD = " & agintKigyoCd & " and 経費区分 = 0 "
	agstrSQL = agstrSQL & " 	) as M_科目 on "
	agstrSQL = agstrSQL & " 		S_仕入伝票HF.企業CD = M_科目.企業CD and S_仕入伝票HF.科目CD = M_科目.科目CD "
	agstrSQL = agstrSQL & " 	left join M_店舗 on "
	agstrSQL = agstrSQL & " 		S_仕入伝票HF.企業CD = M_店舗.企業CD and S_仕入伝票HF.店舗CD = M_店舗.店舗CD "
	agstrSQL = agstrSQL & " 	where S_仕入伝票HF.企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " 	and S_仕入伝票HF.精算仕入日 = '" & agstrNengetu & "' "
	agstrSQL = agstrSQL & " 	group by S_仕入伝票HF.企業CD, S_仕入伝票HF.店舗CD, S_仕入伝票HF.精算仕入日 "
	agstrSQL = agstrSQL & " ) as W_仕入 on "
	agstrSQL = agstrSQL & " 	W_基本.企業CD = W_仕入.企業CD and "
	agstrSQL = agstrSQL & " 	W_基本.店舗CD = W_仕入.店舗CD and "
	agstrSQL = agstrSQL & " 	W_基本.年月日 = W_仕入.精算仕入日 "
	agstrSQL = agstrSQL & " left join "
	'' 仕入累計データ
	agstrSQL = agstrSQL & " ( "
	agstrSQL = agstrSQL & " 	select S_仕入伝票HF.企業CD, S_仕入伝票HF.店舗CD "
	agstrSQL = agstrSQL & " 		, sum(case when S_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
	If agintKingakuKbn = 0 Then '本部金額
		agstrSQL = agstrSQL & " S_仕入伝票HF.伝票合計金額) as 伝票合計金額累計 "
	Else						'店舗金額
		agstrSQL = agstrSQL & " S_仕入伝票HF.店舗伝票合計金額) as 伝票合計金額累計 "
	End If
	agstrSQL = agstrSQL & " 		, Sum(case when S_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
	If agintKingakuKbn = 0	 Then		'本部金額
		agstrSQL = agstrSQL & "			S_仕入伝票HF.伝票外税消費税金額) as 伝票外税消費税金額累計 "
	Else								'店舗金額
		agstrSQL = agstrSQL & "			S_仕入伝票HF.店舗伝票外税消費税金額) as 伝票外税消費税金額累計 "
	End If
	agstrSQL = agstrSQL & " 	from	S_仕入伝票HF inner join ( "
	agstrSQL = agstrSQL & " 		select * from M_科目 where 企業CD = " & agintKigyoCd & " and 経費区分 = 0 "
	agstrSQL = agstrSQL & " 	) as M_科目 on "
	agstrSQL = agstrSQL & " 		S_仕入伝票HF.企業CD = M_科目.企業CD and S_仕入伝票HF.科目CD = M_科目.科目CD "
	agstrSQL = agstrSQL & " 	left join M_店舗 on "
	agstrSQL = agstrSQL & " 		S_仕入伝票HF.企業CD = M_店舗.企業CD and S_仕入伝票HF.店舗CD = M_店舗.店舗CD "
	agstrSQL = agstrSQL & " 	where S_仕入伝票HF.企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " 	and S_仕入伝票HF.精算仕入日 between '" & agstrDateF & "' and '" & agstrNengetu & "' "
	agstrSQL = agstrSQL & " 	group by S_仕入伝票HF.企業CD, S_仕入伝票HF.店舗CD "
	agstrSQL = agstrSQL & " ) as W_仕入累計 on "
	agstrSQL = agstrSQL & " 	W_基本.企業CD = W_仕入累計.企業CD and W_基本.店舗CD = W_仕入累計.店舗CD "
	agstrSQL = agstrSQL & " left join "
	'' 人件費データ
	agstrSQL = agstrSQL & " ( "
	If agintJinkenhiHyoujiKbn = 0 Then
		' 勤怠データから人件費を取得
		agstrSQL = agstrSQL & " 	select B_日別実働時間F.企業CD, B_日別実働時間F.店舗CD, B_日別実働時間F.年月日 "
		agstrSQL = agstrSQL & " 			, (sum(B_日別実働時間F.人件費) + ISNULL(SUM(TBL_勤怠ｻﾌﾞ.月給人件費),0) "
		If apintKoutuuhi = 0 Then
			'交通費含む
			agstrSQL = agstrSQL & "				+ ISNULL(SUM(TBL_勤怠ｻﾌﾞ.交通費),0) "
		End If
		If apintCountMoney = 0 Then
			'ｶｳﾝﾄ金額含む
			agstrSQL = agstrSQL & "				+ ISNULL(SUM(TBL_勤怠ｻﾌﾞ.ｶｳﾝﾄ金額1),0) "
			agstrSQL = agstrSQL & "				+ ISNULL(SUM(TBL_勤怠ｻﾌﾞ.ｶｳﾝﾄ金額2),0) "
			agstrSQL = agstrSQL & "				+ ISNULL(SUM(TBL_勤怠ｻﾌﾞ.ｶｳﾝﾄ金額3),0) "
		End If
		agstrSQL = agstrSQL & " 			  ) as 人件費 "

		agstrSQL = agstrSQL & " 	from	B_日別実働時間F "
		agstrSQL = agstrSQL & "  	LEFT JOIN"
		agstrSQL = agstrSQL & "  	     (SELECT B_勤怠F.企業CD"
		agstrSQL = agstrSQL & "  	           , B_勤怠F.年月日"
		agstrSQL = agstrSQL & "  	           , B_勤怠F.店舗CD"
		agstrSQL = agstrSQL & "  	           , B_勤怠F.部署CD"
		'                        	           ↓実労働時間が0以外の月給人件費は既に日別実働時間に加味されているため
		'                        	           ↓実労働時間が0の場合のみ月給人件費を取得する
		agstrSQL = agstrSQL & "  	           , SUM(CASE WHEN B_勤怠F.実労働時間 = 0 THEN B_勤怠ｻﾌﾞF.月給人件費 ELSE 0 END) AS 月給人件費"
		agstrSQL = agstrSQL & "  	           , SUM(B_勤怠ｻﾌﾞF.交通費) AS 交通費"
		agstrSQL = agstrSQL & "  	           , SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1) AS ｶｳﾝﾄ金額1"
		agstrSQL = agstrSQL & "  	           , SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2) AS ｶｳﾝﾄ金額2"
		agstrSQL = agstrSQL & "  	           , SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3) AS ｶｳﾝﾄ金額3"
		agstrSQL = agstrSQL & "  	        FROM B_勤怠F"
		agstrSQL = agstrSQL & "  	        LEFT JOIN"
		agstrSQL = agstrSQL & "  	             B_勤怠ｻﾌﾞF"
		agstrSQL = agstrSQL & "  	          ON B_勤怠F.企業CD = B_勤怠ｻﾌﾞF.企業CD"
		agstrSQL = agstrSQL & "  	         AND B_勤怠F.社員CD = B_勤怠ｻﾌﾞF.社員CD"
		agstrSQL = agstrSQL & "  	         AND B_勤怠F.年月日 = B_勤怠ｻﾌﾞF.年月日"
		agstrSQL = agstrSQL & "  	       WHERE B_勤怠F.企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & "  	         AND B_勤怠F.年月日 = '" & agstrNengetu & "'"
		agstrSQL = agstrSQL & "  	       GROUP BY"
		agstrSQL = agstrSQL & "  	             B_勤怠F.企業CD"
		agstrSQL = agstrSQL & "  	           , B_勤怠F.年月日"
		agstrSQL = agstrSQL & "  	           , B_勤怠F.店舗CD"
		agstrSQL = agstrSQL & "  	           , B_勤怠F.部署CD"
		agstrSQL = agstrSQL & "  	     ) AS TBL_勤怠ｻﾌﾞ"
		agstrSQL = agstrSQL & "  	  ON B_日別実働時間F.企業CD = TBL_勤怠ｻﾌﾞ.企業CD"
		agstrSQL = agstrSQL & "  	 AND B_日別実働時間F.店舗CD = TBL_勤怠ｻﾌﾞ.店舗CD"
		agstrSQL = agstrSQL & "  	 AND B_日別実働時間F.年月日 = TBL_勤怠ｻﾌﾞ.年月日"
		agstrSQL = agstrSQL & "  	 AND B_日別実働時間F.部署CD = TBL_勤怠ｻﾌﾞ.部署CD"
		agstrSQL = agstrSQL & " 	where B_日別実働時間F.企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & " 	and B_日別実働時間F.年月日 =  '" & agstrNengetu & "' "
		agstrSQL = agstrSQL & " 	group by B_日別実働時間F.企業CD, B_日別実働時間F.店舗CD, B_日別実働時間F.年月日 "
	Else
		If agintKeihiHyoujiKbn = 1 Then
			' 経費実績から人件費を取得
			agstrSQL = agstrSQL & " 	select	F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.年月日, sum(F_経費実績F.実績金額) as 人件費 "
			agstrSQL = agstrSQL & " 	from	F_経費実績F inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_科目 where 企業CD = " & agintKigyoCd & " and 経費区分 = 1 and 人件費区分 = 1 "
			agstrSQL = agstrSQL & " 	) as M_科目 on "
			agstrSQL = agstrSQL & " 		F_経費実績F.企業CD = M_科目.企業CD and F_経費実績F.科目CD = M_科目.科目CD "
			agstrSQL = agstrSQL & " 	where	F_経費実績F.企業CD = " & agintKigyoCd
			agstrSQL = agstrSQL & " 	and F_経費実績F.年月日 = '" & agstrNengetu & "' "
			agstrSQL = agstrSQL & " 	group by F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.年月日 "
		Else
			' 経費予算から人件費を取得
			agstrSQL = agstrSQL & " 	select	F_経費予算F.企業CD, F_経費予算F.店舗CD, '" & agstrNengetu & "' as 年月日 "
			If agstrNengetu = agstrDateT Then
				' 処理対象日が月末日ならば平均化して誤差の生じている分を加算して人件費として設定
				agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
				agstrSQL = agstrSQL & " 	sum(F_経費予算F.予算金額) - "
				If CLng(agintMarumeKubun) = 0 Then
					' 丸め区分が四捨五入の場合
					agstrSQL = agstrSQL & " 	(round((sum(F_経費予算F.予算金額) / " & apstrDateDiff & "), 0, 0) "
				Else
					If CLng(agintMarumeKubun) = 1 Then
						' 丸め区分が切り上げの場合
						agstrSQL = agstrSQL & " 	(ceiling((sum(F_経費予算F.予算金額) / " & apstrDateDiff & ")) "
					Else
						' 丸め区分が切捨ての場合
						agstrSQL = agstrSQL & " 	(round((sum(F_経費予算F.予算金額) / " & apstrDateDiff & "), 0, 1) "
					End If
				End If
				agstrSQL = agstrSQL & " 	* " & apstrDateDiff - 1 & ") end as 人件費 "
			Else
				' 処理対象日が月末日以外の日付の場合
				agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
				If CLng(agintMarumeKubun) = 0 Then
					' 丸め区分が四捨五入の場合
					agstrSQL = agstrSQL & " 	round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 0) "
				Else
					If CLng(agintMarumeKubun) = 1 Then
						' 丸め区分が切り上げの場合
						agstrSQL = agstrSQL & " 	ceiling(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ") "
					Else
						' 丸め区分が切り捨ての場合
						agstrSQL = agstrSQL & " 	round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 1) "
					End If
				End If
				agstrSQL = agstrSQL & " 	end as 人件費 "
			End If
			agstrSQL = agstrSQL & " 	from	F_経費予算F inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_科目 where 企業CD = " & agintKigyoCd & " and 経費区分 = 1 and 人件費区分 = 1 "
			agstrSQL = agstrSQL & " 	) as M_科目 on "
			agstrSQL = agstrSQL & " 		F_経費予算F.企業CD = M_科目.企業CD and F_経費予算F.科目CD = M_科目.科目CD "
			agstrSQL = agstrSQL & " 	where	F_経費予算F.企業CD = " & agintKigyoCd
			agstrSQL = agstrSQL & " 	and F_経費予算F.年月 = '" & agstrMonth & "' "
			agstrSQL = agstrSQL & " 	group by F_経費予算F.企業CD, F_経費予算F.店舗CD "
		End If
	End If
	agstrSQL = agstrSQL & " ) as W_人件費 on "
	agstrSQL = agstrSQL & " 	W_基本.企業CD = W_人件費.企業CD and "
	agstrSQL = agstrSQL & " 	W_基本.店舗CD = W_人件費.店舗CD and "
	agstrSQL = agstrSQL & " 	W_基本.年月日 = W_人件費.年月日 "
	agstrSQL = agstrSQL & " left join "
	'' 人件費累計データ
	agstrSQL = agstrSQL & " ( "
	If agintJinkenhiHyoujiKbn = 0 Then
		' 勤怠データから人件費を取得
		agstrSQL = agstrSQL & " 	select B_日別実働時間F.企業CD, B_日別実働時間F.店舗CD "
		agstrSQL = agstrSQL & " 		   , (SUM(B_日別実働時間F.人件費) + SUM(ISNULL(TBL_勤怠ｻﾌﾞ.月給人件費, 0)) "
		If apintKoutuuhi = 0 Then
			'交通費含む
			agstrSQL = agstrSQL & "				+ SUM(ISNULL(TBL_勤怠ｻﾌﾞ.交通費,0)) "
		End If
		If apintCountMoney = 0 Then
			'ｶｳﾝﾄ金額含む
			agstrSQL = agstrSQL & "				+ SUM(ISNULL(TBL_勤怠ｻﾌﾞ.ｶｳﾝﾄ金額1, 0)) "
			agstrSQL = agstrSQL & "				+ SUM(ISNULL(TBL_勤怠ｻﾌﾞ.ｶｳﾝﾄ金額2, 0)) "
			agstrSQL = agstrSQL & "				+ SUM(ISNULL(TBL_勤怠ｻﾌﾞ.ｶｳﾝﾄ金額3, 0)) "
		End If
		agstrSQL = agstrSQL & " 			 ) as 人件費累計 "
		agstrSQL = agstrSQL & " 	from "
		agstrSQL = agstrSQL & " 		( "
		agstrSQL = agstrSQL & " 			SELECT "
		agstrSQL = agstrSQL & " 			    B_日別実働時間F.企業CD "
		agstrSQL = agstrSQL & " 			    ,B_日別実働時間F.店舗CD "
		agstrSQL = agstrSQL & " 			    ,B_日別実働時間F.部署CD "
		agstrSQL = agstrSQL & " 			    ,sum( B_日別実働時間F.人件費 ) 人件費 "
		agstrSQL = agstrSQL & " 			FROM "
		agstrSQL = agstrSQL & " 			    B_日別実働時間F "
		agstrSQL = agstrSQL & " 			WHERE "
		agstrSQL = agstrSQL & " 			        B_日別実働時間F.企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & " 			    AND B_日別実働時間F.年月日 BETWEEN '" & agstrDateF & "' AND '" & agstrNengetu & "' "
		agstrSQL = agstrSQL & " 			GROUP BY "
		agstrSQL = agstrSQL & " 			    B_日別実働時間F.企業CD "
		agstrSQL = agstrSQL & " 			    ,B_日別実働時間F.店舗CD "
		agstrSQL = agstrSQL & " 			    ,B_日別実働時間F.部署CD "
		agstrSQL = agstrSQL & " 		) B_日別実働時間F "
		agstrSQL = agstrSQL & "  	LEFT JOIN"
		agstrSQL = agstrSQL & "  	     (SELECT B_勤怠F.企業CD"
		agstrSQL = agstrSQL & "  	           , B_勤怠F.店舗CD"
		agstrSQL = agstrSQL & "  	           , B_勤怠F.部署CD"
		'                        	           ↓実労働時間が0以外の月給人件費は既に日別実働時間に加味されているため
		'                        	           ↓実労働時間が0の場合のみ月給人件費を取得する
		agstrSQL = agstrSQL & "  	           , SUM(CASE WHEN B_勤怠F.実労働時間 = 0 THEN B_勤怠ｻﾌﾞF.月給人件費 ELSE 0 END) AS 月給人件費"
		agstrSQL = agstrSQL & "  	           , SUM(B_勤怠ｻﾌﾞF.交通費) AS 交通費"
		agstrSQL = agstrSQL & "  	           , SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1) AS ｶｳﾝﾄ金額1"
		agstrSQL = agstrSQL & "  	           , SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2) AS ｶｳﾝﾄ金額2"
		agstrSQL = agstrSQL & "  	           , SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3) AS ｶｳﾝﾄ金額3"
		agstrSQL = agstrSQL & "  	        FROM B_勤怠F"
		agstrSQL = agstrSQL & "  	        LEFT JOIN"
		agstrSQL = agstrSQL & "  	             B_勤怠ｻﾌﾞF"
		agstrSQL = agstrSQL & "  	          ON B_勤怠F.企業CD = B_勤怠ｻﾌﾞF.企業CD"
		agstrSQL = agstrSQL & "  	         AND B_勤怠F.社員CD = B_勤怠ｻﾌﾞF.社員CD"
		agstrSQL = agstrSQL & "  	         AND B_勤怠F.年月日 = B_勤怠ｻﾌﾞF.年月日"
		agstrSQL = agstrSQL & "  	       WHERE B_勤怠F.企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & "  	         AND B_勤怠F.年月日 BETWEEN '" & agstrDateF & "' AND '" & agstrNengetu & "' "
		agstrSQL = agstrSQL & "  	       GROUP BY"
		agstrSQL = agstrSQL & "  	             B_勤怠F.企業CD"
		agstrSQL = agstrSQL & "  	           , B_勤怠F.店舗CD"
		agstrSQL = agstrSQL & "  	           , B_勤怠F.部署CD"
		agstrSQL = agstrSQL & "  	     ) AS TBL_勤怠ｻﾌﾞ"
		agstrSQL = agstrSQL & "  	  ON B_日別実働時間F.企業CD = TBL_勤怠ｻﾌﾞ.企業CD"
		agstrSQL = agstrSQL & "  	 AND B_日別実働時間F.店舗CD = TBL_勤怠ｻﾌﾞ.店舗CD"
		agstrSQL = agstrSQL & "  	 AND B_日別実働時間F.部署CD = TBL_勤怠ｻﾌﾞ.部署CD"
		agstrSQL = agstrSQL & " 	group by B_日別実働時間F.企業CD, B_日別実働時間F.店舗CD "
		
	Else
		If agintKeihiHyoujiKbn = 1 Then
			' 経費実績から人件費を取得
			agstrSQL = agstrSQL & " 	select	F_経費実績F.企業CD, F_経費実績F.店舗CD, sum(F_経費実績F.実績金額) as 人件費累計 "
			agstrSQL = agstrSQL & " 	from	F_経費実績F inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_科目 where 企業CD = " & agintKigyoCd & " and 経費区分 = 1 and 人件費区分 = 1 "
			agstrSQL = agstrSQL & " 	) as M_科目 on "
			agstrSQL = agstrSQL & " 		F_経費実績F.企業CD = M_科目.企業CD and F_経費実績F.科目CD = M_科目.科目CD "
			agstrSQL = agstrSQL & " 	where	F_経費実績F.企業CD = " & agintKigyoCd
			agstrSQL = agstrSQL & " 	and F_経費実績F.年月日 between '" & agstrDateF & "' and '" & agstrNengetu & "' "
			agstrSQL = agstrSQL & " 	group by F_経費実績F.企業CD, F_経費実績F.店舗CD "
		Else
			' 経費予算から人件費を取得
			agstrSQL = agstrSQL & " 	select	F_経費予算F.企業CD, F_経費予算F.店舗CD "
			If agstrNengetu = agstrDateT Then
				' 処理対象日が月末日ならば
				agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
				agstrSQL = agstrSQL & " 	sum(F_経費予算F.予算金額) end as 人件費累計 "
			Else
				' 処理対象日が月末日以外の日付の場合
				agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
				If CLng(agintMarumeKubun) = 0 Then
					' 丸め区分が四捨五入の場合
					agstrSQL = agstrSQL & " 	round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 0) "
				Else
					If CLng(agintMarumeKubun) = 1 Then
						' 丸め区分が切り上げの場合
						agstrSQL = agstrSQL & " 	ceiling(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ") "
					Else
						' 丸め区分が切り捨ての場合
						agstrSQL = agstrSQL & " 	round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 1) "
					End If
				End If
				agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrDateF, agstrNengetu)) + 1
				agstrSQL = agstrSQL & " 	end as 人件費累計 "
			End If
			agstrSQL = agstrSQL & " 	from	F_経費予算F inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_科目 where 企業CD = " & agintKigyoCd & " and 経費区分 = 1 and 人件費区分 = 1 "
			agstrSQL = agstrSQL & " 	) as M_科目 on "
			agstrSQL = agstrSQL & " 		F_経費予算F.企業CD = M_科目.企業CD and F_経費予算F.科目CD = M_科目.科目CD "
			agstrSQL = agstrSQL & " 	where	F_経費予算F.企業CD = " & agintKigyoCd
			agstrSQL = agstrSQL & " 	and F_経費予算F.年月 = '" & agstrMonth & "' "
			agstrSQL = agstrSQL & " 	group by F_経費予算F.企業CD, F_経費予算F.店舗CD "
		End If
	End If
	agstrSQL = agstrSQL & " ) as W_人件費累計 on "
	agstrSQL = agstrSQL & " 	W_基本.企業CD = W_人件費累計.企業CD and "
	agstrSQL = agstrSQL & " 	W_基本.店舗CD = W_人件費累計.店舗CD "
	agstrSQL = agstrSQL & " left join "
	'' 経費データ
	agstrSQL = agstrSQL & " ( "
	If agintKeihiHyoujiKbn = 1 Then
		' 経費実績から経費を取得
		agstrSQL = agstrSQL & " 	SELECT  WK_経費実績.企業CD, WK_経費実績.店舗CD, WK_経費実績.年月日, SUM(WK_経費実績.実績金額) 予算金額 "
		agstrSQL = agstrSQL & " 	FROM "
		agstrSQL = agstrSQL & " 		(SELECT S_仕入伝票HF.企業CD, S_仕入伝票HF.店舗CD, S_仕入伝票HF.精算仕入日 年月日 "
		agstrSQL = agstrSQL & "				, SUM(CASE WHEN (M_売上基本.分析金額 = 0 OR M_売上基本.分析金額 = 2) THEN "
		agstrSQL = agstrSQL & " 						case when S_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
		If agintKingakuKbn = 0	 Then						'本部金額
			agstrSQL = agstrSQL & "							(S_仕入伝票HF.伝票合計金額 + S_仕入伝票HF.伝票外税消費税金額) "
		Else												'店舗金額
			agstrSQL = agstrSQL & "							(S_仕入伝票HF.店舗伝票合計金額 + S_仕入伝票HF.店舗伝票外税消費税金額) "
		End If
		agstrSQL = agstrSQL & "						ELSE "
		agstrSQL = agstrSQL & " 						case when S_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
		If agintKingakuKbn = 0	 Then						'本部金額
			agstrSQL = agstrSQL & "							S_仕入伝票HF.伝票合計金額 "
		Else												'店舗金額
			agstrSQL = agstrSQL & "							S_仕入伝票HF.店舗伝票合計金額 "
		End If
		agstrSQL = agstrSQL & "					END) 実績金額 "
		agstrSQL = agstrSQL & " 			FROM S_仕入伝票HF "
		agstrSQL = agstrSQL & " 			INNER JOIN "
		agstrSQL = agstrSQL & " 				(SELECT * FROM M_科目 "
		agstrSQL = agstrSQL & " 					WHERE	企業CD = " & agintKigyoCd  
		agstrSQL = agstrSQL & " 						AND 経費区分 = 1 "
		agstrSQL = agstrSQL & " 						AND 人件費区分 = 0 "
		agstrSQL = agstrSQL & " 				) M_科目 "
		agstrSQL = agstrSQL & " 			ON	S_仕入伝票HF.企業CD = M_科目.企業CD "
		agstrSQL = agstrSQL & " 			AND S_仕入伝票HF.科目CD = M_科目.科目CD "
		agstrSQL = agstrSQL & "				LEFT JOIN"
		agstrSQL = agstrSQL & "					(SELECT 企業CD, 分析金額"
		agstrSQL = agstrSQL & "                  FROM M_売上基本"
		agstrSQL = agstrSQL & "                  WHERE 企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & " 				) M_売上基本"
		agstrSQL = agstrSQL & " 			ON S_仕入伝票HF.企業CD = M_売上基本.企業CD"
		agstrSQL = agstrSQL & " 			WHERE	S_仕入伝票HF.企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & " 				AND 精算仕入日 = '" & agstrNengetu & "' "
		agstrSQL = agstrSQL & " 			GROUP BY S_仕入伝票HF.企業CD, S_仕入伝票HF.店舗CD, S_仕入伝票HF.精算仕入日 "
		agstrSQL = agstrSQL & " 		 UNION ALL "
		agstrSQL = agstrSQL & " 		 SELECT F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.年月日, SUM(F_経費実績F.実績金額) 実績金額 "
		agstrSQL = agstrSQL & " 			FROM F_経費実績F "
		agstrSQL = agstrSQL & " 			INNER JOIN "
		agstrSQL = agstrSQL & " 				(SELECT * FROM M_科目 "
		agstrSQL = agstrSQL & " 					WHERE	企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & " 						AND 経費区分 = 1 "
		agstrSQL = agstrSQL & " 						AND 人件費区分 = 0 "
		agstrSQL = agstrSQL & " 				) M_科目 "
		agstrSQL = agstrSQL & " 			ON	F_経費実績F.企業CD = M_科目.企業CD "
		agstrSQL = agstrSQL & " 			AND F_経費実績F.科目CD = M_科目.科目CD "
		agstrSQL = agstrSQL & " 			WHERE	F_経費実績F.企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & " 				AND F_経費実績F.年月日 = '" & agstrNengetu & "' "
		agstrSQL = agstrSQL & " 			GROUP BY F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.年月日 "
		agstrSQL = agstrSQL & " 		) WK_経費実績 "
		agstrSQL = agstrSQL & " 	GROUP BY WK_経費実績.企業CD, WK_経費実績.店舗CD, WK_経費実績.年月日 "
		
	Else
		' 経費予算から経費を取得
		agstrSQL = agstrSQL & " 	select F_経費予算F.企業CD, F_経費予算F.店舗CD"
		If agstrNengetu = agstrDateT Then
			' 処理対象日が月末日ならば平均化して誤差の生じている分を加算して経費として設定
			agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
			agstrSQL = agstrSQL & " 	sum(F_経費予算F.予算金額) - "
			If CLng(agintMarumeKubun) = 0 Then
				' 丸め区分が四捨五入の場合
				agstrSQL = agstrSQL & " 	(round((sum(F_経費予算F.予算金額) / " & apstrDateDiff & "), 0, 0) "
			Else
				If CLng(agintMarumeKubun) = 1 Then
					' 丸め区分が切り上げの場合
					agstrSQL = agstrSQL & " 	(ceiling(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ") "
				Else
					' 丸め区分が切り捨ての場合
					agstrSQL = agstrSQL & " 	(round((sum(F_経費予算F.予算金額) / " & apstrDateDiff & "), 0, 1) "
				End If
			End If
			agstrSQL = agstrSQL & " 	* " & apstrDateDiff - 1 & ") end as 予算金額 "
		Else
			agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
			If CLng(agintMarumeKubun) = 0 Then
				' 丸め区分が四捨五入の場合
				agstrSQL = agstrSQL & " 	round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 0) "
			Else
				If CLng(agintMarumeKubun) = 1 Then
					' 丸め区分が切り上げの場合
					agstrSQL = agstrSQL & " 	ceiling(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ") "
				Else
					' 丸め区分が切り捨ての場合
					agstrSQL = agstrSQL & " 	round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 1) "
				End If
			End If
			agstrSQL = agstrSQL & " 	end as 予算金額 "
		End If
		agstrSQL = agstrSQL & " 	, '" & agstrNengetu & "' as 年月日 "
		agstrSQL = agstrSQL & " 	from F_経費予算F inner join ( "
		agstrSQL = agstrSQL & " 		select * from M_科目 where 企業CD = " & agintKigyoCd & " and 経費区分 = 1 and 人件費区分 = 0 "
		agstrSQL = agstrSQL & " 	) as M_科目 on "
		agstrSQL = agstrSQL & " 		F_経費予算F.企業CD = M_科目.企業CD and F_経費予算F.科目CD = M_科目.科目CD "
		agstrSQL = agstrSQL & " 	where F_経費予算F.企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & " 	and F_経費予算F.年月 = '" & agstrMonth & "' "
		agstrSQL = agstrSQL & " 	group by F_経費予算F.企業CD, F_経費予算F.店舗CD "
	End If
	agstrSQL = agstrSQL & " ) as W_経費 on "
	agstrSQL = agstrSQL & " 	W_基本.企業CD = W_経費.企業CD and "
	agstrSQL = agstrSQL & " 	W_基本.店舗CD = W_経費.店舗CD and "
	agstrSQL = agstrSQL & " 	W_基本.年月日 = W_経費.年月日 "
	agstrSQL = agstrSQL & " left join "
	'' 経費累計データ
	agstrSQL = agstrSQL & " ( "
	If agintKeihiHyoujiKbn = 1 Then
		' 経費実績から経費を取得
		agstrSQL = agstrSQL & " 	SELECT  WK_経費実績.企業CD, WK_経費実績.店舗CD, SUM(WK_経費実績.実績金額) 予算金額累計 "
		agstrSQL = agstrSQL & " 	FROM "
		agstrSQL = agstrSQL & " 		(SELECT S_仕入伝票HF.企業CD, S_仕入伝票HF.店舗CD "
		agstrSQL = agstrSQL & "				, SUM(CASE WHEN (M_売上基本.分析金額 = 0 OR M_売上基本.分析金額 = 2) THEN "
		agstrSQL = agstrSQL & " 						case when S_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
		If agintKingakuKbn = 0	 Then						'本部金額
			agstrSQL = agstrSQL & "							(S_仕入伝票HF.伝票合計金額 + S_仕入伝票HF.伝票外税消費税金額) "
		Else												'店舗金額
			agstrSQL = agstrSQL & "							(S_仕入伝票HF.店舗伝票合計金額 + S_仕入伝票HF.店舗伝票外税消費税金額) "
		End If
		agstrSQL = agstrSQL & "						ELSE "
		agstrSQL = agstrSQL & " 						case when S_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
		If agintKingakuKbn = 0	 Then						'本部金額
			agstrSQL = agstrSQL & "							伝票合計金額 "
		Else												'店舗金額
			agstrSQL = agstrSQL & "							店舗伝票合計金額 "
		End If
		agstrSQL = agstrSQL & "				  END) 実績金額 "
		agstrSQL = agstrSQL & " 			FROM S_仕入伝票HF "
		agstrSQL = agstrSQL & " 			INNER JOIN "
		agstrSQL = agstrSQL & " 				(SELECT * FROM M_科目 "
		agstrSQL = agstrSQL & " 					WHERE	企業CD = " & agintKigyoCd  
		agstrSQL = agstrSQL & " 						AND 経費区分 = 1 "
		agstrSQL = agstrSQL & " 						AND 人件費区分 = 0 "
		agstrSQL = agstrSQL & " 				) M_科目 "
		agstrSQL = agstrSQL & " 			ON	S_仕入伝票HF.企業CD = M_科目.企業CD "
		agstrSQL = agstrSQL & " 			AND S_仕入伝票HF.科目CD = M_科目.科目CD "
		agstrSQL = agstrSQL & "				LEFT JOIN"
		agstrSQL = agstrSQL & "					(SELECT 企業CD, 分析金額"
		agstrSQL = agstrSQL & "                  FROM M_売上基本"
		agstrSQL = agstrSQL & "                  WHERE 企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & " 				) M_売上基本"
		agstrSQL = agstrSQL & " 			ON S_仕入伝票HF.企業CD = M_売上基本.企業CD"
		agstrSQL = agstrSQL & " 			WHERE	S_仕入伝票HF.企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & " 				AND 精算仕入日 BETWEEN '" & agstrDateF & "' AND '" & agstrNengetu & "' "
		agstrSQL = agstrSQL & " 			GROUP BY S_仕入伝票HF.企業CD, S_仕入伝票HF.店舗CD "
		agstrSQL = agstrSQL & " 		 UNION ALL "
		agstrSQL = agstrSQL & " 		 SELECT F_経費実績F.企業CD, F_経費実績F.店舗CD, SUM(F_経費実績F.実績金額) 実績金額 "
		agstrSQL = agstrSQL & " 			FROM F_経費実績F "
		agstrSQL = agstrSQL & " 			INNER JOIN "
		agstrSQL = agstrSQL & " 				(SELECT * FROM M_科目 "
		agstrSQL = agstrSQL & " 					WHERE	企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & " 						AND 経費区分 = 1 "
		agstrSQL = agstrSQL & " 						AND 人件費区分 = 0 "
		agstrSQL = agstrSQL & " 				) M_科目 "
		agstrSQL = agstrSQL & " 			ON	F_経費実績F.企業CD = M_科目.企業CD "
		agstrSQL = agstrSQL & " 			AND F_経費実績F.科目CD = M_科目.科目CD "
		agstrSQL = agstrSQL & " 			WHERE	F_経費実績F.企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & " 				AND F_経費実績F.年月日 BETWEEN '" & agstrDateF & "' AND '" & agstrNengetu & "' "
		agstrSQL = agstrSQL & " 			GROUP BY F_経費実績F.企業CD, F_経費実績F.店舗CD "
		agstrSQL = agstrSQL & " 		) WK_経費実績 "
		agstrSQL = agstrSQL & " 	GROUP BY WK_経費実績.企業CD, WK_経費実績.店舗CD "
		
	Else
		' 経費予算から経費を取得
		agstrSQL = agstrSQL & " 	select F_経費予算F.企業CD, F_経費予算F.店舗CD"
		If agstrNengetu = agstrDateT Then
			' 処理対象日が月末日ならば平均化して誤差の生じている分を加算して経費として設定
			agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
			agstrSQL = agstrSQL & " 	sum(F_経費予算F.予算金額) end as 予算金額累計 "
		Else
			agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
			If CLng(agintMarumeKubun) = 0 Then
				' 丸め区分が四捨五入の場合
				agstrSQL = agstrSQL & " 	round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 0) "
			Else
				If CLng(agintMarumeKubun) = 1 Then
					' 丸め区分が切り上げの場合
					agstrSQL = agstrSQL & " 	ceiling(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ") "
				Else
					' 丸め区分が切り捨ての場合
					agstrSQL = agstrSQL & " 	round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 1) "
				End If
			End If
			agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrDateF, agstrNengetu)) + 1
			agstrSQL = agstrSQL & " 	end as 予算金額累計 "
		End If
		agstrSQL = agstrSQL & " 	from F_経費予算F inner join ( "
		agstrSQL = agstrSQL & " 		select * from M_科目 where 企業CD = " & agintKigyoCd & " and 経費区分 = 1 and 人件費区分 = 0 "
		agstrSQL = agstrSQL & " 	) as M_科目 on "
		agstrSQL = agstrSQL & " 		F_経費予算F.企業CD = M_科目.企業CD and F_経費予算F.科目CD = M_科目.科目CD "
		agstrSQL = agstrSQL & " 	where F_経費予算F.企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & " 	and F_経費予算F.年月 = '" & agstrMonth & "' "
		agstrSQL = agstrSQL & " 	group by F_経費予算F.企業CD, F_経費予算F.店舗CD "
	End If
	agstrSQL = agstrSQL & " ) as W_経費累計 on "
	agstrSQL = agstrSQL & " 	W_基本.企業CD = W_経費累計.企業CD and "
	agstrSQL = agstrSQL & " 	W_基本.店舗CD = W_経費累計.店舗CD "
	agstrSQL = agstrSQL & " where (純売上累計 > 0 or 伝票合計金額累計 > 0 or 人件費累計 > 0 or 予算金額累計 > 0) "

	objConn.execute agstrSQL,xCnt
    
    agvalTblCnt = agvalTblCnt + xCnt
	
	If err<>0 Then
		agintErrorType = 99
		'エラー時、ログ出力
		Call csOutputLogTxt(Err.Number, "afGetData(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error", Session("PROCID"))
		Call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		Exit Function
	end if

	afGetData = True
End Function

Function afUpdateWorkDataDisplayName()
'************************************************************************
'*  関数名		: afUpdateWorkDataDisplayName() 
'*  版数		: 001
'*  機能概要	: ワークデータの表示企業/店舗名を更新
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*				: 2010/03/23 Rev10.3.23 SVF対応 by oisi
'************************************************************************
	Dim xSqlCommon
	Dim xSql
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM

On Error Resume Next
	
    afUpdateWorkDataDisplayName = False
    
	'店舗の場合は抜ける
'	If agintTenpoKbn = "0" Then
'		afUpdateWorkDataDisplayName = True
'		Exit Function
'	End If
	
	'帳票表示設定を取得
	If Not cfGetRptDispConf(agintLogonKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVF_日次損益表", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		apintError = 99
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVF_日次損益表"
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVF_日次損益表"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrWkTime & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		apintError = 99
		Exit Function
	End If
	
	'正常終了
	afUpdateWorkDataDisplayName = True
End Function

sub afOpenRpt()
'************************************************************************
'*  関数名　　: sub afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 大谷
'*            : 2006/03/28 Rev6.3.29 ActiveReport2に変更 by 安倍
'*			　: 2010/03/25 Rev10.3.25 SVF対応 by oisi
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン

On Error Resume Next

	agstrSQL = " select *, '" & Format(agstrNengetu,"yyyy年mm月dd日") & "(" & Format(agstrNengetu,"aaa") & ")' as 対象日 "
	Select Case Session("PROCID")
	Case "gfr030", "gfr033"
		agstrSQL = agstrSQL & ", '0' as ERFLG "
	Case "gfr031", "gfr032"
		agstrSQL = agstrSQL & ", '1' as ERFLG "
	End Select
	agstrSQL = agstrSQL & " from SVF_日次損益表 "
	agstrSQL = agstrSQL & " where SESSIONID = '" & agstrSessionID & "' "
	agstrSQL = agstrSQL & " and 作成日時 = '" & agstrWkTime & "' "
	agstrSQL = agstrSQL & " order by 業態地区CD, 店舗CD "

	' ステータス表示
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gfr030.xml"
	'データ抽出SQL
	xobjSvf.pSql = agstrSQL
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'項目追加
	xobjSvf.AddItemAssign "帳票ﾏｲﾅｽ表示区分", apstrMinusDispKbn
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
%>
<script language="JavaScript">
<!-- 
	ajPrevOn();
//-->
</script>
<%
	If bRunSuccess Then
		If PG_KANSHI = "ON" Then
			' 操作監視履歴に終了を記録
			Call cfSrchWriteEndLog(False, agstrWkTime)
		End If

		Call cfCloseDatabase
		'' ActiveX Controlのコードを生成
		'Call SendActiveXHTML(False, "parent.fraCommand.afPreview();")
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If

	'Set rptServer = Nothing

	Call CloseAndCleanUp()
end sub

Function afGetSonekiKihon()
'************************************************************************
'*  関数名　　: function afGetSonekiKihon() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了 False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/03/29 Rev 6.3.2 新規作成 by 安倍
'************************************************************************
	Dim apstrSQL

	afGetSonekiKihon = False

	apstrSQL = " select 丸め区分 from M_損益基本 where 企業CD = " & agintKigyoCd

	Select Case cfGetSearchData(apstrSQL, agintMarumeKubun, False)
		Case SQL_NG
			agintErrorType = 99
			Call csOutputLogTxt(Err.Number, "afGetSonekiKihon(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", Session("PROCID"))
			Call asMsgHTML("データベースエラー(管理者に問い合わせてください)", "")
			Exit Function
		Case SQL_DATA_NONE
			' 損益基本マスタにデータが未登録なのでデフォルト値(四捨五入)を採用
			agintMarumeKubun = 0
	End Select

	afGetSonekiKihon = True
End Function

function afGetShimebi()
'************************************************************************
'*  関数名　　: function afGetShimebi() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrSql
Dim apintRecCnt
Dim apintKessanM
Dim apintKessanD

	afGetShimebi = false
	
	agstrSysDate = left(cfSetDatetime(),10) 'ｼｽﾃﾑ日付	
	
	'勤怠基本マスタからデータ取得
	apstrSql = "SELECT 締日,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,決算日,決算月 " _
			 & "FROM M_企業 " _
			 & "WHERE 企業CD = " & agintKigyoCd & ""
			 
	select case cfMkArraySearchData(apstrSql,apintRecCnt,agstrShimebi,False)
	case SQL_NG
	'エラー
		agintErrorType = 99
		Call csOutputLogTxt(Err.Number, "afGetShimebi(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error", Session("PROCID"))
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		exit function
		
	case SQL_DATA_NONE
	'検索データ無し
		agintErrorType = 99
		call asMsgHTML("決算日が設定されていません","")
		exit function
		
	case SQL_SUCCESS
		if (agstrShimebi(0,0)="0") or isnull(agstrShimebi(0,0)) then
			agintErrorType = 99
			call asMsgHTML("決算日が設定されていません","")
			exit function
		end if
	end select

	apintKessanM = right("0" & cstr(agstrShimebi(4,0)),2)
	
	apintKessanD = right("0" & cstr(agstrShimebi(3,0)),2)
	
	call csGetGetudo(agstrNengetu,agstrShimebi(3,0),agstrShimebi(1,0),agstrMonth)	'月度取得
	
	call csGetGetudoDate(agstrMonth,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
		
	afGetShimebi = true
End function
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	If agintErrorType <> 99 Then
		' 異常終了時は操作監視履歴に終了を記録しない
		If PG_KANSHI = "ON" Then
			' 操作監視履歴に終了を記録
			Call cfSrchWriteEndLog(False, agstrWkTime)
		End If
	End If

	' ステータス表示
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

	'HTML作成
	%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body onload="ajPrevOn();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg1%><BR><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(pErrCd) 
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: pErrCd :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/05/18 Ver 001 版数を001とする  by 山村
'*			  :	Rev 12.12.21 プログラムIDチェック追加 by 高木
'************************************************************************
	Dim xMsg  'エラーメッセージ

	If CInt(pErrCd) <> 99 Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, agstrSysDate)
		End If
	End If
	
	'エラー分別
	Select Case pErrCd
		Case 0
			xMsg = "検索データはありませんでした"
		Case 1
			xMsg = "売上基本マスタがありませんでした"
		Case 2
			xMsg = "不正な起動処理が行われました。<br>メニューに戻ってやり直してください。"
		Case Else
			xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	End Select

	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	'☆☆☆　Satus表示　☆☆☆☆
	
%>
<body onload="ajPrevOn();">
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center"><font color="red"><b><% = xMsg %></b></font></td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>