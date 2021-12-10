<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
Dim agintErrType
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  関数名      : crw.asp
'*  機能概要    : レポート表示
'*  備考        :
'*  更新履歴    : 2001/10/18 Ver 001 版数を001とする  by 宮城
'*              : 2006/03/02 Rev 6.3.2 週計表示対応 by 安倍
'*              : 2008/06/27 Rev 8.6.27 仕入金額表示不具合対応 by 安倍
'*              : 2010/04/08 Rev 10.4.8 SVF化 by 田坂
'*              : 2010/04/16 Rev 10.4.16 FCジー・FCザー・SVR機能追加 by 田坂
'*              : 2010/08/24 Rev 10.8.24 金額表示区分追加 by 樋野
'*              : 2011/05/16 Rev 11.5.16 金額赤字表示機能を追加
'*              :                        月給人件費/交通費/ｶｳﾝﾄ金額を追加(ｳｲﾝｽﾞｼﾞｬﾊﾟﾝのみ対応) by 神田
'*              : 2011/08/25 Rev 11.8.25 管理者ユーザで検索時、ｳｲﾝｽﾞｼﾞｬﾊﾟﾝ対応されないバグ修正 by M.Iiduka
'*              : Rev 12.7.5 月給人件費が二重計上されていたバグ修正。
'*              :            （日別実働が月給者人件費を加味するようになった際の対応漏れ） by 鈴木
'*              : Rev 12.12.19 ウインズ独自の処理を削除（交通費、ｶｳﾝﾄ金額表示）
'*              :              金額表示項目の分析金額(売上基本)考慮
'*              :              仕入伝票の経費科目データを経費欄に表示          by 高木
'*              : Rev 13.4.18 簡易損益タブレット対応 by 田坂
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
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
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}
-->
</script>
<%
Dim agvalTblData()		'検索結果データ
Dim agvalTblCnt			'検索結果データ

Dim agstrSessionID		'ｾｯｼｮﾝID
Dim agstrUserID			'ﾕｰｻﾞｰID
Dim agintKigyoCd		'企業CD
Dim agstrKigyoName		'企業名称
Dim agintTenpoKbn		'店舗区分（0：店舗 1:本部）
Dim agintKeihiHyoujiKbn	'経費表示区分(0:予算 1:実績)
Dim agintJinkenhiHyoujiKbn	'人件費表示区分(0:勤怠 1:経費)
Dim agintSyuukei		'週計(0:週初曜日 1:月初)
Dim agintSyuukeiKbn		'週計区分(0:日明細 1:週計 2:帳票出力対象外)
Dim agintKingakuKbn		'金額表示区分(0:本部 1:店舗)
Dim apintKoutuuhi		'交通費表示(0:人件費に含む 1:表示しない)
Dim apintCountMoney		'ｶｳﾝﾄ金額(0:人件費に含む 1:表示しない)

Dim agstrNengetu		'年月
Dim agstrDateF(3)		'日付FROM
Dim agstrDateT(3)		'日付TO
Dim agstrSyuukeiDateF	'週計開始日
Dim agstrSyuukeiDateT	'週計終了日

Dim agstrSelTenpo		'選択店舗CD
Dim agintSelTenpoCnt	'選択店舗件数
Dim agstrSQL			'SQL文
Dim agstrSysDate		'ｼｽﾃﾑ日付
Dim agstrShimebi()		'締め日
Dim agstrTenpoData
Dim agintTenpoCnt
Dim apstrWkTime
Dim agintMarumeKubun	'丸め区分(0:四捨五入 1:切り上げ 2:切捨て)
Dim aglngDataCount		'処理データ件数カウンタ

'帳票表示設定取得関数用
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
Dim apstrMinusDispKbn	'帳票ﾏｲﾅｽ表示区分(0:-黒字 1:▲赤字)

Dim apblnFlgOutputSumKigyo		'企業総合計出力フラグ
Dim apblnFlgOutputSumTenpo		'店舗総合計出力フラグ
Dim apblnFlgTenpoNoSelect		'店舗選択無しフラグ
Dim apblnFlgTenpoMultiSelect	'店舗複数選択フラグ

'ループ処理用変数
Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
Dim apstrLoopKigyoCd			'ﾙｰﾌﾟ処理内企業CD
Dim apstrLoopTenpoCdCSV			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの件数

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
'*            : 2006/03/09 Rev 6.3.10 週計表示対応 by 安倍
'*          　: 2010/04/08 Rev 10.4.8 SVF化 by 田坂
'*            : 2010/04/16 Rev 10.4.16 FCジー・FCザー・SVR機能追加 by 田坂
'*            : 2010/08/24 Rev 10.8.24 金額表示区分追加 by 樋野
'************************************************************************
	Dim apstrTempDate
	Dim apstrDateDiff
	Dim apintLoop
	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xTempFromDate		'一時保存用変数(対象日From)
	Dim xTempEndDate		'一時保存用変数(対象日To)
	Dim xTempKessanbi		'一時保存用変数(決算日)
	Dim xTempGastudoFLG		'一時保存用変数(月度フラグ)
	Dim xTempSyuSyoYoubi	'一時保存用変数(週初曜日)
	Dim xSougoukeiFLG       '総合計出力フラグ

	'セッションチェック
	if not cfSessionChk then exit sub

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	call csSetPGSTATUS_H()
	apcntStatus = 20

	agstrSessionID	= Session.SessionID			'ｾｯｼｮﾝID
	agstrUserID		= Request("hidUserId")		'ﾕｰｻﾞｰID
	agintKigyoCd	= Request("hidKigyoCd")		'企業CD
	agstrKigyoName  = Session("wk_ComName")		'企業名称
	agintTenpoKbn	= Request("hidTenpoKbn")	'店舗区分
	agstrNengetu	= Request("Taisho_Year") & "/" & Request("Taisho_Month")
	'経費表示区分
	If CStr(Request("hidKeihiHyoujiKbn")) = "1" Then
		' 実績
		agintKeihiHyoujiKbn = 1
	Else
		' 予算
		agintKeihiHyoujiKbn = 0
	End If
	'人件費表示区分
	If CStr(Request("hidJinkenhiHyoujiKbn")) = "1" Then
		agintJinkenhiHyoujiKbn = 1
	Else
		agintJinkenhiHyoujiKbn = 0
	End If
	'週計
	If CStr(Request("hidSyuuKei")) = "1" Then
		agintSyuukei = 1
	Else
		agintSyuukei = 0
	End If
	'金額表示
	If CStr(Request("hidKingakuKbn")) = "1" Then
		agintKingakuKbn = 1		'店舗
	Else
		agintKingakuKbn = 0		'本部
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

	apstrWkTime     = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")

	'①データベース接続
	call cfConnectDatabase

	If PG_KANSHI = "ON" Then
		' 操作監視履歴に開始時刻を記録
		Call cfSrchWriteLog(False, apstrWkTime)
	End If

	'----------------------------------------------
	'　帳票ﾏｲﾅｽ表示区分の取得
	'----------------------------------------------
	If Not afGetMinusDisplayKbn() Then
		Exit Sub
	End If

	'----------------------------------------------
	'　処理対象企業、店舗の設定
	'----------------------------------------------
	If Not afSetOutputKigyoTenpo() Then
		call asMsgHTML("WKテーブルの作成に失敗しました","")
		Exit Sub
	End If

    'プログレス用カウンタ初期化
	apintLoop = 0
	
    '総合計出力フラグ初期化
	xSougoukeiFLG = True
	
	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	'▽▽▽▽ 企業毎ループここから ▽▽▽▽
	For xIdx = 0 To (apintKigyoCdLoopCnt - 1)

	    '週計区分初期化
	    agintSyuukeiKbn = 0

		'処理対象企業CD、店舗CDのセット
		agintKigyoCd = aparrKigyoLoopDataTbl(xIdx)
		agstrTenpoData = aparrTenpoCSVLoopDataTbl(xIdx)
		
	    If Right(Session("PROCID"),1) = 0 AND apblnFlgTenpoNoSelect Then
	    '通常機能＿本部ログイン＿店舗「選択なし」が選ばれている場合
	        agintTenpoCnt = 1
	    End If

		'損益基本マスタから丸め区分を取得
		If Not afGetSonekiKihon Then Exit Sub

		'締日取得
		if not afGetShimebi then exit sub

		'複数企業の対象期間が異なる場合、企業計を出力しない
		If apblnFlgOutputSumKigyo Then
			If xTempFromDate = "" Then
				'初回、一時変数に保存
				xTempFromDate = agstrSyuukeiDateF
				xTempEndDate  = agstrSyuukeiDateT
			Else
				'2回目以降、期間チェック
				apblnFlgOutputSumKigyo = (xTempFromDate = agstrSyuukeiDateF) And (xTempEndDate = agstrSyuukeiDateT)
			End If
		End If
		
		'総合計出力フラグをセット
		Call asSetSougoukeiFLG(xTempKessanbi,xTempGastudoFLG,xTempSyuSyoYoubi,xSougoukeiFLG)
				
		' 開始日を取得
		apstrTempDate = Format(agstrSyuukeiDateF, "yyyy/mm/dd")

		'----------------------------------------------
		'　帳票表示設定を取得
		'----------------------------------------------
		If Not cfGetRptDispConf( Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "WK_TBL", "企業CD", "店舗CD" _
							, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
							, xstrItemTenpoNM, False) Then
			'エラー
			call asMsgHTML("WKテーブルの作成に失敗しました","")
			call csOutputLogTxt(err.number, "Main(crw.asp):" & err.Description, "Error",Session("PROCID"))
			exit sub
		End If

		' 対象範囲日数分のデータを1日分ずつ登録
		Do Until apstrTempDate > Format(agstrSyuukeiDateT, "yyyy/mm/dd")

			If apstrTempDate < agstrDateF(0) Then
				' 処理対象日が前月度の場合の対象範囲日数を取得
				apstrDateDiff = CLng(DateDiff("d", agstrDateF(1), agstrDateT(1))) + 1
			Else
				If apstrTempDate > agstrDateT(0) Then
					' 処理対象日が次月度の場合の対象範囲日数を取得
					apstrDateDiff = CLng(DateDiff("d", agstrDateF(2), agstrDateT(2))) + 1
				Else
					' 処理対象日が決算日の範囲内の場合の対象範囲日数を取得
					apstrDateDiff = CLng(DateDiff("d", agstrDateF(0), agstrDateT(0))) + 1
				End If
			End If

			If afInsertData(apstrTempDate, apstrDateDiff) = False Then Exit Sub

			If apintLoop Mod (2 * apintKigyoCdLoopCnt) = 0 Then
				Call csSetPGSTATUS_Bar(1)
			End If

			' 次の日付へインクリメント
			apstrTempDate = Format(DateAdd("d", 1, apstrTempDate), "yyyy/mm/dd")
			apintLoop = apintLoop + 1
		Loop

		' 週計区分を変更
		agintSyuukeiKbn = 1
		' 開始日を取得
		apstrTempDate = Format(agstrSyuukeiDateF, "yyyy/mm/dd")
		' 週計行分のデータを登録
		Do Until Format(apstrTempDate, "yyyy/mm/dd") > Format(agstrSyuukeiDateT, "yyyy/mm/dd")
			If afInsertSyuukeiData(apstrTempDate) = False Then Exit Sub
			' 次の「週」の開始日付へインクリメント
			apstrTempDate = Format(DateAdd("d", 7, apstrTempDate), "yyyy/mm/dd")
		Loop

		' データのない店舗のデータは削除
		If afDeleteSyuukeiData = False Then Exit Sub

	Next
	'△△△△ 企業毎ループここまで △△△△
	
	If apblnFlgOutputSumKigyo Or apblnFlgOutputSumTenpo Or xSougoukeiFLG Then
		'合計データ出力フラグが立っている場合のみ全店舗合計を出力
		If afInsertTotalData = False Then Exit Sub
	End If
	
	' レポートを出力
	Call afOpenRpt

End Sub
%>

<%
Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Function afSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業/店舗の設定
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/04/16 Rev 10.4.16 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xarrTempTenpos
	Dim xstrReqSelKigyoCSV	'前画面選択企業CDのCSV
	Dim xstrReqSelTenpoCSV	'前画面選択店舗CDのCSV(ｼﾞｰｻﾞｰSVRの場合は企業CD+店舗CD)
	
On Error Resume Next
	
	afSetOutputKigyoTenpo = False
	
	'合計出力フラグ、店舗選択フラグを初期化
	apblnFlgOutputSumKigyo   = False
	apblnFlgOutputSumTenpo   = False
	apblnFlgTenpoNoSelect    = False
	apblnFlgTenpoMultiSelect = False
	
	'前画面入力値を取得
	xstrReqSelKigyoCSV = Replace(CStr(Request("selKigyoList")), " ", "")
	xstrReqSelTenpoCSV = Replace(CStr(Request("selTenpo")), " ", "")
	If Len(xstrReqSelTenpoCSV) = 0 Then
	    xstrReqSelTenpoCSV = Request("hidTenpoCd")  '店舗CD
	End If
	
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(xstrReqSelTenpoCSV, "NOSELECT") <> 0 Then
		apblnFlgTenpoNoSelect  = True
		If Not cfGetTenpoCSV(Session("wk_ComCD"), Session("LogonId"), 0, Right(Session("PROCID"),1), xstrReqSelTenpoCSV, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
			apintError = SQL_NG
			Exit Function
		End If
	Else
		apblnFlgTenpoNoSelect    = False
		apblnFlgTenpoMultiSelect = (InStr(xstrReqSelTenpoCSV, ",") <> 0)
		'各コードをｼﾝｸﾞﾙｸｫｰﾄで囲う(SQL実行時のｵｰﾊﾞｰﾌﾛｰ回避のため)
		xstrReqSelTenpoCSV = "'" & Replace(xstrReqSelTenpoCSV, ",", "','") & "'"
	End If
	
	'表示対象企業・店舗取得
	xSql = ""
	xSql = xSql & "SELECT M_企業.企業CD"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
	xSql = xSql & " WHERE 1 = 1"
	Select Case Right(Session("PROCID"), 1)
		Case "0"	'★通常機能
			xSql = xSql & "  AND M_企業.企業CD = " & agintKigyoCd
			xSql = xSql & "  AND M_店舗.店舗CD IN (" & xstrReqSelTenpoCSV & ")"
		Case "1","2"	'★ｼﾞｰ/ｻﾞｰ機能
			If xstrReqSelKigyoCSV <> "0" Then
				'企業選択が有る場合
				xSql = xSql & "  AND M_企業.企業CD = " & xstrReqSelKigyoCSV
			End If
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
		Case "3"	'★SVR機能
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 0
			Exit Function
	End Select
	
	'取得データを企業別に分類しながら配列にセット
	apintKigyoCdLoopCnt = 0
	For xIdx = 0 To (xintTempCnt - 1)
		If xIdx = 0 Then
			'初回時、データセット
			Redim aparrKigyoLoopDataTbl(0)
			Redim aparrTenpoCSVLoopDataTbl(0)
			apintKigyoCdLoopCnt = 1
			aparrKigyoLoopDataTbl(0)    = Trim(CStr(xarrTempTbl(0, 0)))
			aparrTenpoCSVLoopDataTbl(0) = Trim(CStr(xarrTempTbl(1, 0)))
		Else
			'２回目以降、企業ブレイクを監視
			If Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx))) Then
				'企業か業態のブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)
				Redim Preserve aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt)
				aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)    = Trim(CStr(xarrTempTbl(0, xIdx)))
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt) = Trim(CStr(xarrTempTbl(1, xIdx)))
				apintKigyoCdLoopCnt = apintKigyoCdLoopCnt + 1
			Else
				'同一企業の場合、店舗CDを追加
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) = aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) & "," & Trim(CStr(xarrTempTbl(1, xIdx)))
			End If
		End If
	Next
	
	'店舗選択無しの場合、合計フラグの設定を行う
	If apblnFlgTenpoNoSelect Then
		apblnFlgOutputSumKigyo = (apintKigyoCdLoopCnt <> 1)
		apblnFlgOutputSumTenpo = (apintKigyoCdLoopCnt = 1)
	End If
	
	afSetOutputKigyoTenpo = True
End Function
%>

<%
Function afInsertData(apstrDate, apstrDateDiff)
'************************************************************************
'*  関数名      : Function afInsertData()
'*  機能概要    : SQL作成
'*  引数        : apstrDate: 検索対象年月
'*              : apstrDateDiff: 対象範囲日数
'*  戻り値      : True:正常, False:異常
'*  備考        :
'*  更新履歴    : 2006/03/09 Rev 6.3.10 新規作成
'*              : 2010/04/08 Rev 10.4.8 SVF化 by 田坂
'*              : Rev 12.7.5 月給人件費が二重計上されていたバグ修正。
'*              :            （日別実働が月給者人件費を加味するようになった際の対応漏れ） by 鈴木
'*				: Rev 12.12.19 ウインズ独自の処理を削除（交通費、ｶｳﾝﾄ金額表示）
'*				:			   金額表示項目の分析金額(売上基本)考慮
'*				:			   仕入伝票の経費科目データを経費欄に表示          by 高木
'************************************************************************
Dim apintidx
Dim xCnt
Dim apintSyuukeiKbn
Dim apstrNengetu

	afInsertData = False
	xCnt=0

	on error resume next

	If apstrDate < agstrDateF(0) Or agstrDateT(0) < apstrDate Then
		' 検索対象日時が帳票出力の範囲外の場合は週計区分に2を設定
		apintSyuukeiKbn = 2
		
		If apstrDate < agstrDateF(0) Then
			' 検索対象年月に前月度を設定
			apstrNengetu = Format(DateAdd("m", -1, agstrNengetu), "yyyy/mm")
		Else
			' 検索対象年月に次月度を設定
			apstrNengetu = Format(DateAdd("m", 1, agstrNengetu), "yyyy/mm")
		End If
	Else
		' 検索対象日時が帳票出力の範囲内ならば週計区分に(0:日明細 1:週計)を設定
		apintSyuukeiKbn = agintSyuukeiKbn
		' 検索対象年月に当月度を設定
		apstrNengetu = agstrNengetu
	End If
	
	
	'SQL作成
	agstrSQL = ""
	agstrSQL = agstrSQL & "INSERT INTO SVF_日次損益表 "
	agstrSQL = agstrSQL & "     ( SESSIONID"
	agstrSQL = agstrSQL & "     , 作成日時"
	agstrSQL = agstrSQL & "     , 企業CD"
	agstrSQL = agstrSQL & "     , 企業CDL"
	agstrSQL = agstrSQL & "     , 企業名称L"
	agstrSQL = agstrSQL & "     , 企業名称R"
	agstrSQL = agstrSQL & "     , 店舗CD"
	agstrSQL = agstrSQL & "     , 店舗名称"
	agstrSQL = agstrSQL & "     , 業態地区CD"
	agstrSQL = agstrSQL & "     , 業態地区名称"
	agstrSQL = agstrSQL & "     , 対象年月"
	agstrSQL = agstrSQL & "     , 年月日"
	agstrSQL = agstrSQL & "     , 天候"
	agstrSQL = agstrSQL & "     , 純売上"
	agstrSQL = agstrSQL & "     , 純売上累計"
	agstrSQL = agstrSQL & "     , 伝票合計金額"
	agstrSQL = agstrSQL & "     , 伝票合計金額累計"
	agstrSQL = agstrSQL & "     , 人件費"
	agstrSQL = agstrSQL & "     , 人件費累計"
	agstrSQL = agstrSQL & "     , 予算金額"
	agstrSQL = agstrSQL & "     , 予算金額累計"
	agstrSQL = agstrSQL & "     , 週計区分"
	agstrSQL = agstrSQL & "     ) "
	agstrSQL = agstrSQL & "SELECT '" & agstrSessionID & "'"
	agstrSQL = agstrSQL & "     , '" & apstrWkTime & "'"
	agstrSQL = agstrSQL & "     , WK_TBL.企業CD "
	agstrSQL = agstrSQL & "     , " & xstrItemKigyoCD_L & " AS 企業CDL"
	agstrSQL = agstrSQL & "     , " & xstrItemKigyoNM_L & " AS 企業名称L"
	agstrSQL = agstrSQL & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	agstrSQL = agstrSQL & "     , WK_TBL.店舗CD "
	agstrSQL = agstrSQL & "     , " & xstrItemTenpoNM & " AS 店舗名称"
	agstrSQL = agstrSQL & "     , 0 AS 業態地区CD "
	agstrSQL = agstrSQL & "     , '' AS 業態地区名称 "
	agstrSQL = agstrSQL & "     , '" & agstrNengetu & "' AS 対象年月 "
	agstrSQL = agstrSQL & "     , WK_TBL.年月日 "
	agstrSQL = agstrSQL & "     , IsNull( W_売上.天候 , 0 ) AS 天候 "
	
''	agstrSQL = agstrSQL & "     , IsNull( W_売上.純売上 , 0 ) AS 純売上 "
	agstrSQL = agstrSQL & "     , CASE WK_TBL.分析金額 "
	agstrSQL = agstrSQL & "			WHEN 0 THEN IsNull(W_売上.総売上, 0) + IsNull(W_売上.消費税, 0) "
	agstrSQL = agstrSQL & "     	WHEN 1 THEN IsNull(W_売上.総売上, 0) "
	agstrSQL = agstrSQL & "			WHEN 2 THEN IsNull(W_売上.純売上, 0) + IsNull(W_売上.消費税, 0) "
	agstrSQL = agstrSQL & "     	WHEN 3 THEN IsNull(W_売上.純売上, 0) "
	agstrSQL = agstrSQL & "     	ELSE IsNull(W_売上.総売上, 0) "
	agstrSQL = agstrSQL & "       END 純売上"
	
	agstrSQL = agstrSQL & "     , 0 AS 純売上累計 "
	
''	agstrSQL = agstrSQL & "     , IsNull( W_仕入.伝票合計金額 , 0 ) as 伝票合計金額 "
	agstrSQL = agstrSQL & "     , CASE WHEN (WK_TBL.分析金額 = 0 OR WK_TBL.分析金額 = 2) THEN "
	agstrSQL = agstrSQL & "     		IsNull(W_仕入.伝票合計金額, 0) + IsNull(W_仕入.伝票外税消費税金額, 0) "
	agstrSQL = agstrSQL & "     	ELSE "
	agstrSQL = agstrSQL & "     		IsNull(W_仕入.伝票合計金額, 0) "
	agstrSQL = agstrSQL & "       END 伝票合計金額 "

	agstrSQL = agstrSQL & "     , 0 AS 伝票合計金額累計 "
	agstrSQL = agstrSQL & "     , IsNull( W_人件費.人件費 , 0 ) AS 人件費 "
	agstrSQL = agstrSQL & "     , 0 AS 人件費累計 "
	agstrSQL = agstrSQL & "     , IsNull( W_経費.予算金額 , 0 ) AS 予算金額 "
	agstrSQL = agstrSQL & "     , 0 AS 予算金額累計 "
	agstrSQL = agstrSQL & "     , " & apintSyuukeiKbn & " AS 週計区分"
	agstrSQL = agstrSQL & "  FROM (SELECT M_店舗.企業CD "
	agstrSQL = agstrSQL & " 		    , M_店舗.店舗CD"
	agstrSQL = agstrSQL & "             , M_店舗.店舗名称"
	agstrSQL = agstrSQL & " 		    , '" & apstrDate & "' as 年月日"
	agstrSQL = agstrSQL & "             , IsNull(M_売上基本.分析金額, 1) 分析金額"
	agstrSQL = agstrSQL & " 	     FROM M_企業"
	agstrSQL = agstrSQL & "          LEFT JOIN"
	agstrSQL = agstrSQL & "               (SELECT *"
	agstrSQL = agstrSQL & "                  FROM M_店舗"
	agstrSQL = agstrSQL & "                 WHERE 企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & "                   AND 店舗区分 = 0 "
	If CLng(agintTenpoCnt) <> 1 Then
		agstrSQL = agstrSQL & "                   AND 店舗CD in (" & agstrTenpoData & ") "
	End If
	agstrSQL = agstrSQL & " 	          ) M_店舗"
	agstrSQL = agstrSQL & " 		   ON M_企業.企業CD = M_店舗.企業CD"
	agstrSQL = agstrSQL & "          LEFT JOIN"
	agstrSQL = agstrSQL & "               (SELECT 企業CD, 分析金額"
	agstrSQL = agstrSQL & "                  FROM M_売上基本"
	agstrSQL = agstrSQL & "                 WHERE 企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " 	          ) M_売上基本"
	agstrSQL = agstrSQL & " 		   ON M_企業.企業CD = M_売上基本.企業CD"
	agstrSQL = agstrSQL & "         WHERE M_企業.企業CD = " & agintKigyoCd
	If CLng(agintTenpoCnt) <> 1 Then
		agstrSQL = agstrSQL & "           AND 店舗CD IN (" & agstrTenpoData & ") "
	End If
	agstrSQL = agstrSQL & "       ) WK_TBL"
	'                     帳票表示設定JOIN
	agstrSQL = agstrSQL & xstrJoinSql
	'                     売上データJOIN
	agstrSQL = agstrSQL & "  LEFT JOIN"
	agstrSQL = agstrSQL & "       (SELECT A_日別売上F.企業CD"
	agstrSQL = agstrSQL & "             , A_日別売上F.店舗CD"
	agstrSQL = agstrSQL & "             , A_日別売上F.売上日"
	agstrSQL = agstrSQL & "             , A_日別売上F.天候"
	agstrSQL = agstrSQL & "             , A_日別売上F.総売上 "
	agstrSQL = agstrSQL & "             , A_日別売上F.純売上 "
	agstrSQL = agstrSQL & "             , A_日別売上F.消費税 "
	agstrSQL = agstrSQL & "          FROM A_日別売上F "
	agstrSQL = agstrSQL & "         WHERE 企業CD = " & agintKigyoCd
	If CLng(agintTenpoCnt) <> 1 Then
		agstrSQL = agstrSQL & "           AND 店舗CD IN (" & agstrTenpoData & ") "
	End If
	agstrSQL = agstrSQL & "           AND 売上日 = '" & apstrDate & "' "
	agstrSQL = agstrSQL & "       ) W_売上"
	agstrSQL = agstrSQL & "    ON WK_TBL.企業CD = W_売上.企業CD"
	agstrSQL = agstrSQL & "   AND WK_TBL.店舗CD = W_売上.店舗CD"
	agstrSQL = agstrSQL & "   AND WK_TBL.年月日 = W_売上.売上日"
	'                     仕入データJOIN
	agstrSQL = agstrSQL & "  LEFT JOIN"
	agstrSQL = agstrSQL & "       (SELECT S_仕入伝票HF.企業CD"
	agstrSQL = agstrSQL & "             , S_仕入伝票HF.店舗CD"
	agstrSQL = agstrSQL & "             , S_仕入伝票HF.精算仕入日"
	agstrSQL = agstrSQL & " 		    , Sum(case when S_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
	If agintKingakuKbn = 0	 Then	'本部金額
		agstrSQL = agstrSQL & "				S_仕入伝票HF.伝票合計金額) as 伝票合計金額 "
	Else							'店舗金額
		agstrSQL = agstrSQL & "				S_仕入伝票HF.店舗伝票合計金額) as 伝票合計金額 "
	End If
	agstrSQL = agstrSQL & " 		    , Sum(case when S_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
	If agintKingakuKbn = 0	 Then	'本部金額
		agstrSQL = agstrSQL & "				S_仕入伝票HF.伝票外税消費税金額) as 伝票外税消費税金額 "
	Else							'店舗金額
		agstrSQL = agstrSQL & "				S_仕入伝票HF.店舗伝票外税消費税金額) as 伝票外税消費税金額 "
	End If
	agstrSQL = agstrSQL & "          FROM S_仕入伝票HF"
	agstrSQL = agstrSQL & "         INNER JOIN"
	agstrSQL = agstrSQL & "               (select * from M_科目 where 企業CD = " & agintKigyoCd & " and 経費区分 = 0 "
	agstrSQL = agstrSQL & "               ) M_科目"
	agstrSQL = agstrSQL & "            ON S_仕入伝票HF.企業CD = M_科目.企業CD"
	agstrSQL = agstrSQL & "           AND S_仕入伝票HF.科目CD = M_科目.科目CD "
	agstrSQL = agstrSQL & "          LEFT JOIN"
	agstrSQL = agstrSQL & "               M_店舗"
	agstrSQL = agstrSQL & "            ON S_仕入伝票HF.企業CD = M_店舗.企業CD"
	agstrSQL = agstrSQL & "           AND S_仕入伝票HF.店舗CD = M_店舗.店舗CD "
	agstrSQL = agstrSQL & "         WHERE S_仕入伝票HF.企業CD = " & agintKigyoCd
	If CLng(agintTenpoCnt) <> 1 Then
		agstrSQL = agstrSQL & "           AND S_仕入伝票HF.店舗CD IN (" & agstrTenpoData & ") "
	End If
	agstrSQL = agstrSQL & "           AND S_仕入伝票HF.精算仕入日 = '" & apstrDate & "' "
	agstrSQL = agstrSQL & " 	    GROUP BY"
	agstrSQL = agstrSQL & " 	          S_仕入伝票HF.企業CD"
	agstrSQL = agstrSQL & " 	        , S_仕入伝票HF.店舗CD"
	agstrSQL = agstrSQL & " 	        , S_仕入伝票HF.精算仕入日 "
	agstrSQL = agstrSQL & "       ) W_仕入"
	agstrSQL = agstrSQL & "    ON WK_TBL.企業CD = W_仕入.企業CD"
	agstrSQL = agstrSQL & "   AND WK_TBL.店舗CD = W_仕入.店舗CD"
	agstrSQL = agstrSQL & "   AND WK_TBL.年月日 = W_仕入.精算仕入日"
	'                     人件費データJOIN
	agstrSQL = agstrSQL & "  LEFT JOIN"
	agstrSQL = agstrSQL & "       ("
	If agintJinkenhiHyoujiKbn = 0 Then
		' 勤怠データから人件費を取得
		agstrSQL = agstrSQL & "SELECT B_日別実働時間F.企業CD"
		agstrSQL = agstrSQL & "     , B_日別実働時間F.店舗CD"
		agstrSQL = agstrSQL & "	    , B_日別実働時間F.年月日"
		agstrSQL = agstrSQL & "	    , (SUM(B_日別実働時間F.人件費)"
		agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠ｻﾌﾞ.月給人件費),0)"
		If apintKoutuuhi = 0 Then
			'交通費含む
			agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠ｻﾌﾞ.交通費),0)"
		End If
		If apintCountMoney = 0 Then
			'ｶｳﾝﾄ金額含む
			agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠ｻﾌﾞ.ｶｳﾝﾄ金額1),0)"
			agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠ｻﾌﾞ.ｶｳﾝﾄ金額2),0)"
			agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠ｻﾌﾞ.ｶｳﾝﾄ金額3),0)"
		End If
		agstrSQL = agstrSQL & "	      ) AS 人件費 "
		agstrSQL = agstrSQL & "  FROM B_日別実働時間F"
		agstrSQL = agstrSQL & "  LEFT JOIN"
		agstrSQL = agstrSQL & "       (SELECT B_勤怠F.企業CD"
		agstrSQL = agstrSQL & "             , B_勤怠F.年月日"
		agstrSQL = agstrSQL & "             , B_勤怠F.店舗CD"
		agstrSQL = agstrSQL & "             , B_勤怠F.部署CD"
		'                                   ↓実労働時間が0以外の月給人件費は既に日別実働時間に加味されているため
		'                                   ↓実労働時間が0の場合のみ月給人件費を取得する
		agstrSQL = agstrSQL & "             , SUM(CASE WHEN B_勤怠F.実労働時間 = 0 THEN B_勤怠ｻﾌﾞF.月給人件費 ELSE 0 END) AS 月給人件費"
		agstrSQL = agstrSQL & "             , SUM(B_勤怠ｻﾌﾞF.交通費) AS 交通費"
		agstrSQL = agstrSQL & "             , SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1) AS ｶｳﾝﾄ金額1"
		agstrSQL = agstrSQL & "             , SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2) AS ｶｳﾝﾄ金額2"
		agstrSQL = agstrSQL & "             , SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3) AS ｶｳﾝﾄ金額3"
		agstrSQL = agstrSQL & "          FROM B_勤怠F"
		agstrSQL = agstrSQL & "          LEFT JOIN"
		agstrSQL = agstrSQL & "               B_勤怠ｻﾌﾞF"
		agstrSQL = agstrSQL & "            ON B_勤怠F.企業CD = B_勤怠ｻﾌﾞF.企業CD"
		agstrSQL = agstrSQL & "           AND B_勤怠F.社員CD = B_勤怠ｻﾌﾞF.社員CD"
		agstrSQL = agstrSQL & "           AND B_勤怠F.年月日 = B_勤怠ｻﾌﾞF.年月日"
		agstrSQL = agstrSQL & "         WHERE B_勤怠F.企業CD = " & agintKigyoCd
		If CLng(agintTenpoCnt) <> 1 Then
			agstrSQL = agstrSQL & "           AND B_勤怠F.店舗CD IN (" & agstrTenpoData & ") "
		End If
		agstrSQL = agstrSQL & "           AND B_勤怠F.年月日 = '" & apstrDate & "'"
		agstrSQL = agstrSQL & "         GROUP BY"
		agstrSQL = agstrSQL & "               B_勤怠F.企業CD"
		agstrSQL = agstrSQL & "             , B_勤怠F.年月日"
		agstrSQL = agstrSQL & "             , B_勤怠F.店舗CD"
		agstrSQL = agstrSQL & "             , B_勤怠F.部署CD"
		agstrSQL = agstrSQL & "       ) AS TBL_勤怠ｻﾌﾞ"
		agstrSQL = agstrSQL & "    ON B_日別実働時間F.企業CD = TBL_勤怠ｻﾌﾞ.企業CD"
		agstrSQL = agstrSQL & "   AND B_日別実働時間F.店舗CD = TBL_勤怠ｻﾌﾞ.店舗CD"
		agstrSQL = agstrSQL & "   AND B_日別実働時間F.年月日 = TBL_勤怠ｻﾌﾞ.年月日"
		agstrSQL = agstrSQL & "   AND B_日別実働時間F.部署CD = TBL_勤怠ｻﾌﾞ.部署CD"
		agstrSQL = agstrSQL & " WHERE B_日別実働時間F.企業CD = " & agintKigyoCd
		If CLng(agintTenpoCnt) <> 1 Then
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.店舗CD IN (" & agstrTenpoData & ") "
		End If
		agstrSQL = agstrSQL & "   AND B_日別実働時間F.年月日 = '" & apstrDate & "'"
		agstrSQL = agstrSQL & " GROUP BY"
		agstrSQL = agstrSQL & "       B_日別実働時間F.企業CD"
		agstrSQL = agstrSQL & "     , B_日別実働時間F.店舗CD"
		agstrSQL = agstrSQL & "     , B_日別実働時間F.年月日"
	Else
		If agintKeihiHyoujiKbn = 1 Then
			' 経費実績から人件費を取得
			agstrSQL = agstrSQL & "SELECT F_経費実績F.企業CD"
			agstrSQL = agstrSQL & "     , F_経費実績F.店舗CD"
			agstrSQL = agstrSQL & "     , F_経費実績F.年月日"
			agstrSQL = agstrSQL & "     , Sum(F_経費実績F.実績金額) AS 人件費"
			agstrSQL = agstrSQL & "  FROM F_経費実績F"
			agstrSQL = agstrSQL & " INNER JOIN"
			agstrSQL = agstrSQL & "       (SELECT * FROM M_科目 WHERE 企業CD = " & agintKigyoCd & " AND 経費区分 = 1 AND 人件費区分 = 1 "
			agstrSQL = agstrSQL & "       ) M_科目"
			agstrSQL = agstrSQL & "    ON F_経費実績F.企業CD = M_科目.企業CD"
			agstrSQL = agstrSQL & "   AND F_経費実績F.科目CD = M_科目.科目CD "
			agstrSQL = agstrSQL & " WHERE F_経費実績F.企業CD = " & agintKigyoCd
			If CLng(agintTenpoCnt) <> 1 Then
				' 本部ログイン時で選択なしが選ばれている場合以外
				agstrSQL = agstrSQL & "   AND F_経費実績F.店舗CD IN (" & agstrTenpoData & ") "
			End If
			agstrSQL = agstrSQL & "   AND F_経費実績F.年月日 = '" & apstrDate & "' "
			agstrSQL = agstrSQL & " GROUP BY"
			agstrSQL = agstrSQL & "       F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.年月日 "
		Else
			' 経費予算から人件費を取得
			agstrSQL = agstrSQL & " 	select	F_経費予算F.企業CD, F_経費予算F.店舗CD, '" & apstrDate & "' as 年月日 "
			If apstrDate = agstrDateT(0) Or apstrDate = agstrDateT(1) Or apstrDate = agstrDateT(2) Then
				' 処理対象日が月末日ならば平均化して誤差の生じている分を加算して人件費として設定
				agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
				agstrSQL = agstrSQL & " 	sum(F_経費予算F.予算金額) - "
				If CLng(agintMarumeKubun) = 0 Then
					' 丸め区分が四捨五入の場合
					agstrSQL = agstrSQL & " 	(Round((sum(F_経費予算F.予算金額) / " & apstrDateDiff & "), 0, 0) "
				Else
					If CLng(agintMarumeKubun) = 1 Then
						' 丸め区分が切り上げの場合
						agstrSQL = agstrSQL & " 	(ceiling((sum(F_経費予算F.予算金額) / " & apstrDateDiff & ")) "
					Else
						' 丸め区分が切捨ての場合
						agstrSQL = agstrSQL & " 	(Round((sum(F_経費予算F.予算金額) / " & apstrDateDiff & "), 0, 1) "
					End If
				End If
				agstrSQL = agstrSQL & " 	* " & apstrDateDiff - 1 & ") end as 人件費 "
			Else
				' 処理対象日が月末日以外の日付の場合
				agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
				If CLng(agintMarumeKubun) = 0 Then
					' 丸め区分が四捨五入の場合
					agstrSQL = agstrSQL & " 	Round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 0) "
				Else
					If CLng(agintMarumeKubun) = 1 Then
						' 丸め区分が切り上げの場合
						agstrSQL = agstrSQL & " 	ceiling(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ") "
					Else
						' 丸め区分が切り捨ての場合
						agstrSQL = agstrSQL & " 	Round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 1) "
					End If
				End If
				agstrSQL = agstrSQL & " 	end as 人件費 "
			End If
			agstrSQL = agstrSQL & " 	from	F_経費予算F inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_科目 where 企業CD = " & agintKigyoCd & " and 経費区分 = 1 and 人件費区分 = 1 "
			agstrSQL = agstrSQL & " 	) as M_科目 on "
			agstrSQL = agstrSQL & " 		F_経費予算F.企業CD = M_科目.企業CD and F_経費予算F.科目CD = M_科目.科目CD "
			agstrSQL = agstrSQL & " 	where	F_経費予算F.企業CD = " & agintKigyoCd
			If CLng(agintTenpoCnt) <> 1 Then
				' 本部ログイン時で選択なしが選ばれている場合以外
				agstrSQL = agstrSQL & " 	and F_経費予算F.店舗CD in (" & agstrTenpoData & ") "
			End If
			agstrSQL = agstrSQL & " 	and F_経費予算F.年月 = '" & apstrNengetu & "' "
			agstrSQL = agstrSQL & " 	group by F_経費予算F.企業CD, F_経費予算F.店舗CD "
		End If
	End If
	agstrSQL = agstrSQL & "       ) W_人件費"
	agstrSQL = agstrSQL & "    ON WK_TBL.企業CD = W_人件費.企業CD"
	agstrSQL = agstrSQL & "   AND WK_TBL.店舗CD = W_人件費.店舗CD"
	agstrSQL = agstrSQL & "   AND WK_TBL.年月日 = W_人件費.年月日"
	'                     経費データJOIN
	agstrSQL = agstrSQL & " left join "
	agstrSQL = agstrSQL & " ( "
	If agintKeihiHyoujiKbn = 1 Then
		' 経費実績から経費を取得
''		agstrSQL = agstrSQL & " 	select	F_経費実績F.企業CD, F_経費実績F.店舗CD, sum(F_経費実績F.実績金額) as 予算金額, F_経費実績F.年月日 "
''		agstrSQL = agstrSQL & " 	from F_経費実績F inner join ( "
''		agstrSQL = agstrSQL & " 		select * from M_科目 where 企業CD = " & agintKigyoCd & " and 経費区分 = 1 and 人件費区分 = 0 "
''		agstrSQL = agstrSQL & " 	) as M_科目 on "
''		agstrSQL = agstrSQL & " 		F_経費実績F.企業CD = M_科目.企業CD and F_経費実績F.科目CD = M_科目.科目CD "
''		agstrSQL = agstrSQL & " 	where F_経費実績F.企業CD = " & agintKigyoCd
''		If CLng(agintTenpoCnt) <> 1 Then
''			' 本部ログイン時で選択なしが選ばれている場合以外
''			agstrSQL = agstrSQL & " 	and F_経費実績F.店舗CD in (" & agstrTenpoData & ") "
''		End If
''		agstrSQL = agstrSQL & " 	and F_経費実績F.年月日 =  '" & apstrDate & "' "
''		agstrSQL = agstrSQL & " 	group by F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.年月日 "		
		
		agstrSQL = agstrSQL & " 	SELECT  WK_経費実績.企業CD, WK_経費実績.店舗CD, WK_経費実績.年月日, SUM(WK_経費実績.実績金額) 予算金額 "
		agstrSQL = agstrSQL & " 	FROM "
		agstrSQL = agstrSQL & " 		(SELECT S_仕入伝票HF.企業CD, S_仕入伝票HF.店舗CD, S_仕入伝票HF.精算仕入日 年月日 "
		agstrSQL = agstrSQL & "				, SUM(CASE WHEN (M_売上基本.分析金額 = 0 OR M_売上基本.分析金額 = 2) THEN "
		agstrSQL = agstrSQL & " 						case when S_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
		If agintKingakuKbn = 0	 Then						'本部金額
			agstrSQL = agstrSQL & "							(伝票合計金額 + 伝票外税消費税金額) "
		Else												'店舗金額
			agstrSQL = agstrSQL & "							(店舗伝票合計金額 + 店舗伝票外税消費税金額) "
		End If
		agstrSQL = agstrSQL & "					 	ELSE "
		agstrSQL = agstrSQL & " 						case when S_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
		If agintKingakuKbn = 0	 Then						'本部金額
			agstrSQL = agstrSQL & "							伝票合計金額 "
		Else												'店舗金額
			agstrSQL = agstrSQL & "							店舗伝票合計金額 "
		End If
		agstrSQL = agstrSQL & "				  	END) 実績金額 "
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
		If CLng(agintTenpoCnt) <> 1 Then
			agstrSQL = agstrSQL & " 			AND 店舗CD IN (" & agstrTenpoData & ") " 
		End If
		agstrSQL = agstrSQL & " 				AND 精算仕入日 = '" & apstrDate & "' "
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
		If CLng(agintTenpoCnt) <> 1 Then
			agstrSQL = agstrSQL & " 			AND F_経費実績F.店舗CD IN (" & agstrTenpoData & ") " 
		End If
		agstrSQL = agstrSQL & " 				AND F_経費実績F.年月日 = '" & apstrDate & "' "
		agstrSQL = agstrSQL & " 			GROUP BY F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.年月日 "
		agstrSQL = agstrSQL & " 		) WK_経費実績 "
		agstrSQL = agstrSQL & " 	GROUP BY WK_経費実績.企業CD, WK_経費実績.店舗CD, WK_経費実績.年月日 "
		
	Else
		' 経費予算から経費を取得
		agstrSQL = agstrSQL & " 	select F_経費予算F.企業CD, F_経費予算F.店舗CD"
		If apstrDate = agstrDateT(0) Or apstrDate = agstrDateT(1) Or apstrDate = agstrDateT(2) Then
			' 処理対象日が月末日ならば平均化して誤差の生じている分を加算して経費として設定
			agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
			agstrSQL = agstrSQL & " 	sum(F_経費予算F.予算金額) - "
			If CLng(agintMarumeKubun) = 0 Then
				' 丸め区分が四捨五入の場合
				agstrSQL = agstrSQL & " 	(Round((sum(F_経費予算F.予算金額) / " & apstrDateDiff & "), 0, 0) "
			Else
				If CLng(agintMarumeKubun) = 1 Then
					' 丸め区分が切り上げの場合
					agstrSQL = agstrSQL & " 	(ceiling(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ") "
				Else
					' 丸め区分が切り捨ての場合
					agstrSQL = agstrSQL & " 	(Round((sum(F_経費予算F.予算金額) / " & apstrDateDiff & "), 0, 1) "
				End If
			End If
			agstrSQL = agstrSQL & " 	* " & apstrDateDiff - 1 & ") end as 予算金額 "
		Else
			agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
			If CLng(agintMarumeKubun) = 0 Then
				' 丸め区分が四捨五入の場合
				agstrSQL = agstrSQL & " 	Round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 0) "
			Else
				If CLng(agintMarumeKubun) = 1 Then
					' 丸め区分が切り上げの場合
					agstrSQL = agstrSQL & " 	ceiling(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ") "
				Else
					' 丸め区分が切り捨ての場合
					agstrSQL = agstrSQL & " 	Round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 1) "
				End If
			End If
			agstrSQL = agstrSQL & " 	end as 予算金額 "
		End If
		agstrSQL = agstrSQL & " 	, '" & apstrDate & "' as 年月日 "
		agstrSQL = agstrSQL & " 	from F_経費予算F inner join ( "
		agstrSQL = agstrSQL & " 		select * from M_科目 where 企業CD = " & agintKigyoCd & " and 経費区分 = 1 and 人件費区分 = 0 "
		agstrSQL = agstrSQL & " 	) as M_科目 on "
		agstrSQL = agstrSQL & " 		F_経費予算F.企業CD = M_科目.企業CD and F_経費予算F.科目CD = M_科目.科目CD "
		agstrSQL = agstrSQL & " 	where F_経費予算F.企業CD = " & agintKigyoCd
		If CLng(agintTenpoCnt) <> 1 Then
			' 本部ログイン時で選択なしが選ばれている場合以外
			agstrSQL = agstrSQL & " 	and F_経費予算F.店舗CD in (" & agstrTenpoData & ") "
		End If
		agstrSQL = agstrSQL & " 	and F_経費予算F.年月 = '" & apstrNengetu & "' "
		agstrSQL = agstrSQL & " 	group by F_経費予算F.企業CD, F_経費予算F.店舗CD "
	End If
	agstrSQL = agstrSQL & " ) as W_経費 on "
	agstrSQL = agstrSQL & " 	WK_TBL.企業CD = W_経費.企業CD and "
	agstrSQL = agstrSQL & " 	WK_TBL.店舗CD = W_経費.店舗CD and "
	agstrSQL = agstrSQL & " 	WK_TBL.年月日 = W_経費.年月日 "
	'SQL実行
	objConn.execute agstrSQL,xCnt

	If err<>0 Then
		'エラー
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & agstrSQL, "Error",Session("PROCID"))
		agintErrType = 99
		Call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		Exit Function
	end if
	If xCnt=0 Then
		'データ無し
		agintErrType = 0
		Call asMsgHTML("検索データはありませんでした","")
		Exit Function
	End If
	
	' 処理データ件数をカウントアップ
	aglngDataCount = aglngDataCount + xCnt
	
	'正常終了
	afInsertData = True
	
End Function

Function afInsertSyuukeiData(apstrDate)
'************************************************************************
'*  関数名　　: Function afInsertSyuukeiData()
'*  版数　　　: 001
'*  機能概要　: 週計部分の登録を実行
'*  引数　　　: apstrDate: 検索対象日時
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2006/03/09 Rev 6.3.10 新規作成 by 安倍
'*          　: 2010/04/08 Rev 10.4.8 SVF化 by 田坂
'*            : 2010/04/16 Rev 10.4.16 FCジー・FCザー・SVR機能追加 by 田坂
'*            : Rev 13.4.18 簡易損益タブレット対応 by 田坂
'************************************************************************
	Dim xCnt

	afInsertSyuukeiData = False

	agstrSQL =""
	agstrSQL = agstrSQL & "INSERT INTO SVF_日次損益表 "
	agstrSQL = agstrSQL & "     ( "
	agstrSQL = agstrSQL & "       SESSIONID "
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
    agstrSQL = agstrSQL & " 	, 天候 "
    agstrSQL = agstrSQL & " 	, 純売上 "
    agstrSQL = agstrSQL & " 	, 純売上累計 "
    agstrSQL = agstrSQL & " 	, 伝票合計金額 "
    agstrSQL = agstrSQL & " 	, 伝票合計金額累計 "
    agstrSQL = agstrSQL & " 	, 人件費 "
    agstrSQL = agstrSQL & " 	, 人件費累計 "
    agstrSQL = agstrSQL & " 	, 予算金額 "
    agstrSQL = agstrSQL & " 	, 予算金額累計 "
    agstrSQL = agstrSQL & " 	, 週計区分 "
    agstrSQL = agstrSQL & " 	) "
	agstrSQL = agstrSQL & "SELECT "
	agstrSQL = agstrSQL & "      SVF_日次損益表.SESSIONID "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.作成日時 "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業CD "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業CDL "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業名称L "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業名称R "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.店舗CD "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.店舗名称 "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.業態地区CD "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.業態地区名称 "
	agstrSQL = agstrSQL & "    , '" & agstrNengetu & "' AS 対象年月 "
	agstrSQL = agstrSQL & "    , '" & apstrDate & "'    AS 年月日 "
	agstrSQL = agstrSQL & "    , 0                 AS 天候 "
	agstrSQL = agstrSQL & "    , SUM(純売上)       AS 純売上 "
	agstrSQL = agstrSQL & "    , 0                 AS 純売上累計 "
	agstrSQL = agstrSQL & "    , SUM(伝票合計金額) AS 伝票合計金額 "
	agstrSQL = agstrSQL & "    , 0                 AS 伝票合計金額累計 "
	agstrSQL = agstrSQL & "    , SUM(人件費)       AS 人件費 "
	agstrSQL = agstrSQL & "    , 0                 AS 人件費累計 "
	agstrSQL = agstrSQL & "    , SUM(予算金額)     AS 予算金額 "
	agstrSQL = agstrSQL & "    , 0                 AS 予算金額累計 "
	agstrSQL = agstrSQL & "    , 1                 AS 週計区分  "
	agstrSQL = agstrSQL & "FROM "
	agstrSQL = agstrSQL & "    SVF_日次損益表  "
	agstrSQL = agstrSQL & "WHERE "
	agstrSQL = agstrSQL & "    SESSIONID = '" & agstrSessionID & "'  "
	agstrSQL = agstrSQL & "    AND 作成日時 = '" & apstrWkTime & "'  "
	agstrSQL = agstrSQL & "    AND 年月日 BETWEEN '" & apstrDate & "' AND '" & Format(DateAdd("d", 6, apstrDate), "yyyy/mm/dd") & "'  "
	agstrSQL = agstrSQL & "    AND 企業CD = '" & agintKigyoCd & "'  "
	agstrSQL = agstrSQL & "GROUP BY "
	agstrSQL = agstrSQL & "    SESSIONID "
	agstrSQL = agstrSQL & "    , 作成日時 "
	agstrSQL = agstrSQL & "    , 企業CD "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業CDL "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業名称L "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業名称R "
	agstrSQL = agstrSQL & "    , 店舗CD "
	agstrSQL = agstrSQL & "    , 店舗名称 "
	agstrSQL = agstrSQL & "    , 業態地区CD "
	agstrSQL = agstrSQL & "    , 業態地区名称 "

	objConn.Execute agstrSQL, xCnt

	If err <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & agstrSQL, "Error",Session("PROCID"))

		agintErrType = 99
		Call asMsgHTML("データベースエラー(管理者に問い合わせてください)", "")
		Exit Function
	End If
	If xCnt = 0 Then
		agintErrType = 0
		Call asMsgHTML("検索データはありませんでした", "")
		Exit Function
	End If
	' 処理データ件数をカウントアップ
	aglngDataCount = aglngDataCount + xCnt

	afInsertSyuukeiData = True
End Function

Function afDeleteSyuukeiData()
'************************************************************************
'*  関数名　　: Function afDeleteSyuukeiData()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ無し(純売上=0 And 伝票合計金額=0 And 人件費=0 And 予算金額=0)の場合に削除
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2006/03/31 Rev 6.3.10 新規作成 by 安倍
'*          　: 2010/04/08 Rev 10.4.8 SVF化 by 田坂
'*            : 2010/04/16 Rev 10.4.16 FCジー・FCザー・SVR機能追加 by 田坂
'*            : 2011/05/16 Rev 11.5.16 削除対象は、純売上/伝票合計金額/人件費/予算金額の
'*            :                        全てが0円の場合に変更 by 神田
'************************************************************************
Dim xCnt
Dim xSql

	afDeleteSyuukeiData = False

'*** 【以前のVersion】データなし、もしくは純売上+伝票合計金額+人件費+予算金額が0円の店舗は削除 *** delete Rev 11.5.18
'	agstrSQL = " delete from SVF_日次損益表 where "
'	agstrSQL = agstrSQL & " 	SESSIONID =  '" & agstrSessionID & "' and 作成日時 = '" & apstrWkTime & "' "
'	agstrSQL = agstrSQL & " 	AND 企業CD = " & agintKigyoCd
'	agstrSQL = agstrSQL & " 	and 店舗CD in ( "
'	agstrSQL = agstrSQL & " 		select SVF_日次損益表.店舗CD from SVF_日次損益表 "
'	agstrSQL = agstrSQL & " 		inner join ( "
'	agstrSQL = agstrSQL & " 			select 店舗CD, sum(純売上) + sum(伝票合計金額) + sum(人件費) + sum(予算金額) as 店舗合計金額 from SVF_日次損益表 "
'	agstrSQL = agstrSQL & " 			where SESSIONID =  '" & agstrSessionID & "' and 作成日時 = '" & apstrWkTime & "' "
'	agstrSQL = agstrSQL & " 			and 年月日 between '" & agstrDateF(0) & "' and '" & agstrDateT(0) & "' "
'	agstrSQL = agstrSQL & " 			and 週計区分 = 0 "
'	agstrSQL = agstrSQL & " 			and 企業CD = " & agintKigyoCd
'	agstrSQL = agstrSQL & " 			group by 店舗CD "
'	agstrSQL = agstrSQL & " 		) as W_削除対象店舗 on "
'	agstrSQL = agstrSQL & " 		    SVF_日次損益表.店舗CD = W_削除対象店舗.店舗CD "
'	agstrSQL = agstrSQL & " 		where SVF_日次損益表.SESSIONID =  '" & agstrSessionID & "' and SVF_日次損益表.作成日時 = '" & apstrWkTime & "' "
'	agstrSQL = agstrSQL & " 		and W_削除対象店舗.店舗合計金額 <= 0 "
'	agstrSQL = agstrSQL & " 	) "

	xSql = xSql & " DELETE"
	xSql = xSql & "   FROM SVF_日次損益表"
	xSql = xSql & "  WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrWkTime & "'"
	xSql = xSql & "    AND 企業CD = " & agintKigyoCd
	xSql = xSql & "    AND 店舗CD IN (SELECT SVF_日次損益表.店舗CD"
	xSql = xSql & "                     FROM SVF_日次損益表"
	xSql = xSql & "                    INNER JOIN (SELECT 店舗CD"
	xSql = xSql & "                                     , SUM(純売上) AS 純売上"
	xSql = xSql & "                                     , SUM(伝票合計金額) AS 伝票合計金額"
	xSql = xSql & "                                     , SUM(人件費) AS 人件費"
	xSql = xSql & "                                     , SUM(予算金額) AS 予算金額"
	xSql = xSql & "                                  FROM SVF_日次損益表"
	xSql = xSql & "                                 WHERE SESSIONID =  '" & agstrSessionID & "'"
	xSql = xSql & "                                   AND 作成日時 = '" & apstrWkTime & "'"
	xSql = xSql & "                                   AND 年月日 BETWEEN '" & agstrDateF(0) & "' AND '" & agstrDateT(0) & "'"
	xSql = xSql & "                                   AND 週計区分 = 0"
	xSql = xSql & "                                   AND 企業CD = " & agintKigyoCd
	xSql = xSql & "                                 GROUP BY 店舗CD"
	xSql = xSql & "                               ) AS W_削除対象店舗"
	xSql = xSql & "                            ON SVF_日次損益表.店舗CD = W_削除対象店舗.店舗CD"
	xSql = xSql & "                    WHERE SVF_日次損益表.SESSIONID =  '" & agstrSessionID & "'"
	xSql = xSql & "                      AND SVF_日次損益表.作成日時 = '" & apstrWkTime & "'"
	xSql = xSql & "                      AND W_削除対象店舗.純売上 = 0"
	xSql = xSql & "                      AND W_削除対象店舗.伝票合計金額 = 0"
	xSql = xSql & "                      AND W_削除対象店舗.人件費 = 0"
	xSql = xSql & "                      AND W_削除対象店舗.予算金額 = 0"
	xSql = xSql & "                  )"

	objConn.Execute xSql, xCnt
	If err <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error",Session("PROCID"))

		agintErrType = 99
		Call asMsgHTML("データベースエラー(管理者に問い合わせてください)", "")
		Exit Function
	End If

	afDeleteSyuukeiData = True
End Function

Function afInsertTotalData()
'************************************************************************
'*  関数名　　: Function afInsertTotalData()
'*  版数　　　: 001
'*  機能概要　: 合計ページ分の登録を実行
'*  引数　　　: apstrDate: 検索対象日時
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2006/03/09 Rev 6.3.10 新規作成 by 安倍
'*          　: 2010/04/08 Rev 10.4.8 SVF化 by 田坂
'*            : Rev 13.4.18 簡易損益タブレット対応 by 田坂
'************************************************************************
	Dim xCnt
	
	afInsertTotalData = False

	agstrSQL =""
	agstrSQL = agstrSQL & "INSERT INTO SVF_日次損益表 "
	agstrSQL = agstrSQL & "     ( "
	agstrSQL = agstrSQL & "       SESSIONID "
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
    agstrSQL = agstrSQL & " 	, 天候 "
    agstrSQL = agstrSQL & " 	, 純売上 "
    agstrSQL = agstrSQL & " 	, 純売上累計 "
    agstrSQL = agstrSQL & " 	, 伝票合計金額 "
    agstrSQL = agstrSQL & " 	, 伝票合計金額累計 "
    agstrSQL = agstrSQL & " 	, 人件費 "
    agstrSQL = agstrSQL & " 	, 人件費累計 "
    agstrSQL = agstrSQL & " 	, 予算金額 "
    agstrSQL = agstrSQL & " 	, 予算金額累計 "
    agstrSQL = agstrSQL & " 	, 週計区分 "
    agstrSQL = agstrSQL & " 	) "
	agstrSQL = agstrSQL & "SELECT "
	agstrSQL = agstrSQL & "      SVF_日次損益表.SESSIONID "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.作成日時 "
	agstrSQL = agstrSQL & "    , 99999999 AS 企業CD "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業CDL "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業名称L "
	agstrSQL = agstrSQL & "    , NULL AS 企業名称R "
	agstrSQL = agstrSQL & "    , 99999 AS 店舗CD "
	agstrSQL = agstrSQL & "    , '総合計' AS 店舗名称 "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.業態地区CD "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.業態地区名称 "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.対象年月 "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.年月日 "
	agstrSQL = agstrSQL & "    , 0 AS 天候 "
	agstrSQL = agstrSQL & "    , SUM(SVF_日次損益表.純売上) AS 純売上 "
	agstrSQL = agstrSQL & "    , 0 AS 純売上累計 "
	agstrSQL = agstrSQL & "    , SUM(SVF_日次損益表.伝票合計金額) AS 伝票合計金額 "
	agstrSQL = agstrSQL & "    , 0 AS 伝票合計金額累計 "
	agstrSQL = agstrSQL & "    , SUM(SVF_日次損益表.人件費) AS 人件費 "
	agstrSQL = agstrSQL & "    , 0 AS 人件費累計 "
	agstrSQL = agstrSQL & "    , SUM(SVF_日次損益表.予算金額) AS 予算金額 "
	agstrSQL = agstrSQL & "    , 0 AS 予算金額累計 "
	agstrSQL = agstrSQL & "    , 週計区分  "
	agstrSQL = agstrSQL & "FROM "
	agstrSQL = agstrSQL & "    SVF_日次損益表  "
	agstrSQL = agstrSQL & "WHERE "
	agstrSQL = agstrSQL & "    SESSIONID = '" & agstrSessionID & "'  "
	agstrSQL = agstrSQL & "    AND 作成日時 = '" & apstrWkTime & "'  "
	agstrSQL = agstrSQL & "GROUP BY "
	agstrSQL = agstrSQL & "    SESSIONID "
	agstrSQL = agstrSQL & "    , 作成日時 "
	agstrSQL = agstrSQL & "    , 企業CDL "
	agstrSQL = agstrSQL & "    , 企業名称L "
	agstrSQL = agstrSQL & "    , 業態地区CD "
	agstrSQL = agstrSQL & "    , 業態地区名称 "
	agstrSQL = agstrSQL & "    , 対象年月 "
	agstrSQL = agstrSQL & "    , 年月日 "
	agstrSQL = agstrSQL & "    , 週計区分 "

	objConn.Execute agstrSQL, xCnt

	If err <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & agstrSQL, "Error",Session("PROCID"))

		agintErrType = 99
		Call asMsgHTML("データベースエラー(管理者に問い合わせてください)", "")
		Exit Function
	End If
	If xCnt = 0 Then
		agintErrType = 0
		Call asMsgHTML("検索データはありませんでした", "")
		Exit Function
	End If

	afInsertTotalData = True
End Function

sub afOpenRpt()
'************************************************************************
'*  関数名　　: sub afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by 宮城
'*            : 2006/03/25 Rev 6.3.10 帳票をActiveReport2に変更 by 安倍
'*          　: 2010/04/08 Rev 10.4.8 SVF化 by 田坂
'*            : 2010/04/16 Rev 10.4.16 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
    Dim xobjSvf 		'帳票エンジン
	Dim xTaisyo()		'表示対象データ
	Dim xResult			'検索結果
	Dim xCnt			'検索結果件数

	On Error Resume Next

	agstrSQL =""
	agstrSQL = agstrSQL & "SELECT "
	agstrSQL = agstrSQL & "      * "
	agstrSQL = agstrSQL & "    , CASE  "
	agstrSQL = agstrSQL & "        WHEN 企業CD = " & Session("wk_ComCD")
	agstrSQL = agstrSQL & "        THEN 0  "
	agstrSQL = agstrSQL & "        ELSE 企業CD  "
	agstrSQL = agstrSQL & "        END AS 表示順  "
	agstrSQL = agstrSQL & "FROM "
	agstrSQL = agstrSQL & "    SVF_日次損益表  "
	agstrSQL = agstrSQL & "WHERE "
	agstrSQL = agstrSQL & "    SESSIONID = '" & agstrSessionID & "' "
	agstrSQL = agstrSQL & "    AND 作成日時 = '" & apstrWkTime & "' "
	agstrSQL = agstrSQL & "    AND 週計区分 IN (0, 1)  "
	agstrSQL = agstrSQL & "ORDER BY "
	agstrSQL = agstrSQL & "    表示順"
	agstrSQL = agstrSQL & "    , 企業CD "
	agstrSQL = agstrSQL & "    , 店舗CD "
	agstrSQL = agstrSQL & "    , 週計区分 "
	agstrSQL = agstrSQL & "    , 年月日 "

	xResult = cfMkArraySearchData(agstrSQL,xCnt,xTaisyo,false)
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintErrType = 0
		Call asMsgHTML("検索データはありませんでした", "")
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
		call asMsgHTML("処理がタイムアウトになりました。","時間をおいて再度実行してください")
		exit sub
	end select	

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gfr020.xml"	'日次損益表

	'データ抽出SQL
	xobjSvf.pSQL = agstrSQL
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'項目追加
	xobjSvf.AddItemAssign "帳票ﾏｲﾅｽ表示区分", apstrMinusDispKbn
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing

	' ステータス表示
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

%>
<script language="JavaScript">
<!-- 
	ajPrevOn();
//-->
</script>
<%

	If bRunSuccess Then
		If PG_KANSHI = "ON" Then
			' 操作監視履歴に終了時刻を記録
			Call cfSrchWriteEndLog(False, apstrWkTime)
		End If

		Call cfCloseDatabase
		' ActiveX Controlのコードを生成
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If

	Call CloseAndCleanUp()

end sub

%>

<%
Function afGetSonekiKihon()
'************************************************************************
'*  関数名　　: function afGetSonekiKihon() 
'*  版数　　　: 001
'*  機能概要　: 丸め区分取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了 False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/03/29 Rev 6.3.2 新規作成 by 安倍
'************************************************************************
	Dim apstrSQL

	afGetSonekiKihon = False

	apstrSQL = " select 丸め区分 from M_損益基本 where 企業CD = " & agintKigyoCd

	Select Case cfGetSearchData(apstrSQL, agintMarumeKubun, false)
		Case SQL_NG
		    'エラー時、ログ出力
		    Call csOutputLogtxt(Err.Number, Err.Description & "：" & agstrSQL, "Error",Session("PROCID"))

			agintErrType = 99
			Call asMsgHTML("データベースエラー(管理者に問い合わせてください)", "")
			Exit Function
		Case SQL_DATA_NONE
			' 損益基本マスタにデータが未登録なのでデフォルト値(四捨五入)を採用
			agintMarumeKubun = 0
	End Select

	afGetSonekiKihon = True
End Function
%>

<%
function afGetShimebi()
'************************************************************************
'*  関数名　　: function afGetShimebi() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2001/09/03 勤怠基本ﾏｽﾀから金額計算端数を抽出(人権費用)
'*            : 2006/03/23 Rev 6.3.2 週計表示対応 by 安倍
'************************************************************************
Dim apstrSql
Dim apintRecCnt
Dim apintYoubi
Dim apSyuuOwariYoubi

	afGetShimebi = false
	
	agstrSysDate = left(cfSetDatetime(),10) 'ｼｽﾃﾑ日付	
	
	'勤怠基本マスタからデータ取得
	apstrSql = "SELECT 締日,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,決算日,決算月, 週初曜日 "
	apstrSql = apstrSql & "FROM M_企業 WHERE 企業CD = " & agintKigyoCd & ""
			 
	select case cfMkArraySearchData(apstrSql,apintRecCnt,agstrShimebi,false)
	case SQL_NG
	'エラー
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & agstrSQL, "Error",Session("PROCID"))

		agintErrType = 99
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		exit function
		
	case SQL_DATA_NONE
	'検索データ無し
		agintErrType = 0
		call asMsgHTML("決算日が設定されていません","")
		exit function
		
	case SQL_SUCCESS
		if (agstrShimebi(0,0)="0") or isnull(agstrShimebi(0,0)) then
			agintErrType = 0
			call asMsgHTML("決算日が設定されていません","")
			exit function
		end if
	end select

	' 検索対象月度の決算日を取得
	call csGetGetudoDate(agstrNengetu,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF(0),agstrDateT(0))
	' 検索対象前月度の決算日を取得
	call csGetGetudoDate(Format(DateAdd("m", -1, agstrNengetu), "yyyy/mm"),agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF(1),agstrDateT(1))
	' 検索対象次月度の決算日を取得
	call csGetGetudoDate(Format(DateAdd("m", 1, agstrNengetu), "yyyy/mm"),agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF(2),agstrDateT(2))

	' 取得した決算日(開始日)の曜日を取得
	apintYoubi = WeekDay(agstrDateF(0))
	' 週計開始日を取得
	if CInt(agstrShimebi(5,0)) = apintYoubi Or agintSyuukei = 1 Then
		'取得した決算日(開始日)が週初曜日であるのでそのまま週計開始日に設定
		'もしくは検索条件の「週計」が「月初」の場合もそのまま決算日(開始日)を週計開始日に設定
		agstrSyuukeiDateF = agstrDateF(0)
	Else
		If CInt(agstrShimebi(5,0)) < apintYoubi Then
			' 週初曜日が決算日(開始日)の曜日よりも前の曜日の場合
			agstrSyuukeiDateF = Format(DateAdd("d", -(apintYoubi - CInt(agstrShimebi(5, 0))), agstrDateF(0)), "yyyy/mm/dd")
		Else
			' 週初曜日が決算日(開始日)の曜日よりも後の曜日の場合
			agstrSyuukeiDateF = Format(DateAdd("d", -(7 + apintYoubi - CInt(agstrShimebi(5, 0))), agstrDateF(0)), "yyyy/mm/dd")
		End If
	End If

	If agintSyuukei = 0 Then
		' 検索条件の「週計」が「週初曜日」の場合
		' 取得した決算日(終了日)の曜日を取得
		apintYoubi = WeekDay(agstrDateT(0))
		' 週終曜日を取得
		apSyuuOwariYoubi = CInt(agstrShimebi(5, 0)) + 6
	Else
		' 検索条件の「週計」が「月初」の場合
		' 週終曜日を取得
		apSyuuOwariYoubi = apintYoubi + 6
		' 取得した決算日(終了日)の曜日を取得
		apintYoubi = WeekDay(agstrDateT(0))
	End If

	If apSyuuOwariYoubi > 7 Then
		apSyuuOwariYoubi = apSyuuOwariYoubi - 7
	End If
	' 週計終了日を取得
	if apintYoubi = apSyuuOwariYoubi Then
		'取得した決算日(終了日)が週終曜日であるのでそのまま週計終了日に設定
		agstrSyuukeiDateT = agstrDateT(0)
	Else
		If apSyuuOwariYoubi < apintYoubi Then
			' 週終曜日が決算日(終了日)の曜日よりも前の曜日の場合
			agstrSyuukeiDateT = Format(DateAdd("d", (7 + (apSyuuOwariYoubi - apintYoubi)), agstrDateT(0)), "yyyy/mm/dd")
		Else
			' 週終曜日が決算日(終了日)の曜日よりも後の曜日の場合
			agstrSyuukeiDateT = Format(DateAdd("d", (apSyuuOwariYoubi - apintYoubi), agstrDateT(0)), "yyyy/mm/dd")
		End If
	End If

	afGetShimebi = true
End function
%>


<%
Sub asSetSougoukeiFLG(rKessanbi,rGastudoFLG,rSyuSyoYoubi,rSougoukeiFLG)
'************************************************************************
'*  関数名　　: asSetSougoukeiFLG()
'*  機能概要　: 総合計出力フラグセット
'*  引数　　　: (IN)  rKessanbi    : 決算日
'*        　　: (IN)  rGastudoFLG  : 月度フラグ
'*        　　: (IN)  rSyuSyoYoubi : 週初曜日
'*        　　: (OUT) rSougoukeiFLG: 総合計フラグ
'*  備考　　　: ※総合計出力条件
'*              　本部ログイン時
'*              　　店舗選択無しが選ばれていること
'*              　FCジー・FCザー・SVRログイン時
'*              　　集計基点区分："週初曜日"の場合、全企業の決算日、月度ﾌﾗｸﾞ、週初曜日が同じであること。
'*              　　集計基点区分："月初"の場合、全企業の決算日、月度ﾌﾗｸﾞが同じであること。
'*  更新履歴　: 2010/04/28 Rev 10.4.28 新規作成 by 田坂
'************************************************************************
    Dim xSql
    Dim xRcdCount
    Dim xResultTbl()
    
    If Right(Session("PROCID"),1) = 0 AND InStr(Replace(CStr(Request("selTenpo")), " ", ""), "NOSELECT") = 0 Then
        rSougoukeiFLG = False
    End If
    
    '総合計フラグ = False の時はそのまま抜ける
    If rSougoukeiFLG Then
	    xSql =""
	    xSql = xSql & "SELECT "
	    xSql = xSql & "      月度ﾌﾗｸﾞ "
	    xSql = xSql & "    , 決算日 "
	    xSql = xSql & "    , 週初曜日  "
	    xSql = xSql & "FROM "
	    xSql = xSql & "    M_企業  "
	    xSql = xSql & "WHERE "
	    xSql = xSql & "    企業CD = " & agintKigyoCd
    
	    select case cfMkArraySearchData(xSql,xRcdCount,xResultTbl,false)
	    case SQL_NG
	    'エラー
	    	'エラー時、ログ出力
	    	Call csOutputLogtxt(Err.Number, Err.Description & "：" & agstrSQL, "Error",Session("PROCID"))

	    	agintErrType = 99
	    	call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
	    	exit sub
	    	
	    case SQL_DATA_NONE
	    '検索データ無し
	    	agintErrType = 0
	    	call asMsgHTML("決算日が設定されていません","")
	    	exit sub
	    	
	    case SQL_SUCCESS
		    If rKessanbi = "" Then
		    	'初回、一時変数に保存
		    	rKessanbi = xResultTbl(0,0)
		    	rGastudoFLG = xResultTbl(1,0)
		    	rSyuSyoYoubi = xResultTbl(2,0)
		    Else
		    	'2回目以降
	            If agintSyuukei = 0 Then
	            	' 検索条件の「週計」が「週初曜日」の場合
                    rSougoukeiFLG = (Cint(rKessanbi) = Cint(xResultTbl(0,0))) AND (Cint(rGastudoFLG) = Cint(xResultTbl(1,0))) AND (Cint(rSyuSyoYoubi) = Cint(xResultTbl(2,0)))
	            Else
	            	' 検索条件の「週計」が「月初」の場合
                    rSougoukeiFLG = (Cint(rKessanbi) = Cint(xResultTbl(0,0))) AND (Cint(rGastudoFLG) = Cint(xResultTbl(1,0)))
	            End If
		    End If
	    end select
	    
    End If

End Sub

%>

<%
Function afGetMinusDisplayKbn()
'************************************************************************
'*  関数名　　: Function afGetMinusDisplayKbn()
'*  版数　　　: 001
'*  機能概要　: 帳票ﾏｲﾅｽ表示区分取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴  : 2011/04/26 Rev 11.4.26 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetMinusDisplayKbn = False 

	xSql = ""
	xSql = xSql & " SELECT 帳票ﾏｲﾅｽ表示区分"
	xSql = xSql & " FROM M_損益基本"
	xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")

	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
	    	agintErrType = 99
	    	Call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
			Call csOutputLogTxt(err.number, "afGetMinusDisplayKbn(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apstrMinusDispKbn = "0"
		Case SQL_SUCCESS
		'検索ﾃﾞｰﾀ有り
			apstrMinusDispKbn = Cstr(xData(0,0))
	End Select

	afGetMinusDisplayKbn = True

End Function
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
'*  更新履歴　: 2000/10/18 Ver 001 版数を001とする  by 宮城
'************************************************************************

	If agintErrType <> 99 Then
		' 異常終了時は操作監視履歴を書き込まない
		If PG_KANSHI = "ON" Then
			' 操作監視履歴に終了時刻を記録
			Call cfSrchWriteEndLog(False, apstrWkTime)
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

