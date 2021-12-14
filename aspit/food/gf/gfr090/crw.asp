<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : レポート表示
'*  備考        :
'*  更新履歴    : 2002/03/15 Ver 001 版数を001とする  by 田代
'*              : 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#include FILE="../../common/CfxIE.inc"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%
    Response.Buffer = true 

'■■■■■■■■
'      定数
'■■■■■■■■
Const MSG_DATA_NONE = 1
Const MSG_ERR = 99

'■■■■■■■■
'      変数
'■■■■■■■■
Dim agstrSystemDate			'システム日付
	
Dim fName
Dim bHeaderAdded

Dim aglngKigyoCd                '企業コード
Dim agintTenpoKbn               '店舗区分    

'ループ処理用変数
Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
Dim apstrLoopKigyoCd			'ﾙｰﾌﾟ処理内企業CD
Dim apstrLoopTenpoCdCSV			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの件数

Dim apintStatusCount			'ステータス表示件数
    
	call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/15 Ver 001 版数を001とする  by 田代
'*          　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_H()
	apcntStatus = 16
'☆☆☆　Satus表示　☆☆☆☆

	'セッションチェック
	if not cfSessionChk then exit sub

	'システム日付	
	agstrSystemDate = cfSetDatetime()

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(true,agstrSystemDate)
	end if

	'SVF_売上総利益報告書週別へデータを登録する
	if not afInsertToWorkTable then
		asErrorHTML(MSG_ERR)
		exit sub
	end if

    '帳票作成
    call asCrtReport

end sub

function afInsertToWorkTable()
'************************************************************************
'*  関数名　　: afInsertToWorkTable 
'*  機能概要　: SVF_売上総利益報告書週別へデータを登録する
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'*            : Rev 17.9.5 【保守対応】(20170810 返品伝票加算調査)返品伝票が加算されてしまうバグを修正 by 藤本
'************************************************************************
	Dim xUriageShu	'売上週
	Dim xShuryoubi	'終了日
	Dim xSql		'SQL
	Dim xShuu		'週
	
    '帳票表示設定取得関数用
    Dim xstrJoinSql
    Dim xstrItemKigyoCD_L
    Dim xstrItemKigyoNM_L
    Dim xstrItemKigyoDisp_R
    Dim xstrItemTenpoNM
    
	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apstrTencd

	Dim xTempKessanbi		'一時保存用変数(決算日)
	Dim xTempSyuSyoYoubi	'一時保存用変数(週初曜日)
	Dim xTempGastudoFLG		'一時保存用変数(月度フラグ)
	Dim xSougoukeiFLG       '総合計出力フラグ

	on error resume next
	
	afInsertToWorkTable = false

	'データベース接続
	if not cfConnectDatabase then
		Exit function
	end if

	'店舗区分取得
	if Right(Session("PROCID"), 1) = 3 then
		'SVRは本部とみなす
		agintTenpoKbn = 1
	else
		if not afGetTenpoKbn then
			Exit function
		end if
	end if
	
	'----------------------------------------------
	'　処理対象企業、店舗の設定
	'----------------------------------------------
	If Not afSetOutputKigyoTenpo() Then
		Exit function
	End If

    '総合計出力フラグ初期化
	xSougoukeiFLG = True
	
'☆☆☆　Satus表示　☆☆☆☆
	apintStatusCount = Round(16 / (apintKigyoCdLoopCnt + 2) -0.5)
	if apintStatusCount <= 0 then
		apintStatusCount = 1
	end if
	Call csSetPGSTATUS_Bar(apintStatusCount)
'☆☆☆　Satus表示　☆☆☆☆

    '----------------------------------------------
    '　企業毎ループでワーク登録処理実行
    '----------------------------------------------
    '▼ 企業毎ループここから ▼▼▼▼
    For xIdx = 0 To (apintKigyoCdLoopCnt - 1)

	    '処理対象企業CD、店舗CDのセット
	    aglngKigyoCd = aparrKigyoLoopDataTbl(xIdx)
	    apstrTencd = aparrTenpoCSVLoopDataTbl(xIdx)
	    
		'開始日終了日取得
		if not afGetFromTo(xUriageShu,xShuryoubi) then
			Exit function
		end if
	
		'総合計出力フラグをセット
		Call asSetSougoukeiFLG(xTempKessanbi,xTempSyuSyoYoubi,xTempGastudoFLG,xSougoukeiFLG)
		
		'週を初期化
		xShuu = 1
	
		'週毎に一年分ループ
		do until cdate(xShuryoubi) <= cdate(xUriageShu)
	
			'----------------------------------------------
			'　帳票表示設定を取得
			'----------------------------------------------
			If Not cfGetRptDispConf(Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "M_店舗", "企業CD", "店舗CD" _
								, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
								, xstrItemTenpoNM, False) Then
				'エラー
				call csOutputLogTxt(err.number, "afInsertToWorkTable(crw.asp):" & err.Description, "Error",Session("PROCID"))
				exit function
			End If
	
			xSql =""
			xSql = xSql & "INSERT  "
			xSql = xSql & "INTO SVF_売上総利益報告書週別  "
			xSql = xSql & "SELECT "
			xSql = xSql & "      '" & Session.SessionID & "' AS SESSIONID "
			xSql = xSql & "    , '" & agstrSystemDate & "' AS 作成日時 "
			xSql = xSql & "    , M_店舗.企業CD "
			xSql = xSql & "    , " & xstrItemKigyoCD_L & " AS 企業CDL "
			xSql = xSql & "    , " & xstrItemKigyoNM_L & " AS 企業名称L "
			xSql = xSql & "    , M_店舗.店舗CD "
			xSql = xSql & "    , " & xstrItemTenpoNM & " AS 店舗名称 "
			xSql = xSql & "    , " & xstrItemKigyoDisp_R & " AS 企業名称R "
			xSql = xSql & "    , '" & Request("selYear") & "年度' AS 対象年度 "
			xSql = xSql & "    , " & xShuu & "AS 週 "
			xSql = xSql & "    , '第" & Right("0" & xShuu,2) & "週 " & Right(xUriageShu,5) & "' AS 売上週 "
			xSql = xSql & "    , ISNULL(売上.純売上, 0) AS 今週売上金額 "
			xSql = xSql & "    , ISNULL(前週末棚卸.棚卸金額, 0) AS 前週末棚卸 "
			xSql = xSql & "    , ISNULL(今週末棚卸.棚卸金額, 0) AS 今週末棚卸 "
			xSql = xSql & "    , ISNULL(仕入金額.伝票合計金額, 0) AS 仕入金額 "
			xSql = xSql & "    , CASE  "
			xSql = xSql & "        WHEN 前週末棚卸.棚卸金額 IS NULL OR 今週末棚卸.棚卸金額 IS NULL THEN "
			xSql = xSql & "            ISNULL(仕入金額.伝票合計金額, 0)  "
			xSql = xSql & "        ELSE ISNULL(前週末棚卸.棚卸金額, 0) + ISNULL(仕入金額.伝票合計金額, 0) - ISNULL(今週末棚卸.棚卸金額, 0)  "
			xSql = xSql & "        END AS 売上原価金額 "
			xSql = xSql & "    , 0 "
			xSql = xSql & "    , 0 "
			xSql = xSql & "    , 0 "
			xSql = xSql & "    , 0 "
			xSql = xSql & "    , 0 "
			xSql = xSql & "    , 0 "
			xSql = xSql & "    , 0 "
			xSql = xSql & "    , 0 "
			xSql = xSql & "FROM "
			xSql = xSql & "    M_店舗  "
			
			'帳票表示設定
			xSql = xSql & xstrJoinSql
			
			'売上
			xSql = xSql & "    LEFT JOIN (  "
			xSql = xSql & "        SELECT "
			xSql = xSql & "              A_日別売上F.企業CD "
			xSql = xSql & "            , A_日別売上F.店舗CD "
			xSql = xSql & "            , SUM(A_日別売上F.純売上) 純売上  "
			xSql = xSql & "        FROM "
			xSql = xSql & "            A_日別売上F  "
			xSql = xSql & "        WHERE "
			xSql = xSql & "            A_日別売上F.売上日 BETWEEN '" & xUriageShu & "' AND '" & Dateadd("d",6,xUriageShu) & "'"
			xSql = xSql & "        GROUP BY "
			xSql = xSql & "            A_日別売上F.企業CD "
			xSql = xSql & "            , A_日別売上F.店舗CD "
			xSql = xSql & "    ) 売上  "
			xSql = xSql & "        ON M_店舗.企業CD = 売上.企業CD  "
			xSql = xSql & "        AND M_店舗.店舗CD = 売上.店舗CD  "

			'前週末棚卸
			xSql = xSql & "    LEFT JOIN (  "
			xSql = xSql & "        SELECT "
			xSql = xSql & "              G_棚卸F.企業CD "
			xSql = xSql & "            , G_棚卸F.店舗CD "
			xSql = xSql & "            , G_棚卸F.年月日 "
			xSql = xSql & "            , SUM(G_棚卸F.棚卸金額) AS 棚卸金額  "
			xSql = xSql & "        FROM "
			xSql = xSql & "            G_棚卸F  "
			xSql = xSql & "            INNER JOIN M_企業食材  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    G_棚卸F.企業CD = M_企業食材.企業CD  "
			xSql = xSql & "                    AND G_棚卸F.企業食材CD = M_企業食材.企業食材CD "
			xSql = xSql & "                )  "
			xSql = xSql & "            INNER JOIN M_大分類  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    M_企業食材.企業CD = M_大分類.企業CD  "
			xSql = xSql & "                    AND M_企業食材.大分類CD = M_大分類.大分類CD "
			xSql = xSql & "                )  "
			xSql = xSql & "            INNER JOIN M_科目  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    M_大分類.企業CD = M_科目.企業CD  "
			xSql = xSql & "                    AND M_大分類.科目CD = M_科目.科目CD "
			xSql = xSql & "                )  "
			xSql = xSql & "        WHERE "
			xSql = xSql & "            G_棚卸F.年月日 = '" & Dateadd("d",-1,xUriageShu) & "'  "
			xSql = xSql & "            AND M_科目.経費区分 <> 1  "
			xSql = xSql & "        GROUP BY "
			xSql = xSql & "            G_棚卸F.企業CD "
			xSql = xSql & "            , G_棚卸F.店舗CD "
			xSql = xSql & "            , G_棚卸F.年月日 "
			xSql = xSql & "    ) AS 前週末棚卸  "
			xSql = xSql & "        ON M_店舗.企業CD = 前週末棚卸.企業CD  "
			xSql = xSql & "        AND M_店舗.店舗CD = 前週末棚卸.店舗CD "

			'今週末棚卸
			xSql = xSql & "    LEFT JOIN (  "
			xSql = xSql & "        SELECT "
			xSql = xSql & "              G_棚卸F.企業CD "
			xSql = xSql & "            , G_棚卸F.店舗CD "
			xSql = xSql & "            , G_棚卸F.年月日 "
			xSql = xSql & "            , SUM(G_棚卸F.棚卸金額) AS 棚卸金額  "
			xSql = xSql & "        FROM "
			xSql = xSql & "            G_棚卸F  "
			xSql = xSql & "            INNER JOIN M_企業食材  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    G_棚卸F.企業CD = M_企業食材.企業CD  "
			xSql = xSql & "                    AND G_棚卸F.企業食材CD = M_企業食材.企業食材CD "
			xSql = xSql & "                )  "
			xSql = xSql & "            INNER JOIN M_大分類  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    M_企業食材.企業CD = M_大分類.企業CD  "
			xSql = xSql & "                    AND M_企業食材.大分類CD = M_大分類.大分類CD "
			xSql = xSql & "                )  "
			xSql = xSql & "            INNER JOIN M_科目  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    M_大分類.企業CD = M_科目.企業CD  "
			xSql = xSql & "                    AND M_大分類.科目CD = M_科目.科目CD "
			xSql = xSql & "                )  "
			xSql = xSql & "        WHERE "
			xSql = xSql & "            G_棚卸F.年月日 = '" & Dateadd("d",6,xUriageShu) & "'  "
			xSql = xSql & "            AND M_科目.経費区分 <> 1  "
			xSql = xSql & "        GROUP BY "
			xSql = xSql & "            G_棚卸F.企業CD "
			xSql = xSql & "            , G_棚卸F.店舗CD "
			xSql = xSql & "            , G_棚卸F.年月日 "
			xSql = xSql & "    ) AS 今週末棚卸  "
			xSql = xSql & "        ON M_店舗.企業CD = 今週末棚卸.企業CD  "
			xSql = xSql & "        AND M_店舗.店舗CD = 今週末棚卸.店舗CD "

			'仕入金額
			xSql = xSql & "    LEFT JOIN (  "
			xSql = xSql & "        SELECT "
			xSql = xSql & "              S_仕入伝票HF.企業CD "
			xSql = xSql & "            , S_仕入伝票HF.店舗CD "
			xSql = xSql & "            , '" & xUriageShu & "' AS 精算仕入日 "
			if cint(agintTenpoKbn) = 0 or Right(Session("PROCID"), 1) = 1 then
			'店舗起動時 or FCジー起動時
				xSql = xSql & "            , SUM(S_仕入伝票HF.店舗伝票合計金額)  AS 伝票合計金額"
			elseif cint(agintTenpoKbn) = 1 then
			'本部起動時
				xSql = xSql & "            , SUM(S_仕入伝票HF.伝票合計金額) AS 伝票合計金額"
			end if
			xSql = xSql & "        FROM "
			xSql = xSql & "            (  "
			xSql = xSql & "                SELECT "
			xSql = xSql & "                      企業CD "
			xSql = xSql & "                    , 店舗CD "
			xSql = xSql & "                    , 精算仕入日 "
			xSql = xSql & "                    , 科目CD "
			xSql = xSql & "                    , CASE S_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * S_仕入伝票HF.店舗伝票合計金額 AS 店舗伝票合計金額 "
			xSql = xSql & "                    , CASE S_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * S_仕入伝票HF.伝票合計金額 AS 伝票合計金額  "
			xSql = xSql & "                FROM "
			xSql = xSql & "                    S_仕入伝票HF  "
			xSql = xSql & "                UNION ALL "
			xSql = xSql & "                SELECT "
			xSql = xSql & "                      企業CD "
			xSql = xSql & "                    , 店舗CD "
			xSql = xSql & "                    , 精算仕入日 "
			xSql = xSql & "                    , 科目CD "
			xSql = xSql & "                    , CASE BK_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * BK_仕入伝票HF.店舗伝票合計金額 AS 店舗伝票合計金額 "
			xSql = xSql & "                    , CASE BK_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * BK_仕入伝票HF.伝票合計金額 AS 伝票合計金額  "
			xSql = xSql & "                FROM "
			xSql = xSql & "                    BK_仕入伝票HF  "
			xSql = xSql & "            ) AS S_仕入伝票HF  "
			xSql = xSql & "            INNER JOIN M_科目  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    S_仕入伝票HF.企業CD = M_科目.企業CD  "
			xSql = xSql & "                    AND S_仕入伝票HF.科目CD = M_科目.科目CD "
			xSql = xSql & "                )  "
			xSql = xSql & "        WHERE "
			xSql = xSql & "            M_科目.経費区分 <> 1  "
			xSql = xSql & "            AND S_仕入伝票HF.精算仕入日 >= '" & xUriageShu & "'  "
			xSql = xSql & "            AND S_仕入伝票HF.精算仕入日 <= '" & Dateadd("d",6,xUriageShu) & "'  "
			xSql = xSql & "        GROUP BY "
			xSql = xSql & "            S_仕入伝票HF.企業CD "
			xSql = xSql & "            , S_仕入伝票HF.店舗CD "
			xSql = xSql & "    ) AS 仕入金額  "
			xSql = xSql & "        ON (  "
			xSql = xSql & "            M_店舗.企業CD = 仕入金額.企業CD  "
			xSql = xSql & "            AND M_店舗.店舗CD = 仕入金額.店舗CD  "
			xSql = xSql & "        )  "
			
			xSql = xSql & "WHERE "
			xSql = xSql & "    M_店舗.企業CD = " & aglngKigyoCd
			xSql = xSql & "    AND M_店舗.店舗区分 = 0 "
			if not(Right(Session("PROCID"), 1) = 0 and instr(Request("selTenpo"),"NOSELECT") > 0) then
				xSql = xSql & "    AND M_店舗.店舗CD IN (" & apstrTencd & ") "
			end if
			
			objConn.execute xSql

			If err.number Then
				'エラー時、ログ出力
				Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error",Session("PROCID"))
				Exit Function
			end if
			
			'週インクリメント
			xShuu = xShuu + 1
			
			'売上週に一週間加算
			xUriageShu = Dateadd("ww",1,xUriageShu)
		loop

		'実績が無い店舗は出力しない
		if not afDeleteWorkTable then
			Exit Function
		end if
			
		'総合計
		if xSougoukeiFLG and Right(Session("PROCID"), 1) = 0 then
			'総合計データを登録する
			if not afInsertSougoukei then
				exit function
			end if
		end if
		
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(apintStatusCount)
'☆☆☆　Satus表示　☆☆☆☆

    Next
    '▲▲▲▲ 企業毎ループここまで ▲▲▲▲

	'総合計
	'SVR時は企業を跨って集計する為、ループの外で登録する
	if xSougoukeiFLG and Right(Session("PROCID"), 1) = 3 then
		'総合計データを登録する
		if not afInsertSougoukei then
			exit function
		end if
	end if

	'データベース接続解除
	call cfCloseDatabase

	afInsertToWorkTable = true
end function

function afDeleteWorkTable()
'************************************************************************
'*  関数名　　: afDeleteWorkTable
'*  機能概要　: 実績が無い店舗データを削除する
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
    Dim xSql				'SQL文

	on error resume next

	afDeleteWorkTable = false
	
	xSql =""
	xSql = xSql & "DELETE  "
	xSql = xSql & "FROM "
	xSql = xSql & "    SVF_売上総利益報告書週別  "
	xSql = xSql & "WHERE "
	xSql = xSql & "    SVF_売上総利益報告書週別.SESSIONID = '" & Session.SessionID & "'  "
	xSql = xSql & "    AND SVF_売上総利益報告書週別.作成日時 = '" & agstrSystemDate & "'  "
	xSql = xSql & "    AND SVF_売上総利益報告書週別.企業CD = " & aglngKigyoCd & "  "
	xSql = xSql & "    AND SVF_売上総利益報告書週別.店舗CD IN (  "
	xSql = xSql & "        SELECT "
	xSql = xSql & "              SVF_売上総利益報告書週別.店舗CD  "
	xSql = xSql & "        FROM "
	xSql = xSql & "            SVF_売上総利益報告書週別  "
	xSql = xSql & "            INNER JOIN (  "
	xSql = xSql & "                SELECT "
	xSql = xSql & "                      SVF_売上総利益報告書週別.店舗CD "
	xSql = xSql & "                    , SUM(SVF_売上総利益報告書週別.今週売上金額) + SUM(SVF_売上総利益報告書週別.今週前週末棚卸金額) + SUM(SVF_売上総利益報告書週別.今週今週末棚卸金額)  "
	xSql = xSql & "                    + SUM(SVF_売上総利益報告書週別.今週仕入金額) AS 店舗合計金額  "
	xSql = xSql & "                FROM "
	xSql = xSql & "                    SVF_売上総利益報告書週別  "
	xSql = xSql & "                WHERE "
	xSql = xSql & "                    SVF_売上総利益報告書週別.SESSIONID = '" & Session.SessionID & "'  "
	xSql = xSql & "                    AND SVF_売上総利益報告書週別.作成日時 = '" & agstrSystemDate & "'  "
	xSql = xSql & "                    AND SVF_売上総利益報告書週別.企業CD = " & aglngKigyoCd & "  "
	xSql = xSql & "                    AND SVF_売上総利益報告書週別.対象年度 = '" & Request("selYear") & "年度'  "
	xSql = xSql & "                GROUP BY "
	xSql = xSql & "                    SVF_売上総利益報告書週別.店舗CD "
	xSql = xSql & "            ) AS 削除対象店舗  "
	xSql = xSql & "                ON SVF_売上総利益報告書週別.店舗CD = 削除対象店舗.店舗CD  "
	xSql = xSql & "        WHERE "
	xSql = xSql & "            削除対象店舗.店舗合計金額 = 0  "
	xSql = xSql & "            AND SVF_売上総利益報告書週別.SESSIONID = '" & Session.SessionID & "'  "
	xSql = xSql & "            AND SVF_売上総利益報告書週別.作成日時 = '" & agstrSystemDate & "' "
	xSql = xSql & "    )  "
				 
	objConn.execute xSql
	
	If err.number Then
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error",Session("PROCID"))
		Exit Function
	end if
		
	afDeleteWorkTable = true
	
End function

function afGetFromTo(rKaisibi,rShuryoubi)
'************************************************************************
'*  関数名　　: afGetFromTo
'*  機能概要　: 開始日終了日取得
'*  引数　　　: rKaisibi  :開始日
'*      　　　: rShuryoubi:終了日
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
	Dim xSql			'SQL
	dim xTempShushoniti	'検索条件年度 & 週初日

	on error resume next

	afGetFromTo = false

	xSql =""
	xSql = xSql & "SELECT "
	xSql = xSql & "      M_企業.週初日 "
	xSql = xSql & "    , M_企業.週初曜日 "
	xSql = xSql & "FROM "
	xSql = xSql & "    M_企業 "
	xSql = xSql & "WHERE "
	xSql = xSql & "    M_企業.企業CD = " & aglngKigyoCd

	objRS.Open xSQL,objConn
	
	if objRS.EOF = true then
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error",Session("PROCID"))
		exit function
	else
		xTempShushoniti = Request("selYear") & "/" & objRS("週初日")
		if weekday(xTempShushoniti) = cint(objRS("週初曜日")) then
		'週初日が週初曜日の場合、週初日が第1週の開始日となる
			rKaisibi = xTempShushoniti
		else
		'週初日が週初曜日以外の場合、その日を含む週初曜日が第1週の開始日となる
			rKaisibi = Dateadd("d",cint(objRS("週初曜日"))-weekday(xTempShushoniti),xTempShushoniti)
		end if
	end if
	
	'終了日に開始日の一年後を設定
	rShuryoubi = Dateadd("yyyy",1,rKaisibi)
	rShuryoubi = Dateadd("ww",-1,rShuryoubi)
	
	if err.number then
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description, "Error",Session("PROCID"))
		exit function
	end if
	
	objRS.Close
	
	'正常終了
	afGetFromTo = true
	
end function

function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: afGetTenpoKbn
'*  機能概要　: 店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
    Dim xSql				'SQL文

	on error resume next

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	xSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & Session("wk_ComCD") & " " _
			 & "AND	  M_店舗.店舗CD = " & Session("wk_BrcCD") & ""
			 
	objRS.Open xSQL,objConn
	
	if objRS.EOF then
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error",Session("PROCID"))
		exit function
	else
		agintTenpoKbn = objRS("店舗区分")	
	end if		
		
	objRS.Close
	
	afGetTenpoKbn = true
	
End function

Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Function afSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業/店舗の設定
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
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
	    xstrReqSelTenpoCSV = Request("selTenpo")  '店舗CD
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
			xSql = xSql & "  AND M_企業.企業CD = " & Session("wk_ComCD")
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

Sub asSetSougoukeiFLG(rKessanbi,rSyuSyoYoubi,rGastudoFLG,rSougoukeiFLG)
'************************************************************************
'*  関数名　　: asSetSougoukeiFLG()
'*  機能概要　: 総合計出力フラグセット
'*  引数　　　: (IN)  rKessanbi    : 決算日
'*        　　: (IN)  rSyuSyoYoubi : 週初曜日
'*        　　: (IN)  rGastudoFLG  : 月度フラグ
'*        　　: (OUT) rSougoukeiFLG: 総合計フラグ
'*  備考　　　: ※総合計出力条件
'*              　本部ログイン時
'*              　　店舗選択無しが選ばれていること
'*              　FCジー・FCザーログイン時
'*              　　出力しない
'*              　SVRログイン時
'*              　　店舗選択無しかつ全企業の決算日、週初曜日、月度ﾌﾗｸﾞが同じであること。
'*  更新履歴　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
    Dim xSql
    Dim xRcdCount
    Dim xResultTbl()
    
	on error resume next

    select case Right(Session("PROCID"),1)
    case 0,3
    '本部・SVRログイン時
		if InStr(Replace(CStr(Request("selTenpo")), " ", ""), "NOSELECT") = 0 Then
		'店舗選択無しが選ばれていない時は総合計を出力しない
			rSougoukeiFLG = False
		end if
    case 1,2
    'FCジー・FCザーログイン時
		rSougoukeiFLG = False
    end select
    
    '総合計フラグ = False の時はそのまま抜ける
    If rSougoukeiFLG Then
	    xSql =""
	    xSql = xSql & "SELECT "
	    xSql = xSql & "      決算日 "
	    xSql = xSql & "    , 週初曜日  "
	    xSql = xSql & "    , 月度ﾌﾗｸﾞ "
	    xSql = xSql & "FROM "
	    xSql = xSql & "    M_企業  "
	    xSql = xSql & "WHERE "
	    xSql = xSql & "    企業CD = " & aglngKigyoCd
    
	    select case cfMkArraySearchData(xSql,xRcdCount,xResultTbl,false)
	    case SQL_NG
	    'エラー
	    	'エラー時、ログ出力
	    	Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error",Session("PROCID"))
	    	call asErrorHTML(MSG_ERR)
	    	exit sub
	    	
	    case SQL_DATA_NONE
	    '検索データ無し
	    	call asErrorHTML(MSG_ERR)
	    	exit sub
	    	
	    case SQL_SUCCESS
		    If rKessanbi = "" Then
		    	'初回、一時変数に保存
		    	rKessanbi = xResultTbl(0,0)
		    	rSyuSyoYoubi = xResultTbl(1,0)
		    	rGastudoFLG = xResultTbl(2,0)
		    Else
		    	'2回目以降
                rSougoukeiFLG = (Cint(rKessanbi) = Cint(xResultTbl(0,0))) AND (Cint(rSyuSyoYoubi) = Cint(xResultTbl(1,0))) AND (Cint(rGastudoFLG) = Cint(xResultTbl(2,0)))
		    End If
	    end select
	    
    End If

End Sub

function afInsertSougoukei
'************************************************************************
'*  関数名　　: afInsertSougoukei 
'*  機能概要　: SVF_売上総利益報告書週別へ総合計データを登録する
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
	Dim xSql
	
	on error resume next
	
	afInsertSougoukei = false

	xSql =""
	xSql = xSql & "INSERT  "
	xSql = xSql & "INTO SVF_売上総利益報告書週別  "
	xSql = xSql & "SELECT "
	xSql = xSql & "      SVF_売上総利益報告書週別.SESSIONID "
	xSql = xSql & "    , SVF_売上総利益報告書週別.作成日時 "
    if Right(Session("PROCID"), 1) = 3 then
		xSql = xSql & "    , " & Session("wk_ComCD") & " AS 企業CD "
	else			
		xSql = xSql & "    , SVF_売上総利益報告書週別.企業CD "
    end if
	xSql = xSql & "    , SVF_売上総利益報告書週別.企業CDL "
	xSql = xSql & "    , SVF_売上総利益報告書週別.企業名称L "
	xSql = xSql & "    , '9999' AS 店舗CD "
	xSql = xSql & "    , '総合計' AS 店舗名称 "
	xSql = xSql & "    , SVF_売上総利益報告書週別.企業名称R "
	xSql = xSql & "    , SVF_売上総利益報告書週別.対象年度 "
	xSql = xSql & "    , SVF_売上総利益報告書週別.週 "
	xSql = xSql & "    , SVF_売上総利益報告書週別.売上週 "
	xSql = xSql & "    , SUM(SVF_売上総利益報告書週別.今週売上金額) "
	xSql = xSql & "    , SUM(SVF_売上総利益報告書週別.今週前週末棚卸金額) "
	xSql = xSql & "    , SUM(SVF_売上総利益報告書週別.今週今週末棚卸金額) "
	xSql = xSql & "    , SUM(SVF_売上総利益報告書週別.今週仕入金額) "
	xSql = xSql & "    , SUM(SVF_売上総利益報告書週別.今週売上原価金額) "
	xSql = xSql & "    , AVG(SVF_売上総利益報告書週別.今週売上原価原価率) "
	xSql = xSql & "    , SUM(SVF_売上総利益報告書週別.今週売上総利益金額) "
	xSql = xSql & "    , AVG(SVF_売上総利益報告書週別.今週売上総利益利益率) "
	xSql = xSql & "    , SUM(SVF_売上総利益報告書週別.累計売上金額) "
	xSql = xSql & "    , SUM(SVF_売上総利益報告書週別.累計売上原価金額) "
	xSql = xSql & "    , AVG(SVF_売上総利益報告書週別.累計売上原価原価率) "
	xSql = xSql & "    , SUM(SVF_売上総利益報告書週別.累計売上総利益金額) "
	xSql = xSql & "    , AVG(SVF_売上総利益報告書週別.累計売上総利益利益率)  "
	xSql = xSql & "FROM "
	xSql = xSql & "    SVF_売上総利益報告書週別  "
	xSql = xSql & "WHERE "
	xSql = xSql & "    SVF_売上総利益報告書週別.SESSIONID = '" & Session.SessionID & "'  "
	xSql = xSql & "    AND SVF_売上総利益報告書週別.作成日時 = '" & agstrSystemDate & "'  "
    if Right(Session("PROCID"), 1) <> 3 then
		xSql = xSql & "    AND SVF_売上総利益報告書週別.企業CD = " & aglngKigyoCd & " "
    end if
	xSql = xSql & "GROUP BY "
	xSql = xSql & "    SVF_売上総利益報告書週別.SESSIONID "
	xSql = xSql & "    , SVF_売上総利益報告書週別.作成日時 "
    if Right(Session("PROCID"), 1) <> 3 then
		xSql = xSql & "    , SVF_売上総利益報告書週別.企業CD "
	end if
	xSql = xSql & "    , SVF_売上総利益報告書週別.企業CDL "
	xSql = xSql & "    , SVF_売上総利益報告書週別.企業名称L "
	xSql = xSql & "    , SVF_売上総利益報告書週別.企業名称R "
	xSql = xSql & "    , SVF_売上総利益報告書週別.対象年度 "
	xSql = xSql & "    , SVF_売上総利益報告書週別.週 "
	xSql = xSql & "    , SVF_売上総利益報告書週別.売上週 "
			
	objConn.execute xSql

	If err.number Then
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error",Session("PROCID"))
		Exit Function
	end if

	afInsertSougoukei = true
end function

Sub asCrtReport()
'************************************************************************
'*  関数名      : Sub asCrtReport() 
'*  機能概要    : レポートの作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2002/03/15 Ver 001 版数を001とする  by 田代
'*              : 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
    Dim xobjSvf '帳票エンジン
    Dim xSql    'SQL 
	Dim xTaisyo()		'表示対象データ
	Dim xResult			'検索結果
	Dim xCnt			'検索結果件数

	on error resume next

    'SQL文作成
	xSql =""
	xSql = xSql & "SELECT "
	xSql = xSql & "      U.SESSIONID "
	xSql = xSql & "    , U.作成日時 "
	xSql = xSql & "    , U.企業CD "
	xSql = xSql & "    , U.企業CDL "
	xSql = xSql & "    , U.企業名称L "
	xSql = xSql & "    , U.店舗CD "
	xSql = xSql & "    , U.店舗名称 "
	xSql = xSql & "    , U.企業名称R "
	xSql = xSql & "    , U.対象年度 "
	xSql = xSql & "    , U.週 "
	xSql = xSql & "    , U.売上週 "
	xSql = xSql & "    , U.今週売上金額 "
	xSql = xSql & "    , U.今週前週末棚卸金額 "
	xSql = xSql & "    , U.今週今週末棚卸金額 "
	xSql = xSql & "    , U.今週仕入金額 "
	xSql = xSql & "    , U.今週売上原価金額 "
	xSql = xSql & "    , U.今週売上原価原価率 "
	xSql = xSql & "    , U.今週売上総利益金額 "
	xSql = xSql & "    , U.今週売上総利益利益率 "
	xSql = xSql & "    , U.累計売上金額 "
	xSql = xSql & "    , U.累計売上原価金額 "
	xSql = xSql & "    , U.累計売上原価原価率 "
	xSql = xSql & "    , U.累計売上総利益金額 "
	xSql = xSql & "    , U.累計売上総利益利益率 "
	xSql = xSql & "    , CASE  "
	xSql = xSql & "        WHEN U.店舗名称 = '総合計'"
	xSql = xSql & "        THEN 999999999  "
	xSql = xSql & "        WHEN U.企業CD = " & Session("wk_ComCD")
	xSql = xSql & "        THEN 0  "
	xSql = xSql & "        ELSE U.企業CD  "
	xSql = xSql & "        END AS 表示順  "
	xSql = xSql & "FROM "
	xSql = xSql & "    SVF_売上総利益報告書週別 U  "
	xSql = xSql & "WHERE "
	xSql = xSql & "    U.SESSIONID = '" & Session.SessionID & "'  "
	xSql = xSql & "    AND U.作成日時 = '" & agstrSystemDate & "'  "
	xSql = xSql & "ORDER BY "
	xSql = xSql & "    表示順 "
	xSql = xSql & "    , U.企業CD "
	xSql = xSql & "    , U.店舗CD "
	xSql = xSql & "    , U.週 "

	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyo,true)
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		Call asErrorHTML(MSG_DATA_NONE)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "asCrtReport(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		call asErrorHTML(MSG_ERR)
		exit sub
	end select	

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(apintStatusCount)
'☆☆☆　Satus表示　☆☆☆☆


	'帳票出力
	'★★★★ここから★★★★★
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gfr090.xml"

	'データ抽出SQL
	xobjSvf.pSql = xSql
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(true, agstrSystemDate)
	End If
				
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	If fname <> "" Then ' 成功
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else '<!-- rptServer.RunReport() 失敗 -->
		Call SendRunReportError()
	End If

%>
<script language="javascript">
<!--
	parent.fraCommand.document.imgPreview.removeAttribute("disabled");
	parent.fraCommand.document.imgPreview.src="../images/preview.gif";
//-->
</script>
<%	

	Call CloseAndCleanup()

	'★★★★ここまで★★★★★

end sub

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名      : Sub asErrorHTML() 
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : apintError
'*  備考        :
'*  更新履歴    : 2002/03/15 Ver 001 版数を001とする  by 田代
'*              : 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	if apintError <> MSG_ERR then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(true, agstrSystemDate)
		End If
	End If

%>
<script language="javascript">
<!--
	parent.fraCommand.document.imgPreview.removeAttribute("disabled");
	parent.fraCommand.document.imgPreview.src="../images/preview.gif";
//-->
</script>
<%	

	'エラー分別
	select case apintError
	case MSG_DATA_NONE
		apstrMsg = "検索データはありませんでした"
	case MSG_ERR
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
	'HTML作成
%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
<%
end sub
%>