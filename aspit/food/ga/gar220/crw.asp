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

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	<% 'ステータス表示ファイル %>
<!--#INCLUDE FILE="../../common/putlog.asp"-->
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
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}
-->
</script>
<%
Dim agstrTenpoData			'店舗選択ﾃﾞｰﾀ(一次元配列)
Dim agstrDateF				'対象日FROM
Dim agstrDateT				'対象日TO
Dim agstrHeader				'対象日ﾍｯﾀﾞ
Dim agstrMeisaiTenpo		'店舗ｺｰﾄﾞSQL用

Dim apFcOwnerKigyoCd		'ﾛｸﾞｲﾝ企業CD(FCｵｰﾅｰ企業)
Dim apstrSessionID			'SESSIONID
Dim apstrSystemDate			'システム日付(帳票作成日付)
Dim apstrSelKigyoCd			'選択企業コード
Dim apstrSelKigyoNm			'選択企業名所
Dim apstrTenpoData			'店舗選択ﾃﾞｰﾀ
Dim apstrAllKigyoCd			'全企業コード
Dim apstrAllKigyoTenpoCd	'全店舗コード(企業コード + 店舗コード)
Dim apstrUriage				'表示金額(0:純売上 1:総売上)

Dim apstrKessanD			'決算日
Dim apstrKessanM			'決算月
Dim apintNendoFlg			'年度ﾌﾗｸﾞ
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ

Dim GoukeiFLG				'複数企業の決算日が異なるかの判断フラグ
Dim bkSelKigyoCd			'退避企業コード(複数企業の決算日が異なるかの判断用)
Dim bkDateF					'退避対象日FROM(複数企業の決算日が異なるかの判断用)

Dim apintGoukeiFLG			'合計ﾌﾗｸﾞ
Dim apintTenpoCnt			'店舗ｶｳﾝﾄ
Dim apintTenpoData          '店舗選択ﾃﾞｰﾀ(ｶﾝﾏ区切り)
Dim apintLen				'レングス
Dim apstrTenpo				'店舗ＣＤ格納領域
Dim apintIdx				'添字
Dim apstrSQL				'ＳＱＬ
Dim apstrSQL_GOKE			'合計用ＳＱＬ

call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'*　更新履歴　: 2011/02/14 Rev 11.2.14 総売上表示対応 by 神田
'*            : Rev 18.2.15  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) SQLNCLI使用停止 by tamura
'************************************************************************
	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xTaisyoKigyo()		'表示対象企業
	Dim xSql				'SQL
	Dim xResult				'検索結果
	Dim xCnt				'検索結果件数

	Dim apintError			'ｴﾗｰｺｰﾄﾞ
	Dim apintIndex			'ﾙｰﾌﾟｶｳﾝﾀ

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	apFcOwnerKigyoCd = Session("Wk_ComCd")			'FCジー
	apstrSessionID   = session.SessionID			'SESSIONID	
	apstrSystemDate  = cfSetDatetime()				'システム日付
	apstrSelKigyoCd	 = Request("selKigyoList")		'企業CD
	apstrTenpoData   = Request("selTenpoList")		'選択店舗
	GoukeiFLG		 = 0							'全企業の決算日の比較用フラグ
	apstrUriage		 = Cstr(Trim(Request("rdoUriage")))	'表示金額

	'DB接続
	if cfConnectDatabase = false then exit sub
	
	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSystemDate)
	end if

	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(apstrTenpoData, "NOSELECT") <> 0 Then
		If Not cfGetTenpoCSV(apFcOwnerKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), apstrAllKigyoTenpoCd, True, True, "", false) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit sub
		End If
	End If

	'表示対象企業取得(企業単位)
	xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称"
	xSql = xSql & " FROM M_企業"
    xSql = xSql & " LEFT JOIN M_企業修正"
    xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD"
    
    xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 "
	if instr(apstrTenpoData,"NOSELECT") = 0 and apstrTenpoData <> "0" then
		if Session("PROCID") <> "GAR220" then
			xSql = xSql & " WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
		else
			xSql = xSql & " WHERE 企業CD = " & apFcOwnerKigyoCd & " AND 店舗CD IN (" & apstrTenpoData & ")"
		end if
	else
		if Session("PROCID") <> "GAR220" then
			xSql = xSql & " WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrAllKigyoTenpoCd & ")"
		else
			xSql = xSql & " WHERE 企業CD = " & apFcOwnerKigyoCd & " AND 店舗CD IN (" & apstrAllKigyoTenpoCd & ")"
		end if
	end if
	if apstrSelKigyoCd<>"0" and apstrSelKigyoCd<>"" then
	'選択企業あり
		xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
	end if
	xSql = xSql & " GROUP BY 企業CD) M_店舗 "
	xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
	if apstrSelKigyoCd<>"0" and apstrSelKigyoCd<>"" then
	'選択企業あり
		xSql = xSql & " AND M_企業.企業CD=" & apstrSelKigyoCd
	end if
	xSql = xSql & " ORDER BY M_企業.企業CD"
	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
		call cfCloseDatabase
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "asMain(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
		call cfCloseDatabase
		exit sub
	end select	
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'取得した企業分繰り返す
	for xIdx=0 to xCnt-1
		apstrSelKigyoCd = xTaisyoKigyo(0,xIdx)		'企業CD
		apstrSelKigyoNm = xTaisyoKigyo(5,xIdx)		'企業名称
		apstrKessanD = cint(xTaisyoKigyo(1,xIdx))	'決算日
		apstrKessanM = cint(xTaisyoKigyo(2,xIdx))	'決算月
		apintNendoFlg = cint(xTaisyoKigyo(4,xIdx))	'年度ﾌﾗｸﾞ
		apintGetudoFlg = cint(xTaisyoKigyo(3,xIdx))	'月度ﾌﾗｸﾞ
		
		'企業毎の決算日付算出
		if afGetHiduke<>SQL_SUCCESS then	
			call asErrorHTML(SQL_NG)
			'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
			call cfCloseDatabase
			Exit Sub
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'企業毎の店舗稼動データの抽出
		if Not(afGetTenpoData()) then
			'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
			call cfCloseDatabase
			Exit Sub
		end if
			
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'全企業の決算日の比較：異なれば総合計は出さない
		if ubound(xTaisyoKigyo) > 1 then	'2企業以上の場合
			if xIdx = 0 then	'1件目の初期値格納
				bkSelKigyoCd = apstrSelKigyoCd
				bkDateF = agstrDateF
			end if
			if clng(bkSelKigyoCd) <> clng(apstrSelKigyoCd) then
				if bkDateF <> agstrDateF then
					GoukeiFLG = 1
				end if
			end if
		end if
	next

	'「選択無し」が選択されたときのみ合計を表示する
	if LEFT(apstrTenpoData,8) = "NOSELECT" or apstrTenpoData = "0" then
		'複数企業での決算日が異なるか
		if GoukeiFLG = 1 then	'異なる
			apintGoukeiFLG = 0
		else					'同一
			apintGoukeiFLG = 1
		end if
	else
		apintGoukeiFLG = 0
	end if

	'累計・週計・月計・比率作成処理
	if afSumDataInsert = false then
		Exit Sub
	end if

	'レポート作成
	if afOpenRpt=false then				'ﾚﾎﾟｰﾄ表示
		call asErrorHTML(SQL_NG)
	end if

end sub
%>

<%
Function afGetHiduke
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付ｹﾞｯﾄ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrHikaku 			'累計対象日
	Dim apintYear 				'年
	Dim apintMonth 				'月

	afGetHiduke = SQL_NG

	apintYear  = Request("TaisyoYear")
	apintMonth = right("00" & Request("TaisyoMonth"),2)

	apstrHikaku = apintyear & "/" & apintMonth
	call csGetGetudoDate(apstrHikaku,apstrKessanD,apintGetudoFlg,agstrDateF,agstrDateT)
	
	'ﾍｯﾀﾞ
	agstrHeader = apintYear & " 年 " & apintMonth & " 月度" 
'	agstrHeader = agstrHeader & "　　" & _
'			  left(agstrDateF,4) & "年" & _
'			  mid(agstrDateF,6,2) & "月" & _
'			  right("00" & agstrDateF,2) & "日" & _
'			  " ～ " & _
'			  left(agstrDateT,4) & "年" & _
'			  mid(agstrDateT,6,2) & "月" & _
'			  right(agstrDateT,2) & "日"

	afGetHiduke = SQL_SUCCESS

end Function
%>

<%
function afGetTenpoData()
'************************************************************************
'*  関数名　　: afGetTenpoData()
'*  版数　　　: 001
'*  機能概要　: 店舗データ取得
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'*　更新履歴　: 2011/02/14 Rev 11.2.14 総売上表示対応 by 神田
'*            : Rev 18.2.15  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) SQLNCLI使用停止 by tamura
'************************************************************************
	Dim xSQL		'SQL文
	'帳票表示設定用-sta
	Dim xstrJoinSql				
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoCD_R
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	'帳票表示設定用-end
	Dim xUriage

	afGetTenpoData = false

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	'対象店舗抽出
	Dim xKigyoTenpoTbl
	Dim xTenpo
	Dim xIndex	
	
	'出力対象店舗抽出
	if Session("PROCID") <> "GAR220" then
		If InStr(apstrTenpoData, "NOSELECT") <> 0 Then
			xKigyoTenpoTbl = split(replace(apstrAllKigyoTenpoCd,"'",""),",")
		else
			xKigyoTenpoTbl = split(apstrTenpoData,",")
		end if
		for xIndex = 0 to ubound(xKigyoTenpoTbl)
			if clng(apstrSelKigyoCd) = clng(left(Trim(xKigyoTenpoTbl(xIndex)),8)) then
				if xTenpo = "" then
					xTenpo = "'" & right(xKigyoTenpoTbl(xIndex),4)
				else
					xTenpo = xTenpo & "','" & right(xKigyoTenpoTbl(xIndex),4)
				end if
			end if
		next
		
		xTenpo = xTenpo & "'"
	else
		If InStr(apstrTenpoData, "NOSELECT") <> 0 Then
			xTenpo = apstrAllKigyoTenpoCd
		else
			xTenpo = apstrTenpoData
		end if
	end if

	'----------------------------------------------
	'　表示金額を設定
	'----------------------------------------------
	If apstrUriage = "1" Then
		xUriage = "総売上"
	Else
		xUriage = "純売上"
	End If

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "TEMP_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		Exit Function
	End If

	'帳票用データ抽出 → ワークテーブルへINSERT
			'実労働時間のみ SVFで小数点フォーマット
	apstrSQL = ""	
	apstrSQL = apstrSQL & "INSERT INTO SVA_店舗稼動状況表 "
	apstrSQL = apstrSQL & "(SESSIONID"
	apstrSQL = apstrSQL & ",作成日時"
	apstrSQL = apstrSQL & ",企業CD"
	apstrSQL = apstrSQL & ",企業CDL"
	apstrSQL = apstrSQL & ",企業名称L"
	apstrSQL = apstrSQL & ",店舗CD"
	apstrSQL = apstrSQL & ",店舗名称"
	apstrSQL = apstrSQL & ",企業名称R "
	apstrSQL = apstrSQL & ",売上日"
	apstrSQL = apstrSQL & ",表示日付"
	apstrSQL = apstrSQL & ",曜日"
	apstrSQL = apstrSQL & ",天候"
	apstrSQL = apstrSQL & ",純売上"
	apstrSQL = apstrSQL & ",組数"
	apstrSQL = apstrSQL & ",組単価"
	apstrSQL = apstrSQL & ",客数"
	apstrSQL = apstrSQL & ",客単価"
	apstrSQL = apstrSQL & ",回転率"
	apstrSQL = apstrSQL & ",席単価"
	apstrSQL = apstrSQL & ",坪単価"
	apstrSQL = apstrSQL & ",実労働時間"
	apstrSQL = apstrSQL & ",人時売上高"
	apstrSQL = apstrSQL & ",人時接客数"
	apstrSQL = apstrSQL & ",対象日"
	apstrSQL = apstrSQL & ") "
	
	apstrSQL = apstrSQL & " SELECT "
	apstrSQL = apstrSQL & "'" & apstrSessionID & "' AS SESSIONID"
	apstrSQL = apstrSQL & ",'" & apstrSystemDate & "' AS 作成日時"
	apstrSQL = apstrSQL & ",TEMP_店舗.企業CD"
	apstrSQL = apstrSQL & "," & xstrItemKigyoCD_L
	apstrSQL = apstrSQL & "," & xstrItemKigyoNM_L
	apstrSQL = apstrSQL & ",TEMP_店舗.店舗CD"
	apstrSQL = apstrSQL & "," & xstrItemTenpoNM & " AS 店舗名称"
	apstrSQL = apstrSQL & "," & xstrItemKigyoDisp_R
	apstrSQL = apstrSQL & ",TEMP_期間.日付"
	apstrSQL = apstrSQL & ",SUBSTRING(TEMP_期間.日付,6,5) AS 表示日付"
	apstrSQL = apstrSQL & ",SUBSTRING(DATENAME(DW,日付),1,1) AS 曜日"
	apstrSQL = apstrSQL & ",TEMP_日別売上F.天候"
	apstrSQL = apstrSQL & ",(CASE WHEN TEMP_日別売上F.純売上 IS NULL THEN 0 ELSE TEMP_日別売上F.純売上 END) AS 純売上"
	apstrSQL = apstrSQL & ",(CASE WHEN TEMP_日別売上F.組数 IS NULL THEN 0 ELSE TEMP_日別売上F.組数 END) AS 組数"
	apstrSQL = apstrSQL & ",(CASE WHEN"
	apstrSQL = apstrSQL &			" (CASE WHEN TEMP_日別売上F.組数 IS NULL THEN 0 ELSE TEMP_日別売上F.組数 END) = 0 THEN 0"
	apstrSQL = apstrSQL &			" ELSE (CASE WHEN TEMP_日別売上F.純売上 IS NULL THEN 0 ELSE TEMP_日別売上F.純売上 END)/TEMP_日別売上F.組数 END) AS 組単価"'組単価
	apstrSQL = apstrSQL & ",(CASE WHEN TEMP_日別売上F.客数 IS NULL THEN 0 ELSE TEMP_日別売上F.客数 END) AS 客数"
	apstrSQL = apstrSQL & ",(CASE WHEN"
	apstrSQL = apstrSQL &			" (CASE WHEN TEMP_日別売上F.客数 IS NULL THEN 0 ELSE TEMP_日別売上F.客数 END) = 0 THEN 0"
	apstrSQL = apstrSQL &			" ELSE (CASE WHEN TEMP_日別売上F.純売上 IS NULL THEN 0 ELSE TEMP_日別売上F.純売上 END)/TEMP_日別売上F.客数 END) AS 客単価"'客単価
	apstrSQL = apstrSQL & ",(CASE WHEN"
	apstrSQL = apstrSQL &			" (CASE WHEN TEMP_日別売上F.席数 IS NULL THEN 0 ELSE TEMP_日別売上F.席数 END) = 0 THEN 0"
	apstrSQL = apstrSQL &			" ELSE (CASE WHEN TEMP_日別売上F.客数 IS NULL THEN 0 ELSE TEMP_日別売上F.客数 END)/TEMP_日別売上F.席数 END) AS 回転率"'回転率
	apstrSQL = apstrSQL & ",(CASE WHEN"
	apstrSQL = apstrSQL &			" (CASE WHEN TEMP_日別売上F.席数 IS NULL THEN 0 ELSE TEMP_日別売上F.席数 END) = 0 THEN 0"
	apstrSQL = apstrSQL &			" ELSE (CASE WHEN TEMP_日別売上F.純売上 IS NULL THEN 0 ELSE TEMP_日別売上F.純売上 END)/TEMP_日別売上F.席数 END) AS 席単価"'席単価
	apstrSQL = apstrSQL & ",(CASE WHEN"
	apstrSQL = apstrSQL &			" (CASE WHEN TEMP_日別売上F.坪数 IS NULL THEN 0 ELSE TEMP_日別売上F.坪数 END) = 0 THEN 0"
	apstrSQL = apstrSQL &			" ELSE (CASE WHEN TEMP_日別売上F.純売上 IS NULL THEN 0 ELSE TEMP_日別売上F.純売上 END)/TEMP_日別売上F.坪数 END) AS 坪単価"'坪単価
	apstrSQL = apstrSQL & ",(CASE WHEN TEMP_日別売上F.実労働時間 IS NULL THEN 0 ELSE TEMP_日別売上F.実労働時間 END) AS 実労働時間"
	apstrSQL = apstrSQL & ",(CASE WHEN"
	apstrSQL = apstrSQL &			" (CASE WHEN TEMP_日別売上F.実労働時間 IS NULL THEN 0 ELSE TEMP_日別売上F.実労働時間 END) = 0 THEN 0"
	apstrSQL = apstrSQL &			" ELSE ROUND((CASE WHEN TEMP_日別売上F.純売上 IS NULL THEN 0 ELSE TEMP_日別売上F.純売上 END)/TEMP_日別売上F.実労働時間,0) END) AS 人時売上高"'人時売上高
	apstrSQL = apstrSQL & ",(CASE WHEN"
	apstrSQL = apstrSQL &			" (CASE WHEN TEMP_日別売上F.実労働時間 IS NULL THEN 0 ELSE TEMP_日別売上F.実労働時間 END) = 0 THEN 0"
	apstrSQL = apstrSQL &			" ELSE ROUND((CASE WHEN TEMP_日別売上F.客数 IS NULL THEN 0 ELSE TEMP_日別売上F.客数 END)/TEMP_日別売上F.実労働時間,3) END) AS 人時接客数"'人時接客数
	apstrSQL = apstrSQL & ",'" & Request("TaisyoYear") & "年" & right("00" & Request("TaisyoMonth"),2) & "月度 " & left(agstrDateF,4) & "年" & mid(agstrDateF,6,2) & "月" & right(agstrDateF,2) & "日 ～ " & left(agstrDateT,4) & "年" & mid(agstrDateT,6,2) & "月" & right(agstrDateT,2) & "日' AS 対象日 "

	apstrSQL = apstrSQL & " FROM (SELECT 年月日 AS 日付 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "') TEMP_期間 "
	apstrSQL = apstrSQL & " CROSS JOIN "
	apstrSQL = apstrSQL & "  (SELECT 企業CD,店舗CD,店舗名称"
	apstrSQL = apstrSQL & "   FROM M_店舗 "
	apstrSQL = apstrSQL & "   WHERE  EXISTS(SELECT A_日別売上F.店舗CD FROM A_日別売上F "
	apstrSQL = apstrSQL & "				WHERE       A_日別売上F.企業CD = " & apstrSelKigyoCd
	apstrSQL = apstrSQL & "				AND A_日別売上F.店舗CD IN (" & xTenpo & ") "
	apstrSQL = apstrSQL & "				AND A_日別売上F.売上日 >= '" & agstrDateF & "' "
	apstrSQL = apstrSQL & "				AND A_日別売上F.売上日 <= '" & agstrDateT & "' "
	apstrSQL = apstrSQL & "				AND A_日別売上F.企業CD = M_店舗.企業CD "
	apstrSQL = apstrSQL & "				AND A_日別売上F.店舗CD = M_店舗.店舗CD)) TEMP_店舗 "
	
	apstrSQL = apstrSQL & " LEFT JOIN "
	apstrSQL = apstrSQL & "  (SELECT A_日別売上F.企業CD"
	apstrSQL = apstrSQL & "         ,A_日別売上F.売上日"
	apstrSQL = apstrSQL & "         ,A_日別売上F.曜日区分"
	apstrSQL = apstrSQL & "         ,A_日別売上F.天候"
	apstrSQL = apstrSQL & "         ,A_日別売上F." & xUriage & " AS 純売上"
	apstrSQL = apstrSQL & "         ,A_日別売上F.組数"
	apstrSQL = apstrSQL & "         ,A_日別売上F.客数"
	apstrSQL = apstrSQL & "         ,B_WK日別実働時間F.実労働時間"
	apstrSQL = apstrSQL & "         ,M_店舗.店舗CD,M_店舗.店舗名称"
	apstrSQL = apstrSQL & "         ,M_店舗.坪数"
	apstrSQL = apstrSQL & "         ,M_店舗.席数"
	apstrSQL = apstrSQL & "   FROM A_日別売上F"
	apstrSQL = apstrSQL & "   INNER JOIN M_店舗"
	apstrSQL = apstrSQL & "    ON  A_日別売上F.企業CD = M_店舗.企業CD"
	apstrSQL = apstrSQL & "    AND A_日別売上F.店舗CD = M_店舗.店舗CD"
	apstrSQL = apstrSQL & "   LEFT JOIN "
	apstrSQL = apstrSQL & "     (SELECT VA_日別実働時間.企業CD"
	apstrSQL = apstrSQL & "            ,VA_日別実働時間.年月日"
	apstrSQL = apstrSQL & "            ,VA_日別実働時間.店舗CD"
	apstrSQL = apstrSQL & "            ,SUM(VA_日別実働時間.実労働時間) AS 実労働時間"
	apstrSQL = apstrSQL & "      FROM VA_日別実働時間"
	apstrSQL = apstrSQL & "      GROUP BY VA_日別実働時間.企業CD,VA_日別実働時間.年月日,VA_日別実働時間.店舗CD"
	apstrSQL = apstrSQL & "     )AS B_WK日別実働時間F"
	apstrSQL = apstrSQL & "    ON  A_日別売上F.企業CD = B_WK日別実働時間F.企業CD"
	apstrSQL = apstrSQL & "    AND A_日別売上F.店舗CD = B_WK日別実働時間F.店舗CD"
	apstrSQL = apstrSQL & "    AND A_日別売上F.売上日 = B_WK日別実働時間F.年月日"
	apstrSQL = apstrSQL & "   WHERE A_日別売上F.企業CD = " & apstrSelKigyoCd
	apstrSQL = apstrSQL & "   AND A_日別売上F.売上日 >= '" & agstrDateF & "'"
	apstrSQL = apstrSQL & "   AND A_日別売上F.売上日 <= '" & agstrDateT & "'"
	apstrSQL = apstrSQL & "   AND A_日別売上F.店舗CD IN (" & xTenpo & ")"
	apstrSQL = apstrSQL & "  ) TEMP_日別売上F "
	apstrSQL = apstrSQL & " ON  TEMP_店舗.企業CD = TEMP_日別売上F.企業CD"
	apstrSQL = apstrSQL & " AND TEMP_店舗.店舗CD = TEMP_日別売上F.店舗CD"
	apstrSQL = apstrSQL & " AND TEMP_期間.日付 = TEMP_日別売上F.売上日 "
	apstrSQL = apstrSQL & xstrJoinSql
	apstrSQL = apstrSQL & " ORDER BY TEMP_店舗.店舗CD,TEMP_期間.日付"
    
	if cfExecSql(apstrSQL) = false then 
		call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if
	
	afGetTenpoData = true
	
end function
%>

<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: ﾚﾎﾟｰﾄ表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'*　更新履歴　: 2011/02/14 Rev 11.2.14 自社企業を優先して表示する by 神田
'************************************************************************

	Dim xTaisyo()		'表示対象データ
	Dim xResult			'検索結果
	Dim xCnt			'検索結果件数
	Dim xobjSvf			'帳票エンジン

	'ワークテーブルのデータをレポートへ渡す
	'---*---*---通　常---*---*---
	apstrSQL = "SELECT * "
	apstrSQL = apstrSQL & ",RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー "
	apstrSQL = apstrSQL & ",CASE WHEN 企業CD=" & apFcOwnerKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD "
	apstrSQL = apstrSQL & " FROM SVA_店舗稼動状況表 "
	apstrSQL = apstrSQL & "WHERE SESSIONID = '" &apstrSessionID & "' "
	apstrSQL = apstrSQL & "AND 作成日時 = '" & apstrSystemDate & "' "
	apstrSQL = apstrSQL & "AND 売上日 <= '" & left(apstrSystemDate,10) & "' "
	apstrSQL = apstrSQL & "ORDER BY "
'	apstrSQL = apstrSQL & "企業CD,"
	apstrSQL = apstrSQL & "SORT企業CD,"
	apstrSQL = apstrSQL & "店舗CD,売上日"

	xResult = cfMkArraySearchData(apstrSQL,xCnt,xTaisyo,false)
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
		call cfCloseDatabase
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
		call cfCloseDatabase
		exit function
	end select	


	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar220.xml"
	'データ抽出SQL
	xobjSvf.pSql = apstrSQL
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接入力
	xobjSvf.AddItemAssign "表示金額",apstrUriage
	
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
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
	case SQL_DATA_NONE
		apstrMsg = "検索データはありませんでした"
	case SQL_NG
		apstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	case ELSE
		apstrMsg = "WKテーブルの作成に失敗しました"
	end select

	if cint(apintError)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSystemDate)
		end if
	end if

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
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>
<%
Function afSumDataInsert()
'************************************************************************
'*  関数名　　: afSumDataInsert()
'*  版数　　　: 001
'*  機能概要　: 累計・比率・総合計データ作成処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/02/12 Ver 001 新規作成 by tamura
'*　更新履歴　: 2011/02/14 Rev 11.2.14 総合計の時は企業名称RはNullで登録 by 神田
'************************************************************************
	Dim xStr	'検索SQL文

	afSumDataInsert = False
	
	'累計データを登録(1)
	xStr = xStr & "UPDATE  "
	xStr = xStr & "   SVA_店舗稼動状況表  "
	xStr = xStr & "SET  "
	xStr = xStr & "   純売上累計 = 計.純売上累計, "
	xStr = xStr & "   組数累計 = 計.組数累計, "
	xStr = xStr & "   組単価累計 = ROUND(計.組単価累計,0), "
	xStr = xStr & "   客数累計 = 計.客数累計, "
	xStr = xStr & "   客単価累計 = ROUND(計.客単価累計,0), "
	xStr = xStr & "   実労働時間累計 = 計.実労働時間累計,  "
	xStr = xStr & "   回転率累計 = ROUND(計.回転率累計,2), "
	xStr = xStr & "   席単価累計 = ROUND(計.席単価累計,0), "
	xStr = xStr & "   坪単価累計 = ROUND(計.坪単価累計,0), "
	xStr = xStr & "   人時売上高累計 = 計.人時売上高累計, "
	xStr = xStr & "   人時接客数累計 = 計.人時接客数累計 "
	
	xStr = xStr & "FROM ( "
	xStr = xStr & "SELECT SVA_店舗稼動状況表.企業CD, "
	xStr = xStr & "SVA_店舗稼動状況表.店舗CD, "
	xStr = xStr & "SVA_店舗稼動状況表.売上日, "
	xStr = xStr & "SUM(CASE WHEN WK.純売上 IS NULL THEN 0 ELSE WK.純売上 END) 純売上累計, "
	xStr = xStr & "SUM(CASE WHEN WK.組数 IS NULL THEN 0 ELSE WK.組数 END) 組数累計, "
	xStr = xStr & "(CASE WHEN SUM(CASE WHEN WK.組数 IS NULL THEN 0 ELSE WK.組数 END) = 0 THEN 0 ELSE ROUND((SUM(CASE WHEN WK.純売上 IS NULL THEN 0 ELSE WK.純売上 END) / SUM(CASE WHEN WK.組数 IS NULL THEN 0 ELSE WK.組数 END)) ,0) END) 組単価累計, "
	xStr = xStr & "SUM(CASE WHEN WK.客数 IS NULL THEN 0 ELSE WK.客数 END) 客数累計, "
	xStr = xStr & "(CASE WHEN SUM(CASE WHEN WK.客数 IS NULL THEN 0 ELSE WK.客数 END) = 0 THEN 0 ELSE ROUND((SUM(CASE WHEN WK.純売上 IS NULL THEN 0 ELSE WK.純売上 END) / SUM(CASE WHEN WK.客数 IS NULL THEN 0 ELSE WK.客数 END)) ,0) END) 客単価累計, "
	xStr = xStr & "SUM(CASE WHEN WK.実労働時間 IS NULL THEN 0 ELSE ROUND(WK.実労働時間,2) END) 実労働時間累計, "
	xStr = xStr & "(CASE WHEN SUM((CASE WHEN WK.純売上=0 THEN 0 ELSE 席数 END)) = 0 THEN 0 ELSE SUM(CASE WHEN WK.客数 IS NULL THEN 0 ELSE WK.客数 END) / SUM((CASE WHEN WK.純売上=0 THEN 0 ELSE 席数 END)) END) 回転率累計,  "
	xStr = xStr & "(CASE WHEN SUM((CASE WHEN WK.純売上=0 THEN 0 ELSE 席数 END)) = 0 THEN 0 ELSE SUM(CASE WHEN WK.純売上 IS NULL THEN 0 ELSE WK.純売上 END) / SUM((CASE WHEN WK.純売上=0 THEN 0 ELSE 席数 END)) END) 席単価累計,  "
	xStr = xStr & "(CASE WHEN SUM((CASE WHEN WK.純売上=0 THEN 0 ELSE 坪数 END)) = 0 THEN 0 ELSE SUM(CASE WHEN WK.純売上 IS NULL THEN 0 ELSE WK.純売上 END) / SUM((CASE WHEN WK.純売上=0 THEN 0 ELSE 坪数 END)) END) 坪単価累計,  "	
	xStr = xStr & "(CASE WHEN SUM(CASE WHEN WK.実労働時間 IS NULL THEN 0 ELSE WK.実労働時間 END)  = 0 THEN 0 ELSE ROUND(SUM(CASE WHEN WK.純売上 IS NULL THEN 0 ELSE WK.純売上 END) / SUM(CASE WHEN WK.実労働時間 IS NULL THEN 0 ELSE WK.実労働時間 END) ,0) END) 人時売上高累計, "
	xStr = xStr & "(CASE WHEN SUM(CASE WHEN WK.実労働時間 IS NULL THEN 0 ELSE WK.実労働時間 END) = 0 THEN 0 ELSE ROUND(SUM(CASE WHEN WK.客数 IS NULL THEN 0 ELSE WK.客数 END) / SUM(CASE WHEN WK.実労働時間 IS NULL THEN 0 ELSE WK.実労働時間 END),3) END) 人時接客数累計 "
	
	xStr = xStr & "FROM SVA_店舗稼動状況表 "
	xStr = xStr & "INNER JOIN SVA_店舗稼動状況表 WK "
	xStr = xStr & "ON SVA_店舗稼動状況表.企業CD = WK.企業CD "
	xStr = xStr & "AND SVA_店舗稼動状況表.店舗CD = WK.店舗CD "
	xStr = xStr & "AND SVA_店舗稼動状況表.売上日 >= WK.売上日 "
	xStr = xStr & "AND SVA_店舗稼動状況表.SESSIONID = WK.SESSIONID "
	xStr = xStr & "AND SVA_店舗稼動状況表.作成日時 = WK.作成日時 "
	xStr = xStr & "LEFT JOIN M_店舗 "
	xStr = xStr & "ON WK.企業CD = M_店舗.企業CD "
	xStr = xStr & "AND WK.店舗CD = M_店舗.店舗CD "
	xStr = xStr & "WHERE SVA_店舗稼動状況表.SESSIONID='" & apstrSessionID & "' "
	xStr = xStr & "AND SVA_店舗稼動状況表.作成日時 ='" & apstrSystemDate & "' "
	xStr = xStr & "GROUP BY SVA_店舗稼動状況表.企業CD, "
	xStr = xStr & "SVA_店舗稼動状況表.店舗CD, "
	xStr = xStr & "SVA_店舗稼動状況表.売上日)計 "
	xStr = xStr & "WHERE SVA_店舗稼動状況表.SESSIONID='" & apstrSessionID & "' "
	xStr = xStr & "AND SVA_店舗稼動状況表.作成日時 ='" & apstrSystemDate & "' "
	xStr = xStr & "AND SVA_店舗稼動状況表.企業CD = 計.企業CD "
	xStr = xStr & "AND SVA_店舗稼動状況表.店舗CD = 計.店舗CD "
	xStr = xStr & "AND SVA_店舗稼動状況表.売上日 = 計.売上日 "
	
	if cfExecSql(xStr) = false then 
		call csOutputLogTxt(err.number, "afSumDataInsert(1)(crw.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if
	
	
	if  apintGoukeiFLG = 1 then
	
		'総合計データを登録(2)
		xStr = "INSERT INTO SVA_店舗稼動状況表 "
		xStr = xStr & "( "
		xStr = xStr & "SESSIONID,作成日時,企業CD,企業CDL,企業名称L,"
		xStr = xStr & " 店舗CD,店舗名称,企業名称R,売上日,表示日付,曜日,天候, "
		xStr = xStr & " 純売上,組数,組単価,客数,客単価,回転率,席単価,坪単価, "
		xStr = xStr & " 実労働時間,人時売上高,人時接客数,純売上累計,組数累計,組単価累計, "
		xStr = xStr & " 客数累計,客単価累計, 回転率累計,席単価累計,坪単価累計, "
		xStr = xStr & " 実労働時間累計,人時売上高累計,人時接客数累計,対象日 "
		xStr = xStr & ") "
		
		xStr = xStr & "SELECT TEMP_店舗稼動状況表.SESSIONID, "
		xStr = xStr & "TEMP_店舗稼動状況表.作成日時, "
		xStr = xStr & "999999999 AS 企業CD, "
		xStr = xStr & "TEMP_店舗稼動状況表.企業CDL, "
		xStr = xStr & "TEMP_店舗稼動状況表.企業名称L, "
		xStr = xStr & "TEMP_店舗稼動状況表.店舗CD, "
		xStr = xStr & "TEMP_店舗稼動状況表.店舗名称, "
''		xStr = xStr & "TEMP_店舗稼動状況表.企業名称R, "	''del Rev 11.2.14
		xStr = xStr & "Null, "							''add Rev 11.2.14
		xStr = xStr & "TEMP_店舗稼動状況表.売上日, "
		xStr = xStr & "TEMP_店舗稼動状況表.表示日付, "
		xStr = xStr & "TEMP_店舗稼動状況表.曜日, "
		xStr = xStr & "TEMP_店舗稼動状況表.天候, "
		xStr = xStr & "TEMP_店舗稼動状況表.純売上, "
		xStr = xStr & "TEMP_店舗稼動状況表.組数, "
		xStr = xStr & "TEMP_店舗稼動状況表.組単価, "
		xStr = xStr & "TEMP_店舗稼動状況表.客数, "
		xStr = xStr & "TEMP_店舗稼動状況表.客単価, "
		xStr = xStr & "ROUND(TEMP_店舗稼動状況表.回転率,2) 回転率, "
		xStr = xStr & "ROUND(TEMP_店舗稼動状況表.席単価,0) 席単価, "
		xStr = xStr & "ROUND(TEMP_店舗稼動状況表.坪単価,0) 坪単価, "
		xStr = xStr & "TEMP_店舗稼動状況表.実労働時間, "
		xStr = xStr & "TEMP_店舗稼動状況表.人時売上高, "
		xStr = xStr & "TEMP_店舗稼動状況表.人時接客数, "
		xStr = xStr & "TEMP_店舗稼動状況表.純売上累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.組数累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.組単価累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.客数累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.客単価累計, "
		xStr = xStr & "(CASE WHEN SUM(CASE WHEN WK.純売上 = 0 THEN 0 ELSE 席数 END) = 0 THEN 0 ELSE ROUND(TEMP_店舗稼動状況表.客数累計 / SUM(CASE WHEN WK.純売上 = 0 THEN 0 ELSE 席数 END),2) END) 回転率累計, "
		xStr = xStr & "(CASE WHEN SUM(CASE WHEN WK.純売上 = 0 THEN 0 ELSE 席数 END) = 0 THEN 0 ELSE ROUND(TEMP_店舗稼動状況表.純売上累計 / SUM(CASE WHEN WK.純売上 = 0 THEN 0 ELSE 席数 END),0) END) 席単価累計, "
		xStr = xStr & "(CASE WHEN SUM(CASE WHEN WK.純売上 = 0 THEN 0 ELSE 坪数 END) = 0 THEN 0 ELSE ROUND(TEMP_店舗稼動状況表.純売上累計 / SUM(CASE WHEN WK.純売上 = 0 THEN 0 ELSE 坪数 END),0) END) 坪単価累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.実労働時間累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.人時売上高累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.人時接客数累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.対象日 "
		xStr = xStr & "FROM ( "
		
		xStr = xStr & "SELECT "
		xStr = xStr & "'" & apstrSessionID & "' SESSIONID, "
		xStr = xStr & "'" & apstrSystemDate & "' 作成日時, "
		'if Request("selKigyoList")<>"" then
			xStr = xStr & "99999999 AS 企業CD, "
		'else
		'	xStr = xStr & "SVA_店舗稼動状況表.企業CD, "
		'end if
		
		xStr = xStr & "企業CDL,企業名称L,9999 AS 店舗CD,'総 合 計' AS 店舗名称, "
''		xStr = xStr & "企業名称R,"	''del Rev 11.2.14
		xStr = xStr & "売上日,表示日付,曜日,'' 天候, "	
		xStr = xStr & "SUM(純売上) AS 純売上,SUM(組数) AS 組数, "
		xStr = xStr & "(CASE WHEN SUM(組数)=0 THEN 0 ELSE SUM(純売上)/SUM(組数) END) AS 組単価,SUM(客数) AS 客数, "
		xStr = xStr & "(CASE WHEN SUM(CASE WHEN 純売上 = 0 THEN 0 ELSE 客数 END)=0 THEN 0 ELSE SUM(純売上)/SUM(CASE WHEN 純売上 = 0 THEN 0 ELSE 客数 END) END) AS 客単価,(CASE WHEN SUM(CASE WHEN 客数 = 0 THEN 0 ELSE 席数 END)=0 THEN 0 ELSE SUM(客数)/SUM(CASE WHEN 客数 = 0 THEN 0 ELSE 席数 END) END) AS 回転率, "
		xStr = xStr & "(CASE WHEN SUM(CASE WHEN 純売上 = 0 THEN 0 ELSE 席数 END) = 0 THEN 0 ELSE SUM(純売上) / SUM(CASE WHEN 純売上 = 0 THEN 0 ELSE 席数 END) END) AS 席単価, "
'		xStr = xStr & "(CASE WHEN SUM(坪数) = 0 THEN 0 ELSE SUM(純売上) / SUM(坪数) END) AS 坪単価, "	'←坪単価も席単価と同じ計算方法に変更(売上がある店舗のみの坪数で割る) chg Rev 11.2.14
		xStr = xStr & "(CASE WHEN SUM(CASE WHEN 純売上 = 0 THEN 0 ELSE 坪数 END) = 0 THEN 0 ELSE SUM(純売上) / SUM(CASE WHEN 純売上 = 0 THEN 0 ELSE 坪数 END) END) AS 坪単価, "
		xStr = xStr & "SUM(実労働時間) AS 実労働時間, "
		xStr = xStr & "(CASE WHEN SUM(実労働時間) = 0 THEN 0 ELSE SUM(純売上)/SUM(実労働時間) END) AS 人時売上高, "
		xStr = xStr & "(CASE WHEN SUM(実労働時間) = 0 THEN 0 ELSE SUM(客数)/SUM(実労働時間) END) AS 人時接客数, "
		xStr = xStr & "SUM(純売上累計) AS 純売上累計, "
		xStr = xStr & "SUM(組数累計) AS 組数累計, "
		xStr = xStr & "(CASE WHEN SUM(組数累計) = 0 THEN 0 ELSE SUM(純売上累計) / SUM(組数累計) END) AS 組単価累計, "
		xStr = xStr & "SUM(客数累計) AS 客数累計, "
		xStr = xStr & "(CASE WHEN SUM(客数累計) = 0 THEN 0 ELSE SUM(純売上累計) / SUM(客数累計) END) AS 客単価累計, "
		xStr = xStr & "SUM(実労働時間累計) AS 実労働時間累計, "
		xStr = xStr & "(CASE WHEN SUM(実労働時間累計) = 0 THEN 0 ELSE SUM(純売上累計) / SUM(実労働時間累計) END) AS 人時売上高累計, "
		xStr = xStr & "(CASE WHEN SUM(実労働時間累計) = 0 THEN 0 ELSE SUM(客数累計) / SUM(実労働時間累計) END) AS 人時接客数累計, "

		xStr = xStr & "対象日 "
		
		xStr = xStr & "FROM SVA_店舗稼動状況表 "
		xStr = xStr & "LEFT JOIN M_店舗 "
		xStr = xStr & "ON SVA_店舗稼動状況表.企業CD = M_店舗.企業CD "
		xStr = xStr & "AND SVA_店舗稼動状況表.店舗CD = M_店舗.店舗CD "
		xStr = xStr & "WHERE SESSIONID = '" & apstrSessionID & "' "
		xStr = xStr & "AND 作成日時 = '" & apstrSystemDate & "' "
		xStr = xStr & "GROUP BY "
''		xStr = xStr &          "企業名称R,"	''del Rev 11.2.14
		xStr = xStr &          "売上日,表示日付,曜日,対象日,企業CDL,企業名称L " 
		'if Request("selKigyoList")="" then
		'	xStr = xStr & ",SVA_店舗稼動状況表.企業CD "
		'end if
		
		xStr = xStr & ") TEMP_店舗稼動状況表 "
		xStr = xStr & "INNER JOIN SVA_店舗稼動状況表 WK  "
		xStr = xStr & "ON    TEMP_店舗稼動状況表.売上日 >= WK.売上日 AND  "
		xStr = xStr & "      TEMP_店舗稼動状況表.SESSIONID = WK.SESSIONID AND  "
		xStr = xStr & "      TEMP_店舗稼動状況表.作成日時 = WK.作成日時  "
		xStr = xStr & "LEFT JOIN M_店舗 ON WK.企業CD = M_店舗.企業CD AND  "
		xStr = xStr & "      WK.店舗CD = M_店舗.店舗CD  "
		xStr = xStr & "GROUP BY  "
		xStr = xStr & "TEMP_店舗稼動状況表.SESSIONID, "
		xStr = xStr & "TEMP_店舗稼動状況表.作成日時, "
'		xStr = xStr & "TEMP_店舗稼動状況表.企業CD, "
		xStr = xStr & "TEMP_店舗稼動状況表.企業CDL, "
		xStr = xStr & "TEMP_店舗稼動状況表.企業名称L, "
		xStr = xStr & "TEMP_店舗稼動状況表.店舗CD, "
		xStr = xStr & "TEMP_店舗稼動状況表.店舗名称, "
''		xStr = xStr & "TEMP_店舗稼動状況表.企業名称R, "	''del Rev 11.2.14
		xStr = xStr & "TEMP_店舗稼動状況表.売上日, "
		xStr = xStr & "TEMP_店舗稼動状況表.表示日付, "
		xStr = xStr & "TEMP_店舗稼動状況表.曜日, "
		xStr = xStr & "TEMP_店舗稼動状況表.天候, "
		xStr = xStr & "TEMP_店舗稼動状況表.純売上, "
		xStr = xStr & "TEMP_店舗稼動状況表.組数, "
		xStr = xStr & "TEMP_店舗稼動状況表.組単価, "
		xStr = xStr & "TEMP_店舗稼動状況表.客数, "
		xStr = xStr & "TEMP_店舗稼動状況表.客単価, "
		xStr = xStr & "TEMP_店舗稼動状況表.回転率, "
		xStr = xStr & "TEMP_店舗稼動状況表.席単価, "
		xStr = xStr & "TEMP_店舗稼動状況表.坪単価, "
		xStr = xStr & "TEMP_店舗稼動状況表.実労働時間, "
		xStr = xStr & "TEMP_店舗稼動状況表.人時売上高, "
		xStr = xStr & "TEMP_店舗稼動状況表.人時接客数, "
		xStr = xStr & "TEMP_店舗稼動状況表.純売上累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.組数累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.組単価累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.客数累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.客単価累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.実労働時間累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.人時売上高累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.人時接客数累計, "
		xStr = xStr & "TEMP_店舗稼動状況表.対象日 "

		if cfExecSql(xStr) = false then 
			call csOutputLogTxt(err.number, "afSumDataInsert(3)(crw.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			call asErrorHTML(SQL_NG)
			exit function
		end if
		
		'総合計データ(回転率・席単価・坪単価)登録
		
			
	end if
	
	'正常終了
	afSumDataInsert = True

end function
%>