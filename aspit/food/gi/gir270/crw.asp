<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 帳票プレビュー表示
'*  備考        :
'*  更新履歴    : 2007/10/10 Rev 7.10.10 新規作成  by 田村
'*              : 2008/06/10 Rev 8.6.10 離反・脱退数の取得方法を変更 by 安倍
'*              : Rev 12.12.6 レイアウト改修（チラシ配布実績　追加） by 高木
'*              : Rev 14.7.16 売上が＜＞０で顧客が０の場合に出力されないバグ修正 by 山村
'*              : Rev 16.11.9 No.16_067 当年実績が無い地域の前年実績も表示されるよう対応 by 森川
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************

Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//プレビュー実行後のコマンド画面の変更処理(検索データ有り) → プレビューボタン使用可能
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

-->
</script>
<%

Dim agstrSessionID		'ｾｯｼｮﾝID
Dim agstrUserID			'ﾕｰｻﾞｰID
Dim agintTenpoKbn		'店舗区分（0:店舗 1:本部 2:配送部門）
Dim agstrDateTime		'作成日時
Dim aglngJiKigyoCd		'ﾛｸﾞｲﾝ企業CD
Dim agstrJiKigyoNm		'ﾛｸﾞｲﾝ企業略称
Dim aglngTenpoCd		'ﾛｸﾞｲﾝ店舗CD
Dim agstrPrcID			'GIR270;通常 GIR271;FCｼﾞｰ GIR272;FCｻﾞｰ GIR273;SVR
Dim agselKigyoCd		'企業セレクトボックス値
Dim agselTenpoCd		'店舗セレクトボックス値
Dim agAllTenpoCd		'対象店舗（カンマ編集値）
Dim agstrUriZeiKbn		'総売上/純売上 税抜/税込
Dim agstrFromDate		'開始日（yyyy/mm/dd）
Dim agstrToDate			'終了日（yyyy/mm/dd）
Dim xKigyoCd
Dim xIdxKigyo			'企業毎ループ用Idx
Dim xTenpoCd
Dim xKigyoCdTbl
Dim agstrTaisyoKikan	'対象期間
Dim xKigyoTenpoCdTbl	'GIR273(SV用) 選択した企業CD+店舗CD
Dim JikigyoFlg			'GIR272,273時使用　0:自企業以外 1:自企業の場合(ﾛｸﾞｲﾝ企業名称)	


'プログレスバー
Dim agProgcnt
Dim agProgval

	call Main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'*            : 2009/06/08 Rev 9.6.8 FCｼﾞｰｻﾞｰで企業[選択なし]時､全店舗表示するのに伴う修正 by 大庭
'*			  : Rev 12.12.6 ﾊﾞｸﾞ修正(店舗未選択時の実行エラー対応) by 高木
'************************************************************************
	Dim xOldKigyoCd

	'セッションチェック
	if not cfSessionChk then exit sub

	agstrSessionID = session.SessionID			'ｾｯｼｮﾝID
	agstrUserID	   = Session("LogonID")			'ﾕｰｻﾞｰID
	agintTenpoKbn  = Request("hidTenpoKbn")     '店舗区分
	agstrDateTime  = cfSetDatetime			    '現在日時
	agstrPrcID     = Session("PROCID")			'GIR270;通常 GIR271;FCｼﾞｰ GIR272;FCｻﾞｰ GIR273;SVR
	aglngJiKigyoCd = Session("wk_ComCD")		'ログイン企業CD
	agstrJiKigyoNm = request("hidJiKigyoNm")	'ログイン企業略称
	aglngTenpoCd  =  Session("wk_BrcCD")		'ログイン店舗CD
	
	call csSetPGSTATUS_H()
	apcntStatus = 20
	
	'データベース接続
	if not cfConnectDatabase then
		exit sub
	end if

	' 操作監視履歴に開始を記録
	if PG_KANSHI = "ON" then
		call cfSrchWriteLog(false, agstrDateTime)
	end If
	
	call csSetPGSTATUS_Bar(2)
	
	select case agstrPrcID
	case "GIR270"
		xKigyoCd=Request("hidKigyoCd")
		if (InStr(Request("selTenpo"), "NOSELECT") > 0 OR Request("selTenpo") = "") then 
			'店舗[選択なし]→店舗絞込みなし
			xTenpoCd=-99
		else
			xTenpoCd=Request("selTenpo")
		end if
		
		'ﾜｰｸ挿入
		if not (afInsWork()) then exit sub

	case "GIR271","GIR272","GIR273"

		if (InStr(Request("selTenpo"), "NOSELECT") > 0 OR Request("selTenpo") = "") then 
			'店舗[選択なし]→DBより対象店舗取得
			if not(afGetTaisyoTenpo()) then exit sub

		else
			'店舗選択時、選択店舗を取得
			xKigyoTenpoCdTbl = Split(Request("selTenpo"),", ")
		end if
		
		xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(0),8)))
		xKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(0),8))				)
		xTenpoCd=Cint(right(xKigyoTenpoCdTbl(0),4))
	
		for xIdxKigyo=0 to Ubound(xKigyoTenpoCdTbl)
			if xOldKigyoCd<>Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8))) then
				'=====企業ブレイク時=====
				
				'ﾜｰｸ挿入
				if not (afInsWork()) then exit sub
				
				xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
				xKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))		
				xTenpoCd=Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
			else
				xKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
				xTenpoCd=xTenpoCd & "," & Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
			end if	
		next
		'=====最終企業=====
		
		'ﾜｰｸ挿入
		if not (afInsWork()) then exit sub		
		
	end select


'	select case agstrPrcID
'	case "GIR270"
'		xKigyoCdTbl = Split(Request("hidKigyoCd"),", ") 
'	case "GIR271","GIR272"
'		if InStr(Request("selKigyo"), "NOSELECT") > 0 then	'選択無しを選択時 対象の全企業を抽出
'		'if Request("selKigyo") = "NOSELECT" then
'			xKigyoCdTbl =Split(request("hidAllKigyoCd"),", ") 
'		else
'			xKigyoCdTbl = Split(Request("selKigyo"),", ") 
'		end if
'	case "GIR273"
'		if InStr(Request("selTenpo"), "NOSELECT") > 0 then '選択無しを選択時 対象の全企業を抽出
'			xKigyoTenpoCdTbl = Split(Request("hidAllTenpoCd"),", ")
'		else
'			xKigyoTenpoCdTbl = Split(Request("selTenpo"),", ")
'		end if
'	end select
'	
'	'１企業ずづ処理実行
'	if agstrPrcID<>"GIR273" then
'		for xIdxKigyo = 0 to Ubound(xKigyoCdTbl)
'			xKigyoCd = xKigyoCdTbl(xIdxKigyo)
'			if agstrPrcID="GIR272" then		'GIR272(FCｻﾞｰ)時、自企業以外の店舗名称に"(ﾛｸﾞｲﾝ企業略称)"を入れるためのﾌﾗｸﾞ
'				if Clng(xKigyoCd)<>Clng(request("hidKigyoCd")) then
'					JikigyoFlg = 0
'				else
'					JikigyoFlg = 1
'				end if	
'			end if
'			if not (afTaisyoKikan()) then		'対象期間取得
'				exit sub
'			end if
'			if not (afInsWork()) then			'ﾜｰｸ挿入
'				exit sub
'			end if
'		next
'	else			'GIR273 SV時
'		for xIdxKigyo=0 to Ubound(xKigyoTenpoCdTbl)
'			JikigyoFlg = 0
'			if xIdxKigyo=0 then
'				xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
'				xKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8))				)
'				xTenpoCd=Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
'			else
'				if xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8))) then
'					xKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
'					xTenpoCd=xTenpoCd & "," & Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
'				else
'					if xKigyoCd<>Clng(request("hidKigyoCd")) then
'						JikigyoFlg = 1
'					end if
'					if not (afTaisyoKikan()) then		'対象期間取得
'						exit sub
'					end if
'					if not (afInsWork()) then			'ﾜｰｸ挿入
'						exit sub
'					end if
'					xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
'					xKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))		
'					xTenpoCd=Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
'				end if
'			end if			
'		next
'		if xKigyoCd<>Clng(request("hidKigyoCd")) then
'			JikigyoFlg = 1
'		end if
'		if not (afTaisyoKikan()) then		'対象期間取得
'			exit sub
'		end if
'		if not (afInsWork()) then			'ﾜｰｸ挿入
'			exit sub
'		end if	
'	end if
'	
'	'１企業ずづ処理実行
'	if agstrPrcID<>"GIR273" then
'		for xIdxKigyo = 0 to Ubound(xKigyoCdTbl)
'			xKigyoCd = xKigyoCdTbl(xIdxKigyo)
'			if agstrPrcID="GIR272" then		'GIR272(FCｻﾞｰ)時、自企業以外の店舗名称に"(ﾛｸﾞｲﾝ企業略称)"を入れるためのﾌﾗｸﾞ
'				if Clng(xKigyoCd)<>Clng(request("hidKigyoCd")) then
'					JikigyoFlg = 0
'				else
'					JikigyoFlg = 1
'				end if	
'			end if
'			if not (afTaisyoKikan()) then		'対象期間取得
'				exit sub
'			end if
'			if not (afInsWork()) then			'ﾜｰｸ挿入
'				exit sub
'			end if
'		next
'	else			'GIR273 SV時
'		for xIdxKigyo=0 to Ubound(xKigyoTenpoCdTbl)
'			JikigyoFlg = 0
'			if xIdxKigyo=0 then
'				xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
'				xKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8))				)
'				xTenpoCd=Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
'			else
'				if xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8))) then
'					xKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
'					xTenpoCd=xTenpoCd & "," & Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
'				else
'					if xKigyoCd<>Clng(request("hidKigyoCd")) then
'						JikigyoFlg = 1
'					end if
'					if not (afTaisyoKikan()) then		'対象期間取得
'						exit sub
'					end if
'					if not (afInsWork()) then			'ﾜｰｸ挿入
'						exit sub
'					end if
'					xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
'					xKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))		
'					xTenpoCd=Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
'				end if
'			end if			
'		next
'		if xKigyoCd<>Clng(request("hidKigyoCd")) then
'			JikigyoFlg = 1
'		end if
'		if not (afTaisyoKikan()) then		'対象期間取得
'			exit sub
'		end if
'		if not (afInsWork()) then			'ﾜｰｸ挿入
'			exit sub
'		end if	
'	end if

	if PG_KANSHI = "ON" Then
		' 操作監視履歴意終了を出力
		call cfSrchWriteEndLog(false, agstrDateTime)
	end If
	
	'WK更新処理
	If (afUpdateWkData = False) Then
		Exit Sub
	End If
			
	'レポート表示	
	call afReportHTML

end sub
%>
<%
function afTaisyoKikan()
'************************************************************************
'*  関数名　　: afTaisyoKikan
'*  機能概要　: 対象期間取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'************************************************************************
Dim xSql
Dim apstrGetudo_S
Dim apstrGetudo_E
Dim xintTemp
Dim xstrTemp()
Dim apstrDummy	'ダミー

	afTaisyoKikan=false
	
	'決算日・月度ﾌﾗｸﾞ取得
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ,決算月 ,年度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & xKigyoCd
	select case cfMkArraySearchData(xSql,xintTemp,xstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afTaisyoKikan(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gir270")
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asMsgHTML("マスタ関連に必要なデータが存在しませんでした","")
		exit function
	end select
	
	' ラジオボタン値より 対象期間検索条件　を取得
	
	select case request("rdoSearch")
		case 0		'年度
			call csChangeNendo(request("selYear_S"),xstrTemp(2,0),xstrTemp(0,0),xstrTemp(3,0),xstrTemp(1,0),agstrFromDate,apstrDummy)
			call csChangeNendo(request("selYear_E"),xstrTemp(2,0),xstrTemp(0,0),xstrTemp(3,0),xstrTemp(1,0),apstrDummy,agstrToDate)
			agstrTaisyoKikan = request("selYear_S") & "年度 ～ " & request("selYear_E") & "年度 (" & agstrFromDate & " ～ " & agstrToDate & ")"
		case 1		'月度
			apstrGetudo_S=request("selYear_S") & "/" & right("0" & request("selMonth_S"),2)
			call csChangeGetudo(apstrGetudo_S,xstrTemp(2,0),xstrTemp(0,0),xstrTemp(3,0),xstrTemp(1,0),agstrFromDate,apstrDummy)
			apstrGetudo_E=request("selYear_E") & "/" & right("0" & request("selMonth_E"),2)
			call csChangeGetudo(apstrGetudo_E,xstrTemp(2,0),xstrTemp(0,0),xstrTemp(3,0),xstrTemp(1,0),apstrDummy,agstrToDate)
			agstrTaisyoKikan = request("selYear_S") & "年" & right("0" & request("selMonth_S"),2) & "月度 ～ " & request("selYear_E") & "年" & right("0" & request("selMonth_E"),2) & "月度 (" & agstrFromDate & " ～ " & agstrToDate & ")"
		case 2		'日指定
			agstrFromDate = request("selYear_S") & "/" & right("0" & request("selMonth_S"),2) & "/" & right("0" & request("selDay_S"),2)
			agstrToDate = request("selYear_E") & "/" & right("0" & request("selMonth_E"),2) & "/" & right("0" & request("selDay_E"),2)
			agstrTaisyoKikan = agstrFromDate & " ～ " & agstrToDate
	end select
	
	afTaisyoKikan=true
	
end function
%>
<%
function afInsWork()
'************************************************************************
'*  関数名　　: afInsWork
'*  機能概要　: ワーク挿入
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'*  更新履歴　: 2008/05/22 Rec 8.5.22 顧客構成比,注文率,ﾘﾋﾟｰﾄ率のﾊﾞｸﾞ修正 by 大庭
'*            : 2009/06/08 Rev 9.6.8 FCｼﾞｰｻﾞｰで企業[選択なし]時､全店舗表示するのに伴う修正 by 大庭
'*			  : Rev 12.12.6 レイアウト改修（チラシ配布実績　追加） by 高木
'*			  : Rev 13.2.18 顧客ﾃﾞｰﾀ無しでもﾁﾗｼ配布実績表示されるよう改修 by tamura
'*			  : Rev 16.11.9 No.16_067 当年実績が無い地域の前年実績も表示されるよう対応 by 森川
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xFCKigyoCd	'FC企業CD
	Dim xNewPageKey '改頁Key
	Dim xCnt        '処理件数
	Dim apstrRihanTo
	Dim apstrRihanFrom
	
	afInsWork = false
	
	on error resume next
	
'	'対象店舗CD取得
'	select case agstrPrcID
'	case "GIR270"
'		if InStr(Request("selTenpo"), "NOSELECT") > 0 then		'選択無しを選択時 対象の全店舗を抽出
'	'	if Request("selTenpo") = "NOSELECT" then
'			xTenpoCd = Request("hidAllTenpoCd")
'		else
'			xTenpoCd = Request("selTenpo")
'		end if
'		if xTenpoCd = "" then						'店舗にてログイン時、自店舗のみで抽出
'			xTenpoCd = Session("wk_BrcCD")
'		end if 
'	case "GIR271","GIR272"
'		xTenpoCd = Request("selTenpo")
'		if InStr(xTenpoCd, "NOSELECT") > 0 then
'	'	if xTenpoCd = "NOSELECT" then
'			if not(afGetTaisyoTenpo()) then				'企業毎の対象店舗を抽出
'				exit function
'			end if	
'			xTenpoCd = agAllTenpoCd
'		end if		
'	case "GIR273"
'	end select
	
		if xKigyoCd=0 then 
			xKigyoCd=request("hidKigyoCd")
		end if
	
		'対象期間取得
		if not (afTaisyoKikan()) then exit function

		apstrRihanTo=dateadd("yyyy",-2,agstrToDate)			'２年前ちょうどは脱落数になる処理
		apstrRihanTo=dateadd("d",+1,apstrRihanTo)			'BETWEENでみているので、+1日
		apstrRihanFrom=dateadd("m",-6,agstrToDate)	
	
		call csSetPGSTATUS_Bar(1)
	
		xSql = "INSERT INTO SVI_地域別売上 ("
		xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名称L]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名称]"
        'xSql = xSql & " ,[FC企業CD],[FC企業名称] "
		xSql = xSql & ",[ｴﾘｱCD]"
        xSql = xSql & ",[ｴﾘｱ名称]"
        xSql = xSql & ",[地域CD]"
        xSql = xSql & ",[地域名称]"
        xSql = xSql & ",[前年売上金額]"
        xSql = xSql & ",[前年件数]"
        xSql = xSql & ",[前年単価] "
		xSql = xSql & ",[当年売上金額]"
        xSql = xSql & ",[当年構成比]"
        xSql = xSql & ",[売上金額前年比]"
        xSql = xSql & ",[当年件数]"
        xSql = xSql & ",[件数前年比]"
        xSql = xSql & ",[当年単価]"
        xSql = xSql & ",[単価前年比]"
		xSql = xSql & ",[顧客数]"
        xSql = xSql & ",[顧客構成比]"
        xSql = xSql & ",[新規数]"
        xSql = xSql & ",[離反数]"
        xSql = xSql & ",[脱落数]"
        xSql = xSql & ",[注文率]"
        xSql = xSql & ",[ﾘﾋﾟｰﾄ率]"
        xSql = xSql & ",[世帯数]"
        xSql = xSql & ",[顧客率]"
		xSql = xSql & ",[対象期間]"
        xSql = xSql & ",[店舗顧客数]"
        xSql = xSql & ",[店舗売上金額合計]"
        xSql = xSql & ",[ﾘﾋﾟｰﾄ数]"
        xSql = xSql & ",[地域顧客数]"
        xSql = xSql & ",[前年ﾁﾗｼ配布部数]"
        xSql = xSql & ",[当年ﾁﾗｼ配布部数]"
        xSql = xSql & ") "

		xSql = xSql & " SELECT " & agstrSessionID
		xSql = xSql & " ,'" & agstrDateTime & "' "
		xSql = xSql & " , " & xKigyoCd
		xSql = xSql & " ,M_企業.企業略称 "
		xSql = xSql & " ,M_店舗住所.店舗CD "
		if agstrPrcID="GIR273" and clng(xKigyoCd)<>clng(request("hidKigyoCd")) then
			xSql = xSql & " ,M_店舗.店舗名称 + '(" & agstrJiKigyoNm & ")'"
		else			
			xSql = xSql & " ,M_店舗.店舗名称 "
		end if
'		xSql = xSql & " ," & aglngJiKigyoCd & " AS FC企業CD "
'		xSql = xSql & " ,'" & agstrJiKigyoNm & "' AS FC企業略称 "
		xSql = xSql & " ,M_店舗住所.ｴﾘｱCD "
		xSql = xSql & " ,M_店舗住所.ｴﾘｱ名称 "
		xSql = xSql & " ,M_店舗住所.地域CD "
		xSql = xSql & " ,M_店舗住所.地域名称 "
		xSql = xSql & " ,ISNULL(前年_A_宅配売上伝票HF.前年合計金額,0)AS 前年合計金額 "
		xSql = xSql & " ,ISNULL(前年_A_宅配売上伝票HF.前年件数,0)AS 前年件数 "
		xSql = xSql & " ,(CASE WHEN ISNULL(前年_A_宅配売上伝票HF.前年件数,0)<>0 THEN ISNULL(前年_A_宅配売上伝票HF.前年合計金額,0)/前年_A_宅配売上伝票HF.前年件数 ELSE 0 END)AS 前年単価 "
		xSql = xSql & " ,ISNULL(当年_A_宅配売上伝票HF.当年合計金額,0)AS 当年合計金額 "
		xSql = xSql & " ,(CASE WHEN WM_店舗全体.全店舗売上金額<>0 THEN  ISNULL(当年_A_宅配売上伝票HF.当年合計金額,0)/WM_店舗全体.全店舗売上金額 ELSE 0 END) AS 当年構成比 "
		xSql = xSql & " ,(CASE WHEN ISNULL(前年_A_宅配売上伝票HF.前年合計金額,0)<>0 THEN ISNULL(当年_A_宅配売上伝票HF.当年合計金額,0)/前年_A_宅配売上伝票HF.前年合計金額 ELSE 0 END)AS 売上金額前年比 "
		xSql = xSql & " ,ISNULL(当年_A_宅配売上伝票HF.当年件数,0)AS 当年件数 "
		xSql = xSql & " ,(CASE WHEN ISNULL(前年_A_宅配売上伝票HF.前年件数,0)<>0 THEN convert(money,ISNULL(当年_A_宅配売上伝票HF.当年件数,0))/convert(money,前年_A_宅配売上伝票HF.前年件数) ELSE 0 END)AS 件数前年比 "
		xSql = xSql & " ,(CASE WHEN ISNULL(当年_A_宅配売上伝票HF.当年件数,0)<>0 THEN  ISNULL(当年_A_宅配売上伝票HF.当年合計金額,0)/当年_A_宅配売上伝票HF.当年件数 ELSE 0 END)  AS 当年単価 "
		xSql = xSql & " ,(CASE WHEN (CASE WHEN ISNULL(前年_A_宅配売上伝票HF.前年件数,0)<>0 THEN ISNULL(前年_A_宅配売上伝票HF.前年合計金額,0)/前年_A_宅配売上伝票HF.前年件数 ELSE 0 END)<>0 THEN "
		xSql = xSql & " 	(CASE WHEN ISNULL(当年_A_宅配売上伝票HF.当年件数,0)<>0 THEN  ISNULL(当年_A_宅配売上伝票HF.当年合計金額,0)/当年_A_宅配売上伝票HF.当年件数 ELSE 0 END) "
		xSql = xSql & " 	/(CASE WHEN ISNULL(前年_A_宅配売上伝票HF.前年件数,0)<>0 THEN ISNULL(前年_A_宅配売上伝票HF.前年合計金額,0)/前年_A_宅配売上伝票HF.前年件数 ELSE 0 END) ELSE 0 END) AS 単価前年比 "
		xSql = xSql & " ,ISNULL(当年_A_宅配売上伝票HF.当年顧客数,0)AS 当年顧客数 "
		xSql = xSql & " ,(CASE WHEN ISNULL(WM_店舗全体.店舗顧客数,0)<>0 THEN (convert(money,ISNULL(当年_A_宅配売上伝票HF.当年顧客数,0))/convert(money,ISNULL(WM_店舗全体.店舗顧客数,0))) ELSE 0 END) AS 顧客構成比 "
		xSql = xSql & " ,ISNULL(WM_新規数.新規数,0)AS 新規数 "
		xSql = xSql & " ,ISNULL(W_離反数.離反数,0) AS 離反数 "
		xSql = xSql & " ,ISNULL(W_脱落数.脱落数,0) AS 脱落数 "
		'■■■modify_s Rev 13.2.18 by tamura ■■■
		'xSql = xSql & " ,(convert(money,ISNULL(A_宅配売上伝票HF.当年顧客数,0))/convert(money,COUNT(I_顧客.顧客CD))) AS 注文率 "
		
		xSql = xSql & " ,(case when COUNT(I_顧客.顧客CD) = 0 then 0 else convert(money,ISNULL(当年_A_宅配売上伝票HF.当年顧客数,0))/convert(money,COUNT(I_顧客.顧客CD)) end) AS 注文率 "
		'■■■modify_e Rev 13.2.18 by tamura ■■■
		xSql = xSql & " ,(CASE WHEN ISNULL(当年_A_宅配売上伝票HF.当年顧客数,0)<>0 THEN (convert(money,ISNULL(W_ﾘﾋﾟｰﾄ数.ﾘﾋﾟｰﾄ数,0))/convert(money,ISNULL(当年_A_宅配売上伝票HF.当年顧客数,0))) ELSE 0 END) AS ﾘﾋﾟｰﾄ率 "
		xSql = xSql & " ,ISNULL(M_店舗住所.世帯数,0)AS 世帯数 "
		xSql = xSql & " ,(CASE WHEN ISNULL(M_店舗住所.世帯数,0)<>0 THEN ISNULL(当年_A_宅配売上伝票HF.当年顧客数,0)/ISNULL(M_店舗住所.世帯数,0) ELSE 0 END)AS 顧客率 "
		xSql = xSql & " ,'" & agstrTaisyoKikan & "' "
		xSql = xSql & " ,ISNULL(WM_店舗全体.店舗顧客数,0)AS 店舗顧客数 "
		xSql = xSql & " ,ISNULL(WM_店舗全体.全店舗売上金額,0)AS 店舗売上金額合計 "
		xSql = xSql & " ,ISNULL(W_ﾘﾋﾟｰﾄ数.ﾘﾋﾟｰﾄ数,0)AS ﾘﾋﾟｰﾄ数 "
		xSql = xSql & " ,COUNT(I_顧客.顧客CD) AS 地域顧客数 "
		xSql = xSql & " ,ISNULL(WK_前年ﾁﾗｼ配布実績.前年配布部数, 0) 前年ﾁﾗｼ配布部数"
		xSql = xSql & " ,ISNULL(WK_当年ﾁﾗｼ配布実績.当年配布部数, 0) 当年ﾁﾗｼ配布部数"
		xSql = xSql & " FROM "
		'元となるデータ M_店舗住所<始>'
		'■■■modify_s Rev 13.2.18 by tamura ■■■
'		xSql = xSql & " (SELECT I_顧客.企業CD,I_顧客.店舗CD,M_店舗住所.ｴﾘｱCD,M_ｴﾘｱ.ｴﾘｱ名称,I_顧客.地域CD "
'		xSql = xSql & " ,M_店舗住所.地域名称,M_店舗住所.世帯数 "
'		xSql = xSql & " FROM I_顧客 "
'		xSql = xSql & " INNER JOIN M_店舗住所 "
'		xSql = xSql & " ON I_顧客.企業CD=M_店舗住所.企業CD "
'		xSql = xSql & " AND I_顧客.店舗CD=M_店舗住所.店舗CD "
'		xSql = xSql & " AND I_顧客.地域CD=M_店舗住所.地域CD "
'		xSql = xSql & " INNER JOIN M_ｴﾘｱ "
'		xSql = xSql & " ON I_顧客.企業CD = M_ｴﾘｱ.企業CD "
'		xSql = xSql & " AND I_顧客.店舗CD = M_ｴﾘｱ.店舗CD "
'		xSql = xSql & " AND M_店舗住所.ｴﾘｱCD = M_ｴﾘｱ.ｴﾘｱCD "
'		xSql = xSql & " WHERE I_顧客.企業CD=" & xKigyoCd
'		if xTenpoCd <> -99 then
'			xSql = xSql & " AND I_顧客.店舗CD IN ( " & xTenpoCd & ") "
'		end if 
'		xSql = xSql & " GROUP BY I_顧客.企業CD,I_顧客.店舗CD,M_店舗住所.ｴﾘｱCD,M_ｴﾘｱ.ｴﾘｱ名称,I_顧客.地域CD,M_店舗住所.地域名称,M_店舗住所.世帯数 "

		xSql = xSql & " (SELECT"
        xSql = xSql & "     M_店舗住所.企業CD"
        xSql = xSql & "    ,M_店舗住所.店舗CD"
        xSql = xSql & "    ,M_店舗住所.ｴﾘｱCD"
        xSql = xSql & "    ,M_ｴﾘｱ.ｴﾘｱ名称"
        xSql = xSql & "    ,M_店舗住所.地域CD"
		xSql = xSql & "    ,M_店舗住所.地域名称"
        xSql = xSql & "    ,M_店舗住所.世帯数"
        xSql = xSql & "    ,(CASE WHEN I_顧客.企業CD IS NULL THEN 0 ELSE 1 END) AS 顧客ﾃﾞｰﾀ有無 "
		xSql = xSql & "  FROM M_店舗住所 "
		xSql = xSql & "  LEFT JOIN I_顧客 "
		xSql = xSql & "    ON I_顧客.企業CD=M_店舗住所.企業CD "
		xSql = xSql & "   AND I_顧客.店舗CD=M_店舗住所.店舗CD "
		xSql = xSql & "   AND I_顧客.地域CD=M_店舗住所.地域CD "
		xSql = xSql & "  INNER JOIN M_ｴﾘｱ "
		xSql = xSql & "    ON M_店舗住所.企業CD = M_ｴﾘｱ.企業CD "
		xSql = xSql & "   AND M_店舗住所.店舗CD = M_ｴﾘｱ.店舗CD "
		xSql = xSql & "   AND M_店舗住所.ｴﾘｱCD = M_ｴﾘｱ.ｴﾘｱCD "
		xSql = xSql & "  WHERE M_店舗住所.企業CD=" & xKigyoCd
		if xTenpoCd <> -99 then
			xSql = xSql & " AND M_店舗住所.店舗CD IN ( " & xTenpoCd & ") "
		end if 
		xSql = xSql & " GROUP BY"
        xSql = xSql & "     M_店舗住所.企業CD"
        xSql = xSql & "    ,M_店舗住所.店舗CD"
        xSql = xSql & "    ,M_店舗住所.ｴﾘｱCD"
        xSql = xSql & "    ,M_ｴﾘｱ.ｴﾘｱ名称"
        xSql = xSql & "    ,M_店舗住所.地域CD"
        xSql = xSql & "    ,M_店舗住所.地域名称"
        xSql = xSql & "    ,M_店舗住所.世帯数"
		xSql = xSql & "    ,(CASE WHEN I_顧客.企業CD IS NULL THEN 0 ELSE 1 END)"
		'■■■modify_e Rev 13.2.18 by tamura ■■■
		xSql = xSql & " )AS M_店舗住所 "
	'店舗住所<終>
		xSql = xSql & " LEFT JOIN M_企業 "
		xSql = xSql & " ON M_企業.企業CD=M_店舗住所.企業CD "
		xSql = xSql & " LEFT JOIN M_店舗 "
		xSql = xSql & " ON M_店舗.企業CD=M_店舗住所.企業CD "
		xSql = xSql & " AND M_店舗.店舗CD=M_店舗住所.店舗CD "
	'<始>A_宅配売上伝票HF(当年データ)
		xSql = xSql & " LEFT JOIN  "
		xSql = xSql & "     (SELECT"
        xSql = xSql & "         企業CD "
		xSql = xSql & "        ,店舗CD "
		xSql = xSql & "        ,地域CD "
		xSql = xSql & "        ,COUNT(売上伝票番号)AS 当年件数 "
		xSql = xSql & "        ,COUNT(DISTINCT(顧客CD))AS 当年顧客数 "
		xSql = xSql & "        ,SUM(合計金額)AS 当年合計金額  "
		xSql = xSql & "      FROM A_宅配売上伝票HF "
		xSql = xSql & "      WHERE A_宅配売上伝票HF.企業CD=" & xKigyoCd 
        xSql = xSql & "        AND A_宅配売上伝票HF.取消ﾌﾗｸﾞ=0"
		if xTenpoCd <> -99 then
			xSql = xSql & "  AND A_宅配売上伝票HF.店舗CD IN ( " & xTenpoCd & ") "
		end if
		xSql = xSql & "        AND A_宅配売上伝票HF.売上日 BETWEEN '" & agstrFromDate &"' AND '" & agstrToDate & "'"
		xSql = xSql & "      GROUP BY"
        xSql = xSql & "         企業CD"
        xSql = xSql & "        ,店舗CD"
        xSql = xSql & "        ,地域CD"
		xSql = xSql & "     )AS 当年_A_宅配売上伝票HF "
        xSql = xSql & "   ON 当年_A_宅配売上伝票HF.企業CD = M_店舗住所.企業CD "
		xSql = xSql & "  AND 当年_A_宅配売上伝票HF.店舗CD = M_店舗住所.店舗CD "
		xSql = xSql & "  AND 当年_A_宅配売上伝票HF.地域CD = M_店舗住所.地域CD "
    '<始>A_宅配売上伝票HF(前年データ)
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "     (SELECT"
        xSql = xSql & "         企業CD "
		xSql = xSql & "        ,店舗CD "
		xSql = xSql & "        ,地域CD "
		xSql = xSql & "        ,COUNT(売上伝票番号)AS 前年件数 "
		xSql = xSql & "        ,COUNT(DISTINCT(顧客CD))AS 前年顧客数 "
		xSql = xSql & "        ,SUM(合計金額)AS 前年合計金額  "
		xSql = xSql & "      FROM A_宅配売上伝票HF "
		xSql = xSql & "      WHERE A_宅配売上伝票HF.企業CD=" & xKigyoCd 
        xSql = xSql & "        AND 取消ﾌﾗｸﾞ=0"
		if xTenpoCd <> -99 then
			xSql = xSql & "  AND A_宅配売上伝票HF.店舗CD IN ( " & xTenpoCd & ")  "
		end if
		xSql = xSql & "        AND A_宅配売上伝票HF.売上日 BETWEEN '" & dateadd("yyyy",-1,agstrFromDate) &"' AND '" & dateadd("yyyy",-1,agstrToDate) & "'"
		xSql = xSql & "      GROUP BY"
        xSql = xSql & "         企業CD"
        xSql = xSql & "        ,店舗CD"
        xSql = xSql & "        ,地域CD "
		xSql = xSql & "    )AS 前年_A_宅配売上伝票HF "
		xSql = xSql & "   ON 前年_A_宅配売上伝票HF.企業CD = M_店舗住所.企業CD "
		xSql = xSql & "  AND 前年_A_宅配売上伝票HF.店舗CD = M_店舗住所.店舗CD "
		xSql = xSql & "  AND 前年_A_宅配売上伝票HF.地域CD = M_店舗住所.地域CD"
        
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "     (SELECT"
        xSql = xSql & "         A_宅配売上伝票HF.企業CD"
        xSql = xSql & "        ,A_宅配売上伝票HF.店舗CD"
        xSql = xSql & "        ,SUM(A_宅配売上伝票HF.合計金額)AS 全店舗売上金額"
        xSql = xSql & "        ,COUNT(DISTINCT(A_宅配売上伝票HF.顧客CD))AS 店舗顧客数 "
		xSql = xSql & "      FROM A_宅配売上伝票HF "
		xSql = xSql & "      WHERE A_宅配売上伝票HF.企業CD=" & xKigyoCd
        xSql = xSql & "      AND 取消ﾌﾗｸﾞ=0"
		if xTenpoCd <> -99 then
			xSql = xSql & "  AND A_宅配売上伝票HF.店舗CD IN ( " & xTenpoCd & ") "
		end if
		xSql = xSql & "      AND A_宅配売上伝票HF.売上日 BETWEEN '" & agstrFromDate &"' AND '" & agstrToDate & "'"
		xSql = xSql & "      GROUP BY"
        xSql = xSql & "         企業CD"
        xSql = xSql & "        ,店舗CD "
		xSql = xSql & " )AS WM_店舗全体 "
		xSql = xSql & " ON M_店舗住所.企業CD = WM_店舗全体.企業CD "
		xSql = xSql & " AND M_店舗住所.店舗CD = WM_店舗全体.店舗CD "
	'新規数部
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "     (SELECT"
        xSql = xSql & "         I_顧客.企業CD"
        xSql = xSql & "        ,I_顧客.店舗CD"
        xSql = xSql & "        ,I_顧客.地域CD"
        xSql = xSql & "        ,COUNT(I_顧客.地域CD)AS 新規数 "
		xSql = xSql & "      FROM I_顧客 "
		xSql = xSql & "      INNER JOIN "
		xSql = xSql & "		    (SELECT"
        xSql = xSql & "             企業CD"
        xSql = xSql & "            ,店舗CD"
        xSql = xSql & "            ,顧客CD"
        xSql = xSql & "          FROM I_顧客履歴 "
		xSql = xSql & "		     WHERE I_顧客履歴.企業CD=" & xKigyoCd
		if xTenpoCd <> -99 then
			xSql = xSql & "		AND I_顧客履歴.店舗CD IN ( " & xTenpoCd & ") "
		end if
		xSql = xSql & "		     AND I_顧客履歴.初回注文日付 BETWEEN '" & agstrFromDate &"' AND '" & agstrToDate & "'"
		xSql = xSql & "	        )WI_顧客履歴 "
		xSql = xSql & "       ON I_顧客.企業CD = WI_顧客履歴.企業CD "
		xSql = xSql & "      AND I_顧客.店舗CD = WI_顧客履歴.店舗CD "
		xSql = xSql & "      AND I_顧客.顧客CD = WI_顧客履歴.顧客CD "
		xSql = xSql & "     WHERE I_顧客.企業CD=" & xKigyoCd
		if xTenpoCd <> -99 then
			xSql = xSql & "  AND I_顧客.店舗CD IN ( " & xTenpoCd & ") "
		end if
		xSql = xSql & "     GROUP BY I_顧客.企業CD,I_顧客.店舗CD,I_顧客.地域CD "
		xSql = xSql & " )AS WM_新規数 "
		xSql = xSql & " ON M_店舗住所.企業CD = WM_新規数.企業CD "
		xSql = xSql & " AND M_店舗住所.店舗CD =WM_新規数.店舗CD "		
		xSql = xSql & " AND M_店舗住所.地域CD = WM_新規数.地域CD "
	'離反数部
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & " (SELECT"
        xSql = xSql & "     M_店舗住所.企業CD"
        xSql = xSql & "    ,M_店舗住所.店舗CD"
        xSql = xSql & "    ,M_店舗住所.地域CD"
        xSql = xSql & "    ,COUNT(M_店舗住所.地域CD)AS 離反数 "
		xSql = xSql & "  FROM M_店舗住所 "
		xSql = xSql & "  INNER JOIN "
'' chg-sta 2008/06/10
''		xSql = xSql & " (SELECT 企業CD,店舗CD,地域CD "
''		xSql = xSql & " FROM A_宅配売上伝票HF  "
''		xSql = xSql & "  WHERE A_宅配売上伝票HF.企業CD=" & xKigyoCd
''		xSql = xSql & "  AND A_宅配売上伝票HF.店舗CD IN ( " & xTenpoCd & ") "
''		xSql = xSql & "  AND 売上日 <= '" & agstrToDate & "' "
''		xSql = xSql & " GROUP BY 企業CD,店舗CD,地域CD,顧客CD "
''		xSql = xSql & " HAVING  MAX(売上日) BETWEEN '" & apstrRihanTo & "' AND '" & apstrRihanFrom & "' "
		xSql = xSql & "     (select"
        xSql = xSql & "         I_顧客履歴.企業CD"
        xSql = xSql & "        ,I_顧客履歴.店舗CD"
        xSql = xSql & "        ,I_顧客.地域CD "
		xSql = xSql & "      from I_顧客履歴"
        xSql = xSql & "      inner join I_顧客"
        xSql = xSql & "        on I_顧客履歴.企業CD = I_顧客.企業CD"
		xSql = xSql & " 	  and I_顧客履歴.店舗CD = I_顧客.店舗CD"
        xSql = xSql & "       and I_顧客履歴.顧客CD = I_顧客.顧客CD "
		xSql = xSql & "      where I_顧客履歴.企業CD = " & xKigyoCd
		if xTenpoCd <> -99 then
			xSql = xSql & "   and I_顧客履歴.店舗CD in (" & xTenpoCd & ") "
		end if
		xSql = xSql & "      and I_顧客履歴.最新注文日付 <= '" & agstrToDate & "' "
		xSql = xSql & "      group by I_顧客履歴.企業CD, I_顧客履歴.店舗CD, I_顧客.地域CD, I_顧客履歴.顧客CD "
		xSql = xSql & "      having max(最新注文日付) between '" & apstrRihanTo & "' and '" & apstrRihanFrom & "' "
'' chg-end 2008/06/10
		xSql = xSql & "     )AS W_離反数 "
		xSql = xSql & "     ON M_店舗住所.企業CD = W_離反数.企業CD "
		xSql = xSql & "    AND M_店舗住所.店舗CD =W_離反数.店舗CD "
		xSql = xSql & "    AND M_店舗住所.地域CD = W_離反数.地域CD "
		xSql = xSql & " GROUP BY"
        xSql = xSql & "     M_店舗住所.企業CD"
        xSql = xSql & "    ,M_店舗住所.店舗CD"
        xSql = xSql & "    ,M_店舗住所.地域CD"
        xSql = xSql & ")AS W_離反数 "
		xSql = xSql & " ON M_店舗住所.企業CD = W_離反数.企業CD "
		xSql = xSql & " AND M_店舗住所.店舗CD =W_離反数.店舗CD "
		xSql = xSql & " AND M_店舗住所.地域CD = W_離反数.地域CD "
	'脱落数部
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & " (SELECT"
        xSql = xSql & "     M_店舗住所.企業CD"
        xSql = xSql & "    ,M_店舗住所.店舗CD"
        xSql = xSql & "    ,M_店舗住所.地域CD"
        xSql = xSql & "    ,COUNT(M_店舗住所.地域CD) AS 脱落数 "
		xSql = xSql & "  FROM M_店舗住所 "
		xSql = xSql & "  INNER JOIN "
'' chg-sta 2008/06/10
''		xSql = xSql & " (SELECT 企業CD,店舗CD,地域CD "		
''		xSql = xSql & " FROM A_宅配売上伝票HF "
''		xSql = xSql & "  WHERE A_宅配売上伝票HF.企業CD=" & xKigyoCd
''		xSql = xSql & "  AND A_宅配売上伝票HF.店舗CD IN ( " & xTenpoCd & ") AND 取消ﾌﾗｸﾞ=0 "
''		xSql = xSql & "  AND 売上日 <= '" & agstrToDate & "' "
''		xSql = xSql & " GROUP BY 企業CD,店舗CD,地域CD,顧客CD "
''		xSql = xSql & " HAVING  MAX(売上日) <= '" & dateadd("yyyy",-2,agstrToDate) & "' "
		xSql = xSql & "     (select"
        xSql = xSql & "         I_顧客履歴.企業CD"
        xSql = xSql & "        ,I_顧客履歴.店舗CD"
        xSql = xSql & "        ,I_顧客.地域CD "
		xSql = xSql & "      from I_顧客履歴"
        xSql = xSql & "      inner join I_顧客"
        xSql = xSql & "        on I_顧客履歴.企業CD = I_顧客.企業CD"
		xSql = xSql & " 	  and I_顧客履歴.店舗CD = I_顧客.店舗CD"
        xSql = xSql & "       and I_顧客履歴.顧客CD = I_顧客.顧客CD "
		xSql = xSql & "      where I_顧客履歴.企業CD = " & xKigyoCd
		if xTenpoCd <> -99 then
			xSql = xSql & "   and I_顧客履歴.店舗CD in (" & xTenpoCd & ") "
		end if
		xSql = xSql & "       and I_顧客履歴.最新注文日付 <= '" & agstrToDate & "' "
		xSql = xSql & "      group by"
        xSql = xSql & "         I_顧客履歴.企業CD"
        xSql = xSql & "        ,I_顧客履歴.店舗CD"
        xSql = xSql & "        ,I_顧客.地域CD"
        xSql = xSql & "        ,I_顧客履歴.顧客CD "
		xSql = xSql & "     having max(最新注文日付) <= '" & dateadd("yyyy", -2, agstrToDate) & "' "
'' chg-end 2008/06/10
		xSql = xSql & "     )AS W_脱落数 "	
		xSql = xSql & "    ON M_店舗住所.企業CD = W_脱落数.企業CD "
		xSql = xSql & "   AND M_店舗住所.店舗CD =W_脱落数.店舗CD "
		xSql = xSql & "   AND M_店舗住所.地域CD = W_脱落数.地域CD "
		xSql = xSql & "  GROUP BY"
        xSql = xSql & "     M_店舗住所.企業CD"
        xSql = xSql & "    ,M_店舗住所.店舗CD"
        xSql = xSql & "    ,M_店舗住所.地域CD "
		xSql = xSql & " )AS W_脱落数 "
		xSql = xSql & " ON M_店舗住所.企業CD = W_脱落数.企業CD "
		xSql = xSql & " AND M_店舗住所.店舗CD =W_脱落数.店舗CD "
		xSql = xSql & " AND M_店舗住所.地域CD = W_脱落数.地域CD "
	'ﾘﾋﾟｰﾄ数部
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "     (SELECT"
        xSql = xSql & "         A_宅配売上伝票HF.企業CD"
        xSql = xSql & "        ,A_宅配売上伝票HF.店舗CD"
        xSql = xSql & "        ,A_宅配売上伝票HF.地域CD"
        xSql = xSql & "        ,COUNT(A_宅配売上伝票HF.地域CD)AS ﾘﾋﾟｰﾄ数"
        xSql = xSql & "        ,W_地域毎顧客数.地域毎顧客数 AS 地域毎顧客数  "
		xSql = xSql & "      FROM ( "
		xSql = xSql & "         SELECT"
        xSql = xSql & "             企業CD"
        xSql = xSql & "            ,店舗CD"
        xSql = xSql & "            ,地域CD"
        xSql = xSql & "         FROM A_宅配売上伝票HF "
		xSql = xSql & "         WHERE 企業CD=" & xKigyoCd
        xSql = xSql & "           AND 取消ﾌﾗｸﾞ=0 "
		if xTenpoCd <> -99 then
			xSql = xSql & "   AND 店舗CD IN ( " & xTenpoCd & ") "
		end if
		xSql = xSql & "           AND A_宅配売上伝票HF.売上日 BETWEEN '" & agstrFromDate &"' AND '" & agstrToDate & "'"
		xSql = xSql & "        GROUP BY"
        xSql = xSql & "             A_宅配売上伝票HF.企業CD"
        xSql = xSql & "            ,A_宅配売上伝票HF.店舗CD"
        xSql = xSql & "            ,A_宅配売上伝票HF.地域CD"
        xSql = xSql & "            ,A_宅配売上伝票HF.顧客CD"
		xSql = xSql & "        HAVING COUNT(A_宅配売上伝票HF.顧客CD)>1 "
		xSql = xSql & "     )AS A_宅配売上伝票HF "
		xSql = xSql & "  INNER JOIN "
		xSql = xSql & "     (SELECT"
        xSql = xSql & "          企業CD"
        xSql = xSql & "         ,店舗CD"
        xSql = xSql & "         ,地域CD"
        xSql = xSql & "         ,COUNT(*) AS 地域毎顧客数"
        xSql = xSql & "      FROM I_顧客 "
		xSql = xSql & "      WHERE I_顧客.企業CD=" & xKigyoCd
		xSql = xSql & "        AND I_顧客.店舗CD IN ( " & xTenpoCd & ") "	
		xSql = xSql & "      GROUP BY"
        xSql = xSql & "         企業CD"
        xSql = xSql & "        ,店舗CD"
        xSql = xSql & "        ,地域CD"
		xSql = xSql & "     )W_地域毎顧客数 "
		xSql = xSql & "    ON A_宅配売上伝票HF.企業CD=W_地域毎顧客数.企業CD "
		xSql = xSql & "   AND A_宅配売上伝票HF.店舗CD=W_地域毎顧客数.店舗CD "
		xSql = xSql & "   AND A_宅配売上伝票HF.地域CD=W_地域毎顧客数.地域CD "
		xSql = xSql & "  WHERE A_宅配売上伝票HF.企業CD=" & xKigyoCd
		if xTenpoCd <> -99 then
			xSql = xSql & "  AND A_宅配売上伝票HF.店舗CD IN ( " & xTenpoCd & ") "
		end if 
		xSql = xSql & "  GROUP BY"
        xSql = xSql & "     A_宅配売上伝票HF.企業CD"
        xSql = xSql & "    ,A_宅配売上伝票HF.店舗CD"
        xSql = xSql & "    ,A_宅配売上伝票HF.地域CD"
        xSql = xSql & "    ,W_地域毎顧客数.地域毎顧客数 "
		xSql = xSql & " )AS W_ﾘﾋﾟｰﾄ数 "		
		xSql = xSql & "   ON M_店舗住所.企業CD=W_ﾘﾋﾟｰﾄ数.企業CD "
		xSql = xSql & "  AND M_店舗住所.店舗CD=W_ﾘﾋﾟｰﾄ数.店舗CD "
		xSql = xSql & "  AND M_店舗住所.地域CD=W_ﾘﾋﾟｰﾄ数.地域CD "
	'注文率部
		xSql = xSql & " LEFT JOIN I_顧客 "
		xSql = xSql & "   ON M_店舗住所.企業CD = I_顧客.企業CD "
		xSql = xSql & "  AND M_店舗住所.店舗CD =I_顧客.店舗CD "
		xSql = xSql & "  AND M_店舗住所.地域CD = I_顧客.地域CD "
	'-- 当年(チラシ配布実績)
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " 	("
		xSql = xSql & " 		SELECT 	企業CD, 店舗CD, 地域CD, SUM(配布部数) 当年配布部数"
		xSql = xSql & " 		FROM 	Q_販促実績F"
		xSql = xSql & " 		WHERE 	企業CD = " & xKigyoCd
		if xTenpoCd <> -99 then
			xSql = xSql & " 		AND 店舗CD IN (" & xTenpoCd & ")"
		end if
		xSql = xSql & " 			AND 年月日 BETWEEN '" & agstrFromDate &"' AND '" & agstrToDate & "'"
		xSql = xSql & " 			AND 削除日付 = '' "
		xSql = xSql & " 		GROUP BY"
		xSql = xSql & " 				企業CD, 店舗CD, 地域CD"
		xSql = xSql & "		) WK_当年ﾁﾗｼ配布実績"
		xSql = xSql & "		ON	M_店舗住所.企業CD = WK_当年ﾁﾗｼ配布実績.企業CD"
		xSql = xSql & "		AND	M_店舗住所.店舗CD = WK_当年ﾁﾗｼ配布実績.店舗CD"
		xSql = xSql & "		AND	M_店舗住所.地域CD = WK_当年ﾁﾗｼ配布実績.地域CD"
	'-- 前年(チラシ配布実績)
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " 	("
		xSql = xSql & " 		SELECT 	企業CD, 店舗CD, 地域CD, SUM(配布部数) 前年配布部数"
		xSql = xSql & " 		FROM 	Q_販促実績F"
		xSql = xSql & " 		WHERE 	企業CD = " & xKigyoCd
		if xTenpoCd <> -99 then
			xSql = xSql & " 		AND 店舗CD IN (" & xTenpoCd & ")"
		end if
		xSql = xSql & "				AND 年月日 BETWEEN '" & dateadd("yyyy",-1,agstrFromDate) &"' AND '" & dateadd("yyyy",-1,agstrToDate) & "'"
		xSql = xSql & " 			AND 削除日付 = '' "
		xSql = xSql & " 		GROUP BY"
		xSql = xSql & " 				企業CD, 店舗CD, 地域CD"
		xSql = xSql & "		) WK_前年ﾁﾗｼ配布実績"
		xSql = xSql & "		ON	M_店舗住所.企業CD = WK_前年ﾁﾗｼ配布実績.企業CD"
		xSql = xSql & "		AND	M_店舗住所.店舗CD = WK_前年ﾁﾗｼ配布実績.店舗CD"
		xSql = xSql & "		AND	M_店舗住所.地域CD = WK_前年ﾁﾗｼ配布実績.地域CD"
		
		'■■■add_s Rev 13.2.18 by tamura ■■■
		xSql = xSql & "	WHERE NOT(顧客ﾃﾞｰﾀ有無 = 0 AND ISNULL(WK_前年ﾁﾗｼ配布実績.前年配布部数,0) = 0 AND ISNULL(WK_当年ﾁﾗｼ配布実績.当年配布部数,0) = 0) "
		'■■■add_e Rev 13.2.18 by tamura ■■■
		xSql = xSql & " OR ISNULL(前年_A_宅配売上伝票HF.前年件数,0)<>0 OR ISNULL(当年_A_宅配売上伝票HF.当年件数,0)<>0 "
		
	'-- GROUP BY		
		xSql = xSql & " GROUP BY M_店舗住所.企業CD "
		xSql = xSql & " ,M_企業.企業略称 "
		xSql = xSql & " ,M_店舗住所.店舗CD "
		xSql = xSql & " ,M_店舗.店舗名称 "
		xSql = xSql & " ,M_店舗住所.ｴﾘｱCD "
		xSql = xSql & " ,M_店舗住所.ｴﾘｱ名称 "
		xSql = xSql & " ,M_店舗住所.地域CD "
		xSql = xSql & " ,M_店舗住所.地域名称 "
		xSql = xSql & " ,前年_A_宅配売上伝票HF.前年件数 "
		xSql = xSql & " ,前年_A_宅配売上伝票HF.前年顧客数 "
		xSql = xSql & " ,前年_A_宅配売上伝票HF.前年合計金額 "
		xSql = xSql & " ,当年_A_宅配売上伝票HF.当年件数 "
		xSql = xSql & " ,当年_A_宅配売上伝票HF.当年顧客数 "
		xSql = xSql & " ,当年_A_宅配売上伝票HF.当年合計金額 "
		xSql = xSql & " ,WM_店舗全体.全店舗売上金額 "
		xSql = xSql & " ,WM_店舗全体.店舗顧客数 "
		xSql = xSql & " ,WM_新規数.新規数 "
		xSql = xSql & " ,W_離反数.離反数 "
		xSql = xSql & " ,W_脱落数.脱落数 "
		xSql = xSql & " ,M_店舗住所.世帯数 "
		xSql = xSql & " ,W_ﾘﾋﾟｰﾄ数.ﾘﾋﾟｰﾄ数 "
		xSql = xSql & " ,W_ﾘﾋﾟｰﾄ数.地域毎顧客数 "
		xSql = xSql & " ,WK_前年ﾁﾗｼ配布実績.前年配布部数 "
		xSql = xSql & " ,WK_当年ﾁﾗｼ配布実績.当年配布部数 "

		'Sql実行
		objConn.execute xSql,xCnt
		'エラー
		if err<>0 then
			call csOutputLogTxt(err.number, "afInsWork(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gir270")
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			exit Function
		end if	
		
		call csSetPGSTATUS_Bar(1)
	
	afInsWork = True
	
end function
%>

<%
Function afUpdateWkData()
'************************************************************************
'*  関数名　　: function afUpdateWkData() 
'*  機能概要　: WKデータ更新
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2010/04/2 Ver 001 版数を001とする by 弓山
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	Dim xlngJskTenpoCnt
	Dim xarrJskTenpoTbl()
	
	dim agstrWHERE
	dim agstrWHERE_YOSAN
	dim agstrWHERE_ZEN
	dim agstrJOIN_BHOLIDAY
	
	dim xintTempDateCnt
	
	afUpdateWkData = False

On Error Resume Next
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aglngJiKigyoCd, aglngTenpoCd, Session("wk_ComType"), "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		if err<>0 then
			call csOutputLogTxt(err.number, "afInsWork(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gir270")
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			exit Function
		end if
	End If

	'----------------------------------------------
	'帳票表示名称を更新
	'----------------------------------------------
	xSql = ""
	xSql = ""
	xSql = xSql & "UPDATE SVI_地域別売上" 
	xSql = xSql & "   SET 企業CDL  = WK_マスタ.企業CDL"
	xSql = xSql & "     , 企業名称L  = WK_マスタ.企業名称L"
	xSql = xSql & "     , 店舗名称  = WK_マスタ.店舗名称"
	xSql = xSql & "     , 企業名称R  = WK_マスタ.企業名称R"
	xSql = xSql & "  FROM SVI_地域別売上" 
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "(SELECT WK_TBL.企業CD"
	xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
	xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & "  FROM "
	xSql = xSql & " (select * "
	xSql = xSql & "  FROM SVI_地域別売上" 
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrDateTime & "'"
	xSql = xSql & "       ) WK_TBL"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " )WK_マスタ "
	xSql = xSql & "    ON SVI_地域別売上.企業CD = WK_マスタ.企業CD"
	xSql = xSql & "   AND SVI_地域別売上.店舗CD = WK_マスタ.店舗CD"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrDateTime & "'"
	
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    if err<>0 then
			call csOutputLogTxt(err.number, "afInsWork(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gir270")
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			exit Function
		end if
	End If	
	
	afUpdateWkData = True
	
end function
%>

<%
Function afReportHTML()
'************************************************************************
'*  関数名　　: Function afReportHTML() 
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/12 Ver 001 版数を001とする by 弓山
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afReportHTML = False
	
	
	'帳票データ抽出用SQL
	'ワーク抽出ＳＱＬ
	xSql = "select * , '" & agstrPrcID & "' AS ID,"
	xSql = xSql & "right('0000000'+convert(varchar,企業CDL),8) + right('000'+convert(varchar,店舗CD),4) as 改頁店舗CD"
	xSql = xSql & " from SVI_地域別売上 WITH (NOLOCK) "
	xSql = xSql & " where SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " and 作成日時 = '" & agstrDateTime & "'"	
	xSql = xSql & " order by case when 企業CDL= " & SESSION("WK_COMCD") & " then 0 else 企業CDL end , 店舗CD, エリアCD, 地域CD "
	
	objRS.Open xSql,objConn
	if err<>0 then
			call csOutputLogTxt(err.number, "afReportHTML(keisai.asp):" & err.Description & "【SQL】" & xstr, "Error","gir270")
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			call cfCloseDatabase  
			exit Function
		end if	
		if objRS.eof or objRS.bof then
			objRs.close			  '該当データ無し
			call asMsgHTML("検索データはありませんでした","")
			call cfCloseDatabase  
			exit Function
		end if			
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gir270.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	'xobjSvf.AddItemAssign "対象年月"     , apintYear & "年" & apintMonth & "月度"
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--//２重クリック防止
	CommandRedrawOK();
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
	
	afReportHTML = True
End Function
%>

<%
sub afOpenRpt()
'************************************************************************
'*  関数名　　: sub afOpenRpt() 
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'************************************************************************
Dim xSql

	on error resume next

	'ワーク抽出ＳＱＬ
	xSql = "select * , '" & agstrPrcID & "' AS ID,"
	xSql = xSql & "right('0000000'+convert(varchar,企業CD),8) + right('000'+convert(varchar,店舗CD),4) as 改頁店舗CD"
	xSql = xSql & " from SVI_地域別売上 "
	xSql = xSql & " where SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " and 作成日時 = '" & agstrDateTime & "'"	
	xSql = xSql & " order by case when 企業CD= " & SESSION("WK_COMCD") & " then 0 else 企業CD end , 店舗CD, エリアCD, 地域CD "

		objRS.Open xSql,objConn
		if err<>0 then
			call csOutputLogTxt(err.number, "asOpenRpt(keisai.asp):" & err.Description & "【SQL】" & xstr, "Error","gbr020")
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			call cfCloseDatabase  
			exit sub
		end if	
		if objRS.eof or objRS.bof then
			objRs.close			  '該当データ無し
			call asMsgHTML("検索データはありませんでした","")
			call cfCloseDatabase  
			exit sub
		end if			
	
	call csSetPGSTATUS_Bar(5)
	
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")

	'デバッグ用のログを出力します。
	rptServer.Debugging = false
	rptServer.RPXName = ("gir270.rpx")
	rptServer.SQL=xSql
	rptServer.CommandTime = RPT_TIMEOUT
	rptServer.ConnectString = DB_CONNECTSTRING_ARPT
	rptServer.RptPath = RPT_OUTPUT_PATH
	rptServer.RpxPath = RPX_PATH
	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・指定日・日付指定・出力区分)
	rptServer.PagePtn = Request("hidPage")
	rptServer.DatePtn = Request("hidDate")
	rptServer.TimePtn = Request("hidTime")
	'WebサーバーにRDFファイルを保存し、ファイル名を取得します。
	fname = rptServer.SaveToRDFFile()

	call csSetPGSTATUS_F()
	call csClsPGSTATUS()

%>
<script language="javascript">
<!--//２重クリック防止
	CommandRedrawOK();
//-->
</script>
<%
				
	If fname<> "" Then ' 成功
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False, agstrDateTime)
		end if
		call cfCloseDatabase
			
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML2(false,"parent.fraCommand.afPreview();")
			
	Else '<!-- rptServer.RunReport() 失敗 -->
			
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()

    'データベース接続解除
	call cfCloseDatabase
end sub
%>
<%
Function afGetTaisyoTenpo()
'************************************************************************
'*  関数名　　: Function afGetTaisyoTenpo
'*  機能概要　: GIR271,272にて店舗セレクトボックス「選択無し」を選択時用
'*			　:	処理対象の店舗CDを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by	田村
'*            : 2009/06/08 Rev 9.6.8 FCｼﾞｰｻﾞｰで企業[選択なし]時､全店舗表示するのに伴う修正 by 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	Dim xIdx

	afGetTaisyoTenpo = False

'	xSql = "select 店舗CD from M_店舗 where "
'	if agstrPrcID = "GIR271" then
'		' ﾛｸﾞｲﾝ企業がFCｼﾞｰ企業
'		xSql = xSql & " FCｵｰﾅｰ企業CD = " & Request("hidKigyoCd")
'		xSql = xSql & " and 企業CD = " & xKigyoCd
'	else' ﾛｸﾞｲﾝ企業がFCｻﾞｰ企業
'		if CStr(Trim(Request("hidKigyoCd"))) <> CStr(Trim(xKigyoCd)) then
'			xSql = xSql & " (FCｻﾞｰ企業CD = " & Request("hidKigyoCd") & " and 企業CD = " & xKigyoCd & ") "
'		else
'			xSql = xSql & " 企業CD = " & Request("hidKigyoCd")
'		end if 
'	end if
'	xSql = xSql & " group by 店舗CD order by 店舗CD "

	
	xSql = "select right('0000000'+convert(varchar,M_店舗.企業CD),8) + right('000'+convert(varchar,M_店舗.店舗CD),4) "
	xSql = xSql & " from M_店舗 "
	
	select case agstrPrcID 
	case "GIR271" 'FCｼﾞｰ
		xSql = xSql & " where FCｵｰﾅｰ企業CD = " & Request("hidKigyoCd")
		
	case "GIR272" 'FCｻﾞｰ
		xSql = xSql & " where (FCｻﾞｰ企業CD = " & Request("hidKigyoCd") & " or 企業CD = " & Request("hidKigyoCd") & ") "
		
	case "GIR273" 'SVR
		xSql = xSql & " INNER JOIN M_SVR担当店舗 "
		xSql = xSql & "   ON  M_店舗.企業CD = M_SVR担当店舗.企業CD  "
		xSql = xSql & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD "
		xSql = xSql & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & Request("hidKigyoCd") & " "
		xSql = xSql & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") &"' "
		
	end select 
	
	'企業選択あり→選択企業にて絞込み
	if InStr(Request("selKigyo"),"-99")= 0 and trim(Request("selKigyo"))<>"" then
		xSql = xSql & " and M_店舗.企業CD = " & Request("selKigyo")
	end if
	xSql = xSql & " and 店舗区分=0"
	xSql = xSql & " order by 1 "


	select case cfMkArraySearchData(xSql, xCnt, xTemp, False)
		case SQL_NG
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			call csOutputLogTxt(err.number, "afGetTaisyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gir270")
			exit function
		case SQL_DATA_NONE
			call asMsgHTML("処理対象の店舗がありません","")
			exit function
	end select

	'全店舗CD格納
	redim xKigyoTenpoCdTbl(xCnt-1)
	for xIdx = 0 to xCnt -1
		xKigyoTenpoCdTbl(xIdx)=xTemp(0, xIdx)	
	next
	
	call csSetPGSTATUS_Bar(1)

'	for xIdx = 0 To xCnt-1
'		if xIdx = 0 then 
'			agAllTenpoCd = xTemp(0, xIdx)
'		else
'			agAllTenpoCd = agAllTenpoCd & " ," & xTemp(0, xIdx)	
'		End If
'	next

	afGetTaisyoTenpo = True
	Exit Function
End Function
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'************************************************************************

	call csClsPGSTATUS()

	'HTML作成
	%>
	<body OnLoad="CommandRedrawOK();">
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
