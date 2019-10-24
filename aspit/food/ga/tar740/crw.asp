<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 帳票プレビュー表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'*  　　　　	  : 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'************************************************************************

Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//プレビューボタン使用可能に
function asjPreviewOn()
{
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

//-->
</script>
<%

Dim aplngKigyoCd
Dim apstrSessionID		'ｾｯｼｮﾝID
Dim apstrSysDate		'作成日時
Dim apstrUserID			'ﾕｰｻﾞｰID
Dim apintTenpoKbn		'店舗区分（0:店舗 1:本部 2:配送部門）

Dim apstrToday          '｢当日｣(yyyy/mm/dd)
Dim apstrTounenFr       '累計期間当年Fr(yyyy/mm/dd)
Dim apstrTounenTo       '累計期間当年To(yyyy/mm/dd)
Dim apstrZennenFr       '累計期間前年Fr(yyyy/mm/dd)
Dim apstrZennenTo       '累計期間前年To(yyyy/mm/dd)
Dim apstrTaisyoBi		'対象日(yyyy年mm月dd日)
Dim apstrSyukeiKikan	'集計期間(yyyy年mm月度　yyyy年mm月dd日 ～ yyyy年mm月dd日)
Dim apstrMeisai
Dim apintSyukeiKbn      '0;集計なし 1;集計あり
Dim apintNewPageKbn     '0;改頁なし 1;改頁あり

	'帳票表示設定情報
	dim apstrTenpoCd
	dim apstrKigyoKbn			
	Dim xstrJoinSql				'帳票表示情報取得用のＳＱＬ
	Dim xstrItemKigyoCD_L		'表示項目CD_L
	Dim xstrItemKigyoNM_L		'表示項目名_L
	Dim xstrItemKigyoCD_R		'表示項目CD_R
	Dim xstrItemKigyoNM_R		'表示項目名_R
	Dim xstrItemTenpoNM			'TenpoNm
	

	Dim apblnFlgOutputSumKigyo		'企業総合計出力フラグ
	Dim apblnFlgOutputSumTenpo		'店舗総合計出力フラグ
	Dim apblnFlgTenpoNoSelect		'店舗選択無しフラグ
	Dim apblnFlgTenpoMultiSelect	'店舗複数選択フラグ	
	Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの回数 - 1
	Dim aparrKigyoCdLoopTbl			'企業CDﾙｰﾌﾟの配列
	Dim aparrTenpoCdCSVLoopTbl		'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
	Dim apstrKigyoCdLoop			'ﾙｰﾌﾟ処理内企業CD
	Dim apstrTenpoCdCSVLoop			'ﾙｰﾌﾟ処理内店舗CDCSV
	Dim xIdx
'プログレスバー
Dim agProgcnt
Dim agProgval

	call Main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************
				'ﾙｰﾌﾟｶｳﾝﾀ
	'セッションチェック
	if not cfSessionChk then exit sub

	aplngKigyoCd   = Session("wk_ComCD")	    '企業CD
	apstrSessionID = session.SessionID          'セッションID
	apstrSysDate   = cfSetDatetime			    '作成日時 
	
	apintSyukeiKbn = cint(request("rdoSyukei")) '集計区分
	apintNewPageKbn= cint(request("rdoPage"))   '改頁区分
		
	'☆☆☆☆　Status表示　☆☆☆☆
		call csSetPGSTATUS_H()
		apcntStatus = 20
	'☆☆☆☆　Status表示　☆☆☆☆	
	
	'データベース接続
	if not cfConnectDatabase then
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit sub
	end if

	'操作監視履歴に開始を記録
	if PG_KANSHI = "ON" then
		call cfSrchWriteLog(false, apstrSysDate)
	end If
	
	'***対象企業、店舗の情報取得（ＳＶＲ対応）
	call asSetOutputKigyoTenpo  
	
	For xIdx = 0 To apintKigyoCdLoopCnt

		'処理対象企業CD、店舗CDのセット
		apstrKigyoCdLoop = aparrKigyoCdLoopTbl(xIdx)
		apstrTenpoCdCSVLoop = aparrTenpoCdCSVLoopTbl(xIdx)	
	
		'対象期間取得
		call asGetKikan()
		
		'ワークテーブルに対象データを登録
		if not afInsWorkTbl() then exit sub
		
		'残りの項目をUpdate
		if not afUpdWorkTbl() then exit sub
	next
	
	
	'レポート表示	
	call afOpenRpt

end sub
%>


<%
Function asGetKikan()
'************************************************************************
'*  関数名　　: Function asGetKikan
'*  版数　　　: 001
'*  機能概要　: 対象期間を取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功　／ false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************

	asGetKikan = false
	
	'当日（yyyy/mm/dd）
	apstrToday = request("selTodayY") & "/" & _
				 right("00" & request("selTodayM"),2) & "/" & right("00" & request("selTodayD"),2)
	'当日（yyyy年mm月dd日）				 
	apstrTaisyoBi = request("selTodayY") & "年" & _
				    right("00" & request("selTodayM"),2) & "月" & right("00" & request("selTodayD"),2) & "日"
	
	'月度指定のとき
	if request("rdoHidukeShitei")="0" then

		'当年累計Fr/To
		call csGetGetudoDate(request("selKikanY") & "/" & right("00" & request("selKikanM"),2), _
					         cint(request("hidKessanD")),cint(request("hidGatsudoFlg")),apstrTounenFr,apstrTounenTo)
	
		'集計期間（9999年99月度  yyyy年mm月dd日 ～ yyyy年mm月dd日）
		apstrSyukeiKikan = request("selKikanY") & "年" & right("00" & request("selKikanM"),2) & "月度  " & _
						   left(apstrTounenFr,4) & "年" & mid(apstrTounenFr,6,2) & "月" & mid(apstrTounenFr,9,2) & "日 ～ " & _
						   left(apstrTounenTo,4) & "年" & mid(apstrTounenTo,6,2) & "月" & mid(apstrTounenTo,9,2) & "日"
	
	else
	'日付指定のとき

		'当年累計Fr
		apstrTounenFr = request("selKikanFrY") & "/" & _
						right("00" & request("selKikanFrM"),2) & "/" & right("00" & request("selKikanFrD"),2)
		'当年累計Fr
		apstrTounenTo = request("selKikanToY") & "/" & _
						right("00" & request("selKikanToM"),2) & "/" & right("00" & request("selKikanToD"),2)

		'集計期間（yyyy年mm月dd日 ～ yyyy年mm月dd日）						
		apstrSyukeiKikan = left(apstrTounenFr,4) & "年" & mid(apstrTounenFr,6,2) & "月" & mid(apstrTounenFr,9,2) & "日 ～ " & _
						   left(apstrTounenTo,4) & "年" & mid(apstrTounenTo,6,2) & "月" & mid(apstrTounenTo,9,2) & "日"
						
	end if

	'前年累計Fr
	apstrZennenFr= Format(dateadd("yyyy",-1,apstrTounenFr),"yyyy/mm/dd")
	'前年累計To
	apstrZennenTo= Format(dateadd("yyyy",-1,apstrTounenTo),"yyyy/mm/dd")	


	'☆☆☆☆　Status表示　☆☆☆☆
		call csSetPGSTATUS_Bar(4)
	'☆☆☆☆　Status表示　☆☆☆☆

	asGetKikan = true

end function
%>


<%
Function afInsWorkTbl()
'************************************************************************
'*  関数名　　: Function afInsWorkTbl
'*  版数　　　: 001
'*  機能概要　: 処理対象のデータをワークにinsert
'*  引数　　　: 無し
'*  戻り値　　: true 成功　／ false 失敗 or 対象データ無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************
Dim xSql 
Dim xCnt
Dim xWhereTenpo
Dim xTmpWhereC
Dim xTmpWhereT
Dim xColumn


	afInsWorkTbl = false

on error resume next
	

	xWhereTenpo =""
	xTmpWhereC = ""
	xTmpWhereT = ""
	

	
	'地区選択有
	if instr(request("selChiku"), "NOSELECT") = 0 then
	
		select case Session("PROCID")
		
		case "TAR740" 
			xTmpWhereC = "A_日別売上分類F.店舗CD in (select 店舗CD from M_店舗 " 
			xTmpWhereC = xTmpWhereC & "where 企業CD=" & apstrKigyoCdLoop & " and 地区CD in (" & request("selChiku") & ")) " 
			
		case "TAR743"
		

			call asMakeMeisaiList(apstrKigyoCdLoop,request("selChiku"))
			if apstrMeisai = "" then
				apstrMeisai = 0 
			end if 
			xTmpWhereC = "A_日別売上分類F.店舗CD in (select 店舗CD from M_店舗 " 
			xTmpWhereC = xTmpWhereC & "where 企業CD=" & apstrKigyoCdLoop & " and 地区CD in (" & apstrMeisai & ")) " 
		case else
		
		end select
		
	end if
	'店舗選択有

	'if instr(request("selTenpo"), "NOSELECT") = 0 and request("selTenpo") <> "" and then	
	if instr(aparrTenpoCdCSVLoopTbl(xIdx), "NOSELECT") = 0 and aparrTenpoCdCSVLoopTbl(xIdx) <> "" then
		xTmpWhereT = " A_日別売上分類F.店舗CD in (" & aparrTenpoCdCSVLoopTbl(xIdx) & ") "
	end if
	'店舗絞込Where句作成
	if xTmpWhereC <> "" and xTmpWhereT <> "" then
		xWhereTenpo = " and (" & xTmpWhereC & " and " & xTmpWhereT & ") "
	else
		if xTmpWhereC <> "" then
			xWhereTenpo = " and " & xTmpWhereC
		end if
		if xTmpWhereT <> "" then
			xWhereTenpo = " and " & xTmpWhereT
		end if
	end if
	

	'集計なし
	if apintSyukeiKbn = 0 then  	
		xColumn = "企業CD,店舗CD,部門CD,売上分類CD "
	else
	'集計あり	
		xColumn = "企業CD,店舗CD "
	end if
	
	'response.write "→" & xWhereTenpo
	'response.end



	'aplngKigyoCd		= Trim(CStr(Session("wk_ComCD")))			'企業CD
	apstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))			'店舗CD
	apstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))			'企業区分

	'----------------------------------------------
	'　帳票表示設定を取得(ワークデータ登録・帳票出力処理で利用)
	'----------------------------------------------



	
						
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, False) Then

		'エラー
	apintError = 99
	Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","tar740")
	Exit Function
	End If
	

	
	'ﾜｰｸにinsert
	xSql = "insert into SVA_売上分類別集計表 "
	xSql = xSql & "(SESSIONID,作成日時,対象日,集計期間,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,地区CD,地区名称,部門CD,部門名称,"
	xSql = xSql & "売上分類CD,売上分類名称,当日売上,当日客数,累計売上本年,累計客数本年,累計売上前年,累計客数前年) "


	
	xSql = xSql & "select '" & apstrSessionID & "' as SESSIONID,'" & apstrSysDate & "' as 作成日時,"
	xSql = xSql & "'" & apstrTaisyoBi & "' as 対象日,'" & apstrSyukeiKikan & "' as 集計期間,"
	xSql = xSql & "TBL_売上分類.*,"
	xSql = xSql & "isnull(当日売上,0) as 当日売上, isnull(当日客数,0) as 当日客数,"
	xSql = xSql & "isnull(累計売上本年,0) as 累計売上本年, isnull(累計客数本年,0) as 累計客数本年,"
	xSql = xSql & "isnull(累計売上前年,0) as 累計売上前年, isnull(累計客数前年,0) as 累計客数前年 "	

	xSql = xSql & "from ("
	
	xSql = xSql & "SELECT WK_TBL.企業CD"
	xSql = xSql & "     , " & xstrItemKigyoCD_L & " AS 企業CDL"
	xSql = xSql & "     , " & xstrItemKigyoNM_L & " AS 企業名称L"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , " & xstrItemTenpoNM   & " AS 店舗名称"
	xSql = xSql & "     , WK_TBL.地区CD"
	xSql = xSql & "     , WK_TBL.地区名称"
	xSql = xSql & "     , WK_TBL.部門CD"
	xSql = xSql & "     , WK_TBL.部門名称"
	xSql = xSql & "     , WK_TBL.売上分類CD"
	xSql = xSql & "     , WK_TBL.売上分類名称"
	xSql = xSql & " from ("

		
	xSql = xSql & "select distinct A_日別売上分類F.企業CD,0 as 式1,M_企業.企業略称,"
	xSql = xSql & "  A_日別売上分類F.店舗CD,M_店舗.店舗名称,"
		
	if apintSyukeiKbn = 0 then  '集計なし
		xSql = xSql & "  0 as 地区CD,'' as 地区名称,"
		xSql = xSql & "  A_日別売上分類F.部門CD,isnull(部門名称,'') as 部門名称,"
		xSql = xSql & "  A_日別売上分類F.売上分類CD,"
		xSql = xSql & "  isnull(M_売上分類.売上分類名称,M_店舗売上分類.売上分類名称) as 売上分類名称"
	else						'集計あり
		xSql = xSql & "  M_店舗.地区CD,M_地区.地区名称,"
		xSql = xSql & "  0 as 部門CD, '' as 部門名称,"
		xSql = xSql & "  0 as 売上分類CD, '' as 売上分類名称 "
	end if
	
	xSql = xSql & "  from A_日別売上分類F "
	xSql = xSql & "  left join M_売上分類 "
	xSql = xSql & "	   on  A_日別売上分類F.企業CD=M_売上分類.企業CD"
	xSql = xSql & "	   and A_日別売上分類F.店舗CD=M_売上分類.店舗CD"
	xSql = xSql & "	   and A_日別売上分類F.部門CD=M_売上分類.部門CD"
	xSql = xSql & "	   and A_日別売上分類F.売上分類CD=M_売上分類.売上分類CD "

	xSql = xSql & "  left join M_企業"
	xSql = xSql & "	   on  A_日別売上分類F.企業CD=M_企業.企業CD "
	
	xSql = xSql & "  left join M_店舗"
	xSql = xSql & "    on  A_日別売上分類F.企業CD=M_店舗.企業CD" 
	xSql = xSql & "	   and A_日別売上分類F.店舗CD=M_店舗.店舗CD"

	if apintSyukeiKbn = 0 then  '集計なし	
		xSql = xSql & "  left join M_売上分類 as M_店舗売上分類"
		xSql = xSql & "    on  A_日別売上分類F.企業CD=M_店舗売上分類.企業CD"
		xSql = xSql & "	   and A_日別売上分類F.店舗CD=M_店舗売上分類.店舗CD"
		xSql = xSql & "    and M_店舗売上分類.部門CD=0"
		xSql = xSql & "	   and A_日別売上分類F.売上分類CD=M_店舗売上分類.売上分類CD"

		xSql = xSql & "  left join M_部門"
		xSql = xSql & "    on  A_日別売上分類F.企業CD=M_部門.企業CD"
		xSql = xSql & "	   and A_日別売上分類F.店舗CD=M_部門.店舗CD"
		xSql = xSql & "	   and A_日別売上分類F.部門CD=M_部門.部門CD"
	
	else						'集計あり
		xSql = xSql & "  left join M_地区"
		xSql = xSql & "    on  M_店舗.企業CD=M_地区.企業CD" 
		xSql = xSql & "	   and M_店舗.地区CD=M_地区.地区CD"	
	end if
	
	xSql = xSql & "  where A_日別売上分類F.企業CD=" & apstrKigyoCdLoop
	xSql = xSql & "    and (A_日別売上分類F.売上日='" & apstrToday & "' or"
	xSql = xSql & "         A_日別売上分類F.売上日 between '" & apstrTounenFr & "' and '" & apstrTounenTo & "' or "
	xSql = xSql & "         A_日別売上分類F.売上日 between '" & apstrZennenFr & "' and '" & apstrZennenTo & "')"
	xSql = xSql & xWhereTenpo				'店舗絞込	
	
	xSql = xSql & ") as WK_TBL "	
	xSql = xSql & xstrJoinSql
	
	
	xSql = xSql & ") as TBL_売上分類 "
	
	'当日
	xSql = xSql & "left join (select " & xColumn	
	xSql = xSql & " ,isnull(sum(金額),0) as 当日売上,isnull(sum(客数),0) as 当日客数"
	xSql = xSql & "  from A_日別売上分類F "
	xSql = xSql & "  where A_日別売上分類F.企業CD=" & apstrKigyoCdLoop
	xSql = xSql & "	   and A_日別売上分類F.売上日='" & apstrToday & "'"
	xSql = xSql & xWhereTenpo				'店舗絞込
	xSql = xSql & " group by " & xColumn                   	
	xSql = xSql & ") as TBL_当日 "
	xSql = xSql & "	 on  TBL_売上分類.企業CD=TBL_当日.企業CD"
	xSql = xSql & "  and TBL_売上分類.店舗CD=TBL_当日.店舗CD "
	
	if apintSyukeiKbn = 0 then  '集計なし	
		xSql = xSql & "	 and TBL_売上分類.部門CD=TBL_当日.部門CD"
		xSql = xSql & "	 and TBL_売上分類.売上分類CD=TBL_当日.売上分類CD "
	end if
	
	'累計本年
	xSql = xSql & "left join (select " & xColumn	
	xSql = xSql & " ,isnull(sum(金額),0) as 累計売上本年,isnull(sum(客数),0) as 累計客数本年"
	xSql = xSql & "	 from A_日別売上分類F"
	xSql = xSql & "	 where A_日別売上分類F.企業CD=" & apstrKigyoCdLoop
	xSql = xSql & "	   and A_日別売上分類F.売上日 between '" & apstrTounenFr & "' and '" & apstrTounenTo & "'"
	xSql = xSql & xWhereTenpo				'店舗絞込
	xSql = xSql & " group by " & xColumn  
	
	xSql = xSql & ") as TBL_累計本年"
	xSql = xSql & "	on  TBL_売上分類.企業CD=TBL_累計本年.企業CD"
	xSql = xSql & "	and TBL_売上分類.店舗CD=TBL_累計本年.店舗CD "
	
	if apintSyukeiKbn = 0 then  '集計なし	
		xSql = xSql & "	and TBL_売上分類.部門CD=TBL_累計本年.部門CD"
		xSql = xSql & "	and TBL_売上分類.売上分類CD=TBL_累計本年.売上分類CD "
	end if
	
	'累計前年
	xSql = xSql & "left join (select " & xColumn	
	xSql = xSql & " ,isnull(sum(金額),0) as 累計売上前年,isnull(sum(客数),0) as 累計客数前年"
	xSql = xSql & "	 from A_日別売上分類F"
	xSql = xSql & "	 where A_日別売上分類F.企業CD=" & apstrKigyoCdLoop
	xSql = xSql & "	   and A_日別売上分類F.売上日 between '" & apstrZennenFr & "' and '" & apstrZennenTo & "'"
	xSql = xSql & xWhereTenpo				'店舗絞込
	xSql = xSql & " group by " & xColumn 
	xSql = xSql & ") as TBL_累計前年"
	xSql = xSql & "	on  TBL_売上分類.企業CD=TBL_累計前年.企業CD"
	xSql = xSql & "	and TBL_売上分類.店舗CD=TBL_累計前年.店舗CD "
	
	if apintSyukeiKbn = 0 then  '集計なし	
		xSql = xSql & "	and TBL_売上分類.部門CD=TBL_累計前年.部門CD"
		xSql = xSql & "	and TBL_売上分類.売上分類CD=TBL_累計前年.売上分類CD"	
	end if




	objConn.execute xSql,xCnt
	
	
	'response.write "→ " & xSql 
	'response.end	

	'エラー
	if err <> 0 then
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください" & err)
		call csOutputLogTxt(err.number, "afInsWorkTbl(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar740")
		exit function
	end if
	
	
	
	'データなし
	'if xCnt = 0 then

	'	if PG_KANSHI = "ON" Then
	'		' 操作監視履歴意終了を出力
	'		call cfSrchWriteEndLog(false, apstrSysDate)
	'	end If
	'	call asMsgHTML("検索データはありませんでした","")

	'	exit function

	'end if	
	
	'☆☆☆☆　Status表示　☆☆☆☆
		call csSetPGSTATUS_Bar(4)
	'☆☆☆☆　Status表示　☆☆☆☆
	
	afInsWorkTbl = true
	
end function
%>
<%
Sub asSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Sub asSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業/店舗の設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/02 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx
	Dim xJdx
	Dim xarrTempTenpo
	
	'合計出力フラグ、店舗選択フラグを初期化
	apblnFlgOutputSumKigyo = False
	apblnFlgOutputSumTenpo = False
	apblnFlgTenpoNoSelect = False
	apblnFlgTenpoMultiSelect = False
	
	Select Case Session("PROCID")
		Case "TAR740"	'★ 通常企業 ★
			'自企業のデータのみ出力
			Redim aparrKigyoCdLoopTbl(0)
			Redim aparrTenpoCdCSVLoopTbl(0)
			aparrKigyoCdLoopTbl(0) = aplngKigyoCd
			apintKigyoCdLoopCnt = 0
			
			If (Trim(CStr(Request("selTenpo"))) = "") Then
				'店舗未選択(店舗ログイン)
				aparrTenpoCdCSVLoopTbl(0) = Trim(CStr(Request("hidTenpoData")))
			ElseIf (InStr(Trim(CStr(Request("selTenpo"))), "NOSELECT") <> 0) Then
				'"選択無し"を選択
				aparrTenpoCdCSVLoopTbl(0) = Trim(CStr(Request("hidTenpoData")))
				apblnFlgTenpoNoSelect = True
				apblnFlgOutputSumTenpo = True
			Else
				'一つ以上の店舗を選択
				aparrTenpoCdCSVLoopTbl(0) = Trim(CStr(Request("selTenpo")))
				If InStr(aparrTenpoCdCSVLoopTbl(0), ",") <> 0 Then
					'複数店舗選択
					apblnFlgTenpoMultiSelect = True
				End If
			End If
			
		Case "TAR741","TAR742"	'★ ｼﾞｰ/ｻﾞｰ企業 ★

		Case "TAR743"	'★ SVR ★
			If InStr(Trim(CStr(Request("selTenpo"))), "NOSELECT") <> 0 or  apintSyukeiKbn = 1 Then
				'"選択無し"を選択 ⇒ 全店舗を対象
				xarrTempTenpo = Split(Trim(CStr(Request("hidAllKigyoTenpoCd"))), ",")
				apblnFlgTenpoNoSelect = True
			Else
				'一つ以上の店舗を選択 ⇒ 選択店舗を対象
				xarrTempTenpo = Split(Trim(CStr(Request("selTenpo"))), ",", -1, 1)
				If UBound(xarrTempTenpo) > 0 Then
					'複数店舗選択
					apblnFlgTenpoMultiSelect = True
				End If
			End If
			
			
			'選択店舗を企業別に分類する
			Redim aparrKigyoCdLoopTbl(0)
			apintKigyoCdLoopCnt = 0
			Redim aparrTenpoCdCSVLoopTbl(0)
			aparrKigyoCdLoopTbl(0) = CStr(CLng(Left(Trim(xarrTempTenpo(0)), 8)))
			aparrTenpoCdCSVLoopTbl(0) = ""
			For xIdx = 0 To UBound(xarrTempTenpo)
				If aparrKigyoCdLoopTbl(UBound(aparrKigyoCdLoopTbl)) <> CStr(CLng(Left(Trim(xarrTempTenpo(xIdx)), 8))) Then
					'企業ブレイク
					Redim Preserve aparrKigyoCdLoopTbl(UBound(aparrKigyoCdLoopTbl) + 1)
					Redim Preserve aparrTenpoCdCSVLoopTbl(UBound(aparrTenpoCdCSVLoopTbl) + 1)
					aparrKigyoCdLoopTbl(UBound(aparrKigyoCdLoopTbl)) = CStr(CLng(Left(Trim(xarrTempTenpo(xIdx)), 8)))
					aparrTenpoCdCSVLoopTbl(UBound(aparrTenpoCdCSVLoopTbl)) = ""
					apintKigyoCdLoopCnt = apintKigyoCdLoopCnt + 1
				End If
				
				If aparrTenpoCdCSVLoopTbl(UBound(aparrTenpoCdCSVLoopTbl)) <> "" Then
					aparrTenpoCdCSVLoopTbl(UBound(aparrTenpoCdCSVLoopTbl)) = aparrTenpoCdCSVLoopTbl(UBound(aparrTenpoCdCSVLoopTbl)) + ","
				End If
				aparrTenpoCdCSVLoopTbl(UBound(aparrTenpoCdCSVLoopTbl)) = aparrTenpoCdCSVLoopTbl(UBound(aparrTenpoCdCSVLoopTbl)) + CStr(CLng(Right(Trim(xarrTempTenpo(xIdx)), 4)))
				
			Next
			
	End Select
	
End Sub
%>


<%
function afUpdWorkTbl()
'************************************************************************
'*  関数名　　: Function afUpdWorkTbl
'*  版数　　　: 001
'*  機能概要　: 残りの項目をUpdate
'*  引数　　　: 無し
'*  戻り値　　: true 成功　／ false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************
Dim xSql

	afUpdWorkTbl = false
		
	on error resume next
		
	xSql ="update SVA_売上分類別集計表 set "
	xSql = xSql & "累計売上前年比=case when 累計売上前年=0 then 0 else 累計売上本年/累計売上前年 end,"
	xSql = xSql & "累計客数前年比=case when 累計客数前年=0 then 0 else 累計客数本年/累計客数前年 end,"
	xSql = xSql & "客単価前年=case when 累計客数前年=0 then 0 else round(累計売上前年/累計客数前年,0) end,"
	xSql = xSql & "客単価本年=case when 累計客数本年=0 then 0 else round(累計売上本年/累計客数本年,0) end "
	xSql = xSql & "from SVA_売上分類別集計表 "
	xSql = xSql & "where SESSIONID='" & apstrSessionID & "'"
    xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"

	objConn.execute xSql
	
	'エラー
	if err <> 0 then
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		call csOutputLogTxt(err.number, "afUpdWorkTbl(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar740")
		exit function
	end if
	
	
	xSql ="update SVA_売上分類別集計表 set "
	xSql = xSql & "客単価前年比=case when 客単価前年=0 then 0 else 客単価本年/客単価前年 end,"
	xSql = xSql & "客単価差=客単価本年-客単価前年 "
	xSql = xSql & "from SVA_売上分類別集計表 "
	xSql = xSql & "where SESSIONID='" & apstrSessionID & "'"
    xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"

	objConn.execute xSql
	
	'エラー
	if err <> 0 then
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		call csOutputLogTxt(err.number, "afUpdWorkTbl(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar740")
		exit function
	end if	
	
	'☆☆☆☆　Status表示　☆☆☆☆
		call csSetPGSTATUS_Bar(4)
	'☆☆☆☆　Status表示　☆☆☆☆	
	
	afUpdWorkTbl = true



end function
%>


<%
sub afOpenRpt()
'************************************************************************
'*  関数名　　: sub afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************
Dim xSql

	on error resume next

	'ワーク抽出ＳＱＬ
	xSql = "select *, " 
	'集計なし
	if apintSyukeiKbn = 0 then
		xSql = xSql & "convert(varchar,部門CD) + '  ' + 部門名称 as 部門CD名称,"
		xSql = xSql & "部門名称 + '  計' as 部門計,"
		xSql = xSql & "'  ' + convert(varchar,売上分類CD) + '  ' + 売上分類名称 as 明細,"
		xSql = xSql & "店舗CD as KeyCD, 店舗名称 as Key名称, '店舗名' as Keyﾀｲﾄﾙ,"
	else
	'集計あり
		xSql = xSql & "店舗名称 as 明細,"
		if apintNewPageKbn = 0 then
			xSql = xSql & "0 as KeyCD,'' as Key名称, '' as Keyﾀｲﾄﾙ,"
		else
			xSql = xSql & "地区CD as KeyCD, 地区名称 as Key名称, '地区名' as Keyﾀｲﾄﾙ,"
		end if
	end if

	xSql = xSql & apintSyukeiKbn  & " as 集計区分,"
	xSql = xSql & apintNewPageKbn & " as 改頁区分,"
	
	'企業計表示→集計あり AND 改頁なし AND 地区選択なし の場合のみ
	if apintSyukeiKbn = 1 and apintNewPageKbn =0 and instr(request("selChiku"),"NOSELECT") >0 then
		xSql = xSql & "1 as 企業計ﾌﾗｸﾞ "
	else
	
		xSql = xSql & "0 as 企業計ﾌﾗｸﾞ "		
	end if
	xSql = xSql & "from SVA_売上分類別集計表 "
	xSql = xSql & "where SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "  and 作成日時 = '" & apstrSysDate & "' "
	if apintSyukeiKbn = 0 then	
		xSql = xSql & "order by 店舗CD, 部門CD, 売上分類CD"
	else
		xSql = xSql & "order by 地区CD,店舗CD"
	end if
	
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afGraphHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar740")
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください","")
			Exit sub
		Case SQL_DATA_NONE
			'データ無し
			call asMsgHTML("検索データはありませんでした","")
			Exit sub
	End Select	
	
	
	
	
	
	
	'☆☆☆☆　Status表示　☆☆☆☆
		call csSetPGSTATUS_Bar(4)
	'☆☆☆☆　Status表示　☆☆☆☆
	
	
	'************** SVF化*************
	
	Dim xobjSvf



	'↓変数↓
	Dim apintMode
	Dim apintErrCd
	Dim apstrLayoutFileName	'帳票レイアウトファイル名
	Dim apstrSql			'SQL文
	Dim apstrOutputFileName	'出力ファイル名
	Dim xWshShell
	Dim xStrCmdLine
	

	apstrSql = "SELECT * "
	
	'********  改ページ処理
	if apintNewPageKbn = 1 then
		if apintSyukeiKbn = 0 then
			apstrSql = apstrSql & " ,RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー "
		else
			apstrSql = apstrSql & " ,RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,地区CD), 4) AS 改ページキー "		
		end if
	else
		apstrSql = apstrSql & " ,'0' AS 改ページキー "
		
	end if
	
	apstrSql = apstrSql & " FROM  SVA_売上分類別集計表 WHERE (SESSIONID = '" & apstrSessionID & "') AND (作成日時 = '" & apstrSysDate & "')"

	'****************************


	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	'レイアウトファイル名
	if apintSyukeiKbn = 1 then
		xobjSvf.pLayoutFileName = "gar740_2.xml"
	else
		xobjSvf.pLayoutFileName = "gar740_1.xml"	
	end if
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	'出力形式(ページ,日付,時間)

	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing

	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If

	'オブジェクトの破棄
	Set xobjSvf = Nothing




	call csSetPGSTATUS_F()
	call csClsPGSTATUS()

%>
<script language="javascript">
<!--

	//２重クリック防止
	asjPreviewOn();
	
//-->
</script>
<%
				
	If fname<> "" Then ' 成功
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False, apstrSysDate)
		end if
		call cfCloseDatabase
		
		'response.end
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML_PDF(false,"parent.fraCommand.afjPreview();")
		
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
Sub asMakeMeisaiList(xKigyoCd, xType)
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiList() 
'*  版数　　　: 001
'*  機能概要　: 店舗or地区or業態CDリストを作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
Dim xMeisaiTbl
Dim xIdx
Dim xFlg

	

	xMeisaiTbl = Split(xType,", ")	
	

	
	xFlg = false
	apstrMeisai = "" 
	for xIdx = 0 to Ubound(xMeisaiTbl)
		'対象企業CDと一致する店舗or地区or業態CDを取得
		if ccur(xKigyoCd) = ccur(left(xMeisaiTbl(xidx),8)) then  
			if xFlg = false then	'１件目
				apstrMeisai = right(xMeisaiTbl(xidx),4)
				xFlg = true
			else					'２件目以降
				apstrMeisai = apstrMeisai & ", " & right(xMeisaiTbl(xidx),4)	
			end if
		end if
	next

		
end sub
%><%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************

	'☆☆☆☆　Status非表示　☆☆☆☆
	call csClsPGSTATUS()
	'☆☆☆☆　Status非表示　☆☆☆☆	

	'HTML作成
	%>
	<body OnLoad="asjPreviewOn();">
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