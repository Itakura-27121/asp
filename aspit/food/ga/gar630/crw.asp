<%@ Language=VBScript %><% option explicit%>
<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  版数            : 001
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴        : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>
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
//-->
</script>
<%
Dim agstrPrcID				'GAR630;通常 GAR631;FCｼﾞｰ GAR632;FCｻﾞｰ GAR633;SVR
Dim agintTenpoKbn			'店舗区分
Dim agstrTani				'出力単位(1;店舗 2;地区 3;業態 4;総合計)
Dim apstrSessionID			'SESSIONID
Dim agstrDateTime			'システム日付
Dim agAllTenpoCd			'企業単位 全企業CD

Dim apintYearF				'対象年FROM
Dim apintMonthF				'対象月FROM
Dim apintYearT				'対象年TO
Dim apintMonthT				'対象月TO

Dim apstrKigyo
Dim aglngKigyoCd				'所属企業コード
Dim apstrKigyoKbn				'企業区分
Dim apstrTenpoCd				'店舗CD
Dim apstrMeisai

'配列
Dim agvalGokeiCnt			'合計テーブル件数
Dim agvalGokeiTbl()			'合計テーブル
Dim agvalDataCnt			'明細テーブル件数
Dim agvalDataTbl()			'明細テーブル

'配列　添え字
Const COL_KIGYOCD = 0		'企業CD
Const COL_KIGYONM = 1		'企業名称
Const COL_TENPOCD = 2		'店舗CD
Const COL_MENUGRP_CD = 3	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
Const COL_MENUGRP_NM = 4	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
Const COL_MENUBMN_CD = 5	'ﾒﾆｭｰ部門CD
Const COL_MENUBMN_NM = 6	'ﾒﾆｭｰ部門名称
Const COL_MENU_CD = 7 		'ﾒﾆｭｰCD 
Const COL_MENU_NM = 8 		'ﾒﾆｭｰ名称
Const COL_SURYOKINGAKU1 = 9 '数量 or 金額1
Const COL_SURYOKINGAKU2 = 10'数量 or 金額2
Const COL_SURYOKINGAKU3 = 11'数量 or 金額3
Const COL_SURYOKINGAKU4 = 12'数量 or 金額4
Const COL_SURYOKINGAKU5 = 13'数量 or 金額5
Const COL_SURYOKINGAKU6 = 14'数量 or 金額6
Const COL_SURYOKINGAKU7 = 15'数量 or 金額7
Const COL_SURYOKINGAKU8 = 16'数量 or 金額8
Const COL_SURYOKINGAKU9 = 17'数量 or 金額9
Const COL_SURYOKINGAKU10= 18'数量 or 金額10
Const COL_SURYOKINGAKU11= 19'数量 or 金額11
Const COL_SURYOKINGAKU12= 20'数量 or 金額12
Const COL_SURYOKINGAKU = 21	'数量 or 金額合計
Const COL_KEYCD1 = 22		'Key1(店舗CD or 業態・地区CD)
Const COL_KEYNM1 = 23		'Key1(店舗名称 or 業態・地区名称)
Const COL_KEYCD2 = 24		'Key2(業態・地区CD)
Const COL_KEYNM2 = 25		'Key2(業態・地区名称)

	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
Dim xIdx			
Dim xKigyoTbl		'対象企業格納
Dim xFlg			'データ有無ﾌﾗｸﾞ
Dim xIdxKigyo

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

'☆☆☆☆　Status表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
	call csSetPGSTATUS_Bar(1)
'☆☆☆☆　Status表示　☆☆☆☆

	aglngKigyoCd		= Request("hidKigyoCd")
	apstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))				'企業区分
	apstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))				'店舗CD

	apstrSessionID = Request("hidSessionId")	'ｾｯｼｮﾝID	
	agintTenpoKbn  = Request("hidTenpoKbn")     '店舗区分
	agstrDateTime  = cfSetDatetime			    '現在日時
	agstrPrcID     = Session("PROCID")			'GAR630;通常 GAR631;FCｼﾞｰ GAR632;FCｻﾞｰ GAR633;SVR

'対象期間取得
	'FROM
	apintYearF = Request("selTaisyoY")		'年
	apintMonthF = Request("selTaisyoM")		'月
	'TO (12ヶ月後)
	if apintMonthF = "1" then
		apintYearT = apintYearF
		apintMonthT = 12
	else
		apintYearT = apintYearF + 1
		apintMonthT = apintMonthF - 1
	end if

'出力区分(1;地区別 2;業態別 3;店舗別 4;総合計 )
	agstrTani = request("rdoTani")
	  '店舗でログイン時は店舗別をセット
	if agintTenpoKbn = "0" then 
		agstrTani = "3"
	end if 

'対象の企業CDを抽出
	select case agstrPrcID
	case "GAR630"
		xKigyoTbl = Split(Request("hidKigyoCd"),", ") 
	case "GAR631","GAR632"
		if Request("selKigyoList") = "-99" then	'選択無しを選択時
			if InStr(Request("selMeisaiList"), "NOSELECT") > 0 or agstrTani = "4" then '店舗or地区or業態ｾﾚｸﾄも選択無し
				xKigyoTbl =Split(request("hidAllKigyoCd"),", ")
			else	
				call asMakeKigyoList
				xKigyoTbl = Split(apstrKigyo ,", ")
			end if
		else
			xKigyoTbl = Split(Request("selKigyoList"),", ") 
		end if
	case "GAR633"
		'選択無しを選択時,出力単位で総合計を選択時 対象の全企業を抽出
		if InStr(Request("selMeisaiList"), "NOSELECT") > 0 or agstrTani = "4" then 
			xKigyoTbl = Split(Request("hidAllKigyoCd"),", ")
		else
			call asMakeKigyoList
			xKigyoTbl = Split(apstrKigyo ,", ")
		end if
	end select
		
'ＤＢ接続
	if cfConnectDatabase = false then exit sub

'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,agstrDateTime)
	end if
			
'★★==メイン==★★	
'１企業ずづ処理実行
	xFlg = false
	for xIdxKigyo = 0 to Ubound(xKigyoTbl)
		'対象データ取得
		select case afGetData(xKigyoTbl(xIdxKigyo))
		case SQL_NG			'エラー時処理を抜ける
			exit sub
		case SQL_DATA_NONE  'データ無し･･･次の企業へ
		case SQL_SUCCESS    '成功

			'☆☆☆☆　Status表示　☆☆☆☆
				call csSetPGSTATUS_Bar(2)
			'☆☆☆☆　Status表示　☆☆☆☆
		
			'ワーク作成（合計値を登録）
			if not afWkInsert() then
				exit sub
			end if		
				
			'☆☆☆☆　Status表示　☆☆☆☆
				call csSetPGSTATUS_Bar(2)
			'☆☆☆☆　Status表示　☆☆☆☆
		
		xFlg = true	'データ有
		
		end select
		
		'☆☆☆☆　Status表示　☆☆☆☆
			call csSetPGSTATUS_Bar(2)
		'☆☆☆☆　Status表示　☆☆☆☆

	next

	'データ無し
	if Not(xFlg) then
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	end if
	
	'ワーク更新処理(企業L・R更新、集計レコード登録)
	if not afWkUpdate() then
		exit sub
	end if
	
	'レポート表示
	if Not(afOpenRpt) then
		exit sub
	end if

end sub
%>
<%
Function afGetData(ByRef xKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetData
'*  版数　　　: 001
'*  機能概要　: 処理対象のデータ（合計値）を取得
'*  引数　　　: 無し
'*  戻り値　　: SQL_DATA_NONE ﾃﾞｰﾀ無し,SQL_NG 異常終了 SQL_SUCCESS 成功
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'*            : 2012/05/11 Rev 12.5.11 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql 
Dim xTenpoCd
Dim xFromDate
Dim xToDate
Dim xGatsudoF
Dim xGatsudoT
Dim xMeisai
Dim xMenuFr
Dim xMenuTo

dim xNenGetsu(12)
dim xNen
dim xGetsu
dim xIdx

Dim xTenpoAll

'対象期間の年月取得
	xNen = apintYearF
	xGetsu = apintMonthF
	xNenGetsu(0) = cstr(xNen) & "/" & right("0" & cstr(xGetsu),2)
	for xIdx = 1 to 11
		xGetsu = xGetsu + 1
		if xGetsu = 13 then
			xNen = xNen + 1
			xGetsu = 1
		end if
		xNenGetsu(xIdx) = cstr(xNen) & "/" & right("0" & cstr(xGetsu),2)
	next

'対象店舗CD取得
	select case agstrPrcID
	case "GAR630"
		xTenpoCd = Request("selMeisaiList")	
		
		'店舗選択なしの場合、実績のある閉店店舗を出力
		if InStr(xTenpoCd, "NOSELECT") > 0 then
			If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), xTenpoAll, True, True, "", False) Then
				'エラー
				call asErrorHTML(99)
				Call csOutputLogTxt(err.number, "afGetData(crw.asp):店舗CSV取得ｴﾗｰ(" & err.Description & ")", "Error","gar630")
				Exit Function
			end if
			xTenpoAll = CStr(Replace(xTenpoAll, "'", ""))
		end if

		'選択無しを選択時/出力単位で店舗別以外を選択時 対象の全店舗を抽出
		if InStr(xTenpoCd, "NOSELECT") > 0 or agstrTani <> "3" then	
			xTenpoCd = xTenpoAll
		end if
		if agintTenpoKbn = "0" then					'店舗にてログイン時、自店舗のみで抽出
			xTenpoCd = Session("wk_BrcCD")
		end if 
	case "GAR631","GAR632"
		xTenpoCd = Request("selMeisaiList")
		'選択無しを選択時/出力単位で店舗別以外を選択時 対象の全店舗を抽出
		if InStr(xTenpoCd, "NOSELECT") > 0 or agstrTani <> "3" then		
			if afGetTaisyoTenpo(xKigyoCd) then			
				xTenpoCd = agAllTenpoCd
			else
				afGetData = SQL_NG
				exit function
			end if
		else
			call asMakeMeisaiList(xKigyoCd,1)
			xTenpoCd = apstrMeisai		
		end if
	case "GAR633"
		xTenpoCd = Request("selMeisaiList")	
		'選択無しを選択時/出力単位で店舗別以外を選択時 対象の全店舗を抽出
		if InStr(xTenpoCd, "NOSELECT") > 0 or agstrTani <> "3" then	
			call asMakeMeisaiList(xKigyoCd,0)
			xTenpoCd = apstrMeisai
		else
		'店舗絞込み有り
			'xTenpoCd = right(xTenpoCd,4)
			call asMakeMeisaiList(xKigyoCd,1)
			xTenpoCd = apstrMeisai
		end if
	end select
	
'地区・業態セレクトボックス値取得
	if agstrTani = "1" or agstrTani = "2" then
		if InStr(request("selMeisaiList"), "NOSELECT") > 0 then
			xMeisai = "NOSELECT"
		else
			if agstrPrcID = "GAR630" then
				xMeisai = request("selMeisaiList")
			else
				call asMakeMeisaiList(xKigyoCd,1)
				xMeisai = apstrMeisai				
			end if
		end if
	end if

'企業CDが"00000000"または"0"の場合は自企業(FCザー企業画面より推移時)
	if xKigyoCd = "00000000" or xKigyoCd = "0" then						
		xKigyoCd = request("hidKigyoCd")
	end if 

'対象期間
	xGatsudoF = cstr(apintYearF) & "/" & right("0" & cstr(apintMonthF),2)
	xGatsudoT = cstr(apintYearT) & "/" & right("0" & cstr(apintMonthT),2)

'ﾒﾆｭｰCD
	xMenuFr = request("txtMenuNoFr")
	xMenuTo = request("txtMenuNoTo")


'①データ取得---------------------------------------------------------
	xSql = "select A_月別ﾒﾆｭｰF.企業CD"
	xSql = xSql & ", M_企業.企業略称"
	if agstrTani = "4" or ((agstrTani = "1" or agstrTani = "2") and request("rdoList") = "1") then	'総合計、地区別・地区計、業態別･業態計	
		xSql = xSql & ", 0 AS 店舗CD2"
	else
		xSql = xSql & ", M_店舗.店舗CD AS 店舗CD2"
	end if
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD"
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称"
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰCD"
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰ名称"
	
	'数量 or 金額
	if request("rdoJoken") = "1" then
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(0) & "' then A_月別ﾒﾆｭｰF.売価金額 else 0 end) as 数量金額1"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(1) & "' then A_月別ﾒﾆｭｰF.売価金額 else 0 end) as 数量金額2"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(2) & "' then A_月別ﾒﾆｭｰF.売価金額 else 0 end) as 数量金額3"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(3) & "' then A_月別ﾒﾆｭｰF.売価金額 else 0 end) as 数量金額4"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(4) & "' then A_月別ﾒﾆｭｰF.売価金額 else 0 end) as 数量金額5"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(5) & "' then A_月別ﾒﾆｭｰF.売価金額 else 0 end) as 数量金額6"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(6) & "' then A_月別ﾒﾆｭｰF.売価金額 else 0 end) as 数量金額7"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(7) & "' then A_月別ﾒﾆｭｰF.売価金額 else 0 end) as 数量金額8"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(8) & "' then A_月別ﾒﾆｭｰF.売価金額 else 0 end) as 数量金額9"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(9) & "' then A_月別ﾒﾆｭｰF.売価金額 else 0 end) as 数量金額10"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(10) & "' then A_月別ﾒﾆｭｰF.売価金額 else 0 end) as 数量金額11"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(11) & "' then A_月別ﾒﾆｭｰF.売価金額 else 0 end) as 数量金額12"
		xSql = xSql & ", sum(A_月別ﾒﾆｭｰF.売価金額) as 数量金額"
	else
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(0) & "' then A_月別ﾒﾆｭｰF.数量 else 0 end) as 数量金額1"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(1) & "' then A_月別ﾒﾆｭｰF.数量 else 0 end) as 数量金額2"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(2) & "' then A_月別ﾒﾆｭｰF.数量 else 0 end) as 数量金額3"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(3) & "' then A_月別ﾒﾆｭｰF.数量 else 0 end) as 数量金額4"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(4) & "' then A_月別ﾒﾆｭｰF.数量 else 0 end) as 数量金額5"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(5) & "' then A_月別ﾒﾆｭｰF.数量 else 0 end) as 数量金額6"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(6) & "' then A_月別ﾒﾆｭｰF.数量 else 0 end) as 数量金額7"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(7) & "' then A_月別ﾒﾆｭｰF.数量 else 0 end) as 数量金額8"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(8) & "' then A_月別ﾒﾆｭｰF.数量 else 0 end) as 数量金額9"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(9) & "' then A_月別ﾒﾆｭｰF.数量 else 0 end) as 数量金額10"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(10) & "' then A_月別ﾒﾆｭｰF.数量 else 0 end) as 数量金額11"
		xSql = xSql & ", sum(case when A_月別ﾒﾆｭｰF.売上年月 = '" & xNenGetsu(11) & "' then A_月別ﾒﾆｭｰF.数量 else 0 end) as 数量金額12"
		xSql = xSql & ", sum(A_月別ﾒﾆｭｰF.数量) as 数量金額 "
	end if
	
	'店舗別 or 店舗明細指定時
	if agstrTani = "3" or request("rdoList") = "0" then
		xSql = xSql & ", A_月別ﾒﾆｭｰF.店舗CD"
		xSql = xSql & ", M_店舗.店舗名称"
	end if
			
	select case agstrTani
	case "1"	'地区別選択時
		xSql = xSql & ", M_地区.地区CD"
		xSql = xSql & ", M_地区.地区名称 "
	case "2"	'業態別選択時
		xSql = xSql & ", M_業態.業態CD"
		xSql = xSql & ", M_業態.業態名称 "
	end select
	
'FROM		
	xSql = xSql & " from ( select * from A_月別ﾒﾆｭｰF "
	'企業
	xSql = xSql & " where  A_月別ﾒﾆｭｰF.企業CD = " & xKigyoCd 

	'店舗
	if xTenpoCd <> "" then 
		xSql = xSql & " and  A_月別ﾒﾆｭｰF.店舗CD in ( " & xTenpoCd & " )"
	end if

	'期間指定
	xSql = xSql & " and  A_月別ﾒﾆｭｰF.売上年月 between '" & xGatsudoF &"' and '" & xGatsudoT & "'"
	
	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ
	if request("selMenuGrpList") <> "NOSELECT" then 
		xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & request("selMenuGrpList")
	end if
			
	'ﾒﾆｭｰ部門
	if request("selMenuBmnList") <> "NOSELECT" then 
		xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD = " & request("selMenuBmnList")
	end if
				
	'ﾒﾆｭｰ名称(CD指定)
	if (xMenuFr <> "") then
		if (xMenuTo <> "") then
			xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰCD between '" & xMenuFr & "' and '" & xMenuTo & "'"
		else
			xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰCD >= '" & xMenuFr & "'"
		end if
	else
		if (xMenuTo <> "") then
			xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰCD <= '" & xMenuTo & "'"
		end if
	end if
	
		
	'ﾒﾆｭｰ名称(名称 前後一致)
	if request("txtMenuName") <>"" then
		xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰ名称 like '%" & request("txtMenuName") & "%' " 
	end if				
				
	xSql = xSql & " ) as A_月別ﾒﾆｭｰF "
	
'JOIN
	'M_企業
	xSql = xSql & " left join M_企業 "
	xSql = xSql & " on A_月別ﾒﾆｭｰF.企業CD = M_企業.企業CD "
	'M_店舗
	xSql = xSql & " left join M_店舗 "
	xSql = xSql & " on A_月別ﾒﾆｭｰF.企業CD = M_店舗.企業CD "
	xSql = xSql & " and A_月別ﾒﾆｭｰF.店舗CD = M_店舗.店舗CD "

	select case agstrTani
	case "1"	'地区別選択時 M_地区
		xSql = xSql & " left join M_地区 "
		xSql = xSql & " on A_月別ﾒﾆｭｰF.企業CD = M_地区.企業CD "
		xSql = xSql & " and M_店舗.地区CD = M_地区.地区CD "
	case "2"	'業態別選択時 M_業態
		xSql = xSql & " left join M_業態 "
		xSql = xSql & " on A_月別ﾒﾆｭｰF.企業CD = M_業態.企業CD "
		xSql = xSql & " and M_店舗.業態CD = M_業態.業態CD "	
	end select
	
'WHERE
	if xMeisai <> "NOSELECT" then 
		select case agstrTani
		case "1"	'地区別選択時
			xSql = xSql & " where M_地区.地区CD in ( " & xMeisai & " )"
		case "2"	'業態選択時
			xSql = xSql & " where M_業態.業態CD in ( " & xMeisai & " )"
		end select 
	end if 
	
'GROUP BY
	xSql = xSql & " group by "
	xSql = xSql & "  A_月別ﾒﾆｭｰF.企業CD "
	xSql = xSql & ", M_企業.企業略称 "
	if not(agstrTani = "4" or ((agstrTani = 1 or agstrTani = 2) and request("rdoList") = "1")) then	'総合計、地区別・地区計、業態別･業態計	
		xSql = xSql & ", M_店舗.店舗CD "
	end if
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD "
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称"
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰCD "
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰ名称 "
		
	'店舗別 or 店舗明細指定時
	if agstrTani = "3" or request("rdoList") = "0" then
		xSql = xSql & ", A_月別ﾒﾆｭｰF.店舗CD "
		xSql = xSql & ", M_店舗.店舗名称"
	end if
		
	select case agstrTani
	case "1"	'地区別選択時		
		xSql = xSql & ", M_地区.地区CD"
		xSql = xSql & ", M_地区.地区名称"
	case "2"	'業態選択時	
		xSql = xSql & ", M_業態.業態CD"
		xSql = xSql & ", M_業態.業態名称"
	end select

	select case cfMkArraySearchData(xSql, agvalGokeiCnt, agvalGokeiTbl, False)
		case SQL_NG
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afGetData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
			afGetData = SQL_NG
			exit function
		case SQL_DATA_NONE
			afGetData = SQL_DATA_NONE
			exit function
		case SQL_SUCCESS
			afGetData = SQL_SUCCESS
	end select
	
end function
%>
<%
Function afWkInsert()
'************************************************************************
'*  関数名　　: Sub afWkInsert()
'*  版数　　　: 001
'*  機能概要　: WA_商品別売上推移表にデータ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'*            : 2012/05/11 Rev 12.5.11 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql				
Dim xIdx
Dim xNewPage	'改頁Key
Dim xKikan		'対象期間
Dim xCnt

On error Resume next

	afWkInsert = False
		
	'対象期間					
	xKikan = Cstr(apintYearF) & "年" & right("0" & Cstr(apintMonthF),2) & "月度 ～ " & _
			 Cstr(apintYearT) & "年" & right("0" & Cstr(apintMonthT),2) & "月度"

	'合計データ件数分繰り返し
	for xIdx = 0 to agvalGokeiCnt - 1
		
		'改頁Keyの設定
		select case agstrTani
		case "1","2","3"
			xNewPage = right("0000000" & Cstr(agvalGokeiTbl(COL_KIGYOCD,xIdx)),8) & _ 
						right("0000" & Cstr(agvalGokeiTbl(COL_KEYCD1,xIdx)),4)
		case "4" '総合計
			xNewPage = right("0000000" & Cstr(agvalGokeiTbl(COL_KIGYOCD,xIdx)),8) & "0000"
		end select	
	
		xSql = "insert into SVA_商品別売上推移表 ("
		xSql = xSql & " SESSIONID, 作成日時, 企業CD, 店舗CD, "
		xSql = xSql & " KeyCD, Key名称, 売上月, "
		xSql = xSql & " 売上1, 売上2, 売上3, 売上4, 売上5, 売上6, 売上7, 売上8, 売上9, 売上10, 売上11, 売上12, "
		xSql = xSql & " 売上合計, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, "
		xSql = xSql & " ﾒﾆｭｰ部門CD, ﾒﾆｭｰ部門名称, ﾒﾆｭｰCD, ﾒﾆｭｰ名称, "
		xSql = xSql & " 出力条件, 出力区分, 対象期間, 出力単位 "				
		xSql = xSql & " ) VALUES ( "
		xSql = xSql & "'" & apstrSessionID & "', '" & agstrDateTime & "',"
		xSql = xSql & agvalGokeiTbl(COL_KIGYOCD,xIdx) & ", " 
		xSql = xSql & agvalGokeiTbl(COL_TENPOCD,xIdx) & ", " 

		'④店舗CD,⑤店舗名称,⑥KeyCD,⑦Key名称
		select case agstrTani
		case "1", "2"   '地区別・業態別
			if request("rdoList") = "0" then	'店舗明細選択時
				xSql = xSql & agvalGokeiTbl(COL_KEYCD2,xIdx) & ", '" & agvalGokeiTbl(COL_KEYNM2,xIdx) & "', "
			else								'地区計・業態計選択時
				xSql = xSql & agvalGokeiTbl(COL_KEYCD1,xIdx) & ", '" & agvalGokeiTbl(COL_KEYNM1,xIdx) & "', " 
			end if
		case "3"		'店舗別
			xSql = xSql & "0, '', "
		case "4"		'総合計
			xSql = xSql &  "0, '', "
		end select
		
		xSql = xSql &  apintMonthF & ", "
		xSql = xSql &  agvalGokeiTbl(COL_SURYOKINGAKU1,xIdx) & ", " 
		xSql = xSql &  agvalGokeiTbl(COL_SURYOKINGAKU2,xIdx) & ", " 
		xSql = xSql &  agvalGokeiTbl(COL_SURYOKINGAKU3,xIdx) & ", " 
		xSql = xSql &  agvalGokeiTbl(COL_SURYOKINGAKU4,xIdx) & ", " 
		xSql = xSql &  agvalGokeiTbl(COL_SURYOKINGAKU5,xIdx) & ", " 
		xSql = xSql &  agvalGokeiTbl(COL_SURYOKINGAKU6,xIdx) & ", " 
		xSql = xSql &  agvalGokeiTbl(COL_SURYOKINGAKU7,xIdx) & ", " 
		xSql = xSql &  agvalGokeiTbl(COL_SURYOKINGAKU8,xIdx) & ", " 
		xSql = xSql &  agvalGokeiTbl(COL_SURYOKINGAKU9,xIdx) & ", " 
		xSql = xSql &  agvalGokeiTbl(COL_SURYOKINGAKU10,xIdx) & ", " 
		xSql = xSql &  agvalGokeiTbl(COL_SURYOKINGAKU11,xIdx) & ", " 
		xSql = xSql &  agvalGokeiTbl(COL_SURYOKINGAKU12,xIdx) & ", " 
		xSql = xSql &  agvalGokeiTbl(COL_SURYOKINGAKU,xIdx) & ", " 
		
		xSql = xSql &  agvalGokeiTbl(COL_MENUGRP_CD,xIdx) & ", '" & agvalGokeiTbl(COL_MENUGRP_NM,xIdx) & "', " 
		xSql = xSql &  agvalGokeiTbl(COL_MENUBMN_CD,xIdx) & ", '" & agvalGokeiTbl(COL_MENUBMN_NM,xIdx) & "','" 
		xSql = xSql &  agvalGokeiTbl(COL_MENU_CD,xIdx) & "', '" & agvalGokeiTbl(COL_MENU_NM,xIdx) & "', "		
		'⑱出力条件
		if request("rdoJoken") = "1" then
			xSql = xSql & "'【金額】', " 
		else 
			xSql = xSql & "'【数量】', " 
		end if 
		'⑲出力単位,⑳改頁Key, 21 対象期間
		'xSql = xSql & Cint(agstrTani) & ", '" & xNewPage & "', '" & xKikan & "' )"
		xSql = xSql & Cint(agstrTani) & ", '" & xKikan & "', "
		xSql = xSql & " 0 )" '出力単位 0:ﾒﾆｭｰ
		objConn.commandTimeout = 120
		objConn.execute xSql,xCnt
		if err<>0 then
			call csOutputLogTxt(err.number, "afWkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
			call asErrorHTML(99)
			exit function
		end if
	next

	afWkInsert = true

end function
%>
<%
function afWkUpdate()
'************************************************************************
'*  関数名　　: function afWkUpdate()
'*  版数　　　: 001
'*  機能概要　: WA_商品別売上推移表の更新（売上1～売上12の登録)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xUriZuki	'売上月（売上1～売上12）
Dim xGatsudo	'売上月度
	
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM

	afWkUpdate = false
	
On error Resume next
		
	'----------------------------------------------
	'　企業情報をUPDATE
	'----------------------------------------------		
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	if agstrTani = "4" or ((agstrTani = "1" or agstrTani = "2") and request("rdoList") = "1") then	'総合計、地区別・地区計、業態別･業態計	
		If Not cfGetRptDispConfKigyo(aglngKigyoCd, apstrTenpoCd, apstrKigyoKbn, False) Then
			'エラー
			call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar190")
			Exit Function
		End If
	else
		If Not cfGetRptDispConf(aglngKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
							, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
							, xstrItemTenpoNM, False) Then
			'エラー
			call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar190")
			Exit Function
		End If

		xSql = ""	
		xSql = xSql & "UPDATE SVA_商品別売上推移表 set "
		xSql = xSql & " 企業CDL=WK_企業CDL"
		xSql = xSql & ",企業名称L=WK_企業名称L"
		xSql = xSql & ",企業名称R=WK_企業名称R"
		xSql = xSql & ",店舗名称=WK_店舗名称"
		
		xSql = xSql & " FROM ("
		xSql = xSql & " select SESSIONID,作成日時,WK_TBL.企業CD,WK_TBL.店舗CD"
		xSql = xSql & "," & xstrItemKigyoCD_L & " WK_企業CDL," & xstrItemKigyoNM_L & " WK_企業名称L"
		xSql = xSql & "," & xstrItemKigyoDisp_R & " WK_企業名称R"
		xSql = xSql & "," & xstrItemTenpoNM & " WK_店舗名称 "

		xSql = xSql & " from SVA_商品別売上推移表 WK_TBL "
		xSql = xSql & xstrJoinSql
		xSql = xSql & ") WK_TBL"

		xSql = xSql & " WHERE WK_TBL.SESSIONID=SVA_商品別売上推移表.SESSIONID"
		xSql = xSql & "   and WK_TBL.作成日時= SVA_商品別売上推移表.作成日時"
		xSql = xSql & "   and WK_TBL.企業CD=SVA_商品別売上推移表.企業CD"
		xSql = xSql & "   and WK_TBL.店舗CD=SVA_商品別売上推移表.店舗CD"
		xSql = xSql & "   and SVA_商品別売上推移表.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   and SVA_商品別売上推移表.作成日時  = '" & agstrDateTime & "'"
		objConn.execute xSql,xCnt
					
		if err<>0 or xCnt=0 then
			call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
			call asErrorHTML(99)
			exit function
		end if
	end if
		
	'メニュー部門出力
	if request("chkMenuBmn") = "1" then
		xSql = "insert into SVA_商品別売上推移表 ("
		xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, "
		xSql = xSql & " KeyCD, Key名称, 企業名称R, 売上月, "
		xSql = xSql & " 売上1, 売上2, 売上3, 売上4, 売上5, 売上6, 売上7, 売上8, 売上9, 売上10, 売上11, 売上12, "
		xSql = xSql & " 売上合計, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, "
		xSql = xSql & " ﾒﾆｭｰ部門CD, ﾒﾆｭｰ部門名称, ﾒﾆｭｰCD, ﾒﾆｭｰ名称, "
		xSql = xSql & " 出力条件, 出力区分, 対象期間, 出力単位 "				
		xSql = xSql & " ) "
		xSql = xSql & " select "
		'「出力区分：店舗」、「出力区分：地区別または業態別且つ店舗明細」の場合
		if agstrTani = "3" or ((agstrTani = "1" or agstrTani = "2") and  request("rdoList") = "0") then
			xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, "
		elseif agstrTani = "4" or ((agstrTani = "1" or agstrTani = "2") and request("rdoList") = "1") then	'総合計、地区別・地区計、業態別･業態計	
			xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 0, '', "
		else
			xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 9999, '', "
		end if
		xSql = xSql & " KeyCD, Key名称, 企業名称R, 売上月, "
		xSql = xSql & " sum(売上1), sum(売上2), sum(売上3), sum(売上4), sum(売上5), sum(売上6), sum(売上7), sum(売上8), sum(売上9), sum(売上10), sum(売上11), sum(売上12), "
		xSql = xSql & " sum(売上合計), ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, "
		xSql = xSql & " ﾒﾆｭｰ部門CD, ﾒﾆｭｰ部門名称, 'ZZZZZZZZZZZZZZZ', '', "
		xSql = xSql & " 出力条件,出力区分, 対象期間, 1 "				
		xSql = xSql & " from SVA_商品別売上推移表 "
		xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & agstrDateTime & "'"
		xSql = xSql & " and  出力単位 = 0 "
		xSql = xSql & " group by SESSIONID, "
		xSql = xSql & "          作成日時, "
		xSql = xSql & "          企業CD, "
		xSql = xSql & "          企業CDL, "
		xSql = xSql & "          企業名称L, "
		if agstrTani = "3" or ((agstrTani = "1" or agstrTani = "2") and  request("rdoList") = "0") then
			xSql = xSql & "          店舗CD, "
			xSql = xSql & "          店舗名称, "
		end if
		xSql = xSql & "          KeyCD, "
		xSql = xSql & "          Key名称, "
		xSql = xSql & "          企業名称R, "
		xSql = xSql & "          売上月, "
		xSql = xSql & "          ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, "
		xSql = xSql & "          ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, "
		xSql = xSql & "          ﾒﾆｭｰ部門CD, "
		xSql = xSql & "          ﾒﾆｭｰ部門名称, "
		xSql = xSql & "          出力条件, "
		xSql = xSql & "          出力区分, "
		xSql = xSql & "          対象期間 "

		objConn.execute xSql,xCnt
		if err<>0 or xCnt=0 then
			call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
			call asErrorHTML(99)
			exit function
		end if
	end if
	'メニューグループ出力
	if request("chkMenuGrp") = "1" then
		xSql = "insert into SVA_商品別売上推移表 ("
		xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, "
		xSql = xSql & " KeyCD, Key名称, 企業名称R, 売上月, "
		xSql = xSql & " 売上1, 売上2, 売上3, 売上4, 売上5, 売上6, 売上7, 売上8, 売上9, 売上10, 売上11, 売上12, "
		xSql = xSql & " 売上合計, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, "
		xSql = xSql & " ﾒﾆｭｰ部門CD, ﾒﾆｭｰ部門名称, ﾒﾆｭｰCD, ﾒﾆｭｰ名称, "
		xSql = xSql & " 出力条件, 出力区分, 対象期間, 出力単位 "				
		xSql = xSql & " ) "
		xSql = xSql & " select "
		if agstrTani = "3" or ((agstrTani = "1" or agstrTani = "2") and  request("rdoList") = "0") then
			xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, "
		elseif agstrTani = "4" or ((agstrTani = "1" or agstrTani = "2") and request("rdoList") = "1") then	'総合計、地区別・地区計、業態別･業態計	
			xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 0, '', "
		else
			xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 9999, '', "
		end if
		xSql = xSql & " KeyCD, Key名称, 企業名称R, 売上月, "
		xSql = xSql & " sum(売上1), sum(売上2), sum(売上3), sum(売上4), sum(売上5), sum(売上6), sum(売上7), sum(売上8), sum(売上9), sum(売上10), sum(売上11), sum(売上12), "
		xSql = xSql & " sum(売上合計), ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, "
		xSql = xSql & " 9999, '', 'ZZZZZZZZZZZZZZZ', '', "
		xSql = xSql & " 出力条件,出力区分, 対象期間, 2 "				
		xSql = xSql & " from SVA_商品別売上推移表 "
		xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & agstrDateTime & "'"
		xSql = xSql & " and  出力単位 = 0 "
		xSql = xSql & " group by SESSIONID, "
		xSql = xSql & "          作成日時, "
		xSql = xSql & "          企業CD, "
		xSql = xSql & "          企業CDL, "
		xSql = xSql & "          企業名称L, "
		if agstrTani = "3" or ((agstrTani = "1" or agstrTani = "2") and  request("rdoList") = "0") then
			xSql = xSql & "          店舗CD, "
			xSql = xSql & "          店舗名称, "
		end if
		xSql = xSql & "          KeyCD, "
		xSql = xSql & "          Key名称, "
		xSql = xSql & "          企業名称R, "
		xSql = xSql & "          売上月, "
		xSql = xSql & "          ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, "
		xSql = xSql & "          ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, "
		xSql = xSql & "          出力条件, "
		xSql = xSql & "          出力区分, "
		xSql = xSql & "          対象期間 "

		objConn.execute xSql,xCnt
		
		
		if err<>0 or xCnt=0 then
			call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
			call asErrorHTML(99)
			exit function
		end if
	end if
	
	'合計出力
	xSql = "insert into SVA_商品別売上推移表 ("
	xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, "
	xSql = xSql & " KeyCD, Key名称, 企業名称R, 売上月, "
	xSql = xSql & " 売上1, 売上2, 売上3, 売上4, 売上5, 売上6, 売上7, 売上8, 売上9, 売上10, 売上11, 売上12, "
	xSql = xSql & " 売上合計, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, "
	xSql = xSql & " ﾒﾆｭｰ部門CD, ﾒﾆｭｰ部門名称, ﾒﾆｭｰCD, ﾒﾆｭｰ名称, "
	xSql = xSql & " 出力条件, 出力区分, 対象期間, 出力単位 "				
	xSql = xSql & " ) "
	xSql = xSql & " select "
	if agstrTani = "3" or ((agstrTani = "1" or agstrTani = "2") and  request("rdoList") = "0") then
		xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, "
		elseif agstrTani = "4" or ((agstrTani = "1" or agstrTani = "2") and request("rdoList") = "1") then	'総合計、地区別・地区計、業態別･業態計	
		xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 0, '', "
	else
		xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 9999, '', "
	end if
	xSql = xSql & " KeyCD, Key名称, 企業名称R, 売上月, "
	xSql = xSql & " sum(売上1), sum(売上2), sum(売上3), sum(売上4), sum(売上5), sum(売上6), sum(売上7), sum(売上8), sum(売上9), sum(売上10), sum(売上11), sum(売上12), "
	xSql = xSql & " sum(売上合計), 9999, '', "
	xSql = xSql & " 9999, '', 'ZZZZZZZZZZZZZZZ', '', "
	xSql = xSql & " 出力条件,出力区分, 対象期間, 9 "				
	xSql = xSql & " from SVA_商品別売上推移表 "
	xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & agstrDateTime & "'"
	xSql = xSql & " and  出力単位 = 0 "
	xSql = xSql & " group by SESSIONID, "
	xSql = xSql & "          作成日時, "
	xSql = xSql & "          企業CD, "
	xSql = xSql & "          企業CDL, "
	xSql = xSql & "          企業名称L, "
	if agstrTani = "3" or ((agstrTani = "1" or agstrTani = "2") and  request("rdoList") = "0") then
		xSql = xSql & "          店舗CD, "
		xSql = xSql & "          店舗名称, "
	end if
	xSql = xSql & "          KeyCD, "
	xSql = xSql & "          Key名称, "
	xSql = xSql & "          企業名称R, "
	xSql = xSql & "          売上月, "
	xSql = xSql & "          出力条件, "
	xSql = xSql & "          出力区分, "
	xSql = xSql & "          対象期間 "

	objConn.execute xSql,xCnt
			
	if err<>0 or xCnt=0 then
		call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
		call asErrorHTML(99)
		exit function
	end if

	'出力単位：ﾒﾆｭｰが選択されていない場合、ﾒﾆｭｰレコード削除
	if request("chkMenu") <> "1" then
		xSql = "delete from SVA_商品別売上推移表 "
		xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & agstrDateTime & "'"
		xSql = xSql & " and  出力単位 = 0 "

		objConn.execute xSql,xCnt
				
		if err<>0 or xCnt=0 then
			call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
			call asErrorHTML(99)
			exit function
		end if
	end if
		
	afWkUpdate = true
	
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
'*  更新履歴  : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
Dim xSql
Dim xobjSvf					'帳票エンジン

	afOpenRpt = false
	xSql = ""
	xSql = xSql & "SELECT *"
	select case agstrTani
	case "1","2"	'地区別
		if request("rdoList") = "0" then
			xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,KeyCD), 4) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
		else
			xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,KeyCD), 4) AS 改ページキー"
		end if
	case "3"		'店舗別
		xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"	
	case "4"		'総合計
		xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) AS 改ページキー"	
	end select
	xSql = xSql & "  FROM SVA_商品別売上推移表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrDateTime & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       企業CD"
	xSql = xSql & "     , KeyCD"
	xSql = xSql & "     , 店舗CD"
	
	if request("chkMenuGrp") = "1" then
		xSql = xSql & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		xSql = xSql & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	end if
	if request("chkMenuBmn") = "1" then
		xSql = xSql & ", ﾒﾆｭｰ部門CD"
		xSql = xSql & ", ﾒﾆｭｰ部門名称"
	end if
	if request("chkMenu") = "1" then
		xSql = xSql & ", ﾒﾆｭｰCD"
		xSql = xSql & ", ﾒﾆｭｰ名称"
	end if
	xSql = xSql & "     , 出力単位"
	
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'SVF作成
	'★★★★ここから★★★★★
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar630.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	if request("rdoList") = "0" or agstrTani = "3" then
		xobjSvf.AddItemAssign "合計ラベル区分", "0"
	else
		xobjSvf.AddItemAssign "合計ラベル区分", "1"
	end if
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
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(2);")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()

	afOpenRpt = true

end function
%>

<%
Function afGetTaisyoTenpo(ByVal xKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetTaisyoTenpo
'*  版数　　　: 001
'*  機能概要　: GAR631,632にて店舗セレクトボックス「選択無し」を選択時
'*			　:	処理対象の店舗CDを取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴  : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	Dim xIdx

	afGetTaisyoTenpo = False
	
	'企業CDが0の場合は自企業(FCザー企業画面推移時)
	if xKigyoCd = "0" or xKigyoCd = "00000000" then						
		xKigyoCd = request("hidKigyoCd")
	end if
	
	xSql = "select 店舗CD from M_店舗 where "
	if agstrPrcID = "GAR631" then
		' ﾛｸﾞｲﾝ企業がFCｼﾞｰ企業
		xSql = xSql & " FCｵｰﾅｰ企業CD = " & Request("hidKigyoCd")
		xSql = xSql & " and 企業CD = " & xKigyoCd
	else' ﾛｸﾞｲﾝ企業がFCｻﾞｰ企業
		if CStr(Trim(Request("hidKigyoCd"))) <> CStr(Trim(xKigyoCd)) then
			xSql = xSql & " (FCｻﾞｰ企業CD = " & Request("hidKigyoCd") & " and 企業CD = " & xKigyoCd & ") "
		else
			xSql = xSql & " 企業CD = " & xKigyoCd
		end if 
	end if
	xSql = xSql & " and 店舗区分=0 "
	xSql = xSql & " group by 店舗CD order by 店舗CD "

	select case cfMkArraySearchData(xSql, xCnt, xTemp, False)
		case SQL_NG
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afGetTaisyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar640")
			exit function
		case SQL_DATA_NONE
			call asErrorHTML(99)
			exit function
	end select
	
	for xIdx = 0 To xCnt-1
		if xIdx = 0 then 
			agAllTenpoCd = xTemp(0, xIdx)
		else
			agAllTenpoCd = agAllTenpoCd & " ," & xTemp(0, xIdx)	
		End If
	next

	afGetTaisyoTenpo = True

End Function
%>
<%
Sub asMakeKigyoList()
'************************************************************************
'*  関数名　　: Sub asMakeKigyoList() 
'*  版数　　　: 001
'*  機能概要　: 企業CDリストを作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
Dim xKigyoTbl
Dim xIdx
Dim xOldKigyo

	xKigyoTbl = Split(Request("selMeisaiList"),", ")	
	
	'企業CDをカンマ編集で格納（同じ企業CDが複数ある場合は集約して格納）
	for xIdx = 0 to Ubound(xKigyoTbl)
		if xIdx = 0 then
			xOldKigyo = left(xKigyoTbl(0),8)
			apstrKigyo = left(xKigyoTbl(0),8)
		end if
		if xOldKigyo <> left(xKigyoTbl(xIdx),8) then
			apstrKigyo = apstrKigyo & ", " & left(xKigyoTbl(xIdx),8)
			xOldKigyo = left(xKigyoTbl(xIdx),8)
		end if
	next
	
end sub
%>
<%
Sub asMakeMeisaiList(ByVal xKigyoCd,ByVal xType)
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

	if xType = 0 then 
		xMeisaiTbl = Split(Request("hidAllKigyoTenpoCd"),", ")	
	else
		xMeisaiTbl = Split(Request("selMeisaiList"),", ")	
	end if
	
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
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
Dim xMsg  'エラーメッセージ

	select case pErr
	case SQL_DATA_NONE
		xMsg = "検索データはありませんでした"
	case SQL_DATA_DEL
		xMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	case else
		xMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select

	if cint(pErr)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,agstrDateTime)
		end if
	end if

'☆☆☆☆　Status表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆☆　Status表示　☆☆☆☆

'HTML作成
%>
<body onload="ajPrevOn();">

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>

</body>
</html>
	
<%
end sub
%>
<%
Function cfGetRptDispConfKigyo(vKigyoCd, vTenpoCd, vUserKbn, vFlgConnectDB)
'*******************************************************************************************************************
'*  関数名　　: Sub cfGetRptDispConfKigyo()
'*  版数　　　: 001
'*  機能概要　: 帳票表示設定を取得し、企業L・Rを更新する
'*  引数　　　: vKigyoCd            : 企業CD
'*			  : vTenpoCd            : 店舗CD
'*			  : vUserKbn            : 利用者区分
'*			  : vFlgConnectDB       : DB接続ﾌﾗｸﾞ(True:接続する、接続しない)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2010/03/19 Ver001 新規作成 by 田中
'*******************************************************************************************************************
	Dim xSql
	Dim xSql2
	Dim xCnt
	Dim xDataCnt
	Dim xDataTbl()
	Dim xblnZeeTenpo
	Dim xblnZarTenpo
	Dim xNull
	Dim xKigyoL_NM
	Dim xKigyoR_NM
	Dim xTableName1
	Dim xTableName2
	Dim xItemKigyoL_CD	
	Dim xItemKigyoL_NM	
	Dim xItemKigyoR_Disp	

	cfGetRptDispConfKigyo = False
	
On Error Resume Next
	xTableName1 = "WK_TBL"
	xTableName2 = "WK_TBL2"
	xNull = "NULL"
	'ﾃﾞﾌｫﾙﾄ値をｾｯﾄ
	xblnZeeTenpo = False
	xblnZarTenpo = False
	xItemKigyoL_CD  = "WK_企業_L.企業CD"
	xItemKigyoL_NM  = "WK_企業_L.企業略称"
	xKigyoL_NM = "WK_企業_L.企業略称"

	Select Case Right(Trim(CStr(SESSION("PROCID"))), 1)
		Case "0"	'通常
			xItemKigyoR_Disp = xNull
		Case "1"	'ｼﾞｰ
			xItemKigyoR_Disp = "'企業(R)  : ' + Convert(Varchar, WK_企業_R.企業CD) + '  '"
		Case "2"	'ｻﾞｰ
			xItemKigyoR_Disp = "'企業(E)  : ' + Convert(Varchar, WK_企業_R.企業CD) + '  '"
		Case "3"	'SVR
			xItemKigyoR_Disp = xNull
		Case Else	'ｼﾞｰ
				
	End Select
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 表示ﾌﾗｸﾞL"
	xSql = xSql & "     , 表示名称区分L"
	xSql = xSql & "     , 表示ﾌﾗｸﾞR"
	xSql = xSql & "     , 表示名称区分R"
	xSql = xSql & "  FROM (SELECT M_帳票表示設定.*"
	xSql = xSql & "          FROM M_帳票表示設定 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_帳票表示設定 WK_TBL WITH(NOLOCK) "
	xSql = xSql & "                 WHERE M_帳票表示設定.企業CD     = WK_TBL.企業CD"
	xSql = xSql & "                   AND (   WK_TBL.店舗CD = " & vTenpoCd
	xSql = xSql & "                        OR WK_TBL.店舗CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_帳票表示設定.店舗CD = MAX(WK_TBL.店舗CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_帳票表示設定"
	xSql = xSql & " WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "   AND (   店舗CD = 0"
	xSql = xSql & "        OR 店舗CD = " & vTenpoCd
	xSql = xSql & "       )"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xDataCnt, xDataTbl, vFlgConnectDB)
		Case SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			If (xItemKigyoR_Disp <> xNull) Then
				xKigyoR_NM = "WK_企業_R.企業略称"
				xItemKigyoR_Disp = xItemKigyoR_Disp + " + WK_企業_R.企業略称"
			End If
		Case SQL_SUCCESS
			If (xItemKigyoL_CD <> xNull) Then
				If (CInt(Trim(xDataTbl(0, 0))) = 0) Then
					xItemKigyoL_CD = xNull
					xItemKigyoL_NM = xNull
				Else
					If Trim(xDataTbl(1, 0)) = "0" Then
						xItemKigyoL_NM = "WK_企業_L.企業名称"
						xKigyoL_NM = "WK_企業_L.企業名称"
					End If
				End If
			End If
			If (xItemKigyoR_Disp <> xNull) Then
				If (CInt(Trim(xDataTbl(2, 0))) = 0) Then
					xItemKigyoR_Disp = xNull
				Else
					If Trim(xDataTbl(3, 0)) = "0" Then
						xKigyoR_NM = "WK_企業_R.企業名称"
						xItemKigyoR_Disp = xItemKigyoR_Disp + " + WK_企業_R.企業名称"
					Else
						xKigyoR_NM = "WK_企業_R.企業略称"
						xItemKigyoR_Disp = xItemKigyoR_Disp + " + WK_企業_R.企業略称"
					End If
				End If
			End If
	End Select
	
	'左右の企業CDが同じ場合、右の企業名は非表示
	If xItemKigyoR_Disp <> xNull Then
		xItemKigyoR_Disp = " CASE WHEN WK_企業_L.企業CD = WK_企業_R.企業CD THEN NULL ELSE " & xItemKigyoR_Disp & " END "
	End If
	
	'結合SQLの作成
	xSql = ""
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗 WK_店舗"
	xSql = xSql & "    ON " & xTableName1 & ".企業CD = WK_店舗.企業CD"
	'              左側表示企業情報の取得JOIN
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業 WK_企業_L"
	If vUserKbn <> "4" Then
		'店舗ﾕｰｻﾞ以外の場合
		Select Case Right(Trim(CStr(SESSION("PROCID"))), 1)
			Case "0"	'通常
				xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_L.企業CD"
			Case Else
				xSql = xSql & "    ON WK_企業_L.企業CD = " & vKigyoCd
		End Select
	Else
		'店舗ﾕｰｻﾞの場合
		If xblnZeeTenpo Then
			xSql = xSql & "    ON CASE WHEN WK_店舗.真FC区分 = 0"
			xSql = xSql & "            THEN WK_店舗.企業CD"
			xSql = xSql & "            ELSE WK_店舗.FCｵｰﾅｰ企業CD"
			xSql = xSql & "        END = WK_企業_L.企業CD"
		Else
			xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_L.企業CD"
		End If
	End If
	'              右側表示企業情報の取得JOIN
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業 WK_企業_R"
	If vUserKbn <> "4" Then
		'店舗ﾕｰｻﾞ以外の場合
		xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_R.企業CD"
	Else
		'店舗ﾕｰｻﾞの場合
		If xblnZarTenpo Then
			'ｻﾞｰ店舗の場合
			xSql = xSql & "    ON CASE WHEN WK_店舗.真FC区分 = 0"
			xSql = xSql & "            THEN WK_店舗.企業CD"
			xSql = xSql & "            ELSE WK_店舗.FCｻﾞｰ企業CD"
			xSql = xSql & "        END = WK_企業_R.企業CD"
		Else
			xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_R.企業CD"
		End If
	End If
	
		xSql = xSql & "   Where " & xTableName1 & ".SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   and " & xTableName1 & ".作成日時  = '" & agstrDateTime & "'"
		xSql = xSql & "   group by 	 SESSIONID, 作成日時 "

		xSql2 = ""	
		xSql2 = xSql2 & "UPDATE SVA_商品別売上推移表 set "
		xSql2 = xSql2 & " 企業CDL=WK_企業CDL"
		xSql2 = xSql2 & ",企業名称L=WK_企業名称L"
		if xItemKigyoR_Disp <> xNull then
			xSql2 = xSql2 & ",企業名称R=WK_企業名称R"
		end if
		
		xSql2 = xSql2 & " FROM ("
		xSql2 = xSql2 & " select SESSIONID,作成日時,WK_TBL.企業CD"
		xSql2 = xSql2 & "," & xItemKigyoL_CD & " WK_企業CDL"

		xSql2 = xSql2 & "," & xItemKigyoL_NM & " WK_企業名称L"
		if xItemKigyoR_Disp <> xNull then
			xSql2 = xSql2 & "," & xItemKigyoR_Disp & " WK_企業名称R"
		end if

		xSql2 = xSql2 & " from SVA_商品別売上推移表 " & xTableName1 & " "
		xSql2 = xSql2 & xSql
		
		xSql2 = xSql2 & " 	," & xTableName1 & ".企業CD "
		xSql2 = xSql2 & " 	,WK_企業_L.企業CD " 
		if xItemKigyoL_NM <> xNull then
			xSql2 = xSql2 & " 	," & xKigyoL_NM
		end if
		if xItemKigyoR_Disp <> xNull then
			xSql2 = xSql2 & " 	,WK_企業_R.企業CD "
			xSql2 = xSql2 & " 	," & xKigyoR_NM
		end if
		
		xSql2 = xSql2 & ") " & xTableName2 & " "

		xSql2 = xSql2 & " WHERE " & xTableName2 & ".SESSIONID=SVA_商品別売上推移表.SESSIONID"
		xSql2 = xSql2 & "   and " & xTableName2 & ".作成日時= SVA_商品別売上推移表.作成日時"
		xSql2 = xSql2 & "   and " & xTableName2 & ".企業CD=SVA_商品別売上推移表.企業CD"
		xSql2 = xSql2 & "   and SVA_商品別売上推移表.SESSIONID = '" & apstrSessionID & "'"
		xSql2 = xSql2 & "   and SVA_商品別売上推移表.作成日時  = '" & agstrDateTime & "'"
		
		objConn.execute xSql2,xCnt
					
		if err<>0 then
			call csOutputLogTxt(err.number, "cfGetRptDispConfKigyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
			call asErrorHTML(99)
			exit function
		end if
	
	'正常終了
	cfGetRptDispConfKigyo = True
End Function
%>
