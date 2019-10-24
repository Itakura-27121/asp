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
<!--#include FILE="../../common/CfxIE.inc"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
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
	parent.fraCommand.imgGraph.disabled=false;
	parent.fraCommand.imgGraph.src="../images/graph.gif";
}
-->
</script>
<%

dim Fnm
Dim aglngKigyoCd				'所属企業コード
Dim apstrTenpoCd				'店舗CD
Dim apstrKigyoKbn				'企業区分
Dim agintJyoken					'検索条件
Dim agstrTenponm				'店舗名
Dim agstrTenpoData				'店舗選択ﾃﾞｰﾀ(一次元配列)
Dim agstrDateF					'対象日FROM
Dim agstrDateT					'対象日TO
Dim agstrDateF_ZEN				'前年対象日FROM
Dim agstrDateT_ZEN				'前年対象日TO
Dim agstrHeader					'対象日ﾍｯﾀﾞ
Dim agstrMeisaiTenpo			'店舗ｺｰﾄﾞｽﾄｱﾄﾞ用
Dim agintSort					'ｿｰﾄ順
Dim apstrUriage					'表示金額(1:純売上 2:総売上)
Dim agstrSql					'SQL文

Dim agstrSearch					'検索条件(グラフタイトル表示)

Dim agintYear					'対象年
Dim agintNendoFlg				'年度ﾌﾗｸﾞ
Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
Dim agstrSyu_Syonichi			'週初日
Dim agstrSyu_Yobi				'週初曜日

Dim agintEditFlg				'検索結果表示方法

Const agHYOJI_GRAPH   = "1"		'検索結果表示：グラフ
Const agHYOJI_PREVIEW = "2"		'検索結果表示：プレビュー

Dim agstrTblData()				'日別客層検索結果データ
Dim aglngTotalData				'日別客層検索データ総数
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ

const apintTHISYEAR = 0
const apintLASTYEAR = 1
'---ins-sta Rev 1.2.0 by にしむら
dim agstrGrfTitle				'グラフタイトル
'---ins-end Rev 1.2.0

Dim apTaisyoKigyo()
CONST COL_KIGYO=0
CONST COL_TENPO=1
CONST COL_NENDOFLG=2
CONST COL_GATSUDOFLG=3
CONST COL_SYU_SYONICHI=4
CONST COL_SYU_YOBI=5
CONST COL_KESSANBI = 6
CONST COL_MAX=6
Dim apintIndex		'ﾙｰﾌﾟｶｳﾝﾀ

Dim apstrSysDate
Dim agstrSyuCdF					'対象日FROM
Dim agstrSyuCdT					'対象日TO
Dim agstrSyuCdF_ZEN				'前年対象日FROM
Dim agstrSyuCdT_ZEN				'前年対象日TO

Dim apblnFlgOutputSumKigyo		'企業総合計出力フラグ

Dim agintWeekPerPage				'グラフ１ページ表示列数

call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 中本
'*  更新履歴  : 2009/07/14 Rev 9.7.14 日付指定対応 FC対応 ｽﾄｱﾄﾞ廃止　by 大庭
'*	更新履歴　: 2011/02/14 Rev 11.2.14 総売上表示対応 by 神田
'************************************************************************
	Dim apintError		'ｴﾗｰｺｰﾄﾞ
	Dim apintExistFlg	'明細存在ﾌﾗｸﾞ
	Dim apstrDateF_Last	'前年度対象期間開始日
	Dim apstrDateT_Last	'前年度対象期間終了日

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
'☆☆☆☆　Status表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
	call csSetPGSTATUS_Bar(1)
'☆☆☆☆　Status表示　☆☆☆☆	
	apstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))				'店舗CD
	apstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))				'企業区分
	
	'企業CD
	aglngKigyoCd		= Request("hidKigyoCd")
	'ｿｰﾄ順
	agintSort			= Request("rdoSort")
	'表示金額
	apstrUriage			= Cstr(Trim(Request("rdoUriage")))
	'検索条件
	agintJyoken			= Request("rdoJyoken")
	'対象年	
	agintYear			= Request("TaisyoYear")
	'月度ﾌﾗｸﾞ、年度ﾌﾗｸﾞ
	agintNendoFlg		= Request("hidNendoFlg")
	agintGetudoFlg		= Request("hidGetudoFlg")
	'週初日、週初曜日
	agstrSyu_Syonichi	= Request("hidSyu_Syonichi")
	agstrSyu_Yobi		= Request("hidSyu_Yobi")

	'検索結果表示方法	
	agintEditFlg		= Request("hidEditFlg")	

	agintWeekPerPage     = CInt(Trim(CStr(Request("selWeekPerPage"))))	'1頁表示日数(グラフのみ利用)

	'作成日時ｾｯﾄ
	apstrSysDate = cfSetDatetime()

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(true,apstrSysDate)
	end if


	if (agintEditFlg = agHYOJI_PREVIEW) then 
		'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
'		call csClrRPTSTATUS()
		'帳票作成処理開始ﾒｯｾｰｼﾞ表示
'		call csSetRPTSTATUS()
	end if	
	
	'対象企業、店舗取得
	if afGetTaisyoTenpo(apTaisyoKigyo) = false then
		call asErrorHTML
		exit sub	
	end if
	
''	apstrSysDate = cfSetDatetime()
	
	'対象企業分ループ
	for apintIndex = 0 to ubound(apTaisyoKigyo,2)
	
		'日付ﾃﾞｰﾀｹﾞｯﾄ
		Call asGetHiduke
	
		if afMkWkTbl(apstrSysDate) = false then
			call asErrorHTML
			exit sub
		end if
	next
		
	If agintEditFlg = 1 Then
		'『グラフ』押下時、グラフ用データの出力
			'出力対象企業が一つだけ、または複数でも企業計出力が可能な場合のみデータを作成
			If (afInsertWkData_Graph() = False) Then
				Call cfCloseDatabase
				Call asErrorHTML()
				Exit Sub
			End If
	End If
	
'☆☆☆☆　Status表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆☆　Status表示　☆☆☆☆

	'検索結果表示
	if agintEditFlg = agHYOJI_GRAPH then	
		'「グラフ」押下時
		if (afGraphHTML=false) then
			call asErrorHTML
			exit sub
		end if
	else	
		'「プレビュー」押下時
		if (afOpenRpt=false) then
			call asErrorHTML
			exit sub
		end if
	end if

end sub
%>
<%
function afGetTaisyoTenpo(apTaisyoKigyo)
'************************************************************************
'*  関数名　　: Sub afGetTaisyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付ｹﾞｯﾄ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2009/07/14 Rev 9.7.14 日付指定対応 FC対応　by 大庭
'*	更新履歴  : 2010/02/09 Rev 10.2.9 SVR対応 by 田中
'************************************************************************
Dim xTemp
Dim xTempS
Dim xTempArray()
Dim xCnt
Dim xIdx
Dim xIdxK
Dim xIdxS
Dim xOldKigyo
Dim xSql
dim xTenpoAll

afGetTaisyoTenpo=false

	apblnFlgOutputSumKigyo = False

	'☆☆☆☆　Status表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
	'☆☆☆☆　Status表示　☆☆☆☆
	if instr(request("selTenpo"),"NOSELECT")>0 then
		call cfConnectDatabase	'DB接続
		If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), xTenpoAll, True, True, "", False) Then
			'エラー
			agintError = 99
			Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):店舗CSV取得ｴﾗｰ(" & err.Description & ")", "Error","gar190")
			Exit Function
		end if
		call cfCloseDatabase  '接続解除
		xTenpoAll = CStr(Replace(xTenpoAll, "'", ""))
	end if
	
	select case UCASE(SESSION("PROCID"))
	case "GAR190"
		Redim preserve apTaisyoKigyo(COL_MAX,0)
			
		apTaisyoKigyo(COL_KIGYO,0)=aglngKigyoCd
		if instr(request("selTenpo"),"NOSELECT")>0 then
			apTaisyoKigyo(COL_TENPO,0)=xTenpoAll
		else
			apTaisyoKigyo(COL_TENPO,0)=Request("selTenpo")
		end if
		apTaisyoKigyo(COL_NENDOFLG,0)=Request("hidNendoFlg")
		apTaisyoKigyo(COL_GATSUDOFLG,0)=Request("hidGetudoFlg")
		apTaisyoKigyo(COL_SYU_SYONICHI,0)=Request("hidSyu_Syonichi")
		apTaisyoKigyo(COL_SYU_YOBI,0)=Request("hidSyu_Yobi")
		apTaisyoKigyo(COL_KESSANBI,0)= right("0" & Request("hidKessanM"),2) & "/" &  right("0" & Request("hidKessanD"),2) 

	case "GAR191","GAR192"
		if instr(request("selTenpo"),"NOSELECT")>0 then
			if request("selKigyo")="0" then
			'企業=選択なし　店舗=選択なし
				xTemp=split(xTenpoAll,",")
			else
			'企業=選択あり　店舗=選択なし
				xTempS=split(xTenpoAll,",")
				xIdxK=0
				for xIdxS = 0 to ubound(xTempS)
					'選択企業にマッチするもののみ配列に移す
					if clng(left(xTempS(xIdxS),8))=clng(request("selKigyo")) or _
					   clng(request("selKigyo"))=0 and clng(left(xTempS(xIdxS),8))=clng(aglngKigyoCd) then '自企業
					
						if xIdxK = 0 then
							xTemp=split(xTempS(xIdxS))
						else
							Redim preserve xTemp(xIdxK)
							xTemp(xIdxK)=xTempS(xIdxS)
						end if
						xIdxK = xIdxK + 1
					end if
				next
			end if
		else
			'店舗選択あり
			xTemp=split(request("selTenpo"),", ")
		end if
		
		'店舗選択なし
		if instr(request("selTenpo"),"NOSELECT")>0 then
			apblnFlgOutputSumKigyo = true
		end if
		xOldKigyo=""
		xIdxK=0
		for xIdx=0 to ubound(xTemp)
					
			if trim(xOldKigyo) <> trim(left(xTemp(xIdx),8)) then
			'企業ブレイク
				Redim preserve apTaisyoKigyo(COL_MAX,xIdxK)
						
				if clng(left(xTemp(xIdx),8))=0 then
					'自企業のとき
					apTaisyoKigyo(COL_KIGYO,xIdxK)=aglngKigyoCd
					apTaisyoKigyo(COL_NENDOFLG,xIdxK)=Request("hidNendoFlg")
					apTaisyoKigyo(COL_GATSUDOFLG,xIdxK)=Request("hidGetudoFlg")
					apTaisyoKigyo(COL_SYU_SYONICHI,xIdxK)=Request("hidSyu_Syonichi")
					apTaisyoKigyo(COL_SYU_YOBI,xIdxK)=Request("hidSyu_Yobi")
					apTaisyoKigyo(COL_KESSANBI,xIdxK)=right("0" & Request("hidKessanM"),2) & "/" &  right("0" & Request("hidKessanD"),2) 
				else
					'自企業以外のとき
					apTaisyoKigyo(COL_KIGYO,xIdxK)=clng(left(xTemp(xIdx),8))
					xSql = "select 年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,週初日,週初曜日,決算月,決算日 from M_企業 WHERE 企業CD=" & clng(left(xTemp(xIdx),8))
					if cfMkArraySearchData(xSql,xCnt,xTempArray,True) <> SQL_SUCCESS then
						call csOutputLogTxt(err.number, "afGetTaisyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
						agintError = SQL_NG
						exit function
					end if
							
					apTaisyoKigyo(COL_NENDOFLG,xIdxK)=xTempArray(0,0)
					apTaisyoKigyo(COL_GATSUDOFLG,xIdxK)=xTempArray(1,0)
					apTaisyoKigyo(COL_SYU_SYONICHI,xIdxK)=xTempArray(2,0)
					apTaisyoKigyo(COL_SYU_YOBI,xIdxK)=xTempArray(3,0)
					apTaisyoKigyo(COL_KESSANBI,xIdxK)=right("0" & xTempArray(4,0),2) & "/" & right("0" & xTempArray(5,0),2) 
							
				end if	
				xOldKigyo=apTaisyoKigyo(COL_KIGYO,xIdxK)
				xIdxK = xIdxK + 1
			end if

			'店舗CD集約
 			if trim(apTaisyoKigyo(COL_TENPO,xIdxK-1)) = "" then
 				apTaisyoKigyo(COL_TENPO,xIdxK-1) = clng(right(xTemp(xIdx),4))
 			else
 				apTaisyoKigyo(COL_TENPO,xIdxK-1) = apTaisyoKigyo(COL_TENPO,xIdxK-1) & "," & clng(right(xTemp(xIdx),4))
			end if	
				
		next
	case "GAR193"
		'店舗選択なし
		if instr(request("selTenpo"),"NOSELECT")>0 then
			xTemp=split(xTenpoAll,",")
			apblnFlgOutputSumKigyo = true
		else
			'店舗選択あり
			xTemp=split(request("selTenpo"),", ")
		end if
		
		xOldKigyo=""
		xIdxK=0
		for xIdx=0 to ubound(xTemp)
					
			if trim(xOldKigyo) <> trim(left(xTemp(xIdx),8)) then
			'企業ブレイク
				Redim preserve apTaisyoKigyo(COL_MAX,xIdxK)
						
				if clng(left(xTemp(xIdx),8))=0 then
					'自企業のとき
					apTaisyoKigyo(COL_KIGYO,xIdxK)=aglngKigyoCd
					apTaisyoKigyo(COL_NENDOFLG,xIdxK)=Request("hidNendoFlg")
					apTaisyoKigyo(COL_GATSUDOFLG,xIdxK)=Request("hidGetudoFlg")
					apTaisyoKigyo(COL_SYU_SYONICHI,xIdxK)=Request("hidSyu_Syonichi")
					apTaisyoKigyo(COL_SYU_YOBI,xIdxK)=Request("hidSyu_Yobi")
					apTaisyoKigyo(COL_KESSANBI,xIdxK)=right("0" & Request("hidKessanM"),2) & "/" &  right("0" & Request("hidKessanD"),2) 
				else
					'自企業以外のとき
					apTaisyoKigyo(COL_KIGYO,xIdxK)=clng(left(xTemp(xIdx),8))
					xSql = "select 年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,週初日,週初曜日,決算月,決算日 from M_企業 WHERE 企業CD=" & clng(left(xTemp(xIdx),8))
					if cfMkArraySearchData(xSql,xCnt,xTempArray,True) <> SQL_SUCCESS then
						call csOutputLogTxt(err.number, "afGetTaisyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
						agintError = SQL_NG
						exit function
					end if
							
					apTaisyoKigyo(COL_NENDOFLG,xIdxK)=xTempArray(0,0)
					apTaisyoKigyo(COL_GATSUDOFLG,xIdxK)=xTempArray(1,0)
					apTaisyoKigyo(COL_SYU_SYONICHI,xIdxK)=xTempArray(2,0)
					apTaisyoKigyo(COL_SYU_YOBI,xIdxK)=xTempArray(3,0)
					apTaisyoKigyo(COL_KESSANBI,xIdxK)=right("0" & xTempArray(4,0),2) & "/" & right("0" & xTempArray(5,0),2) 
							
				end if	
				xOldKigyo=apTaisyoKigyo(COL_KIGYO,xIdxK)
				xIdxK = xIdxK + 1
			end if

			'店舗CD集約
 			if trim(apTaisyoKigyo(COL_TENPO,xIdxK-1)) = "" then
 				apTaisyoKigyo(COL_TENPO,xIdxK-1) = clng(right(xTemp(xIdx),4))
 			else
 				apTaisyoKigyo(COL_TENPO,xIdxK-1) = apTaisyoKigyo(COL_TENPO,xIdxK-1) & "," & clng(right(xTemp(xIdx),4))
			end if	
		next
	end select

	

afGetTaisyoTenpo=true

end function
%>

<%
Sub asGetHiduke
'************************************************************************
'*  関数名　　: Sub asGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付ｹﾞｯﾄ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/10/16 Ver 001 版数を001とする  by 中本
'*  更新履歴  : 2009/07/14 Rev 9.7.14 日付指定対応 FC対応　by 大庭
'************************************************************************

	'対象期間指定
	if trim(request("rdoHyoji")) = "1" then
		call asEditTaishoKikan(agstrDateF,agstrDateT,0)
		call asEditTaishoKikan(agstrDateF_ZEN,agstrDateT_ZEN,1)
		
		agstrSyuCdF=cfGetWeekCd(agstrDateF,cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
		agstrSyuCdT=cfGetWeekCd(agstrDateT,cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
		agstrSyuCdF_ZEN=cfGetWeekCd(agstrDateF_ZEN,cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
		agstrSyuCdT_ZEN=cfGetWeekCd(agstrDateT_ZEN,cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
	else
		call asEditTaishoKikanByDate()
	end if


	'☆☆☆☆　Status表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
	'☆☆☆☆　Status表示　☆☆☆☆

end Sub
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
'*  更新履歴　: 2001/10/16 Ver 001 版数を001とする  by 中本
'*          　: 2009/04/28 Ver 002 帳票の企業名称をM_企業の企業略称に変更 By 鈴木
'*	更新履歴　: 2010/02/09 Rev 10.2.9 SVF対応 by 田中
'************************************************************************
dim apstrSql				'検索SQL文
dim apstrSql_GK				'検索SQL文
Dim apintGoukeiFLG			'合計ﾌﾗｸﾞ
Dim apintErr				'ｴﾗｰｺｰﾄﾞ
Dim apobjCommand			'ｺﾏﾝﾄﾞ
Dim apstrTenpoData			'指定店舗を0編集してつなげたもの

Dim apstrSelTenpo			'指定店舗
Dim apstrSelTenpo_Array		'指定店舗
Dim apintIdx				'ﾙｰﾌﾟｶｳﾝﾀ
'Dim apstrSysDate			'ｼｽﾃﾑ日付
Dim xobjSvf					'帳票エンジン

	afOpenRpt = false

	'作成日時ｾｯﾄ
	'apstrSysDate = cfSetDatetime()

	'明細ｾｯﾄ
	apstrSelTenpo	= replace(Request("selTenpo")," ","")
	apstrSelTenpo_Array  = split(cstr(apstrSelTenpo),",",-1,1)

	agstrMeisaiTenpo = ""
	apintGoukeiFLG = 0
	if apstrSelTenpo="" then
		agstrMeisaiTenpo = right("0000" & Request("hidTenpoData"),4)	
	ELSE
		if apstrSelTenpo_Array(0) = "NOSELECT" then
			agstrMeisaiTenpo = "NOSELECT"
			apintGoukeiFLG = 1	'合計ﾌﾗｸﾞｾｯﾄ
		else		
			for apintIdx = 0 to ubound(apstrSelTenpo_Array)
				agstrMeisaiTenpo = agstrMeisaiTenpo & right("0000" & apstrSelTenpo_Array(apintIdx),4)
			next
		end if	
	end if

'[del-sta]2009/07/15 by Oba　企業ループの中に移動	
	'------------------------------------------------------------------------	
	'該当ﾃﾞｰﾀをWKﾃｰﾌﾞﾙに登録
	'------------------------------------------------------------------------	
'	if afMkWkTbl(apstrSysDate) = false then exit function	
'[del-end]2009/07/15 by Oba　

	'------------------------------------------------------------------------	
	'WKﾃｰﾌﾞﾙより該当ﾃﾞｰﾀ取得
	'------------------------------------------------------------------------	
	'SQL文作成
	apstrSql = afMakeSql(0,apstrSysDate)	
	'DB接続
	call cfConnectDatabase
	'SQL実行
    objRS.Open apstrSql,objConn
    
    if objRS.eof or objRS.bof then	'該当データ無し
		objRs.close			  
		call cfCloseDatabase  '接続解除
		agintError = SQL_DATA_NONE
		exit function
	end if
	
	objRs.close


	if apintGoukeiFLG = 1 then	'全店舗指定のとき
		if afMkWkTblGokei = false then exit function	

'		'SQL文作成
'		apstrSql_GK = afMakeSql(apintGoukeiFLG,apstrSysDate)	
'		'DB接続
'		call cfConnectDatabase
'		'SQL実行
'		objRS.Open apstrSql_GK,objConn
 '   
'		if objRS.eof or objRS.bof then	'該当データ無し
'			objRs.close			  
'			call cfCloseDatabase  '接続解除
'			agintError = SQL_DATA_NONE
'			exit function
'		end if
'	
'		objRs.close
'
'		'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
'		call cfCloseDatabase
	end if
	
	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase	
	'SVF作成
	'★★★★ここから★★★★★
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar190.xml"
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	Select Case agintSort
		Case 1
			xobjSvf.AddItemAssign "順番名", "週順"
		Case 2
			xobjSvf.AddItemAssign "順番名", "金額順"
		Case 3
			xobjSvf.AddItemAssign "順番名", "客数順"
	End Select
	xobjSvf.AddItemAssign "表示金額",apstrUriage
	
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
function afGetGraphData()
'************************************************************************
'*  関数名　　: function afGetGraphData() 
'*  版数　　　: 001
'*  機能概要　: A_日別売上Fよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by 中本
'************************************************************************
	dim apstrSql				'検索SQL文
	Dim apintGoukeiFLG			'合計ﾌﾗｸﾞ
	Dim apintErr				'ｴﾗｰｺｰﾄﾞ
	Dim apobjCommand			'ｺﾏﾝﾄﾞ
	Dim apstrTenpoData			'指定店舗を0編集してつなげたもの
	Dim apstrSelTenpo			'指定店舗
	Dim apstrSelTenpo_Array		'指定店舗
	Dim apintIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	'Dim apstrSysDate			'ｼｽﾃﾑ日付

	afGetGraphData = false

	'作成日時ｾｯﾄ
	'apstrSysDate = cfSetDatetime()

	'明細ｾｯﾄ
	apstrSelTenpo	= replace(Request("selTenpo")," ","")
	apstrSelTenpo_Array  = split(cstr(apstrSelTenpo),",",-1,1)

	agstrMeisaiTenpo = ""
	if apstrSelTenpo="" then
		agstrMeisaiTenpo = right("0000" & Request("hidTenpoData"),4)	
	ELSE
'-------- Del 2001/11/29 Hayashida -S-
'		for apintIdx = 0 to ubound(apstrSelTenpo_Array)
'			agstrMeisaiTenpo = agstrMeisaiTenpo & right("0000" & apstrSelTenpo_Array(apintIdx),4)
'		next
'-------- Del 2001/11/29 Hayashida -E-

'-------- Ins 2001/11/29 Hayashida -S-
		if apstrSelTenpo_Array(0) = "NOSELECT" then
			agstrMeisaiTenpo = "NOSELECT"
			apintGoukeiFLG = 1	'合計ﾌﾗｸﾞｾｯﾄ
		else		
			for apintIdx = 0 to ubound(apstrSelTenpo_Array)
				agstrMeisaiTenpo = agstrMeisaiTenpo & right("0000" & apstrSelTenpo_Array(apintIdx),4)
			next
			
			'複数店舗選択のとき、複数店舗を加算したものを表示する
			if ubound(apstrSelTenpo_Array) > 0 then
				apintGoukeiFLG = 1	'合計ﾌﾗｸﾞｾｯﾄ
			end if
			
		end if	
'-------- Ins 2001/11/29 Hayashida -E-

	end if
	
'-------- Del 2001/11/29 Hayashida -S-
	'apintGoukeiFLG = 0
'-------- Del 2001/11/29 Hayashida -E-
	
	'[del-sta]2009/07/15 by Oba　企業ループの中に移動
	'------------------------------------------------------------------------	
	'該当ﾃﾞｰﾀをWKﾃｰﾌﾞﾙに登録
	'------------------------------------------------------------------------	
'	if afMkWkTbl(apstrSysDate) = false then exit function
	'[del-end]2009/07/15 by Oba	

	'------------------------------------------------------------------------	
	'WKﾃｰﾌﾞﾙより該当ﾃﾞｰﾀ取得
	'------------------------------------------------------------------------	
	'SQL文作成
	apstrSql = afMakeSql(apintGoukeiFLG,apstrSysDate)
	
	'検索データの取得
	agintError = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,True)
	
	select case agintError	
	case SQL_DATA_NONE,SQL_DATA_DEL,SQL_NG
	'該当データ無し時、他ユーザからのデータ削除時、エラー時の処理
		exit function
	case else
	'HTML文作成
		call csChartColorChange
		call asEditHTML_Graph
	end select

	afGetGraphData = true
	
end function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	
	'エラー分別
	select case agintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_NG
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
		case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case ELSE
			apstrMsg = "WKテーブルの作成に失敗しました"
	end select
	
	'HTML作成
%>
<%	if (agintEditFlg = agHYOJI_PREVIEW) then %>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body onload="ajPrevOn()">
<%	else%>
		<body onload="ajPrevOn()">
<%	end if%>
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
Function afMakeSql(apGKFlg,apstrSysDate)
'************************************************************************
'*  関数名　　: Function afMakeSql(apGKFlg)
'*  版数　　　: 001
'*  機能概要　: SQL作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/16 Ver 001 版数を001とする  by 中本
'*  更新履歴  : 2009/07/14 Rev 9.7.14 日付指定対応 FC対応 ｽﾄｱﾄﾞ廃止　by 大庭
'*	更新履歴  : 2010/02/09 Rev 10.2.9 SVF対応 by 田中
'************************************************************************
Dim apstrSql	'検索SQL文

	apstrSql = ""
	apstrSql = apstrSql & "SELECT *"
	apstrSql = apstrSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	apstrSql = apstrSql & "     ,CASE WHEN 企業CD=" & aglngKigyoCd & " then 0 else 企業CD end AS SORT企業CD "
	apstrSql = apstrSql & "  FROM SVA_週別予算実績表"
	apstrSql = apstrSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	apstrSql = apstrSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	apstrSql = apstrSql & " ORDER BY"
	apstrSql = apstrSql & "       SORT企業CD asc"
	apstrSql = apstrSql & "     , 店舗CD asc"
		select case agintsort
		case "1"	'週順
			apstrSql = apstrSql & ",週CD asc" 
		case "2"	'金額順
			apstrSql = apstrSql & ",実績金額 desc,実週CD asc" 
		case "3"	'客数順
			apstrSql = apstrSql & ",実績客数 desc,実週CD asc" 
		end select

	afMakeSql = apstrSql

end function
%>

<%
sub asSetFont(apstrNm,apintSize,apblnBold)
'************************************************************************
'*  関数名　　: sub asSetFont()
'*  版数　　　: 001
'*  機能概要　: グラフのフォントの設定
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/26 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim Font

	Set Font = apstrNm 
	Font.Name = "ＭＳ Ｐゴシック"
	Font.Charset = 128 '日本語を設定
	Font.Size = apintSize
	Font.Bold = apblnBold

end sub
%>

<%
sub asEditTaishoKikan(apstrDateF,apstrDateT,apintYearFlg)
'************************************************************************
'*  関数名　　: sub asEditTaishoKikan(apstrDateF,apstrDateT,apintYearFlg)
'*  版数　　　: 001
'*  機能概要　: 開始日付と終了日付を取得
'*  戻り値　　: apstrDateF:開始日付(yyyy/mm/dd), apstrDateT:終了日付(yyyy/mm/dd)
'*　　　　　　: apintYearFlg:対象期間　0:今年　1:前年
'*  備考　　　:
'*  更新履歴  : 2009/07/14 Rev 9.7.14 日付指定対応 FC対応 ｽﾄｱﾄﾞ廃止　by 大庭
'*　更新履歴　: 2011/02/14 Rev 11.2.14 対象年取得を修正 by 神田
'************************************************************************
Dim apstrY
Dim apstrM
Dim apstrD
Dim apintSyoYobi
Dim apstrDateF_Next		'翌年の週初日（暦上）

Dim apintYear

	'対象年
''	apintYear = cint(agintYear)-cint(agintNendoFlg)-apintYearFlg　年度ﾌﾗｸﾞは引継項目でなく、各企業の値を用いるように修正
	apintYear = cint(agintYear)-cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex))-apintYearFlg

	'週初日
	apintSyoYobi = weekday(apintYear & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))
	
	'対象期間の開始日を求める
	if cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)) = apintSyoYobi then	
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		apstrY = apintYear
		apstrM = Left(apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),2)
		apstrD = Right(apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),2)
	else
		'<>の場合、週初曜日の日付を開始日に
		if cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)) < apintSyoYobi then	
			'週初曜日<週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,apintYear & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex)))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,apintYear & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,apintYear & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
		else
			'週初曜日>週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi+(7-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex))))*-1,apintYear & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex)))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi+(7-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex))))*-1,apintYear & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi+(7-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex))))*-1,apintYear & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
		end if			
	end if
	
	apstrDateF = apstrY & "/" & apstrM & "/" & apstrD

	'翌年の週初日を求める
	apintSyoYobi = weekday(apintYear+1 & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))
	
	'対象期間の開始日を求める
	if cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)) = apintSyoYobi then	
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		apstrY = apintYear+1
		apstrM = Left(apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),2)
		apstrD = Right(apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),2)
	else
		'<>の場合、週初曜日の日付を開始日に
		if cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)) < apintSyoYobi then	
			'週初曜日<週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,apintYear+1 & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex)))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,apintYear+1 & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,apintYear+1 & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
		else
			'週初曜日>週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi+(7-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex))))*-1,apintYear+1 & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex)))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi+(7-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex))))*-1,apintYear+1 & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi+(7-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex))))*-1,apintYear+1 & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
		end if			
	end if

	apstrDateF_Next = apstrY & "/" & apstrM & "/" & apstrD
	
	'翌年の週初日から対象期間の終了日を求める
	apstrY = Datepart("yyyy",Dateadd("d",-1,apstrDateF_Next))
	apstrM = right("00" & Datepart("m",Dateadd("d",-1,apstrDateF_Next)),2)
	apstrD = right("00" & Datepart("d",Dateadd("d",-1,apstrDateF_Next)),2)
	
	apstrDateT = apstrY & "/" & apstrM & "/" & apstrD
	
	
	
end sub
%>

<%
sub asEditTaishoKikanByDate()
'************************************************************************
'*  関数名　　: sub asEditTaishoKikanByDate()
'*  版数　　　: 001
'*  機能概要　: 開始日付と終了日付を取得
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴  : 2009/07/14 Rev 9.7.14 日付指定対応 FC対応 ｽﾄｱﾄﾞ廃止　by 大庭
'************************************************************************
Dim apstrY
Dim apstrM
Dim apstrD	
Dim xStartDate
Dim xStartDateYoubi
Dim xSyuCD

Dim apintYear

	'当年--------------------------------------

	'期間開始日を取得
	xStartDate= cint(request("selTaisyoDateY")) & _
				"/" & right("0" & request("selTaisyoDateM"),2) & _
				"/" & right("0" & request("selTaisyoDateD"),2)
				
	xStartDateYoubi = weekday(xStartDate)

	apstrY = Datepart("yyyy",Dateadd("d",(xStartDateYoubi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xStartDate))
	apstrM = right("00" & Datepart("m",Dateadd("d",(xStartDateYoubi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xStartDate)),2)
	apstrD = right("00" & Datepart("d",Dateadd("d",(xStartDateYoubi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xStartDate)),2)

	agstrDateF = apstrY & "/" & apstrM & "/" & apstrD

	
	'期間終了日を取得
	xStartDate = Dateadd("YYYY",1,xStartDate)
	
	xStartDateYoubi = weekday(xStartDate)
	
	apstrY = Datepart("yyyy",Dateadd("d",(xStartDateYoubi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1-1,xStartDate))
	apstrM = right("00" & Datepart("m",Dateadd("d",(xStartDateYoubi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1-1,xStartDate)),2)
	apstrD = right("00" & Datepart("d",Dateadd("d",(xStartDateYoubi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1-1,xStartDate)),2)
	
	agstrDateT = apstrY & "/" & apstrM & "/" & apstrD


	'期間開始日、終了日から当年の週CD(FROM-TO)取得	
	agstrSyuCdF=cfGetWeekCd(agstrDateF,cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
	agstrSyuCdT=cfGetWeekCd(agstrDateT,cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
	

	'前年--------------------------------------	
	
	'当年の週CD(FROM-TO)から前年の週CD(FROM-TO)を取得
	agstrSyuCdF_ZEN=clng(left(agstrSyuCdF,4))-1 & right(agstrSyuCdF,2)
	agstrSyuCdT_ZEN=clng(left(agstrSyuCdT,4))-1 & right(agstrSyuCdT,2)
	
	'週CDから前年の開始日、終了日を取得

	'とりあえず前年の同日の週CD取得
	xStartDate= cint(request("selTaisyoDateY")) - 1 & _
				"/" & right("0" & request("selTaisyoDateM"),2) & _
				"/" & right("0" & request("selTaisyoDateD"),2)	
		
	xSyuCD=cfGetWeekCd(xStartDate,cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))

	'取得した週CDとマッチするまでループ	
	if clng(xSyuCD)>clng(agstrSyuCdF_ZEN) then
		Do until clng(xSyuCD)<=clng(agstrSyuCdF_ZEN)
			'一週間前に移動
			xStartDate = format(dateadd("d",-7,xStartDate),"YYYY/MM/DD")
			xSyuCD=cfGetWeekCd(xStartDate,cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
		loop
	else
		Do until clng(xSyuCD)>=clng(agstrSyuCdF_ZEN)
			'一週間後に移動
			xStartDate = format(dateadd("d",7,xStartDate),"YYYY/MM/DD")
			xSyuCD=cfGetWeekCd(xStartDate,cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
		loop
	end if

	'週CDのマッチした日の曜日と週初曜日から、週初日（開始日）を取得
	xStartDateYoubi = weekday(xStartDate)

	apstrY = Datepart("yyyy",Dateadd("d",(xStartDateYoubi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xStartDate))
	apstrM = right("00" & Datepart("m",Dateadd("d",(xStartDateYoubi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xStartDate)),2)
	apstrD = right("00" & Datepart("d",Dateadd("d",(xStartDateYoubi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xStartDate)),2)

	agstrDateF_ZEN = apstrY & "/" & apstrM & "/" & apstrD

	
	'前年期間終了日を取得
	xStartDate = Dateadd("YYYY",1,xStartDate)
	
	xStartDateYoubi = weekday(xStartDate)
	
	apstrY = Datepart("yyyy",Dateadd("d",(xStartDateYoubi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1-1,xStartDate))
	apstrM = right("00" & Datepart("m",Dateadd("d",(xStartDateYoubi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1-1,xStartDate)),2)
	apstrD = right("00" & Datepart("d",Dateadd("d",(xStartDateYoubi-cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1-1,xStartDate)),2)
	
	agstrDateT_ZEN = apstrY & "/" & apstrM & "/" & apstrD

end sub
%>

<%
function afMkWkTbl(apstrSysDate)
'************************************************************************
'*  関数名　　: function afMkWkTbl() 
'*  版数　　　: 001
'*  機能概要　: WKﾃｰﾌﾞﾙ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by 中本
'*  更新履歴  : 2009/07/14 Rev 9.7.14 日付指定対応 FC対応 ｽﾄｱﾄﾞ廃止　by 大庭
'*	更新履歴　: 2010/02/09 Rev 10.2.9 表示フラグ対応 by 田中
'*　更新履歴　: 2011/02/14 Rev 11.2.14 
'************************************************************************
Dim apstrSql				'検索SQL文
Dim apstrSql_GK				'検索SQL文
Dim apintErr				'ｴﾗｰｺｰﾄﾞ
Dim apobjCommand			'ｺﾏﾝﾄﾞ
Dim apstrTenpoData			'指定店舗を0編集してつなげたもの

Dim apstrSelTenpo			'指定店舗
Dim apstrSelTenpo_Array		'指定店舗
Dim apintIdx				'ﾙｰﾌﾟｶｳﾝﾀ

Dim xTenpoArray()

Dim xSql
Dim xCnt
Dim xIdx
Dim xIdxSyu
Dim xSyuCd
Dim xSyuSyonichi
Dim xSyuSyonichi_ZEN
Dim xKikan
Dim xTaisyoTenpoCd
Dim xstrUriage				'表示金額("純売上" or "総売上")

Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
Dim xlngJskTenpoCnt
Dim xarrJskTenpoTbl()

	afMkWkTbl = false

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'DB接続
	call cfConnectDatabase

	'----------------------------------------------
	'　表示金額を設定
	'----------------------------------------------
	If apstrUriage = "2" Then
		xstrUriage = "総売上"
	Else
		xstrUriage = "純売上"
	End If

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aglngKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WA_対象店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		agintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar190")
		Exit Function
	End If

	'対象店舗のうち、ﾃﾞｰﾀのある店舗を取得
	xSql = "select A_日別売上F.店舗CD from A_日別売上F "
	xSql = xSql & " where A_日別売上F.企業CD=" & apTaisyoKigyo(COL_KIGYO,apintIndex)
	xSql = xSql & "   and A_日別売上F.店舗CD in (" & apTaisyoKigyo(COL_Tenpo,apintIndex) & ")"
	xSql = xSql & "   and (週CD between '" & agstrSyuCdF & "' and '" & agstrSyuCdT & "'"           '当年実績
	xSql = xSql & "     or 週CD between '" & agstrSyuCdF_ZEN & "' and '" & agstrSyuCdT_ZEN & "')"  '前年実績
	xSql = xSql & " UNION SELECT A_日別売上予算F.店舗CD from A_日別売上予算F"
	xSql = xSql & " where A_日別売上予算F.企業CD=" & apTaisyoKigyo(COL_KIGYO,apintIndex)
	xSql = xSql & "   and A_日別売上予算F.店舗CD in (" & apTaisyoKigyo(COL_Tenpo,apintIndex) & ")"
	xSql = xSql & "   and A_日別売上予算F.売上日 between '" & agstrDateF & "' and '" & agstrDateT & "'" '当年予算

	select case cfMkArraySearchData(xSql,xCnt,xTenpoArray,false)
	case SQL_DATA_NONE
		'agintError = SQL_DATA_NONE	
		afMkWkTbl = true
		exit function
		
	case SQL_NG
		call csOutputLogTxt(err.number, "afMkWkTbl(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		agintError = SQL_NG
		exit function
		
	case SQL_SUCCESS
		for xIdx = 0 to ubound(xTenpoArray,2)
			'対象店舗CDｶﾝﾏ編集
			if xIdx = 0 then
				xTaisyoTenpoCd = xTenpoArray(0,xIdx)
			else
				xTaisyoTenpoCd = xTaisyoTenpoCd & "," & xTenpoArray(0,xIdx)
			end if 
		next
	end select
	'☆☆☆☆　Status表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
	'☆☆☆☆　Status表示　☆☆☆☆	
	
	if trim(request("rdoHyoji")) = "1" then
		xKikan = "対象年 ： " & left(agintYear,4) & "年度　" 
	else
		xKikan = "対象期間 ： "
	end if
	xKikan = xKikan & left(agstrDateF,4) & "年" & mid(agstrDateF,6,2) & "月" & right(agstrDateF,2) & "日" & _
	         " ～ " & left(agstrDateT,4) & "年" & mid(agstrDateT,6,2) & "月" & right(agstrDateT,2) & "日" 
		
	
	'ﾃﾞｰﾀがあった店舗に対しては、全週CDのﾚｺｰﾄﾞを作成する（ﾃﾞｰﾀがない週のものも作成）
	xSyuCd = Clng(agstrSyuCdF)-1
	for xIdxSyu	= 0 to 54
		'最終週CDまできたら抜ける
		if clng(xSyuCd)>=clng(agstrSyuCdT) then
			exit for
		end if
			
		'週初日
		xSyuSyonichi=format(DATEADD("D",7*xIdxSyu,agstrDateF),"yyyy/mm/dd")
		'週CD
		if trim(request("rdoHyoji")) = "1" then '年度指定時、第1週からカウントアップ
			xSyuCd = clng(xSyuCd) + 1
		else									'日付指定時、週CD毎回取得（年度またぎ時にずれることを防ぐため）
			xSyuCd=cfGetWeekCd(xSyuSyonichi,cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
		end if
			
		'週初日(前年)
		xSyuSyonichi_ZEN=format(DATEADD("D",7*xIdxSyu,agstrDateF_ZEN),"yyyy/mm/dd")
			
		'ﾜｰｸ情報INSERT（週情報と、予算をまず登録）
		xSql = "INSERT INTO SVA_週別予算実績表("
		xSql = xSql & "  SESSIONID"
		xSql = xSql & " ,作成日時"
		xSql = xSql & " ,企業CD"
		xSql = xSql & " ,店舗CD"
		xSql = xSql & " ,店舗名称"
		xSql = xSql & "     , 企業CDL"
		xSql = xSql & "     , 企業名称L"
		xSql = xSql & "     , 企業名称R"
		xSql = xSql & " ,週CD"
		xSql = xSql & " ,週初日"
		xSql = xSql & " ,前年週初日"
		xSql = xSql & " ,予算客数"
		xSql = xSql & " ,予算金額"
		xSql = xSql & " ,実績客数"
		xSql = xSql & " ,実績金額"
		xSql = xSql & " ,前年実績客数"
		xSql = xSql & " ,前年実績金額"
		xSql = xSql & " ,実週CD"
		xSql = xSql & " ,対象期間"
		xSql = xSql & " )"
			
		xSql = xSql & " SELECT '" & Session.SessionID & "'"
		xSql = xSql & " ,'" & apstrSysDate & "'"
		xSql = xSql & " ,WA_対象店舗.企業CD"
		xSql = xSql & " ,WA_対象店舗.店舗CD"
	    xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
	    xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	    xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	    xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業表示R"
		xSql = xSql & " ,'" & right("0" & xIdxSyu+1,2) & "'"
		xSql = xSql & ",'" & right(xSyuSyonichi,5) & "'"
		xSql = xSql & " ,'" & right(xSyuSyonichi_ZEN,5) & "'"
		xSql = xSql & " ,isnull(予算客数,0)"
		xSql = xSql & " ,isnull(予算金額,0)"
		xSql = xSql & " ,0"
		xSql = xSql & " ,0"
		xSql = xSql & " ,0"
		xSql = xSql & " ,0"
		xSql = xSql & " ,'" & xSyuCd & "' as 実週CD"
		xSql = xSql & " ,'" & xKikan & "' as 対象期間 " 
		xSql = xSql & " FROM ("
		xSql = xSql & "   SELECT 企業CD"
		xSql = xSql & "         ,店舗CD"
		xSql = xSql & "         ,店舗名称 from M_店舗 " 
		xSql = xSql & "    WHERE 企業CD=" & apTaisyoKigyo(COL_KIGYO,apintIndex)
		xSql = xSql & "      AND 店舗CD in (" & xTaisyoTenpoCd & ")"
		xSql = xSql & ") WA_対象店舗 "
	    xSql = xSql & xstrJoinSql
		'予算JOIN
		xSql = xSql & " LEFT JOIN ("
		xSql = xSql & "  SELECT 企業CD,店舗CD,SUM(客数) 予算客数,SUM(金額) 予算金額 from A_日別売上予算F"
		xSql = xSql & "  WHERE A_日別売上予算F.企業CD=" & apTaisyoKigyo(COL_KIGYO,apintIndex)
		xSql = xSql & "    AND A_日別売上予算F.店舗CD in (" & xTaisyoTenpoCd & ")"
		xSql = xSql & "    AND 売上日 between '" & xSyuSyonichi & "' and '" & format(DATEADD("D",6,xSyuSyonichi),"yyyy/mm/dd") & "'"
		xSql = xSql & "  GROUP BY 企業CD,店舗CD"
		xSql = xSql & ") A_日別売上予算F"
		xSql = xSql & "  ON  WA_対象店舗.企業CD=A_日別売上予算F.企業CD "
		xSql = xSql & "  AND WA_対象店舗.店舗CD=A_日別売上予算F.店舗CD "

		objConn.EXECUTE xSql, xCnt
			
		if err <> 0 then
			'ﾛｸﾞ
			call csOutputLogTxt(err.number, "afMkWkTbl(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			agintError = SQL_NG
			exit function
		end if
		
	next
		
	'☆☆☆☆　Status表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
	'☆☆☆☆　Status表示　☆☆☆☆

		
	'当年実績と前年実績をUPDATE
	xSql = "UPDATE SVA_週別予算実績表 SET "
	xSql = xSql & " 実績客数=ISNULL(A_当年売上F.実績客数,0)"
	xSql = xSql & ",実績金額=ISNULL(A_当年売上F.実績金額,0)"
	xSql = xSql & ",前年実績客数=ISNULL(A_前年売上F.前年実績客数,0)"
	xSql = xSql & ",前年実績金額=ISNULL(A_前年売上F.前年実績金額,0)"
	xSql = xSql & " FROM SVA_週別予算実績表"
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "   SELECT 企業CD"
	xSql = xSql & "         ,店舗CD"
	xSql = xSql & "         ,Right(A_日別売上F.週CD,2) 週CD"
	xSql = xSql & "         ,SUM(A_日別売上F.客数) AS 実績客数"
	xSql = xSql & "         ,SUM(A_日別売上F." & xstrUriage & ") AS 実績金額"
	xSql = xSql & "   FROM A_日別売上F"
	xSql = xSql & "   WHERE A_日別売上F.企業CD=" & apTaisyoKigyo(COL_KIGYO,apintIndex)
	xSql = xSql & "     AND A_日別売上F.店舗CD IN (" & apTaisyoKigyo(COL_Tenpo,apintIndex) & ")"
	xSql = xSql & "     AND 週CD BETWEEN '" & agstrSyuCdF & "' AND '" & agstrSyuCdT & "'"
	xSql = xSql & "   GROUP BY 企業CD,店舗CD,Right(A_日別売上F.週CD,2)) AS A_当年売上F"
	xSql = xSql & "  ON  SVA_週別予算実績表.企業CD=A_当年売上F.企業CD "
	xSql = xSql & "  AND SVA_週別予算実績表.店舗CD=A_当年売上F.店舗CD "
	xSql = xSql & "  AND Right(SVA_週別予算実績表.実週CD,2)=A_当年売上F.週CD "
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "   SELECT 企業CD"
	xSql = xSql & "         ,店舗CD"
	xSql = xSql & "         ,Right(A_日別売上F.週CD,2) 週CD"
	xSql = xSql & "         ,SUM(A_日別売上F.客数) AS 前年実績客数"
	xSql = xSql & "         ,SUM(A_日別売上F." & xstrUriage & ") AS 前年実績金額"
	xSql = xSql & "   FROM A_日別売上F"
	xSql = xSql & "   WHERE A_日別売上F.企業CD=" & apTaisyoKigyo(COL_KIGYO,apintIndex)
	xSql = xSql & "     AND A_日別売上F.店舗CD IN (" & apTaisyoKigyo(COL_Tenpo,apintIndex) & ")"
	xSql = xSql & "     AND 週CD BETWEEN '" & agstrSyuCdF_ZEN & "' AND '" & agstrSyuCdT_ZEN & "'"
	xSql = xSql & "   GROUP BY 企業CD,店舗CD,Right(A_日別売上F.週CD,2)) AS A_前年売上F"
	xSql = xSql & "  ON  SVA_週別予算実績表.企業CD=A_前年売上F.企業CD "
	xSql = xSql & "  AND SVA_週別予算実績表.店舗CD=A_前年売上F.店舗CD "
	xSql = xSql & "  AND Right(SVA_週別予算実績表.実週CD,2)=A_前年売上F.週CD "
	xSql = xSql & " WHERE SVA_週別予算実績表.SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & "   AND SVA_週別予算実績表.作成日時='" & apstrSysDate & "'"
	xSql = xSql & "   AND SVA_週別予算実績表.企業CD=" & apTaisyoKigyo(COL_KIGYO,apintIndex)
	xSql = xSql & "   AND SVA_週別予算実績表.店舗CD IN (" & apTaisyoKigyo(COL_Tenpo,apintIndex) & ")"


	objConn.EXECUTE xSql, xCnt
			
	if err <> 0 then
		'ﾛｸﾞ
		call csOutputLogTxt(err.number, "afMkWkTbl(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		agintError = SQL_NG
		exit function
	end if

	'☆☆☆☆　Status表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
	'☆☆☆☆　Status表示　☆☆☆☆


	'ｵﾌﾞｼﾞｪｸﾄ生成
'	Set apobjCommand = Server.CreateObject ("ADODB.Command")
'	
'	'PA_ABCD分析
'	With apobjCommand
'		'ｺﾈｸﾄ
'		Set .ActiveConnection = objConn
'		'TimeOut時間の設定
'		.CommandTimeout = SQL_TIMEOUT
'		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
'		.CommandType = 4
'		'ｽﾄｱﾄﾞ名設定	
'		.CommandText = "PA_週別予算実績表"
'		'ﾊﾟﾗﾒｰﾀ設定
'		.Parameters.Append .CreateParameter("Return_Value",3,4)								'戻り値
'		.Parameters.Append .CreateParameter("KigyoCd",3,1,,aglngKigyoCd)					'企業CD
'		.Parameters.Append .CreateParameter("vcrTaisyoYear",200,1,4,agintYear)				'対象年
'		.Parameters.Append .CreateParameter("vcrTaisyobi_From",200,1,10,agstrDateF)			'対象日From
'		.Parameters.Append .CreateParameter("vcrTaisyobi_To",200,1,10,agstrDateT)			'対象日To
'		.Parameters.Append .CreateParameter("vcrTaisyobiZen_From",200,1,10,agstrDateF_Zen)	'対象日From
'		.Parameters.Append .CreateParameter("vcrTaisyobiZen_To",200,1,10,agstrDateT_Zen)	'対象日To
'		.Parameters.Append .CreateParameter("TenpoCdData",200,1,800,agstrMeisaiTenpo)		'店舗ﾃﾞｰﾀ
'		.Parameters.Append .CreateParameter("SessionID",200,1,20,SESSION.SessionID)			'ｾｯｼｮﾝID
'		.Parameters.Append .CreateParameter("SakuseiYMD",200,1,19,apstrSysDate)				'作成日時
'
'		'実行
'		.Execute
'
'	End With
'		
'	'ｴﾗｰｺｰﾄﾞｾｯﾄ
'	apintErr = apobjCommand.Parameters("Return_Value").value
'	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
'	call cfCloseDatabase

'	if apintErr=0 and apintErr<>"" then
'		agintError = 0
'	else
'		if apintErr="" then
'			agintError = 99
'		else
'			agintError = apintErr
'		end if
'		exit function
'	end if
	
	afMkWkTbl = true
	
end function
%>	
<%
function afMkWkTblGokei()
'************************************************************************
'*  関数名　　: function afMkWkTblGokei() 
'*  版数　　　: 001
'*  機能概要　: WKﾃｰﾌﾞﾙ（総合計）作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/07/14 Rev 9.7.14 日付指定対応 FC対応 ｽﾄｱﾄﾞ廃止　by 大庭
'*	更新履歴　: 2010/02/09 Rev 10.2.9 表示フラグ対応 by 田中
'************************************************************************

afMkWkTblGokei= false

	Dim xSql 
	Dim xCnt
	Dim xTemp()
	
	'週CDに対して週初日が一通りでない場合、総合計出力しない（複数企業で決算日、週初日等の設定が異なる場合）
	xSql = "select 週CD,週初日,前年週初日 "
	xSql = xSql & " FROM SVA_週別予算実績表"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrSysDate & "'" 	
	xSql = xSql & "   AND 週CD=1" 	
	xSql = xSql & " GROUP BY 週CD,週初日,前年週初日" 	

	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_DATA_NONE
		afMkWkTblGokei= true
		exit function
	case SQL_NG
		call csOutputLogTxt(err.number, "afMkWkTblGokei(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		agintError = SQL_NG
		exit function
	end select	
	
	if xCnt <> 1 then
		afMkWkTblGokei= true
		exit function
	end if
	
	xSql = "Insert into SVA_週別予算実績表 ("
	xSql = xSql & "  SESSIONID"
	xSql = xSql & " ,作成日時"
	xSql = xSql & " ,企業CD"
	xSql = xSql & " ,店舗CD"
	xSql = xSql & " ,店舗名称"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & " ,週CD"
	xSql = xSql & " ,週初日"
	xSql = xSql & " ,予算客数"
	xSql = xSql & " ,予算金額"
	xSql = xSql & " ,実績客数"
	xSql = xSql & " ,実績金額"
	xSql = xSql & " ,前年週初日"
	xSql = xSql & " ,前年実績客数"
	xSql = xSql & " ,前年実績金額"
	xSql = xSql & " ,対象期間"
	xSql = xSql & " ,実週CD"
	xSql = xSql & " )"
	xSql = xSql & " select SESSIONID"
	xSql = xSql & "       ,作成日時"
	
	if SESSION("PROCID") = "GAR190" then
		xSql = xSql & "       ,企業CD"
    else
		xSql = xSql & "       ,999999999 企業CD"
	end if
	
	xSql = xSql & "       ,99999 店舗CD"
	xSql = xSql & "       ,'' 店舗名称"
	if SESSION("PROCID") = "GAR190" then
		xSql = xSql & "     , 企業CDL"
		xSql = xSql & "     , 企業名称L"
	else
		xSql = xSql & "     , NULL 企業CDL"
		xSql = xSql & "     , '' 企業名称L"
	end if
	If apblnFlgOutputSumKigyo Then
		'企業Rを非表示
		xSql = xSql & "     , NULL"
	Else
		'企業Rを通常表示
		xSql = xSql & "     , 企業名称R"
	End If
	xSql = xSql & "       ,週CD"
	xSql = xSql & "       ,週初日"
	xSql = xSql & "       ,sum(予算客数)"
	xSql = xSql & "       ,sum(予算金額)"
	xSql = xSql & "       ,sum(実績客数)"
	xSql = xSql & "       ,sum(実績金額)"
	xSql = xSql & "       ,前年週初日"
	xSql = xSql & "       ,sum(前年実績客数)"
	xSql = xSql & "       ,sum(前年実績金額)"
	xSql = xSql & "       ,対象期間"
	xSql = xSql & "       ,'' 実週CD"
	xSql = xSql & " FROM  SVA_週別予算実績表"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND   作成日時='" & apstrSysDate & "'" 
	xSql = xSql & " GROUP BY SESSIONID"
	xSql = xSql & "         ,作成日時"
	if SESSION("PROCID") = "GAR190" then
		xSql = xSql & "         , 企業CDL"
		xSql = xSql & "         , 企業名称L"
	end if
	If not apblnFlgOutputSumKigyo Then
		xSql = xSql & "     , 企業名称R"
	End If
	xSql = xSql & "         ,週CD"
	xSql = xSql & "         ,週初日"
	xSql = xSql & "         ,前年週初日"
	xSql = xSql & "         ,対象期間"
	
	if SESSION("PROCID") = "GAR190" then
		xSql = xSql & ",企業CD"
	end if
	
	objConn.EXECUTE xSql, xCnt
	
	if err <> 0 then
		'ﾛｸﾞ
		call csOutputLogTxt(err.number, "afMkWkTblGokei(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		agintError = SQL_NG
		exit function
	end if	
	
afMkWkTblGokei= true
	
end function
%>
<%
Function afInsertWkData_Graph()
'************************************************************************
'*  関数名　　: Function afInsertWkData_Graph() 
'*  版数　　　: 001
'*  機能概要　: WKデータ作成(グラフ)
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2010/02/09 Ver 001 版数を001とする by 田中
'************************************************************************
	Dim xSql
	Dim xstrTitle
	dim apstrSelTenpo
	dim apstrSelTenpo_Array
	dim xKikan
	
	afInsertWkData_Graph = False

On Error Resume Next
	'グラフタイトル(店舗名称)設定
	apstrSelTenpo	= replace(Request("selTenpo")," ","")
	'(店舗起動)
	if apstrSelTenpo="" then
		apstrSelTenpo	= Session("wk_BrcCD")
	end if 
	apstrSelTenpo_Array  = split(cstr(apstrSelTenpo),",",-1,1)

	
	'タイトルの設定
	xstrTitle = ""
	xstrTitle = xstrTitle & "予算実績表（週別）"
	if apstrSelTenpo = "0" or instr(apstrSelTenpo,"NOSELECT") >0 then
		'店舗選択無し
		xstrTitle = xstrTitle & "【全店舗合計】"
	elseif ubound(apstrSelTenpo_Array) > 0 then
		'店舗複数選択
		xstrTitle = xstrTitle & "【合計】"
	Else
		'単一店舗選択
		xstrTitle = xstrTitle & "【' + 店舗名称 + '】"
	End If

	if trim(request("rdoHyoji")) = "1" then
		xstrTitle = xstrTitle & CStr(agintYear) & "年"
	else
		xKikan = xKikan & left(agstrDateF,4) & "年" & mid(agstrDateF,6,2) & "月" & right(agstrDateF,2) & "日" & _
		         " ～ " & left(agstrDateT,4) & "年" & mid(agstrDateT,6,2) & "月" & right(agstrDateT,2) & "日" 
		xstrTitle = xstrTitle & xKikan
	end if


	Select Case agintSort
		Case 1
			xstrTitle = xstrTitle & "（週順）"
		Case 2
			xstrTitle = xstrTitle & "（金額順）"
		Case 3
			xstrTitle = xstrTitle & "（客数順）"
	End Select

	'データ登録
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_G週別予算実績表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , タイトル"
	xSql = xSql & "     , 改頁区分"
	xSql = xSql & "     , 週CD"
	xSql = xSql & "     , 予算客数"
	xSql = xSql & "     , 予算金額"
	xSql = xSql & "     , 実績客数"
	xSql = xSql & "     , 実績金額"
	xSql = xSql & "     , 前年実績客数"
	xSql = xSql & "     , 前年実績金額 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , '" & xstrTitle & "'"
	xSql = xSql & "     , (ROW_NUMBER() OVER (ORDER BY"
	Select Case agintSort
		Case 1	'週順
			xSql = xSql & "  週CD ASC"
		Case 2	'金額順
			xSql = xSql & "  SUM(実績金額) DESC"
			xSql = xSql & ", 週CD ASC"
		Case 3	'客数順
			xSql = xSql & "  SUM(実績客数) DESC"
			xSql = xSql & ", 週CD ASC"
	End Select
	xSql = xSql & "       ) - 1) / " & CStr(agintWeekPerPage)
	xSql = xSql & "     , 週CD + '週'"
	xSql = xSql & "     , SUM(予算客数) AS 予算客数"
	xSql = xSql & "     , SUM(予算金額) AS 予算金額"
	xSql = xSql & "     , SUM(実績客数) AS 実績客数"
	xSql = xSql & "     , SUM(実績金額) AS 実績金額"
	xSql = xSql & "     , SUM(前年実績客数) AS 前年実績客数"
	xSql = xSql & "     , SUM(前年実績金額) AS 前年実績金額"
	xSql = xSql & "  FROM SVA_週別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 週CD"
	if not(apstrSelTenpo = "0" or instr(apstrSelTenpo,"NOSELECT") >0) and  not(ubound(apstrSelTenpo_Array) > 0) then
		xSql = xSql & "     , 店舗名称"
	End If

	'SQL実行
	objConn.EXECUTE xSql


	If err <> 0 Then
		'エラー
	    agintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData_Graph(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar190")
		Exit Function
	End If
	
	afInsertWkData_Graph = True
End Function
%>
<%
Function afGraphHTML()
'************************************************************************
'*  関数名　　: Function afGraphHTML() 
'*  版数　　　: 001
'*  機能概要　: グラフ表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/09 Ver 001 版数を001とする by 田中
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afGraphHTML = False
	
	'グラフデータ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "  FROM SVA_G週別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	Select Case agintSort
		Case 1	'週順
			xSql = xSql & "  週CD ASC"
		Case 2	'金額順
			xSql = xSql & "  実績金額 DESC"
			xSql = xSql & ", 週CD ASC"
		Case 3	'客数順
			xSql = xSql & "  実績客数 DESC"
			xSql = xSql & ", 週CD ASC"
	End Select	

	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			agintError = 99
			Call csOutputLogTxt(err.number, "afGraphHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar190")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			agintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar190g.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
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
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If
	
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(1);")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afGraphHTML = True
End Function
%>

<%
function afGetTenpo(pTempcd)
'************************************************************************
'*  関数名　　: function afGetTenpo(pTempcd) 
'*  版数　　　: 001
'*  機能概要　: 選択店舗ﾃﾞｰﾀ取得
'*  引数　　　: pTempcd:選択店舗cd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by にしむら
'************************************************************************
Dim apstrSql		'SQL文

	afGetTenpo = false

	apstrSql = "SELECT 店舗名称 FROM M_店舗"
	if len(pTempcd)<=4 then
		apstrSql = apstrSql & " WHERE 店舗CD=" & pTempcd & " and 企業CD = " & aglngKigyoCd 
	else
		apstrSql = apstrSql & " WHERE 店舗CD=" & right(pTempcd,4) & " and 企業CD = " & left(pTempcd,8)
	end if
 
	Select Case cfGetSearchData(apstrSql,agstrGrfTitle,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetTenpo(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error",SESSION("PROCID"))
		call asErrorHTML
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpo = true

End function
%>
