<%
'************************************************************************
'* ファイル名  : common.asp
'* 機能概要    : 共通関数
'* 備考        : 
'* 更新履歴    : 2011/03/25 Ver 001 版数を001とする by 神田
'*             : Rev 11.11.10 ﾏﾙﾁ端末対応 by 神田
'*             : Rev 12.1.31 未来の発注想定日を指定した際に締済の日が入力できるバグ修正 by 山村
'*             : Rev 12.12.18 WITH (NOLOCK)追加 by 吉村
'*             : Rev 13.1.11 特殊配送設定の場合の締時間判断が正しく行われないバグ修正 by 鈴木
'*             : Rev 18.5.16 IISスクリプトタイムアウトエラーのため、SQL改善(help-2574) by 末永
'************************************************************************

'■共通変数
'【kensaku.asp And meisai.asp】
Dim aplngKigyoCd			'企業CD
Dim aplngTenpoCd			'店舗CD
Dim apstrHacchuDay			'発注日
Dim aplngBumonCd			'部門CD
Dim apstrKamokuCd			'科目CD
Dim apintPhase				'ﾌｪｰｽﾞ
Dim apstrWkTime				'WK作成時間
Dim apstrBumonInputKbn		'部門別入力区分
Dim apstrChkWkUpdateTime	'WK更新時間 締日時・他ユーザ更新チェック用（発注コメント）

'【kensaku.asp】
Dim apstrTenpoNm			'店舗名称
Dim apstrWeekDay			'発注日曜日
Dim apstrBumonNm			'部門名称
Dim aplngHBunruiCd			'発注分類CD
Dim agstrKamokuNm			'科目名称

Dim apintZensyu				'前週実績表示
Dim apintDefDisp			'初期表示
Dim apintMenuDisp			'ﾒﾆｭｰ分表示

'【meisai.asp】
Dim apintWeekDay			'発注曜日
Dim apintBaseWeekDay		'表示基点曜日
Dim apstrDispBaseDay		'表示基点日
Dim apstrHyojiTbl()			'表示用配列
Dim apstrKirikaeTime		'発注日切替時間
Dim apstrNow				'現在日(発注日切り替え時間考慮済み)
Dim apstrTime				'現在時刻(発注日切り替え時間考慮済み)
Dim apstrSessionID			'SESSIONID
Dim apWkResult				'検索結果
Dim apintDispKensu			'1頁の最大表示件数
Dim aplngRecNum				'ﾍﾟｰｼﾞのﾚｺｰﾄﾞﾅﾝﾊﾞｰ
Dim apintPageHoko			'頁方向
Dim apintRecCnt				'検索結果ﾃﾞｰﾀ総数
Dim apstrKanshiTime			'監視ﾛｸﾞ用
Dim apHacchuCommentRowFlg   '発注コメント項目表示フラグ
Dim apHacchuCommentColFlgTbl()	'発注コメント入力ボタン有無フラグ

'■共通定数(WH_発注状況一覧ﾃﾞｰﾀ  ※HTML作成時のみ使用)
Const P_CON_SHIIRE_CD		= 0		'仕入先CD
Const P_CON_SHIIRE_NAME		= 1		'仕入先名
Const P_CON_SELECT			= 2		'選択
Const P_CON_SHIME_TIME		= 3		'締時間
Const P_CON_COUNT			= 4		'件数
Const P_CON_MONEY			= 5		'金額
Const P_CON_NOUHIN_TODAY	= 6		'当日納品日
Const P_CON_NOUHIN_1		= 7		'納品日1
Const P_CON_NOUHIN_2		= 8		'納品日2
Const P_CON_NOUHIN_3		= 9		'納品日3
Const P_CON_NOUHIN_4		= 10	'納品日4
Const P_CON_NOUHIN_5		= 11	'納品日5
Const P_CON_NOUHIN_6		= 12	'納品日6
Const P_CON_NOUHIN_7		= 13	'納品日7
Const P_CON_HAISOU_BUMON_CD	= 14	'配送部門CD
Const P_CON_HAISOU_PTRN_CD	= 15	'配送ﾊﾟﾀｰﾝCD
Const P_CON_HAISOU_COUNT	= 16	'配送件数
Const P_CON_NOUHIN_KUBUN	= 17	'当日納品区分
Const P_CON_HAISOU_PTRN_NAME= 18	'配送ﾊﾟﾀｰﾝ名
Const P_CON_COMMENT_TODAY = 19		'当日ｺﾒﾝﾄ
Const P_CON_COMMENT_1 = 20			'発注ｺﾒﾝﾄ1
Const P_CON_COMMENT_2 = 21			'発注ｺﾒﾝﾄ2
Const P_CON_COMMENT_3 = 22			'発注ｺﾒﾝﾄ3
Const P_CON_COMMENT_4 = 23			'発注ｺﾒﾝﾄ4
Const P_CON_COMMENT_5 = 24			'発注ｺﾒﾝﾄ5
Const P_CON_COMMENT_6 = 25			'発注ｺﾒﾝﾄ6
Const P_CON_COMMENT_7 = 26			'発注ｺﾒﾝﾄ7
Const P_CON_COMMENT_USE_FLG = 27	'発注ｺﾒﾝﾄ使用ﾌﾗｸﾞ

'【comment_meisai.asp】
Dim apHC_ShiireCd					'仕入先CD
Dim apHC_HaisoPtnCd					'配送パターンCD
Dim apHC_NouhinKbn					'当日納品区分
Dim apstrHattyuCommentHyojiTbl()	'発注コメント表示用配列
Dim apstrSentakuNaiyoTbl()			'選択内容表示用配列
Dim aplngRecCnt						'WKデータ取得レコード数 アクションログ用

Const P_COMMENT_MAXLENGTH = 200		'発注ｺﾒﾝﾄMAXﾊﾞｲﾄ数 

%>


<%
'----------------------------------------------------------------------
'      kensaku.aspデータ取得↓
'----------------------------------------------------------------------%>

<%
Function asKensakuMain()
'************************************************************************
'*  関数名　　: function asKensakuMain() 
'*  版数　　　: 001
'*  機能概要　: 検索画面データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする by 神田
'*        　　: 2011/09/20 Rev 11.9.20 全部門登録対応 by y.ikematsu
'*  　　　　　: Rev 12.8.10 発注コメント機能追加対応 by tamura
'*  　　　　　: Rev 12.12.18 WITH (NOLOCK)追加 by 吉村
'************************************************************************
Dim xTemp
Dim xNowTime
Dim xHacchuDay
Dim xTmpTenpo()
Dim xBumonInputKbn		'部門別入力区分

	asKensakuMain = False

	'M_ｺﾝﾄﾛｰﾙより発注日切替時間を取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WITH (NOLOCK) WHERE ID = 1"
	select case cfGetSearchData(xStr,xTemp,True)
	case SQL_DATA_NONE
		call asRedirectHTML(99)
		exit Function
	case SQL_NG
		call asRedirectHTML(99)
		call csOutputLogTxt(err.number, "asMain(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")
		exit Function
	end select
	'発注日設定
	xNowTime = cfSetDatetime()
	if cstr(xTemp) > cstr(mid(xNowTime,12,5)) then
	'システム日付－1
		xHacchuDay = left(dateadd("d",-1,xNowTime),10)
	else
	'システム日付
		xHacchuDay = left(xNowTime,10)
	end if
	
	'引継ぎデータ取得チェック
	if apstrHacchuDay = "" then
	'店舗起動時(発注条件を経由していない場合)
		apstrHacchuDay=xHacchuDay
	end if

	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		'PCの場合
		xBumonInputKbn = Request("hidBumonInputKbn")
		If xBumonInputKbn = "" Then
			'初期値設定
			xBumonInputKbn = 0
		End If
	Else
		'ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝの場合
		xBumonInputKbn = 0
	End If

	if aplngTenpoCd = "" then
	'店舗起動時(発注条件を経由していない場合)
		xStr = "SELECT "
		xStr = xStr & "M_店舗.店舗CD,"
		xStr = xStr & "M_店舗.店舗名称,"
		xStr = xStr & "IsNull(H_発注方法管理F_USER.規定部門CD,H_発注方法管理F.規定部門CD),"
		xStr = xStr & "IsNull(H_発注方法管理F_USER.規定発注分類,H_発注方法管理F.規定発注分類),"
		xStr = xStr & "IsNull(H_発注方法管理F_USER.既定発注分類種別,H_発注方法管理F.既定発注分類種別),"
		xStr = xStr & "IsNull(H_発注方法管理F_USER.規定発注区分,H_発注方法管理F.規定発注区分),"
		'xStr = xStr & "IsNull(H_発注方法管理F_USER.規定発注区分,H_発注方法管理F.規定発注区分),"	
		xStr = xStr & "IsNull(H_発注方法管理F_USER.初期表示,H_発注方法管理F.初期表示),"	
		xStr = xStr & "IsNull(H_発注方法管理F_USER.ﾒﾆｭｰ表示,H_発注方法管理F.ﾒﾆｭｰ表示), "
		If cfEqDeviceType(G_CON_DEVICE_PC) Then
			'PCの場合
			xStr = xStr & "  CASE ISNULL(M_部門.部門数, 0) "
			xStr = xStr & "     WHEN 0 THEN 0 "
			xStr = xStr & "     ELSE ISNULL(H_発注方法管理F_USER.部門別入力区分, H_発注方法管理F.部門別入力区分) "
			xStr = xStr & "     END "
		Else
			'ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝの場合
			xStr = xStr & "0 AS 部門別入力区分 "
		End If
		xStr = xStr & "FROM M_店舗 WITH (NOLOCK) "
		xStr = xStr & "LEFT JOIN H_発注方法管理F WITH (NOLOCK)" 
		xStr = xStr & "  ON M_店舗.店舗CD = H_発注方法管理F.店舗CD"
		xStr = xStr & " AND M_店舗.企業CD = H_発注方法管理F.企業CD "
		xStr = xStr & " AND H_発注方法管理F.設定ﾕｰｻﾞID = ''"
		xStr = xStr & "LEFT JOIN H_発注方法管理F H_発注方法管理F_USER WITH (NOLOCK)" 
		xStr = xStr & "  ON M_店舗.店舗CD = H_発注方法管理F_USER.店舗CD"
		xStr = xStr & " AND M_店舗.企業CD = H_発注方法管理F_USER.企業CD "
		xStr = xStr & " AND H_発注方法管理F_USER.設定ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xStr = xStr & " LEFT JOIN ( "
		xStr = xStr & "     SELECT"
		xStr = xStr & "         企業CD"
		xStr = xStr & "         , 店舗CD"
		xStr = xStr & "         , COUNT('X') 部門数 "
		xStr = xStr & "     FROM"
		xStr = xStr & "         M_部門 WITH (NOLOCK) "
		xStr = xStr & "     WHERE"
		xStr = xStr & "         ISNULL(終了日付, '9999/99/99') >= '" & format(now,"yyyy/mm/dd") & "'"
		xStr = xStr & "     GROUP BY"
		xStr = xStr & "         企業CD"
		xStr = xStr & "         , 店舗CD"
		xStr = xStr & " ) M_部門 "
		xStr = xStr & "     ON M_店舗.企業CD = M_部門.企業CD "
		xStr = xStr & "     AND M_店舗.店舗CD = M_部門.店舗CD "
		xStr = xStr & "WHERE M_店舗.企業CD = " & Session("wk_ComCD") & " "
		xStr = xStr & "AND M_店舗.店舗CD = " & Session("wk_BrcCD") & " AND (M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2)"
		select case cfMkArraySearchData(xStr,xTemp,xTmpTenpo,True)
		case SQL_SUCCESS
			aplngTenpoCd = xTmpTenpo(0,0)	'店舗CD
			apstrTenpoNm = xTmpTenpo(1,0)	'店舗名称
			if isnull(xTmpTenpo(2,0)) = true then	'部門CD
				aplngBumonCd = 0
			else
				aplngBumonCd = xTmpTenpo(2,0)
			end if
			if isnull(xTmpTenpo(3,0)) = true then	'規定発注分類
				aplngHBunruiCd = 0
			else
				if cstr(xTmpTenpo(4,0)) = "1" then	'発注分類種別
					aplngHBunruiCd = "G" & xTmpTenpo(3,0)	'業態発注分類
				else
					aplngHBunruiCd = xTmpTenpo(3,0)			'店舗発注分類
				end if
			end if
			if isnull(xTmpTenpo(5,0)) = true then		'前週実績表示
				apintZensyu = 0
			else
				apintZensyu = xTmpTenpo(5,0)
			end if
			if isnull(xTmpTenpo(6,0)) = true then	'初期表示
				apintDefDisp = 1
			else
				if aplngHBunruiCd<>"0" then
					apintDefDisp = xTmpTenpo(6,0)
				else
					apintDefDisp = 1
				end if
			end if
			if isnull(xTmpTenpo(7,0)) = true then	'ﾒﾆｭｰ分表示
				apintMenuDisp = 0
			else
				apintMenuDisp = xTmpTenpo(7,0)
			end if
			
			If isnull(xTmpTenpo(8,0)) = True Then	'部門別入力区分
				xBumonInputKbn = 0
			Else
				xBumonInputKbn = xTmpTenpo(8,0)
			End If
			
		case SQL_DATA_NONE
			call asRedirectHTML(98)
			exit Function
		case SQL_NG
			call asRedirectHTML(99)
			call csOutputLogTxt(err.number, "asMain(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")
			exit Function
		end select
	else
		'店舗名取得
		xStr = " SELECT 店舗名称 FROM M_店舗 WITH (NOLOCK) "
		xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
		xStr = xStr & " AND 店舗CD = " & aplngTenpoCd
		select case cfGetSearchData(xStr,apstrTenpoNm,True)
		case SQL_DATA_NONE
		'データ存在なし
			call asRedirectHTML(98)
			exit Function
		case SQL_NG
		'エラー
			call asRedirectHTML(99)
			call csOutputLogTxt(err.number, "asMain(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")
			exit Function
		end select	
	end if
	
	'曜日名取得
	apstrWeekDay = weekdayname(weekday(apstrHacchuDay),True)

	'部門名称取得
	If clng(xBumonInputKbn)=1 and clng(aplngBumonCd)=0 Then
		'部門別入力区分=1かつ部門CD=0の場合、「全部門」と表示
		apstrBumonNm = "全部門"
		apstrBumonInputKbn = xBumonInputKbn
	Else
		xStr = "SELECT 部門名称 FROM M_部門 WITH (NOLOCK)"
		xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
		xStr = xStr & " AND 店舗CD = " & aplngTenpoCd 
		if clng(aplngBumonCd)<>0 then
			xStr = xStr & " AND 部門CD = " & aplngBumonCd
		end if
		xStr = xStr & " AND IsNull(M_部門.終了日付,'9999/99/99') >='" & format(now,"yyyy/mm/dd") & "'"
		Select Case cfGetSearchData(xStr,apstrBumonNm,true)
		case SQL_NG
		'エラー
			call asRedirectHTML(99)
			call csOutputLogTxt(err.number, "asMain(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")
			exit Function
		case SQL_DATA_NONE
		'検索データ無し
			if clng(aplngBumonCd)=0 then
				apstrBumonNm = "　"
			else
				call asRedirectHTML(60)
				exit Function
			end if
		case SQL_SUCCESS
			'if clng(aplngBumonCd)=0 then
			If clng(aplngBumonCd)=0 and clng(xBumonInputKbn) <> 1 Then
				call asRedirectHTML(60)
				exit Function
			end if
		end select
	End If

	if apstrKamokuCd="" or apstrKamokuCd="0" then
		agstrKamokuNm="　"
	else
		'科目名称取得
		if afGetKamoku = false then
			call asRedirectHTML(99)
			exit Function
		end if
	end if
	
	
	asKensakuMain = True

End Function
%>

<%
function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetDaibunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/04/20 Ver 001 版数を001とする  by 山村
'*  　　　　　: Rev 12.12.18 WITH (NOLOCK)追加 by 吉村
'************************************************************************
Dim xSql

	afGetKamoku = false
	
	'M_科目からデータ取得
	xSql =		  " SELECT 科目名称 FROM M_科目 WITH (NOLOCK)"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
	xSql = xSql & " AND 集計区分=0 AND 科目CD=" & apstrKamokuCd
	xSql = xSql & " ORDER BY 科目CD"
	
	select case cfGetSearchData(xSql,agstrKamokuNm,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetKamoku(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")
		exit function
	end select
	
	afGetKamoku = true

End function
%>

<%
Sub asRedirectHTML(pCd)
'************************************************************************
'*  関数名　　: Sub asRedirectHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xLocation
	
	if pCd=60 then
		xLocation="../ghf010/default.asp?pPop=1"
	else
		xLocation="error.asp?errorCd=" & pCd
	end if
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "<% = xLocation %>";
}
//-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>



<%
'----------------------------------------------------------------------
'      meisai.aspデータ取得↓
'----------------------------------------------------------------------%>

<%
function afGetHaisoBumon()
'************************************************************************
'*  関数名　　: afGetHaisoBumon() 
'*  版数　　　: 001
'*  機能概要　: 配送部門の配送ﾊﾟﾀｰﾝ取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/02/22 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2011/03/25 Rev 11.3.25 iPhone/iPad対応 by 神田
'*        　　: Rev 12.8.10 発注コメント機能追加対応(配送部門は発注コメント機能なし） by tamura
'*  　　　　　: Rev 12.12.18 WITH (NOLOCK)追加 by 吉村
'************************************************************************
Dim xTemp		'Temp
Dim xChikuCd	'地区CD
Dim xTmpHaiso()	'配送ﾊﾟﾀｰﾝ取得配列
Dim xShime		'締時間
Dim xHacchu()
Dim xSpHacchuDay
Dim xHacchuCommentUseData '発注コメント使用有無(DB取得データ)
Dim xHacchuCommentUseFlg '発注コメント使用有無
Dim xHacchuCommentResult

Dim xRow		'ｲﾝﾃﾞｯｸｽ
Dim xColIdx		'ｲﾝﾃﾞｯｸｽ
Dim xIdx		'ｲﾝﾃﾞｯｸｽ
Dim xCol		'ｲﾝﾃﾞｯｸｽ

On Error Resume next

	afGetHaisoBumon=false

	xStr = "SELECT 地区CD FROM M_店舗 WITH (NOLOCK) WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd
	Select Case cfGetSearchData(xStr,xChikuCd,false)
	case SQL_NG
	'エラー
		call asDispHTML(99)
		call csOutputLogTxt(err.number, "afGetHaisoBumon(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")	
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDispHTML(98)
		exit function
	end select
	
	select case cfGetCenterHaisoInfo(aplngKigyoCd,aplngTenpoCd,xChikuCd,xTmpHaiso,"","","")
	case SQL_SUCCESS
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		erase apstrHyojiTbl
		xRow=-1
		for xIdx=0 to ubound(xTmpHaiso,2)
			if Not(clng(xTmpHaiso(2,xIdx))<>0 and IsNull(xTmpHaiso(3,xIdx))) then
			'(配送ﾊﾟﾀｰﾝCD<>0 AND 配送ﾊﾟﾀｰﾝ設定なし)以外
				if isNull(xTmpHaiso(3,xIdx)) then xTmpHaiso(3,xIdx)=0
				'発注締時間取得
				if Not(cfGetHaisoShime(aplngKigyoCd,aplngTenpoCd,xChikuCd,xTmpHaiso(0,xIdx),apstrHacchuDay,xTmpHaiso(3,xIdx),xTmpHaiso(2,xIdx),xShime)) then
					call asDispHTML(99)
					exit function
				end if
				if xShime="" and cint(xTmpHaiso(3,xIdx))=0 then
					xShime=apstrKirikaeTime
				end if
				if xShime<>"" or cint(xTmpHaiso(3,xIdx))=1 then
					'発注件数，金額取得
					xStr = " SELECT IsNull(SUM(発注金額),0),COUNT(発注金額) FROM"
					xStr = xStr & " (SELECT 発注金額,企業CD,店舗CD,企業食材CD,納品日 FROM H_発注F WITH (NOLOCK)"
					xStr = xStr & " WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd 
					xStr = xStr & "   AND 発注締ﾌﾗｸﾞ=0"
					xStr = xStr & "   AND 本部配送部門CD=" & xTmpHaiso(0,xIdx)	
					xStr = xStr & "   AND 発注数量<>0) WK_発注"
					xStr = xStr & " LEFT JOIN (SELECT * FROM VM_企業店舗食材 WITH (NOLOCK) WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd & ") VM_企業店舗食材"
					xStr = xStr & "  ON WK_発注.企業CD=VM_企業店舗食材.企業CD"
					xStr = xStr & " AND WK_発注.店舗CD=VM_企業店舗食材.店舗CD"
					xStr = xStr & " AND WK_発注.企業食材CD=VM_企業店舗食材.企業食材CD"
					xStr = xStr & " WHERE 本部配送ﾊﾟﾀｰﾝCD = " & xTmpHaiso(2,xIdx)
					select case cfMkArraySearchData(xStr,xTemp,xHacchu,false)
					case SQL_SUCCESS
					case SQL_NG
					'エラー
						call asDispHTML(99)
						call csOutputLogTxt(err.number, "afGetHaisoBumon(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")	
						exit function
					case else
						redim xHacchu(1,0)
						xHacchu(0,0) = 0			'件数
						xHacchu(1,0) = 0			'金額
					end select
				else
					redim xHacchu(1,0)
					xHacchu(0,0) = 0			'件数
					xHacchu(1,0) = 0			'金額
				end if

				
				xRow=cfArrayCount(apstrHyojiTbl,2)
				redim preserve apstrHyojiTbl(34,xRow)
				
				'発注コメント使用有無
				redim preserve apHacchuCommentColFlgTbl(0,xRow)
				'発注コメント使用有無取得
				'apHacchuCommentRowFlg = 1
				apHacchuCommentColFlgTbl(0,xRow) = 0
				xHacchuCommentUseFlg = 0
				
				apstrHyojiTbl(0,xRow) = xTmpHaiso(0,xIdx)					'店舗CD
				apstrHyojiTbl(1,xRow) = "(配送)" & xTmpHaiso(1,xIdx)			'店舗名称(配送ｾﾝﾀｰ)
				apstrHyojiTbl(2,xRow) = 2									'選択
				apstrHyojiTbl(3,xRow) = xShime								'発注締時間
				apstrHyojiTbl(4,xRow) = xHacchu(1,0)						'件数
				apstrHyojiTbl(5,xRow) = xHacchu(0,0)						'金額
				apstrHyojiTbl(22,xRow) = 999999								'優先順位
				apstrHyojiTbl(23,xRow) = xTmpHaiso(2,xIdx)					'配送ﾊﾟﾀｰﾝCD
				apstrHyojiTbl(24,xRow) = xTmpHaiso(3,xIdx)					'当日納品区分
				if clng(apstrHyojiTbl(23,xRow))=0 then
					apstrHyojiTbl(25,xRow)="基本配送"
				else
					apstrHyojiTbl(25,xRow) = xTmpHaiso(11,xIdx)				'配送ﾊﾟﾀｰﾝ名称
				end if
				if cint(apstrHyojiTbl(24,xRow))=1 then
					apstrHyojiTbl(25,xRow) = apstrHyojiTbl(25,xRow) & "(当日配送)"
				end if
				
				apstrHyojiTbl(26,xRow) = xHacchuCommentUseFlg				'発注コメント使用有無
				
				for xColIdx=0 to 7
					'納品日に対する発注日の設定
					call afSetHachuPtn(xTmpHaiso(3,xIdx),xTmpHaiso,3,xIdx,xColIdx,apstrHyojiTbl(xColIdx+14,xRow))
				next
				if xShime<>"" then
					if xShime<=apstrKirikaeTime then
					'切替時間よりはやい(小さい)場合は24を足す
						xShime = 24 + int(left(xShime,2)) & right(xShime,3)
					end if
				else
					xShime="28:00"
				end if
				for xColIdx=0 to 7
					xSpHacchuDay=cfGetHaisoSpecial(aplngKigyoCd,aplngTenpoCd,xTmpHaiso(0,xIdx),xChikuCd,Format(Dateadd("d",xColIdx,apstrDispBaseDay),"yyyy/mm/dd"),xTmpHaiso(2,xIdx))
					select case xSpHacchuDay
					case ""
					'特殊設定無し
						if apstrHyojiTbl(xColIdx+14,xRow)<>"" then
							'2012/1/31 未来の発注想定日を指定した際に締済の日が入力できるバグ修正
							'例)本日の締時間<現在の時刻<想定日の締時間 今日10:00 明日12:00の場合、発注想定日を明日として検索した場合10:00～12:00の間本日締め済みの納品日分が入力可能となる
							'if cstr(xTmpHaiso(3,xIdx))="1" and xShime=""  then
								'発注締時間取得
							'	if Not(cfGetHaisoShime(aplngKigyoCd,aplngTenpoCd,xChikuCd,xTmpHaiso(0,xIdx),Format(Dateadd("d",xColIdx,apstrDispBaseDay),"yyyy/mm/dd"),xTmpHaiso(3,xIdx),xTmpHaiso(2,xIdx),xShime)) then
							if (cstr(xTmpHaiso(3,xIdx))="1" and xShime="")  or apstrHyojiTbl(xColIdx+14,xRow) <= apstrHacchuDay   then
								'発注締時間取得
								if Not(cfGetHaisoShime(aplngKigyoCd,aplngTenpoCd,xChikuCd,xTmpHaiso(0,xIdx),apstrHyojiTbl(xColIdx+14,xRow),xTmpHaiso(3,xIdx),xTmpHaiso(2,xIdx),xShime)) then
									call asDispHTML(99)
									exit function
								end if
							end if
							'2012/1/31 未来の発注想定日を指定した際に締済の日が入力できるバグ修正
							if xShime="" then
								if cint(apstrHyojiTbl(24,xRow))=0 then
									xShime="28:00"
								end if
							else
								if xShime<=apstrKirikaeTime then
								'切替時間よりはやい(小さい)場合は24を足す
									xShime = 24 + int(left(xShime,2)) & right(xShime,3)
								end if
							end if
							'2012/1/31 --e
							if xShime="" then
								apstrHyojiTbl(xColIdx+6,xRow) = ""
							else
								if apstrHyojiTbl(xColIdx+14,xRow) & " " & xShime <= apstrNow & " " & apstrTime then
									apstrHyojiTbl(xColIdx+6,xRow) = "x"
								else
									if apstrHyojiTbl(xColIdx+14,xRow)=apstrHacchuDay then
										apstrHyojiTbl(xColIdx+6,xRow) = "To"
										apstrHyojiTbl(2,xRow) = 1	'選択
									else
										apstrHyojiTbl(xColIdx+6,xRow) = "o"
									end if
								end if								
							end if
						else
							apstrHyojiTbl(xColIdx+6,xRow) = ""
						end if
					case false
					'異常時
						call asDispHTML(99)
						exit function
					case else
					'特殊設定有り
						apstrHyojiTbl(xColIdx+14,xRow)=xSpHacchuDay
						'締時間取得
						If apstrHyojiTbl(xColIdx+14,xRow) <> "0000/00/00" Then
							If (cstr(xTmpHaiso(3,xIdx))="1" And xShime="") Or apstrHyojiTbl(xColIdx+14,xRow) <= apstrHacchuDay Then
								If Not(cfGetHaisoShime(aplngKigyoCd,aplngTenpoCd,xChikuCd,xTmpHaiso(0,xIdx),apstrHyojiTbl(xColIdx+14,xRow),xTmpHaiso(3,xIdx),xTmpHaiso(2,xIdx),xShime)) Then
									Call asDispHTML(99)
									Exit Function
								End If
								If xShime="" Then
									If CInt(apstrHyojiTbl(24,xRow))=0 Then
										xShime="28:00"
									End If
								Else
									If xShime<=apstrKirikaeTime Then
										xShime = 24 + Int(left(xShime,2)) & right(xShime,3)
									End If
								End If
							End If
						End If
						'締時間を過ぎているか判断
						if apstrHyojiTbl(xColIdx+14,xRow) & " " & xShime <= apstrNow & " " & apstrTime then
							apstrHyojiTbl(xColIdx+6,xRow) = "Rx"
						else
							if apstrHyojiTbl(xColIdx+14,xRow)=apstrHacchuDay then
								apstrHyojiTbl(xColIdx+6,xRow) = "RTo"
								apstrHyojiTbl(2,xRow) = 1	'選択
							else
								apstrHyojiTbl(xColIdx+6,xRow) = "Ro"
							end if
						end if
					end select
					if cstr(xTmpHaiso(3,xIdx))="1" and apstrHyojiTbl(xColIdx+6,xRow) = "o" then
						'発注締時間取得
						if Not(cfGetHaisoShime(aplngKigyoCd,aplngTenpoCd,xChikuCd,xTmpHaiso(0,xIdx),Format(Dateadd("d",xColIdx,apstrDispBaseDay),"yyyy/mm/dd"),xTmpHaiso(3,xIdx),xTmpHaiso(2,xIdx),apstrHyojiTbl(xColIdx+6,xRow))) then
							call asDispHTML(99)
							exit function
						end if
					end if
				next
			end if
		next
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'WKへ登録
		for xIdx=0 to xRow
			if apstrHyojiTbl(6,xIdx)<>"" or apstrHyojiTbl(7,xIdx)<>"" or apstrHyojiTbl(8,xIdx)<>"" or apstrHyojiTbl(9,xIdx)<>"" or _
			   apstrHyojiTbl(10,xIdx)<>"" or apstrHyojiTbl(11,xIdx)<>"" or apstrHyojiTbl(12,xIdx)<>"" or apstrHyojiTbl(13,xIdx)<>"" then
				xStr = "INSERT INTO WH_発注状況一覧(SESSIONID,作成日時,発注日,仕入先CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名,当日納品区分"
				xStr = xStr & ",仕入先名,選択,締時間,件数,金額,当日納品日,納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,納品日7"
				xStr = xStr & ",当日発注日,実際発注日1,実際発注日2,実際発注日3,実際発注日4,実際発注日5,実際発注日6,実際発注日7,優先順位 "
				xStr = xStr & ",当日ｺﾒﾝﾄ,発注ｺﾒﾝﾄ1,発注ｺﾒﾝﾄ2,発注ｺﾒﾝﾄ3,発注ｺﾒﾝﾄ4,発注ｺﾒﾝﾄ5,発注ｺﾒﾝﾄ6,発注ｺﾒﾝﾄ7 "
				xStr = xStr & ",企業CD,店舗CD,部門CD,発注ｺﾒﾝﾄ使用ﾌﾗｸﾞ) "
				xStr = xStr & " VALUES('"
				xStr = xStr & apstrSessionID & "','" & apstrWkTime & "','" & apstrHacchuDay & "'," 
				xStr = xStr & 999999999 & "," & apstrHyojiTbl(0,xIdx) & "," & apstrHyojiTbl(23,xIdx) & ",'" & apstrHyojiTbl(25,xIdx) & "'," & apstrHyojiTbl(24,xIdx) & ",'"
				xStr = xStr & apstrHyojiTbl(1,xIdx) & "','" & apstrHyojiTbl(2,xIdx) & "','" 
				xStr = xStr & apstrHyojiTbl(3,xIdx) & "'," & apstrHyojiTbl(4,xIdx) & "," & apstrHyojiTbl(5,xIdx) 
				for xCol=6 to 22
					xStr = xStr & ",'" & apstrHyojiTbl(xCol,xIdx) & "'"
				next
				for xCol=27 to 34
					xStr = xStr & ",''"
				next
				xStr = xStr & "," & aplngKigyoCd & "," & aplngTenpoCd & "," & aplngBumonCd & ",0"
				xStr = xStr & ")"
				objConn.execute(xStr)
				if err<>0 then
					call asDispHTML(99)
					call csOutputLogTxt(err.number, "afGetHaisoBumon(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")	
					exit function
				end if
			end if
		next			
	case SQL_NG
	'エラー
		call asDispHTML(99)
		exit function
	end select
			
	afGetHaisoBumon=true
	
end function
%>

<%
Function afGetShiire()
'************************************************************************
'* 関数名      : afGetShiire() 
'* 機能概要    : 仕入先の配送ﾊﾟﾀｰﾝ取得
'* 引数        : 無し
'* 戻り値      : True 成功, False 失敗
'* 備考        :
'* 更新履歴    : 2005/02/22 Ver 001 版数を001とする  by 山村
'*             : 2008/05/16 Rev 8.5.16 仕入先取引停止日判断追加 by 大庭
'*             : 2011/09/20 Rev 11.9.20 バグ対応(未確定分件数・金額を部門で絞る) by y.ikematsu
'*             : Rev 12.8.10 発注コメント機能追加対応 by tamura
'*             : Rev 12.12.18 WITH (NOLOCK)追加 by 吉村
'*             : Rev 13.1.11 特殊配送設定の場合の締時間判断が正しく行われないバグ修正 by 鈴木
'*             : Rev 18.5.16 IISスクリプトタイムアウトエラーのため、SQL改善(help-2574) by 末永
'************************************************************************
Dim xTemp		'Temp
Dim xChikuCd	'地区CD
Dim xTmpHaiso()	'配送ﾊﾟﾀｰﾝ取得配列
Dim xShime		'締時間
Dim xHacchu()
Dim xSpHacchuDay
Dim xShuryoDay  '仕入先取引終了日
Dim xHacchuCommentUseData '発注コメント使用有無(DB取得データ)
Dim xHacchuCommentUseFlg '発注コメント使用有無
Dim xHacchuCommentResult

Dim xRow		'ｲﾝﾃﾞｯｸｽ
Dim xColIdx		'ｲﾝﾃﾞｯｸｽ
Dim xIdx		'ｲﾝﾃﾞｯｸｽ
Dim xCol		'ｲﾝﾃﾞｯｸｽ

On Error Resume next

	afGetShiire=false
	
	select case cfGetShiireHaisoInfo(aplngKigyoCd,aplngTenpoCd,xTmpHaiso,"","","","")
	case SQL_SUCCESS
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		erase apstrHyojiTbl
		xRow=-1
		for xIdx=0 to ubound(xTmpHaiso,2)
			if isNull(xTmpHaiso(3,xIdx)) then xTmpHaiso(3,xIdx)=0
			'発注締時間取得
			if Not(cfGetShiireShime(aplngKigyoCd,aplngTenpoCd,xTmpHaiso(0,xIdx),xTmpHaiso(11,xIdx),apstrHacchuDay,xTmpHaiso(3,xIdx),xTmpHaiso(2,xIdx),xShime)) then
				call asDispHTML(99)
				exit function
			end if
			
			'取引終了日取得
			if Not(afGetShuryoDay(aplngKigyoCd,aplngTenpoCd,xTmpHaiso(0,xIdx),xShuryoDay)) then
				call asDispHTML(99)
				exit function
			end if
			
			if (xShime<>"" or cint(xTmpHaiso(3,xIdx))=1) and (xShuryoDay>=apstrDispBaseDay) then 
			    xRow=cfArrayCount(apstrHyojiTbl,2)
				redim preserve apstrHyojiTbl(34,xRow)
				redim preserve apHacchuCommentColFlgTbl(0,xRow) '発注コメント使用有無テーブル
				
				'発注件数，金額取得　発注日に対する→未締分（配送ﾊﾟﾀｰﾝ単位）
				xStr = " SELECT IsNull(SUM(発注金額),0),COUNT(発注金額) FROM"
				xStr = xStr & " (SELECT 発注金額,企業CD,店舗CD,企業食材CD,納品日 FROM H_発注F WITH (NOLOCK)"
				xStr = xStr & " WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd 
				xStr = xStr & "   AND 発注締ﾌﾗｸﾞ=0"
				xStr = xStr & "   AND 仕入先CD=" & xTmpHaiso(0,xIdx)
				xStr = xStr & "   AND 発注数量<>0 "
				If aplngBumonCd <> 0 Then
					'部門CDが0(全部門・選択なし)以外の場合、部門CDで絞り込む(Rev.11.9.20 バグ対応)
					xStr = xStr & "   AND 部門CD=" & aplngBumonCd
				End If
				xStr = xStr & ") WK_発注"
				xStr = xStr & " LEFT LOOP JOIN (SELECT * FROM VM_企業店舗食材 WITH (NOLOCK) WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd & ") VM_企業店舗食材"
				xStr = xStr & "  ON WK_発注.企業CD=VM_企業店舗食材.企業CD"
				xStr = xStr & " AND WK_発注.店舗CD=VM_企業店舗食材.店舗CD"
				xStr = xStr & " AND WK_発注.企業食材CD=VM_企業店舗食材.企業食材CD"
				xStr = xStr & " WHERE CASE WHEN VM_企業店舗食材.新仕入先開始日>納品日"
				xStr = xStr & " THEN 配送ﾊﾟﾀｰﾝCD ELSE 新配送ﾊﾟﾀｰﾝCD END = " & xTmpHaiso(2,xIdx)
				select case cfMkArraySearchData(xStr,xTemp,xHacchu,false)
				case SQL_SUCCESS
				case SQL_NG
				'エラー
					call asDispHTML(99)
					call csOutputLogTxt(err.number, "afGetShiire(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")	
					exit function
				case else
					redim xHacchu(1,0)
					xHacchu(0,0) = 0			'件数
					xHacchu(1,0) = 0			'金額
				end select

				
				
				'発注コメント使用有無取得
				xStr = " SELECT 発注時ｺﾒﾝﾄ使用区分 FROM"
				xStr = xStr & " M_取引設定 WITH (NOLOCK) "
				xStr = xStr & " LEFT JOIN M_店舗 WITH (NOLOCK) "
				xStr = xStr & " ON M_取引設定.企業CD = M_店舗.企業CD "
				xStr = xStr & " WHERE M_取引設定.企業CD=" & aplngKigyoCd & " AND M_取引設定.仕入先CD=" & xTmpHaiso(0,xIdx)
				xStr = xStr & " AND 発注時コメント使用区分 = 1"
				xStr = xStr & " AND M_店舗.店舗CD = " & aplngTenpoCd
				
				Select Case cfGetSearchData(xStr,xHacchuCommentUseData,false)
				case SQL_SUCCESS
					apHacchuCommentRowFlg = 1
					xHacchuCommentUseFlg = Trim(xHacchuCommentUseData)
					apHacchuCommentColFlgTbl(0,xRow) = 1
				case SQL_DATA_NONE				
					apHacchuCommentColFlgTbl(0,xRow) = 0
				case SQL_NG
				'エラー
					call asDispHTML(99)
					call csOutputLogTxt(err.number, "afGetHaisoBumon(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")	
					exit function
				end select

				apstrHyojiTbl(0,xRow) = xTmpHaiso(0,xIdx)					'仕入先CD
				apstrHyojiTbl(1,xRow) = xTmpHaiso(1,xIdx)					'仕入先名称
				apstrHyojiTbl(2,xRow) = 2									'選択
				apstrHyojiTbl(3,xRow) = xShime								'発注締時間
				apstrHyojiTbl(4,xRow) = xHacchu(1,0)						'件数
				apstrHyojiTbl(5,xRow) = xHacchu(0,0)						'金額
				apstrHyojiTbl(22,xRow) = xTmpHaiso(12,xIdx)					'優先順位
				apstrHyojiTbl(23,xRow) = xTmpHaiso(2,xIdx)					'配送ﾊﾟﾀｰﾝCD
				apstrHyojiTbl(24,xRow) = xTmpHaiso(3,xIdx)					'当日納品区分
				if clng(apstrHyojiTbl(23,xRow))=0 then
					apstrHyojiTbl(25,xRow)="基本配送"
				else
					apstrHyojiTbl(25,xRow) = xTmpHaiso(13,xIdx)				'配送ﾊﾟﾀｰﾝ名称
				end if
				if cint(apstrHyojiTbl(24,xRow))=1 then
					apstrHyojiTbl(25,xRow) = apstrHyojiTbl(25,xRow) & "(当日配送)"
				end if
				
				apstrHyojiTbl(26,xRow) = xHacchuCommentUseFlg				'発注コメント使用有無
				
				for xColIdx=0 to 7
					'納品日に対する発注日の設定
					call afSetHachuPtn(xTmpHaiso(3,xIdx),xTmpHaiso,3,xIdx,xColIdx,apstrHyojiTbl(xColIdx+14,xRow))
				next
				
				if xShime="" then
					if cint(apstrHyojiTbl(24,xRow))=0 then
						xShime="28:00"
					end if
				else
					if xShime<=apstrKirikaeTime then
					'切替時間よりはやい(小さい)場合は24を足す
						xShime = 24 + int(left(xShime,2)) & right(xShime,3)
					end if
				end if

				for xColIdx=0 to 7
				
					'取引が終了しているか？				
					if xShuryoDay >= format(dateadd("d",xColIdx,apstrDispBaseDay),"yyyy/mm/dd") then
					
						xSpHacchuDay=cfGetShiireSpecial(aplngKigyoCd,aplngTenpoCd,xTmpHaiso(0,xIdx),xTmpHaiso(11,xIdx),Format(Dateadd("d",xColIdx,apstrDispBaseDay),"yyyy/mm/dd"),xTmpHaiso(2,xIdx),xTmpHaiso(3,xIdx))
						select case xSpHacchuDay
						case ""
						'特殊設定無し
							If apstrHyojiTbl(xColIdx+14,xRow) <> "" Then
								'2012/1/31 未来の発注想定日を指定した際に締済の日が入力できるバグ修正
								'例)本日の締時間<現在の時刻<想定日の締時間 今日10:00 明日12:00の場合、発注想定日を明日として検索した場合10:00～12:00の間本日締め済みの納品日分が入力可能となる
								'if cint(apstrHyojiTbl(24,xRow))=1 and xShime="" then
								'	if Not(cfGetShiireShime(aplngKigyoCd,aplngTenpoCd,xTmpHaiso(0,xIdx),xTmpHaiso(11,xIdx),Format(Dateadd("d",xColIdx,apstrDispBaseDay),"yyyy/mm/dd"),xTmpHaiso(3,xIdx),xTmpHaiso(2,xIdx),xShime)) then
								If (CInt(apstrHyojiTbl(24,xRow))=1 And xShime="") Or apstrHyojiTbl(xColIdx+14,xRow) <= apstrHacchuDay Then
									If Not(cfGetShiireShime(aplngKigyoCd,aplngTenpoCd,xTmpHaiso(0,xIdx),xTmpHaiso(11,xIdx),apstrHyojiTbl(xColIdx+14,xRow),xTmpHaiso(3,xIdx),xTmpHaiso(2,xIdx),xShime)) Then
										Call asDispHTML(99)
										Exit Function
									End If
								'2012/1/31 未来の発注想定日を指定した際に締済の日が入力できるバグ修正
									If xShime="" Then
										If CInt(apstrHyojiTbl(24,xRow))=0 Then
											xShime="28:00"
										End If
									Else
										If xShime<=apstrKirikaeTime Then
										'切替時間よりはやい(小さい)場合は24を足す
											xShime = 24 + Int(left(xShime,2)) & right(xShime,3)
										End If
									End If
								'2012/1/31 --e
								End If
								
								if xShime="" then
									apstrHyojiTbl(xColIdx+6,xRow) = ""
									apstrHyojiTbl(xColIdx+27,xRow) = ""
								else
									if apstrHyojiTbl(xColIdx+14,xRow) & " " & xShime <= apstrNow & " " & apstrTime then
										apstrHyojiTbl(xColIdx+6,xRow) = "x"
										if cint(apstrHyojiTbl(24,xRow))=1 and xShime="" then
											apstrHyojiTbl(xColIdx+6,xRow) = ""
										end if
									else
										if apstrHyojiTbl(xColIdx+14,xRow)=apstrHacchuDay then
											apstrHyojiTbl(xColIdx+6,xRow) = "To"
											apstrHyojiTbl(2,xRow) = 1	'選択
										else
											apstrHyojiTbl(xColIdx+6,xRow) = "o"
										end if
									end if
									'発注コメント入力有無
									if xHacchuCommentUseFlg = "1" then
										
										xStr = " SELECT top 1 更新日付 FROM"
										xStr = xStr & " H_発注ｺﾒﾝﾄF WITH (NOLOCK) "
										xStr = xStr & " WHERE 企業CD=" & aplngKigyoCd & " AND 仕入先CD=" & xTmpHaiso(0,xIdx)
										xStr = xStr & " AND 店舗CD=" & aplngTenpoCd & " AND 部門CD=" & aplngBumonCd
										xStr = xStr & " AND 配送パターンCD=" & xTmpHaiso(2,xIdx) & " AND 当日フラグ=" & xTmpHaiso(3,xIdx)
										xStr = xStr & " AND 納品日='" & Format(Dateadd("d",xColIdx,apstrDispBaseDay),"yyyy/mm/dd")  & "'"
				
										Select Case cfGetSearchData(xStr,xHacchuCommentResult,false)
										case SQL_SUCCESS
											apstrHyojiTbl(xColIdx+27,xRow) = "有"
										case SQL_DATA_NONE
											apstrHyojiTbl(xColIdx+27,xRow) = ""
										case SQL_NG
										'エラー
											call asDispHTML(99)
											call csOutputLogTxt(err.number, "afGetHaisoBumon(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")	
											exit function
										end select
									else
										apstrHyojiTbl(xColIdx+27,xRow) = ""
									end if
								end if
							else
								apstrHyojiTbl(xColIdx+6,xRow) = ""
								apstrHyojiTbl(xColIdx+27,xRow) = ""
							end if
						case false
						'異常時
							call asDispHTML(99)
							exit function
						case else
						'特殊設定有り
							apstrHyojiTbl(xColIdx+14,xRow)=xSpHacchuDay
							'締時間取得 ※休日設定時は取得しない
							If apstrHyojiTbl(xColIdx+14,xRow) <> "0000/00/00" Then
								If (CInt(apstrHyojiTbl(24,xRow))=1 And xShime="") Or apstrHyojiTbl(xColIdx+14,xRow) <= apstrHacchuDay Then
									If Not(cfGetShiireShime(aplngKigyoCd,aplngTenpoCd,xTmpHaiso(0,xIdx),xTmpHaiso(11,xIdx),apstrHyojiTbl(xColIdx+14,xRow),xTmpHaiso(3,xIdx),xTmpHaiso(2,xIdx),xShime)) Then
										Call asDispHTML(99)
										Exit Function
									End If
									If xShime="" Then
										If CInt(apstrHyojiTbl(24,xRow))=0 Then
											xShime="28:00"
										End If
									Else
										If xShime<=apstrKirikaeTime Then
											xShime = 24 + Int(left(xShime,2)) & right(xShime,3)
										End If
									End If
								End If
							End If
							'締時間を過ぎているか判断
							if apstrHyojiTbl(xColIdx+14,xRow) & " " & xShime <= apstrNow & " " & apstrTime then
								apstrHyojiTbl(xColIdx+6,xRow) = "Rx"
							else
								if apstrHyojiTbl(xColIdx+14,xRow)=apstrHacchuDay then
									apstrHyojiTbl(xColIdx+6,xRow) = "RTo"
									apstrHyojiTbl(2,xRow) = 1	'選択
								else
									apstrHyojiTbl(xColIdx+6,xRow) = "Ro"
								end if
							end if
							'発注コメント入力有無
							if xHacchuCommentUseFlg = "1" then
										
								xStr = " SELECT top 1 更新日付 FROM"
								xStr = xStr & " H_発注ｺﾒﾝﾄF WITH (NOLOCK) "
								xStr = xStr & " WHERE 企業CD=" & aplngKigyoCd & " AND 仕入先CD=" & xTmpHaiso(0,xIdx)
								xStr = xStr & " AND 店舗CD=" & aplngTenpoCd & " AND 部門CD=" & aplngBumonCd
								xStr = xStr & " AND 配送パターンCD=" & xTmpHaiso(2,xIdx) & " AND 当日フラグ=" & xTmpHaiso(3,xIdx)
								xStr = xStr & " AND 納品日='" & Format(Dateadd("d",xColIdx,apstrDispBaseDay),"yyyy/mm/dd")  & "'"
				
								Select Case cfGetSearchData(xStr,xHacchuCommentResult,false)
								case SQL_SUCCESS
									apstrHyojiTbl(xColIdx+27,xRow) = "有"
								case SQL_DATA_NONE
									apstrHyojiTbl(xColIdx+27,xRow) = ""
								case SQL_NG
								'エラー
									call asDispHTML(99)
									call csOutputLogTxt(err.number, "afGetHaisoBumon(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")	
									exit function
								end select
							else
								apstrHyojiTbl(xColIdx+27,xRow) = ""
							end if
						end select
						if cstr(xTmpHaiso(3,xIdx))="1" and apstrHyojiTbl(xColIdx+6,xRow) = "o" then
							'発注締時間取得
							if Not(cfGetShiireShime(aplngKigyoCd,aplngTenpoCd,xTmpHaiso(0,xIdx),xTmpHaiso(11,xIdx),Format(Dateadd("d",xColIdx,apstrDispBaseDay),"yyyy/mm/dd"),xTmpHaiso(3,xIdx),xTmpHaiso(2,xIdx),apstrHyojiTbl(xColIdx+6,xRow))) then
								call asDispHTML(99)
								exit function
							end if
						end if
					
					else
					'取引が終了している
						apstrHyojiTbl(xColIdx+6,xRow) = ""
					end if
					
				next
			end if
		next
		
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'WKへ登録
		for xIdx=0 to xRow
			xStr = "INSERT INTO WH_発注状況一覧(SESSIONID,作成日時,発注日,仕入先CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名,当日納品区分"
			xStr = xStr & ",仕入先名,選択,締時間,件数,金額,当日納品日,納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,納品日7"
			xStr = xStr & ",当日発注日,実際発注日1,実際発注日2,実際発注日3,実際発注日4,実際発注日5,実際発注日6,実際発注日7,優先順位 "
			xStr = xStr & ",当日ｺﾒﾝﾄ,発注ｺﾒﾝﾄ1,発注ｺﾒﾝﾄ2,発注ｺﾒﾝﾄ3,発注ｺﾒﾝﾄ4,発注ｺﾒﾝﾄ5,発注ｺﾒﾝﾄ6,発注ｺﾒﾝﾄ7 "
			xStr = xStr & ",企業CD,店舗CD,部門CD,発注ｺﾒﾝﾄ使用ﾌﾗｸﾞ) "
			xStr = xStr & " VALUES('"
			xStr = xStr & apstrSessionID & "','" & apstrWkTime & "','" & apstrHacchuDay & "'," 
			xStr = xStr & apstrHyojiTbl(0,xIdx) & ",0," & apstrHyojiTbl(23,xIdx) & ",'" & apstrHyojiTbl(25,xIdx) & "'," & apstrHyojiTbl(24,xIdx) & ",'"
			xStr = xStr & apstrHyojiTbl(1,xIdx) & "','" & apstrHyojiTbl(2,xIdx) & "','" 
			xStr = xStr & apstrHyojiTbl(3,xIdx) & "'," & apstrHyojiTbl(4,xIdx) & "," & apstrHyojiTbl(5,xIdx) 
			for xCol=6 to 22
				xStr = xStr & ",'" & apstrHyojiTbl(xCol,xIdx) & "'"
			next
			for xCol=27 to 34
				xStr = xStr & ",'" & apstrHyojiTbl(xCol,xIdx) & "'"
			next
			xStr = xStr & "," & aplngKigyoCd & "," & aplngTenpoCd & "," & aplngBumonCd & "," & apHacchuCommentColFlgTbl(0,xIdx)
			xStr = xStr & ")"
			objConn.execute(xStr)
			if err<>0 then
				call asDispHTML(99)
				call csOutputLogTxt(err.number, "afGetShiire(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")
				exit function
			end if
		next			
	case SQL_NG
	'エラー
		call asDispHTML(99)
		exit function
	end select
			
	afGetShiire=true
	
end function
%>

<%
function afGetShuryoDay(pKigyo,pTenpo,pShiire,rShuryoDay)
'************************************************************************
'*  関数名　　: afGetShuryoDay() 
'*  版数　　　: 001
'*  機能概要　: M_店舗仕入先選択の取引終了日取得
'*  引数　　　: pKigyo 企業CD,pTenpo 店舗CD, pShiire 仕入先CD
'*  引数　　　: rShuryoDay 取引終了日（out)
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/05/16 Ver 8.5.16 新規作成  by 大庭
'*  　　　　　: Rev 12.12.18 WITH (NOLOCK)追加 by 吉村
'************************************************************************
Dim xStr
Dim xTemp()

	afGetShuryoDay=false
	
	xStr = "select 取引終了日 from M_店舗仕入先選択 WITH (NOLOCK) "
	xStr = xStr & "where 企業CD=" & pKigyo
	xStr = xStr & "  and 店舗CD=" & pTenpo
	xStr = xStr & "  and 仕入先CD=" & pShiire
	
	Select Case cfGetSearchData(xStr,rShuryoDay,false)
	case SQL_NG
		'エラー
		call asDispHTML(99)
		call csOutputLogTxt(err.number, "afGetShuryoDay(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")
		exit function
	case SQL_DATA_NONE
		'データ無し
		call asDispHTML(98)
		exit function
	end select
	
	
	afGetShuryoDay=true

end function
%>

<%
Sub afSetHachuPtn(pKbn,pHaiso,pIdx,pRow,pSpanDay,pHacchuDay)
'************************************************************************
'*  関数名　　: afSetHachuPtn() 
'*  版数　　　: 001
'*  機能概要　: 納品日に対する発注日取得
'*  引数　　　: pKbn 納品区分, pHaiso 配送ﾊﾟﾀｰﾝﾏｽﾀ, pIdx 配送情報格納列
'*  引数　　　: pRow 配送情報格納行, pSpanDay 基点日からの日数
'*  戻り値　　: pHacchuDay 発注日
'*  備考　　　:
'*  更新履歴　: 2005/02/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xNYobi	'納品日曜日区分
Dim xSpan	'納品日-発注日間の日数

	xNYobi=apintBaseWeekDay+pSpanDay
	Do until xNYobi<=7
		xNYobi=xNYobi-7
	loop
	if IsNull(pHaiso(xNYobi+3,pRow)) then
	'配送ﾊﾟﾀｰﾝ未設定時(基本ﾊﾟﾀｰﾝ)
		pHaiso(xNYobi+pIdx,pRow)=xNYobi-1
		if pHaiso(xNYobi+pIdx,pRow)=0 then
			pHaiso(xNYobi+pIdx,pRow)=7
		end if
	end if
	if cint(pHaiso(xNYobi+pIdx,pRow))=0 then
	'納品日でない
		pHacchuDay=""
	else
		if cint(pKbn)=1 then
		'当日発注
			xSpan=0
		else
			if cint(pHaiso(xNYobi+pIdx,pRow))>=xNYobi then
				xSpan=xNYobi-cint(pHaiso(xNYobi+pIdx,pRow))+7
			else
				xSpan=xNYobi-cint(pHaiso(xNYobi+pIdx,pRow))
			end if
		end if
		pHacchuDay=Format(DateAdd("d",-xSpan,DateAdd("d",pSpanDay,apstrDispBaseDay)),"yyyy/mm/dd")
	end if

end sub
%>

<%
function afDelWk()
'************************************************************************
'*  関数名　　: afDelWk() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブル削除
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/02/24 Ver 001 版数を001とする  by 山村
'************************************************************************

	afDelWk = false
	
	on error resume next
	
	'ワークテーブルのデータ削除
	xStr = "DELETE FROM WH_発注状況一覧 "
	xStr = xStr & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xStr = xStr & " AND 作成日時 = '" & apstrWkTime & "'"
	
	objConn.execute(xStr)
	
	if err <> 0 then
		call asDispHTML(99)
		call csOutputLogTxt(err.number, "afDelWk(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")
		exit function
	end if

	afDelWk = true

End function
%>

<%
function afGetHyojiDataTbl()
'************************************************************************
'*  関数名　　: function afGetHyojiDataTbl() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルから表示データ取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/14 Ver 001 版数を001とする  by 志藤
'*        　　: Rev 12.8.10 発注コメント機能追加対応 by tamura
'*  　　　　　: Rev 12.12.18 WITH (NOLOCK)追加 by 吉村
'************************************************************************
Dim xIdx

	afGetHyojiDataTbl = false
	
	'ワークテーブルからデータ取得
	xStr = "SELECT WH_発注状況一覧.仕入先CD,仕入先名,選択,締時間,件数,金額"
	xStr = xStr & ",当日納品日,納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,納品日7"
	xStr = xStr & ",WH_発注状況一覧.配送部門CD,WH_発注状況一覧.配送ﾊﾟﾀｰﾝCD,TBL_CNT.配送件数,当日納品区分,WH_発注状況一覧.配送ﾊﾟﾀｰﾝ名"
	xStr = xStr & ",当日ｺﾒﾝﾄ,発注ｺﾒﾝﾄ1,発注ｺﾒﾝﾄ2,発注ｺﾒﾝﾄ3,発注ｺﾒﾝﾄ4,発注ｺﾒﾝﾄ5,発注ｺﾒﾝﾄ6,発注ｺﾒﾝﾄ7,発注ｺﾒﾝﾄ使用ﾌﾗｸﾞ "
	xStr = xStr & " FROM WH_発注状況一覧 WITH (NOLOCK)"
	xStr = xStr & " LEFT JOIN (SELECT COUNT(配送ﾊﾟﾀｰﾝCD) 配送件数,SESSIONID,作成日時,仕入先CD,配送部門CD"
	xStr = xStr & "            FROM WH_発注状況一覧 WITH (NOLOCK)"
	xStr = xStr & "            WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrWkTime & "'"
	xStr = xStr & "              AND 発注日='" & apstrHacchuDay & "'"
	xStr = xStr & "            GROUP BY 仕入先CD,配送部門CD,SESSIONID,作成日時) TBL_CNT"
	xStr = xStr & "        ON WH_発注状況一覧.SESSIONID=TBL_CNT.SESSIONID" 
	xStr = xStr & "       AND WH_発注状況一覧.作成日時=TBL_CNT.作成日時" 
	xStr = xStr & "       AND WH_発注状況一覧.仕入先CD=TBL_CNT.仕入先CD" 
	xStr = xStr & "       AND WH_発注状況一覧.配送部門CD=TBL_CNT.配送部門CD" 
	xStr = xStr & " WHERE WH_発注状況一覧.SESSIONID='" & apstrSessionID & "' AND WH_発注状況一覧.作成日時='" & apstrWkTime & "'"
	xStr = xStr & "   AND WH_発注状況一覧.発注日='" & apstrHacchuDay & "'"
	xStr = xStr & " ORDER BY 優先順位,WH_発注状況一覧.仕入先CD,WH_発注状況一覧.配送部門CD,WH_発注状況一覧.配送ﾊﾟﾀｰﾝCD,当日納品区分 DESC"
	apWkResult = cfMkSearchTbl(xStr,apintPageHoko,apintDispKensu,aplngRecNum,apintRecCnt,apstrHyojiTbl,false)
	select case apWkResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'表示データ無し
		call asDispHTML(0)
		exit function
	case SQL_NG
	'エラー
		call asDispHTML(99)
		call csOutputLogTxt(err.number, "afGetHyojiDataTbl(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")
		exit function
	case else
		if cint(apstrHyojiTbl(16,0))>1 then
			for xIdx=0 to ubound(apstrHyojiTbl,2)
				if ccur(apstrHyojiTbl(0,0))<>ccur(apstrHyojiTbl(0,xIdx)) then
					apstrHyojiTbl(16,0)=xIdx
					exit for
				end if
			next
		end if
		'発注コメント使用有無
		if apHacchuCommentRowFlg = "" or apHacchuCommentRowFlg = 0 then
			apHacchuCommentRowFlg = 0
			for xIdx=0 to ubound(apstrHyojiTbl,2)
				if apstrHyojiTbl(27,xIdx) <> "0" then
					apHacchuCommentRowFlg = 1
					exit for
				end if
			next
		end if
	end select
	
	afGetHyojiDataTbl = true
	
End function
%>

<%
function afWkKoushin()
'************************************************************************
'*  関数名　　: function afWkKoushin() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルを更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/15 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xUpdCd
Dim xUpdChk
Dim xUpdHaisoPtn
Dim xUpdNohinKbn
Dim xIdx
Dim xRow
Dim xFlg
Dim xCd
Dim xHaisoCd
Dim xCnt

	afWkKoushin = false
	
	on error resume next
		
	xUpdCd=Split(Request("hidShiireCd"),",")
	xUpdHaisoPtn=Split(Request("hidHaisoCd"),",")
	xUpdNohinKbn=Split(Request("hidKbn"),",")
	xUpdChk=Split(Request("chkSentaku"),",")
	xCnt=cfArrayCount(xUpdChk,1)-1
	
	'トランザクション開始 
	objConn.BeginTrans
	xRow=0
	for xIdx=0 to ubound(xUpdCd)
		if xCnt>=xRow and xCnt>=0 then
			if cint(xUpdChk(xRow))=cint(xIdx) then
				xFlg=1
				xRow=xRow+1
			else
				xFlg=0
			end if
		else
			xFlg=0
		end if
		
		if Left(Trim(xUpdCd(xIdx)),1)="h" then
			'配送部門
			xHaisoCd=mid(Trim(xUpdCd(xIdx)),2)
			xCd=999999999
		else
			'仕入先
			xHaisoCd=0
			xCd=mid(Trim(xUpdCd(xIdx)),2)
		end if
		
		xStr = "UPDATE WH_発注状況一覧"
		xStr = xStr & " SET 選択=" & xFlg 
		xStr = xStr & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xStr = xStr & "   AND 作成日時 = '" & apstrWkTime & "' "
		xStr = xStr & "   AND 発注日 = '" & apstrHacchuDay & "' "
		xStr = xStr & "   AND 仕入先CD = " & xCd & " "
		xStr = xStr & "   AND 配送部門CD = " & xHaisoCd 
		xStr = xStr & "   AND 配送ﾊﾟﾀｰﾝCD = " & Trim(xUpdHaisoPtn(xIdx)) 
		xStr = xStr & "   AND 当日納品区分 = " & Trim(xUpdNohinKbn(xIdx)) 
		xStr = xStr & "   AND 選択 <> 2"
		objConn.execute(xStr)
		'エラーチェック
		if err <> 0 then
			objConn.RollBackTrans
			call asDispHTML(99)
			call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")
			exit function
		end if
	next
	objConn.CommitTrans
	
	afWkKoushin = true
	
End function
%>


<%
'----------------------------------------------------------------------
'      html作成↓
'----------------------------------------------------------------------%>

<%
Sub asRedirectHacchu()
'************************************************************************
'*  関数名　　: asRedirectHacchu() 
'*  版数　　　: 001
'*  機能概要　: 発注画面へ推移
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xHikisuu

	xHikisuu = ""
	xHikisuu = xHikisuu + "?hidHacchuDay="		& apstrHacchuDay
	xHikisuu = xHikisuu + "&hidTenpoCd="		& aplngTenpoCd
	xHikisuu = xHikisuu + "&hidBumonCd="		& aplngBumonCd
	xHikisuu = xHikisuu + "&hidHBunruiCd="		& Request("hidHBunruiCd")
	xHikisuu = xHikisuu + "&hidTenpoHonbuFlg=0"
	xHikisuu = xHikisuu + "&hidWkTime="			& apstrWkTime
	xHikisuu = xHikisuu + "&hidZensyuRiyou="	& Request("hidZensyuRiyou")
	xHikisuu = xHikisuu + "&hidSyokiHyoji="		& Request("hidSyokiHyoji")
	xHikisuu = xHikisuu + "&hidMenuHyoji="		& Request("hidMenuHyoji")
	xHikisuu = xHikisuu + "&hidIchiranTime="	& Request("hidIchiranTime")
	xHikisuu = xHikisuu + "&hidBaseDay="		& apstrDispBaseDay
	xHikisuu = xHikisuu + "&hidKamoku="			& apstrKamokuCd

	'使用ﾃﾞﾊﾞｲｽﾁｪｯｸ
	If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
		'ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝﾛｸﾞｵﾝ時
		Response.Redirect("../ghf020/default.asp" & xHikisuu)
		Exit Sub
	End If
%>
<body>
	<form action="../ghf020/default.asp"  target="_top" method=POST name=frmHacchu>
		<input type="hidden" name="hidHacchuDay"	value="<% = apstrHacchuDay %>">
		<input type="hidden" name="hidTenpoCd"		value="<% = aplngTenpoCd %>">
		<input type="hidden" name="hidBumonCd"		value="<% = aplngBumonCd %>">
		<input type="hidden" name="hidHBunruiCd"	value="<% = Request("hidHBunruiCd") %>">
		<input type="hidden" name="hidTenpoHonbuFlg"value="0">
		<input type="hidden" name="hidWkTime"		value="<% = apstrWkTime %>">
		<input type="hidden" name="hidZensyuRiyou"	value="<% = Request("hidZensyuRiyou") %>">
		<input type="hidden" name="hidSyokiHyoji"	value="<% = Request("hidSyokiHyoji") %>">
		<input type="hidden" name="hidMenuHyoji"	value="<% = Request("hidMenuHyoji") %>">
		<input type="hidden" name="hidIchiranTime"	value="<%=request("hidIchiranTime")%>">
		<input type="hidden" name="hidBaseDay"		value="<% = apstrDispBaseDay %>">
		<input type="hidden" name="hidKamoku"		value="<%= apstrKamokuCd %>">
		<input type="hidden" name="hidBumonInputKbn" value="<%= Request("hidBumonInputKbn")%>">
	</form>	
</body>
<script Language="JavaScript">
<!--
	frmHacchu.submit();
//-->
</script>
</html>	
<%
End Sub
%>

<%
Function afSetDateHtml(vDate,vSpan)
'************************************************************************
'*  関数名　　: Function afSetDateDayname() 
'*  版数　　　: 001
'*  機能概要　: html用の日付と曜日を返す
'*  引数　　　: vDate:基点日 vSpan:何日目か
'*  戻り値　　: html用の日付と曜日
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xDate
Dim xDayName

	xDate = Format(Dateadd("d",vSpan,vDate),"yyyy/mm/dd")
	xDayName = WeekDayName(WeekDay(xDate),true)
	xDate = Cint(Mid(xDate,6,2)) & "/" & Cint(Right(xDate,2))

	afSetDateHtml = xDate & "<br>" & "(" & xDayName & ")"

End Function
%>

<%
Function afSetNouhin(vData,vDateClass,vSpan,vIdx,vComment)
'************************************************************************
'*  関数名　　: Function afSetDateDayname() 
'*  版数　　　: 001
'*  機能概要　: html用の納品日を返す
'*  引数　　　: vData:納品ﾃﾞｰﾀ; vDateClass:ｸﾗｽ名; vSpan:何日目か(0～7); vIdx:ｲﾝﾃﾞｯｸｽ; vComment:発注ｺﾒﾝﾄ
'*  戻り値　　: html用の納品日
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする  by 神田
'*  　　　　　: Rev 12.8.10 発注コメント機能追加対応 by tamura
'************************************************************************
Dim xClass		'ｸﾗｽ名
Dim xNouhinDate	'納品日
Dim xOnClick	'onclick時処理
Dim xText		'戻り値Text
Dim xCommentDisp

	xClass = vDateClass
	xNouhinDate = Format(Dateadd("d",vSpan,apstrDispBaseDay),"yyyy/mm/dd")
	xOnClick = Chr(34) & "asjNyuryoku('" & xNouhinDate & "','" & vIdx & "');" & Chr(34)
	
	'発注コメント入力有無
	if vComment <> "" then
		xCommentDisp = "|有"
	else
		xCommentDisp = ""
	end if
	
	Select Case vData
		Case "To"	'指定発注日に発注すべき納品日
			xClass = "DeliveryDate"
			xText = "<td class='" & xClass & "' align='center' onclick=" & xOnClick & ">"
			xText = xText & "<font class='Maru Line' color='black'>○</font>" & xCommentDisp & "</td>"

		Case "RTo"	'指定発注日に発注すべき特殊納品日
			xClass = "DeliveryDate"
			xText = "<td class=" & xClass & " align='center' onclick=" & xOnClick & ">"
			xText = xText & "<font class='Maru Line' color='red'>○</font>" & xCommentDisp & "</td>"

		Case "o"	'通常納品日
			xText = "<td class=" & xClass & " align='center' onclick=" & xOnClick & ">"
			xText = xText & "<font class='Maru Line' color='black'>○</font>" & xCommentDisp & "</td>"

		Case "Ro"	'特殊納品日
			xText = "<td class=" & xClass & " align='center' onclick=" & xOnClick & ">"
			xText = xText & "<font class='Maru Line' color='red'>○</font>" & xCommentDisp & "</td>"

		Case "x"	'納品日(過締時間)
			xText = "<td class='" & xClass & "' align='center'>"
			xText = xText & "<font class='Maru' color='black'>×</font>" & xCommentDisp & "</td>"

		Case "Rx"	'特殊納品日取り消し
			xText = "<td class='" & xClass & "' align='center'>"
			xText = xText & "<font class='Maru' color='red'>×</font>" & xCommentDisp & "</td>"

		Case ""	'その他
			xText = "<td class='" & xClass & "' align='center'>"
			xText = xText & "<font color='black'>&nbsp;</font>" & xCommentDisp & "</td>"

		Case Else
			xText = "<td class=" & xClass & " align='center' onclick=" & xOnClick & ">"
			xText = xText & "<font color='black' class='Line'>" & vData & "</font>" & xCommentDisp & "</td>"
			
	End Select
	


	afSetNouhin = xText

End Function
%>

<%
Sub asDetailHtml()
'************************************************************************
'*  関数名　　: Sub asDetailHtml()
'*  版数　　　: 001
'*  機能概要　: 説明文html文
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする  by 神田
'************************************************************************
%>
	<header class="global-header">
	    <table width="100%" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<td>
		<%	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
				'ﾀﾌﾞﾚｯﾄの場合%>
				<div id="divSlideBtn" style="width:80px; height:48px; position:relative; top:0px; left:0px;">
					<canvas id="canvasSlideBtn" width="80px" height="48px"></canvas>
					<font class="arrowBtn" onclick="cfSlidePage('divSlidePage_Detail', 'divInitPage', 'right');">&nbsp;戻　る</font>
					<script>
					<!--
						cfArrowBoxFill("canvasSlideBtn", 80, 48, 16, 4, "left");
						cfArrowBoxStroke("canvasSlideBtn", 80, 48, 16, 4, "left", "dimgray");
					-->
					</script>
				</div>
		<%	End If
			If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
				'ｽﾏｰﾄﾌｫﾝの場合%>
				<div id="divSlideBtn" style="width:70px; height:36px; position:relative; top:0px; left:0px;">
					<canvas id="canvasSlideBtn" width="70px" height="36px"></canvas>
					<font class="arrowBtn" onclick="cfSlidePage('divSlidePage_Detail', 'divInitPage', 'right');">&nbsp;戻　る</font>
					<script>
					<!--
						cfArrowBoxFill("canvasSlideBtn", 70, 36, 9, 4, "left");
						cfArrowBoxStroke("canvasSlideBtn", 70, 36, 9, 4, "left", "dimgray");
					-->
					</script>
				</div>
		<%	End If%>
			</td>
	    </tr>
	    </table>
	</header>

	<div id="divSlideMeisai">
		<table width="100%" align="center" class="tbl_radius tbl_border SlidePage_DetailTbl">
		<tr> 
			<td width="30%" nowrap align="center"><font color="white">項目</font></td>
			<td width="70%" nowrap align="center"><font color="white">内容</font></td>
		</tr>
		<tr>
			<td align="center">発注想定日</td>
 			<td align="left">その日に発注すべき納品日(背景が灰色)を求める仮想の発注日です<br>発注日は画面左上に表示されています<br><b><font color="red">最終的には発注締(発注が確定した)時点で発注日が確定します</font></b></td>
 		</tr>
		<tr>
			<td align="center">基点日</td>
 			<td align="left">一覧画面に表示する納品日の開始日です(一度に表示できるのは8日間)</td>
 		</tr>
		<tr>
			<td align="center">発注未確定分</td>
 			<td align="left">発注入力分で未だ締められていないデータの件数、金額です</td>
 		</tr>
		<tr>
			<td align="center" class="DeliveryDate"><font class="Maru">○</font></td>
 			<td align="left">指定した発注日に設定されている納品日(配送日)</td>
 		</tr>
		<tr>
			<td align="center"><font class="Maru">○</font></td>
 			<td align="left">配送カレンダで設定された納品可能日(配送日)</td>
 		</tr>
		<tr>
			<td align="center"><font class="Maru">×</font></td>
 			<td align="left">納品可能日(配送日)だが締時間(締日)を過ぎた日</td>
 		</tr>
		<tr>
			<td align="center"><font color="red">&nbsp;</font></td>
 			<td align="left">配送カレンダに設定されていない日(未配送日)</td>
 		</tr>
<%if apHacchuCommentRowFlg = "1" then %>
		<tr>
			<td align="center">有</td>
 			<td align="left">発注コメントが登録されている納品日</td>
 		</tr>
<%end if%>
		<tr>
			<td align="center"><font color="red" class="Maru">○</font></td>
 			<td align="left">特殊カレンダで設定されたイレギュラー納品可能日(配送日)</td>
 		</tr>
		<tr>
			<td align="center"><font color="red" class="Maru">×</font></td>
 			<td align="left">特殊カレンダ設定されたイレギュラー未配送日</td>
 		</tr>
		<tr>
			<td align="center"><input type="checkbox" name="chkDemo"></td>
 			<td align="left">チェックをいれて入力ボタンを押下すると複数の仕入先を切り替えながら発注入力ができます<br>
 									※ただし、背景がグレーの納品日のみ</td>
 		</tr>
		<tr id="idSlideToday" class="Today">
			<td align="center">99:99</td>
 			<td align="left">納品日当日の締時間『99:99』まで発注可能です(当日納品)</td>
 		</tr>
		<tr id="idSlideCarry" class="Carry">
			<td align="center">(配送)＊＊</td>
 			<td align="left">自社配送ｾﾝﾀｰ</td>
		</tr>
<%if apHacchuCommentRowFlg = "1" then %>
		<tr>
			<td align="center">
			<%	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
				'ﾀﾌﾞﾚｯﾄの場合%>
				<table width="55px" class="tblCommentBtn">
				<tr>
				    <td width="100%" align="center" valign="middle">入力</td>
				</tr>
				</table>
			<%	End If
				If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
					'ｽﾏｰﾄﾌｫﾝの場合%>
				<table width="100%" class="tblSearchBtn command_radius">
				<tr>
				    <td align="center" valign="middle" style="font-size:12px;">発注コメント入力</td>
				</tr>
				</table>
			<%	End If%>
			</td>
 			<td align="left">クリックをすると発注コメント入力画面が表示されます。</td>
 		</tr>
<%end if%>
		</table>
	</div>
<%
End Sub
%>



<%
'----------------------------------------------------------------------
'      JavaScript関数↓
'----------------------------------------------------------------------%>

<%
Sub asJavaScript()
'************************************************************************
'*  関数名　　: Sub asJavaScript() 
'*  版数　　　: 001
'*  機能概要　: iPhone/iPad時JavaScript関数
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする by 神田
'*  　　　　　: Rev 12.8.10 発注コメント機能追加対応 by tamura
'************************************************************************
%>
<script Language="JavaScript">
<!--
/* command.asp */

//プログラム終了確認
function afAskEnd(){
	<% csAskEnd "発注状況一覧" %>
	return true;
}

//発注入力へ
function asjHacchuNyuryoku(){		
	document.frmKoushin.hidPhase.value = 2;
	document.frmKoushin.submit();
}


/* kensaku.asp */

//曜日取得関数
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.selYear", _
					"document.frmKensaku.selMonth", _
					"document.frmKensaku.selDate","WeekName" %>
	return true;
}

//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}
//デフォルト表示件数取得
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmKensaku.selKensu.value=jchkNo;	
}

//検索ボタン押下処理
function asjSearch(){

	if (csjChkSearch()==false){return false;}

	document.frmKensaku.submit();
	
	return true;
}

//検索ボタン入力チェック
function csjChkSearch()
{
/*
var jYear
var jMonth
var jDate
var jtxtObjct = document.getElementById('txtCalender')
var jtxtValue = jtxtObjct.value
	
	if (jtxtValue.indexOf('/',0) == -1){
	//  yyyymmdd形式
		jYear  = jtxtValue.substr(0,4)
		jMonth = jtxtValue.substr(4,2)
		jDate  = jtxtValue.substr(6,2)
	}else{
	//  yyyy/mm/dd形式
		var jArray = jtxtValue.split('/')
		jYear  = jArray[0]
		jMonth = jArray[1]
		jDate  = jArray[2]
	}
	
	var jDefaultYear = <%=Left(apstrHacchuDay,4)%>;
	
	//日付の妥当性チェック
	if (cfChkCalenderDate('txtCalender')==false){return false;}

	//年の範囲は、デフォルト～デフォルト＋1年
	if (eval(jDefaultYear + 1) < eval(jYear) || eval(jYear) < eval(jDefaultYear)){
		alert("基点日は" + jDefaultYear + "～" + (jDefaultYear+1) + "年の間で入力してください");
		jtxtObjct.focus();
		return false;
	}

	//hidden値の設定
	document.frmKensaku.hidBaseDay.value=jYear + '/' + jMonth + '/' + jDate;
*/
	//日付チェック
	<% csChkDate "document.frmKensaku.selYear","document.frmKensaku.selMonth","document.frmKensaku.selDate" %>
	//hidden値の設定
	document.frmKensaku.hidBaseDay.value = document.frmKensaku.selYear.value + '/' + document.frmKensaku.selMonth.value + '/' + document.frmKensaku.selDate.value;
	document.frmKensaku.hidHacchuDay.value = document.frmKensaku.selYear.value + '/' + document.frmKensaku.selMonth.value + '/' + document.frmKensaku.selDate.value;

	return true;
}


/* meisai.asp */

//検索部disabled制御
function disabledSwitch()
{
    if ($("#divKensakuInput").css("display") == "none")
    {
        $("#fontYajirushi").css("-webkit-transform", "rotate(0deg)");
        $("#divKensakuInput").css("display", "block"); 
    }
    else
    {
        $("#fontYajirushi").css("-webkit-transform", "rotate(-90deg)");
        $("#divKensakuInput").css("display", "none"); 
    }
}

//checkbox選択/全選択
function asjChkbox(chk){
	$(":checkbox:enabled").attr("checked",chk)
}


//次へボタンdisabled制御
function asjDisable(){


}

//個別発注入力フォーム送信 (日付ｸﾘｯｸ時処理)
function asjNyuryoku(vNouhinDate,vIdx){
	var jShiire;
	var jHaiso;
	var jKbn;
	
	if (frmKoushin.hidShiireCd.length>1){
		 jShiire = document.frmKoushin.hidShiireCd[vIdx].value;
		 jHaiso  = document.frmKoushin.hidHaisoCd[vIdx].value;
		 jKbn    = document.frmKoushin.hidKbn[vIdx].value;
	}else{
		 jShiire = document.frmKoushin.hidShiireCd.value;
		 jHaiso  = document.frmKoushin.hidHaisoCd.value;
		 jKbn    = document.frmKoushin.hidKbn.value;
	}

	document.frmKobetsuHacchu.hidShiireCd.value = jShiire;
	document.frmKobetsuHacchu.hidNouhinDay.value = vNouhinDate;
	document.frmKobetsuHacchu.hidHaisoPtn.value = jHaiso;
	document.frmKobetsuHacchu.hidNouhinKbn.value = jKbn;
	document.frmKobetsuHacchu.submit();

}

var subWin
//発注ｺﾒﾝﾄﾎﾟｯﾌﾟｳｲﾝﾄﾞｳを閉じる
function asWindowHattyuCommentChk()
{
	if (subWin!=null){
		subWin.close();
	}
}

//発注コメント入力
function asOpenHattyuCommentSubWin(deviceFlg,xSiireCd,xHaisoCd,xNouhinKbn){
	
	frmHattyuCommentSubwin.hidShiireCd.value = xSiireCd;
	frmHattyuCommentSubwin.hidHaisoPtnCd.value = xHaisoCd;
	frmHattyuCommentSubwin.hidNouhinKbn.value = xNouhinKbn;
			
	var option
	
	option = ''
	
	switch (deviceFlg)
	{
		case 1:
		//ﾀﾌﾞﾚｯﾄ
		case 2:
		//ｽﾏｰﾄﾌｫﾝ
			break;
		default:
		//PC		
			option = 'width=965,height=590,'
			option = option + 'toolbar=no,menubar=no,scrollbar=no,'
			option = option + 'status=no,location=no,resizable=yes'
						
			break;
			
	}
	subWin = window.open('','subWindow',option);
	frmHattyuCommentSubwin.submit();
}

// ボタンの使用可/不可変更
function KoushinBtnDisabledChange(deviceFlg,xBoolean)
{
	switch (deviceFlg)
	{
		case 1:
		//ﾀﾌﾞﾚｯﾄ		
		case 2:
		//ｽﾏｰﾄﾌｫﾝ
			$(".tblSubmitBtn").attr("disabled", xBoolean);
			break;
		default:
		//PC
			parent.fraCommand.afKoushinDisableControl(xBoolean);
			break;
	}
}

//更新前チェック
function ChkKoushin(deviceFlg)
{	
	//更新ボタン制御
	KoushinBtnDisabledChange(deviceFlg,true)
	//チェック
	if(asjInputChk_Comment() == false){
		KoushinBtnDisabledChange(deviceFlg,false);
		return false;
	}
	//確認
	if (confirm("今回編集内容を更新します。よろしいですか？")==false){
		KoushinBtnDisabledChange(deviceFlg,false);
		return false;
	}
	
	return true;
}

//発注コメント入力条件開閉
function disabledHCInputSwitch()
{
    if ($("#divKensakuHCInput").css("display") == "none")
    {
        $("#fontHCInputYajirushi").css("-webkit-transform", "rotate(0deg)");
        $("#divKensakuHCInput").css("display", "block"); 
    }
    else
    {
        $("#fontHCInputYajirushi").css("-webkit-transform", "rotate(-90deg)");
        $("#divKensakuHCInput").css("display", "none"); 
    }
}
//発注コメント明細開閉
function disabledMeisaiSwitch(xIdx)
{
    if ($("#divCommentMeisai" + xIdx).css("display") == "none")
    {
        $("#fontMeisaiYajirushi" + xIdx).css("-webkit-transform", "rotate(0deg)");
        $("#divCommentMeisai" + xIdx).css("display", "block"); 
    }
    else
    {
        $("#fontMeisaiYajirushi" + xIdx).css("-webkit-transform", "rotate(-90deg)");
        $("#divCommentMeisai" + xIdx).css("display", "none"); 
    }
}
<%	Call csFuncChkLength %>     //桁数チェック
<%	Call csFuncChkSQL %>        //SQL文チェック(禁則文字チェック)
<%	Call csFuncChkBracket %>    //中括弧有無チェック(中括弧"{}"は使用不可)
/*
	発注コメント入力チェック
*/
function asjInputChk_Comment(){
	var meisaiGyo
	var index
	
	meisaiGyo = frmMeisai.hidMeisaiGyosu.value
	
	for (index = 0; index < meisaiGyo; index++) {
		if(frmMeisai.elements["hidChangeFlg" + index].value == 1){
			//-- SQL文チェック(禁則文字チェック)
			csFuncChkSQL(frmMeisai.elements["txtComment" + index])
			//-- 文字ﾁｪｯｸ（"{}"使用不可）
			csFuncChkBracket(frmMeisai.elements["txtComment" + index])
			//-- 桁数チェック	
			if (!csFuncChkLength(frmMeisai.elements["txtComment" + index],<%=P_COMMENT_MAXLENGTH%>)){return false};
		}
	}
	
	return true;
}

//-->
</script>
<%
End Sub
%>
<%
function afGetHattyuComment()
'************************************************************************
'*  関数名　　: afGetHattyuComment() 
'*  版数　　　: 001
'*  機能概要　: 発注コメント情報取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.8.10 新規作成 by tamura
'*  　　　　　: Rev 12.12.18 WITH (NOLOCK)追加 by 吉村
'************************************************************************
Dim xIdx		'ｲﾝﾃﾞｯｸｽ
Dim xDate

On Error Resume next

	afGetHattyuComment=false
		
		
		'発注件数，金額取得　発注日に対する→未締分（配送ﾊﾟﾀｰﾝ単位）
		xStr = " SELECT '" & apstrDispBaseDay & "' AS 納品日,WH_発注状況一覧.当日納品日 AS 納品可能状態 "
		xStr = xStr & " ,H_発注ｺﾒﾝﾄF.発注ｺﾒﾝﾄ,H_発注ｺﾒﾝﾄF.更新日付,H_発注ｺﾒﾝﾄF.ﾕｰｻﾞID,H_発注ｺﾒﾝﾄF.締日時,H_発注ｺﾒﾝﾄF.ID "
		xStr = xStr & " FROM WH_発注状況一覧 WITH (NOLOCK)"
		xStr = xStr & " LEFT JOIN H_発注ｺﾒﾝﾄF WITH (NOLOCK) "
		xStr = xStr & " ON WH_発注状況一覧.企業CD = H_発注ｺﾒﾝﾄF.企業CD"
		xStr = xStr & " AND WH_発注状況一覧.店舗CD = H_発注ｺﾒﾝﾄF.店舗CD"
		xStr = xStr & " AND WH_発注状況一覧.部門CD = H_発注ｺﾒﾝﾄF.部門CD"
		xStr = xStr & " AND WH_発注状況一覧.仕入先CD = H_発注ｺﾒﾝﾄF.仕入先CD"
		xStr = xStr & " AND WH_発注状況一覧.配送ﾊﾟﾀｰﾝCD = H_発注ｺﾒﾝﾄF.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & " AND WH_発注状況一覧.当日納品区分 = H_発注ｺﾒﾝﾄF.当日ﾌﾗｸﾞ"
		xStr = xStr & " AND H_発注ｺﾒﾝﾄF.納品日 = '" & apstrDispBaseDay & "'"
		xStr = xStr & " WHERE WH_発注状況一覧.SESSIONID='" & apstrSessionID & "' AND WH_発注状況一覧.作成日時='" & apstrWkTime & "'"
		xStr = xStr & "   AND WH_発注状況一覧.企業CD=" & aplngKigyoCd 
		xStr = xStr & "   AND WH_発注状況一覧.店舗CD=" & aplngTenpoCd 
		xStr = xStr & "   AND WH_発注状況一覧.部門CD=" & aplngBumonCd & " AND WH_発注状況一覧.仕入先CD=" & apHC_ShiireCd 
		xStr = xStr & "   AND WH_発注状況一覧.配送ﾊﾟﾀｰﾝCD=" & apHC_HaisoPtnCd & " AND WH_発注状況一覧.当日納品区分=" & apHC_NouhinKbn 
		
		for xIdx = 1 to 7
			
			xDate = DateAdd("d",xIdx,apstrDispBaseDay)
			
			xStr = xStr & " UNION "
			xStr = xStr & "   SELECT '" & xDate & "' AS 納品日,WH_発注状況一覧.納品日" & xIdx & " AS 納品可能状態 "
			xStr = xStr & " ,H_発注ｺﾒﾝﾄF.発注ｺﾒﾝﾄ,H_発注ｺﾒﾝﾄF.更新日付,H_発注ｺﾒﾝﾄF.ﾕｰｻﾞID,H_発注ｺﾒﾝﾄF.締日時,H_発注ｺﾒﾝﾄF.ID "
			xStr = xStr & " FROM WH_発注状況一覧 WITH (NOLOCK)"
			xStr = xStr & " LEFT JOIN H_発注ｺﾒﾝﾄF WITH (NOLOCK) "
			xStr = xStr & " ON WH_発注状況一覧.企業CD = H_発注ｺﾒﾝﾄF.企業CD"
			xStr = xStr & " AND WH_発注状況一覧.店舗CD = H_発注ｺﾒﾝﾄF.店舗CD"
			xStr = xStr & " AND WH_発注状況一覧.部門CD = H_発注ｺﾒﾝﾄF.部門CD"
			xStr = xStr & " AND WH_発注状況一覧.仕入先CD = H_発注ｺﾒﾝﾄF.仕入先CD"
			xStr = xStr & " AND WH_発注状況一覧.配送ﾊﾟﾀｰﾝCD = H_発注ｺﾒﾝﾄF.配送ﾊﾟﾀｰﾝCD"
			xStr = xStr & " AND WH_発注状況一覧.当日納品区分 = H_発注ｺﾒﾝﾄF.当日ﾌﾗｸﾞ"
			xStr = xStr & " AND H_発注ｺﾒﾝﾄF.納品日 = '" & xDate & "'"
			xStr = xStr & " WHERE WH_発注状況一覧.SESSIONID='" & apstrSessionID & "' AND WH_発注状況一覧.作成日時='" & apstrWkTime & "'"
			xStr = xStr & "   AND WH_発注状況一覧.企業CD=" & aplngKigyoCd 
			xStr = xStr & "   AND WH_発注状況一覧.店舗CD=" & aplngTenpoCd  
			xStr = xStr & "   AND WH_発注状況一覧.部門CD=" & aplngBumonCd & " AND WH_発注状況一覧.仕入先CD=" & apHC_ShiireCd 
			xStr = xStr & "   AND WH_発注状況一覧.配送ﾊﾟﾀｰﾝCD=" & apHC_HaisoPtnCd & " AND WH_発注状況一覧.当日納品区分=" & apHC_NouhinKbn 		

		next

		xStr = xStr & " ORDER BY 1,7 "

		select case cfMkArraySearchData(xStr,aplngRecCnt,apstrHattyuCommentHyojiTbl,false)
		case SQL_SUCCESS
		case SQL_NG
		'エラー
			call asMakeErrorHTML(99)
			call csOutputLogTxt(err.number, "afGetHattyuComment(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")	
			exit function
		case else
		end select

				
	afGetHattyuComment=true

end function
%>
<%
function afGetHattyuCommentSumahoTablet()
'************************************************************************
'*  関数名　　: afGetHattyuCommentSumahoTablet() 
'*  版数　　　: 001
'*  機能概要　: 発注コメント情報取得（スマホ・タブレット）
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.8.10 新規作成 by tamura
'*  　　　　　: Rev 12.12.18 WITH (NOLOCK)追加 by 吉村
'************************************************************************
Dim xIdx		'ｲﾝﾃﾞｯｸｽ
Dim xDate

On Error Resume next

	afGetHattyuCommentSumahoTablet=false
				
		'発注件数，金額取得　発注日に対する→未締分（配送ﾊﾟﾀｰﾝ単位）
		xStr = " SELECT '" & apstrDispBaseDay & "' AS 発注日,WH_発注状況一覧.当日納品日 AS 納品可能状態 "
		xStr = xStr & " ,H_発注ｺﾒﾝﾄF.発注ｺﾒﾝﾄ,H_発注ｺﾒﾝﾄF.更新日付,H_発注ｺﾒﾝﾄF.ﾕｰｻﾞID,H_発注ｺﾒﾝﾄF.締日時,H_発注ｺﾒﾝﾄF.ID "
		xStr = xStr & " ,COUNT(入力件数用F.企業CD) AS 入力件数 "
		xStr = xStr & " FROM WH_発注状況一覧 WITH (NOLOCK)"
		xStr = xStr & " LEFT JOIN H_発注ｺﾒﾝﾄF WITH (NOLOCK) "
		xStr = xStr & " ON WH_発注状況一覧.企業CD = H_発注ｺﾒﾝﾄF.企業CD"
		xStr = xStr & " AND WH_発注状況一覧.店舗CD = H_発注ｺﾒﾝﾄF.店舗CD"
		xStr = xStr & " AND WH_発注状況一覧.部門CD = H_発注ｺﾒﾝﾄF.部門CD"
		xStr = xStr & " AND WH_発注状況一覧.仕入先CD = H_発注ｺﾒﾝﾄF.仕入先CD"
		xStr = xStr & " AND WH_発注状況一覧.配送ﾊﾟﾀｰﾝCD = H_発注ｺﾒﾝﾄF.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & " AND WH_発注状況一覧.当日納品区分 = H_発注ｺﾒﾝﾄF.当日ﾌﾗｸﾞ"
		xStr = xStr & " AND H_発注ｺﾒﾝﾄF.納品日 = '" & apstrDispBaseDay & "'"
		xStr = xStr & " LEFT JOIN H_発注ｺﾒﾝﾄF AS 入力件数用F WITH (NOLOCK) "
		xStr = xStr & " ON WH_発注状況一覧.企業CD = 入力件数用F.企業CD"
		xStr = xStr & " AND WH_発注状況一覧.店舗CD = 入力件数用F.店舗CD"
		xStr = xStr & " AND WH_発注状況一覧.部門CD = 入力件数用F.部門CD"
		xStr = xStr & " AND WH_発注状況一覧.仕入先CD = 入力件数用F.仕入先CD"
		xStr = xStr & " AND WH_発注状況一覧.配送ﾊﾟﾀｰﾝCD = 入力件数用F.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & " AND WH_発注状況一覧.当日納品区分 = 入力件数用F.当日ﾌﾗｸﾞ"
		xStr = xStr & " AND 入力件数用F.納品日 = '" & apstrDispBaseDay & "'"
		xStr = xStr & " WHERE WH_発注状況一覧.SESSIONID='" & apstrSessionID & "' AND WH_発注状況一覧.作成日時='" & apstrWkTime & "'"
		xStr = xStr & "   AND WH_発注状況一覧.企業CD=" & aplngKigyoCd 
		xStr = xStr & "   AND WH_発注状況一覧.店舗CD=" & aplngTenpoCd 
		xStr = xStr & "   AND WH_発注状況一覧.部門CD=" & aplngBumonCd & " AND WH_発注状況一覧.仕入先CD=" & apHC_ShiireCd 
		xStr = xStr & "   AND WH_発注状況一覧.配送ﾊﾟﾀｰﾝCD=" & apHC_HaisoPtnCd & " AND WH_発注状況一覧.当日納品区分=" & apHC_NouhinKbn 
		xStr = xStr & " GROUP BY WH_発注状況一覧.発注日,WH_発注状況一覧.当日納品日,H_発注ｺﾒﾝﾄF.発注ｺﾒﾝﾄ,H_発注ｺﾒﾝﾄF.更新日付,H_発注ｺﾒﾝﾄF.ﾕｰｻﾞID,H_発注ｺﾒﾝﾄF.締日時,H_発注ｺﾒﾝﾄF.ID "
		
		for xIdx = 1 to 7
		
			xDate = DateAdd("d",xIdx,apstrDispBaseDay)
			
			xStr = xStr & " UNION "
			xStr = xStr & "   SELECT '" & xDate & "' AS 発注日,WH_発注状況一覧.納品日" & xIdx & " AS 納品可能状態 "
			xStr = xStr & " ,H_発注ｺﾒﾝﾄF.発注ｺﾒﾝﾄ,H_発注ｺﾒﾝﾄF.更新日付,H_発注ｺﾒﾝﾄF.ﾕｰｻﾞID,H_発注ｺﾒﾝﾄF.締日時,H_発注ｺﾒﾝﾄF.ID "
			xStr = xStr & " ,COUNT(入力件数用F.企業CD) AS 入力件数 "
			xStr = xStr & " FROM WH_発注状況一覧 WITH (NOLOCK)"
			xStr = xStr & " LEFT JOIN H_発注ｺﾒﾝﾄF WITH (NOLOCK) "
			xStr = xStr & " ON WH_発注状況一覧.企業CD = H_発注ｺﾒﾝﾄF.企業CD"
			xStr = xStr & " AND WH_発注状況一覧.店舗CD = H_発注ｺﾒﾝﾄF.店舗CD"
			xStr = xStr & " AND WH_発注状況一覧.部門CD = H_発注ｺﾒﾝﾄF.部門CD"
			xStr = xStr & " AND WH_発注状況一覧.仕入先CD = H_発注ｺﾒﾝﾄF.仕入先CD"
			xStr = xStr & " AND WH_発注状況一覧.配送ﾊﾟﾀｰﾝCD = H_発注ｺﾒﾝﾄF.配送ﾊﾟﾀｰﾝCD"
			xStr = xStr & " AND WH_発注状況一覧.当日納品区分 = H_発注ｺﾒﾝﾄF.当日ﾌﾗｸﾞ"
			xStr = xStr & " AND H_発注ｺﾒﾝﾄF.納品日 = '" & xDate & "'"
			xStr = xStr & " LEFT JOIN H_発注ｺﾒﾝﾄF AS 入力件数用F WITH (NOLOCK) "
			xStr = xStr & " ON WH_発注状況一覧.企業CD = 入力件数用F.企業CD"
			xStr = xStr & " AND WH_発注状況一覧.店舗CD = 入力件数用F.店舗CD"
			xStr = xStr & " AND WH_発注状況一覧.部門CD = 入力件数用F.部門CD"
			xStr = xStr & " AND WH_発注状況一覧.仕入先CD = 入力件数用F.仕入先CD"
			xStr = xStr & " AND WH_発注状況一覧.配送ﾊﾟﾀｰﾝCD = 入力件数用F.配送ﾊﾟﾀｰﾝCD"
			xStr = xStr & " AND WH_発注状況一覧.当日納品区分 = 入力件数用F.当日ﾌﾗｸﾞ"
			xStr = xStr & " AND 入力件数用F.納品日 = '" & xDate & "'"
			xStr = xStr & " WHERE WH_発注状況一覧.SESSIONID='" & apstrSessionID & "' AND WH_発注状況一覧.作成日時='" & apstrWkTime & "'"
			xStr = xStr & "   AND WH_発注状況一覧.企業CD=" & aplngKigyoCd 
			xStr = xStr & "   AND WH_発注状況一覧.店舗CD=" & aplngTenpoCd  
			xStr = xStr & "   AND WH_発注状況一覧.部門CD=" & aplngBumonCd & " AND WH_発注状況一覧.仕入先CD=" & apHC_ShiireCd 
			xStr = xStr & "   AND WH_発注状況一覧.配送ﾊﾟﾀｰﾝCD=" & apHC_HaisoPtnCd & " AND WH_発注状況一覧.当日納品区分=" & apHC_NouhinKbn 
			xStr = xStr & " GROUP BY WH_発注状況一覧.納品日" & xIdx & ",H_発注ｺﾒﾝﾄF.発注ｺﾒﾝﾄ,H_発注ｺﾒﾝﾄF.更新日付,H_発注ｺﾒﾝﾄF.ﾕｰｻﾞID,H_発注ｺﾒﾝﾄF.締日時,H_発注ｺﾒﾝﾄF.ID "		

		next

		xStr = xStr & " ORDER BY 1,7 "

		select case cfMkArraySearchData(xStr,aplngRecCnt,apstrHattyuCommentHyojiTbl,false)
		case SQL_SUCCESS
		case SQL_NG
		'エラー
			call asMakeErrorHTML(99)
			call csOutputLogTxt(err.number, "afGetHattyuComment(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")	
			exit function
		case else
		end select

				
	afGetHattyuCommentSumahoTablet=true

end function
%>
<%
Function afUpdateComment()
'************************************************************************
'*	関数名	  : Function afUpdateComment
'*	機能概要  : データの更新
'*	引数	  : なし
'*	戻り値	  : True:正常時、False:異常時
'*	備考	  : 
'*  更新履歴  : Rev 12.8.10 新規作成 by tamura
'*  　　　　　: Rev 12.12.18 WITH (NOLOCK)追加 by 吉村
'************************************************************************
Dim apstrDetail
Dim xStr
Dim xTemp
Dim xIdx
Dim xRecCnt
Dim objBASP

Dim apstrComment				'発注コメント 入力データ
Dim apstrCommentRep				'発注コメント 登録用変換後
Dim xstrCommentDelBr			'発注コメント 改行のみ時用
Dim apstrSaisyuKoushinNitiji	'最終更新日時(H_発注ｺﾒﾝﾄF)
Dim apintKoushinFlg				'更新フラグ(明細行毎)
Dim apstrNouhinBi				'納品日
Dim apstrKoushinBi				'他ﾕｰｻﾞ更新チェック用
Dim apstrID						'登録済ID H_発注ｺﾒﾝﾄF (更新用)
Dim xLoopSu						'明細行数(発注コメント部)
Dim apKoushinDataUmuFlg			'更新データ有無フラグ(0:無し、1:有り)
Dim apintMsgCd					'メッセージコード	
Dim xUpdDate					'更新日付 締時間跨ぎﾁｪｯｸ・更新時使用
Dim xUpdateCount				'更新件数


	afUpdateComment = False
		
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"
		
'エラー時も次のステップへ進む
On Error Resume Next

    '■■■■■操作ログ出力(更新開始)■■■■■
    Call asPutUserActionLog_Update_Start

	'-----エラーログ用設定(始)------
	apstrDetail = ""
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		apstrDetail = "afUpdateComment(comment_ipad.asp):"
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		apstrDetail = "afUpdateComment(comment_iphone.asp):"
	End If
	if apstrDetail = "" then
		'PC
		apstrDetail = "afUpdateComment(comment_meisai.asp):"
	end if	
	'-----エラーログ用設定(終)------


	'更新日付
	xUpdDate = FORMAT(now,"yyyy/mm/dd") & " " & FORMAT(now,"hh:nn:ss")	
	
	xLoopSu = request("hidMeisaiGyosu")
	
	apKoushinDataUmuFlg = 0
	xUpdateCount = 0
	
	'DB接続
	If Not(cfConnectDatabase) Then
		call csOutputLogTxt(err.number, apstrDetail & err.Description, "Error","ghf100")
		call asMakeErrorHTML(99)
		Exit Function
	End If

	
'********** 発注時間日跨ぎチェック（始）**********
	
	Dim xShimeTime
	Dim xEigyosyoCd		'営業所コード
	Dim xChkTime
	

	'営業所CD取得
	xStr = "SELECT IsNull(M_仕入先営業所設定.営業所CD,0) 営業所CD "
	xStr = xStr & " FROM M_仕入先営業所設定 WITH (NOLOCK) "
	xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & " AND 店舗CD = " & aplngTenpoCd
	xStr = xStr & " AND 仕入先CD = " & apHC_ShiireCd
	Select Case cfGetSearchData(xStr, xEigyosyoCd, False)
		Case SQL_NG
			call csOutputLogTxt(err.number, apstrDetail & err.Description & "【SQL】" & xStr, "Error","ghf100")
			call asMakeErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE
			xEigyosyoCd = 0
	End Select
		
	'発注締時間の取得
	if cfGetShiireShime(aplngKigyoCd,aplngTenpoCd,apHC_ShiireCd,_ 
						xEigyosyoCd,apstrHacchuDay,_
						apHC_NouhinKbn,apHC_HaisoPtnCd,xShimeTime) = false then
		call csOutputLogTxt(err.number, apstrDetail & err.Description, "Error","ghf100")
		call asMakeErrorHTML(99)
		exit function
	end if

	'-----発注締時間チェック(始)----
	'締時間またぎﾁｪｯｸ
	if cstr(xShimeTime) < cstr(mid(apstrChkWkUpdateTime,12,5)) then
		xChkTime = Format(dateadd("d",1,apstrChkWkUpdateTime),"yyyy/mm/dd") & " " & xShimeTime
	else
		xChkTime = Format(apstrChkWkUpdateTime,"yyyy/mm/dd") & " " & xShimeTime
	end if
	if xChkTime > apstrChkWkUpdateTime and xChkTime <= xUpdDate then
		'日跨ぎ
		call asMakeErrorHTML(4)
		Exit Function
	end if
	'-----発注締時間チェック(終)----
	
	xChkTime = ""
	
	'-----発注締時間チェック(始)----
	Dim xKirikaeTime
	
	'営業所CD取得
	' 発注日切替時刻を取得
	xStr = "select 発注日切替時間 from M_ｺﾝﾄﾛｰﾙ WITH (NOLOCK) where ID = 1"
	'SQL実行
	Select Case cfGetSearchData(xStr, xKirikaeTime, False)
		Case SQL_SUCCESS
		Case Else
			call csOutputLogTxt(err.number, apstrDetail & err.Description & "【SQL】" & xStr, "Error","ghf100")
			call asMakeErrorHTML(99)
			Exit Function
	End Select
	
	'締時間またぎﾁｪｯｸ
	if cstr(xKirikaeTime) < cstr(mid(apstrChkWkUpdateTime,12,5)) then
		xChkTime = Format(dateadd("d",1,apstrChkWkUpdateTime),"yyyy/mm/dd") & " " & xKirikaeTime
	else
		xChkTime = Format(apstrChkWkUpdateTime,"yyyy/mm/dd") & " " & xKirikaeTime
	end if
	if xChkTime > apstrChkWkUpdateTime and xChkTime <= xUpdDate then
		'日跨ぎ
		call asMakeErrorHTML(4)
		Exit Function
	end if
	
	'-----発注締時間チェック(終)----
	
	'********** 発注時間日跨ぎチェック（終）**********
	
	
	objConn.BeginTrans			'トランザクション
	
	for xIdx = 0 to xLoopSu
	
		apintKoushinFlg = request("hidChangeFlg" & xIdx)

		if apintKoushinFlg = "1" then
			apstrComment = Trim(CStr(Request("txtComment" & xIdx)))
			apstrSaisyuKoushinNitiji = request("hidKoushinBi" & xIdx)
			apstrID = request("hidID" & xIdx)
			apstrNouhinBi = request("hidNouhinBi" & xIdx)
			apstrKoushinBi = request("hidKoushinBi" & xIdx)
		
			'--- 発注コメント入力の改行コードを処理
			apstrCommentRep = Replace(apstrComment, vbCrLf, "'+ char(13) + char(10) +'")
			if apstrCommentRep = apstrComment then
				apstrCommentRep = Replace(apstrComment, vbCr, "'+ char(13) + char(10) +'")
			end if
			if apstrCommentRep = apstrComment then
				apstrCommentRep = Replace(apstrComment, vbLf, "'+ char(13) + char(10) +'")
			end if
			'--- 改行コードのみの場合の処理
			xstrCommentDelBr = Replace(apstrComment, vbCrLf, "")
			if xstrCommentDelBr = apstrComment then
				xstrCommentDelBr = Replace(apstrComment, vbCr, "")
			end if
			if xstrCommentDelBr = apstrComment then
				xstrCommentDelBr = Replace(apstrComment, vbLf, "")
			end if
			if Trim(xstrCommentDelBr) = "" then 
				apstrComment	= ""
				apstrCommentRep	= ""
			end if
			
			if apstrID = "" then
			'新規登録処理
				'--- insert
				if apstrCommentRep <> "" then
					'チェック
					xStr = "SELECT 更新日付 FROM H_発注ｺﾒﾝﾄF "
					xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
					xStr = xStr & " AND 店舗CD = " & aplngTenpoCd
					xStr = xStr & " AND 部門CD = " & aplngBumonCd
					xStr = xStr & " AND 仕入先CD = " & apHC_ShiireCd
					xStr = xStr & " AND 配送パターンCD = " & apHC_HaisoPtnCd
					xStr = xStr & " AND 当日ﾌﾗｸﾞ = " & apHC_NouhinKbn
					xStr = xStr & " AND 納品日 = '" & apstrNouhinBi & "'"
					xStr = xStr & " AND 締ﾌﾗｸﾞ = 0"
					select case cfGetSearchData(xStr,xTemp,false)
					case SQL_SUCCESS
						'他のユーザに新規登録されている
						call asMakeErrorHTML(3)
						exit Function
					case SQL_NG
						call csOutputLogTxt(err.number, apstrDetail & err.Description & "【SQL】" & xStr, "Error","ghf100")
						call asMakeErrorHTML(99)
						exit Function
					end select
				
					
					'登録
					xStr = ""
					xStr = xStr & " INSERT INTO H_発注コメントF"
					xStr = xStr & " ("
					xStr = xStr & "企業CD"
					xStr = xStr & ",店舗CD"
					xStr = xStr & ",部門CD"
					xStr = xStr & ",仕入先CD"
					xStr = xStr & ",営業所CD"
					xStr = xStr & ",配送パターンCD"
					xStr = xStr & ",当日ﾌﾗｸﾞ"
					xStr = xStr & ",納品日"
					xStr = xStr & ",発注ｺﾒﾝﾄ"
					xStr = xStr & ",発注日"
					xStr = xStr & ",締ﾌﾗｸﾞ"
					xStr = xStr & ",締日時"
					xStr = xStr & ",ﾕｰｻﾞID"
					xStr = xStr & ",更新日付"
					xStr = xStr & "	) VALUES ("
					xStr = xStr & " " & aplngKigyoCd
					xStr = xStr & " ," & aplngTenpoCd
					xStr = xStr & " ," & aplngBumonCd
					xStr = xStr & " ," & apHC_ShiireCd
					xStr = xStr & " ,0"
					xStr = xStr & " ," & apHC_HaisoPtnCd
					xStr = xStr & " ," & apHC_NouhinKbn
					xStr = xStr & " ,'" & apstrNouhinBi & "'"
					xStr = xStr & " ,'" & apstrCommentRep & "'"
					xStr = xStr & " ,''"
					xStr = xStr & " ,0"
					xStr = xStr & " ,''"
					xStr = xStr & " ,'" & CStr(Session("LogonID")) & "'"
					xStr = xStr & " ,'" & xUpdDate & "'"
					xStr = xStr & " )"
				
					'■■■■■操作ログ出力(更新)■■■■■
					call asPutUserActionLog_Update(apHC_HaisoPtnCd,apHC_NouhinKbn,apstrNouhinBi,apstrCommentRep,0)
					xUpdateCount = xUpdateCount + 1
				
					objConn.execute xStr, xRecCnt
					if err<>0 then
						objConn.RollbackTrans
						call csOutputLogTxt(err.number, apstrDetail & err.Description & "【SQL】" & xStr, "Error","ghf100")
						call asMakeErrorHTML(9)
						Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
						Exit Function
					end if
					Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
					
					apKoushinDataUmuFlg=1
				end if
			else
			'更新・削除処理
	
				xStr = "SELECT 更新日付 FROM H_発注ｺﾒﾝﾄF WHERE ID = " & apstrID
				select case cfGetSearchData(xStr,xTemp,false)
				case SQL_DATA_NONE
					'データ削除されている
					call asMakeErrorHTML(3)
					exit Function
				case SQL_NG
					call csOutputLogTxt(err.number, apstrDetail & err.Description & "【SQL】" & xStr, "Error","ghf100")
					call asMakeErrorHTML(99)
					exit Function
				end select
			
				'他で更新されていないかのチェック
				if apstrKoushinBi < xTemp then
					call asMakeErrorHTML(3)
					exit function
				end if
				
				if apstrCommentRep <> "" then
				'更新処理
					xStr = ""
					xStr = xStr & " UPDATE H_発注ｺﾒﾝﾄF SET"
					xStr = xStr & "	発注ｺﾒﾝﾄ = '" & apstrCommentRep & "'"
					xStr = xStr & "	,ﾕｰｻﾞID = '" & CStr(Session("LogonID")) & "'"
					xStr = xStr & "	,更新日付 = '" & xUpdDate & "'"
					xStr = xStr & " WHERE ID = '" & apstrID & "'"
					
					'■■■■■操作ログ出力(更新)■■■■■
					call asPutUserActionLog_Update(apHC_HaisoPtnCd,apHC_NouhinKbn,apstrNouhinBi,apstrCommentRep,1)
					xUpdateCount = xUpdateCount + 1
					
					objConn.execute xStr, xRecCnt
					if err<>0 then
						objConn.RollbackTrans
						call csOutputLogTxt(err.number, apstrDetail & err.Description & "【SQL】" & xStr, "Error","ghf100")
						call asMakeErrorHTML(9)
						Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
						Exit Function
					end if
					Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
					
					apKoushinDataUmuFlg=1
				else
				'削除処理
			'--- delete
					xStr = ""
					xStr = xStr & " DELETE FROM H_発注ｺﾒﾝﾄF"
					xStr = xStr & " WHERE ID = '" & apstrID & "'"
					
					'■■■■■操作ログ出力(更新)■■■■■
					call asPutUserActionLog_Update(apHC_HaisoPtnCd,apHC_NouhinKbn,apstrNouhinBi,apstrCommentRep,2)
					xUpdateCount = xUpdateCount + 1

					'--- SQL実行
					objConn.EXECUTE xStr, xRecCnt
						
					If err<>0 Then
						objConn.RollbackTrans
						call csOutputLogTxt(err.number, apstrDetail & err.Description & "【SQL】" & xStr, "Error","ghf100")
						call asMakeErrorHTML(9)
						Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
						Exit Function
					End If
					Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
					
					apKoushinDataUmuFlg=1
				end if
			end if
		end if
	next
	
	objConn.CommitTrans		'コミット
	
	'■■■■■操作ログ出力(更新終了)■■■■■
    Call asPutUserActionLog_Update_End(xUpdateCount)
	
	'更新後画面表示
	if apKoushinDataUmuFlg = 1 then
		apintMsgCd = 1
	else
		apintMsgCd = 2
	end if
	
	call asMakeErrorHTML(apintMsgCd)
	
	'DB切断
	Call cfCloseDatabase

	afUpdateComment = true
	
End Function
%>

<%
function afGetSentakuNaiyo()
'************************************************************************
'*  関数名　　: afGetSentakuNaiyo() 
'*  版数　　　: 001
'*  機能概要　: 発注コメント選択情報取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.8.10 新規作成 by tamura
'*  　　　　　: Rev 12.12.18 WITH (NOLOCK)追加 by 吉村
'************************************************************************
Dim xTemp		'Temp
Dim xBumonInputKbn		'部門別入力区分

On Error Resume next

	afGetSentakuNaiyo=false
				

		xStr = " SELECT M_店舗.店舗名称,M_部門.部門名称,WH_発注状況一覧.仕入先名,WH_発注状況一覧.配送ﾊﾟﾀｰﾝ名 "
		xStr = xStr & " FROM WH_発注状況一覧 WITH (NOLOCK)"
		xStr = xStr & " LEFT JOIN M_店舗 WITH (NOLOCK) "
		xStr = xStr & " ON WH_発注状況一覧.企業CD = M_店舗.企業CD "
		xStr = xStr & " AND WH_発注状況一覧.店舗CD = M_店舗.店舗CD "
		xStr = xStr & " LEFT JOIN M_部門 WITH (NOLOCK) "
		xStr = xStr & " ON WH_発注状況一覧.企業CD = M_部門.企業CD "
		xStr = xStr & " AND WH_発注状況一覧.店舗CD = M_部門.店舗CD "
		xStr = xStr & " AND WH_発注状況一覧.部門CD = M_部門.部門CD "
		xStr = xStr & " WHERE WH_発注状況一覧.SESSIONID='" & apstrSessionID & "' AND WH_発注状況一覧.作成日時='" & apstrWkTime & "'"
		xStr = xStr & "   AND WH_発注状況一覧.企業CD=" & aplngKigyoCd 
		xStr = xStr & "   AND WH_発注状況一覧.店舗CD=" & aplngTenpoCd 
		xStr = xStr & "   AND WH_発注状況一覧.部門CD=" & aplngBumonCd & " AND WH_発注状況一覧.仕入先CD=" & apHC_ShiireCd 
		xStr = xStr & "   AND WH_発注状況一覧.配送ﾊﾟﾀｰﾝCD=" & apHC_HaisoPtnCd & " AND WH_発注状況一覧.当日納品区分=" & apHC_NouhinKbn 

		select case cfMkArraySearchData(xStr,xTemp,apstrSentakuNaiyoTbl,false)
		case SQL_SUCCESS
		Case SQL_DATA_NONE
			call asErrorTransition(5)
			exit function
		case SQL_NG
		'エラー
			call asErrorTransition(90)
			call csOutputLogTxt(err.number, "afGetSentakuNaiyo(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")	
			exit function
		case else
		end select

				
	afGetSentakuNaiyo=true

end function
%>
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: Sub asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: メッセージ表示のHTML文作成
'*  引数　　　: apintMsgCd :メッセージ種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "更新が終了しました"
	case 2
		apstrMsg = "更新するデータがありませんでした"
	case 3
		apstrMsg = "他ユーザからの更新があったため、更新されませんでした。"
	case 4
		apstrMsg = "締時間を跨いで入力されたため、更新されませんでした。"
	case 5
		apstrMsg = "仕入先の情報が正しく取得できませんでした。<br><br>発注状況一覧画面で<br>再度、検索を実行してください。"
	case 9
		apstrMsg = "更新に失敗しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	case else
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	%>
<body>
<%	'使用ﾃﾞﾊﾞｲｽﾁｪｯｸ
	If cfEqDeviceType(G_CON_DEVICE_TABLET) or cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
	<header class="global-header">
	    <table width="100%" border="0" cellspacing="0" cellpadding="0">
		    <tr>
	        <td width="5px">&nbsp;</td>
			   <td>
						<input type="button" value="閉じる" onclick="top.window.close();"
						 style="font-size:14pt;width:120px;height:50px;" id=button1 name=button1>
	           </td>
		    </tr>
	    </table>
	</header>
<%	end if	%>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><% = apstrMsg %><strong></font></td></tr>

		</td></tr>

	</table>
	
</body>
</html>
	
<%
end sub
%>

<%
Sub asHTMLMeisaiError_iPad(apintMsgCd)
'************************************************************************
'*  関数名　　: Sub asHTMLMeisaiError_iPad() 
'*  版数　　　: 001
'*  機能概要　: 明細画面のエラーHTML文作成(iPad向け)
'*  引数　　　: apintMsgCd :メッセージ種類
'*  備考　　　:
'*  更新履歴　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "更新が終了しました"
	case 2
		apstrMsg = "更新するデータがありませんでした"
	case 3
		apstrMsg = "他ユーザからの更新があったため、更新されませんでした。"
	case 4
		apstrMsg = "締時間を跨いで入力されたため、更新されませんでした。"
	case 5
		apstrMsg = "仕入先の情報が正しく取得できませんでした。<br><br>発注状況一覧画面で<br>再検索を実行してください。"
	case 9
		apstrMsg = "更新に失敗しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	case else
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<title>発注コメント入力</title>
<script src="../../common/javascript/tablet.js"></script>
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender_tablet.js"></script>
<link rel="StyleSheet" type="text/css" href="<%=ORDER_STYLESHEET%>">
<script type="text/javascript">
<!--
function afConfirmChangePage(){return true;}
-->
</script>
</head>
<body>

<header class="global-header">
	    <table width="100%" border="0" cellspacing="0" cellpadding="0">
		    <tr>
	        <td width="5px">&nbsp;</td>
			   <td>
						<input type="button" value="閉じる" onclick="top.window.close();"
						 style="font-size:14pt;width:120px;height:50px;" id=button1 name=button1>
	           </td>
		    </tr>
	    </table>
</header>

<div id="global-main">
	<table width="100%" height="100%">
	<tr>
		<td align="center" valign="center">
			<font class="fontErrorMessage" style="position:relative;top:-100px;"><%= apstrMsg%></font>
		</td>
	</tr>
	</table>
</div>

</body>
</html>
<%
End Sub
%>

<%
Sub asHTMLMeisaiError_iPhone(apintMsgCd)
'************************************************************************
'*	関数名		: asHTMLMeisaiError_iPhone() 
'*	機能概要	: ｴﾗｰ表示
'*	引数		: 無し
'*	備考		:
'*  更新履歴　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "更新が終了しました"
	case 2
		apstrMsg = "更新するデータがありませんでした"
	case 3
		apstrMsg = "他ユーザからの更新があったため、<br>更新されませんでした。"
	case 4
		apstrMsg = "締時間を跨いで入力されたため、<br>更新されませんでした。"
	case 5
		apstrMsg = "仕入先の情報が<br>正しく取得できませんでした。<br><br>発注状況一覧画面で<br>再検索を実行してください。"
	case 9
		apstrMsg = "更新に失敗しました"
	case 99
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	case else
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	end select	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<title>発注コメント入力</title>
<script src="../../common/javascript/tablet.js"></script>
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender_tablet.js"></script>
<link rel="StyleSheet" type="text/css" href="<%=ORDER_STYLESHEET%>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<body onLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">
<header class="global-header">
	<table height="100%">
	<tr>
		<td align="left">
			   <td>
						<input type="button" value="閉じる" onclick="top.window.close();"
						 style="font-size:14pt;width:120px;height:50px;" id=button1 name=button1>
	           </td>
	<tr>
	</table>

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>

</header>

<div id="ErrTable">
	<table width="100%" height="100%">
	<tr>
		<td align="center" valign="center">
			<font class="fontErrorMessage" style="position:relative;top:-30px;"><%=apstrMsg%></font>
		</td>
	</tr>
	</table>
</div>
</body>

<html>
<%
End Sub
%>

<%
Sub asMakeErrorHTML(vErrCd)
'************************************************************************
'*  関数名　　: Sub asMakeErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: vErrCd : エラーコード
'*  備考　　　:
'*  更新履歴　: Rev 12.8.10 新規作成 by tamura
'************************************************************************

	'HTML作成
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Call asHTMLMeisaiError_iPad(vErrCd)
		Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Call asHTMLMeisaiError_iPhone(vErrCd)
		Exit Sub
	End If
	'PC
	Call asDisplayMsg(vErrCd)

End Sub
%>
<%
sub asErrorTransition(vErrCd)
'************************************************************************
'*  関数名		: sub asErrorTransition()
'*  版数		: 003
'*  機能概要	: エラー画面遷移
'*  引数		: vErrCd : エラーコード
'*  備考		:
'*  更新履歴　  : Rev 12.8.10 新規作成 by tamura
'************************************************************************

	'HTML作成
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Call asHTMLMeisaiError_iPad(vErrCd)
		Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Call asHTMLMeisaiError_iPhone(vErrCd)
		Exit Sub
	End If
	
%>
<SCRIPT Language="JavaScript">
<!--
function jump()
{
	top.window.location.href = "error.asp?errorCd=<%=vErrCd%>";
}
 -->
</SCRIPT>
</HEAD>
<BODY onLoad="setTimeout('jump()',0);">
</BODY>
</HTML>
<%
End sub
%>