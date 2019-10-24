<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 表画面を表示
'*  備考        :
'*  更新履歴    : 2002/07/19 Ver 001 版数を001とする  by 中本
'*              : 2005/08/23 Rev5.8.23 表示項目に単価適用区分を追加 by 安倍
'*              : Rev12.9.10 店舗単価適用区分の取得方法が誤っているバグ修正 by 鈴木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
Dim agintError				'エラーCD
Dim agstrKigyoCd			'引継ぎ企業CD
Dim agstrSyokuzaiCd			'引継ぎ食材CD
Dim agstrSyokuzaiID			'引継ぎ食材ID
Dim agstrHyojiTbl()			'表示用配列
Dim xTemp					'Temp変数
Dim i						'カウンタ
Dim j						'カウンタ
Dim k						'カウンタ
Dim agintHyojiKensu			'1ページの最大表示件数
Dim agstrHyojiResult		'改ページ判断フラグ
Dim aglngRecNum				'ページのレコードナンバー
Dim aglngRecCnt				'検索結果データ総数

Dim agstrSentaku

Dim agstrData()
Dim agstrTblData()			'検索結果データ
Dim agintResultFlg			'検索結果フラグ
Dim agintKensakuHoko		'検索方向
Dim agstrSQL				'SQL文
Dim aglngTenpoCnt			'該当店舗数	
Dim aglngKbn

'色定数
Const COLOR_KIGYO = "#ffb466"
Const COLOR_TIKU  = "#ffcd95"
Const COLOR_HEAD  = "#cc3300"

CONST COL_KBN = 0
CONST COL_WKCD = 1
CONST COL_WKNM = 2
CONST COL_GYOSYACD = 3
CONST COL_GYOSYANM = 4
CONST COL_GSYOKUCD = 5
CONST COL_GSYOKUNM = 6
CONST COL_SHIIREKAISHIBI = 7
CONST COL_GYOSYACD_N = 8
CONST COL_GYOSYANM_N = 9
CONST COL_GSYOKUCD_N = 10
CONST COL_GSYOKUNM_N = 11
CONST COL_SYOKUID = 12
CONST COL_KIKAKU = 13
CONST COL_IRISU = 14
CONST COL_HBAIKA = 15
CONST COL_TBAIKA = 16
CONST COL_TANKAKAISHIBI = 17
CONST COL_HSHINBAIKA = 18
CONST COL_TSHINBAIKA = 19
CONST COL_SYOKUID_N = 20
CONST COL_KIKAKU_N = 21
CONST COL_IRISU_N = 22
CONST COL_HBAIKA_N = 23
CONST COL_TBAIKA_N = 24
CONST COL_TANKAKAISHIBI_N = 25
CONST COL_HSHINBAIKA_N = 26
CONST COL_TSHINBAIKA_N = 27
CONST COL_OLD_TTANKA_KUBUN_OLD = 28
CONST COL_OLD_TTANKA_KUBUN_NEW = 29
CONST COL_NEW_TTANKA_KUBUN_OLD = 30
CONST COL_NEW_TTANKA_KUBUN_NEW = 31

CONST COL_ROWSPAN = 32

'メイン
call asMain
%>

<%	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrKigyoCd = Session("wk_ComCD")					'引継ぎ企業CD

	agstrSyokuzaiCd = Request("hidSyokuzaiCd")			'引継ぎ食材CD
	agstrSyokuzaiID = Request("hidSyokuzaiID")			'引継ぎ食材ID
	if Request("hidHyojiKensu") = "" then
		agintHyojiKensu = "10"							'1ページの最大表示件数
	else
		agintHyojiKensu = Request("hidHyojiKensu")		'検索ﾎﾞﾀﾝ押下時
	end if
	if Request("hidHyojiKensu") = "" then
		agstrSentaku = "4"
	else
		agstrSentaku = Request("chkSel")				'検索ﾎﾞﾀﾝ押下時
	end if

	agintError = 0										'エラーコード(初期化)
	aglngRecNum = Request("hidRecNum")					'ページのレコードナンバー
	agintKensakuHoko = Request("hidKensakuHoukou")
	aglngKbn = Request("hidTaishoKbn")
	
	select case Request("hidPhase")
	case "1"
	'データ更新
		'データ更新
		if afDataKoushin = false then exit sub
	case else
	'検索初回時
	end select
	
	'表示データ取得
	if afGetData = false then exit sub

	call asMkArrow
	call asMakeHTML

End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 志藤
'*            : 2005/08/23 Rev5.8.23 表示項目に単価適用区分を追加 by 安倍
'************************************************************************

	afGetData = false

'' upd-sta 2005/08/23 by H.Abe Rev5.8.23
	agstrSQL = " SELECT" 
	agstrSQL = agstrSQL & " WK_全体.企業CD"							' 0
	agstrSQL = agstrSQL & ", WK_全体.企業略称"
	agstrSQL = agstrSQL & ", A_企業食材.業者CD"
	agstrSQL = agstrSQL & ", A_企業食材.業者名称"
	agstrSQL = agstrSQL & ", A_企業食材.業者食材CD"
	agstrSQL = agstrSQL & ", A_企業食材.業者食材名称"
	agstrSQL = agstrSQL & ", A_企業食材.新仕入先開始日"
	agstrSQL = agstrSQL & ", A_企業食材.新業者CD"
	agstrSQL = agstrSQL & ", A_企業食材.新業者名称"
	agstrSQL = agstrSQL & ", A_企業食材.新業者食材CD"
	agstrSQL = agstrSQL & ", A_企業食材.新業者食材名称"				' 10
	agstrSQL = agstrSQL & ", A_企業食材.旧食材ID"
	agstrSQL = agstrSQL & ", A_企業食材.規格"
	agstrSQL = agstrSQL & ", A_企業食材.発注入数"
	agstrSQL = agstrSQL & ", A_企業食材.本部旧売価"
	agstrSQL = agstrSQL & ", A_企業食材.店舗旧売価"
	agstrSQL = agstrSQL & ", A_企業食材.新単価開始日"
	agstrSQL = agstrSQL & ", A_企業食材.本部新売価"
	agstrSQL = agstrSQL & ", A_企業食材.店舗新売価"
	agstrSQL = agstrSQL & ", A_企業食材.新食材ID"
	agstrSQL = agstrSQL & ", A_企業食材.新規格"						' 20
	agstrSQL = agstrSQL & ", A_企業食材.新発注入数"
	agstrSQL = agstrSQL & ", A_企業食材.新本部旧売価"
	agstrSQL = agstrSQL & ", A_企業食材.新店舗旧売価"
	agstrSQL = agstrSQL & ", A_企業食材.新新単価開始日"
	agstrSQL = agstrSQL & ", A_企業食材.新本部新売価"
	agstrSQL = agstrSQL & ", A_企業食材.新店舗新売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
	agstrSQL = agstrSQL & ", A_企業食材.店舗旧単価適用区分"
	agstrSQL = agstrSQL & ", A_企業食材.店舗新単価適用区分"
	agstrSQL = agstrSQL & ", A_企業食材.新店舗旧単価適用区分"
	agstrSQL = agstrSQL & ", A_企業食材.新店舗新単価適用区分"		' 30
'' add-end 2005/08/23 by H.Abe Rev5.8.23
	
	'地区または全て選択時
	if agstrSentaku <> "3" then	
		agstrSQL = agstrSQL & ", WK_全体.地区CD"					' 31
		agstrSQL = agstrSQL & ", WK_全体.地区名称"
		agstrSQL = agstrSQL & ", A_食材地区単価.業者CD"
		agstrSQL = agstrSQL & ", A_食材地区単価.業者名称"
		agstrSQL = agstrSQL & ", A_食材地区単価.業者食材CD"
		agstrSQL = agstrSQL & ", A_食材地区単価.業者食材名称"
		agstrSQL = agstrSQL & ", A_食材地区単価.新仕入先開始日"
		agstrSQL = agstrSQL & ", A_食材地区単価.新業者CD"
		agstrSQL = agstrSQL & ", A_食材地区単価.新業者名称"
		agstrSQL = agstrSQL & ", A_食材地区単価.新業者食材CD"		' 40
		agstrSQL = agstrSQL & ", A_食材地区単価.新業者食材名称"
		agstrSQL = agstrSQL & ", A_食材地区単価.旧食材ID"
		agstrSQL = agstrSQL & ", A_食材地区単価.規格"
		agstrSQL = agstrSQL & ", A_食材地区単価.発注入数"
		agstrSQL = agstrSQL & ", A_食材地区単価.本部旧売価"
		agstrSQL = agstrSQL & ", A_食材地区単価.店舗旧売価"
		agstrSQL = agstrSQL & ", A_食材地区単価.新単価開始日"
		agstrSQL = agstrSQL & ", A_食材地区単価.本部新売価"
		agstrSQL = agstrSQL & ", A_食材地区単価.店舗新売価"
		agstrSQL = agstrSQL & ", A_食材地区単価.新食材ID"			' 50
		agstrSQL = agstrSQL & ", A_食材地区単価.新規格"
		agstrSQL = agstrSQL & ", A_食材地区単価.新発注入数"
		agstrSQL = agstrSQL & ", A_食材地区単価.新本部旧売価"
		agstrSQL = agstrSQL & ", A_食材地区単価.新店舗旧売価"
		agstrSQL = agstrSQL & ", A_食材地区単価.新新単価開始日"
		agstrSQL = agstrSQL & ", A_食材地区単価.新本部新売価"
		agstrSQL = agstrSQL & ", A_食材地区単価.新店舗新売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", A_食材地区単価.店舗旧単価適用区分"
		agstrSQL = agstrSQL & ", A_食材地区単価.店舗新単価適用区分"
		agstrSQL = agstrSQL & ", A_食材地区単価.新店舗旧単価適用区分"	' 60
		agstrSQL = agstrSQL & ", A_食材地区単価.新店舗新単価適用区分"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
	else
		agstrSQL = agstrSQL & ", 0"					' 31
		agstrSQL = agstrSQL & ", ''"
		agstrSQL = agstrSQL & ", 0"
		agstrSQL = agstrSQL & ", ''"
		agstrSQL = agstrSQL & ", ''"
		agstrSQL = agstrSQL & ", ''"
		agstrSQL = agstrSQL & ", ''"
		agstrSQL = agstrSQL & ", 0"
		agstrSQL = agstrSQL & ", ''"
		agstrSQL = agstrSQL & ", ''"				' 40
		agstrSQL = agstrSQL & ", ''"
		agstrSQL = agstrSQL & ", 0"
		agstrSQL = agstrSQL & ", ''"
		agstrSQL = agstrSQL & ", 0"
		agstrSQL = agstrSQL & ", 0"
		agstrSQL = agstrSQL & ", 0"
		agstrSQL = agstrSQL & ", ''"
		agstrSQL = agstrSQL & ", 0"
		agstrSQL = agstrSQL & ", 0"
		agstrSQL = agstrSQL & ", 0"					' 50
		agstrSQL = agstrSQL & ", ''"
		agstrSQL = agstrSQL & ", 0"
		agstrSQL = agstrSQL & ", 0"
		agstrSQL = agstrSQL & ", 0"
		agstrSQL = agstrSQL & ", ''"
		agstrSQL = agstrSQL & ", 0"
		agstrSQL = agstrSQL & ", 0"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", 2"
		agstrSQL = agstrSQL & ", 2"
		agstrSQL = agstrSQL & ", 2"					' 60
		agstrSQL = agstrSQL & ", 2"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
	end if
	
	'店舗または全て選択時
	if agstrSentaku <> "2" then	
		agstrSQL = agstrSQL & ", WK_全体.店舗CD"					' 62
		agstrSQL = agstrSQL & ", WK_全体.店舗名称"
		agstrSQL = agstrSQL & ", A_食材店舗単価.業者CD"
		agstrSQL = agstrSQL & ", A_食材店舗単価.業者名称"
		agstrSQL = agstrSQL & ", A_食材店舗単価.業者食材CD"
		agstrSQL = agstrSQL & ", A_食材店舗単価.業者食材名称"
		agstrSQL = agstrSQL & ", A_食材店舗単価.新仕入先開始日"
		agstrSQL = agstrSQL & ", A_食材店舗単価.新業者CD"
		agstrSQL = agstrSQL & ", A_食材店舗単価.新業者名称"			' 70
		agstrSQL = agstrSQL & ", A_食材店舗単価.新業者食材CD"
		agstrSQL = agstrSQL & ", A_食材店舗単価.新業者食材名称"
		agstrSQL = agstrSQL & ", A_食材店舗単価.旧食材ID"
		agstrSQL = agstrSQL & ", A_食材店舗単価.規格"
		agstrSQL = agstrSQL & ", A_食材店舗単価.発注入数"
		agstrSQL = agstrSQL & ", A_食材店舗単価.本部旧売価"
		agstrSQL = agstrSQL & ", A_食材店舗単価.店舗旧売価"
		agstrSQL = agstrSQL & ", A_食材店舗単価.新単価開始日"
		agstrSQL = agstrSQL & ", A_食材店舗単価.本部新売価"
		agstrSQL = agstrSQL & ", A_食材店舗単価.店舗新売価"			' 80
		agstrSQL = agstrSQL & ", A_食材店舗単価.新食材ID"
		agstrSQL = agstrSQL & ", A_食材店舗単価.新規格"
		agstrSQL = agstrSQL & ", A_食材店舗単価.新発注入数"
		agstrSQL = agstrSQL & ", A_食材店舗単価.新本部旧売価"
		agstrSQL = agstrSQL & ", A_食材店舗単価.新店舗旧売価"
		agstrSQL = agstrSQL & ", A_食材店舗単価.新新単価開始日"
		agstrSQL = agstrSQL & ", A_食材店舗単価.新本部新売価"
		agstrSQL = agstrSQL & ", A_食材店舗単価.新店舗新売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", A_食材店舗単価.店舗旧単価適用区分"
		agstrSQL = agstrSQL & ", A_食材店舗単価.店舗新単価適用区分"		' 90
		agstrSQL = agstrSQL & ", A_食材店舗単価.新店舗旧単価適用区分"
		agstrSQL = agstrSQL & ", A_食材店舗単価.新店舗新単価適用区分"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
	end if
		
	agstrSQL = agstrSQL & " FROM ((" 
		
	select case agstrSentaku
		case "2"	'地区選択時
			agstrSQL = agstrSQL & " SELECT"
			agstrSQL = agstrSQL & " M_企業.企業CD"
			agstrSQL = agstrSQL & ", M_企業.企業略称"
			agstrSQL = agstrSQL & ", M_地区.地区CD"
			agstrSQL = agstrSQL & ", M_地区.地区名称"
			agstrSQL = agstrSQL & ", 0 as 店舗CD"
			agstrSQL = agstrSQL & ", '' as 店舗名称"
			agstrSQL = agstrSQL & " FROM M_企業 LEFT JOIN M_地区 ON"
			agstrSQL = agstrSQL & " M_企業.企業CD = M_地区.企業CD"
			agstrSQL = agstrSQL & " WHERE (M_企業.企業CD=" & agstrKigyoCd & ")"
		case "3"	'店舗選択時
			agstrSQL = agstrSQL & " SELECT"
			agstrSQL = agstrSQL & " M_企業.企業CD"
			agstrSQL = agstrSQL & ", M_企業.企業略称"
			agstrSQL = agstrSQL & ", 0 as 地区CD"
			agstrSQL = agstrSQL & ", '' as 地区名称"
			agstrSQL = agstrSQL & ", M_店舗.店舗CD"
			agstrSQL = agstrSQL & ", M_店舗.店舗名称"
			agstrSQL = agstrSQL & " FROM M_企業 LEFT JOIN M_店舗 ON"
			agstrSQL = agstrSQL & " M_企業.企業CD = M_店舗.企業CD"
			agstrSQL = agstrSQL & " WHERE (M_企業.企業CD=" & agstrKigyoCd & ")"
		case "4"	'全て選択時	
			agstrSQL = agstrSQL & " SELECT"
			agstrSQL = agstrSQL & " M_企業.企業CD"
			agstrSQL = agstrSQL & ", M_企業.企業略称"
			agstrSQL = agstrSQL & ", M_地区.地区CD"
			agstrSQL = agstrSQL & ", M_地区.地区名称"
			agstrSQL = agstrSQL & ", M_店舗.店舗CD"
			agstrSQL = agstrSQL & ", M_店舗.店舗名称"
			agstrSQL = agstrSQL & " FROM (M_企業 LEFT JOIN M_店舗 ON M_企業.企業CD = M_店舗.企業CD)"
			agstrSQL = agstrSQL & " LEFT JOIN M_地区 ON (M_店舗.地区CD = M_地区.地区CD) AND (M_店舗.企業CD = M_地区.企業CD)"
			agstrSQL = agstrSQL & " WHERE (M_企業.企業CD=" & agstrKigyoCd & ")"
	end select
	
	agstrSQL = agstrSQL & " ) AS WK_全体 LEFT JOIN "
	agstrSQL = agstrSQL & " (SELECT"
	agstrSQL = agstrSQL & " M_企業食材.企業CD as 企業CD"
	agstrSQL = agstrSQL & ", M_企業食材.企業食材CD as 企業食材CD" 
	agstrSQL = agstrSQL & ", A_業者企業食材_旧.業者CD as 業者CD"
	agstrSQL = agstrSQL & ", A_業者企業食材_旧.仕入先略称 as 業者名称"
	agstrSQL = agstrSQL & ", A_業者企業食材_旧.業者食材CD as 業者食材CD"
	agstrSQL = agstrSQL & ", A_業者企業食材_旧.業者食材名称 as 業者食材名称"
	agstrSQL = agstrSQL & ", M_企業食材.新仕入先開始日 as 新仕入先開始日"
	agstrSQL = agstrSQL & ", A_業者企業食材_新.業者CD as 新業者CD"
	agstrSQL = agstrSQL & ", A_業者企業食材_新.仕入先略称 as 新業者名称"
	agstrSQL = agstrSQL & ", A_業者企業食材_新.業者食材CD as 新業者食材CD"
	agstrSQL = agstrSQL & ", A_業者企業食材_新.業者食材名称 as 新業者食材名称"
	agstrSQL = agstrSQL & ", M_企業食材.旧食材ID as 旧食材ID"
	agstrSQL = agstrSQL & ", A_業者企業食材_旧.規格 as 規格"
	agstrSQL = agstrSQL & ", A_業者企業食材_旧.発注入数 as 発注入数"
	agstrSQL = agstrSQL & ", A_業者企業食材_旧.本部旧売価 as 本部旧売価"
	agstrSQL = agstrSQL & ", A_業者企業食材_旧.店舗旧売価 as 店舗旧売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
	agstrSQL = agstrSQL & ", A_業者企業食材_旧.店舗旧単価適用区分 as 店舗旧単価適用区分"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
	agstrSQL = agstrSQL & ", A_業者企業食材_旧.新単価開始日 as 新単価開始日"
	agstrSQL = agstrSQL & ", A_業者企業食材_旧.本部新売価 as 本部新売価"
	agstrSQL = agstrSQL & ", A_業者企業食材_旧.店舗新売価 as 店舗新売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
	agstrSQL = agstrSQL & ", A_業者企業食材_旧.店舗新単価適用区分 as 店舗新単価適用区分"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
	agstrSQL = agstrSQL & ", M_企業食材.新食材ID as 新食材ID"
	agstrSQL = agstrSQL & ", A_業者企業食材_新.規格 as 新規格"
	agstrSQL = agstrSQL & ", A_業者企業食材_新.発注入数 as 新発注入数"
	agstrSQL = agstrSQL & ", A_業者企業食材_新.本部旧売価 as 新本部旧売価"
	agstrSQL = agstrSQL & ", A_業者企業食材_新.店舗旧売価 as 新店舗旧売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
	agstrSQL = agstrSQL & ", A_業者企業食材_新.店舗旧単価適用区分 as 新店舗旧単価適用区分"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
	agstrSQL = agstrSQL & ", A_業者企業食材_新.新単価開始日 as 新新単価開始日"
	agstrSQL = agstrSQL & ", A_業者企業食材_新.本部新売価 as 新本部新売価"
	agstrSQL = agstrSQL & ", A_業者企業食材_新.店舗新売価 as 新店舗新売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
	agstrSQL = agstrSQL & ", A_業者企業食材_新.店舗新単価適用区分 as 新店舗新単価適用区分"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
	agstrSQL = agstrSQL & " FROM M_企業食材 LEFT JOIN ("
	agstrSQL = agstrSQL & " SELECT"
	agstrSQL = agstrSQL & " M_業者企業食材.*"
	agstrSQL = agstrSQL & ", M_企業仕入先.仕入先略称"
	agstrSQL = agstrSQL & " FROM M_業者企業食材 LEFT JOIN M_企業仕入先 ON"
	agstrSQL = agstrSQL & " M_業者企業食材.企業CD = M_企業仕入先.企業CD"
	agstrSQL = agstrSQL & " AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD) AS A_業者企業食材_旧 "
	agstrSQL = agstrSQL & " ON (M_企業食材.旧食材ID = A_業者企業食材_旧.食材ID) AND (M_企業食材.企業CD = A_業者企業食材_旧.企業CD)"
	agstrSQL = agstrSQL & " LEFT JOIN ("
	agstrSQL = agstrSQL & " SELECT"
	agstrSQL = agstrSQL & " M_業者企業食材.*"
	agstrSQL = agstrSQL & ", M_企業仕入先.仕入先略称"
	agstrSQL = agstrSQL & " FROM M_業者企業食材 LEFT JOIN M_企業仕入先 ON"
	agstrSQL = agstrSQL & " M_業者企業食材.企業CD = M_企業仕入先.企業CD"
	agstrSQL = agstrSQL & " AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD) AS A_業者企業食材_新 "
	agstrSQL = agstrSQL & " ON (M_企業食材.新食材ID = A_業者企業食材_新.食材ID) AND (M_企業食材.企業CD = A_業者企業食材_新.企業CD)"
	agstrSQL = agstrSQL & " WHERE M_企業食材.企業CD=" & agstrKigyoCd
	agstrSQL = agstrSQL & " AND M_企業食材.企業食材CD='" & agstrSyokuzaiCd & "'"
	agstrSQL = agstrSQL & ") as A_企業食材 ON"
	agstrSQL = agstrSQL & " (WK_全体.企業CD = A_企業食材.企業CD))" 
	
	'地区または全て選択時
	if agstrSentaku <> "3" then
		agstrSQL = agstrSQL & " LEFT JOIN (SELECT"
		agstrSQL = agstrSQL & " M_食材地区単価.企業CD as 企業CD"
		agstrSQL = agstrSQL & ", M_食材地区単価.企業食材CD as 企業食材CD"
		agstrSQL = agstrSQL & ", M_食材地区単価.地区CD as 地区CD"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.業者CD as 業者CD"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.仕入先略称 as 業者名称"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.業者食材CD as 業者食材CD"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.業者食材名称 as 業者食材名称"
		agstrSQL = agstrSQL & ", M_食材地区単価.新仕入先開始日 as 新仕入先開始日"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.業者CD as 新業者CD"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.仕入先略称 as 新業者名称"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.業者食材CD as 新業者食材CD"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.業者食材名称 as 新業者食材名称"
		agstrSQL = agstrSQL & ", M_食材地区単価.旧食材ID as 旧食材ID"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.規格 as 規格"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.発注入数 as 発注入数"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.本部旧売価 as 本部旧売価"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.店舗旧売価 as 店舗旧売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.店舗旧単価適用区分 as 店舗旧単価適用区分"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.新単価開始日 as 新単価開始日"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.本部新売価 as 本部新売価"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.店舗新売価 as 店舗新売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.店舗新単価適用区分 as 店舗新単価適用区分"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", M_食材地区単価.新食材ID as 新食材ID"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.規格 as 新規格"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.発注入数 as 新発注入数"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.本部旧売価 as 新本部旧売価"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.店舗旧売価 as 新店舗旧売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", A_業者企業食材_新.店舗旧単価適用区分 as 新店舗旧単価適用区分"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", A_業者企業食材_新.新単価開始日 as 新新単価開始日"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.本部新売価 as 新本部新売価"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.店舗新売価 as 新店舗新売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", A_業者企業食材_新.店舗新単価適用区分 as 新店舗新単価適用区分"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & " FROM M_食材地区単価 LEFT JOIN ("
		agstrSQL = agstrSQL & " SELECT"
		agstrSQL = agstrSQL & " M_業者企業食材.*"
		agstrSQL = agstrSQL & ", M_企業仕入先.仕入先略称"
		agstrSQL = agstrSQL & " FROM M_業者企業食材 LEFT JOIN M_企業仕入先 ON"
		agstrSQL = agstrSQL & " M_業者企業食材.企業CD = M_企業仕入先.企業CD"
		agstrSQL = agstrSQL & " AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD) AS A_業者企業食材_旧 "
		agstrSQL = agstrSQL & " ON (M_食材地区単価.旧食材ID = A_業者企業食材_旧.食材ID)"
		agstrSQL = agstrSQL & " AND (M_食材地区単価.企業CD = A_業者企業食材_旧.企業CD)"
		agstrSQL = agstrSQL & " LEFT JOIN ("
		agstrSQL = agstrSQL & " SELECT"
		agstrSQL = agstrSQL & " M_業者企業食材.*"
		agstrSQL = agstrSQL & ", M_企業仕入先.仕入先略称"
		agstrSQL = agstrSQL & " FROM M_業者企業食材 LEFT JOIN M_企業仕入先 ON"
		agstrSQL = agstrSQL & " M_業者企業食材.企業CD = M_企業仕入先.企業CD"
		agstrSQL = agstrSQL & " AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD) AS A_業者企業食材_新 "
		agstrSQL = agstrSQL & " ON (M_食材地区単価.新食材ID = A_業者企業食材_新.食材ID)"
		agstrSQL = agstrSQL & " AND (M_食材地区単価.企業CD = A_業者企業食材_新.企業CD)"
		agstrSQL = agstrSQL & " WHERE M_食材地区単価.企業CD =" & agstrKigyoCd
		agstrSQL = agstrSQL & " AND M_食材地区単価.企業食材CD ='" & agstrSyokuzaiCd & "'"
		agstrSQL = agstrSQL & ") as A_食材地区単価 ON"
		agstrSQL = agstrSQL & " (WK_全体.企業CD = A_食材地区単価.企業CD)"
		agstrSQL = agstrSQL & " AND (WK_全体.地区CD = A_食材地区単価.地区CD)" 
	end if
	
	'店舗または全て選択時
	if agstrSentaku <> "2" then
		agstrSQL = agstrSQL & " LEFT JOIN (SELECT "
		agstrSQL = agstrSQL & " M_食材店舗単価.企業CD as 企業CD"
		agstrSQL = agstrSQL & ", M_食材店舗単価.企業食材CD as 企業食材CD"
		agstrSQL = agstrSQL & ", M_食材店舗単価.店舗CD as 店舗CD"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.業者CD as 業者CD"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.仕入先略称 as 業者名称"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.業者食材CD as 業者食材CD"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.業者食材名称 as 業者食材名称"
		agstrSQL = agstrSQL & ", M_食材店舗単価.新仕入先開始日 as 新仕入先開始日"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.業者CD as 新業者CD"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.仕入先略称 as 新業者名称"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.業者食材CD as 新業者食材CD"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.業者食材名称 as 新業者食材名称"
		agstrSQL = agstrSQL & ", M_食材店舗単価.旧食材ID as 旧食材ID"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.規格 as 規格"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.発注入数 as 発注入数"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.本部旧売価 as 本部旧売価"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.店舗旧売価 as 店舗旧売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.店舗旧単価適用区分 as 店舗旧単価適用区分"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.新単価開始日 as 新単価開始日"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.本部新売価 as 本部新売価"
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.店舗新売価 as 店舗新売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", A_業者企業食材_旧.店舗新単価適用区分 as 店舗新単価適用区分"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", M_食材店舗単価.新食材ID as 新食材ID"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.規格 as 新規格"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.発注入数 as 新発注入数"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.本部旧売価 as 新本部旧売価"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.店舗旧売価 as 新店舗旧売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", A_業者企業食材_新.店舗旧単価適用区分 as 新店舗旧単価適用区分"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", A_業者企業食材_新.新単価開始日 as 新新単価開始日"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.本部新売価 as 新本部新売価"
		agstrSQL = agstrSQL & ", A_業者企業食材_新.店舗新売価 as 新店舗新売価"
'' add-sta 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & ", A_業者企業食材_新.店舗新単価適用区分 as 新店舗新単価適用区分"
'' add-end 2005/08/23 by H.Abe Rev5.8.23
		agstrSQL = agstrSQL & " FROM M_食材店舗単価 LEFT JOIN ("
		agstrSQL = agstrSQL & " SELECT"
		agstrSQL = agstrSQL & " M_業者企業食材.*"
		agstrSQL = agstrSQL & ", M_企業仕入先.仕入先略称"
		agstrSQL = agstrSQL & " FROM M_業者企業食材 LEFT JOIN M_企業仕入先 ON"
		agstrSQL = agstrSQL & " M_業者企業食材.企業CD = M_企業仕入先.企業CD"
		agstrSQL = agstrSQL & " AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD) AS A_業者企業食材_旧 "
		agstrSQL = agstrSQL & " ON (M_食材店舗単価.旧食材ID = A_業者企業食材_旧.食材ID) AND (M_食材店舗単価.企業CD = A_業者企業食材_旧.企業CD)"
		agstrSQL = agstrSQL & " LEFT JOIN ("
		agstrSQL = agstrSQL & " SELECT"
		agstrSQL = agstrSQL & " M_業者企業食材.*"
		agstrSQL = agstrSQL & ", M_企業仕入先.仕入先略称"
		agstrSQL = agstrSQL & " FROM M_業者企業食材 LEFT JOIN M_企業仕入先 ON"
		agstrSQL = agstrSQL & " M_業者企業食材.企業CD = M_企業仕入先.企業CD"
		agstrSQL = agstrSQL & " AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD) AS A_業者企業食材_新 "
		agstrSQL = agstrSQL & " ON (M_食材店舗単価.新食材ID = A_業者企業食材_新.食材ID) AND (M_食材店舗単価.企業CD = A_業者企業食材_新.企業CD)"
		agstrSQL = agstrSQL & " WHERE M_食材店舗単価.企業CD =" & agstrKigyoCd
		agstrSQL = agstrSQL & " AND M_食材店舗単価.企業食材CD ='" & agstrSyokuzaiCd & "'"
		agstrSQL = agstrSQL & " ) as A_食材店舗単価 ON"
		agstrSQL = agstrSQL & " (WK_全体.店舗CD = A_食材店舗単価.店舗CD)"
		agstrSQL = agstrSQL & " AND (WK_全体.企業CD = A_食材店舗単価.企業CD)" 
	end if		   
	
	agstrSQL = agstrSQL & " WHERE WK_全体.企業CD=" & agstrKigyoCd
	agstrSQL = agstrSQL & " ORDER BY WK_全体.企業CD"
	
	'地区または全て選択時
	if agstrSentaku <> "3" then
		agstrSQL = agstrSQL & ",WK_全体.地区CD"
	end if		       
	'店舗または全て選択時
	if agstrSentaku <> "2" then
		agstrSQL = agstrSQL & ",WK_全体.店舗CD"
	end if		     
''	agstrSQL = " SELECT" & _ 
''				" WK_全体.企業CD,WK_全体.企業略称" & _
''				",A_企業食材.業者CD,A_企業食材.業者名称, A_企業食材.業者食材CD, A_企業食材.業者食材名称" & _
''				",A_企業食材.新仕入先開始日" & _
''				",A_企業食材.新業者CD,A_企業食材.新業者名称, A_企業食材.新業者食材CD, A_企業食材.新業者食材名称" & _
''				",A_企業食材.旧食材ID, A_企業食材.規格, A_企業食材.発注入数" & _
''				",A_企業食材.本部旧売価, A_企業食材.店舗旧売価, A_企業食材.新単価開始日, A_企業食材.本部新売価, A_企業食材.店舗新売価" & _
''				",A_企業食材.新食材ID, A_企業食材.新規格, A_企業食材.新発注入数" & _
''				",A_企業食材.新本部旧売価, A_企業食材.新店舗旧売価, A_企業食材.新新単価開始日, A_企業食材.新本部新売価, A_企業食材.新店舗新売価"
''
''	'地区または全て選択時
''	if agstrSentaku <> "3" then	
''		agstrSQL = agstrSQL & _
''				",WK_全体.地区CD,WK_全体.地区名称" & _
''				",A_食材地区単価.業者CD,A_食材地区単価.業者名称" & _
''				", A_食材地区単価.業者食材CD, A_食材地区単価.業者食材名称" & _
''				",A_食材地区単価.新仕入先開始日" & _
''				",A_食材地区単価.新業者CD,A_食材地区単価.新業者名称" & _
''				", A_食材地区単価.新業者食材CD, A_食材地区単価.新業者食材名称" & _
''				",A_食材地区単価.旧食材ID, A_食材地区単価.規格, A_食材地区単価.発注入数" & _
''				",A_食材地区単価.本部旧売価, A_食材地区単価.店舗旧売価, A_食材地区単価.新単価開始日, A_食材地区単価.本部新売価, A_食材地区単価.店舗新売価" & _
''				",A_食材地区単価.新食材ID, A_食材地区単価.新規格, A_食材地区単価.新発注入数" & _
''				",A_食材地区単価.新本部旧売価, A_食材地区単価.新店舗旧売価, A_食材地区単価.新新単価開始日, A_食材地区単価.新本部新売価, A_食材地区単価.新店舗新売価" 
''	else
''		agstrSQL = agstrSQL & _
''				",0,'',0,'','',''" & _
''				",''" & _
''				",0,'','',''" & _
''				",0,'',0,0,0,'',0,0" & _
''				",0,'',0,0,0,'',0,0" 
''	end if
''	'店舗または全て選択時
''	if agstrSentaku <> "2" then	
''		agstrSQL = agstrSQL & _
''				",WK_全体.店舗CD,WK_全体.店舗名称" & _
''				",A_食材店舗単価.業者CD,A_食材店舗単価.業者名称, A_食材店舗単価.業者食材CD, A_食材店舗単価.業者食材名称" & _
''				",A_食材店舗単価.新仕入先開始日" & _
''				",A_食材店舗単価.新業者CD,A_食材店舗単価.新業者名称, A_食材店舗単価.新業者食材CD, A_食材店舗単価.新業者食材名称" & _
''				",A_食材店舗単価.旧食材ID, A_食材店舗単価.規格, A_食材店舗単価.発注入数" & _
''				",A_食材店舗単価.本部旧売価, A_食材店舗単価.店舗旧売価, A_食材店舗単価.新単価開始日, A_食材店舗単価.本部新売価, A_食材店舗単価.店舗新売価" & _
''				",A_食材店舗単価.新食材ID, A_食材店舗単価.新規格, A_食材店舗単価.新発注入数" & _
''				",A_食材店舗単価.新本部旧売価, A_食材店舗単価.新店舗旧売価, A_食材店舗単価.新新単価開始日, A_食材店舗単価.新本部新売価, A_食材店舗単価.新店舗新売価"
''	end if
''	
''	agstrSQL = agstrSQL & " FROM ((" 
''	
''	select case agstrSentaku
''	case "2"	'地区選択時
''		agstrSQL = agstrSQL & " SELECT M_企業.企業CD, M_企業.企業略称" & _
''					",M_地区.地区CD, M_地区.地区名称, 0 as 店舗CD, '' as 店舗名称" & _
''					" FROM M_企業 LEFT JOIN M_地区 ON M_企業.企業CD = M_地区.企業CD" & _
''					" WHERE (M_企業.企業CD=" & agstrKigyoCd & ")"
''	case "3"	'店舗選択時
''		agstrSQL = agstrSQL & " SELECT M_企業.企業CD, M_企業.企業略称" & _
''					",0 as 地区CD, '' as 地区名称, M_店舗.店舗CD, M_店舗.店舗名称" & _
''					" FROM M_企業 LEFT JOIN M_店舗 ON M_企業.企業CD = M_店舗.企業CD" & _
''					" WHERE (M_企業.企業CD=" & agstrKigyoCd & ")"
''	case "4"	'全て選択時	
''		agstrSQL = agstrSQL & " SELECT M_企業.企業CD, M_企業.企業略称" & _
''					",M_地区.地区CD, M_地区.地区名称, M_店舗.店舗CD, M_店舗.店舗名称" & _
''					" FROM (M_企業 LEFT JOIN M_店舗 ON M_企業.企業CD = M_店舗.企業CD) LEFT JOIN" & _
''					" M_地区 ON (M_店舗.地区CD = M_地区.地区CD) AND (M_店舗.企業CD = M_地区.企業CD)" & _
''					" WHERE (M_企業.企業CD=" & agstrKigyoCd & ")"
''	end select
''
''	agstrSQL = agstrSQL & _
''			   " ) AS WK_全体 LEFT JOIN " & _
''			   "(SELECT " & _
''				" M_企業食材.企業CD as 企業CD,M_企業食材.企業食材CD as 企業食材CD" & _
''				",A_業者企業食材_旧.業者CD as 業者CD,A_業者企業食材_旧.仕入先略称 as 業者名称, A_業者企業食材_旧.業者食材CD as 業者食材CD, A_業者企業食材_旧.業者食材名称 as 業者食材名称" & _ 
''				",M_企業食材.新仕入先開始日 as 新仕入先開始日" & _
''				",A_業者企業食材_新.業者CD as 新業者CD,A_業者企業食材_新.仕入先略称 as 新業者名称, A_業者企業食材_新.業者食材CD as 新業者食材CD, A_業者企業食材_新.業者食材名称 as 新業者食材名称" & _
''				",M_企業食材.旧食材ID as 旧食材ID, A_業者企業食材_旧.規格 as 規格, A_業者企業食材_旧.発注入数 as 発注入数" & _
''				",A_業者企業食材_旧.本部旧売価 as 本部旧売価, A_業者企業食材_旧.店舗旧売価 as 店舗旧売価" & _
''				",A_業者企業食材_旧.新単価開始日 as 新単価開始日, A_業者企業食材_旧.本部新売価 as 本部新売価, A_業者企業食材_旧.店舗新売価 as 店舗新売価" & _
''				",M_企業食材.新食材ID as 新食材ID, A_業者企業食材_新.規格 as 新規格, A_業者企業食材_新.発注入数 as 新発注入数" & _
''				",A_業者企業食材_新.本部旧売価 as 新本部旧売価, A_業者企業食材_新.店舗旧売価 as 新店舗旧売価" & _
''				",A_業者企業食材_新.新単価開始日 as 新新単価開始日, A_業者企業食材_新.本部新売価 as 新本部新売価, A_業者企業食材_新.店舗新売価 as 新店舗新売価" & _
''				" FROM M_企業食材 LEFT JOIN (SELECT M_業者企業食材.*,M_企業仕入先.仕入先略称 FROM M_業者企業食材 LEFT JOIN M_企業仕入先 " & _
''				" ON M_業者企業食材.企業CD = M_企業仕入先.企業CD AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD) AS A_業者企業食材_旧 " & _
''				" ON (M_企業食材.旧食材ID = A_業者企業食材_旧.食材ID) AND (M_企業食材.企業CD = A_業者企業食材_旧.企業CD)" & _
''				" LEFT JOIN (SELECT M_業者企業食材.*,M_企業仕入先.仕入先略称 FROM M_業者企業食材 LEFT JOIN M_企業仕入先 " & _
''				" ON M_業者企業食材.企業CD = M_企業仕入先.企業CD AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD) AS A_業者企業食材_新 " & _
''				" ON (M_企業食材.新食材ID = A_業者企業食材_新.食材ID) AND (M_企業食材.企業CD = A_業者企業食材_新.企業CD)" & _
''			    " WHERE M_企業食材.企業CD=" & agstrKigyoCd & _
''			    " AND M_企業食材.企業食材CD='" & agstrSyokuzaiCd & "'" & _
''				") as A_企業食材 " & _
''			    " ON" & _ 
''			    " (WK_全体.企業CD = A_企業食材.企業CD))" 
''	'地区または全て選択時
''	if agstrSentaku <> "3" then
''		agstrSQL = agstrSQL & _
''					" LEFT JOIN " & _
''					"(SELECT" & _
''					" M_食材地区単価.企業CD as 企業CD" & _
''					",M_食材地区単価.企業食材CD as 企業食材CD" & _
''					",M_食材地区単価.地区CD as 地区CD" & _
''					",A_業者企業食材_旧.業者CD as 業者CD,A_業者企業食材_旧.仕入先略称 as 業者名称, A_業者企業食材_旧.業者食材CD as 業者食材CD, A_業者企業食材_旧.業者食材名称 as 業者食材名称" & _
''					",M_食材地区単価.新仕入先開始日 as 新仕入先開始日" & _
''					",A_業者企業食材_新.業者CD as 新業者CD,A_業者企業食材_新.仕入先略称 as 新業者名称, A_業者企業食材_新.業者食材CD as 新業者食材CD, A_業者企業食材_新.業者食材名称 as 新業者食材名称" & _
''					",M_食材地区単価.旧食材ID as 旧食材ID, A_業者企業食材_旧.規格 as 規格, A_業者企業食材_旧.発注入数 as 発注入数" & _
''					",A_業者企業食材_旧.本部旧売価 as 本部旧売価, A_業者企業食材_旧.店舗旧売価 as 店舗旧売価" & _
''					",A_業者企業食材_旧.新単価開始日 as 新単価開始日, A_業者企業食材_旧.本部新売価 as 本部新売価, A_業者企業食材_旧.店舗新売価 as 店舗新売価" & _
''					",M_食材地区単価.新食材ID as 新食材ID, A_業者企業食材_新.規格 as 新規格, A_業者企業食材_新.発注入数 as 新発注入数" & _
''					",A_業者企業食材_新.本部旧売価 as 新本部旧売価, A_業者企業食材_新.店舗旧売価 as 新店舗旧売価" & _
''					",A_業者企業食材_新.新単価開始日 as 新新単価開始日, A_業者企業食材_新.本部新売価 as 新本部新売価, A_業者企業食材_新.店舗新売価 as 新店舗新売価" & _
''					" FROM M_食材地区単価 LEFT JOIN (SELECT M_業者企業食材.*,M_企業仕入先.仕入先略称 FROM M_業者企業食材 LEFT JOIN M_企業仕入先 " & _
''					" ON M_業者企業食材.企業CD = M_企業仕入先.企業CD AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD) AS A_業者企業食材_旧 " & _
''					" ON (M_食材地区単価.旧食材ID = A_業者企業食材_旧.食材ID) AND (M_食材地区単価.企業CD = A_業者企業食材_旧.企業CD)" & _
''					" LEFT JOIN (SELECT M_業者企業食材.*,M_企業仕入先.仕入先略称 FROM M_業者企業食材 LEFT JOIN M_企業仕入先 " & _
''					" ON M_業者企業食材.企業CD = M_企業仕入先.企業CD AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD) AS A_業者企業食材_新 " & _
''					" ON (M_食材地区単価.新食材ID = A_業者企業食材_新.食材ID) AND (M_食材地区単価.企業CD = A_業者企業食材_新.企業CD)" & _
''					" WHERE M_食材地区単価.企業CD =" & agstrKigyoCd & _
''					" AND M_食材地区単価.企業食材CD ='" & agstrSyokuzaiCd & "'" & _
''					") as A_食材地区単価" & _
''        			" ON" & _ 
''					" (WK_全体.企業CD = A_食材地区単価.企業CD)" & _
''					" AND (WK_全体.地区CD = A_食材地区単価.地区CD)" 
''	end if
''	'店舗または全て選択時
''	if agstrSentaku <> "2" then
''		agstrSQL = agstrSQL & _
''					" LEFT JOIN " & _
''					"(SELECT " & _
''					" M_食材店舗単価.企業CD as 企業CD" & _
''					",M_食材店舗単価.企業食材CD as 企業食材CD" & _
''					",M_食材店舗単価.店舗CD as 店舗CD" & _
''					",A_業者企業食材_旧.業者CD as 業者CD,A_業者企業食材_旧.仕入先略称 as 業者名称, A_業者企業食材_旧.業者食材CD as 業者食材CD, A_業者企業食材_旧.業者食材名称 as 業者食材名称" & _
''					",M_食材店舗単価.新仕入先開始日 as 新仕入先開始日" & _
''					",A_業者企業食材_新.業者CD as 新業者CD,A_業者企業食材_新.仕入先略称 as 新業者名称, A_業者企業食材_新.業者食材CD as 新業者食材CD, A_業者企業食材_新.業者食材名称 as 新業者食材名称" & _
''					",M_食材店舗単価.旧食材ID as 旧食材ID, A_業者企業食材_旧.規格 as 規格, A_業者企業食材_旧.発注入数 as 発注入数" & _
''					",A_業者企業食材_旧.本部旧売価 as 本部旧売価, A_業者企業食材_旧.店舗旧売価 as 店舗旧売価" & _
''					",A_業者企業食材_旧.新単価開始日 as 新単価開始日, A_業者企業食材_旧.本部新売価 as 本部新売価, A_業者企業食材_旧.店舗新売価 as 店舗新売価" & _
''					",M_食材店舗単価.新食材ID as 新食材ID, A_業者企業食材_新.規格 as 新規格, A_業者企業食材_新.発注入数 as 新発注入数" & _
''					",A_業者企業食材_新.本部旧売価 as 新本部旧売価, A_業者企業食材_新.店舗旧売価 as 新店舗旧売価" & _
''					",A_業者企業食材_新.新単価開始日 as 新新単価開始日, A_業者企業食材_新.本部新売価 as 新本部新売価, A_業者企業食材_新.店舗新売価 as 新店舗新売価" & _
''					" FROM M_食材店舗単価 LEFT JOIN (SELECT M_業者企業食材.*,M_企業仕入先.仕入先略称 FROM M_業者企業食材 LEFT JOIN M_企業仕入先 " & _
''					" ON M_業者企業食材.企業CD = M_企業仕入先.企業CD AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD) AS A_業者企業食材_旧 " & _
''					" ON (M_食材店舗単価.旧食材ID = A_業者企業食材_旧.食材ID) AND (M_食材店舗単価.企業CD = A_業者企業食材_旧.企業CD)" & _
''					" LEFT JOIN (SELECT M_業者企業食材.*,M_企業仕入先.仕入先略称 FROM M_業者企業食材 LEFT JOIN M_企業仕入先 " & _
''					" ON M_業者企業食材.企業CD = M_企業仕入先.企業CD AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD) AS A_業者企業食材_新 " & _
''					" ON (M_食材店舗単価.新食材ID = A_業者企業食材_新.食材ID) AND (M_食材店舗単価.企業CD = A_業者企業食材_新.企業CD)" & _
''					" WHERE M_食材店舗単価.企業CD =" & agstrKigyoCd & _
''					" AND M_食材店舗単価.企業食材CD ='" & agstrSyokuzaiCd & "'" & _
''					") as A_食材店舗単価" & _
''					" ON" & _
''					" (WK_全体.店舗CD = A_食材店舗単価.店舗CD)" & _ 
''					" AND (WK_全体.企業CD = A_食材店舗単価.企業CD)" 
''	end if		   
''	agstrSQL = agstrSQL & _
''			   " WHERE WK_全体.企業CD=" & agstrKigyoCd & _
''			   " ORDER BY WK_全体.企業CD"
''	'地区または全て選択時
''	if agstrSentaku <> "3" then
''		agstrSQL = agstrSQL & _
''			       ",WK_全体.地区CD"
''	end if		       
''	'店舗または全て選択時
''	if agstrSentaku <> "2" then
''		agstrSQL = agstrSQL & _
''			       ",WK_全体.店舗CD"
''	end if		       
'' upd-end 2005/08/23 by H.Abe Rev5.8.23

	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,agintHyojiKensu,aglngRecNum,aglngRecCnt,agstrData,True)
	
	select case agintResultFlg
	case SQL_DATA_NONE
		call asMsgHTML("業者企業食材マスタに必要なデータが存在しませんでした","")
		exit function

	case SQL_NG
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
	
	case else
	'HTML文作成
		'全て選択時は、検索結果レコード数を店舗件数にする
		if agstrSentaku = "4" then
			if afGetTenpoCnt() = false then exit function
			aglngRecCnt = aglngTenpoCnt
		end if	
	end select
	
	afGetData = true
	
End function
%>

<%
Sub asMkArrow()
'************************************************************************
'*  関数名　　: Sub asMkArrow() 
'*  版数　　　: 001
'*  機能概要　: 抽出したﾃﾞｰﾀを表示用変数に作りかえる
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/07/22 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apintI			'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apintCounter	'ﾙｰﾌﾟｶｳﾝﾀ
	Dim aplngKigyo		'企業判定用
	Dim aplngTiku		'地区判定用
	Dim aplngRow		'ROWSPAN用変数
	
	'*******************************************************
	'*	配列の中身
	'*		企業・地区・店舗ﾌﾗｸﾞ,納品日1～7（通常納品分）,rowspan用件数,納品日1～7（当日納品分）
	'*******************************************************

	aplngKigyo = 9999
	aplngTiku = 9999
	apintCounter = 0

	For apintIndex = 0 to ubound(agstrData,2)

		'企業
		if clng(aplngKigyo) <> clng(agstrData(0,apintIndex)) then
			aplngKigyo = agstrData(0,apintIndex)
			Redim Preserve agstrTblData(32,apintCounter)
			agstrTblData(COL_KBN,apintCounter) = "3"
			agstrTblData(32,apintCounter) = "0"
			'企業ﾃﾞｰﾀを配列に格納する
			For apintI = 0 to 30
				agstrTblData(cint(apintI)+1,apintCounter) = agstrData(apintI,apintIndex)
			Next
		end if
	
		'地区
		if agstrSentaku <> "3" then
			if isnull(agstrData(31,apintIndex)) = false AND agstrData(31,apintIndex) <> "0" then
				if clng(aplngTiku) <> clng(agstrData(31,apintIndex)) then
					aplngTiku = agstrData(31,apintIndex)
					apintCounter = clng(apintCounter) + 1
					Redim Preserve agstrTblData(32,apintCounter)
					agstrTblData(COL_KBN,apintCounter) = "2"
					agstrTblData(32,apintCounter) = "0"
					'地区ﾃﾞｰﾀを配列に格納する
					For apintI = 31 to 61
						agstrTblData(cint(apintI)-30,apintCounter) = agstrData(apintI,apintIndex)
					Next
				end if
			end if
		end if

		'店舗
		if agstrSentaku <> "2" then
			if isnull(agstrData(62,apintIndex)) = false then
				if agstrData(62,apintIndex) <> "0" then 
					apintCounter = clng(apintCounter) + 1
					Redim Preserve agstrTblData(32,apintCounter)
					agstrTblData(COL_KBN,apintCounter) = "1"
					agstrTblData(32,apintCounter) = "0"
					'店舗ﾃﾞｰﾀを配列に格納する
					For apintI = 62 to 92
						agstrTblData(cint(apintI)-61,apintCounter) = agstrData(apintI,apintIndex)
					Next
				else
'					aglngRecCnt = aglngRecCnt -1
				end if			
			end if
		end if

	Next


	'*********************************************************
	' これよりROWSPANのための件数をｶｳﾝﾄし、配列に格納します
	'*********************************************************

	'初期ｾｯﾄ
	aplngRow = -1
	apintCounter = 0
	apintI = 0

	For apintIndex = 0 to ubound(agstrTblData,2)

		'企業・地区・店舗が変わるとき
		if clng(aplngRow) <> clng(agstrTblData(COL_KBN,apintIndex)) then
			aplngRow = agstrTblData(COL_KBN,apintIndex)
			if apintCounter <> 0 then
				'企業・地区・店舗の頭にｶｳﾝﾄされた件数を格納する
				agstrTblData(COL_ROWSPAN,apintI) = clng(apintCounter) + 1
				'ｲﾝﾃﾞｯｸｽｸﾘｱ
				apintI = 0
			end if
			'ｶｳﾝﾀｰｸﾘｱ
			apintCounter = 0
		else
			'企業・地区・店舗が変化しないとき(ｶｳﾝﾀｰを増やす)
			if apintCounter = 0 then
				apintI = clng(apintIndex) - 1
			end if
			'判定用に-1を入れる
			agstrTblData(COL_ROWSPAN,apintIndex) = -1
			apintCounter = clng(apintCounter) + 1
		end if
	
	Next

	'変化したあと配列の終わりだった場合対応
	if apintCounter <> "0" then
		agstrTblData(32,apintI) = clng(apintCounter) + 1
	end if

end sub
%>


<%
function afDataKoushin()
'************************************************************************
'*  関数名　　: function afDataKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2002/07/24 Ver 001 版数を001とする  by 中本
'************************************************************************
dim apintKensu			'更新データ数
dim apstrKoushinTime	'更新時間
dim aplngRecCnt			'更新件数
dim apstrSyokuzaiID			'食材ID
dim apstrSyokuzaiID_New		'新食材ID
Dim apstrTblNm
Dim apstrFieldNm
Dim apstrSQL_Where
Dim apstrKaishibi

	afDataKoushin = false

	'仕入先開始日					
	apstrKaishibi = right("0000" & Request("selYear"),4) & "/" & Request("selMonth")& "/" & Request("selDay")
	
	call cfConnectDatabase
	
	on error resume next
	
	'トランザクション開始
	objConn.BeginTrans
	
	'更新時間取得
	apstrKoushinTime = cfSetDatetime()
	
if aglngKbn = "3" then	
	'************************	
	'UPDATE
	'************************	

	'更新
	if Request("selShiire_New") = "0" or Request("selShiire_New") = "" then
		'新仕入先CD登録なし
		'---- 食材IDを取得する 2001/05/09 by Shido.
		apstrSyokuzaiID = afGetSyokuzaiID(Request("selShiire"),Request("selGShokuzai"))
		if apstrSyokuzaiID = "" then
		'エラー
			objConn.RollbackTrans
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call cfCloseDatabase	'DB接続解除
			call asMsgHTML("更新に失敗しました","")
			exit function
		end if
		if afGyosyaSyokuzaiKoushin(apstrSyokuzaiID,apstrKoushinTime)=false then
			objConn.RollbackTrans
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call cfCloseDatabase	'DB接続解除
			call asMsgHTML("更新に失敗しました","")
			exit function
		end if
		xStr = "UPDATE M_企業食材 SET "
		xStr = xStr & "新仕入先開始日 = '9999/99/99',"
		xStr = xStr & "旧食材ID = " & apstrSyokuzaiID & ","
		xStr = xStr & "新食材ID = NULL,ﾕｰｻﾞID = '" & Session("LogonID") & "',"
		xStr = xStr & "更新日付 = '" & apstrKoushinTime & "' "
		xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " AND 企業食材CD = '" & agstrSyokuzaiCd & "' "
	else
		'---- 食材IDを取得する 2001/05/09 by Shido.
		apstrSyokuzaiID = afGetSyokuzaiID(Request("selShiire"),Request("selGShokuzai"))
		apstrSyokuzaiID_New = afGetSyokuzaiID(Request("selShiire_New"),Request("selGShokuzai_New"))
		if apstrSyokuzaiID = "" or apstrSyokuzaiID_New = "" then
		'エラー
			objConn.RollbackTrans
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call cfCloseDatabase	'DB接続解除
			call asMsgHTML("更新に失敗しました","")
			exit function
		end if
		if cstr(apstrSyokuzaiID) = cstr(apstrSyokuzaiID_New) then
		'エラー
			objConn.RollbackTrans
			'ｴﾗｰﾛｸﾞ
			call cfCloseDatabase	'DB接続解除
			call asMsgHTML("新旧同一食材は設定できません","")
			exit function
		end if
		
		if afGyosyaSyokuzaiKoushin(apstrSyokuzaiID,apstrKoushinTime)=false or afGyosyaSyokuzaiKoushin(apstrSyokuzaiID_New,apstrKoushinTime)=false then
			objConn.RollbackTrans
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call cfCloseDatabase	'DB接続解除
			call asMsgHTML("更新に失敗しました","")
			exit function
		end if
		xStr = "UPDATE M_企業食材 SET "
		xStr = xStr & "新仕入先開始日 = '" & apstrKaishibi & "',"
		xStr = xStr & "旧食材ID = " & apstrSyokuzaiID & ","
		xStr = xStr & "新食材ID = " & apstrSyokuzaiID_New  & ",ﾕｰｻﾞID = '" & Session("LogonID") & "',"
		xStr = xStr & "更新日付 = '" & apstrKoushinTime & "' "
		xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " AND 企業食材CD = '" & agstrSyokuzaiCd & "' "
	end if
else
	if aglngKbn = "1" then	'店舗選択時
		apstrTblNm = "M_食材店舗単価"
		apstrFieldNm = "店舗CD"
		apstrSQL_Where = "AND 店舗CD = " & Request("hidWkCd")
	else	'地区選択時
		apstrTblNm = "M_食材地区単価"
		apstrFieldNm = "地区CD"
		apstrSQL_Where = "AND 地区CD = " & Request("hidWkCd")
	end if

	'************************	
	'DELETE
	'************************	
	xStr = "DELETE FROM " & apstrTblNm & " WHERE 企業CD = " & agstrKigyoCd & " AND 企業食材CD = '" & agstrSyokuzaiCd & "' "
	xStr = xStr & apstrSQL_Where

	objConn.execute xStr,aplngRecCnt

	'エラーチェック
	if err <> 0 then
		objConn.RollbackTrans
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call cfCloseDatabase	'DB接続解除
		call asMsgHTML("更新に失敗しました","")
		exit function
	else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
		
	'************************	
	'INSERT
	'************************	
	if Request("hidUpdFlg") = "0" then	'更新の場合
		'登録
		if Request("selShiire_New") = "0" or Request("selShiire_New") = "" then
		'新仕入先CD登録なし
			'---- 食材IDを取得する 2001/05/09 by Shido.
			apstrSyokuzaiID = afGetSyokuzaiID(Request("selShiire"),Request("selGShokuzai"))
			if apstrSyokuzaiID = "" then
			'エラー
				objConn.RollbackTrans
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call cfCloseDatabase	'DB接続解除
				call asMsgHTML("更新に失敗しました","")
				exit function
			end if
			if afGyosyaSyokuzaiKoushin(apstrSyokuzaiID,apstrKoushinTime)=false then
				objConn.RollbackTrans
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call cfCloseDatabase	'DB接続解除
				call asMsgHTML("更新に失敗しました","")
				exit function
			end if
			xStr = "INSERT INTO " & apstrTblNm & "(企業CD,企業食材CD," & apstrFieldNm & ",新仕入先開始日,旧食材ID,"
			xStr = xStr & "新食材ID,ﾕｰｻﾞID,更新日付) VALUES(" 
			xStr = xStr & agstrKigyoCd & ",'" & agstrSyokuzaiCd & "'," & Request("hidWkCd") & ",'"
			xStr = xStr & "9999/99/99'," & apstrSyokuzaiID & ","
			xStr = xStr & "NULL,'" & Session("LogonID") & "','"
			xStr = xStr & apstrKoushinTime & "')"
		else
			'---- 食材IDを取得する 2001/05/09 by Shido.
			apstrSyokuzaiID = afGetSyokuzaiID(Request("selShiire"),Request("selGShokuzai"))
			apstrSyokuzaiID_New = afGetSyokuzaiID(Request("selShiire_New"),Request("selGShokuzai_New"))
			if apstrSyokuzaiID = "" or apstrSyokuzaiID_New = "" then
			'エラー
				objConn.RollbackTrans
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call cfCloseDatabase	'DB接続解除
				call asMsgHTML("更新に失敗しました","")
				exit function
			end if
			if cstr(apstrSyokuzaiID) = cstr(apstrSyokuzaiID_New) then
			'エラー
				objConn.RollbackTrans
				'ｴﾗｰﾛｸﾞ
				call cfCloseDatabase	'DB接続解除
				call asMsgHTML("新旧同一食材は設定できません","")
				exit function
			end if
			if afGyosyaSyokuzaiKoushin(apstrSyokuzaiID,apstrKoushinTime)=false or afGyosyaSyokuzaiKoushin(apstrSyokuzaiID_New,apstrKoushinTime)=false then
				objConn.RollbackTrans
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call cfCloseDatabase	'DB接続解除
				call asMsgHTML("更新に失敗しました","")
				exit function
			end if
			xStr = "INSERT INTO " & apstrTblNm & "(企業CD,企業食材CD," & apstrFieldNm & ",新仕入先開始日,旧食材ID,"
			xStr = xStr & "新食材ID,ﾕｰｻﾞID,更新日付) VALUES(" & agstrKigyoCd & ",'" & agstrSyokuzaiCd & "'," & Request("hidWkCd") & ",'"
			xStr = xStr & apstrKaishibi & "'," & apstrSyokuzaiID & ","
			xStr = xStr & apstrSyokuzaiID_New & ",'" & Session("LogonID") & "','"
			xStr = xStr & apstrKoushinTime & "')"
		end if
	end if
end if

	'************* 変更 -S- Hayashida **************
		aplngRecCnt = 0
		objConn.execute xStr,aplngRecCnt
	'************* 変更 -E- Hayashida **************
	'エラーチェック
	if err <> 0 then
		objConn.RollbackTrans
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call cfCloseDatabase	'DB接続解除
		call asMsgHTML("更新に失敗しました","")
		exit function
	else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

	objConn.CommitTrans
	call cfCloseDatabase	'DB接続解除

	afDataKoushin = true
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/07/22 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ページボタン押下時の更新確認メッセージ
//function afNextUpdateMsg()
//{
//
//	if (frmTable.hidPhase.value==1) {
//		if (confirm("編集されています、改頁しますか？")==false){
//			frmTable.hidPhase.value=0;
//			frmTable.submit();
//			return true;
//		}else{
//			parent.fraUpdate.document.frmKoushin.hidKensakuHoukou.value = frmTable.hidKensakuHoukou.value;
//			parent.fraUpdate.document.frmKoushin.submit();
//			return true;
//		}
//	}		
//
//	afFrmInfo(0);	
//	return true;
//	
//}

//更新処理失敗時、入力画面の変更処理
function afRedraw_fraUpdate()
{
	parent.fraUpdate.location.href="../null.asp";
}

function afFrmInfo(xFlg)
{
	if (xFlg == 0){
	//明細
		document.frmTable.hidPhase.value=0;
		document.frmTable.action = "table.asp"
		document.frmTable.target = "fraTable"
	}
	else{
	//修正
		document.frmTable.action = "update.asp"
		document.frmTable.target = "fraUpdate"
	}
		
	frmTable.submit();

}

-->
</script>
</head>
<body OnLoad="afRedraw_fraUpdate();">
<form action="table.asp" method="post" name="frmTable" target="fraTable"><!--データ更新フォーム-->
<%
	'HTML作成
	Dim apNext_HTML	'ﾎﾞﾀﾝ制御用
	Dim apBack_HTML	'ﾎﾞﾀﾝ制御用
	Dim apintI	'ﾙｰﾌﾟｶｳﾝﾀ
	
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE,SQL_DATA_DEL
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apNext_HTML = ""
		apBack_HTML = "<input type=button value='前ページ' name=btnBack onclick='{frmTable.hidKensakuHoukou.value=2;afFrmInfo(0);afRedraw_fraUpdate();}'>"
	case BUTTON_BOTH
	'途中のページのときの処理
		apNext_HTML = "<input type=button value='次ページ' name=btnNext onclick='{frmTable.hidKensakuHoukou.value=1;afFrmInfo(0);afRedraw_fraUpdate();}'>"
		apBack_HTML = "<input type=button value='前ページ' name=btnBack onclick='{frmTable.hidKensakuHoukou.value=2;afFrmInfo(0);afRedraw_fraUpdate();}'>"
	case BUTTON_NEXT
	'最初のページのときの処理
		apNext_HTML = "<input type=button value='次ページ' name=btnNext onclick='{frmTable.hidKensakuHoukou.value=1;afFrmInfo(0);afRedraw_fraUpdate();}'>"
		apBack_HTML = ""
	end select
%>
	<table width="100%" height="<%=(ubound(agstrTblData,2) + 1) * 20 + ubound(agstrTblData,2) + 1 + 80%>px" align=center>
	<tr>
	<td width="510px">
			<div id="Layer_Left" style="position:absolute; width:100%; height:97%; z-index:1; left: 5px; top: 5px;">
			<TABLE width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="1" align=center>
				<TR>
				<TD width=40% align=right><%=apBack_HTML%></TD>
				<TD width=20% align=center>
					<TABLE width=200px BORDER="1" CELLSPACING="0" CELLPADDING="0"
						   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
							<TR>		
							<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=20px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = aglngRecCnt %></STRONG></FONT>
								<FONT color=white>件（<% = aglngRecNum / cint(agintHyojiKensu) + 1%> / <% = (aglngRecCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
								</FONT>
							</TD>
							</TR>	
					</TABLE>	
				</TD>
				<TD width=40% align=left><%=apNext_HTML%></TD>
				</TR>
			</TABLE>					
			<%	'結果表示	
				call asEditHTML_Left
			%>
			</div>
	</td>
	<td>
			<div id="Layer_Right" style="position:absolute; width:97%; height:100%; overflow: auto;z-index:1; left: 532px; top: 8px;">
			<%	'結果表示	
				call asEditHTML_Right
			%>
			</div>
	</td>
	</tr>
	</table>
	<INPUT type="hidden" name="hidSyokuzaiCd"		value="<% = agstrSyokuzaiCd %>">
	<INPUT type="hidden" name="hidSyokuzaiID"		value="<% = agstrSyokuzaiID %>">
	<INPUT type="hidden" name="hidHyojiKensu"		value="<% = agintHyojiKensu %>">
	<INPUT type="hidden" name="hidKensakuHoukou"	value="0">
	<INPUT type="hidden" name="hidRecNum"			value="<%= aglngRecNum %>">
	<INPUT type="hidden" name="hidUpdFlg"			value="0">
	<INPUT type="hidden" name="hidPhase"			value="0">
	<INPUT type="hidden" name="hidRecCnt"			value="<%= ubound(agstrTblData,2) %>">
	<INPUT type="hidden" name="chkSel"				value="<% = agstrSentaku %>">
	<INPUT type="hidden" name="hidIndex"			value="0">
<%	For apintI = 0 to ubound(agstrTblData,2)%>
		<!--更新区分(M_配送基本・M_配送基本地区・M_配送基本店舗)-->
		<INPUT type="hidden" name="hidKBN<%=apintI%>"			value="<% = agstrTblData(COL_KBN,apintI) %>">
		<INPUT type="hidden" name="hidWKCd<%=apintI%>"		value="<% = agstrTblData(COL_WKCD,apintI) %>">
		<INPUT type="hidden" name="hidWKNm<%=apintI%>"		value="<% = agstrTblData(COL_WKNM,apintI) %>">
		<INPUT type="hidden" name="hidShiireCd<%=apintI%>"		value="<% = agstrTblData(COL_GYOSYACD,apintI) %>">
		<INPUT type="hidden" name="hidShiireNm<%=apintI%>"		value="<% = agstrTblData(COL_GYOSYANM,apintI) %>">
		<INPUT type="hidden" name="hidGSyokuzaiCd<%=apintI%>"	value="<% = agstrTblData(COL_GSYOKUCD,apintI) %>">
		<INPUT type="hidden" name="hidGSyokuzaiNm<%=apintI%>"	value="<% = agstrTblData(COL_GSYOKUNm,apintI) %>">
		<INPUT type="hidden" name="hidKaishibi<%=apintI%>"		value="<% = agstrTblData(COL_SHIIREKAISHIBI,apintI) %>">
		<INPUT type="hidden" name="hidShiireCd_New<%=apintI%>"	value="<% = agstrTblData(COL_GYOSYACD_N,apintI) %>">
		<INPUT type="hidden" name="hidShiireNm_New<%=apintI%>"	value="<% = agstrTblData(COL_GYOSYANM_N,apintI) %>">
		<INPUT type="hidden" name="hidGSyokuzaiCd_New<%=apintI%>"value="<% = agstrTblData(COL_GSYOKUCD_N,apintI) %>">
		<INPUT type="hidden" name="hidGSyokuzaiNm_New<%=apintI%>"value="<% = agstrTblData(COL_GSYOKUNM_N,apintI) %>">
<%	Next%>
	</form>	
	</body>
<%	
End sub
%>

<%
sub asEditHTML_Left()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Left() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/07/22 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim apintI	'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintColor
Dim apstrMeisyo
Dim apintRow
%>
	<table width="520px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<TR bgcolor=<% = MASTER_TABLE_TITLE %> height="33px" >
		<TD width="200px" align="center" colspan="2" nowrap>
			<FONT color=white>名称</FONT></TD>
		<td width="120px" align="center" nowrap>
			<font color="white">旧業者名</font></td>
		<td width="80px" align="center" nowrap>
			<font color="white">新仕入先<br>開始日</font></td>	
		<td width="120px" align="center" nowrap>
			<font color="white">新業者名</font></td>
	</tr>
<%	
	For apintI = 0 to ubound(agstrTblData,2)

		Select Case agstrTblData(COL_KBN,apintI)
		'店舗
		Case "1"
			apintColor = MASTER_TABLE_FIELD
			apintRow = agstrTblData(COL_ROWSPAN,apintI)
			apstrMeisyo = "店舗"
		'地区
		Case "2"
			apintColor = COLOR_TIKU
			apintRow = agstrTblData(COL_ROWSPAN,apintI)
			apstrMeisyo = "地区"
		'企業
		Case "3"
			apintColor = COLOR_KIGYO
			apintRow = agstrTblData(COL_ROWSPAN,apintI)
			apstrMeisyo = "企業"
		End Select
		%>

		<TR id="trDataRow<%=apintI %>" height="20px" bgcolor="<%=apintColor%>">
			<% if agstrTblData(COL_ROWSPAN,apintI)<>"-1" then %>
				<TD align="center"rowspan="<%=apintRow%>" width="40px" nowrap>
					<FONT color="<%=COLOR_HEAD%>"><%=apstrMeisyo%></FONT>
				</TD>
			<% end if %>
			<!--企業名-->
			<TD align=left width="160px" nowrap>
				<a HREF="javascript:frmTable.hidIndex.value= <%=apintI%>;frmTable.hidPhase.value=1;afFrmInfo(1);">
				<font id="idChikuNm<%=apintI%>"><% = left(cfSetSpace(agstrTblData(COL_WKNM,apintI)),12) %></font></a>
			</TD>			
			<!--旧業者名-->
			<td align="left" nowrap> 
				<font id="idShiireNm<%=apintI%>"><% = left(cfSetSpace(agstrTblData(COL_GYOSYANM,apintI)),9) %></font></td>
			<!--新仕入先開始日-->
			<td align="center" nowrap>
				<font id="idKaishibi<%=apintI%>">
			<%if agstrTblData(COL_SHIIREKAISHIBI,apintI)="" or agstrTblData(COL_SHIIREKAISHIBI,apintI)="9999/99/99" then%>&nbsp;
				　</font></td>
			<%else%>
				<% = cfSetSpace(agstrTblData(COL_SHIIREKAISHIBI,apintI)) %></font></td>
			<%end if%>
			<!--新業者名-->
			<td align="left" nowrap>
				<font id="idShiireNm_New<%=apintI%>"><% = left(cfSetSpace(agstrTblData(COL_GYOSYANM_N,apintI)),9) %></font></td>
		</TR>
<%
	Next
%>
	</table>
<%
end sub
%>

<%
sub asEditHTML_Right()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Right() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/07/22 Ver 001 版数を001とする  by 中本
'*            : 2005/08/23 Rev5.8.23 表示項目に単価適用区分を追加 by 安倍
'************************************************************************
Dim apintI	'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintColor
Dim apstrMeisyo
Dim apintRow

%>
	<table WIDTH="1420px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<TR bgcolor=<% = MASTER_TABLE_TITLE %> height="20px" >
		<TD align="center" colspan="11" nowrap>
			<FONT color=white>旧食材情報</FONT></TD>
		<TD align="center" colspan="11" nowrap>
			<FONT color=white>新食材情報</FONT></TD>
	</tr>
	<TR bgcolor=<% = MASTER_TABLE_TITLE %> height="16px" >
		<td width="90px" align="center" rowspan="2" nowrap>
			<font color="white">業者食材ｺｰﾄﾞ</font></td>
		<td width="140px" align="center" rowspan="2" nowrap>
			<font color="white">業者食材名</font></td>
		<TD width="60px" align="center" rowspan="2" nowrap>
			<FONT color=white>規格</FONT></TD>
		<TD width="80px" align="center" rowspan="2" nowrap>
			<FONT color=white>発注入数</FONT></TD>
		<TD align="center" colspan="3" nowrap>
			<FONT color=white>旧売価</FONT></TD>
		<TD align="center" rowspan="2" width="80px" nowrap>
			<FONT color=white>新単価<br>開始日</FONT></TD>
		<TD align="center" colspan="3" nowrap>
			<FONT color=white>新売価</FONT></TD>
		<td width="90px" align="center" rowspan="2" nowrap>
			<font color="white">業者食材ｺｰﾄﾞ</font></td>
		<td width="140px" align="center" rowspan="2" nowrap>
			<font color="white">業者食材名</font></td>
		<TD width="60px" align="center" rowspan="2" nowrap>
			<FONT color=white>規格</FONT></TD>
		<TD width="80px" align="center" rowspan="2" nowrap>
			<FONT color=white>発注入数</FONT></TD>
		<TD align="center" colspan="3" nowrap>
			<FONT color=white>旧売価</FONT></TD>
		<TD align="center" rowspan="2" width="80px" nowrap>
			<FONT color=white>新単価<br>開始日</FONT></TD>
		<TD align="center" colspan="3" nowrap>
			<FONT color=white>新売価</FONT></TD>	</tr>
	<TR bgcolor=<% = MASTER_TABLE_TITLE %> height="16px" >
		<TD width="90px" align="center" nowrap>
			<FONT color=white>本部</FONT></TD>
		<TD width="90px" align="center" nowrap>
			<FONT color=white>店舗</FONT></TD>
		<TD width="130px" align="center" nowrap>
			<FONT color="white">単価適用区分</FONT></TD>
		<TD width="90px" align="center" nowrap>
			<FONT color=white>本部</FONT></TD>
		<TD width="90px" align="center" nowrap>
			<FONT color=white>店舗</FONT></TD>
		<TD width="130px" align="center" nowrap>
			<FONT color="white">単価適用区分</FONT></TD>
		<TD width="90px" align="center" nowrap>
			<FONT color=white>本部</FONT></TD>
		<TD width="90px" align="center" nowrap>
			<FONT color=white>店舗</FONT></TD>
		<TD width="130px" align="center" nowrap>
			<FONT color="white">単価適用区分</FONT></TD>
		<TD width="90px" align="center" nowrap>
			<FONT color=white>本部</FONT></TD>
		<TD width="90px" align="center" nowrap>
			<FONT color=white>店舗</FONT></TD>
		<TD width="130px" align="center" nowrap>
			<FONT color="white">単価適用区分</FONT></TD>
	</tr>
<%	
	For apintI = 0 to ubound(agstrTblData,2)
		Select Case agstrTblData(COL_KBN,apintI)
		'店舗
		Case "1"
			apintColor = MASTER_TABLE_FIELD
			apintRow = agstrTblData(COL_ROWSPAN,apintI)
			apstrMeisyo = "店舗"
		'地区
		Case "2"
			apintColor = COLOR_TIKU
			apintRow = agstrTblData(COL_ROWSPAN,apintI)
			apstrMeisyo = "地区"
		'企業
		Case "3"
			apintColor = COLOR_KIGYO
			apintRow = agstrTblData(COL_ROWSPAN,apintI)
			apstrMeisyo = "企業"
		End Select

%>
		<TR id="trDataRowL<%=apintI %>" height="20px" bgcolor=<% = apintColor %>>
<%'旧食材情報%>
<%		if isnull(agstrTblData(COL_GYOSYACD,apintI)) = true or agstrTblData(COL_GYOSYACD,apintI) = "" then%>
			<!--旧業者食材CD-->
			<td align="right" nowrap><font id="idSyokuzaiCd<%=apintI%>">&nbsp;</font></td>
			<!--旧業者食材名-->
			<td align="left" nowrap><font id="idSyokuzaiNm<%=apintI%>">&nbsp;</font></td>
			<!--規格-->
			<td align="left" nowrap><font id="idKikaku<%=apintI%>">&nbsp;</font></td>
			<!--発注入数-->
			<td align="right" nowrap><font id="idIrisu<%=apintI%>">&nbsp;</font></td>
			<!--本部旧売価-->
			<td align="right" nowrap><font id="idHonbuBaika<%=apintI%>">&nbsp;</font></td>
			<!--店舗旧売価-->
			<td align="right" nowrap><font id="idTenpoBaika<%=apintI%>">&nbsp;</font></td>
<!-- add-sta 2005/08/23 by H.Abe Rev -->
			<!-- 旧店舗単価適用区分 -->
			<td align="right" nowrap><font id="idOldTenpoTankaTekiyouKbn<%=apintI%>">&nbsp;</font></td>
<!-- add-end 2005/08/23 by H.Abe -->
			<!--新単価開始日-->
			<td align="center" nowrap><font id="idTankaKaishibi<%=apintI%>">&nbsp;</font></td>
			<!--本部新売価-->
			<td align="right" nowrap><font id="idShinHonbuBaika<%=apintI%>">&nbsp;</font></td>
			<!--店舗新売価-->
			<td align="right" nowrap><font id="idShinTenpoBaika<%=apintI%>">&nbsp;</font></td>
<!-- add-sta 2005/08/23 by H.Abe Rev -->
			<!-- 新店舗単価適用区分 -->
			<td align="right" nowrap><font id="idNewTenpoTankaTekiyouKbn<%=apintI%>">&nbsp;</font></td>
<!-- add-end 2005/08/23 by H.Abe -->
<%		else%>
			<!--旧業者食材CD-->
			<td align="right" nowrap>
				<font id="idSyokuzaiCd<%=apintI%>"><% = cfSetSpace(agstrTblData(COL_GSYOKUCD,apintI)) %></font></td>
			<!--旧業者食材名-->
			<td align="left" nowrap>
				<font id="idSyokuzaiNm<%=apintI%>"><% = cfSetSpace(agstrTblData(COL_GSYOKUNM,apintI)) %></font></td>
			<!--規格-->
			<td align="left" nowrap>
				<font id="idKikaku<%=apintI%>"><% = cfSetSpace(agstrTblData(COL_KIKAKU,apintI)) %></font></td>
			<!--発注入数-->
			<td align="right" nowrap>
				<font id="idIrisu<%=apintI%>"><% = FormatNumber(cfSetZero(agstrTblData(COL_IRISU,apintI)),3) %></font></td>
			<!--本部旧売価-->
			<td align="right" nowrap>
				<font id="idHonbuBaika<%=apintI%>"><% = FormatNumber(cfSetZero(agstrTblData(COL_HBAIKA,apintI)),2) %></font></td>
			<!--店舗旧売価-->
<!-- upd-sta 2005/08/23 by H.Abe Rev5.8.23 -->
			<td align="right" nowrap>
				<font id="idTenpoBaika<%=apintI%>">
					<% = FormatNumber(afCalcTankaTekiyouBaika(cfSetZero(agstrTblData(COL_HBAIKA,apintI)), cfSetZero(agstrTblData(COL_TBAIKA,apintI)), agstrTblData(COL_OLD_TTANKA_KUBUN_OLD,apintI)),2) %>
				</font>
			</td>
			<!-- 旧店舗単価適用区分 -->
			<td align="right" nowrap>
				<font id="idOldTenpoTankaTekiyouKbn<%=apintI%>">
					<% Call asCreateTekiyouKbn_HTML(cfSetZero(agstrTblData(COL_TBAIKA,apintI)), agstrTblData(COL_OLD_TTANKA_KUBUN_OLD,apintI))%>
				</font>
			</td>
<!--			<td align="right" nowrap>
				<font id="idTenpoBaika<%=apintI%>"><% = FormatNumber(cfSetZero(agstrTblData(COL_TBAIKA,apintI)),2) %></font></td> -->
<!-- upd-end 2005/08/23 by H.Abe Rev5.8.23 -->
			<%if isnull(agstrTblData(COL_TANKAKAISHIBI,apintI))=true or agstrTblData(COL_TANKAKAISHIBI,apintI) = "" or agstrTblData(COL_TANKAKAISHIBI,apintI)="9999/99/99" then%>
				<!--新単価開始日-->
				<td align="center" nowrap><font id="idTankaKaishibi<%=apintI%>">&nbsp;</font></td>
				<!--本部新売価-->
				<td align="right" nowrap><font id="idShinHonbuBaika<%=apintI%>">&nbsp;</font></td>
				<!--店舗新売価-->
				<td align="right" nowrap><font id="idShinTenpoBaika<%=apintI%>">&nbsp;</font></td>
<!-- add-sta 2005/08/23 by H.Abe Rev5.8.23 -->
				<!-- 新店舗単価適用区分 -->
				<td align="right" nowrap><font id="idNewTenpoTankaTekiyouKbn<%=apintI%>">&nbsp;</font></td>
<!-- add-end 2005/08/23 by H.Abe Rev5.8.23 -->
			<%else%>
				<!--新単価開始日-->
				<td align="center" nowrap>
					<font id="idTankaKaishibi<%=apintI%>"><% = cfSetSpace(agstrTblData(COL_TANKAKAISHIBI,apintI)) %></font></td>
				<!--本部新売価-->
				<td align="right" nowrap>
					<font id="idShinHonbuBaika<%=apintI%>"><% = FormatNumber(cfSetZero(agstrTblData(COL_HSHINBAIKA,apintI)),2) %></font></td>
				<!--店舗新売価-->
<!-- upd-sta 2005/08/23 by H.Abe Rev5.8.23 -->
				<td align="right" nowrap>
					<font id="idShinTenpoBaika<%=apintI%>">
						<% = FormatNumber(afCalcTankaTekiyouBaika(cfSetZero(agstrTblData(COL_HSHINBAIKA,apintI)), cfSetZero(agstrTblData(COL_TSHINBAIKA,apintI)), agstrTblData(COL_OLD_TTANKA_KUBUN_NEW,apintI)),2) %>
					</font>
				</td>
				<!-- 新店舗単価適用区分 -->
				<td align="right" nowrap>
					<font id="idNewTenpoTankaTekiyouKbn<%=apintI%>">
						<% Call asCreateTekiyouKbn_HTML(cfSetZero(agstrTblData(COL_TSHINBAIKA,apintI)), agstrTblData(COL_OLD_TTANKA_KUBUN_NEW,apintI))%>
					</font>
				</td>
<!--				<td align="right" nowrap>
					<font id="idShinTenpoBaika<%=apintI%>"><% = FormatNumber(cfSetZero(agstrTblData(COL_TSHINBAIKA,apintI)),2) %></font></td> -->
<!-- upd-end 2005/08/23 by H.Abe Rev5.8.23 -->
			<%end if%>
<%		end if%>
<%'新食材情報%>
			<%if isnull(agstrTblData(COL_SHIIREKAISHIBI,apintI))=true or agstrTblData(COL_SHIIREKAISHIBI,apintI) = "" or agstrTblData(COL_SHIIREKAISHIBI,apintI)="9999/99/99" then%>
				<!--新業者食材CD-->
				<td align="right" nowrap><font id="idSyokuzaiCd_New<%=apintI%>">&nbsp;</font></td>
				<!--新業者食材NM-->
				<td align="left" nowrap><font id="idSyokuzaiNm_New<%=apintI%>">&nbsp;</font></td>
				<!--規格-->
				<td align="left" nowrap><font id="idKikaku_N<%=apintI%>">&nbsp;</font></td>
				<!--発注入数-->
				<td align="right" nowrap><font id="idIrisu_N<%=apintI%>">&nbsp;</font></td>
				<!--本部旧売価-->
				<td align="right" nowrap><font id="idHonbuBaika_N<%=apintI%>">&nbsp;</font></td>
				<!--店舗旧売価-->
				<td align="right" nowrap><font id="idTenpoBaika_N<%=apintI%>">&nbsp;</font></td>
<!-- add-sta 2005/08/23 by H.Abe Rev5.8.23 -->
				<!-- 旧店舗単価適用区分 -->
				<td align="right" nowrap>
					<font id="idOldTenpoTankaTekiyouKbn_N<%=apintI%>">&nbsp;</font>
				</td>
<!-- add-end 2005/08/23 by H.Abe Rev5.8.23 -->
			<%else%>
				<!--新業者食材CD-->
				<td align="right" nowrap>
					<font id="idSyokuzaiCd_New<%=apintI%>"><% = cfSetSpace(agstrTblData(COL_GSYOKUCD_N,apintI)) %></font></td>
				<!--新業者食材NM-->
				<td align="left" nowrap>
					<font id="idSyokuzaiNm_New<%=apintI%>"><% = cfSetSpace(agstrTblData(COL_GSYOKUNM_N,apintI)) %></font></td>
				<!--規格-->
				<td align="left" nowrap>
					<font id="idKikaku_N<%=apintI%>"><% = cfSetSpace(agstrTblData(COL_KIKAKU_N,apintI)) %></font></td>
				<!--発注入数-->
				<td align="right" nowrap>
					<font id="idIrisu_N<%=apintI%>"><% = FormatNumber(cfSetZero(agstrTblData(COL_IRISU_N,apintI)),3) %></font></td>
				<!--本部旧売価-->
				<td align="right" nowrap>
					<font id="idHonbuBaika_N<%=apintI%>"><% = FormatNumber(cfSetZero(agstrTblData(COL_HBAIKA_N,apintI)),2) %></font></td>
				<!--店舗旧売価-->
<!-- upd-sta 2005/08/23 by H.Abe Rev5.8.23 -->
				<td align="right" nowrap>
					<font id="idTenpoBaika_N<%=apintI%>">
						<% = FormatNumber(afCalcTankaTekiyouBaika(cfSetZero(agstrTblData(COL_HBAIKA_N,apintI)), cfSetZero(agstrTblData(COL_TBAIKA_N,apintI)), agstrTblData(COL_NEW_TTANKA_KUBUN_OLD,apintI)),2) %>
					</font>
				</td>
				<!-- 旧店舗単価適用区分 -->
				<td align="right" nowrap>
					<font id="idOldTenpoTankaTekiyouKbn_N<%=apintI%>">
						<% Call asCreateTekiyouKbn_HTML(cfSetZero(agstrTblData(COL_TBAIKA_N,apintI)), agstrTblData(COL_NEW_TTANKA_KUBUN_OLD,apintI))%>
					</font>
				</td>
<!--				<td align="right" nowrap>
					<font id="idTenpoBaika_N<%=apintI%>"><% = FormatNumber(cfSetZero(agstrTblData(COL_TBAIKA_N,apintI)),2) %></font></td> -->
<!-- upd-end 2005/08/23 by H.Abe Rev5.8.23 -->
			<%end if%>
			<%if isnull(agstrTblData(COL_SHIIREKAISHIBI,apintI))=true or agstrTblData(COL_SHIIREKAISHIBI,apintI) = "" or agstrTblData(COL_SHIIREKAISHIBI,apintI)="9999/99/99" or _
			     isnull(agstrTblData(COL_TANKAKAISHIBI_N,apintI))=true or agstrTblData(COL_SHIIREKAISHIBI,apintI) = "" or agstrTblData(COL_TANKAKAISHIBI_N,apintI)="9999/99/99" then%>
				<!--新単価開始日-->
				<td align="center"><font id="idTankaKaishibi_N<%=apintI%>" nowrap>&nbsp;</font></td>
				<!--本部新売価-->
				<td align="right"><font id="idShinHonbuBaika_N<%=apintI%>" nowrap>&nbsp;</font></td>
				<!--店舗新売価-->
				<td align="right"><font id="idShinTenpoBaika_N<%=apintI%>" nowrap>&nbsp;</font></td>
<!-- add-sta 2005/08/23 by H.Abe -->
				<!-- 新店舗単価適用区分 -->
				<td align="right" nowrap><font id="idNewTenpoTankaTekiyouKbn_N<%=apintI%>">&nbsp;</font></td>
<!-- add-end 2005/08/23 by H.Abe -->
			<%else%>
				<td align="center" >
					<font id="idTankaKaishibi_N<%=apintI%>" nowrap><% = cfSetSpace(agstrTblData(COL_TANKAKAISHIBI_N,apintI)) %></font></td>
				<!--本部新売価-->
				<td align="right">
					<font id="idShinHonbuBaika_N<%=apintI%>" nowrap><% = FormatNumber(cfSetZero(agstrTblData(COL_HSHINBAIKA_N,apintI)),2) %></font></td>
				<!--店舗新売価-->
<!-- upd-sta 2005/08/23 by H.Abe Rev5.8.23 -->
				<td align="right">
					<font id="idShinTenpoBaika_N<%=apintI%>" nowrap>
						<% = FormatNumber(afCalcTankaTekiyouBaika(cfSetZero(agstrTblData(COL_HSHINBAIKA_N,apintI)), cfSetZero(agstrTblData(COL_TSHINBAIKA_N,apintI)), agstrTblData(COL_NEW_TTANKA_KUBUN_NEW,apintI)),2) %>
					</font>
				</td>
				<!-- 新店舗単価適用区分 -->
				<td align="right" nowrap>
					<font id="idNewTenpoTankaTekiyouKbn_N<%=apintI%>">
						<% Call asCreateTekiyouKbn_HTML(cfSetZero(agstrTblData(COL_TSHINBAIKA_N,apintI)), agstrTblData(COL_NEW_TTANKA_KUBUN_NEW,apintI))%>
					</font>
				</td>
<!--				<td align="right">
					<font id="idShinTenpoBaika_N<%=apintI%>" nowrap><% = FormatNumber(cfSetZero(agstrTblData(COL_TSHINBAIKA_N,apintI)),2) %></font></td> -->
<!-- upd-end 2005/08/23 by H.Abe Rev5.8.23 -->
			<%end if%>
		</TR>
<%
	Next
%>
	</table>
<%
end sub
%>


<%
function afGetSyokuzaiID(apstrGyosyaCd,apstrGSyokuzaiCd)
'************************************************************************
'*  関数名　　: function afGetSyokuzaiID() 
'*  版数　　　: 001
'*  機能概要　: 食材IDを取得する
'*  引数　　　: apstrGyosyaCd    : 業者CD(仕入先CD)
'*  　　　　　: apstrGSyokuzaiCd : 業者食材CD
'*  　　　　　: apstrSyokuzaiCd  : 企業食材CD
'*  戻り値　　: 食材ID
'*  備考　　　:
'*  更新履歴　: 2001/05/09 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrID

	xStr = "SELECT 食材ID "
	xStr = xStr & "FROM M_業者企業食材 "
	xStr = xStr & "WHERE 業者CD = " & apstrGyosyaCd & " "
	xStr = xStr & "AND 業者食材CD = '" & apstrGSyokuzaiCd & "' "
	xStr = xStr & "AND 企業CD = " & agstrKigyoCd

	Select case cfGetSearchData(xStr,apstrID,false)
	case SQL_SUCCESS
		afGetSyokuzaiID = apstrID
	case SQL_DATA_NONE
	'データなし
		afGetSyokuzaiID = ""
	case SQL_NG
	'エラー
		afGetSyokuzaiID = ""
	end select
End function
%>

<%
function afGyosyaSyokuzaiKoushin(apstrSyokuzaiID,apstrKoushinTime)
'************************************************************************
'*  関数名　　: function afGyosyaSyokuzaiKoushin() 
'*  版数　　　: 001
'*  機能概要　: 業者企業食材マスタの更新
'*  引数　　　: apstrSyokuzaiID    : 食材ID
'*  引数　　　: apstrKoushinTime   : 更新時間
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/05/21 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrTempTbl()		'Temp配列
Dim aplngRecCnt

on error resume next

	xStr = "SELECT 登録日付,修正日付,企業反映日付,業者新単価開始日,業者本部旧売価,業者本部新売価,業者店舗旧売価,業者店舗新売価, "
	xStr = xStr & "業者相場品区分,業者単価単位,業者発注入数,業者発注単位,業者消費税区分," 
	xStr = xStr & "業者発注区分,業者物流区分,業者新二次店開始日,業者二次店仕入先CD,業者新二次店仕入先CD "
	xStr = xStr & "FROM M_業者企業食材 "
	xStr = xStr & "WHERE 食材ID = " & apstrSyokuzaiID 
	select case cfMkArraySearchData(xStr,xTemp,apstrTempTbl,false)
	case SQL_DATA_NONE
	'表示データ存在なし
		afGyosyaSyokuzaiKoushin = false
		exit function
	case SQL_NG
	'エラー	
		afGyosyaSyokuzaiKoushin = false
		exit function
	end select
	
	if isnull(apstrTempTbl(2,0)) or apstrTempTbl(2,0) = "" then
	'企業反映日付データ無し
		if isnull(apstrTempTbl(1,0)) or apstrTempTbl(1,0) = "" then
		'修正日付データ無し時
			if isnull(apstrTempTbl(0,0)) or apstrTempTbl(0,0) = "" then
			'修正日付データ&登録日付無し時は更新しない
				afGyosyaSyokuzaiKoushin = true
				exit function
			end if
		end if
	else
	'企業反映日付データあり
		if isnull(apstrTempTbl(1,0)) or apstrTempTbl(1,0) = "" then
		'修正日付データ無し時
			if isnull(apstrTempTbl(0,0)) or apstrTempTbl(0,0) = "" then
			'修正日付データ&登録日付無し時は更新しない
				afGyosyaSyokuzaiKoushin = true
				exit function
			else
			'登録日付あり
				if cstr(apstrTempTbl(2,0)) >= cstr(apstrTempTbl(0,0)) then
					afGyosyaSyokuzaiKoushin = true
					exit function
				end if
			end if
		else
		'修正日付データあり
			if cstr(apstrTempTbl(2,0)) >= cstr(apstrTempTbl(1,0)) then
				afGyosyaSyokuzaiKoushin = true
				exit function
			end if
		end if
	end if
	
	'M_業者企業食材更新
	xStr = "UPDATE M_業者企業食材 SET 企業反映日付 = '" & apstrKoushinTime & "',"
	xStr = xStr & "企業反映ﾕｰｻﾞID = '" & Session("LogonID") & "',"
	xStr = xStr & "新単価開始日 = '" & apstrTempTbl(3,0) & "',"
	xStr = xStr & "本部旧売価 = " & apstrTempTbl(4,0)  & ",本部新売価 = " & apstrTempTbl(5,0) & ","
	xStr = xStr & "店舗旧売価 = " & apstrTempTbl(6,0)  & ",店舗新売価 = " & apstrTempTbl(7,0) & ","
	xStr = xStr & "相場品区分 = " & apstrTempTbl(8,0)  & ",単価単位 = " & apstrTempTbl(9,0) & ","
	xStr = xStr & "発注入数 = " & apstrTempTbl(10,0)  & ",発注単位 = " & apstrTempTbl(11,0) & ","
	xStr = xStr & "消費税区分 = " & apstrTempTbl(12,0)  & ",発注区分 = " & apstrTempTbl(13,0) & ","
	xStr = xStr & "物流区分 = " & apstrTempTbl(14,0)  & ",新二次店開始日 = '" & apstrTempTbl(15,0) & "',"
	xStr = xStr & "二次店仕入先CD = " & apstrTempTbl(16,0)  & ",新二次店仕入先CD = " & apstrTempTbl(17,0) & " "
	xStr = xStr & "WHERE 食材ID = " & apstrSyokuzaiID
	objConn.execute xStr,aplngRecCnt
	
	if err<>0 then
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		exit function
	end if
	Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	afGyosyaSyokuzaiKoushin = true


End function
%>

<%
function afGetTenpoCnt()
'************************************************************************
'*  関数名　　: function afGetTenpoCnt() 
'*  版数　　　: 001
'*  機能概要　: 店舗件数取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSQL

	afGetTenpoCnt = false
	
	'M_店舗からデータ取得
	apstrSQL = "SELECT COUNT(店舗CD) FROM M_店舗" & _
			   " WHERE 企業CD=" & agstrKigyoCd 
		   
    select case cfGetSearchData(apstrSQL,aglngTenpoCnt,true)
    case SQL_SUCCESS
	case SQL_DATA_NONE
		call asMsgHTML("店舗マスタに必要なデータが存在しませんでした","")
		exit function
	case SQL_NG
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
    end select
	
	afGetTenpoCnt = true
	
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
'*  更新履歴　: 2002/06/04 Ver 001 版数を001とする  by 中本
'************************************************************************

'HTML作成
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	<script Language="JavaScript">
	<!--
	//検索実行後のコマンド画面の変更処理(検索データ無し)
	function CommandRedrawNone()
	{
		parent.fraCommand.location.href="command.asp"
		parent.fraUpdate.location.href="../null.asp"
	}
	history.forward();	//ブラウザの戻るボタンを無効化
	-->
	</script>
	</head>

	<BODY onload="CommandRedrawNone();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red"><strong><%=apstrMsg1%><BR><%=apstrMsg2%></strong></font>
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

<!-- add-sta 2005/08/23 by H.Abe Rev5.8.23 -->
<%
Function afCalcTankaTekiyouBaika(apHonbu, apTenpo, apKbn)
'************************************************************************
'*  関数名　　: Function afCalcTankaTekiyouBaika
'*  版数　　　: 001
'*  機能概要　: 単価適用区分から店舗売価を計算
'*  引数　　　: apHonbu		本部売価
'*            : apTenpo		店舗売価
'*            : apKbn		単価適用区分
'*  戻り値　　: 計算結果文字列
'*  備考　　　:
'*  更新履歴　: 2005/08/23 Rev5.8.23 版数を001とする by 安倍
'************************************************************************
	afCalcTankaTekiyouBaika = 0

	' 単価適用区分が'UP率' であるならば
	If apKbn = "0" Then
		' 'UP率' に '0'が設定されているならば
		If apTenpo = 0 Then
			afCalcTankaTekiyouBaika = apHonbu
		Else
			afCalcTankaTekiyouBaika = apHonbu + (apHonbu * (apTenpo / 100))
		End If
	' 単価適用区分が'UP金額' であるならば
	ElseIf apKbn = "1" Then
		afCalcTankaTekiyouBaika = apHonbu + apTenpo
	' 単価適用区分が'固定金額' であるならば
	Else
		afCalcTankaTekiyouBaika = apTenpo
	End If
End Function
%>
<%
Sub asCreateTekiyouKbn_HTML(apTanka,apKbn)
'************************************************************************
'*  関数名　　: Sun asCreateTekiyouKbn_HTML() 
'*  版数　　　: 001
'*  機能概要　: 単価適用区分HTMLを作成
'*  引数　　　: apTanka:	単価
'*            : apKbn  :	単価適用区分
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/23 Rev5.8.23 版数を001とする by 安倍
'************************************************************************
%>
	<%=Formatnumber(apTanka,2)%>
<%	' 単価適用区分が"UP率"ならば
	If apKbn = "0" Then
%>		(UP率(%))
<%	' 単価適用区分が"UP金額"ならば
	ElseIf apKbn = "1" Then
%>		(UP金額)
<%	' 単価適用区分が"固定金額"ならば
	Else
%>		(固定金額)
<%	End If
End Sub
%>
<!-- add-end 2005/08/23 by H.Abe Rev5.8.23 -->
