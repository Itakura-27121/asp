<!-- crw.asp -->
<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴　      : Rev 11.6.16 新規作成 by 佐藤
'*			　　　  : Rev 11.8.10 画面遷移処理追加 by 田坂
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'*                  : Rev 22.1.19 No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 井上
'************************************************************************
%>
Response.Charset = "Shift_JIS"
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common/fccommon.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="crw_js.asp"-->

<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<%
Dim apstrPgID				'TAR630;通常 TAR631;FCｼﾞｰ TAR632;FCｻﾞｰ TAR633;SVR
Dim apintTenpoKbn			'店舗区分
Dim apintTenpoTani			'出力単位(1:店舗 2:地区 3:業態 4:総合計)
Dim apstrSessionID			'SESSIONID
Dim agAllTenpoCd			'企業単位 全企業CD
Dim apstrSelKigyoCd			'選択企業コード
Dim apstrTenpoData			'店舗選択
Dim apstrGyotaiData         '業態選択
Dim apstrChikuData          '地区選択
Dim apstrSelKigyoNm			'選択企業名称
Dim apintJoken				'出力項目（金額・数量）
Dim apintMenuNmJoken		'ﾒﾆｭｰ名称の条件(1:曖昧 2:完全一致 3:前方一致 4:後方一致)
Dim apintMenuBmnNmJoken		'ﾒﾆｭｰ部門名称の条件(1:曖昧 2:完全一致 3:前方一致 4:後方一致)

Dim apstrKigyoCd			'企業CD
Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業
Dim apstrTenpoCd			'店舗CD
Dim apGyotai				'業態CD
Dim apstrKigyoKbn			'企業区分
Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
Dim apstrSystemDate			'システム日付(帳票作成日付)
Dim apintAddJyoken          '検索条件追加【0:店舗CDを追加しない/1:店舗CDを追加する】

Dim apstrDispKigyoNm
Dim apstrMenuNm
Dim apstrMenuBmnNm

'配列
Dim apvalGokeiCnt			'合計テーブル件数
Dim apvalGokeiTbl()			'合計テーブル

Dim apintTenpoCnt			'店舗件数


'検索条件

Dim apintDispMode           '表示モード【1:検索実行 2:プレビュー】
Dim apstrSql                '明細取得用SQL
Dim apstrMeisaiData()       '明細表示用取得データ
Dim apstrSelTenpoData()     '店舗セレクトボックス用データ
Dim apintWkCreate
Dim apintFcKbn          
Dim apstrSelMeisai    
Dim apHeaderDispFlg         '明細作成時、ヘッダ部分を表示するか否か

Dim apintOutKei				'帳票選択【1:明細 2:合計のみ】
Dim apintYearF				'対象年FROM
Dim apintMonthF				'対象月FROM
Dim apintYearT				'対象年TO
Dim apintMonthT				'対象月TO
Dim apstrBaseDate			'基点日

'ページ遷移時Wk抽出条件
Dim apstrSelectTenpoCd      '明細表示対象店舗CD
Dim apstrSelectSysDate      'Wk作成日時

Dim apstrTenpoIndex	  '店舗INDEX(カンマ区切り、業態別/地区別の場合のみ)

Const P_CON_RDOLIST_TENPOMEISAI = "1"
Const P_CON_RDOLIST_KEI			= "2"

Const P_CON_PAGE_TAR160       = "../../ta/tar160/default.asp"  'ABC分析
Const P_CON_PAGE_TAR161       = "../../ta/tar161/default.asp"  'ABC分析
Const P_CON_PAGE_TAR162       = "../../ta/tar162/default.asp"  'ABC分析
Const P_CON_PAGE_TAR163       = "../../ta/tar163/default.asp"  'ABC分析
Const P_CON_PAGE_TITLE_TAR160 = "ABC分析"
Const P_CON_PAGE_TAR040       = "../../ta/tar040/default.asp"  'ﾒﾆｭｰ部門別売上
Const P_CON_PAGE_TAR041       = "../../ta/tar041/default.asp"  'ﾒﾆｭｰ部門別売上
Const P_CON_PAGE_TAR042       = "../../ta/tar042/default.asp"  'ﾒﾆｭｰ部門別売上
Const P_CON_PAGE_TAR043       = "../../ta/tar043/default.asp"  'ﾒﾆｭｰ部門別売上
Const P_CON_PAGE_TITLE_TAR040 = "ﾒﾆｭｰ部門別売上"

Const P_CON_COL_KIGYOCD = 0		'企業CD
Const P_CON_COL_KIGYONM = 1		'企業名称
Const P_CON_COL_TENPOCD = 2		'店舗CD
Const P_CON_COL_MENUGRP_CD = 3	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
Const P_CON_COL_MENUGRP_NM = 4	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
Const P_CON_COL_MENUBMN_CD = 5	'ﾒﾆｭｰ部門CD
Const P_CON_COL_MENUBMN_NM = 6	'ﾒﾆｭｰ部門名称
Const P_CON_COL_MENU_CD = 7 	'ﾒﾆｭｰCD 
Const P_CON_COL_MENU_NM = 8 	'ﾒﾆｭｰ名称
Const P_CON_COL_SURYOKINGAKU1 = 9 '数量 or 金額1
Const P_CON_COL_SURYOKINGAKU2 = 10'数量 or 金額2
Const P_CON_COL_SURYOKINGAKU3 = 11'数量 or 金額3
Const P_CON_COL_SURYOKINGAKU4 = 12'数量 or 金額4
Const P_CON_COL_SURYOKINGAKU5 = 13'数量 or 金額5
Const P_CON_COL_SURYOKINGAKU6 = 14'数量 or 金額6
Const P_CON_COL_SURYOKINGAKU7 = 15'数量 or 金額7
Const P_CON_COL_SURYOKINGAKU8 = 16'数量 or 金額8
Const P_CON_COL_SURYOKINGAKU9 = 17'数量 or 金額9
Const P_CON_COL_SURYOKINGAKU10= 18'数量 or 金額10
Const P_CON_COL_SURYOKINGAKU11= 19'数量 or 金額11
Const P_CON_COL_SURYOKINGAKU12= 20'数量 or 金額12
Const P_CON_COL_SURYOKINGAKU = 21	'数量 or 金額合計
Const P_CON_COL_KEYCD1 = 22		'Key1(店舗CD or 業態・地区CD)
Const P_CON_COL_KEYNM1 = 23		'Key1(店舗名称 or 業態・地区名称)
Const P_CON_COL_KEYCD2 = 24		'Key2(業態・地区CD)
Const P_CON_COL_KEYNM2 = 25		'Key2(業態・地区名称)

Const P_CON_COL_KIGYONM_R = 24	'企業名称R
Const P_CON_COL_JOKEN = 25		'出力条件(金額 or 数量)
Const P_CON_COL_KKIKAN = 26		'対象期間
Const P_CON_COL_TANI = 27		'出力単位(0:ﾒﾆｭｰ 1:ﾒﾆｭｰ部門 2:ﾒﾆｭｰｸﾞﾙｰﾌﾟ 9:合計)

	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	Call asMain

	'----------------------------------------------
	'　DB接続解除
	'----------------------------------------------
	Call cfCloseDatabase

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'*		　　　: Rev 11.8.10 画面遷移処理追加 by 田坂
'************************************************************************
Dim xFlg			'データ有無ﾌﾗｸﾞ

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	'----------------------------------------------
	'　セッション値　取得
	'----------------------------------------------
	apstrKigyoCd	 = Trim(CStr(Session("wk_ComCD")))		'企業CD
	apstrTenpoCd	 = Trim(CStr(Session("wk_BrcCD")))		'店舗CD
	apstrPgID		 = Trim(Cstr(SESSION("PROCID")))        'プログラムID
	apintFcKbn       = Right(Trim(CStr(SESSION("PROCID"))), 1)'TAR630;通常 TAR631;FCｼﾞｰ TAR632;FCｻﾞｰ TAR633;SVR
	apstrKigyoKbn    = Trim(CStr(Session("wk_ComType")))	'企業区分

	
	'引継企業CD
	If apintFcKbn = 1 Then
		'FCｼﾞｰ機能
		apFcOwnerKigyoCd = Session("wk_ComCD")		'FCｵｰﾅｰ企業
	End If
	
	apstrSessionID   = session.SessionID			'SESSIONID	
	apstrSystemDate  = cfSetDatetime()				'システム日付
	apstrSvrUserId   = Session("LogonId")			'ﾛｸﾞｲﾝﾕｰｻﾞｰID

	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	'FROM
	apintYearF       = Request("TaisyoFrom_Year")	'年
	apintMonthF      = Request("TaisyoFrom_Month")	'月
	
	
	'TO (12ヶ月後)
	if apintMonthF = "1" then
		apintYearT = apintYearF
		apintMonthT = 12
	else
		apintYearT = apintYearF + 1
		apintMonthT = apintMonthF - 1
	end if	
	
	apstrSelKigyoCd	 = Request("selKigyoList")		'引継 選択企業CD
	apintTenpoTani   = Request("rdoTenpoTani")		'引継 出力区分【1:地区別 2:業態別 3:店舗別 4:総合計】
	apintJoken		 = Request("rdoJoken")			'引継 出力項目【1:金額 2:数量】
	apstrSelMeisai	 = Request("selMeisaiList")		'引継選択 業態・地区ｾｯﾄ
	apstrTenpoData	 = Request("selTenpoList")		'引継選択 店舗ｾｯﾄ
	apintTenpoKbn	 = Request("tenpoKbn")			'店舗区分
	apintDispMode    = Request("dispMode")          '表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
	apintWkCreate    = Request("wkCreateFlg")       'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
	apstrSelectTenpoCd = Request("searchTenpoCd")   '検索対象店舗CD(明細HTML表示時のみ)
	apstrSelectSysDate = Request("wkCreateDate")    'Wk作成日付
	apintOutKei     = Request("rdoList")		'帳票区分【1:店舗明細、2:地区計(業態計)】
	apintAddJyoken   = Request("addJyokenTenpo")    '検索条件追加(店舗CD)【0:追加しない/1:追加する】
	apintMenuNmJoken = Request("rdoMenuName")		'ﾒﾆｭｰ名称の条件(1:曖昧 2:完全一致 3:前方一致 4:後方一致)
	apintMenuBmnNmJoken = Request("rdoMenuBmnName")	'ﾒﾆｭｰ部門名称の条件(1:曖昧 2:完全一致 3:前方一致 4:後方一致)
	
	'基点日は選択ありの場合のみ設定（総合計は設定なし）
	select case apintTenpoTani
	case "1","2"
	'地区別,業態別
	
		if (apstrSelMeisai ="0")then
			apstrBaseDate = ""
		else
			apstrBaseDate = Request("hidBaseDate")
		end if
	
	case "3"
	'店舗別
		if (apstrTenpoData ="0")then
			apstrBaseDate = ""
		else
			apstrBaseDate = Request("hidBaseDate")
		end if
	case "4"
	'総合計
		apstrBaseDate = ""
	end select
	
	apstrMenuNm = afDecode("txtMenuName")
	apstrMenuBmnNm = afDecode("txtMenuBmnName")
	
	if cstr(apstrSelectSysDate) = "" then
		'初回起動時はシステム日付を入れる
		apstrSelectSysDate = apstrSystemDate
	end if
	
	
	apHeaderDispFlg = false							'明細ヘッダ非表示
	
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	if cfConnectDatabase = false then exit sub

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSystemDate)
	end if
	
	'明細表示・かつ地区別/業態別の場合、地区/業態に紐づくすべての
	'店舗のINDEXを取得する
	if cint(apintDispMode) = 1 and CInt(apintTenpoTani) < 3 Then
		if not (afGetTenpoIndex) then
			Exit Sub
		end if
	end if

	'Wk作成ﾌﾗｸﾞがONの場合のみWk作成処理を実施
	if cint(apintWkCreate) = 1 then
		
		xFlg = false
		'対象データ取得
		'--------ここでワークテーブルのデータ作成--------
		select case afGetData(apstrSelKigyoCd)
		case SQL_NG			'エラー時処理を抜ける
			exit sub
		case SQL_SUCCESS    '成功
			
			'ワーク作成（合計値を登録）
			if not afWkInsert() then
				exit sub
			end if		
			
			xFlg = true	'データ有
			
		end select

		'データ無し
		if Not(xFlg) then
			call asErrorHTML(SQL_DATA_NONE)
			exit sub
		end if

		'ワーク更新処理(企業L・R更新、集計レコード登録)
		if not afWkUpdate() then
			exit sub
		end if	

	end if


	'----------------------------------------------
	'　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	'----------------------------------------------
	if cint(apintDispMode) = 1 then
	
		'セレクトボックス用店舗データ取得
		if Not(afGetTenpoData) then
			exit sub
		end if
		
		'明細の検索部表示ﾌﾗｸﾞON
		apHeaderDispFlg = true
		
	end if
	
	'明細取得SQL作成 & 実行
	if Not (afCreateSQL) then exit sub

		
	if cint(apintDispMode) = 1 then
	'【1：明細表示】
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSystemDate)
		end if
		
		'明細作成
		Call asMakeMeisaiHTML
	else
	'【2：帳票表示】
		if Not(afOpenReportHTML) then exit sub
	end if
end sub
%>
<%
Function afGetData(ByRef xKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetData
'*  機能概要　: 処理対象のデータ（合計値）を取得
'*  戻り値　　: SQL_DATA_NONE ﾃﾞｰﾀ無し,SQL_NG 異常終了 SQL_SUCCESS 成功
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'*            : Rev 12.5.11 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql 
Dim xGatsudoF
Dim xGatsudoT
Dim xMeisai
Dim xMenuFr
Dim xMenuTo

Dim xMenuBmnFr
Dim xMenuBmnTo


dim xNenGetsu(12)
dim xNen
dim xGetsu
dim xIdx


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

	
	'地区・業態セレクトボックス値取得
	if (apstrSelMeisai= "0") then
		xMeisai = "NOSELECT"
	else
		xMeisai = apstrSelMeisai
	end if


	'対象期間
	xGatsudoF = cstr(apintYearF) & "/" & right("0" & cstr(apintMonthF),2)
	xGatsudoT = cstr(apintYearT) & "/" & right("0" & cstr(apintMonthT),2)

	'ﾒﾆｭｰCD
	xMenuFr = request("txtMenuCode_From")
	xMenuTo = request("txtMenuCode_To")

	
	'値指定で入力値ありの場合
	if (request("rdoMenuCode") = "1") and (request("txtMenuCode_From") <> "") then
		xMenuFr = request("txtMenuCode_From")
		xMenuTo = request("txtMenuCode_From")
	end if

	'ﾒﾆｭｰ部門CD
	if request("txtMenuBmnCode_From") = "" then 
		xMenuBmnFr = "0"
	else
		xMenuBmnFr = request("txtMenuBmnCode_From")
	end if
	
	if request("txtMenuBmnCode_To") = "" then
		xMenuBmnTo = "99999999"
	else
		xMenuBmnTo = request("txtMenuBmnCode_To")
	end if	
	
	'値指定で入力値ありの場合
	if (request("rdoMenuBmnCode") = "1") and (request("txtMenuBmnCode_From") <> "") then
		xMenuBmnFr = request("txtMenuBmnCode_From")
		xMenuBmnTo = request("txtMenuBmnCode_From")
	end if


	'①データ取得---------------------------------------------------------
	xSql = "select A_月別ﾒﾆｭｰF.企業CD"
	xSql = xSql & ", M_企業.企業略称"
	if apintTenpoTani = "4" or ((apintTenpoTani = "1" or apintTenpoTani = "2") and apintOutKei = P_CON_RDOLIST_KEI) then	'総合計、地区別・地区計、業態別･業態計	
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
	if apintTenpoTani = "3" or apintOutKei = P_CON_RDOLIST_TENPOMEISAI then
		xSql = xSql & ", A_月別ﾒﾆｭｰF.店舗CD"
		xSql = xSql & ", M_店舗.店舗名称"
	end if
			
	select case apintTenpoTani
	case "1"	'地区別選択時
		xSql = xSql & ", M_地区.地区CD"
		xSql = xSql & ", M_地区.地区名称 "
	case "2"	'業態別選択時
		xSql = xSql & ", M_業態.業態CD"
		xSql = xSql & ", M_業態.業態名称 "
	end select
	
	'FROM		 
	xSql = xSql & " from ( select * from " & cfGetJissekiDataSubQuery("A_月別ﾒﾆｭｰF",xGatsudoF,xGatsudoT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,apintTenpoKbn,apstrSelKigyoCd,apstrTenpoData,"",false)
	
	'期間指定
	xSql = xSql & " where  A_月別ﾒﾆｭｰF.売上年月 between '" & xGatsudoF & "' and '" & xGatsudoT & "'"


	'企業
	if (xKigyoCd <> "0" )then
		xSql = xSql & " and  A_月別ﾒﾆｭｰF.企業CD = " & xKigyoCd 
	end if

	
	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ
	if (request("selMenuGrpList") <> "0") then 
		xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & cint(right(request("selMenuGrpList"),4))
	end if

	'ﾒﾆｭｰ部門CD
	xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD between " & xMenuBmnFr & " and " & xMenuBmnTo

	'ﾒﾆｭｰ部門名称(名称 前後一致)
	if (apstrMenuBmnNm <> "") then
		select case cint(apintMenuBmnNmJoken)
		case 1	'曖昧
			xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称 like '%" & apstrMenuBmnNm & "%' " 
		case 2	'完全一致
			xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称 = '" & apstrMenuBmnNm & "' " 
		case 3	'前方一致
			xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称 like '" & apstrMenuBmnNm & "%' " 
		case 4	'後方一致
			xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称 like '%" & apstrMenuBmnNm & "' " 
		end select
	end if	
	
	'ﾒﾆｭｰCD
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
	if (apstrMenuNm <> "") then
		select case cint(apintMenuNmJoken)
		case 1	'曖昧
			xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰ名称 like '%" & apstrMenuNm & "%' " 
		case 2	'完全一致
			xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰ名称 = '" & apstrMenuNm & "' " 
		case 3	'前方一致
			xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰ名称 like '" & apstrMenuNm & "%' " 
		case 4	'後方一致
			xSql = xSql & " and A_月別ﾒﾆｭｰF.ﾒﾆｭｰ名称 like '%" & apstrMenuNm & "' " 
		end select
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
	
	xSql = xSql & " INNER JOIN ("
	xSql = xSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, Trim(CStr(Session("wk_ComCD"))), apstrSvrUserId, apintTenpoKbn, "", xKigyoCd, apstrTenpoData)
	xSql = xSql & " ) WK_選択店舗 "
	xSql = xSql & " ON "
	xSql = xSql & "  M_店舗.企業CD = WK_選択店舗.企業CD AND "
	xSql = xSql & "  M_店舗.店舗CD = WK_選択店舗.店舗CD "	
		
	select case apintTenpoTani
	case "1"	'地区別選択時 M_地区
		xSql = xSql & " left join M_地区 "
		xSql = xSql & " on A_月別ﾒﾆｭｰF.企業CD = M_地区.企業CD "
		xSql = xSql & " and M_店舗.地区CD = M_地区.地区CD "
		if xMeisai <> "NOSELECT" then 
				xSql = xSql & " where CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_地区.地区CD),4)) IN (" & apstrSelMeisai & ")"
		end if
		
	case "2"	'業態別選択時 M_業態
		xSql = xSql & " left join M_業態 "
		xSql = xSql & " on A_月別ﾒﾆｭｰF.企業CD = M_業態.企業CD "
		xSql = xSql & " and M_店舗.業態CD = M_業態.業態CD "	

		if xMeisai <> "NOSELECT" then 
				xSql = xSql & " where CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR, M_業態.業態CD),4)) IN (" & apstrSelMeisai & ")"
		end if
		
	end select
	
	'GROUP BY
	xSql = xSql & " group by "
	xSql = xSql & "  A_月別ﾒﾆｭｰF.企業CD "
	xSql = xSql & ", M_企業.企業略称 "
	
	if not(apintTenpoTani = "4" or ((apintTenpoTani = 1 or apintTenpoTani = 2) and apintOutKei = P_CON_RDOLIST_KEI)) then	'総合計、地区別・地区計、業態別･業態計	
		xSql = xSql & ", M_店舗.店舗CD "
	end if
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD "
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称"
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰCD "
	xSql = xSql & ", A_月別ﾒﾆｭｰF.ﾒﾆｭｰ名称 "
		
	'店舗別 or 店舗明細指定時
	if apintTenpoTani = "3" or apintOutKei= P_CON_RDOLIST_TENPOMEISAI then
		xSql = xSql & ", A_月別ﾒﾆｭｰF.店舗CD "
		xSql = xSql & ", M_店舗.店舗名称"
	end if
		
	select case apintTenpoTani
	case "1"	'地区別選択時		
		xSql = xSql & ", M_地区.地区CD"
		xSql = xSql & ", M_地区.地区名称"
	case "2"	'業態選択時	
		xSql = xSql & ", M_業態.業態CD"
		xSql = xSql & ", M_業態.業態名称"
	end select

	select case cfMkArraySearchData(xSql, apvalGokeiCnt, apvalGokeiTbl, False)
		case SQL_NG
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afGetData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)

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
'*  機能概要　: SVA_商品別売上推移表にデータ作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 11.6.16 新規作成 by 佐藤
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
	for xIdx = 0 to apvalGokeiCnt - 1
		
		'改頁Keyの設定
		select case apintTenpoTani
		case "1","2","3"
			xNewPage = right("0000000" & Cstr(apvalGokeiTbl(P_CON_COL_KIGYOCD,xIdx)),8) & _ 
						right("0000" & Cstr(apvalGokeiTbl(P_CON_COL_KEYCD1,xIdx)),4)
		case "4" '総合計
			xNewPage = right("0000000" & Cstr(apvalGokeiTbl(P_CON_COL_KIGYOCD,xIdx)),8) & "0000"
		end select	
	
		xSql = "insert into SVA_商品別売上推移表 ("
		xSql = xSql & " SESSIONID, 作成日時, 企業CD, 店舗CD, "
		xSql = xSql & " KeyCD, Key名称, 売上月, "
		xSql = xSql & " 売上1, 売上2, 売上3, 売上4, 売上5, 売上6, 売上7, 売上8, 売上9, 売上10, 売上11, 売上12, "
		xSql = xSql & " 売上合計, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, "
		xSql = xSql & " ﾒﾆｭｰ部門CD, ﾒﾆｭｰ部門名称, ﾒﾆｭｰCD, ﾒﾆｭｰ名称, "
		xSql = xSql & " 出力条件, 出力区分, 対象期間, 出力単位 "				
		xSql = xSql & " ) VALUES ( "
		xSql = xSql & "'" & apstrSessionID & "', '" & apstrSystemDate & "',"
		xSql = xSql & apvalGokeiTbl(P_CON_COL_KIGYOCD,xIdx) & ", " 
		xSql = xSql & apvalGokeiTbl(P_CON_COL_TENPOCD,xIdx) & ", " 

		'④店舗CD,⑤店舗名称,⑥KeyCD,⑦Key名称
		select case apintTenpoTani
		case "1", "2"   '地区別・業態別
			if apintOutKei = P_CON_RDOLIST_TENPOMEISAI then	'店舗明細選択時
				xSql = xSql & apvalGokeiTbl(P_CON_COL_KEYCD2,xIdx) & ", '" & apvalGokeiTbl(P_CON_COL_KEYNM2,xIdx) & "', "
			else								'地区計・業態計選択時
				xSql = xSql & apvalGokeiTbl(P_CON_COL_KEYCD1,xIdx) & ", '" & apvalGokeiTbl(P_CON_COL_KEYNM1,xIdx) & "', " 
			end if
		case "3"		'店舗別
			xSql = xSql & "0, '', "
		case "4"		'総合計
			xSql = xSql & apvalGokeiTbl(P_CON_COL_KIGYOCD,xIdx) & ", '" & apvalGokeiTbl(P_CON_COL_KIGYONM,xIdx) & "', "
		end select
		
		xSql = xSql &  apintMonthF & ", "
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_SURYOKINGAKU1,xIdx) & ", " 
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_SURYOKINGAKU2,xIdx) & ", " 
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_SURYOKINGAKU3,xIdx) & ", " 
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_SURYOKINGAKU4,xIdx) & ", " 
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_SURYOKINGAKU5,xIdx) & ", " 
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_SURYOKINGAKU6,xIdx) & ", " 
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_SURYOKINGAKU7,xIdx) & ", " 
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_SURYOKINGAKU8,xIdx) & ", " 
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_SURYOKINGAKU9,xIdx) & ", " 
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_SURYOKINGAKU10,xIdx) & ", " 
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_SURYOKINGAKU11,xIdx) & ", " 
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_SURYOKINGAKU12,xIdx) & ", " 
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_SURYOKINGAKU,xIdx) & ", " 
		
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_MENUGRP_CD,xIdx) & ", '" & apvalGokeiTbl(P_CON_COL_MENUGRP_NM,xIdx) & "', " 
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_MENUBMN_CD,xIdx) & ", '" & apvalGokeiTbl(P_CON_COL_MENUBMN_NM,xIdx) & "','" 
		xSql = xSql &  apvalGokeiTbl(P_CON_COL_MENU_CD,xIdx) & "', '" & apvalGokeiTbl(P_CON_COL_MENU_NM,xIdx) & "', "		
		'⑱出力条件
		if request("rdoJoken") = "1" then
			xSql = xSql & "'【金額】', " 
		else 
			xSql = xSql & "'【数量】', " 
		end if 
		'⑲出力単位,⑳改頁Key, 21 対象期間
		xSql = xSql & Cint(apintTenpoTani) & ", '" & xKikan & "', "
		xSql = xSql & " 0 )" '出力単位 0:ﾒﾆｭｰ
		objConn.commandTimeout = 120
		objConn.execute xSql,xCnt
		if err<>0 then
			call csOutputLogTxt(err.number, "afWkInsert(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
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
'*  機能概要　: SVA_商品別売上推移表の更新（売上1～売上12の登録)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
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
	if apintTenpoTani = "4" or ((apintTenpoTani = "1" or apintTenpoTani = "2") and apintOutKei = P_CON_RDOLIST_KEI) then	'総合計、地区別・地区計、業態別･業態計	
		If Not cfGetRptDispConfKigyo(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, False) Then
			'エラー
			call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",apstrPgID)
			Exit Function
		End If
	else
		If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
							, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
							, xstrItemTenpoNM, False) Then
			'エラー
			call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",apstrPgID)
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
		xSql = xSql & "   and SVA_商品別売上推移表.作成日時  = '" & apstrSystemDate & "'"
		objConn.execute xSql,xCnt
					
		if err<>0 or xCnt=0 then
			call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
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
		if apintTenpoTani = "3" or ((apintTenpoTani = "1" or apintTenpoTani = "2") and  apintOutKei = P_CON_RDOLIST_TENPOMEISAI) then
			xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, "
		elseif apintTenpoTani = "4" or ((apintTenpoTani = "1" or apintTenpoTani = "2") and apintOutKei = P_CON_RDOLIST_KEI) then	'総合計、地区別・地区計、業態別･業態計	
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
		xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & apstrSystemDate & "'"
		xSql = xSql & " and  出力単位 = 0 "
		xSql = xSql & " group by SESSIONID, "
		xSql = xSql & "          作成日時, "
		xSql = xSql & "          企業CD, "
		xSql = xSql & "          企業CDL, "
		xSql = xSql & "          企業名称L, "
		if apintTenpoTani = "3" or ((apintTenpoTani = "1" or apintTenpoTani = "2") and  apintOutKei = P_CON_RDOLIST_TENPOMEISAI) then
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
			call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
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
		if apintTenpoTani = "3" or ((apintTenpoTani = "1" or apintTenpoTani = "2") and  apintOutKei = P_CON_RDOLIST_TENPOMEISAI) then
			xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, "
		elseif apintTenpoTani = "4" or ((apintTenpoTani = "1" or apintTenpoTani = "2") and apintOutKei = P_CON_RDOLIST_KEI) then	'総合計、地区別・地区計、業態別･業態計	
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
		xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & apstrSystemDate & "'"
		xSql = xSql & " and  出力単位 = 0 "
		xSql = xSql & " group by SESSIONID, "
		xSql = xSql & "          作成日時, "
		xSql = xSql & "          企業CD, "
		xSql = xSql & "          企業CDL, "
		xSql = xSql & "          企業名称L, "
		if apintTenpoTani = "3" or ((apintTenpoTani = "1" or apintTenpoTani = "2") and  apintOutKei = P_CON_RDOLIST_TENPOMEISAI) then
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
			call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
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
	if apintTenpoTani = "3" or ((apintTenpoTani = "1" or apintTenpoTani = "2") and  apintOutKei = P_CON_RDOLIST_TENPOMEISAI) then
		xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, "
		elseif apintTenpoTani = "4" or ((apintTenpoTani = "1" or apintTenpoTani = "2") and apintOutKei = P_CON_RDOLIST_KEI) then	'総合計、地区別・地区計、業態別･業態計	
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
	xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & " and  出力単位 = 0 "
	xSql = xSql & " group by SESSIONID, "
	xSql = xSql & "          作成日時, "
	xSql = xSql & "          企業CD, "
	xSql = xSql & "          企業CDL, "
	xSql = xSql & "          企業名称L, "
	if apintTenpoTani = "3" or ((apintTenpoTani = "1" or apintTenpoTani = "2") and  apintOutKei = P_CON_RDOLIST_TENPOMEISAI) then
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
		call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
		call asErrorHTML(99)
		exit function
	end if

	'出力単位：ﾒﾆｭｰが選択されていない場合、ﾒﾆｭｰレコード削除
	if request("chkMenu") <> "1" then
		xSql = "delete from SVA_商品別売上推移表 "
		xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & apstrSystemDate & "'"
		xSql = xSql & " and  出力単位 = 0 "

		objConn.execute xSql,xCnt
				
		if err<>0 or xCnt=0 then
			call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
			call asErrorHTML(99)
			exit function
		end if
	end if
		
	afWkUpdate = true
	
end function
%>


<%
Function afCreateSQL()
'************************************************************************
'*  関数名　　: Sub afCreateSQL() 
'*  機能概要　: 明細取得SQLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
Dim xCnt
Dim xField

	'----------------------------------------------
	'　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	'----------------------------------------------
	if cint(apintDispMode) = 1 then
		apstrSql = ""
		apstrSql = apstrSql & "SELECT "
		apstrSql = apstrSql & "企業CDL,"
		apstrSql = apstrSql & "企業名称L,"
		apstrSql = apstrSql & "店舗CD,"
		apstrSql = apstrSql & "ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
		apstrSql = apstrSql & "ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,"
		apstrSql = apstrSql & "ﾒﾆｭｰ部門CD,"
		apstrSql = apstrSql & "ﾒﾆｭｰ部門名称,"
		apstrSql = apstrSql & "ﾒﾆｭｰCD,"
		apstrSql = apstrSql & "ﾒﾆｭｰ名称,"
		apstrSql = apstrSql & "売上1,"
		apstrSql = apstrSql & "売上2,"
		apstrSql = apstrSql & "売上3,"
		apstrSql = apstrSql & "売上4,"
		apstrSql = apstrSql & "売上5,"
		apstrSql = apstrSql & "売上6,"
		apstrSql = apstrSql & "売上7,"
		apstrSql = apstrSql & "売上8,"
		apstrSql = apstrSql & "売上9,"
		apstrSql = apstrSql & "売上10,"
		apstrSql = apstrSql & "売上11,"
		apstrSql = apstrSql & "売上12,"
		apstrSql = apstrSql & "売上合計, "
		apstrSql = apstrSql & "KeyCD, "  
		apstrSql = apstrSql & "Key名称, "
	
		apstrSql = apstrSql & "企業名称R, "
		apstrSql = apstrSql & "出力条件, "
		apstrSql = apstrSql & "対象期間, "
		apstrSql = apstrSql & "出力単位 "	
	else
		apstrSql = "SELECT * "
	end if
	
	
	'********  改ページ処理'
	select case apintTenpoTani
	case "1","2"	'地区別、業態別
		if apintOutKei = P_CON_RDOLIST_TENPOMEISAI then
			apstrSql = apstrSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,KeyCD), 4) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
			xField = "店舗CD"
		else
			apstrSql = apstrSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,KeyCD), 4) AS 改ページキー"
			xField = "KeyCD"
		end if
	case "3"		'店舗別
		apstrSql = apstrSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"	
		xField = "店舗CD"
	case "4"		'総合計
		apstrSql = apstrSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) AS 改ページキー"	
		xField = "KeyCD"
	end select
	
	apstrSql = apstrSql & " from SVA_商品別売上推移表"
	
	apstrSql = apstrSql & " where SESSIONID = '" & apstrSessionID & "'"
	apstrSql = apstrSql & " and   作成日時 = '" & apstrSelectSysDate & "'"
'------------------------------------------------------
'明細HTML表示時は、店舗(または地区業態)コードを条件に含める
'------------------------------------------------------
	if cint(apintAddJyoken) = 1 and cint(apintTenpoTani) <> 4 then
		apstrSql = apstrSql & " and CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR," & xField & "),4)) = " & apstrSelectTenpoCd & " "
	elseif cint(apintAddJyoken) = 1 and cint(apintTenpoTani) = 4 then
		apstrSql = apstrSql & " and CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = " & apstrSelectTenpoCd & " "
	end if
	
	apstrSql = apstrSql & " ORDER BY "
	apstrSql = apstrSql & "       CASE WHEN 企業CD = " & apstrKigyoCd & " THEN 0 ELSE 企業CD END"
	apstrSql = apstrSql & "     , KeyCD"
	apstrSql = apstrSql & "     , 店舗CD"
	
	if request("chkMenuGrp") = "1" then
		apstrSql = apstrSql & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		apstrSql = apstrSql & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	end if
	if request("chkMenuBmn") = "1" then
		apstrSql = apstrSql & ", ﾒﾆｭｰ部門CD"
		apstrSql = apstrSql & ", ﾒﾆｭｰ部門名称"
	end if
	if request("chkMenu") = "1" then
		apstrSql = apstrSql & ", ﾒﾆｭｰCD"
		apstrSql = apstrSql & ", ﾒﾆｭｰ名称"
	end if
	apstrSql = apstrSql & "     , 出力単位"	
	
	'明細の場合ﾃﾞｰﾀを取得
	if apintDispMode = 1 then
		select case cfMkArraySearchData(apstrSql, xCnt, apstrMeisaiData, False)
		case SQL_DATA_NONE
		'データ無し処理
			call asErrorHTML(SQL_DATA_NONE)
			exit function
		case SQL_NG
		'Dbエラー時処理
			call asErrorHTML(SQL_NG)
			call csOutputLogTxt(err.number, "afCreateSQL(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error",apstrPgID)
			exit function
		end select
		
	else
		'帳票データの存在チェック
		xResult = csIsReportDataExist(apstrSql, false)
		Select Case xResult
			Case SQL_NG
				'SQLエラー
				Call asErrorHTML(SQL_NG)
				Call csOutputLogTxt(err.number, "afCreateSQL(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error",apstrPgID)
				Exit function
			Case SQL_DATA_NONE
				'データ無し
				apintError = SQL_DATA_NONE
				Call asErrorHTML(SQL_DATA_NONE)
				Exit function
		End Select		
	end if
	
	afCreateSQL = true
End function
%>

<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML() 
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar630.xml"
	
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	'直接設定
	if apintOutKei = P_CON_RDOLIST_TENPOMEISAI or apintTenpoTani = "3" then
		xobjSvf.AddItemAssign "合計ラベル区分", "0"
	else
		xobjSvf.AddItemAssign "合計ラベル区分", "1"
	end if
	xobjSvf.AddItemAssign "PROCID", Cstr(Right(apstrPgID,1))
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(false, apstrSystemDate)
	End If
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
			var jOption
			jOption = ''
			jOption = jOption +  'width = 900'
			jOption = jOption + ',height = 600'
			jOption = jOption + ',left = 50'
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../tar630/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
		//-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If

	afOpenReportHTML = True
End Function
%>



<%
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  機能概要　: 明細の店舗セレクトボックス内容を取得する
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult
	
	afGetTenpoData = false
	
	'本部ログイン時以外は店舗セレクト非表示のため、データの取得を行わない
	if cint(apintTenpoKbn) <> 1 then
		'企業CD8桁0埋め + 店舗CD4桁0埋め
		apstrSelectTenpoCd = Right("00000000" & apstrKigyoCd, 8) & Right("0000" & apstrTenpoCd, 4)
		afGetTenpoData = true
		exit function
	end if 

	Dim xField
	'地区or業態 合計のみの場合は、セレクトボックス内容は地区or業態
	Select Case cint(apintTenpoTani)
	Case 1,2 '地区or業態
		if apintOutKei = P_CON_RDOLIST_TENPOMEISAI then
			xField = "店舗"
		else
			xField = "key"
		end if
	Case 3 '店舗
		xField = "店舗"
	Case 4 '総合計
		xField = "key"
	End Select
	
	'SQL作成
	xSql = "SELECT " & xField & "CD, " & xField & "名称,企業CD FROM SVA_商品別売上推移表 "
	
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSelectSysDate & "'"

	xSql = xSql & " GROUP BY 企業CD,店舗CD, keyCD, " & xField & "名称 "
	xSql = xSql & " ORDER BY"
    xSql = xSql & "     CASE WHEN 企業CD = " & apstrKigyoCd & " THEN 0 ELSE 企業CD END"
    xSql = xSql & "     , keyCD"
    xSql = xSql & "     , 店舗CD"

		
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,apstrSelTenpoData,false)
	select case xResult
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetTenpoData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		asErrorHTML(SQL_NG)	
		exit function	
	case SQL_DATA_NONE
		asErrorHTML(SQL_DATA_NONE)	
		exit function
	end select
	
	apintTenpoCnt = xCnt -1
	
	if cstr(apstrSelectTenpoCd) = "" then
		'初回起動時の場合、検索対象の店舗CDを設定
		if cint(apintTenpoTani) = 4 then
			apstrSelectTenpoCd = Right("00000000" & apstrSelTenpoData(2,0), 8)
		else
			apstrSelectTenpoCd = Right("00000000" & apstrSelTenpoData(2,0), 8) & Right("0000" & apstrSelTenpoData(0,0), 4)
		end if
	end if
	
	
	'ｼﾞｰ・ｻﾞｰの場合は表示企業名称を取得
	if cint(apintFcKbn) = 1 or cint(apintFcKbn) = 2 then
		If Not(afGetKigyoNm(left(apstrSelectTenpoCd, 8))) then
			exit function
		end if
	end if
	
	
	afGetTenpoData = true
end function
%>

<%
Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetKigyoNm() 
'*  機能概要　: 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数　　　: 企業Cd
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
	
	'初期化
	afGetKigyoNm = false
	
	xSql = "SELECT 企業略称 FROM M_企業 WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = " & xKigyoCd & " "
	
	'SQL実行
	select case cfMkArraySearchData(xSql,xCnt,xData,false)
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetKigyoNm(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
		asErrorHTML(SQL_DATA_NONE)
		exit function
	end select
	
	apstrDispKigyoNm = xData(0,0)
	
	afGetKigyoNm = true
End Function
%>

<%
Function cfGetRptDispConfKigyo(vKigyoCd, vTenpoCd, vUserKbn, vFlgConnectDB)
'*******************************************************************************************************************
'*  関数名　　: Sub cfGetRptDispConfKigyo()
'*  機能概要　: 帳票表示設定を取得し、企業L・Rを更新する
'*  引数　　　: vKigyoCd            : 企業CD
'*			  : vTenpoCd            : 店舗CD
'*			  : vUserKbn            : 利用者区分
'*			  : vFlgConnectDB       : DB接続ﾌﾗｸﾞ(True:接続する、接続しない)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　:Rev 11.6.16 新規作成 by 佐藤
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
		xSql = xSql & "   and " & xTableName1 & ".作成日時  = '" & apstrSystemDate & "'"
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
		xSql2 = xSql2 & "   and SVA_商品別売上推移表.作成日時  = '" & apstrSystemDate & "'"
		
		objConn.execute xSql2,xCnt
					
		if err<>0 then
			call csOutputLogTxt(err.number, "cfGetRptDispConfKigyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","TAR630")
			call asErrorHTML(99)
			exit function
		end if
	
	'正常終了
	cfGetRptDispConfKigyo = True
End Function
%>
<%
Sub asMakeKensakuInfoHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'*			　: Rev 11.8.10 画面遷移処理追加 by 田坂
'*			　: Rev 22.1.19 No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 井上
'************************************************************************	
Dim xSort
Dim xSelectIdx
Dim xVal
Dim xSelTitle
Dim xDispPDFTbl  'PDF出力ﾎﾞﾀﾝﾃｰﾌﾞﾙ表示切替
Dim xDispPDFAll  'PDF(全店舗)ﾎﾞﾀﾝ表示切替
Dim xDispPDF     'PDF(選択店舗)ﾎﾞﾀﾝ表示切替
Dim xDispPDFTenpo'PDF(店舗ログイン用)ﾎﾞﾀﾝ表示切替
	
	
	'個別JavaScript読み込み
	Call asCreateJavascriptForMeisai
	
	
	'次へ/前へボタン表示制御
	'初期化
	apblnBackBtn = "hidden"
	apblnNextBtn = "hidden"
	apblnBtnTable = "display:none;"

	if (cint(apintTenpoKbn) = 1 and (cint(apintTenpoTani) <> 4) or (((cint(apintFcKbn) = 1) or (cint(apintFcKbn) = 2)) and (cint(apintTenpoTani) = 4))) then 
		'店舗セレクトボックスの現在選択されているデータ位置を取得
		for xIdx = 0 to apintTenpoCnt
			if cint(apintTenpoTani) = 4 Then
				xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8)
			Else
				xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("0000" & apstrSelTenpoData(0,xIdx), 4)
			end if
			if cstr(xVal) = cstr(apstrSelectTenpoCd) then 
				xSelectIdx = xIdx
			end if
		next
	
		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		if 0 < xSelectIdx then
			apblnBackBtn = "visible"
		end if 
	
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		if xSelectIdx < apintTenpoCnt then
			apblnNextBtn = "visible"
		end if
	end if
	
	'いずれかのボタンが表示されている場合はボタン領域を表示
	if apblnBackBtn = "visible" or apblnNextBtn = "visible" then
		apblnBtnTable = "display:block;"
	end if
	
	
	'セレクトボックスタイトルを設定
	xSelTitle = "店舗名"
	
	'地区or業態 合計のみの場合は、セレクトボックス内容は地区or業態
	Select Case cint(apintTenpoTani)
	Case 1
		if apintOutKei = P_CON_RDOLIST_KEI then
			xSelTitle = "地区名"
		end if
	Case 2
		if apintOutKei = P_CON_RDOLIST_KEI then
			xSelTitle = "業態名"
		end if
	Case 4
		if cint(apintFcKbn) = 1 then
			xSelTitle = "企業名(R)"
		elseif  cint(apintFcKbn) = 2 then
			xSelTitle = "企業名(E)"
		end if
	End Select
	
	'PDF出力ﾎﾞﾀﾝ表示制御
	xDispPDFTbl = "display:none;"
	xDispPDFAll = "display:none;"
	xDispPDF = "display:none;"
	xDispPDFTenpo = "display:none;"
	
	'総合計の場合、「全店舗」ﾎﾞﾀﾝのみを表示する
	if cint(apintTenpoTani) = 4 then
		xDispPDFAll = "display:block;"
	else
		'本部ﾛｸﾞｲﾝ時または、対象が2店舗以上の場合、「全店舗」ﾎﾞﾀﾝを表示
		if cint(apintTenpoKbn) = 1 then
		    if apintTenpoCnt > 0 then
			    xDispPDFAll = "display:block;"
		    end if
		end if

		if (apintTenpoCnt >= 0) then
			xDispPDF = "display:block;"
		end if
		
		
	end if
	
	'店舗ﾛｸﾞｲﾝ時はデータ出力ボタンのみ
	if (apintTenpoKbn = 0) then
		xDispPDFTenpo = "display:block;"
		xDispPDFAll = "display:none;"
		xDispPDF = "display:none;"
	end if
	
	
	if xDispPDFAll = "display:block;" or xDispPDF = "display:block;" or xDispPDFTenpo = "display:block;" then
		xDispPDFTbl = "display:block;"
	end if	
	
%>

<!-- ページ遷移用hidden -->
	<input type="hidden" name="hidSelPos" value="<%=xSelectIdx%>">

<div id="divMeisai_jouken" style="width:850px;">
<br>
<!-- 前へ / 次へ ボタン -->	
	<table style="<%=apblnBtnTable%>">
		<tr>
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button img_left" id="btnPrevData" alt="前のデータ"
				     onclick="asjBtnMovePage('0');" style="visibility:<%=apblnBackBtn%>" />
			</td>  
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button img_right" id="btnNextData" alt="次のデータ"
				     onclick="asjBtnMovePage('1');" style="visibility:<%=apblnNextBtn%>" />
			</td>
		</tr>
	</table>

<!-- 検索条件表示部 -->
	<div class="divMeisaiFrame">
	<table class="tbl_link">
	<colgroup>
	    <col width="60px">
	    <col width="350px">
	</colgroup>
		<tr>
			<td>対象期間</td>
			<td>：&nbsp;&nbsp;<%=apintYearF%>年<%=Right("00" & apintMonthF, 2)%>月度 ～ <%=apintYearT%>年<%=Right("00" & apintMonthT, 2)%>月度</td>
			<td>出力内容</td>
			<% if (apintJoken = 1) then %>
				<td>&nbsp;&nbsp;：&nbsp;&nbsp;金額</td>
			<% else %>
				<td>&nbsp;&nbsp;：&nbsp;&nbsp;数量</td>
			<% end if %>
		</tr>
		<%  'FCｼﾞｰ・ｻﾞｰ時、企業名を表示する
		if (cint(apintFcKbn) = 1 or cint(apintFcKbn) = 2) and cint(apintTenpoTani) <> 4 then %>
			<tr>
			    <%  if cint(apintFcKbn) = 1 then %>
					<td>企業名(R)</td>
			    <%  else %>
					<td>企業名(E)</td>
			    <%  end if %>
			    
			    <td colspan="3">：&nbsp;&nbsp;<%=apstrDispKigyoNm%></td>
			</tr>
	<%  end if %>		  
	<%
	if (cint(apintTenpoKbn) = 1 and (cint(apintTenpoTani) <> 4) or (((cint(apintFcKbn) = 1) or (cint(apintFcKbn) = 2)) and (cint(apintTenpoTani) = 4))) then 
	%>
			<tr>
				<td><%=xSelTitle%></td>
			    <td colspan="3">：&nbsp;&nbsp;
					<select id="selTenpo_meisai" name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
		<%				for xIdx = 0 to apintTenpoCnt
							if cint(apintTenpoTani) = 4 Then
								xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8)
							Else
								xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("0000" & apstrSelTenpoData(0,xIdx), 4)
							end if
							if cstr(xVal) = cstr(apstrSelectTenpoCd) then  %>
								<option value="<%=xVal%>" selected>
								  <%=apstrSelTenpoData(1, xIdx)%></option>
		<%                  else %>
						        <option value="<%=xVal%>">
						          <%=apstrSelTenpoData(1, xIdx)%></option>
		<%                  end if %>
		<%              next %>
					</select>
			    </td>
			</tr>
	<%  else %>
		<input type="hidden" id="selTenpo_meisai" name="selTenpoMeisai" value="<%=Right("00000000" & apstrKigyoCd, 8) & Right("0000" & apstrTenpoCd, 4)%>">

	<%  end if %>
		</table>
	</div>
	
	<!-- PDF出力ﾎﾞﾀﾝ表示 -->
	<br>
	<table style="<%=xDispPDFTbl%>">
		<tr>
		  <td>
			<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button img_left" id="btnOutPDFAll" alt="全店舗PDF出力"
	           style="<%=xDispPDFAll%>" onclick="asjOutPDFAllOnClick();" />
		  </td>
	      <td>
	        <img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button img_left" id="btnOutPDF" alt="選択店舗PDF出力"
	           style="<%=xDispPDF%>" onclick="asjOutPDFOnClick();" />
	      </td>
	      <td>
	        <img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button img_left" id="btnOutPDFTenpo" alt="店舗PDF出力"
	           style="<%=xDispPDFTenpo%>" onclick="asjOutPDFOnClick();" />
	      </td>	      
		</tr>
	</table>
		<br>
	<!-- 引継用隠し項目 -->
	<input type="hidden" name="hidselMeisaiTenpo">
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSelectSysDate%>">
	

<%
end sub
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'*			　: Rev 11.8.10 画面遷移処理追加 by 田坂
'************************************************************************

Dim xLinkURL     'リンク遷移先URL
Dim xLinkTitle   'リンク遷移先名称

Dim xBGColor     '明細背景色
Dim xTotalTitle   '総合計のタイトル

dim xGetsu
dim xIdx
dim xIdx2

Dim xTenpoAll

	'総合計タイトルの設定
	'出力区分で場合わけ
	select case cint(apintTenpoTani)
	case 1, 2 '地区 & 業態
		'帳票選択=合計のみ 以外は"店舗合計"
		if apintOutKei = P_CON_RDOLIST_TENPOMEISAI then
			xTotalTitle = "店　舗　合　計"
		else
			if cint(apintTenpoTani) = 1 then
				xTotalTitle = "地　区　合　計"
			else
				xTotalTitle = "業　態　合　計"
			end if
		end if
	case 3 '店舗
		xTotalTitle = "店　舗　合　計"
	case 4 '総合計
		xTotalTitle = "総　合　計"
	end select

%>
	<form name="frmMeisai">
<!-- 検索条件部作成 -->
	<% Call asMakeKensakuInfoHTML %>
	

<!-- 明細部 -->
	<div id="divMeisaiTable">
		<table 	width="970px" class="tbl_radius tbl_shadow tbl_center">
		<colgroup>
			<col width="70px" />
			<col width="250px" />
			<col width="50px" />
			<col width="50px" />
			<col width="50px" />
			<col width="50px" />
			<col width="50px" />
			<col width="50px" />
			<col width="50px" />
			<col width="50px" />
			<col width="50px" />
			<col width="50px" />
			<col width="50px" />
			<col width="50px" />
			<col width="50px" />
		</colgroup>
		
			<!-- タイトル部 -->
			<tr>
				<td class="cell_header cell_center">ﾒﾆｭｰｺｰﾄﾞ</td>
				<td class="cell_header cell_center">ﾒﾆｭｰ名称</td>
				<td class="cell_header cell_center"><%=apintMonthF%>月</td>
				<%
				xGetsu = apintMonthF
				for xIdx2 = 1 to 11
					xGetsu = cint(xGetsu) + 1
					if xGetsu = 13 then
						xGetsu = 1
					end if
			%>			
				<td class="cell_header cell_center"><%=xGetsu%>月</td>
			<% next %>
				
				<td class="cell_header cell_center">合計</td>
			</tr>
		
<%  
	Dim xRowIdx
	'初期化
	xRowIdx = 0
	
	'偶数列と奇数列で背景色を変更する
	for xIdx = 0 to ubound(apstrMeisaiData, 2)
	
		xBGColor = "cell_field_even"
		
		if xRowIdx mod 2 = 0 then
			'偶数行は背景色を変更
			xBGColor = "cell_field_odd"
		end if
		
		xRowIdx = xRowIdx + 1
 %>
			<tr>

			<% select case cint(apstrMeisaiData(P_CON_COL_TANI, xIdx)) %>
			<% case 0 '【ﾒﾆｭｰ】
			%>
				<!-- ﾒﾆｭｰCD -->
				<td class="<%=xBGColor%> cell_right">
					<%=apstrMeisaiData(P_CON_COL_MENU_CD, xIdx)%>
				</td>
				<!-- ﾒﾆｭｰ名称 -->
				<td class="<%=xBGColor%> cell_left">
					<%=apstrMeisaiData(P_CON_COL_MENU_NM, xIdx)%>
				</td>
			<% case 1 '【ﾒﾆｭｰ部門】
				'ﾒﾆｭｰ部門別売上
				xLinkTitle = P_CON_PAGE_TITLE_TAR040
				select case Session("PROCID") 
				case "TAR630"
					xLinkURL   = P_CON_PAGE_TAR040
				case "TAR631"
					xLinkURL   = P_CON_PAGE_TAR041
				case "TAR632"
					xLinkURL   = P_CON_PAGE_TAR042
				case "TAR633"
					xLinkURL   = P_CON_PAGE_TAR043
				end select
			%>
				<!-- ﾒﾆｭｰ部門名 -->
				<td colspan = "2" class="cell_header cell_left">ﾒﾆｭｰ部門：
<%
					If cfCheckUseFunction_t("tar04",False) Then
%>
					<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" 
						onclick="asjLinkOnClick('<%=xLinkURL%>','');">
						<%=apstrMeisaiData(P_CON_COL_MENUBMN_NM, xIdx)%>
					</a>
<%
					Else
%>
						<%=apstrMeisaiData(P_CON_COL_MENUBMN_NM, xIdx)%>
<%
					End If
%>
				</td>
				<%	xBGColor = "sub_cell_field" 
					xRowIdx = 0
				%>
			
			<% case 2 '【ﾒﾆｭｰｸﾞﾙｰﾌﾟ】
				'ﾒﾆｭｰ部門別売上
				xLinkTitle = P_CON_PAGE_TITLE_TAR040
				select case Session("PROCID") 
				case "TAR630"
					xLinkURL   = P_CON_PAGE_TAR040
				case "TAR631"
					xLinkURL   = P_CON_PAGE_TAR041
				case "TAR632"
					xLinkURL   = P_CON_PAGE_TAR042
				case "TAR633"
					xLinkURL   = P_CON_PAGE_TAR043
				end select
			%>
				<!-- ﾒﾆｭｰｸﾞﾙｰﾌﾟ名 -->
				<td colspan = "2" class="cell_header cell_left">ﾒﾆｭｰｸﾞﾙｰﾌﾟ：
<%
					If cfCheckUseFunction_t("tar04",False) Then
%>
						<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" 
							onclick="asjLinkOnClick('<%=xLinkURL%>','');">
							<%=apstrMeisaiData(P_CON_COL_MENUGRP_NM, xIdx)%>
						</a>				
<%
					Else
%>
						<%=apstrMeisaiData(P_CON_COL_MENUGRP_NM, xIdx)%>
<%
					End If
%>
				</td>
				<%	xBGColor = "sub_cell_field" 
					xRowIdx = 0
				%>
			<% case 9 '【合計】
			%>
				<!-- 合計 -->
				<td colspan = "2" class="cell_header cell_center"><%=xTotalTitle%></td>
				<% xBGColor = "sub_cell_field" %>
			<% end select %>
		
			
			<% if (((cint(apstrMeisaiData(P_CON_COL_TANI, xIdx))) <> 9) or (apintTenpoTani = 4)) Or Not cfCheckUseFunction_t("tar16",false) then %>
			
				<!-- ①月 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU1, xIdx))%></td>
				<!-- ②月 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU2, xIdx))%></td>
				<!-- ③月 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU3, xIdx))%></td>
				<!-- ④月 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU4, xIdx))%></td>
				<!-- ⑤月 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU5, xIdx))%></td>
				<!-- ⑥月 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU6, xIdx))%></td>
				<!-- ⑦月 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU7, xIdx))%></td>
				<!-- ⑧月 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU8, xIdx))%></td>
				<!-- ⑨月 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU9, xIdx))%></td>
				<!-- ⑩月 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU10, xIdx))%></td>
				<!-- ⑪月 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU11, xIdx))%></td>
				<!-- ⑫月 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU12, xIdx))%></td>
				<!-- 合計 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU, xIdx))%></td>
				
			<% else '店舗（地区・業態）合計はリンク表示 
				'ABC分析
				xLinkTitle = P_CON_PAGE_TITLE_TAR160
				select case Session("PROCID")
				case "TAR630"
					xLinkURL   = P_CON_PAGE_TAR160
				case "TAR631"
					xLinkURL   = P_CON_PAGE_TAR161
				case "TAR632"
					xLinkURL   = P_CON_PAGE_TAR162
				case "TAR633"
					xLinkURL   = P_CON_PAGE_TAR163
				end select
			%>
				<!-- ①月 -->
				<td class="<%=xBGColor%> cell_right">
					<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=xLinkURL%>',0);">
						<%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU1, xIdx))%>
					</a>
				</td>
				<!-- ②月 -->
				<td class="<%=xBGColor%> cell_right">
					<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=xLinkURL%>',1);">
						<%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU2, xIdx))%>
					</a>
				</td>				
				<!-- ③月 -->
				<td class="<%=xBGColor%> cell_right">
					<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=xLinkURL%>',2);">
						<%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU3, xIdx))%>
					</a>
				</td>				
				<!-- ④月 -->
				<td class="<%=xBGColor%> cell_right">
					<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=xLinkURL%>',3);">
						<%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU4, xIdx))%>
					</a>
				</td>				
				<!-- ⑤月 -->
				<td class="<%=xBGColor%> cell_right">
					<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=xLinkURL%>',4);">
						<%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU5, xIdx))%>
					</a>
				</td>					
				<!-- ⑥月 -->
				<td class="<%=xBGColor%> cell_right">
					<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=xLinkURL%>',5);">
						<%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU6, xIdx))%>
					</a>
				</td>					
				<!-- ⑦月 -->
				<td class="<%=xBGColor%> cell_right">
					<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=xLinkURL%>',6);">
						<%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU7, xIdx))%>
					</a>
				</td>					
				<!-- ⑧月 -->
				<td class="<%=xBGColor%> cell_right">
					<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=xLinkURL%>',7);">
						<%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU8, xIdx))%>
					</a>
				</td>					
				<!-- ⑨月 -->
				<td class="<%=xBGColor%> cell_right">
					<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=xLinkURL%>',8);">
						<%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU9, xIdx))%>
					</a>
				</td>					
				<!-- ⑩月 -->
				<td class="<%=xBGColor%> cell_right">
					<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=xLinkURL%>',9);">
						<%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU10, xIdx))%>
					</a>
				</td>					
				<!-- ⑪月 -->
				<td class="<%=xBGColor%> cell_right">
					<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=xLinkURL%>',10);">
						<%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU11, xIdx))%>
					</a>
				</td>					
				<!-- ⑫月 -->
				<td class="<%=xBGColor%> cell_right">
					<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=xLinkURL%>',11);">
						<%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU12, xIdx))%>
					</a>
				</td>					
				<!-- 合計 -->
				<td class="<%=xBGColor%> cell_right">
					<a href="#" alt="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=xLinkURL%>','goukei');">
						<%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYOKINGAKU, xIdx))%>
					</a>
				</td>					
			
			<% end if %>
			
			
			</tr>
<%  next %>

		</table>
	</div>
</form>
  
<!-- リンク用フォーム -->
<!--
<form name="frmForLink">

	<input type="hidden" name="taisyoKikanF" value="<%=apintYearF & "/" &  Right("00" & apintMonthF, 2)%>">
	<input type="hidden" name="taisyoKikanT" value="<%=apintYearT & "/" &  Right("00" & apintMonthT, 2)%>">
	<input type="hidden" name="menuGroup">
	<input type="hidden" name="menuBumon">
	<input type="hidden" name="menuCd">

	<input type="hidden" name="selTenpo">
</form>
-->

<script type="text/javascript">
	//検索条件のCookie保存(ﾍﾟｰｼﾞ遷移用)
	asjSetCookieForPageMove(<%= apintWkCreate%>,"<%= apstrTenpoIndex%>");
</script>
<%
end sub
%>
<%
'************************************************************************
'*	関数名	  : afDecode
'*	機能概要  : デコード処理
'*	引数	  : デコード対象
'*	戻り値    : デコード後文字列
'*	備考	  :
'*	更新履歴  : Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
Function afDecode(Byval vArgument)
    Const URI_DECODE = 5
    Dim objBASP
    
    Set objBASP = Server.CreateObject("BASP21")
    afDecode = objBASP.Base64(Request(vArgument),URI_DECODE)
End Function
%>
<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'*			　: Rev 11.8.10 画面遷移処理追加 by 田坂
'************************************************************************
Dim xMsg  'エラーメッセージ

	select case pErr
	case SQL_DATA_NONE
	'「検索データはありませんでした」
		xMsg = MSG_INF007
	case SQL_DATA_DEL
		'「ユーザによりデータが削除されています<br>検索をやり直してください」
		xMsg = MSG_ERR002

	case else
	'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
		xMsg = MSG_ERR001
	end select

	if cint(pErr)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSystemDate)
		end if
	end if

	'HTML作成
%>
<body>
    <form name="frmMeisai">
<%
	'明細表示時、ワークからの取得データなしの場合は検索部を表示する
	if apHeaderDispFlg = true and pErr = SQL_DATA_NONE then
		Call asMakeKensakuInfoHTML()
	end if %>
	
	<table align="center" height="50px" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>
	<input type="hidden" id="selTenpo_meisai" value="0">
  </form>
<script type="text/javascript">
	//検索条件のCookie保存(ﾍﾟｰｼﾞ遷移用)
	asjSetCookieForPageMove(<%= apintWkCreate%>,"<%= apstrTenpoIndex%>");
</script>
<%
end sub

Function afGetTenpoIndex()
'************************************************************************
'*  関数名　　: Function afGetTenpoIndex() 
'*  機能概要　: 地区別/業態別選択時、紐づく店舗のINDEXを取得する
'*  引数　　　: なし
'*  戻り値　　: 成功時: true / 失敗時:false
'*  備考　　　:
'*  更新履歴　: Rev 11.8.10 画面遷移処理追加 by 田坂
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xData()
	Dim xTblNm
	Dim xIdx
	Dim xKiten
	Dim xSelKigyo
	
	afGetTenpoIndex = False
	
	xKiten = apstrBaseDate
	If Request("selKigyoList") <> "0" Then
		xSelKigyo = Request("selKigyoList") 
	Else
		xSelKigyo = "0"
	End If

	'店舗名称の取得ﾃｰﾌﾞﾙを設定
	Select Case CInt(apintFcKbn)
	Case 0 '本部・店舗
		xTblNm = "MT_店舗選択表示"
	Case 1 'ｼﾞｰ
		xTblNm = "MT_店舗選択表示_See"
	Case 2 'ｻﾞｰ
		xTblNm = "MT_店舗選択表示_Sor"
	Case 3 'SVR
		xTblNm = "MT_店舗選択表示_Svr"
	End Select

	'業態CD ⇒ M_店舗 ⇒ MT_店舗選択
	xSql = ""
	xSql = xSql & " SELECT 表示順 FROM " & xTblNm
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " M_店舗 ON M_店舗.企業CD = " & xTblNm & ".表示企業CD AND "
	xSql = xSql & "			  M_店舗.店舗CD = " & xTblNm & ".表示店舗CD "
	xSql = xSql & "  INNER JOIN ( "
	xSql = xSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, xKiten, xSelKigyo, apstrTenpoData)
	xSql = xSql & ") WK_店舗選択 "
	xSql = xSql & " ON WK_店舗選択.企業CD = M_店舗.企業CD AND WK_店舗選択.店舗CD = M_店舗.店舗CD "
	
	If CInt(apintTenpoTani) = 1 Then
		'地区別
		xSql = xSql & " INNER JOIN M_地区 ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "           AND M_店舗.地区CD = M_地区.地区CD "
		If apstrSelMeisai <> "0" Then
			xSql = xSql & "           AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_地区.企業CD),8)+"
			xSql = xSql & "RIGHT('000' + CONVERT(VARCHAR,M_地区.地区CD),4)) IN (" & apstrSelMeisai & ") "
		End If
	ElseIf CInt(apintTenpoTani) = 2 Then
		'業態別
		xSql = xSql & " INNER JOIN M_業態 ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "           AND M_店舗.業態CD = M_業態.業態CD "
		If apstrSelMeisai <> "0" Then
			xSql = xSql & "           AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_業態.企業CD),8)+"
			xSql = xSql & "RIGHT('000' + CONVERT(VARCHAR,M_業態.業態CD),4)) IN (" & apstrSelMeisai & ") "
		End If
	End If
	
	'SQL実行
	select case cfMkArraySearchData(xSql,xCnt,xData,False)
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetTenpoIndex(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
		asErrorHTML(SQL_DATA_NONE)
		exit function
	end select
	
	'取得したデータをカンマ区切りで変数に格納
	apstrTenpoIndex = ""
	For xIdx = 0 To Ubound(xData, 2)
		If xIdx = 0 Then
			apstrTenpoIndex = apstrTenpoIndex & xData(0, xIdx)
		Else
			apstrTenpoIndex = apstrTenpoIndex & "," & xData(0, xIdx)
		End If
	Next
	
	afGetTenpoIndex = True

End Function
%>
