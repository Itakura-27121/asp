<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ajax.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<!--#INCLUDE FILE="../../../food/common/fccommon.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->				
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名: ajax.asp
'*  機能概要　: ajaxサーバー側処理
'*  備考　　　:
'*  更新履歴　: Rev.11.8.1 新規作成 by 田坂
'*            : Rev 14.10.21 includeファイルの変更  by 末永
'*			  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'*            : Rev 22.11.25 V2A9-405 レスポンス向上対応 第1フェーズ by 白水
'*            : Rev 23.1.13 V2A9-345 売上比較分析機能の表示内容改修（s-1136）by メーダーヴィ
'************************************************************************
'************************************************************************
' 定数
'************************************************************************
'************************************************************************
' 変数
'************************************************************************
	Dim apstrSysDate			'ｼｽﾃﾑ日付
	Dim aplngKigyoCd			'ﾛｸﾞｵﾝ企業CD

	'前画面入力値
	Dim apintReqJyoken			'引継検索条件【1:年度 2:月度 3:日】
	Dim apstrReqFromY			'対象年FROM
	Dim apstrReqFromM			'対象月FROM(ｾﾞﾛﾌｫｰﾏｯﾄ)
	Dim apstrReqFromD			'対象日FROM(ｾﾞﾛﾌｫｰﾏｯﾄ)
	Dim apstrReqToY				'対象年TO
	Dim apstrReqToM				'対象月TO(ｾﾞﾛﾌｫｰﾏｯﾄ)
	Dim apstrReqToD				'対象日TO(ｾﾞﾛﾌｫｰﾏｯﾄ)
	Dim apstrReqDateFrom		'明細対象期間FROM
	Dim apstrReqDateTo			'明細対象期間TO
	Dim apstrReqHeader			'対象期間ヘッダ

	Dim apintFcKbn              'FC区分
	Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	Dim apstrSelKigyoCd			'選択企業コード
	Dim apstrTenpoData			'店舗選択

    Dim apIntBunsekiKingaku     '分析金額【0:総売上+消費税 / 1:総売上 / 2:純売上+消費税 / 3:純売上】

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End
	End If

	'----------------------------------------------
	'　セッション/システム値を取得、変数初期化
	'----------------------------------------------
	apintFcKbn		= Right(Trim(CStr(SESSION("PROCID"))), 1)
	aplngKigyoCd	= CLng(Session("wk_ComCD"))					'ﾛｸﾞｵﾝ企業CD
	apstrSvrUserId	= Session("LogonId")						'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apstrSysDate	= cfSetDatetime()							'システム日付を取得

	'DB接続
	If Not cfConnectDatabase Then
		'エラーログ
		Call asOutputLogTxt("asMain", "ajax.asp", "", "DB接続エラー")
		Response.End
	End If

	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------
	apintReqJyoken = CInt(Request("hidJyoken"))		'検索条件【1:年度 2:月度 3:日】
	apstrReqFromY  = Request("TaisyoFrom_Year")		'対象年FROM
	apstrReqFromM  = Request("TaisyoFrom_Month")	'対象月FROM
	apstrReqFromD  = Request("TaisyoFrom_Day")		'対象日FROM
	apstrReqToY    = Request("TaisyoTo_Year")		'対象年TO
	apstrReqToM    = Request("TaisyoTo_Month")		'対象月TO
	apstrReqToD    = Request("TaisyoTo_Day")		'対象日TO

	select case Session("PROCID") 
	case P_CON_PROGRAM_ID_SVR
		apstrSelKigyoCd	 = "0"
	case else
		apstrSelKigyoCd	 = Request("selKigyoList")		'引継選択企業CD
	end select
	
	if Cstr(Session("Wk_ComType")) = CON_TENPO then
		apstrTenpoData	 = afGetHyoujijun()
	else
		apstrTenpoData	 = Request("selTenpoList")		'引継選択店舗ｾｯﾄ
	end if

	'分析グループセレクトボックス変更時処理
	Select Case Cint(Request("processing"))
	Case P_CON_PHASE_LOADTENPOSELECT
		Call asLoadTenpoSelect()
	Case P_CON_PHASE_LOADBUNSEKISELECT
		Call asLoadBunsekiSelect()
	End Select

	'----------------------------------------------
	'　対象期間、ヘッダ文字列を設定
	'----------------------------------------------
	apstrReqHeader = ""
	Select Case apintReqJyoken
		Case 1	'年度指定
			apstrReqDateFrom = apstrReqFromY
			apstrReqDateTo   = apstrReqToY
			apstrReqHeader   = apstrReqHeader & apstrReqFromY & "年度 ～ "
			apstrReqHeader   = apstrReqHeader & apstrReqToY   & "年度"
		Case 2	'年月度指定
			apstrReqDateFrom = apstrReqFromY & "/" & apstrReqFromM
			apstrReqDateTo   = apstrReqToY & "/" & apstrReqToM
			apstrReqHeader   = apstrReqHeader & apstrReqFromY & "年" & apstrReqFromM & "月度 ～ "
			apstrReqHeader   = apstrReqHeader & apstrReqToY   & "年" & apstrReqToM   & "月度"
		Case 3	'年月日指定
			apstrReqDateFrom = apstrReqFromY & "/" & apstrReqFromM & "/" & apstrReqFromD
			apstrReqDateTo   = apstrReqToY & "/" & apstrReqToM & "/" & apstrReqToD
			apstrReqHeader   = apstrReqHeader & apstrReqFromY & "年"
			apstrReqHeader   = apstrReqHeader & apstrReqFromM & "月"
			apstrReqHeader   = apstrReqHeader & apstrReqFromD & "日"
			apstrReqHeader = apstrReqHeader & " ～ "
			apstrReqHeader = apstrReqHeader & apstrReqToY & "年"
			apstrReqHeader = apstrReqHeader & apstrReqToM & "月"
			apstrReqHeader = apstrReqHeader & apstrReqToD & "日"
	End Select
	
	Select Case Cint(Request("rdoDateKikan"))
	Case P_CON_KIKAN_TANJITU
		apstrReqDateTo = apstrReqDateFrom
	End Select

	'----------------------------------------------
	'　売上基本マスタの存在チェック
	'----------------------------------------------
	select case cint(Request("processing"))
    case P_CON_PHASE_HIKAKU_JIKANTAI,P_CON_PHASE_HIKAKU_JIKAN
		If Not afCheckUriageKihonMaster() Then
			Call cfCloseDatabase
			Response.End
		End If
	end select

    '----------------------------------------------
	'　売上基本マスタの分析金額取得
	'----------------------------------------------
	If Not afGetBunsekiKingaku() Then
		Call cfCloseDatabase
		Response.End
	End If

	Select Case Cint(Request("processing"))
	Case P_CON_PHASE_HIKAKU_NIKKEI,P_CON_PHASE_HIKAKU_JIKANTAI,P_CON_PHASE_HIKAKU_JIKAN,P_CON_PHASE_HIKAKU_BUMON,P_CON_PHASE_HIKAKU_MENU
		'年度、月度From-Toが同じ場合、明細表示はひとつにする
		If apstrReqDateFrom = apstrReqDateTo Then
			apstrReqHeader = Left(apstrReqHeader,Instr(apstrReqHeader,"～")-1)

			Select Case apintReqJyoken
			Case 3 '年月日指定
					'FROM、TOが同じ場合、曜日も表示
					apstrReqHeader = apstrReqHeader & "(" & WeekdayName(Weekday(apstrReqDateFrom),True) & ")"
			end select
		End if
	
		Call asCreateHtml_Meisai()
	End Select

	'DB接続解除
	Call cfCloseDatabase

'************************************************************************
'*	関数名	  : asLoadTenpoSelect
'*	機能概要  : 分析グループ変更時の店舗選択肢を生成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.11.8.1 新規作成 by 田坂
'*			  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
Sub asLoadTenpoSelect()
    dim xSql
	Dim xTempCnt
	Dim xTempTbl()
'    dim xResult
	'オプション配列
	' 列0:店舗インデックス
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	' 列3:OPTIONのID名
	Dim xintOptionIdx
	Dim xarrOptionTbl()
	Dim xIdx

	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     T.表示企業CD"
	xSql = xSql & "     , T.表示店舗CD"
	xSql = xSql & "     , T.表示名称"
	xSql = xSql & "     , T.表示順 "
	xSql = xSql & " FROM"
	Select Case Session("PROCID")
	Case P_CON_PROGRAM_ID_HONBU
		xSql = xSql & "  MT_店舗選択表示 T"
	Case P_CON_PROGRAM_ID_SEE
		xSql = xSql & "  MT_店舗選択表示_See T"
	Case P_CON_PROGRAM_ID_SOR
		xSql = xSql & "  MT_店舗選択表示_Sor T"
	Case P_CON_PROGRAM_ID_SVR
		xSql = xSql & "  MT_店舗選択表示_Svr T"
	End Select
	If Request("selBunsekiGroup") <> "NOSELECT" Then
		xSql = xSql & "     INNER JOIN ( "
		xSql = xSql & "         MT_分析ｸﾞﾙｰﾌﾟ B"
		xSql = xSql & "             INNER JOIN MT_分析ｸﾞﾙｰﾌﾟ設定 BS "
		xSql = xSql & "                 ON B.企業CD = BS.企業CD "
		xSql = xSql & "                 AND B.分析ｸﾞﾙｰﾌﾟCD = BS.分析ｸﾞﾙｰﾌﾟCD"
		xSql = xSql & "     ) "
		xSql = xSql & "         ON T.表示企業CD = B.企業CD "
		xSql = xSql & "         AND T.表示店舗CD = BS.店舗CD "
	End If
	xSql = xSql & " WHERE"
	xSql = xSql & "     T.ﾛｸﾞｵﾝ企業CD = " & Session("wk_ComCD")

	Select Case Session("PROCID")
	Case P_CON_PROGRAM_ID_SVR
		xSql = xSql & "   AND T.ﾛｸﾞｵﾝﾕｰｻﾞID = '" & Session("LogonId") & "'"
	End Select
	xSql = xSql & "     AND T.表示切替日 >= '" & Request("hidKintnDay") & "'"
	If Request("hidSelKigyoCd") <> "0" Then
		xSql = xSql & "   AND T.表示企業CD = " & Request("hidSelKigyoCd")
	End If
	xSql = xSql & "     AND T.表示店舗区分 = 0 "
	If Request("selBunsekiGroup") <> "NOSELECT" Then
		xSql = xSql & "     AND T.表示企業CD = " & Left(Request("selBunsekiGroup"),8)
		xSql = xSql & "     AND B.分析ｸﾞﾙｰﾌﾟCD = " & Right(Request("selBunsekiGroup"),4)
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     T.表示順"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("asLoadTenpoSelect", "ajax.asp", xSql, "")
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' オプション生成用の配列を作成
	'--------------------------------------------------------
	Dim xSelectedFlag
	xintOptionIdx = -1
	xSelectedFlag = False

	'選択無し行を作成
	xintOptionIdx = xintOptionIdx + 1
	Redim xarrOptionTbl(3, xintOptionIdx)
	xarrOptionTbl(0, xintOptionIdx) = "0"
	xarrOptionTbl(1, xintOptionIdx) = "全ての店舗"
	xarrOptionTbl(2, xintOptionIdx) = "0"
	xarrOptionTbl(3, xintOptionIdx) = "idTenpoSelectoeOption_0"

	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xintOptionIdx = xintOptionIdx + 1
			Redim Preserve xarrOptionTbl(3, xintOptionIdx)
			xarrOptionTbl(0, xintOptionIdx) = xTempTbl(3, xIdx)
			xarrOptionTbl(1, xintOptionIdx) = xTempTbl(2, xIdx)
			xarrOptionTbl(3, xintOptionIdx) = "idTenpoSelectoeOption_" & xTempTbl(3, xIdx)
		Next
	End If
	
	'最初の行を初期選択
	xarrOptionTbl(2, 0) = "1"
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If xintOptionIdx <> -1 Then
		For xIdx = 0 To UBound(xarrOptionTbl, 2)
%>
<option id="<%= xarrOptionTbl(3, xIdx)%>" value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%></option>
<%
		Next
	End If
End Sub

'************************************************************************
'*	関数名	  : asLoadBunsekiSelect
'*	機能概要  : 企業変更時の分析グループ選択肢を生成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.11.8.1 新規作成 by 田坂
'************************************************************************
Sub asLoadBunsekiSelect()
    dim xSql
	Dim xTempCnt
	Dim xTempTbl()

	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT DISTINCT"
	xSql = xSql & "     RIGHT ('0000000' + CONVERT(VARCHAR, B.企業CD), 8) + "
	xSql = xSql & "     RIGHT ('000' + CONVERT(VARCHAR, B.分析ｸﾞﾙｰﾌﾟCD), 4)"
	xSql = xSql & "     , B.分析ｸﾞﾙｰﾌﾟ名称 "
	xSql = xSql & " FROM"
	xSql = xSql & "     MT_分析ｸﾞﾙｰﾌﾟ B "
	xSql = xSql & "     INNER JOIN MT_分析ｸﾞﾙｰﾌﾟ設定 BS "
	xSql = xSql & "         ON B.企業CD = BS.企業CD "
	xSql = xSql & "         AND B.分析ｸﾞﾙｰﾌﾟCD = BS.分析ｸﾞﾙｰﾌﾟCD "

	'店舗絞込み
	xSql = xSql & "		INNER JOIN ("
	xSql = xSql &		cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, "", 0, 0)
	xSql = xSql & "		) WK_選択店舗 "
	xSql = xSql & "			ON BS.企業CD = WK_選択店舗.企業CD "
	xSql = xSql & "			AND BS.店舗CD = WK_選択店舗.店舗CD "

	if Request("hidSelKigyoCd") = "undefined" then
		Select Case Session("PROCID")
		Case P_CON_PROGRAM_ID_HONBU
			xSql = xSql & " WHERE"
			xSql = xSql & "     B.企業CD = " & Session("wk_ComCD")
		End Select
	else
		xSql = xSql & " WHERE"
		xSql = xSql & "     B.企業CD IN (" & Request("hidSelKigyoCd") & ")"
	end if

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("asLoadBunsekiSelect", "ajax.asp", xSql, "")
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

%>
	<select id="selBunsekiGroup" class="sel_100per">
		<%Call csMakeList(xTempTbl, 0, 1, Null, True, xTempCnt)%>
	</select>
<%
End Sub

'************************************************************************
'*  関数名　　: asCreateHtml_Meisai
'*  機能概要　: 明細HTML生成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.11.8.1 新規作成 by 田坂
'*			  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
Sub asCreateHtml_Meisai()
	Dim xIdx
	Dim xIdx2

	Dim xHeader()
	Dim xHeaderCount

	Dim xMeisai1()
	Dim xMeisai2()
	Dim xMeisai3()
	Dim xMeisai4()
	Dim xMeisaiColor1()
	Dim xMeisaiColor2()
	Dim xMeisaiColor3()
	Dim xMeisaiColor4()

	'-------------------------------------------------------
	'横軸取得
	'-------------------------------------------------------
	if not afGetTitle(xHeader,xHeaderCount) then
		exit Sub
	end if

	'-------------------------------------------------------
	'明細部取得
	'-------------------------------------------------------
	Select Case Cint(Request("processing"))
	Case P_CON_PHASE_HIKAKU_NIKKEI
		if not afGetMeisai(xHeader,xHeaderCount,xMeisai1,"") then
			exit Sub
		end if
		Call asGetColorData(xMeisai1,xMeisaiColor1,xHeaderCount)
	Case P_CON_PHASE_HIKAKU_JIKANTAI,P_CON_PHASE_HIKAKU_JIKAN
		if not afGetMeisai(xHeader,xHeaderCount,xMeisai1,"客単価") then
			exit Sub
		end if
		if not afGetMeisai(xHeader,xHeaderCount,xMeisai2,"組数") then
			exit Sub
		end if
		if not afGetMeisai(xHeader,xHeaderCount,xMeisai3,"客数") then
			exit Sub
		end if
		if not afGetMeisai(xHeader,xHeaderCount,xMeisai4,"金額") then
			exit Sub
		end if
		Call asGetColorData(xMeisai1,xMeisaiColor1,xHeaderCount)
		Call asGetColorData(xMeisai2,xMeisaiColor2,xHeaderCount)
		Call asGetColorData(xMeisai3,xMeisaiColor3,xHeaderCount)
		Call asGetColorData(xMeisai4,xMeisaiColor4,xHeaderCount)
	Case P_CON_PHASE_HIKAKU_BUMON,P_CON_PHASE_HIKAKU_MENU
		if not afGetMeisai(xHeader,xHeaderCount,xMeisai1,"数量") then
			exit Sub
		end if
		if not afGetMeisai(xHeader,xHeaderCount,xMeisai2,"売価金額") then
			exit Sub
		end if
		Call asGetColorData(xMeisai1,xMeisaiColor1,xHeaderCount)
		Call asGetColorData(xMeisai2,xMeisaiColor2,xHeaderCount)
	End Select

	Dim xHikakuTaishou	'比較対象
	Dim xTaishouYoubi	'対象曜日
    Dim xHoliday_UriageHikakuSettei		'祝日売上比較設定
	Dim xHyoujijun		'表示順
	Dim xTitle
    Dim xBunsekiKingakuName '分析金額表示名称

	'比較対象
	Select Case Cint(Request("rdoHikakuTaishou"))
	Case P_CON_HIKAKUTAISHOU_TENPO
		xHikakuTaishou = "店舗"
	Case P_CON_HIKAKUTAISHOU_HIDUKE
		xHikakuTaishou = "日付"
	End Select

	'対象曜日
	Select Case Cint(Request("hidJyoken"))
	Case P_CON_DATEJOUKEN_NITI
		if Request("Youbi_niti") then
			xTaishouYoubi = "日"
		end if
		if Request("Youbi_getu") then
			if len(xTaishouYoubi) then
				xTaishouYoubi = xTaishouYoubi & "、"
			end if
			xTaishouYoubi = xTaishouYoubi & "月"
		end if
		if Request("Youbi_ka") then
			if len(xTaishouYoubi) then
				xTaishouYoubi = xTaishouYoubi & "、"
			end if
			xTaishouYoubi = xTaishouYoubi & "火"
		end if
		if Request("Youbi_sui") then
			if len(xTaishouYoubi) then
				xTaishouYoubi = xTaishouYoubi & "、"
			end if
			xTaishouYoubi = xTaishouYoubi & "水"
		end if
		if Request("Youbi_moku") then
			if len(xTaishouYoubi) then
				xTaishouYoubi = xTaishouYoubi & "、"
			end if
			xTaishouYoubi = xTaishouYoubi & "木"
		end if
		if Request("Youbi_kin") then
			if len(xTaishouYoubi) then
				xTaishouYoubi = xTaishouYoubi & "、"
			end if
			xTaishouYoubi = xTaishouYoubi & "金"
		end if
		if Request("Youbi_do") then
			if len(xTaishouYoubi) then
				xTaishouYoubi = xTaishouYoubi & "、"
			end if
			xTaishouYoubi = xTaishouYoubi & "土"
		end if
        if Request("Youbi_Holiday") then
			if len(xTaishouYoubi) then
				xTaishouYoubi = xTaishouYoubi & "、"
			end if
			xTaishouYoubi = xTaishouYoubi & "祝"
		end if
        if Request("Youbi_Before_Holiday") then
			if len(xTaishouYoubi) then
				xTaishouYoubi = xTaishouYoubi & "、"
			end if
			xTaishouYoubi = xTaishouYoubi & "祝前"
		end if
		
		If xTaishouYoubi = "" then
			xTaishouYoubi = "全て"
		End If

        '祝日売上比較設定
        Select Case cfTryCLng(Request("rdoHoliday_HikakuSettei"),P_CON_HOLIDAY_INCLUDE)
	    Case P_CON_HOLIDAY_INCLUDE
	    	xHoliday_UriageHikakuSettei = "祝日の売上を含める"
	    Case P_CON_HOLIDAY_NOT_INCLUDE
	    	xHoliday_UriageHikakuSettei = "祝日の売上を含めない"
	    End Select
	end select
	
	'表示順
	Select Case Cint(Request("rdoHikakuTaishou"))
	Case P_CON_HIKAKUTAISHOU_TENPO
		Select Case Cint(Request("rdoHyoujijun"))
		Case P_CON_HYOUJIJUN_JUNURI
			xHyoujijun = "金額"
		Case P_CON_HYOUJIJUN_YOSAN
			xHyoujijun = "予算"
		Case P_CON_HYOUJIJUN_KYAKUSU
			xHyoujijun = "客数"
		Case P_CON_HYOUJIJUN_KYAKUSUYOSAN
			xHyoujijun = "客数予算"
		Case P_CON_HYOUJIJUN_GYOUTAICD
			xHyoujijun = "業態CD"
		Case P_CON_HYOUJIJUN_TIKUCD
			xHyoujijun = "地区CD"
		Case P_CON_HYOUJIJUN_TENPOCD
			xHyoujijun = "店舗CD"
		End Select
	Case P_CON_HIKAKUTAISHOU_HIDUKE
		xHyoujijun = "日付"
	End Select
	
	'タイトル
	Select Case Cint(Request("processing"))
	Case P_CON_PHASE_HIKAKU_NIKKEI
		xTitle = "日計"
	Case P_CON_PHASE_HIKAKU_JIKANTAI
		xTitle = "時間帯"
	Case P_CON_PHASE_HIKAKU_JIKAN
		xTitle = "時間"
	Case P_CON_PHASE_HIKAKU_BUMON
		xTitle = "部門"
	Case P_CON_PHASE_HIKAKU_MENU
		xTitle = "メニュー"
	End Select

    '分析金額
    select case Cint(apIntBunsekiKingaku)
	case 0
		xBunsekiKingakuName = "総売上(税込)" 
	case 1
		xBunsekiKingakuName = "総売上(税抜)"
	case 2
		xBunsekiKingakuName = "純売上(税込)"
	case 3
		xBunsekiKingakuName = "純売上(税抜)"
	end select
	
%>
<br />
<div class="divMeisaiFrame">
    <table>
        <tr>
            <td>対象期間</td>
            <td>&nbsp;&nbsp;：&nbsp;&nbsp;</td>
            <td><%=apstrReqHeader%></td>
        </tr>
        <tr>
            <td>比較対象</td>
            <td>&nbsp;&nbsp;：&nbsp;&nbsp;</td>
            <td style="width:270px;"><%=xHikakuTaishou%></td>
<%
		select case cint(Request("hidJyoken"))
		case P_CON_DATEJOUKEN_NITI
%>
            <td>対象曜日</td>
            <td>&nbsp;&nbsp;：&nbsp;&nbsp;</td>
            <td style="width:240px;"><%=xTaishouYoubi%></td>
        </tr>
        <tr>
            <td>祝日売上比較設定</td>
            <td>&nbsp;&nbsp;：&nbsp;&nbsp;</td>
            <td><% cwStr(xHoliday_UriageHikakuSettei) %></td>
<%
		end select
%>
        </tr>
        <tr>
            <td>表示順</td>
            <td>&nbsp;&nbsp;：&nbsp;&nbsp;</td>
            <td><%=xHyoujijun%></td>
        </tr>
    </table>
	<br/>
	<span class="MinColor">　　　　　　</span>&nbsp;&nbsp;：&nbsp;&nbsp;各行の最小値&nbsp;&nbsp;&nbsp;&nbsp;
	<span class="MaxColor">　　　　　　</span>&nbsp;&nbsp;：&nbsp;&nbsp;各行の最大値&nbsp;&nbsp;&nbsp;&nbsp;
    <span style="color:red;font-weight:bold;">&nbsp;&nbsp;&nbsp;&nbsp;※検索条件の金額は<%=xBunsekiKingakuName%>で表示しています。</span>
</div>
<br/>

<!-- 明細 -->
	<table class="tbl_radius tbl_shadow tbl_center tableMeisai" id="divMeisaiTable">
        <thead>
	        <tr>
				<td>■<%=xTitle%>比較</td>
	        </tr>
			<tr>
			<td>
<%
			select case cint(Request("processing"))
			case P_CON_PHASE_HIKAKU_JIKANTAI,P_CON_PHASE_HIKAKU_JIKAN
%>
        		<input type="radio" name="rdoHyoujiKoumoku" id="rdoHyoujiKoumoku_0" value="0" checked="checked"/>
        		<label for="rdoHyoujiKoumoku_0">客単価</label>
        		<input type="radio" name="rdoHyoujiKoumoku" id="rdoHyoujiKoumoku_1" value="1"/>
        		<label for="rdoHyoujiKoumoku_1">組数</label>
        		<input type="radio" name="rdoHyoujiKoumoku" id="rdoHyoujiKoumoku_2" value="2"/>
        		<label for="rdoHyoujiKoumoku_2">客数</label>
        		<input type="radio" name="rdoHyoujiKoumoku" id="rdoHyoujiKoumoku_3" value="3"/>
        		<label for="rdoHyoujiKoumoku_3">金額</label>
<%
			case P_CON_PHASE_HIKAKU_BUMON,P_CON_PHASE_HIKAKU_MENU
%>
        		<input type="radio" name="rdoHyoujiKoumoku" id="rdoHyoujiKoumoku_0" value="0" checked="checked"/>
        		<label for="rdoHyoujiKoumoku_0">数量</label>
        		<input type="radio" name="rdoHyoujiKoumoku" id="rdoHyoujiKoumoku_1" value="1"/>
        		<label for="rdoHyoujiKoumoku_1">金額</label>
<%
			end select
%>
			</td>
			</tr>
        </thead>
    </table>

	<table class="tbl_radius tbl_shadow tbl_center tableMeisai">
        <thead>
	        <tr>
	            <td class="cell_header cell_center" colspan="2"></td>
<%
			Dim xTitleColumnIdx
			if cint(Request("hidJyoken")) = P_CON_DATEJOUKEN_NITI and Cint(Request("rdoHikakuTaishou")) = P_CON_HIKAKUTAISHOU_HIDUKE then
				xTitleColumnIdx = 1
			else
				xTitleColumnIdx = 0
			end if

			For xIdx = 0 to xHeaderCount - 1
%>
	            <td nowrap class="cell_header cell_center rdoHyoujiKoumoku_0 col<%=xIdx%>"><% = xHeader(xTitleColumnIdx,xIdx) %> <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" id="col<%=xIdx%>" class="img_button imgClose col<%=xIdx%>" alt="閉じる"/></td>
	            <td nowrap class="cell_header cell_center rdoHyoujiKoumoku_1 td_nodisp col<%=xIdx%>"><% = xHeader(xTitleColumnIdx,xIdx) %> <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" id="col<%=xIdx%>" class="img_button imgClose col<%=xIdx%>" alt="閉じる"/></td>
<%
				select case cint(Request("processing"))
				case P_CON_PHASE_HIKAKU_JIKANTAI,P_CON_PHASE_HIKAKU_JIKAN
%>
	            <td nowrap class="cell_header cell_center rdoHyoujiKoumoku_2 td_nodisp col<%=xIdx%>"><% = xHeader(xTitleColumnIdx,xIdx) %> <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" id="col<%=xIdx%>" class="img_button imgClose col<%=xIdx%>" alt="閉じる"/></td>
	            <td nowrap class="cell_header cell_center rdoHyoujiKoumoku_3 td_nodisp col<%=xIdx%>"><% = xHeader(xTitleColumnIdx,xIdx) %> <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" id="col<%=xIdx%>" class="img_button imgClose col<%=xIdx%>" alt="閉じる"/></td>
<%
				end select
			Next
%>
            </tr>
        </thead>
        <tbody id="tbodyMeisai">
<%

			For xIdx = 0 to ubound(xMeisai1,2)
%>
	        <tr class="row<%=xIdx%>">
	            <td class="cell_left meisai_Title tdMeisai"><% = xMeisai1(0,xIdx) %></td>
				<td class="rowClose tdMeisai"><img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" id="row<%=xIdx%>" class="img_button imgClose" alt="閉じる"/></td>
<%
				For xIdx2 = 0 to xHeaderCount - 1
					select case cint(Request("processing"))
					case P_CON_PHASE_HIKAKU_NIKKEI
%>
						<td class="cell_right rdoHyoujiKoumoku_0 row<%=xIdx%> col<%=xIdx2%> tdMeisai <%=xMeisaiColor1(xIdx2+2,xIdx)%>"><%=afFormatNumber(xMeisai1(xIdx2+2,xIdx),0)%></td>
<%
					case P_CON_PHASE_HIKAKU_JIKANTAI,P_CON_PHASE_HIKAKU_JIKAN
%>
						<td class="cell_right rdoHyoujiKoumoku_0 row<%=xIdx%> col<%=xIdx2%> tdMeisai <%=xMeisaiColor1(xIdx2+2,xIdx)%>"><%=afFormatNumber(xMeisai1(xIdx2+2,xIdx),0)%></td>
						<td class="cell_right rdoHyoujiKoumoku_1 row<%=xIdx%> td_nodisp col<%=xIdx2%> tdMeisai <%=xMeisaiColor2(xIdx2+2,xIdx)%>"><%=afFormatNumber(xMeisai2(xIdx2+2,xIdx),0)%></td>
						<td class="cell_right rdoHyoujiKoumoku_2 row<%=xIdx%> td_nodisp col<%=xIdx2%> tdMeisai <%=xMeisaiColor3(xIdx2+2,xIdx)%>"><%=afFormatNumber(xMeisai3(xIdx2+2,xIdx),0)%></td>
						<td class="cell_right rdoHyoujiKoumoku_3 row<%=xIdx%> td_nodisp col<%=xIdx2%> tdMeisai <%=xMeisaiColor4(xIdx2+2,xIdx)%>"><%=afFormatNumber(xMeisai4(xIdx2+2,xIdx),0)%></td>
<%
					case P_CON_PHASE_HIKAKU_BUMON,P_CON_PHASE_HIKAKU_MENU
%>
						<td class="cell_right rdoHyoujiKoumoku_0 row<%=xIdx%> col<%=xIdx2%> tdMeisai <%=xMeisaiColor1(xIdx2+2,xIdx)%>"><%=afFormatNumber(xMeisai1(xIdx2+2,xIdx),0)%></td>
						<td class="cell_right rdoHyoujiKoumoku_1 row<%=xIdx%> td_nodisp col<%=xIdx2%> tdMeisai <%=xMeisaiColor2(xIdx2+2,xIdx)%>"><%=afFormatNumber(xMeisai2(xIdx2+2,xIdx),0)%></td>
<%
					end select
				
				Next
%>
				<td>&nbsp;&nbsp;</td>
            </tr>
<%
			Next
%>
        </tbody>
    </table>

<script type="text/javascript">
	//=================================================
	// 画面ロード時
	//=================================================
	$(function () {

		//表示項目制御
		$(".rdoHyoujiKoumoku_1").hide();
		$(".rdoHyoujiKoumoku_2").hide();
		$(".rdoHyoujiKoumoku_3").hide();

		//------------------------------------------------
		// 閉じるボタン押下処理
		//------------------------------------------------
		$(".imgClose").click(function () {
			var tempId

			tempId = $(this).attr("id");

			$("." + tempId).hide();
			$("." + tempId).removeClass("rdoHyoujiKoumoku_0");
			$("." + tempId).removeClass("rdoHyoujiKoumoku_1");
			$("." + tempId).removeClass("rdoHyoujiKoumoku_2");
			$("." + tempId).removeClass("rdoHyoujiKoumoku_3");

		});

		//------------------------------------------------
		// 表示項目ラジオボタン押下処理
		//------------------------------------------------
		$("input[name=rdoHyoujiKoumoku]").click(function () {

			$(".rdoHyoujiKoumoku_0").hide();
			$(".rdoHyoujiKoumoku_1").hide();
			$(".rdoHyoujiKoumoku_2").hide();
			$(".rdoHyoujiKoumoku_3").hide();

			$(".rdoHyoujiKoumoku_" + $(this).val()).show();
			
		});
		
	})
</script>
<%
End Sub

'************************************************************************
'*	関数名	  : afGetTitle
'*	機能概要  : タイトル横軸取得
'*	引数	  : rHeader
'*	　　	  : rHeaderCount
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.11.8.1 新規作成 by 田坂
'************************************************************************
Function afGetTitle(ByRef rHeader(),ByRef rHeaderCount)
	Dim xSql

	afGetTitle = false

	select case cint(Request("rdoHikakuTaishou"))
	case P_CON_HIKAKUTAISHOU_TENPO
		xSql = ""
		xSql = xSql & " SELECT"
		xSql = xSql & "     M.店舗名称"
		xSql = xSql & "     , RIGHT ('0000000' + CONVERT(VARCHAR, M.企業CD), 8) + RIGHT ('000' + CONVERT(VARCHAR, M.店舗CD), 4) ヘッダキー"
		xSql = xSql & "     , M.業態CD"
		xSql = xSql & "     , M.地区CD"
		xSql = xSql & "     , U2.金額"
		xSql = xSql & "     , U2.客数"
		xSql = xSql & "     , Y2.予算"
		xSql = xSql & "     , Y2.客数予算"
	
		'テーブル結合
		xSql = xSql & afMakeSql_Join

		'検索条件
		xSql = xSql & afMakeSql_Where()

		xSql = xSql & " GROUP BY"
		xSql = xSql & "     M.店舗名称"
		xSql = xSql & "     , M.企業CD"
		xSql = xSql & "     , M.店舗CD"
		xSql = xSql & "     , M.業態CD"
		xSql = xSql & "     , M.地区CD "
		xSql = xSql & "     , U2.金額 "
		xSql = xSql & "     , U2.客数 "
		xSql = xSql & "     , Y2.予算"
		xSql = xSql & "     , Y2.客数予算"
		select case cint(Request("processing"))
		case P_CON_PHASE_HIKAKU_JIKAN
			xSql = xSql & "     , MU.分析時間単位"
			xSql = xSql & "     , MG.分析時間単位"
		end select

		xSql = xSql & afMakeSql_Having()

		xSql = xSql & " ORDER BY"
		select case cint(Request("rdoHyoujijun"))
		case P_CON_HYOUJIJUN_JUNURI
			xSql = xSql & "     U2.金額 DESC,"
		case P_CON_HYOUJIJUN_YOSAN
			xSql = xSql & "     Y2.予算 DESC,"
		case P_CON_HYOUJIJUN_KYAKUSU
			xSql = xSql & "     U2.客数 DESC,"
		case P_CON_HYOUJIJUN_KYAKUSUYOSAN
			xSql = xSql & "     Y2.客数予算 DESC,"
		case P_CON_HYOUJIJUN_GYOUTAICD
			xSql = xSql & "      M.業態CD,"
		case P_CON_HYOUJIJUN_TIKUCD
			xSql = xSql & "      M.地区CD,"
		end select
		xSql = xSql & "      CASE M.企業CD WHEN " & Session("wk_ComCD") & " THEN 0 ELSE M.企業CD END"
		xSql = xSql & "      ,M.店舗CD"

    case P_CON_HIKAKUTAISHOU_HIDUKE
		Dim xTempTable
		Dim xTempcolumn

		xTempTable = afGetTargetTable
		xTempcolumn = afGetHidukeXColumn

		xSql = ""
		xSql = xSql & " SELECT DISTINCT"
		xSql = xSql & "     " & xTempcolumn
		select case cint(Request("hidJyoken"))
		case P_CON_DATEJOUKEN_NITI
			xSql = xSql & "     ," & xTempcolumn & " + '(' + LEFT (DATENAME(WEEKDAY, A.売上日), 1) + ')'"
		end select

		'テーブル結合
		xSql = xSql & afMakeSql_Join

		'検索条件
		xSql = xSql & afMakeSql_Where()

		xSql = xSql & " GROUP BY"
		xSql = xSql & "     " & xTempcolumn
		xSql = xSql & "     , U2.金額 "
		xSql = xSql & "     , U2.客数 "
		xSql = xSql & "     , Y2.予算"
		xSql = xSql & "     , Y2.客数予算"
		
		xSql = xSql & afMakeSql_Having()
		
		xSql = xSql & " ORDER BY"
		xSql = xSql & "     " & xTempcolumn

    end select

    
	'SQL実行
	Select Case cfMkArraySearchData(xSql, rHeaderCount, rHeader, False)
	Case SQL_NG
	    Call asOutputLogTxt("afGetTitle", "axax.asp", xSql, "")
	    asErrorHTML(P_CON_ERR_DATABASE_ERROR)
	    Exit Function
	Case SQL_DATA_NONE
	    asErrorHTML(P_CON_ERR_NODATA)
	    Exit Function
	End Select


	afGetTitle = true
End Function

'************************************************************************
'*	関数名	  : afGetMeisai
'*	機能概要  : 明細取得
'*	引数	  : rHeader
'*	　　	  : rHeaderCount
'*	　　	  : rMeisai
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.11.8.1 新規作成 by 田坂
'************************************************************************
Function afGetMeisai(ByRef rHeader(),ByRef rHeaderCount,ByRef rMeisai(),ByVal vHikakuKoumoku)
	Dim xSql
	Dim xIdx
	Dim xTempCount

	xSql = ""
	Select Case Cint(Request("processing"))
	Case P_CON_PHASE_HIKAKU_NIKKEI
		Dim xNikkeiSelectItem()
		if not afGetNikkeiSelectItem(xNikkeiSelectItem) then
			exit function
		end if

		For xIdx = 0 To UBound(xNikkeiSelectItem, 2)
			if len(xSql) then
				xSql = xSql & " UNION ALL "			
			end if
			xSql = xSql & afMakeSql(rHeader,rHeaderCount,xNikkeiSelectItem(1, xIdx))
		Next
	Case P_CON_PHASE_HIKAKU_JIKANTAI,P_CON_PHASE_HIKAKU_JIKAN,P_CON_PHASE_HIKAKU_BUMON,P_CON_PHASE_HIKAKU_MENU
		xSql = afMakeSql(rHeader,rHeaderCount,vHikakuKoumoku)
	End Select


	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCount, rMeisai, False)
	Case SQL_NG
		Call asOutputLogTxt("afGetData", "axax.asp", xSql, "")
		asErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Exit Function
	End Select


	afGetMeisai = true

End Function

'************************************************************************
'*	関数名	  : afMakeSql
'*	機能概要  : Sql文生成
'*	引数	  : 無し
'*	戻り値    : Sql文
'*	備考	  :
'*	更新履歴  : Rev.11.8.1 新規作成 by 田坂
'*            : Rev 12.5.14 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Function afMakeSql(ByRef rHeader(),ByRef rHeaderCount,ByVal vHikakuKoumoku)
	Dim xSql
	Dim xIdx
	Dim xIdx2
	Dim xIdx3
	Dim xIdx4

	Dim xTempcolumn
	Dim xHeaderIdx
	
	xTempcolumn = afGetHidukeXColumn

	xSql = ""
	
	xSql = xSql & " SELECT"
	xSql = xSql & "     タイトル"
	xSql = xSql & "     ,MIN(ブレイク用)"
	For xHeaderIdx = 0 To rHeaderCount -1
		select case cint(Request("rdoHikakuTaishou"))
		case P_CON_HIKAKUTAISHOU_TENPO
			xSql = xSql & "     , ISNULL(MAX([" & rHeader(1,xHeaderIdx) & "]),0) AS '" & rHeader(1,xHeaderIdx) & "'"
		case P_CON_HIKAKUTAISHOU_HIDUKE
			select case cint(Request("hidJyoken"))
			case P_CON_DATEJOUKEN_NITI
				xSql = xSql & "     , ISNULL(MAX([" & rHeader(0,xHeaderIdx) & "]),0) AS '" & rHeader(1,xHeaderIdx) & "'"
			case else
				xSql = xSql & "     , ISNULL(MAX([" & rHeader(0,xHeaderIdx) & "]),0) AS '" & rHeader(0,xHeaderIdx) & "'"
			end select
		end select
	Next
	xSql = xSql & " FROM"
	xSql = xSql & "     ("
	
	xSql = xSql & " SELECT"
	select case cint(Request("processing"))
	case P_CON_PHASE_HIKAKU_NIKKEI
		xSql = xSql & "     '" & vHikakuKoumoku & "' タイトル"
		xSql = xSql & "     , '' ブレイク用"
	case P_CON_PHASE_HIKAKU_JIKANTAI
		xSql = xSql & "     ISNULL(JG.時間帯名称, J.時間帯名称) タイトル"
		xSql = xSql & "     , ISNULL(JG.出力順, J.出力順) ブレイク用"
	case P_CON_PHASE_HIKAKU_JIKAN
		xSql = xSql & "     RIGHT ('0' + CONVERT(VARCHAR, A.時間), 2) + ':' + "
		xSql = xSql & "     RIGHT ('0' + CONVERT(VARCHAR, CASE ISNULL(MG.分析時間単位, MU.分析時間単位) "
		xSql = xSql & "         WHEN 0 THEN 0 "
		xSql = xSql & "         ELSE A.分 "
		xSql = xSql & "         END), 2) タイトル"
		xSql = xSql & "     , "
		xSql = xSql & "     RIGHT ('0' + CONVERT(VARCHAR, A.時間), 2) + ':' + "
		xSql = xSql & "     RIGHT ('0' + CONVERT(VARCHAR, CASE ISNULL(MG.分析時間単位, MU.分析時間単位) "
		xSql = xSql & "         WHEN 0 THEN 0 "
		xSql = xSql & "         ELSE A.分 "
		xSql = xSql & "         END), 2) ブレイク用"
	case P_CON_PHASE_HIKAKU_BUMON
		xSql = xSql & "      A.ﾒﾆｭｰ部門名称 タイトル"
		xSql = xSql & "      , RIGHT('000' + CONVERT(VARCHAR,MIN(A.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD)),4) + RIGHT('000' + CONVERT(VARCHAR,MIN(A.ﾒﾆｭｰ部門CD)),4) ブレイク用"
	case P_CON_PHASE_HIKAKU_MENU
		xSql = xSql & "      A.ﾒﾆｭｰ名称 タイトル"
		xSql = xSql & "      , RIGHT('000' + CONVERT(VARCHAR,MIN(A.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD)),4) + RIGHT('000' + CONVERT(VARCHAR,MIN(A.ﾒﾆｭｰ部門CD)),4) + RIGHT('0000000000000' + CONVERT(VARCHAR,MIN(A.ﾒﾆｭｰCD)),14) ブレイク用"
	end select
	select case cint(Request("rdoHikakuTaishou"))
	case P_CON_HIKAKUTAISHOU_TENPO
		xSql = xSql & "     , RIGHT ('0000000' + CONVERT(VARCHAR, M.企業CD), 8) + RIGHT ('000' + CONVERT(VARCHAR, M.店舗CD), 4) ヘッダキー"
	case P_CON_HIKAKUTAISHOU_HIDUKE
		xSql = xSql & "     ," & xTempcolumn & " ヘッダキー"
	end select

	select case cint(Request("processing"))
	case P_CON_PHASE_HIKAKU_NIKKEI
		Dim xNikkeiSelectItem()
		if not afGetNikkeiSelectItem(xNikkeiSelectItem) then
			exit function
		end if

		For xIdx = 0 To UBound(xNikkeiSelectItem, 2)
		    xSql = xSql & "     ,ISNULL(SUM(A." & xNikkeiSelectItem(1, xIdx) & "),0)" & xNikkeiSelectItem(1, xIdx)
		Next

	case P_CON_PHASE_HIKAKU_JIKANTAI,P_CON_PHASE_HIKAKU_JIKAN
		xSql = xSql & "     , ISNULL(ROUND(SUM(CASE ISNULL(MG.出力時間区分,MU.出力時間区分) WHEN 0 THEN A.S金額 ELSE A.O金額 END) / NULLIF(SUM(CASE ISNULL(MG.出力時間区分,MU.出力時間区分) WHEN 0 THEN A.S客数 ELSE A.O客数 END),0),0), 0) 客単価"
		xSql = xSql & "     , ISNULL(SUM(CASE ISNULL(MG.出力時間区分,MU.出力時間区分) WHEN 0 THEN A.S組数 ELSE A.O組数 END), 0) 組数"
		xSql = xSql & "     , ISNULL(SUM(CASE ISNULL(MG.出力時間区分,MU.出力時間区分) WHEN 0 THEN A.S客数 ELSE A.O客数 END), 0) 客数"
		xSql = xSql & "     , ISNULL(SUM(CASE ISNULL(MG.出力時間区分,MU.出力時間区分) WHEN 0 THEN A.S金額 ELSE A.O金額 END), 0) 金額"
	case P_CON_PHASE_HIKAKU_BUMON,P_CON_PHASE_HIKAKU_MENU
		xSql = xSql & "     , ISNULL(SUM(A.数量),0) 数量"
		xSql = xSql & "     , ISNULL(SUM(A.売価金額),0) 売価金額 "
	end select

	'テーブル結合
	xSql = xSql & afMakeSql_Join

	'検索条件			
	xSql = xSql & afMakeSql_Where()

	xSql = xSql & " GROUP BY"
	select case cint(Request("rdoHikakuTaishou"))
	case P_CON_HIKAKUTAISHOU_TENPO
		xSql = xSql & "     M.企業CD"
		xSql = xSql & "     , M.店舗CD"
	case P_CON_HIKAKUTAISHOU_HIDUKE
		xSql = xSql & "     " & xTempcolumn
	end select

	select case cint(Request("processing"))
	case P_CON_PHASE_HIKAKU_JIKANTAI
		xSql = xSql & "     , ISNULL(JG.時間帯名称, J.時間帯名称)"
		xSql = xSql & "     , ISNULL(JG.出力順, J.出力順)"
		xSql = xSql & "     , ISNULL(JG.開始時間, J.開始時間)"
		xSql = xSql & "     , ISNULL(JG.終了時間, J.終了時間)"
	case P_CON_PHASE_HIKAKU_JIKAN
		xSql = xSql & "     , A.時間"
		xSql = xSql & "     , CASE ISNULL(MG.分析時間単位, MU.分析時間単位) "
		xSql = xSql & "         WHEN 0 THEN 0 "
		xSql = xSql & "         ELSE A.分 "
		xSql = xSql & "         END"	
		xSql = xSql & "     , MG.分析時間単位"
		xSql = xSql & "     , MU.分析時間単位"
	case P_CON_PHASE_HIKAKU_BUMON
		xSql = xSql & "     , A.ﾒﾆｭｰ部門名称"
	case P_CON_PHASE_HIKAKU_MENU
		xSql = xSql & "     , A.ﾒﾆｭｰ名称"
	end select
	xSql = xSql & "     , U2.金額"
	xSql = xSql & "     , U2.客数"
	xSql = xSql & "     , Y2.予算"
	xSql = xSql & "     , Y2.客数予算"
	
	xSql = xSql & afMakeSql_Having()

	xSql = xSql & "     ) P PIVOT( "
	xSql = xSql & "         SUM(" & vHikakuKoumoku & ") FOR [ヘッダキー] IN ( "

	For xHeaderIdx = 0 To rHeaderCount -1
		select case cint(Request("rdoHikakuTaishou"))
		case P_CON_HIKAKUTAISHOU_TENPO
		xSql = xSql & "     [" & rHeader(1,xHeaderIdx) & "]"
		case P_CON_HIKAKUTAISHOU_HIDUKE
		xSql = xSql & "     [" & rHeader(0,xHeaderIdx) & "]"
		end select
		if xHeaderIdx <> rHeaderCount -1 then
			xSql = xSql & "     ,"
		end if
	Next
	xSql = xSql & "         )"
	xSql = xSql & "     ) AS PIVOT_TABLE "
	xSql = xSql & " GROUP BY"
	xSql = xSql & "     タイトル"

	Select Case Cint(Request("processing"))
	Case P_CON_PHASE_HIKAKU_JIKANTAI,P_CON_PHASE_HIKAKU_JIKAN,P_CON_PHASE_HIKAKU_BUMON,P_CON_PHASE_HIKAKU_MENU
		xSql = xSql & " ORDER BY"
		xSql = xSql & "     MIN(ブレイク用)"
	End Select

    afMakeSql = xSql

End Function

'************************************************************************
'*	関数名	  : afGetNikkeiSelectItem
'*	機能概要  : 日計比較の縦軸取得
'*	引数	  : rNikkeiSelectItem
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.11.8.1 新規作成 by 田坂
'************************************************************************
Function afGetNikkeiSelectItem(ByRef rNikkeiSelectItem())
	Dim xSql
	Dim xNikkeiSelectItemCount

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     MNT.表示項目名"
	xSql = xSql & "     , MNT.VIEW項目名 "
	xSql = xSql & " FROM"
	xSql = xSql & "     MNT_環境設定_出力可能項目 MNT "
	select case cint(Request("rdoHikakuKoumoku"))
	case P_CON_HIKAKUKOUMOKU_SETTEIKOUMOKU
		xSql = xSql & "     INNER JOIN M_環境設定_売上_日報設定 M "
		xSql = xSql & "         ON MNT.項目ID = M.項目ID "
		xSql = xSql & "         AND M.企業CD = " & aplngKigyoCd
	End Select

	xSql = xSql & "     INNER JOIN SYSCOLUMNS S "
	xSql = xSql & "         ON MNT.VIEW項目名 = S.NAME "
	select case cint(Request("hidJyoken"))
	case P_CON_DATEJOUKEN_NENDO,P_CON_DATEJOUKEN_GETUDO
		xSql = xSql & "         AND ID = OBJECT_ID('VA_月別売上比較分析') "
	case P_CON_DATEJOUKEN_NITI
		xSql = xSql & "         AND ID = OBJECT_ID('VA_日別売上比較分析') "
	end select
	
	xSql = xSql & " WHERE"
	xSql = xSql & "     MNT.ｼｽﾃﾑID = 1"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xNikkeiSelectItemCount, rNikkeiSelectItem, False)
	Case SQL_NG
		Call asOutputLogTxt("afGetNikkeiSelectItem", "axax.asp", xSql, "")
		asErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Exit Function
	Case SQL_DATA_NONE
	    asErrorHTML(P_CON_ERR_NIKKEI_TITLE_NODATA)
	    Exit Function
	End Select

	afGetNikkeiSelectItem = true

End Function

'************************************************************************
'*	関数名	  : afMakeSql_Join
'*	機能概要  : テーブル結合
'*	引数	  : 無し
'*	戻り値    : Sql文
'*	備考	  :
'*	更新履歴  : Rev.11.8.1 新規作成 by 田坂
'*			  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
Function afMakeSql_Join()
    Dim xSql
	Dim xTempcolumn
	Dim xMonthOrDay
	Dim xHikakuTaishou

	select case cint(Request("hidJyoken"))
	case P_CON_DATEJOUKEN_NENDO,P_CON_DATEJOUKEN_GETUDO
		xTempcolumn = "売上年月"
		xMonthOrDay = "月"
	case P_CON_DATEJOUKEN_NITI
		xTempcolumn = "売上日"
		xMonthOrDay = "日"
	end select

	select case cint(Request("rdoHikakuTaishou"))
	case P_CON_HIKAKUTAISHOU_TENPO
		xHikakuTaishou = "店舗CD"
	case P_CON_HIKAKUTAISHOU_HIDUKE
		xHikakuTaishou = xTempcolumn
	end select

	xSql = ""

	xSql = xSql & " FROM"
	xSql = xSql & "     M_店舗 M "
	xSql = xSql & "     LEFT JOIN " & afGetTargetTable
	xSql = xSql & "         ON M.企業CD = A.企業CD "
	xSql = xSql & "         AND M.店舗CD = A.店舗CD "

	xSql = xSql & "     LEFT JOIN ( "
	xSql = xSql & "         SELECT"
	xSql = xSql & "             U.企業CD"
	xSql = xSql & "             , U." & xHikakuTaishou
 
    select case Cint(apIntBunsekiKingaku)
    case 0
	'総売上(税込)
		xSql = xSql & "             , SUM(U.総売上) + SUM(U.消費税) AS 金額 "
	case 1
	'総売上(税抜)
		xSql = xSql & "             , SUM(U.総売上)AS 金額 "
	case 2
	'純売上(税込)
		xSql = xSql & "             , SUM(U.純売上) + SUM(U.消費税) AS 金額 "
	case 3
	'純売上(税抜)
		xSql = xSql & "             , SUM(U.純売上) AS 金額 "
	end select

	xSql = xSql & "             , SUM(U.客数) 客数 "
	xSql = xSql & "         FROM"
	xSql = xSql & "             "  & afGetJissekiDataSubQuery("A_" & xMonthOrDay & "別売上F","U")
	xSql = xSql & "         WHERE"
	xSql = xSql &               afMakeSql_Where_Date("U")
    xSql = xSql &               afMakeSql_Where_Youbi("U")
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "             U.企業CD"
	xSql = xSql & "             , U." & xHikakuTaishou
	xSql = xSql & "     ) U2 "
	xSql = xSql & "         ON A.企業CD = U2.企業CD "
	xSql = xSql & "         AND A." & xHikakuTaishou & " = U2." & xHikakuTaishou


	xSql = xSql & "     LEFT JOIN ( "
	xSql = xSql & "         SELECT"
	xSql = xSql & "             Y.企業CD"
	xSql = xSql & "             , Y." & xHikakuTaishou
	xSql = xSql & "             , SUM(Y.金額) 予算 "
	xSql = xSql & "             , SUM(Y.客数) 客数予算 "
	xSql = xSql & "         FROM"
	xSql = xSql & "             "  & afGetJissekiDataSubQuery("A_" & xMonthOrDay & "別売上予算F","Y")
	xSql = xSql & "         WHERE"
	xSql = xSql &               afMakeSql_Where_Date("Y")
    xSql = xSql &               afMakeSql_Where_Youbi("Y")
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "             Y.企業CD"
	xSql = xSql & "             , Y." & xHikakuTaishou
	xSql = xSql & "     ) Y2 "
	xSql = xSql & "         ON A.企業CD = Y2.企業CD "
	xSql = xSql & "         AND A." & xHikakuTaishou & " = Y2." & xHikakuTaishou


	select case cint(Request("processing"))
	case P_CON_PHASE_HIKAKU_JIKANTAI
		xSql = xSql & "     LEFT JOIN M_時間帯 J "
		xSql = xSql & "         ON A.企業CD = J.企業CD "
		xSql = xSql & "     LEFT JOIN M_時間帯業態 JG "
		xSql = xSql & "         ON A.企業CD = JG.企業CD "
		xSql = xSql & "         AND M.業態CD = JG.業態CD "
	end select
	
	select case cint(Request("processing"))
	case P_CON_PHASE_HIKAKU_JIKANTAI,P_CON_PHASE_HIKAKU_JIKAN
		xSql = xSql & "     LEFT JOIN M_売上基本 MU "
		xSql = xSql & "         ON A.企業CD = MU.企業CD "
		xSql = xSql & "     LEFT JOIN M_売上業態基本 MG "
		xSql = xSql & "         ON A.企業CD = MG.企業CD "
		xSql = xSql & "         AND M.業態CD = MG.業態CD "
	end select

	'店舗絞込み
	xSql = xSql & "		INNER JOIN ("
	xSql = xSql &		cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, "", apstrSelKigyoCd, apstrTenpoData)
	xSql = xSql & "		) WK_選択店舗 "
	xSql = xSql & "			ON A.企業CD = WK_選択店舗.企業CD "
	xSql = xSql & "			AND A.店舗CD = WK_選択店舗.店舗CD "

	If Request("selBunsekiGroup") <> "NOSELECT" And Request("selBunsekiGroup") <> "undefined" Then
		xSql = xSql & "     LEFT JOIN MT_分析グループ設定 MTS "
		xSql = xSql & "         ON A.企業CD = MTS.企業CD "
		xSql = xSql & "         AND A.店舗CD = MTS.店舗CD "
	End If

    afMakeSql_Join = xSql

End Function

'************************************************************************
'*	関数名	  : afMakeSql_Where_Youbi
'*	機能概要  : 検索条件を生成(対象日)
'*	引数	  : vAlias ：エイリアス
'*	戻り値    : Sql文
'*	備考	  :
'*	更新履歴  : Rev.11.8.22 新規作成 by 田坂
'************************************************************************
Function afMakeSql_Where_Date(ByVal vAlias)
	Dim xSql

	select case cint(Request("hidJyoken"))
	case P_CON_DATEJOUKEN_NENDO
		dim xNengetuFrom
		dim xNengetuTo
		if not afGetNengetu(xNengetuFrom,xNengetuTo) then
			exit function
		end if
		xSql = xSql & "     " & vAlias & ".売上年月 >= '" & xNengetuFrom & "' "
		xSql = xSql & "     AND " & vAlias & ".売上年月 <= '" & xNengetuTo & "'"
	case P_CON_DATEJOUKEN_GETUDO
		xSql = xSql & "     " & vAlias & ".売上年月 >= '" & apstrReqDateFrom & "' "
		xSql = xSql & "     AND " & vAlias & ".売上年月 <= '" & apstrReqDateTo & "'"
	case P_CON_DATEJOUKEN_NITI
		xSql = xSql & "     " & vAlias & ".売上日 >= '" & apstrReqDateFrom & "' "
		xSql = xSql & "     AND " & vAlias & ".売上日 <= '" & apstrReqDateTo & "'"

	end select

	afMakeSql_Where_Date = xSql

End Function

'************************************************************************
'*	関数名	  : afMakeSql_Where_Youbi
'*	機能概要  : 検索条件を生成(曜日)
'*	引数	  : vAlias ：エイリアス
'*	戻り値    : Sql文
'*	備考	  :
'*	更新履歴  : Rev.11.8.22 新規作成 by 田坂
'*			  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
Function afMakeSql_Where_Youbi(ByVal vAlias)
    Dim xSql
	Dim xTaishouYoubi
    Dim xTaishouYoubi_Holiday_BeforeHoliday

    xSql = ""
    xTaishouYoubi_Holiday_BeforeHoliday = ""
    
	'対象曜日設定
	Select Case Cint(Request("hidJyoken"))
	Case P_CON_DATEJOUKEN_NITI
		if Request("Youbi_niti") then
			xTaishouYoubi = P_CON_TAISHOUYOUBI_SUNDAY
		end if
		if Request("Youbi_getu") then
			if len(xTaishouYoubi) then
				xTaishouYoubi = xTaishouYoubi & ","
			end if
			xTaishouYoubi = xTaishouYoubi & P_CON_TAISHOUYOUBI_MONDAY
		end if
		if Request("Youbi_ka") then
			if len(xTaishouYoubi) then
				xTaishouYoubi = xTaishouYoubi & ","
			end if
			xTaishouYoubi = xTaishouYoubi & P_CON_TAISHOUYOUBI_TUESDAY
		end if
		if Request("Youbi_sui") then
			if len(xTaishouYoubi) then
				xTaishouYoubi = xTaishouYoubi & ","
			end if
			xTaishouYoubi = xTaishouYoubi & P_CON_TAISHOUYOUBI_WEDNESDAY
		end if
		if Request("Youbi_moku") then
			if len(xTaishouYoubi) then
				xTaishouYoubi = xTaishouYoubi & ","
			end if
			xTaishouYoubi = xTaishouYoubi & P_CON_TAISHOUYOUBI_THURSDAY
		end if
		if Request("Youbi_kin") then
			if len(xTaishouYoubi) then
				xTaishouYoubi = xTaishouYoubi & ","
			end if
			xTaishouYoubi = xTaishouYoubi & P_CON_TAISHOUYOUBI_FRIDAY
		end if
		if Request("Youbi_do") then
			if len(xTaishouYoubi) then
				xTaishouYoubi = xTaishouYoubi & ","
			end if
			xTaishouYoubi = xTaishouYoubi & P_CON_TAISHOUYOUBI_SATURDAY
		end if

        if Request("Youbi_Holiday") then
        '祝にチェックがついている場合
			xTaishouYoubi_Holiday_BeforeHoliday = xTaishouYoubi_Holiday_BeforeHoliday & P_CON_TAISHOUYOUBI_HOLIDAY 
		end if
        if Request("Youbi_Before_Holiday") then
        '祝前にチェックがついている場合
			if len(xTaishouYoubi_Holiday_BeforeHoliday) then
				xTaishouYoubi_Holiday_BeforeHoliday = xTaishouYoubi_Holiday_BeforeHoliday & ","
			end if
			xTaishouYoubi_Holiday_BeforeHoliday = xTaishouYoubi_Holiday_BeforeHoliday & P_CON_TAISHOUYOUBI_BEFORE_HOLIDAY 
		end if
        if len(xTaishouYoubi_Holiday_BeforeHoliday) then
        '「祝日かつ祝前日」も抽出対象となるようにする
		    xTaishouYoubi_Holiday_BeforeHoliday = xTaishouYoubi_Holiday_BeforeHoliday & "," & P_CON_TAISHOUYOUBI_HOLIDAY_AND_BEFORE_HOLIDAY
		end if	    
    end select

    if len(xTaishouYoubi) or len(xTaishouYoubi_Holiday_BeforeHoliday) then
        xSql = xSql & " AND EXISTS ("
        xSql = xSql & " SELECT * FROM Z_年月日"
        xSql = xSql & " WHERE " & vAlias & ".売上日 = Z_年月日.年月日"

        '曜日による制御
        xSql = xSql & "     AND ( "
	    if len(xTaishouYoubi) then
	    	xSql = xSql & "     Z_年月日.曜日区分 IN (" & xTaishouYoubi & ") "
	    end if
        '祝、祝前による制御
        if len(xTaishouYoubi_Holiday_BeforeHoliday) then
            if len(xTaishouYoubi) then
                xSql = xSql & "     OR "
            end if
            xSql = xSql & "     Z_年月日.祝日祝前日区分 IN (" & xTaishouYoubi_Holiday_BeforeHoliday & ") "
        end if
        xSql = xSql & "     ) "

        '祝日売上比較設定
        if cfTryCLng(Request("rdoHoliday_HikakuSettei"),P_CON_HOLIDAY_INCLUDE) = 2 then
            xSql = xSql & "     AND Z_年月日.祝日祝前日区分 IN (" & P_CON_TAISHOUYOUBI_NOT_HOLIDAY_AND_BEFORE_HOLIDAY & "," & P_CON_TAISHOUYOUBI_BEFORE_HOLIDAY & ") "
		end if
        xSql = xSql & " )"
    end if

    afMakeSql_Where_Youbi = xSql
    
End Function

'************************************************************************
'*	関数名	  : afMakeSql_Where
'*	機能概要  : 検索条件を生成
'*	引数	  : 無し
'*	戻り値    : Sql文
'*	備考	  :
'*	更新履歴  : Rev.11.8.1 新規作成 by 田坂
'*			  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
Function afMakeSql_Where()
	Dim xSql
	Dim xTaishouYoubi

	xSql = ""
	xSql = xSql & " WHERE"

	'対象日
	xSql = xSql & afMakeSql_Where_Date("A")

    '対象曜日
    Select Case CInt(Request("hidJyoken"))
    Case P_CON_DATEJOUKEN_NITI
        xSql = xSql & afMakeSql_Where_Youbi("A")
    End Select

	'分析グループ
	If Request("selBunsekiGroup") <> "undefined" Then
		If Request("selBunsekiGroup") <> "NOSELECT" Then
			xSql = xSql & "     AND MTS.企業CD = " & Left(Request("selBunsekiGroup"),8)
			xSql = xSql & "     AND MTS.分析グループCD = " & Right(Request("selBunsekiGroup"),4)
		End If
	End If

	select case cint(Request("processing"))
	case P_CON_PHASE_HIKAKU_JIKANTAI
		xSql = xSql & "     AND (((ISNULL(JG.開始時間, J.開始時間) <= a.時間 AND a.時間 < ISNULL(JG.終了時間, J.終了時間))            "
		xSql = xSql & "             AND ISNULL(JG.開始時間, J.開始時間) < ISNULL(JG.終了時間, J.終了時間))"
		xSql = xSql & "         OR ((ISNULL(JG.開始時間, J.開始時間) <= a.時間 OR a.時間 < ISNULL(JG.終了時間, J.終了時間))            "
		xSql = xSql & "             AND ISNULL(JG.開始時間, J.開始時間) > ISNULL(JG.終了時間, J.終了時間)))"
		xSql = xSql & "     AND (((J.開始時間 <= a.時間 AND a.時間 < J.終了時間)            "
		xSql = xSql & "             AND J.開始時間 < J.終了時間)"
		xSql = xSql & "         OR ((J.開始時間 <= a.時間 OR a.時間 < J.終了時間)            "
		xSql = xSql & "             AND J.開始時間 > J.終了時間))"
	end select

	afMakeSql_Where = xSql

End Function

'************************************************************************
'*	関数名	  : afMakeSql_Having
'*	機能概要  : Having句を生成
'*	引数	  : 無し
'*	戻り値    : Sql文
'*	備考	  :
'*	更新履歴  : Rev.11.8.22 新規作成 by 田坂
'************************************************************************
Function afMakeSql_Having()
	Dim xSql

	xSql = ""

	'金額
	Call asMakeSql_Having_int(xSql,"U2.金額","Junuri")

	'予算
	Call asMakeSql_Having_int(xSql,"Y2.予算","Yosan")

	'客数
	Call asMakeSql_Having_int(xSql,"U2.客数","Kyakusu")
		
	'客数予算(From)
	Call asMakeSql_Having_int(xSql,"Y2.客数予算","KyakusuYosan")

	If Len(xSql) Then
		xSql =  " HAVING " & xSql
	End If

	afMakeSql_Having = xSql

End Function

'************************************************************************
'*	関数名	  : asMakeSql_Having_int
'*	機能概要  : Having句を生成(数値型)
'*	引数	  : vColumn ：カラム名
'*	    	  : vId     ：loadで渡される変数
'*	戻り値    : Sql文
'*	備考	  :
'*	更新履歴  : Rev.11.8.22 新規作成 by 田坂
'************************************************************************
Sub asMakeSql_Having_int(ByRef rSql,Byval vColumn,Byval vId)
	
    If Len(Request(vId & "From")) Then
		If Len(rSql) <> 0 Then
			rSql = rSql & "     AND "
		End If
        rSql = rSql & Request(vId & "From") & " <= " & vColumn
    End If
    If Len(Request(vId & "To")) Then
		If Len(rSql) <> 0 Then
			rSql = rSql & "     AND "
		End If
        rSql = rSql & vColumn & " <= " & Request(vId & "To")
    End If

End Sub

'************************************************************************
'*	関数名	  : afGetNengetu
'*	機能概要  : 年度指定時、年月FromToを取得する
'*	引数	  : rNengetuFrom
'*	    	  : rNengetuTo
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.11.8.1 新規作成 by 田坂
'************************************************************************
Function afGetNengetu(ByRef rNengetuFrom,ByRef rNengetuTo)
	Dim xSql
	Dim xTemp()
	Dim xTempCount

	Dim xDateF_F		'明細対象期間FROM(日付)
	Dim xDateF_T		'明細対象期間FROM_To(日付)
	Dim xDateT_F		'明細対象期間TO_From(日付)
	Dim xDateT_T		'明細対象期間TO(日付)

	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"

	'店舗絞込み
	xSql = xSql & " INNER JOIN ("
	xSql = xSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, "", apstrSelKigyoCd, apstrTenpoData)
	xSql = xSql & " ) WK_選択店舗 "
	xSql = xSql & " ON "
	xSql = xSql & "     M_店舗.企業CD = WK_選択店舗.企業CD "
	xSql = xSql & " AND M_店舗.店舗CD = WK_選択店舗.店舗CD "

	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業.企業CD"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCount, xTemp, False)
	Case SQL_NG
		Call asOutputLogTxt("afGetNengetu", "axax.asp", xSql, "")
		asErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Exit Function
	End Select

	Call csChangeNendo(apstrReqDateFrom, xTemp(0,0), xTemp(1,0), xTemp(2,0), xTemp(3,0), xDateF_F, xDateF_T)
	Call csChangeNendo(apstrReqDateTo, xTemp(0,0), xTemp(1,0), xTemp(2,0), xTemp(3,0), xDateT_F, xDateT_T)

	rNengetuFrom = left(xDateF_F,7)
	rNengetuTo = left(xDateT_T,7)
	
	afGetNengetu = true
	
End Function

'************************************************************************
'*  関数名		: afFormatNumber
'*  機能概要	: 指定の少数桁で四捨五入にする
'*  引数		: vNumber：数値
'*				: vlngBeam：小数点以下桁数
'*  戻り値		: 数値
'*  備考		:
'*  更新履歴	: Rev.11.8.1 新規作成 by 田坂
'************************************************************************
Function afFormatNumber(ByVal vNumber,ByVal vlngBeam)
	
	if IsNull(vNumber) then
		afFormatNumber = vNumber
		exit function
	end if

	afFormatNumber = FormatNumber(vNumber,vlngBeam,-1,0,-1)
'	afFormatNumber = FormatNumber(vNumber,vlngBeam,-1,0,0)
End Function

'************************************************************************
'*  関数名		: afGetTargetTable
'*  機能概要	: 対象テーブル取得
'*  引数		: 無し
'*  戻り値		: 対象テーブル
'*  備考		:
'*  更新履歴	: Rev.11.8.1 新規作成 by 田坂
'************************************************************************
Function afGetTargetTable()
	Dim xTempTable
	Dim xMonthOrDay

	select case cint(Request("hidJyoken"))
	case P_CON_DATEJOUKEN_NENDO,P_CON_DATEJOUKEN_GETUDO
		xMonthOrDay = "月"
	case P_CON_DATEJOUKEN_NITI
		xMonthOrDay = "日"
	end select
	

	select case cint(Request("processing"))
	case P_CON_PHASE_HIKAKU_NIKKEI
		xTempTable = "VA_" & xMonthOrDay & "別売上比較分析 A"
	case P_CON_PHASE_HIKAKU_JIKANTAI,P_CON_PHASE_HIKAKU_JIKAN
		xTempTable = "A_" & xMonthOrDay & "別時間売上F"
	case P_CON_PHASE_HIKAKU_BUMON,P_CON_PHASE_HIKAKU_MENU
		xTempTable = "A_" & xMonthOrDay & "別ﾒﾆｭｰF"
	end select

	select case cint(Request("processing"))
	case P_CON_PHASE_HIKAKU_JIKANTAI,P_CON_PHASE_HIKAKU_JIKAN,P_CON_PHASE_HIKAKU_BUMON,P_CON_PHASE_HIKAKU_MENU
		xTempTable = afGetJissekiDataSubQuery(xTempTable,"A")
	end select

	afGetTargetTable = xTempTable
End Function

'************************************************************************
'*  関数名		: afGetHidukeXColumn
'*  機能概要	: 日付比較時の横軸カラム取得
'*  引数		: 無し
'*  戻り値		: 横軸カラム
'*  備考		:
'*  更新履歴	: Rev.11.8.1 新規作成 by 田坂
'************************************************************************
Function afGetHidukeXColumn()
	Dim xTempcolumn

	select case cint(Request("hidJyoken"))
	case P_CON_DATEJOUKEN_NENDO
		xTempcolumn = "A.売上年度"
	case P_CON_DATEJOUKEN_GETUDO
		xTempcolumn = "A.売上年月"
	case P_CON_DATEJOUKEN_NITI
		xTempcolumn = "A.売上日"
	end select

	afGetHidukeXColumn = xTempcolumn
End Function

'************************************************************************
'*  関数名		: afGetHyoujijun
'*  機能概要	: 表示順を取得
'*  引数		: 無し
'*  戻り値		: 企業名称
'*  備考		:
'*  更新履歴	: Rev.11.8.2 新規作成 by 田坂
'************************************************************************
Function afGetHyoujijun()
	Dim xSql
	Dim xResult
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     表示順 "
	xSql = xSql & " FROM"
	xSql = xSql & "     MT_店舗選択表示 "
	xSql = xSql & " WHERE"
	xSql = xSql & "     ﾛｸﾞｵﾝ企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND 表示店舗CD = " & Session("wk_BrcCD")

	'SQL実行
	xResult = ""
	Select Case cfGetSearchData(xSql,xResult,false)
		Case SQL_NG
			Call asOutputLogTxt("afGetHyoujijun","ajax.asp",xSql,"")
			Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Exit Function
	End Select

	afGetHyoujijun = xResult
	
End Function

'************************************************************************
'*  関数名		: asGetColorData
'*  機能概要	: 色設定用クラス取得
'*  引数		: 
'*  備考		:
'*  更新履歴	: Rev.11.8.2 新規作成 by 田坂
'************************************************************************
Sub asGetColorData(ByVal vMeisai,ByRef rMeisaiColor,ByVal vHeaderCount)
	Dim xIdx_X
	Dim xIdx_Y
	
	Dim xTemp
	Dim xMax
	Dim xMin



	Redim rMeisaiColor(Ubound(vMeisai),Ubound(vMeisai,2))
	
	For xIdx_Y = 0 To ubound(vMeisai,2)
		xMax = ""
		xMin = ""
		For xIdx_X = 2 To vHeaderCount + 1
			If CCur(vMeisai(xIdx_X,xIdx_Y)) <> 0 Then
				If xMax = "" Then
					xMax = vMeisai(xIdx_X,xIdx_Y)
					xMin = vMeisai(xIdx_X,xIdx_Y)
				End if
				If CCur(xMax) < CCur(vMeisai(xIdx_X,xIdx_Y)) Then
					xMax = vMeisai(xIdx_X,xIdx_Y)
				End If
				If CCur(xMin) > CCur(vMeisai(xIdx_X,xIdx_Y)) Then
					xMin = vMeisai(xIdx_X,xIdx_Y)
				End If
			End if
		Next

		For xIdx_X = 2 To vHeaderCount + 1
			if xMin<>"" then
				If CCur(xMin) = CCur(vMeisai(xIdx_X,xIdx_Y)) Then
					rMeisaiColor(xIdx_X,xIdx_Y) = "minColor"
				End If
			end if
			if xMax<>"" then
				If CCur(xMax) = CCur(vMeisai(xIdx_X,xIdx_Y)) Then
					rMeisaiColor(xIdx_X,xIdx_Y) = "maxColor"
				End If
			End If
		Next
	Next


End Sub

'************************************************************************
'*  関数名　　: afGetJissekiDataSubQuery
'*  機能概要　: 指定テーブルのサブクエリを返却する
'*  引数　　　: 無し
'*  戻り値　　: サブクエリ
'*  備考　　　:
'*  更新履歴　: Rev.11.8.5 新規作成 by 田坂
'*            : Rev 22.11.25 V2A9-405 レスポンス向上対応 第1フェーズ by 白水
'************************************************************************
Function afGetJissekiDataSubQuery(ByVal vTableName,ByVal vAlias)
	Dim xSubQuery
    Dim xSubQueryTrim
	
	xSubQuery = cfGetJissekiDataSubQuery(vTableName, apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrSelKigyoCd, apstrTenpoData, "", False)

	'WITH(NOLOCK)を取り除きテーブル名のみにする
    xSubQueryTrim = Trim(CStr(Replace(xSubQuery, "WITH(NOLOCK)", "")))

	if xSubQueryTrim = vTableName then
		afGetJissekiDataSubQuery = xSubQueryTrim & " " & vAlias & " WITH(NOLOCK) "
	else
		afGetJissekiDataSubQuery = left(xSubQuery,instrrev(xSubQuery,vTableName)-1) & vAlias
	end if

End Function

'************************************************************************
'*  関数名　　: afCheckUriageKihonMaster() 
'*  機能概要　: 売上基本マスタの存在チェック
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev11.9.5 新規作成 by 田坂
'************************************************************************
Function afCheckUriageKihonMaster
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()

	xSql = ""
	xSql = xSql & " SELECT DISTINCT"
	xSql = xSql & "     'X' "
	xSql = xSql & " FROM"
	xSql = xSql & "     M_売上基本 M "
	xSql = xSql & " WHERE"
	xSql = xSql & "     M.企業CD IN ( "
	xSql = xSql & "         SELECT DISTINCT"
	xSql = xSql & "             MT.表示企業CD "
	xSql = xSql & "         FROM"
	Select Case Session("PROCID")
	Case P_CON_PROGRAM_ID_HONBU
		xSql = xSql & "             MT_店舗選択表示 MT"
	Case P_CON_PROGRAM_ID_SEE
		xSql = xSql & "             MT_店舗選択表示_See MT"
	Case P_CON_PROGRAM_ID_SOR
		xSql = xSql & "             MT_店舗選択表示_Sor MT"
	Case P_CON_PROGRAM_ID_SVR
		xSql = xSql & "             MT_店舗選択表示_Svr MT"
	End Select
	xSql = xSql & "         WHERE"
	xSql = xSql & "             MT.ﾛｸﾞｵﾝ企業CD = " & Session("wk_ComCD")
	xSql = xSql & "     )"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)	
		Case SQL_NG
            Call asOutputLogTxt("afCheckUriageKihonMaster","crw.asp",xSql,"")
            asErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Exit Function
		Case SQL_DATA_NONE
            asErrorHTML(P_CON_ERR_URIAGE)
			Exit Function
	End Select
	
	'正常終了
	afCheckUriageKihonMaster = True

End Function

'************************************************************************
'*  関数名　　: afGetBunsekiKingaku() 
'*  機能概要　: 分析金額セレクト
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 23.1.13 V2A9-345 売上比較分析機能の表示内容改修（s-1136）by メーダーヴィ
'************************************************************************
Function afGetBunsekiKingaku
	afGetBunsekiKingaku = false
    Dim xSql

	xSql = ""
   	xSql = xSql & " SELECT 分析金額 FROM M_売上基本 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")

	'SQL実行
     Select Case cfGetSearchData(xSql, apIntBunsekiKingaku , false)
		Case SQL_NG
            Call asOutputLogTxt("afGetBunsekiKingaku","crw.asp",xSql,"")
            asErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Exit Function
		Case SQL_DATA_NONE
            afGetBunsekiKingaku = True
            'asErrorHTML(P_CON_ERR_URIAGE)
    		'存在しない場合は、既存の純売上(税込)とする
            apIntBunsekiKingaku = 2
			Exit Function
	End Select

	'正常終了
	afGetBunsekiKingaku = True
End Function
%>