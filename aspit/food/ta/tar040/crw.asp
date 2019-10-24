<!-- crw.asp Rev 14.10.21 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/fccommon.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="crw_js.asp"-->
<!--#INCLUDE FILE="error_js.asp"-->
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 帳票プレビュー表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.7.5 新規作成 by 江崎
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
%>

<%

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

Dim apstrSessionID				'ｾｯｼｮﾝID
Dim apstrUserID					'ﾕｰｻﾞｰID
Dim apstrPrcID					'起動元ﾌﾟﾛｸﾞﾗﾑ名(tar040:通常 tar041:FCｼﾞｰ tar042:FCｻﾞｰ tar043:SVR)				
Dim apintScreenId				'呼出元判別用CD(0:tar040 1:tar041 2:tar042 2:tar043)
Dim apstrDateTime				'作成日時
Dim aplngKigyoCd				'企業CD
Dim aplngTenpoCd				'店舗CD
Dim apintTenpoKbn				'店舗区分(0：店舗 1:本部)

Dim apintPageMode
'----------------------------------------------
'　検索条件からの引継項目
'----------------------------------------------
Dim apstrSort					'出力順(1:コード順 2:数量順 3:金額順4:粗利順)
Dim apstrKitenbi				'基点日
'日付
Dim apintReqJyoken				'対象期間(年度/月度/日)
Dim apstrReqKikan 				'対象期間(単日/範囲)
Dim apstrReqGraph 				'グラフ表示
Dim apstrReqGraphPage 			'グラフ表示(頁)
Dim apstrReqOutputGraph			'グラフ出力(1:実数グラフ 2:構成比グラフ)
Dim apstrReqOutputContent		'出力内容

Dim apstrselKigyoCd				'選択企業CD
Dim apstrselTenpoCd				'選択店舗CD

'----------------------------------------------
'　出力条件設定/更新用
'----------------------------------------------
Dim apstrReportDate				'ワーク出力用
Dim apstrSql					'帳票/明細出力用SQL
Dim apstrDateFrom				'日付条件From
Dim apstrDateTo					'日付条件To
Dim apstrSelTenpoCd_Meisai		'明細選択店舗ｺｰﾄﾞ
Dim apstrSelKigyoCd_Meisai		'明細選択企業ｺｰﾄﾞ
Dim apintDispMode				'表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
Dim apstrSelTenpoData()			'明細画面の店舗ﾘｽﾄ
Dim apintSelTenpoCnt			'明細画面の店舗件数
Dim apstrDispKigyoNm			'(ｼﾞｰｻﾞｰのみ)表示企業名称

Dim aparrKigyoData()			'企業CDﾙｰﾌﾟの配列
'企業の決算データを取得
Dim apintKessanD				'決算日
Dim apintKessanM				'決算月
Dim apintFlgGetudo				'月度ﾌﾗｸﾞ
Dim apintFlgNendo				'年度ﾌﾗｸﾞ

Dim apstrUpdDateFrom			'明細表示用日付From
Dim apstrUpdDateTo				'明細表示用日付To
Dim apstrRiyoKbn				'利用者区分(1:管理者 2:仕入先 3:企業(本部) 4:企業(店舗) 5:ｽｰﾊﾟｰﾊﾞｲｻﾞｰ 6:ﾒｰｶｰ)

Dim apblnDiffKigyo

Dim aplngWkInsertCount			'ﾜｰｸ登録数
'----------------------------------------------------------------------------------

'----------------------------------------------
'　明細表示用データ
'----------------------------------------------
'検索結果データ
Dim aparrMeisaiData()
Dim aparrMeisaiDataCount
'明細のｲﾝﾃﾞｯｸｽ
Const COL_TAISYOBI         = 12		'対象日
Const COL_MENU_GROUP_CD    = 8		'メニューグループCD
Const COL_MENU_GROUP       = 9		'メニューグループ
Const COL_MENU_BUMON_CD    = 10		'メニュー部門CD
Const COL_MENU_BUMON       = 11		'メニュー部門
Const COL_SURYO            = 14		'数量
Const COL_SURYO_KEI        = 15		'数量合計
Const COL_KINGAKU          = 16		'金額
Const COL_KINGAKU_KEI      = 17		'金額合計
Const COL_GENKA            = 18		'原価
Const COL_GENKA_KEI        = 19		'原価合計
Const COL_ARARI            = 20		'粗利
Const COL_ARARI_KEI        = 21		'粗利合計

'-----------------------------------------------------------------------------
'　表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ 3:ｸﾞﾗﾌ】
'-----------------------------------------------------------------------------
Const P_CON_MEISAI_DISP = 1
Const P_CON_PREVIEW     = 2
Const P_CON_GRAPH       = 3

'-----------------------------------------------------------------------------
'　画面モード【0:コマンド押下でのcall 1:明細画面からのcall(次へ・前へ)】
'-----------------------------------------------------------------------------
Const P_CON_DISP_COMMAND = 0
Const P_CON_DISP_MEISAI = 1

'----------------------------------------------
'　明細部の色
'----------------------------------------------
Const P_CON_DISP_WHITE   = "cell_field_odd"
Const P_CON_DISP_YELLOW  = "cell_field_even"
Const P_CON_DISP_GOKEI   = "sub_cell_field"


	'--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--
	'　メイン処理
	'--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--

	call asMeisaiMain
	
	
	'--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--
	'　DB接続解除
	'--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--*--
	Call cfCloseDatabase

%>

<%
Sub asMeisaiMain()
'************************************************************************
'*  関数名　　: Sub asMeisaiMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************

	'検索条件からの引継(日付)
	Dim xstrReqFromY
	Dim xstrReqFromM
	Dim xstrReqFromD
	Dim xstrReqToY
	Dim xstrReqToM
	Dim xstrReqToD

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	apstrSessionID	       = session.SessionID						'ｾｯｼｮﾝID
	apstrUserID            = Session("LogonId")						'ﾕｰｻﾞID
	apstrPrcID             = LCase(SESSION("PROCID"))				'起動元ﾌﾟﾛｸﾞﾗﾑ名(tar040:通常 tar041:FCｼﾞｰ tar042:FCｻﾞｰ tar043:SVR)
	apintScreenId          = Right(SESSION("PROCID"),1)				'呼出元判別用CD(0:tar040 1:tar041 2:tar042 2:tar043)
	aplngKigyoCd           = Request("KigyoCd")						'企業CD
	aplngTenpoCd           = Request("TenpoCd")						'店舗CD
	apintTenpoKbn		   = Cint(Request("TenpoKbn"))				'店舗区分

	apintDispMode          = Cint(Request("DispMode"))				'表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
	apintPageMode          = Cint(Request("PageMoveMode"))			'ﾍﾟｰｼﾞﾓｰﾄﾞ(1:前へ/次へﾎﾞﾀﾝで遷移)

	apstrSort              = Request("Sort")						'出力順
	'日付
	apintReqJyoken         = Request("Joken")						'対象期間(1:年度 2:月度 3:日)
	apstrReqKikan          = Request("Kikan")						'対象期間(1:単日 2:範囲)
	'対象日
	xstrReqFromY           = Request("selFromYear")					'年From
	xstrReqFromM           = Request("selFromMonth")				'月From
	xstrReqFromD           = Request("selFromDay")					'日From
	if apstrReqKikan = "1" then
		'単年度/単月度/単日の場合はFrom-Toともに同じ値を設定
		xstrReqToY         = xstrReqFromY							'年To
		xstrReqToM         = xstrReqFromM							'月To
		xstrReqToD         = xstrReqFromD							'日To
	else
		xstrReqToY         = Request("selToYear")					'年To
		xstrReqToM         = Request("selToMonth")					'月To
		xstrReqToD         = Request("selToDay")					'日To
	end if

	apstrReqGraph          = Request("Graph")						'グラフ表示
	apstrReqGraphPage      = Request("GraphPage")					'グラフ表示(頁)
	apstrReqOutputGraph    = Request("OutputGraph")					'グラフ出力
	apstrReqOutputContent  = Request("OutputContent")				'出力内容

	if apintPageMode = P_CON_DISP_COMMAND then
		apstrDateTime    = cfSetDatetime							'現在日時
	else
		apstrDateTime    = Request("DateTime")						'現在日時
	end if
	
	apblnDiffKigyo       = Request("hidblnDiffKigyo")

	'帳票設定更新用
	apstrRiyoKbn         = Session("wk_ComType")					'利用者区分
	
	'----------------------------------------------
	'　画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'----------------------------------------------
	'　データベース接続
	'----------------------------------------------
	if not cfConnectDatabase then
		call asEditError(SQL_NG, 0)
		exit sub
	end if

	'----------------------------------------------
	'　操作監視履歴に開始を記録
	'----------------------------------------------
	if PG_KANSHI = "ON" then
		call cfSrchWriteLog(false, apstrDateTime)
	end If

	'----------------------------------------------
	'　引継ぎ項目の設定
	'----------------------------------------------
	'リスト選択企業コード
	apstrselKigyoCd	 = Request("selKigyoList")
	
	'リスト選択店舗コード
	If apintTenpoKbn = 1 Then
		'本部ログインの場合
		apstrselTenpoCd = Request("selMeisaiList")
		if Request("MeisaiSelTenpo") <> "" and _
		   Request("MeisaiSelKigyo") <> "" then
			apstrSelTenpoCd_Meisai = CLng(Request("MeisaiSelTenpo"))
			apstrSelKigyoCd_Meisai = CLng(Request("MeisaiSelKigyo"))
		end if
	else
		'店舗ログインの場合
		apstrselTenpoCd = Request("selMeisaiList")
		apstrSelTenpoCd_Meisai = aplngTenpoCd
		apstrSelKigyoCd_Meisai = aplngKigyoCd
	end if

	'基点日
	if apstrselTenpoCd = "0" then
		apstrKitenbi       = ""
	else
		apstrKitenbi       = Request("Kitenbi")
	end if

	'----------------------------------------------
	'　対象期間、ヘッダ文字列を設定
	'----------------------------------------------
	apstrReportDate = ""
	Select Case apintReqJyoken
		Case 1	'年度指定
			apstrDateFrom   = xstrReqFromY
			apstrDateTo     = xstrReqToY
			apstrReportDate = apstrReportDate & xstrReqFromY & "年度"
			If apstrDateFrom <> apstrDateTo Then
				apstrReportDate = apstrReportDate & " ～ "
				apstrReportDate = apstrReportDate & xstrReqToY   & "年度"
			End If
		Case 2	'年月度指定
			apstrDateFrom   = xstrReqFromY & "/" & xstrReqFromM
			apstrDateTo     = xstrReqToY & "/" & xstrReqToM
			apstrReportDate = apstrReportDate & xstrReqFromY & "年" & xstrReqFromM & "月度"
			If apstrDateFrom <> apstrDateTo Then
				apstrReportDate = apstrReportDate & " ～ "
				apstrReportDate = apstrReportDate & xstrReqToY   & "年" & xstrReqToM   & "月度"
			End If
		Case 3	'年月日指定
			apstrDateFrom   = xstrReqFromY & "/" & xstrReqFromM & "/" & xstrReqFromD
			apstrDateTo     = xstrReqToY & "/" & xstrReqToM & "/" & xstrReqToD
			apstrReportDate = apstrReportDate & xstrReqFromY & "年"
			apstrReportDate = apstrReportDate & xstrReqFromM & "月"
			apstrReportDate = apstrReportDate & xstrReqFromD & "日"
			If apstrDateFrom = apstrDateTo Then
				'FROM、TOが同じ場合、曜日も表示
				apstrReportDate = apstrReportDate & "(" & Format(apstrDateFrom,"aaa") & ")"
			Else
				apstrReportDate = apstrReportDate & " ～ "
				apstrReportDate = apstrReportDate & xstrReqToY & "年"
				apstrReportDate = apstrReportDate & xstrReqToM & "月"
				apstrReportDate = apstrReportDate & xstrReqToD & "日"
			End If
	End Select
	
	'----------------------------------------------
	'　ワークデータ作成
	'----------------------------------------------
	if apintPageMode = P_CON_DISP_COMMAND then
		If Not afInsertWorkData() Then
			Exit Sub
		end If
	end if


	'----------------------------------------------
	'　結果表示処理(明細表示/帳票出力)
	'----------------------------------------------

	'店舗ﾘｽﾄを取得(明細・本部ﾛｸﾞｲﾝ)
	if apintTenpoKbn = 1 then
		if (apintDispMode = P_CON_MEISAI_DISP) then
			if afGetTenpoData = false then exit sub
		end if
	end if

	'SQL作成
	if afMakeDataSql() <> SQL_SUCCESS then exit sub

	Select case apintDispMode
	Case P_CON_MEISAI_DISP
		'明細表示
		Call asMakeHTML_Meisai
	Case P_CON_PREVIEW
		'帳票表示
		if Not(afOpenReportHTML) then
			call asEditError(SQL_NG, 1)
			exit sub
		end if
	Case P_CON_GRAPH
		'グラフ表示
		if Not(afOpenGraphHTML) then
			call asEditError(SQL_NG, 1)
			exit sub
		end if
	End Select	

	'----------------------------------------------
	'　操作監視履歴に終了を記録
	'----------------------------------------------
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(false, apstrDateTime)
	End If

End Sub
%>

<%
Function afInsertWorkData()
'************************************************************************
'*  関数名　　: Function afGetWorkData() 
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸに登録
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************
	Dim xIdx			'ｶｳﾝﾀ
	Dim xstrWkKigyoCd	'配列より取得した企業ｺｰﾄﾞ
	Dim xstrMonth		'入力月度
	Dim xblnDiffKigyo	'企業同一ﾁｪｯｸﾌﾗｸﾞ
	Dim xstrCompKigyo	'比較企業
	Dim xDateFrom		'比較日付(From)
	Dim xDateTo			'比較日付(To)
	
On Error Resume Next

	afInsertWorkData = False

	'対象企業の取得
	If Not afSetOutputKigyoTenpo() Then Exit Function

	if (apintDispMode = P_CON_MEISAI_DISP or _
	    apintDispMode = P_CON_PREVIEW) then
	    xstrCompKigyo = aparrKigyoData(0,0)
	    xblnDiffKigyo = false
		For xIdx = 0 To ubound(aparrKigyoData,2)
			'処理対象企業CDのｾｯﾄ
			xstrWkKigyoCd    = aparrKigyoData(0,xIdx)
			
			'登録件数のﾘｾｯﾄ
			aplngWkInsertCount = 0

			'処理用変数に値を格納
			apintKessanD    = CInt(Trim(CStr(aparrKigyoData(1, xIdx))))
			apintKessanM    = CInt(Trim(CStr(aparrKigyoData(2, xIdx))))
			apintFlgGetudo  = CInt(Trim(CStr(aparrKigyoData(3, xIdx))))
			apintFlgNendo   = CInt(Trim(CStr(aparrKigyoData(4, xIdx))))

			'対象日付・累積日付を取得
			Call asGetHiduke()

			'ﾚﾎﾟｰﾄﾃﾞｰﾀ登録
			If Not afInsertWorkDataReport(xstrWkKigyoCd) Then
				exit Function
			end if

'			'企業が違う場合
'			if StrComp(xstrCompKigyo,xstrWkKigyoCd) <> 0 then
'				xblnDiffKigyo = true
'				apblnDiffKigyo = true
'			end if

			'データ有り
			If aplngWkInsertCount <> 0 Then
				'比較用日付がｾｯﾄされてない時はｽﾙｰする
				If xDateFrom <> "" And xDateTo <> "" Then
					'決算日が異なる場合
					If apstrUpdDateFrom <> xDateFrom And apstrUpdDateTo <> xDateTo Then
						xblnDiffKigyo  = True
						apblnDiffKigyo = True
					End If
				End If
				'比較用日付をｾｯﾄ
				xDateFrom = apstrUpdDateFrom
				xDateTo   = apstrUpdDateTo
			End If

		Next
		
		'出力内容が"総合計"で、企業が違う場合、明細を出力しない
		if apstrReqOutputContent = "1" and _
		   xblnDiffKigyo = true then
		   call asEditError(3, 1)
		   exit Function
		end if

		'店舗起動以外
		if apintTenpoKbn = 1 and _
		   xblnDiffKigyo = false then
			'合計行の登録
			If Not afInsertWorkDataTotal() Then
				exit Function
			end if
		end if

		'帳票出力用項目の更新
		if Not(afUpdateWorkDataDisplayName()) then exit Function
	else
		'処理対象企業CDのｾｯﾄ
		xstrWkKigyoCd    = aparrKigyoData(0,ubound(aparrKigyoData,2))
		'ｸﾞﾗﾌﾃﾞｰﾀ登録
		If Not afInsertWorkDataGrafh(xstrWkKigyoCd) Then
			exit Function
		end if
	end if

	afInsertWorkData = True

End Function
%>

<%
Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Function afSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業/店舗の設定
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************
	Dim xstrSql					'SQL文
	Dim xintTempCnt				'検索結果件数
	
On Error Resume Next

	afSetOutputKigyoTenpo = False

	'表示対象企業取得(企業単位)
	xstrSql = " SELECT "
	xstrSql = xstrSql & "      M_企業.企業CD,"
	xstrSql = xstrSql & "      MAX(M_企業.決算日) AS 決算日,"
	xstrSql = xstrSql & "      MAX(M_企業.決算月) AS 決算月,"
	xstrSql = xstrSql & "      MAX(M_企業.月度ﾌﾗｸﾞ) AS 月度ﾌﾗｸﾞ,"
	xstrSql = xstrSql & "      MAX(M_企業.年度ﾌﾗｸﾞ) AS 年度ﾌﾗｸﾞ,"
	xstrSql = xstrSql & "      MAX(M_企業.企業略称) AS 企業略称 "
	xstrSql = xstrSql & " FROM M_企業 "

	xstrSql = xstrSql & "INNER JOIN ( "
	xstrSql = xstrSql &  cfGetSelectedTenpoSubQuery(apintScreenId, aplngKigyoCd, apstrUserID, 0, "", apstrselKigyoCd, apstrselTenpoCd)
	xstrSql = xstrSql & ") WK_店舗選択 "
	xstrSql = xstrSql & " ON WK_店舗選択.企業CD = M_企業.企業CD "
	xstrSql = xstrSql & " GROUP BY M_企業.企業CD"

	select case cfMkArraySearchData(xstrSql,xintTempCnt,aparrKigyoData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asEditError(SQL_DATA_NONE, 1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error", apstrPrcID)
		call asEditError(SQL_NG, 1)
		exit function
	end select	

	afSetOutputKigyoTenpo = True

End Function
%>

<%
Sub asGetHiduke()
'************************************************************************
'*  関数名　　: Sub asGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付を取得
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************
	Dim xDateF_F		'明細対象期間FROM(日付)
	Dim xDateF_T		'明細対象期間FROM_To(日付)
	Dim xDateT_F		'明細対象期間TO_From(日付)
	Dim xDateT_T		'明細対象期間TO(日付)

On Error Resume Next
	
	'◇ 対象期間を設定する ◇
	Select Case apintReqJyoken
		Case 1	'年度指定
			Call csChangeNendo(apstrDateFrom, apintKessanM, apintKessanD, apintFlgNendo, apintFlgGetudo, xDateF_F, xDateF_T)
			Call csChangeNendo(apstrDateTo, apintKessanM, apintKessanD, apintFlgNendo, apintFlgGetudo, xDateT_F, xDateT_T)
		Case 2	'年月度指定
			Call csGetGetudoDate(apstrDateFrom, apintKessanD, apintFlgGetudo, xDateF_F, xDateF_T)
			Call csGetGetudoDate(apstrDateTo, apintKessanD, apintFlgGetudo, xDateT_F, xDateT_T)
		Case 3	'年月日指定
			xDateF_F = apstrDateFrom
			xDateT_T = apstrDateTo
	End Select
	
	'取得年月日をセット
	apstrUpdDateFrom = xDateF_F
	apstrUpdDateTo   = xDateT_T
	
End Sub
%>

<%
Function afInsertWorkDataReport(xstrKigyoCd)
'************************************************************************
'*  関数名	　: Function afInsertWorkDataReport() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルにレポート表示用のデータを登録
'*  引数	　: xstrKigyoCd:企業ｺｰﾄﾞ
'*  戻り値	　: True:成功 False:失敗
'*  備考	　: 
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************
	Dim xstrSql
	Dim xstrJissekiTblNm
	Dim xstrDateItemNm

On Error Resume Next

	afInsertWorkDataReport = False

	'◆ 使用するファイル名・フィールド名を取得
	Select Case apintReqJyoken
		Case 1	'年指定の場合
			xstrJissekiTblNm = "A_月別ﾒﾆｭｰF"
			xstrDateItemNm   = "売上年度"
		Case 2	'月指定の場合
			xstrJissekiTblNm = "A_月別ﾒﾆｭｰF"
			xstrDateItemNm   = "売上年月"
		Case 3	'日指定の場合
			xstrJissekiTblNm = "A_日別ﾒﾆｭｰF"
			xstrDateItemNm   = "売上日"
	End Select
	
	'メニュー部門別売上集計
	xstrSql = ""
	xstrSql = xstrSql & "INSERT INTO SVA_ﾒﾆｭｰ部門売上"
	xstrSql = xstrSql & "     ( SESSIONID"
	xstrSql = xstrSql & "     , 作成日時"
	xstrSql = xstrSql & "     , 企業CD"
	xstrSql = xstrSql & "     , 店舗CD"
	xstrSql = xstrSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xstrSql = xstrSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xstrSql = xstrSql & "     , ﾒﾆｭｰ部門CD"
	xstrSql = xstrSql & "     , ﾒﾆｭｰ部門名称"
	xstrSql = xstrSql & "     , 対象日"
	xstrSql = xstrSql & "     , 天候"
	xstrSql = xstrSql & "     , 数量"
	xstrSql = xstrSql & "     , 合計数量"
	xstrSql = xstrSql & "     , 金額"
	xstrSql = xstrSql & "     , 合計金額"
	xstrSql = xstrSql & "     , 原価"
	xstrSql = xstrSql & "     , 合計原価"
	xstrSql = xstrSql & "     , 粗利"
	xstrSql = xstrSql & "     , 合計粗利 ) "
	xstrSql = xstrSql & "SELECT '" & apstrSessionID & "'"
	xstrSql = xstrSql & "     , '" & apstrDateTime & "'"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ.企業CD"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ.店舗CD"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門名称"

	If apintReqJyoken = 3 Then
		'年月日指定の場合、対象日FromとToが同じ場合天候を表示する
		xstrSql = xstrSql & "     , '" & apstrReportDate & "'"
		If apstrDateFrom = apstrDateTo Then
			xstrSql = xstrSql & "       + CASE TBL_天候.天候"
			xstrSql = xstrSql & "              WHEN 0 THEN '　天候：未入力'"
			xstrSql = xstrSql & "              WHEN 1 THEN '　天候：晴'"
			xstrSql = xstrSql & "              WHEN 2 THEN '　天候：曇'"
			xstrSql = xstrSql & "              WHEN 3 THEN '　天候：雨'"
			xstrSql = xstrSql & "              WHEN 4 THEN '　天候：雪'"
			xstrSql = xstrSql & "              ELSE '　天候：その他'"
			xstrSql = xstrSql & "          END "
		End If
	Else
		'年度、年月度指定の場合、対象日From～Toも表示する
		xstrSql = xstrSql & "     , '" & apstrReportDate & "　'"
		xstrSql = xstrSql & "       + '" & Left (apstrUpdDateFrom, 4)    & "年'"
		xstrSql = xstrSql & "       + '" & Mid  (apstrUpdDateFrom, 6, 2) & "月'"
		xstrSql = xstrSql & "       + '" & Right(apstrUpdDateFrom, 2)    & "日 ～ '"
		xstrSql = xstrSql & "       + '" & Left (apstrUpdDateTo, 4)      & "年'"
		xstrSql = xstrSql & "       + '" & Mid  (apstrUpdDateTo, 6, 2)   & "月'"
		xstrSql = xstrSql & "       + '" & Right(apstrUpdDateTo, 2)      & "日'"
	End If

	If (apintReqJyoken = 3) And (apstrDateFrom = apstrDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xstrSql = xstrSql & "     , TBL_天候.天候"
 	Else
		xstrSql = xstrSql & "     , 0 AS 天候"
	End If

	xstrSql = xstrSql & "     , 数量"
	xstrSql = xstrSql & "     , 数量合計"
	xstrSql = xstrSql & "     , 売価金額"
	xstrSql = xstrSql & "     , 売価金額合計"
	xstrSql = xstrSql & "     , 原価金額"
	xstrSql = xstrSql & "     , 原価金額合計"
	xstrSql = xstrSql & "     , 売価金額 - 原価金額"
	xstrSql = xstrSql & "     , 売価金額合計 - 原価金額合計"
	xstrSql = xstrSql & "  FROM (SELECT " & xstrJissekiTblNm & ".企業CD"
	xstrSql = xstrSql & "             , " & xstrJissekiTblNm & ".店舗CD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xstrSql = xstrSql & "             , ﾒﾆｭｰ部門CD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰ部門名称"
	xstrSql = xstrSql & "             , SUM(数量)     AS 数量"
	xstrSql = xstrSql & "             , SUM(売価金額) AS 売価金額"
	xstrSql = xstrSql & "             , SUM(原価金額) AS 原価金額"
	xstrSql = xstrSql & "          FROM " 

	xstrSql = xstrSql & cfGetJissekiDataSubQuery(xstrJissekiTblNm,apstrDateFrom,apstrDateTo,apintScreenId,aplngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)

	xstrSql = xstrSql & "          INNER JOIN ( "

	xstrSql = xstrSql &            cfGetSelectedTenpoSubQuery(apintScreenId, aplngKigyoCd, apstrUserID, 0, "", apstrselKigyoCd, apstrselTenpoCd)
	xstrSql = xstrSql & "          ) WK_店舗選択 "
	xstrSql = xstrSql & "          ON " & xstrJissekiTblNm & ".企業CD = WK_店舗選択.企業CD "
	xstrSql = xstrSql & "          AND " & xstrJissekiTblNm & ".店舗CD = WK_店舗選択.店舗CD"

	xstrSql = xstrSql & "         WHERE " & xstrJissekiTblNm & ".企業CD = " & xstrKigyoCd
	xstrSql = xstrSql & "           AND " & xstrDateItemNm & " BETWEEN '" & apstrDateFrom & "' AND '" & apstrDateTo & "'"
	xstrSql = xstrSql & "         GROUP BY"
	xstrSql = xstrSql & "               " & xstrJissekiTblNm & ".企業CD"
	xstrSql = xstrSql & "             , " & xstrJissekiTblNm & ".店舗CD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xstrSql = xstrSql & "             , ﾒﾆｭｰ部門CD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰ部門名称" 
	xstrSql = xstrSql & "       ) WK_ﾒﾆｭｰ"
	xstrSql = xstrSql & "  LEFT JOIN"
	xstrSql = xstrSql & "       (SELECT " & xstrJissekiTblNm & ".企業CD"
	xstrSql = xstrSql & "             , " & xstrJissekiTblNm & ".店舗CD"
	xstrSql = xstrSql & "             , SUM(数量)     AS 数量合計"
	xstrSql = xstrSql & "             , SUM(売価金額) AS 売価金額合計"
	xstrSql = xstrSql & "             , SUM(原価金額) AS 原価金額合計"
	xstrSql = xstrSql & "          FROM "

	xstrSql = xstrSql & cfGetJissekiDataSubQuery(xstrJissekiTblNm,apstrDateFrom,apstrDateTo,apintScreenId,aplngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)

	xstrSql = xstrSql & "          INNER JOIN ( "
	xstrSql = xstrSql &            cfGetSelectedTenpoSubQuery(apintScreenId, aplngKigyoCd, apstrUserID, 0, "", apstrselKigyoCd, apstrselTenpoCd)
	xstrSql = xstrSql & "          ) WK_店舗選択 "
	xstrSql = xstrSql & "          ON " & xstrJissekiTblNm & ".企業CD = WK_店舗選択.企業CD "
	xstrSql = xstrSql & "          AND " & xstrJissekiTblNm & ".店舗CD = WK_店舗選択.店舗CD"

	xstrSql = xstrSql & "         WHERE " & xstrJissekiTblNm & ".企業CD = " & xstrKigyoCd
	xstrSql = xstrSql & "           AND " & xstrDateItemNm & " BETWEEN '" & apstrDateFrom & "' AND '" & apstrDateTo & "'"
	xstrSql = xstrSql & "         GROUP BY"
	xstrSql = xstrSql & "                " & xstrJissekiTblNm & ".企業CD"
	xstrSql = xstrSql & "             ,  " & xstrJissekiTblNm & ". 店舗CD"
	xstrSql = xstrSql & "       ) WK_ﾒﾆｭｰ売上合計"
	xstrSql = xstrSql & "    ON WK_ﾒﾆｭｰ.企業CD = WK_ﾒﾆｭｰ売上合計.企業CD"
	xstrSql = xstrSql & "   AND WK_ﾒﾆｭｰ.店舗CD = WK_ﾒﾆｭｰ売上合計.店舗CD"

	If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		xstrSql = xstrSql & " LEFT JOIN"
		xstrSql = xstrSql & "      (SELECT A_日別売上F.企業CD"
		xstrSql = xstrSql & "            , A_日別売上F.店舗CD"
		xstrSql = xstrSql & "            , A_日別売上F.売上日"
		xstrSql = xstrSql & "            , A_日別売上F.天候"
		xstrSql = xstrSql & "         FROM "

		xstrSql = xstrSql & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateFrom,apstrDateTo,apintScreenId,aplngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)

		xstrSql = xstrSql & "        WHERE 売上日 = '" & apstrDateFrom & "'"
		xstrSql = xstrSql & "      ) TBL_天候"
		xstrSql = xstrSql & "   ON WK_ﾒﾆｭｰ.企業CD = TBL_天候.企業CD"
		xstrSql = xstrSql & "  AND WK_ﾒﾆｭｰ.店舗CD = TBL_天候.店舗CD"
	End If
	xstrSql = xstrSql & " GROUP BY"
	xstrSql = xstrSql & "       WK_ﾒﾆｭｰ.企業CD"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ.店舗CD"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門名称"
	If (apintReqJyoken = 3) And (apstrDateFrom = apstrDateFrom) Then
		xstrSql = xstrSql & "     , TBL_天候.天候"
	End If
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ.数量"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ.売価金額"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ.原価金額"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ売上合計.数量合計"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ売上合計.売価金額合計"
	xstrSql = xstrSql & "     , WK_ﾒﾆｭｰ売上合計.原価金額合計"

	'SQL実行
	objConn.execute xstrSql,aplngWkInsertCount
	If err <> 0 Then
		call asEditError(SQL_NG, 1)
		Call csOutputLogTxt(err.number, "afInsertWorkDataReport(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error", apstrPrcID)
		Exit Function
	End If

	'正常終了
	afInsertWorkDataReport = True

End Function

Function afInsertWorkDataGrafh(xstrKigyoCd)
'************************************************************************
'*  関数名	　: Function afInsertWorkDataGrafh() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルにグラフ表示用のデータを登録
'*  引数	　: xstrKigyoCd:企業ｺｰﾄﾞ
'*  戻り値	　: True:成功 False:失敗
'*  備考	　: 
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'*          　: Rev 11.8.5 部門が店舗別に出力されるバグを修正 by 田坂
'************************************************************************
	Dim xstrSql
	Dim xSpan
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xstrJissekiTblNm	'ﾒﾆｭｰ売上ﾃｰﾌﾞﾙ名
	Dim xstrDateItemNm		'検索日付ﾌｨｰﾙﾄﾞ
	Dim xstrZenFrom			'前年実績FROM
	Dim xstrZenTo			'前年実績TO
	
On Error Resume Next
	
	afInsertWorkDataGrafh = False
	
	'使用するファイル名・フィールド名・前年日付を取得
	Select Case apintReqJyoken
		Case 1	'年指定の場合
			xstrJissekiTblNm = "A_月別ﾒﾆｭｰF"
			xstrDateItemNm   = "売上年度"
			xstrZenFrom      = CStr(CLng(apstrDateFrom) - 1)
			xstrZenTo        = CStr(CLng(apstrDateTo) - 1)
		Case 2	'月指定の場合
			xstrJissekiTblNm = "A_月別ﾒﾆｭｰF"
			xstrDateItemNm   = "売上年月"
			xstrZenFrom      = CStr(CLng(Left(apstrDateFrom, 4)) - 1) & Right(apstrDateFrom, 3)
			xstrZenTo        = CStr(CLng(Left(apstrDateTo, 4)) - 1)   & Right(apstrDateTo, 3)
		Case 3	'日指定の場合
			xstrJissekiTblNm = "A_日別ﾒﾆｭｰF"
			xstrDateItemNm   = "売上日"
			xstrZenFrom      = DateAdd("yyyy", -1, apstrDateFrom)
			xSpan            = WeekDay(xstrZenFrom) - WeekDay(apstrDateFrom)
			If Abs(xSpan) < 4 Then
				xstrZenFrom = DateAdd("d", -xSpan, xstrZenFrom)
			Else
				xstrZenFrom = DateAdd("d", 7 - xSpan, xstrZenFrom)
			End If
			xSpan            = DateDiff("d", apstrDateFrom, apstrDateTo)
			xstrZenTo        = DateAdd("d", xSpan, xstrZenFrom)
	End Select
	
	'企業、店舗、ﾒﾆｭｰｸﾞﾙｰﾌﾟ、ﾒﾆｭｰ部門別のデータを登録
	xstrSql = ""
	xstrSql = xstrSql & "INSERT INTO SVA_Gﾒﾆｭｰ部門売上"
	xstrSql = xstrSql & "     ( SESSIONID"
	xstrSql = xstrSql & "     , 作成日時"
	xstrSql = xstrSql & "     , ﾒﾆｭｰ部門出力順"
	xstrSql = xstrSql & "     , ﾒﾆｭｰ部門名称"
	xstrSql = xstrSql & "     , 粗利"
	xstrSql = xstrSql & "     , 前年粗利"
	xstrSql = xstrSql & "     , 原価"
	xstrSql = xstrSql & "     , 前年原価"
	xstrSql = xstrSql & "     , 数量"
	xstrSql = xstrSql & "     , 前年数量"
	xstrSql = xstrSql & "     , 金額"
	xstrSql = xstrSql & "     , 前年金額 ) "
    xstrSql = xstrSql & "SELECT '" & apstrSessionID & "'"
    xstrSql = xstrSql & "     , '" & apstrDateTime & "'"
	xstrSql = xstrSql & "     , ROW_NUMBER() OVER (ORDER BY "
	Select Case apstrSort
		Case 1 'コード順
		Case 2 '数量順
			xstrSql = xstrSql & "当年数量 DESC,"
		Case 3 '金額順
			xstrSql = xstrSql & "当年金額 DESC,"
		Case 4 '粗利順
			xstrSql = xstrSql & "当年金額 - 当年原価 DESC,"
	End Select
	xstrSql = xstrSql & "WK_当年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, WK_当年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門CD, WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門名称"
	xstrSql = xstrSql & "       ) AS ﾒﾆｭｰ部門出力順"
	xstrSql = xstrSql & "     , WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門名称"
	xstrSql = xstrSql & "     , IsNull(SUM(当年金額), 0) - IsNull(SUM(当年原価), 0)"
	xstrSql = xstrSql & "     , IsNull(SUM(前年金額), 0) - IsNull(SUM(前年原価), 0)" 
	xstrSql = xstrSql & "     , IsNull(SUM(当年原価), 0)"
	xstrSql = xstrSql & "     , IsNull(SUM(前年原価), 0)"
	xstrSql = xstrSql & "     , IsNull(SUM(当年数量), 0)"
	xstrSql = xstrSql & "     , IsNull(SUM(前年数量), 0)"
	xstrSql = xstrSql & "     , IsNull(SUM(当年金額), 0)"
	xstrSql = xstrSql & "     , IsNull(SUM(前年金額), 0)"
	xstrSql = xstrSql & "  FROM M_店舗"

	xstrSql = xstrSql & "   INNER JOIN ( "

	xstrSql = xstrSql &     cfGetSelectedTenpoSubQuery(apintScreenId, aplngKigyoCd, apstrUserID, 0, "", apstrselKigyoCd, apstrselTenpoCd)
	xstrSql = xstrSql & "   ) WK_店舗選択 "
	xstrSql = xstrSql & "   ON M_店舗.企業CD = WK_店舗選択.企業CD "
	xstrSql = xstrSql & "   AND M_店舗.店舗CD = WK_店舗選択.店舗CD"

	xstrSql = xstrSql & "  LEFT JOIN"
	xstrSql = xstrSql & "       (SELECT 企業CD"
	xstrSql = xstrSql & "             , 店舗CD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xstrSql = xstrSql & "             , ﾒﾆｭｰ部門CD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰ部門名称"
	xstrSql = xstrSql & "             , SUM(売価金額) AS 当年金額"
	xstrSql = xstrSql & "             , SUM(数量)     AS 当年数量"
	xstrSql = xstrSql & "             , SUM(原価金額) AS 当年原価"
	xstrSql = xstrSql & "          FROM "

	xstrSql = xstrSql & cfGetJissekiDataSubQuery(xstrJissekiTblNm,apstrDateFrom,apstrDateTo,apintScreenId,aplngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)

	xstrSql = xstrSql & "         WHERE " & xstrDateItemNm & " BETWEEN '" & apstrDateFrom & "' AND '" & apstrDateTo & "'"
	xstrSql = xstrSql & "         GROUP BY"
	xstrSql = xstrSql & "               企業CD"
	xstrSql = xstrSql & "             , 店舗CD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xstrSql = xstrSql & "             , ﾒﾆｭｰ部門CD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰ部門名称"
	xstrSql = xstrSql & "       ) WK_当年ﾒﾆｭｰ"
	xstrSql = xstrSql & "    ON M_店舗.企業CD = WK_当年ﾒﾆｭｰ.企業CD"
	xstrSql = xstrSql & "   AND M_店舗.店舗CD = WK_当年ﾒﾆｭｰ.店舗CD"
	xstrSql = xstrSql & "  LEFT JOIN"
	xstrSql = xstrSql & "       (SELECT 企業CD"
	xstrSql = xstrSql & "             , 店舗CD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xstrSql = xstrSql & "             , ﾒﾆｭｰ部門CD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰ部門名称"
	xstrSql = xstrSql & "             , SUM(売価金額) 前年金額"
	xstrSql = xstrSql & "             , SUM(数量)     前年数量"
	xstrSql = xstrSql & "             , SUM(原価金額) 前年原価"
	xstrSql = xstrSql & "          FROM " 

	xstrSql = xstrSql & cfGetJissekiDataSubQuery(xstrJissekiTblNm,xstrZenFrom,xstrZenTo,apintScreenId,aplngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)

	xstrSql = xstrSql & "         WHERE " & xstrDateItemNm & " BETWEEN '" & xstrZenFrom & "' AND '" & xstrZenTo & "'"
	xstrSql = xstrSql & "         GROUP BY"
	xstrSql = xstrSql & "               企業CD"
	xstrSql = xstrSql & "             , 店舗CD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xstrSql = xstrSql & "             , ﾒﾆｭｰ部門CD"
	xstrSql = xstrSql & "             , ﾒﾆｭｰ部門名称"
	xstrSql = xstrSql & "       ) WK_前年ﾒﾆｭｰ"
	xstrSql = xstrSql & "    ON WK_当年ﾒﾆｭｰ.企業CD         = WK_前年ﾒﾆｭｰ.企業CD"
	xstrSql = xstrSql & "   AND WK_当年ﾒﾆｭｰ.店舗CD         = WK_前年ﾒﾆｭｰ.店舗CD"
	xstrSql = xstrSql & "   AND WK_当年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD   = WK_前年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xstrSql = xstrSql & "   AND WK_当年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 = WK_前年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xstrSql = xstrSql & "   AND WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門CD     = WK_前年ﾒﾆｭｰ.ﾒﾆｭｰ部門CD"
	xstrSql = xstrSql & "   AND WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門名称   = WK_前年ﾒﾆｭｰ.ﾒﾆｭｰ部門名称"
	xstrSql = xstrSql & " WHERE (   当年金額 Is Not Null OR 当年数量 Is Not Null OR 当年原価 Is Not Null"
	xstrSql = xstrSql & "        OR 前年金額 Is Not Null OR 前年数量 Is Not Null OR 前年原価 Is Not Null"
	xstrSql = xstrSql & "       )"
	xstrSql = xstrSql & " GROUP BY"
	Select Case apstrSort
		Case 1 'コード順
		Case 2 '数量順
			xstrSql = xstrSql & " 当年数量,"
		Case 3 '金額順
			xstrSql = xstrSql & " 当年金額,"
		Case 4 '粗利順
			xstrSql = xstrSql & " 当年金額 - 当年原価,"
	End Select
	xstrSql = xstrSql & "      WK_当年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xstrSql = xstrSql & "     , WK_当年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xstrSql = xstrSql & "     , WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門CD"
	xstrSql = xstrSql & "     , WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門名称"

	'SQL実行
	objConn.execute xstrSql
	If err <> 0 Then
		call asEditError(SQL_NG, 1)
		Call csOutputLogTxt(err.number, "afInsertWorkDataGrafh(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error", apstrPrcID)
		Exit Function
	End If
	
	'データ存在チェック
	xstrSql = ""
	xstrSql = xstrSql & "SELECT IsNull(SUM(金額) + SUM(前年金額) + SUM(数量) + SUM(前年数量), 0)"
	xstrSql = xstrSql & "  FROM SVA_Gﾒﾆｭｰ部門売上"
	xstrSql = xstrSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xstrSql = xstrSql & "   AND 作成日時  = '" & apstrDateTime & "'"

	'SQL実行
	Select Case cfMkArraySearchData(xstrSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			call asEditError(SQL_NG, 1)
			Call csOutputLogTxt(err.number, "afInsertWorkDataGrafh(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error", apstrPrcID)
			Exit Function
		Case SQL_DATA_NONE
			Call asEditError(SQL_DATA_NONE, 1)
			Exit Function
		Case SQL_SUCCESS
			If xarrTempTbl(0,0) = "0" Then
				Call asEditError(SQL_DATA_NONE, 1)
				Exit Function
			End If
	End Select
	
	
	'構成比を更新
	If apstrReqOutputGraph = "2" Then
		xstrSql = ""
		xstrSql = xstrSql & "UPDATE SVA_Gﾒﾆｭｰ部門売上"
		xstrSql = xstrSql & "   SET 金額構成比     = CASE WHEN 金額合計 = 0     THEN 0 ELSE Round((金額 / 金額合計), 4) * 100 END"
		xstrSql = xstrSql & "     , 前年金額構成比 = CASE WHEN 前年金額合計 = 0 THEN 0 ELSE Round((前年金額 / 前年金額合計), 4) * 100 END"
		xstrSql = xstrSql & "     , 数量構成比     = CASE WHEN 数量合計 = 0     THEN 0 ELSE Round((数量 / 数量合計), 4) * 100 END"
		xstrSql = xstrSql & "     , 前年数量構成比 = CASE WHEN 前年数量合計 = 0 THEN 0 ELSE Round((前年数量 / 前年数量合計), 4) * 100 END"
		xstrSql = xstrSql & "  FROM SVA_Gﾒﾆｭｰ部門売上"
		xstrSql = xstrSql & "  LEFT JOIN"
		xstrSql = xstrSql & "       (SELECT SESSIONID"
		xstrSql = xstrSql & "             , 作成日時"
		xstrSql = xstrSql & "             , SUM(金額) AS 金額合計"
		xstrSql = xstrSql & "             , SUM(前年金額) AS 前年金額合計"
		xstrSql = xstrSql & "             , SUM(数量) AS 数量合計"
		xstrSql = xstrSql & "             , SUM(前年数量) AS 前年数量合計"
		xstrSql = xstrSql & "          FROM SVA_Gﾒﾆｭｰ部門売上"
		xstrSql = xstrSql & "         GROUP BY"
		xstrSql = xstrSql & "               SESSIONID"
		xstrSql = xstrSql & "             , 作成日時"
		xstrSql = xstrSql & "       ) WK_合計"
		xstrSql = xstrSql & "    ON SVA_Gﾒﾆｭｰ部門売上.SESSIONID = WK_合計.SESSIONID"
		xstrSql = xstrSql & "   AND SVA_Gﾒﾆｭｰ部門売上.作成日時  = WK_合計.作成日時"
		xstrSql = xstrSql & " WHERE SVA_Gﾒﾆｭｰ部門売上.SESSIONID = '" & apstrSessionID & "'"
		xstrSql = xstrSql & "   AND SVA_Gﾒﾆｭｰ部門売上.作成日時  = '" & apstrDateTime & "'"

		'SQL実行
		objConn.execute xstrSql
		If err <> 0 Then
			call asEditError(SQL_NG, 1)
			Call csOutputLogTxt(err.number, "afInsertWorkDataGrafh(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error", apstrPrcID)
			Exit Function
		End If
		
	End If

	'正常終了
	afInsertWorkDataGrafh = True
	
End Function

Function afUpdateWorkDataDisplayName()
'************************************************************************
'*  関数名	　: Function afUpdateWorkDataDisplayName() 
'*  版数	　: 001
'*  機能概要　: ワークデータの表示企業/店舗名を更新
'*  引数	　: 無し
'*  戻り値	　: True:成功 False:失敗
'*  備考	　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************
	Dim xstrSql
	Dim xCnt
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM

On Error Resume Next
	
	afUpdateWorkDataDisplayName = False
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	if not cfGetRptDispConf(aplngKigyoCd, aplngTenpoCd, apstrRiyoKbn, _
							"SVA_ﾒﾆｭｰ部門売上", "企業CD", "店舗CD", _
							xstrJoinSql, _
							xstrItemKigyoCD_L, xstrItemKigyoNM_L , _
							xstrItemKigyoDisp_R, xstrItemTenpoNM , _
							false) then					
		'エラー
		call asEditError(SQL_NG, 1)
		call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",apstrPrcID)
		exit function
	end if

	'----------------------------------------------
	'　企業情報をUPDATE
	'----------------------------------------------		
	xstrSql = ""
	xstrSql = xstrSql & "UPDATE SVA_ﾒﾆｭｰ部門売上"
	xstrSql = xstrSql & "   SET 企業CDL   = " & xstrItemKigyoCD_L
	xstrSql = xstrSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xstrSql = xstrSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xstrSql = xstrSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xstrSql = xstrSql & "  FROM SVA_ﾒﾆｭｰ部門売上"
	xstrSql = xstrSql & xstrJoinSql
	xstrSql = xstrSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xstrSql = xstrSql & "   AND 作成日時  = '" & apstrDateTime & "'"

	'SQL実行
	objConn.execute xstrSql,xCnt

	If err <> 0 Then
		call asEditError(SQL_NG, 1)
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error", apstrPrcID)
		Exit Function
	End If


	'----------------------------------------------
	'　総合計の企業情報をUPDATE
	'----------------------------------------------	
	xstrSql = ""
	xstrSql = xstrSql & " UPDATE SVA_ﾒﾆｭｰ部門売上"
	xstrSql = xstrSql & "    SET 企業CDL   = WK_名称.企業CDL"
	xstrSql = xstrSql & "      , 企業名称L = WK_名称.企業名称L"
	xstrSql = xstrSql & "   FROM ("
	xstrSql = xstrSql & "         SELECT 企業CDL,企業名称L"
	xstrSql = xstrSql & "           FROM SVA_ﾒﾆｭｰ部門売上"
	xstrSql = xstrSql & "          WHERE SESSIONID = '" & apstrSessionID & "'"
	xstrSql = xstrSql & "            AND 作成日時  = '" & apstrDateTime & "'"
	xstrSql = xstrSql & "            AND 企業CD    <> 99999999"
	xstrSql = xstrSql & "            AND 店舗CD    <> 99999"
	xstrSql = xstrSql & "          GROUP BY 企業CDL,企業名称L"
	xstrSql = xstrSql & "        ) WK_名称"
	xstrSql = xstrSql & "  WHERE SESSIONID = '" & apstrSessionID & "'"
	xstrSql = xstrSql & "    AND 作成日時  = '" & apstrDateTime & "'"
	xstrSql = xstrSql & "    AND 企業CD    = 99999999"
	xstrSql = xstrSql & "    AND 店舗CD    = 99999"

	'SQL実行
	objConn.execute xstrSql,xCnt

	If err <> 0 Then
		call asEditError(SQL_NG, 1)
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error", apstrPrcID)
		Exit Function
	End If

	'正常終了
	afUpdateWorkDataDisplayName = True
End Function
%>

<%
Function afInsertWorkDataTotal()
'************************************************************************
'*  関数名	　: Function afInsertWorkDataTotal() 
'*  版数	　: 001
'*  機能概要　: ワークテーブルに合計データを登録する
'*  引数	　: 無し
'*  戻り値	　: True:成功 False:失敗
'*  備考	　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************
	Dim xstrSql

On Error Resume Next
	
	afInsertWorkDataTotal = False

	'SQL文生成
	xstrSql = ""
	xstrSql = xstrSql & "INSERT INTO SVA_ﾒﾆｭｰ部門売上"
	xstrSql = xstrSql & "     ( SESSIONID"
	xstrSql = xstrSql & "     , 作成日時"
	xstrSql = xstrSql & "     , 企業CD"
	xstrSql = xstrSql & "     , 企業CDL"
	xstrSql = xstrSql & "     , 店舗CD"
	xstrSql = xstrSql & "     , 天候"
	xstrSql = xstrSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xstrSql = xstrSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xstrSql = xstrSql & "     , ﾒﾆｭｰ部門CD"
	xstrSql = xstrSql & "     , ﾒﾆｭｰ部門名称"
	xstrSql = xstrSql & "     , 対象日"
	xstrSql = xstrSql & "     , 数量"
	xstrSql = xstrSql & "     , 合計数量"
	xstrSql = xstrSql & "     , 金額"
	xstrSql = xstrSql & "     , 合計金額"
	xstrSql = xstrSql & "     , 原価"
	xstrSql = xstrSql & "     , 合計原価"
	xstrSql = xstrSql & "     , 粗利"
	xstrSql = xstrSql & "     , 合計粗利 ) "
	xstrSql = xstrSql & "SELECT SVA_ﾒﾆｭｰ部門売上.SESSIONID"
	xstrSql = xstrSql & "     , SVA_ﾒﾆｭｰ部門売上.作成日時"
	xstrSql = xstrSql & "     , 99999999"
	xstrSql = xstrSql & "     , NULL"
	xstrSql = xstrSql & "     , 99999"
	xstrSql = xstrSql & "     , 0"
	xstrSql = xstrSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xstrSql = xstrSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xstrSql = xstrSql & "     , ﾒﾆｭｰ部門CD"
	xstrSql = xstrSql & "     , ﾒﾆｭｰ部門名称"
	xstrSql = xstrSql & "     , CASE CHARINDEX('天候', 対象日) WHEN 0 THEN 対象日 ELSE LEFT (対象日, CHARINDEX('天候', 対象日) - 2) END 対象日"
	xstrSql = xstrSql & "     , SUM(数量)"
	xstrSql = xstrSql & "     , WK_全店計.合計数量"
	xstrSql = xstrSql & "     , SUM(金額)"
	xstrSql = xstrSql & "     , WK_全店計.合計金額"
	xstrSql = xstrSql & "     , SUM(原価)"
	xstrSql = xstrSql & "     , WK_全店計.合計原価"
	xstrSql = xstrSql & "     , SUM(粗利)"
	xstrSql = xstrSql & "     , WK_全店計.合計粗利"
	xstrSql = xstrSql & "  FROM SVA_ﾒﾆｭｰ部門売上"
	xstrSql = xstrSql & "  LEFT JOIN"
	xstrSql = xstrSql & "       (SELECT SESSIONID"
	xstrSql = xstrSql & "             , 作成日時"
	xstrSql = xstrSql & "             , SUM(金額) 合計金額"
	xstrSql = xstrSql & "             , SUM(数量) 合計数量"
	xstrSql = xstrSql & "             , SUM(原価) 合計原価"
	xstrSql = xstrSql & "             , SUM(粗利) 合計粗利"
	xstrSql = xstrSql & "          FROM SVA_ﾒﾆｭｰ部門売上"
	xstrSql = xstrSql & "         WHERE SESSIONID='" & apstrSessionID & "'"
	xstrSql = xstrSql & "           AND 作成日時='" & apstrDateTime & "'"
	xstrSql = xstrSql & "         GROUP BY"
	xstrSql = xstrSql & "               SESSIONID"
	xstrSql = xstrSql & "             , 作成日時"
	xstrSql = xstrSql & "       ) WK_全店計"
	xstrSql = xstrSql & "    ON SVA_ﾒﾆｭｰ部門売上.SESSIONID = WK_全店計.SESSIONID"
	xstrSql = xstrSql & "   AND SVA_ﾒﾆｭｰ部門売上.作成日時  = WK_全店計.作成日時"
	xstrSql = xstrSql & " WHERE SVA_ﾒﾆｭｰ部門売上.SESSIONID = '" & apstrSessionID & "'"
	xstrSql = xstrSql & "   AND SVA_ﾒﾆｭｰ部門売上.作成日時  = '" & apstrDateTime & "'"
	xstrSql = xstrSql & " GROUP BY"
	xstrSql = xstrSql & "       SVA_ﾒﾆｭｰ部門売上.SESSIONID"
	xstrSql = xstrSql & "     , SVA_ﾒﾆｭｰ部門売上.作成日時"
	xstrSql = xstrSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xstrSql = xstrSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xstrSql = xstrSql & "     , ﾒﾆｭｰ部門CD"
	xstrSql = xstrSql & "     , ﾒﾆｭｰ部門名称"
	xstrSql = xstrSql & "     , CASE CHARINDEX('天候', 対象日) WHEN 0 THEN 対象日 ELSE LEFT (対象日, CHARINDEX('天候', 対象日) - 2) END"
	xstrSql = xstrSql & "     , WK_全店計.合計金額"
	xstrSql = xstrSql & "     , WK_全店計.合計数量"
	xstrSql = xstrSql & "     , WK_全店計.合計原価"
	xstrSql = xstrSql & "     , WK_全店計.合計粗利"

	'SQL実行
	objconn.execute xstrSql

	If err <> 0 Then
		call asEditError(SQL_NG, 1)
		Call csOutputLogTxt(err.number, "afInsertWorkDataTotal(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error", apstrPrcID)
		Exit Function
	End If
	
	'正常終了
	afInsertWorkDataTotal = True

End Function
%>

<%
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  版数　　　: 001
'*  機能概要　: 店舗セレクトボックス内容を取得する
'*  引数　　　: 
'*  戻り値　　: True:成功
'*  　　　　　: False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************
	Dim xstrSql
	Dim xResult
	
	afGetTenpoData = false

	'SQL作成
	xstrSql = "SELECT 店舗CD, 店舗名称,企業CD "
	xstrSql = xstrSql & " FROM SVA_ﾒﾆｭｰ部門売上 "
	xstrSql = xstrSql & " where SESSIONID = '" & apstrSessionID & "'"
	xstrSql = xstrSql & " and 作成日時 = '" & apstrDateTime & "'"
	'------------------------------------------------------
	'	出力内容
	'------------------------------------------------------
	select case apstrReqOutputContent
	case "0"
		'店舗明細
		xstrSql = xstrSql & " AND 店舗CD <> 99999 "  	
	case "1"
		'総合計
		xstrSql = xstrSql & " AND 店舗CD = 99999 "  	
		xstrSql = xstrSql & " AND 企業CD = 99999999 "
	end select

	xstrSql = xstrSql & " group by 企業CD,店舗CD, 店舗名称"
	xstrSql = xstrSql & " ORDER BY"
	xstrSql = xstrSql & "     CASE "
	xstrSql = xstrSql & "         WHEN 企業CD = " & aplngKigyoCd 
	xstrSql = xstrSql & "         THEN 0 "
	xstrSql = xstrSql & "         ELSE 企業CD "
	xstrSql = xstrSql & "         END"
	xstrSql = xstrSql & "     , 店舗CD"


	xstrSql = ""
	xstrSql = xstrSql & " SELECT"
	xstrSql = xstrSql & "     店舗CD"
	xstrSql = xstrSql & "     , 店舗名称"
	xstrSql = xstrSql & "     , 企業CD"
	xstrSql = xstrSql & "     , CASE "
	xstrSql = xstrSql & "         WHEN 企業CD = " & aplngKigyoCd 
	xstrSql = xstrSql & "         THEN 0 "
	xstrSql = xstrSql & "         ELSE 企業CD "
	xstrSql = xstrSql & "         END "
	xstrSql = xstrSql & " FROM"
	xstrSql = xstrSql & "     SVA_ﾒﾆｭｰ部門売上 "
	xstrSql = xstrSql & " WHERE"
	xstrSql = xstrSql & "     SESSIONID = '" & apstrSessionID & "'"
	xstrSql = xstrSql & "     AND 作成日時 = '" & apstrDateTime & "'"
	xstrSql = xstrSql & "	  AND 店舗CD <> 99999 "
	select case apstrReqOutputContent
	case "1"
		'総合計
		xstrSql = xstrSql & " AND 店舗CD = 99999 "  	
		xstrSql = xstrSql & " AND 企業CD = 99999999 "
	end select
	xstrSql = xstrSql & " GROUP BY"
	xstrSql = xstrSql & "     企業CD"
	xstrSql = xstrSql & "     , 店舗CD"
	xstrSql = xstrSql & "     , 店舗名称 "
	select case apstrReqOutputContent
	case "1","2"
		xstrSql = xstrSql & " UNION "
		xstrSql = xstrSql & " SELECT"
		xstrSql = xstrSql & "     99999"
		xstrSql = xstrSql & "     , '総合計'"
		xstrSql = xstrSql & "     , 99999999"
		xstrSql = xstrSql & "     , 99999999 "
	end select
	xstrSql = xstrSql & " ORDER BY"
	xstrSql = xstrSql & "     CASE "
	xstrSql = xstrSql & "         WHEN 企業CD = " & aplngKigyoCd 
	xstrSql = xstrSql & "         THEN 0 "
	xstrSql = xstrSql & "         ELSE 企業CD "
	xstrSql = xstrSql & "         END"
	xstrSql = xstrSql & "     , 店舗CD"

	'SQL実行
	select case cfMkArraySearchData(xstrSql, apintSelTenpoCnt, apstrSelTenpoData, False)
		case SQL_SUCCESS
			if cstr(apstrSelTenpoCd_Meisai) = "" then
				'初回起動時の場合、検索対象の店舗CDを設定
				apstrSelTenpoCd_Meisai = apstrSelTenpoData(0,0)
				apstrSelKigyoCd_Meisai = apstrSelTenpoData(2,0)
			end if
		case SQL_DATA_NONE
			Call asEditError(SQL_DATA_NONE, 1)
			exit function
		case SQL_NG
			Call asEditError(SQL_NG, 1)
			Call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error",apstrPrcID)
			exit function
	end select

	'ｼﾞｰ・ｻﾞｰの場合は表示企業名称を取得
	if apintScreenId = 1 or apintScreenId = 2 then
		'総合計
		if cstr(apstrSelTenpoCd_Meisai) = "99999" then
			'「選択なし」以外
			if apstrselKigyoCd <> "0" then
				If Not(afGetKigyoNm(apstrselKigyoCd)) then
					exit function
				end if
			end if
		else
			If Not(afGetKigyoNm(apstrSelKigyoCd_Meisai)) then
				exit function
			end if
		end if
	end if

	afGetTenpoData = true

end function
%>

<%
Function afMakeDataSql()
'************************************************************************
'*  関数名　　: Function afMakeDataSql() 
'*  版数　　　: 001
'*  機能概要　: 表示用のSQL文を作成
'*  引数　　　: 無し
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:成功
'*  　　　　　: SQL_DATA_NONE/SQL_NG:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************
	Dim xCnt
	Dim xExecuteFlg
	Dim xIdx

	if apintDispMode = P_CON_GRAPH then
		'グラフの場合
		apstrSql = ""
		'抽出SQL作成
		apstrSql = ""
		apstrSql = apstrSql & "SELECT *, FLOOR((ﾒﾆｭｰ部門出力順-1)/" & apstrReqGraphPage & ") AS 改ページキー"
	
		'実数グラフ
		If apstrReqOutputGraph = "1" Then
			Select Case apstrReqGraph
				Case "1"
					apstrSql = apstrSql & ", 金額 AS 表示額, 前年金額 AS 前年表示額, '金額' AS Text表示額, '前年金額' AS Text前年表示額"
				Case "2"
					apstrSql = apstrSql & ", 原価 AS 表示額, 前年原価 AS 前年表示額, '原価' AS Text表示額, '前年原価' AS Text前年表示額"
				Case "3"
					apstrSql = apstrSql & ", 粗利 AS 表示額, 前年粗利 AS 前年表示額, '粗利' AS Text表示額, '前年粗利' AS Text前年表示額"
			End Select
		End If
		apstrSql = apstrSql & "  FROM SVA_Gﾒﾆｭｰ部門売上"
		apstrSql = apstrSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		apstrSql = apstrSql & "   AND 作成日時  = '" & apstrDateTime & "'"
		apstrSql = apstrSql & " ORDER BY"
		apstrSql = apstrSql & "       ﾒﾆｭｰ部門出力順"
	else
		if (apintDispMode = P_CON_MEISAI_DISP) And (apintTenpoKbn = 1) then
			'リストの中身をチェックし、店舗のデータが存在しない場合は、店舗コードと企業コードを条件にしない
			xExecuteFlg = false
			for xIdx = 0 to ubound(apstrSelTenpoData, 2)
				if (cstr(apstrSelTenpoData(0, xIdx)) = cstr(apstrSelTenpoCd_Meisai)) and _
				   (cstr(apstrSelTenpoData(2, xIdx)) = cstr(apstrSelKigyoCd_Meisai)) then 
					xExecuteFlg = true
					Exit For
				end if
			next
		else
			xExecuteFlg = true
		end if

		'プレビュー/明細表示の場合
		apstrSql = ""
		apstrSql = apstrSql & "SELECT *"
		apstrSql = apstrSql & "     , Right('0000000' + Convert(Varchar, 企業CD), 8) + Right('0000' + Convert(Varchar, 店舗CD), 5) AS 改ページキー"
		If apstrSort = "1" Then
			'出力順がコード順の場合、ﾒﾆｭｰｸﾞﾙｰﾌﾟCD/名称ごとの計を出力する
			apstrSql = apstrSql & "     , Right('0000000' + Convert(Varchar, 企業CD), 8) + Right('0000' + Convert(Varchar, 店舗CD), 5) + Right('000' + Convert(Varchar, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD), 4) + ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 AS ﾒﾆｭｰｸﾞﾙｰﾌﾟKEY"
		End If
		apstrSql = apstrSql & "  FROM SVA_ﾒﾆｭｰ部門売上"
		apstrSql = apstrSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		apstrSql = apstrSql & "   AND 作成日時  = '" & apstrDateTime & "'"

	'------------------------------------------------------
	'	出力内容
	'------------------------------------------------------
		select case apstrReqOutputContent
		case "0"
			'店舗明細
			apstrSql = apstrSql & " AND 店舗CD <> 99999 "
			if xExecuteFlg = true then	
				if apstrSelTenpoCd_Meisai <> "" and _
				   apstrSelKigyoCd_Meisai <> "" then
					apstrSql = apstrSql & " AND 店舗CD = " & apstrSelTenpoCd_Meisai
					apstrSql = apstrSql & " AND 企業CD = " & apstrSelKigyoCd_Meisai
				end if
			end if
		case "1"
			'総合計
			apstrSql = apstrSql & " AND 店舗CD = 99999 "  	
			apstrSql = apstrSql & " AND 企業CD = 99999999 "
		case "2"
			'店舗明細+総合計
			'------------------------------------------------------
			'	明細の場合はここに店舗ｺｰﾄﾞ条件を入れる
			'------------------------------------------------------
			if xExecuteFlg = true then	
				if apstrSelTenpoCd_Meisai <> "" and _
				   apstrSelKigyoCd_Meisai <> "" then
					apstrSql = apstrSql & " AND 店舗CD = " & apstrSelTenpoCd_Meisai
					apstrSql = apstrSql & " AND 企業CD = " & apstrSelKigyoCd_Meisai
				end if
			end if
		end select
	
		apstrSql = apstrSql & " ORDER BY "
		Select Case apintScreenId
			Case "2", "3"
				apstrSql = apstrSql & "CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END, 店舗CD"
			Case Else
				apstrSql = apstrSql & "企業CD, 店舗CD"
		End Select
		Select Case apstrSort
			Case "1" 'コード順
			Case "2" '数量順
				apstrSql = apstrSql & ", 数量 DESC"
			Case "3" '金額順
				apstrSql = apstrSql & ", 金額 DESC"
			Case "4" '粗利順
				apstrSql = apstrSql & ", 粗利 DESC"
		End Select
		apstrSql = apstrSql & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門CD, ﾒﾆｭｰ部門名称"
	end if

	select case cfMkArraySearchData(apstrSql, aparrMeisaiDataCount, aparrMeisaiData, False)
		case SQL_SUCCESS
			afMakeDataSql = SQL_SUCCESS
		case SQL_DATA_NONE
			if apstrReqOutputContent = "2" and (apblnDiffKigyo = true Or apblnDiffKigyo = "True") And Cstr(apstrSelKigyoCd_Meisai)  = "99999999" then
				afMakeDataSql = SQL_SUCCESS
			else
				call asEditError(SQL_DATA_NONE, 1)
				afMakeDataSql = SQL_DATA_NONE
			end if
			exit function
		case SQL_NG
			call asEditError(SQL_NG, 1)
			call csOutputLogTxt(err.number, "afMakeDataSql(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error",apstrPrcID)
			afMakeDataSql = SQL_NG
			exit function
	end select

End Function
%>

<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功
'*  　　　　　: False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	If apstrSort = "1" Then
		xobjSvf.pLayoutFileName = "tar040_1.xml"
	Else
		xobjSvf.pLayoutFileName = "tar040_2.xml"
	End If
	
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	Select Case apstrSort
		Case 1 'コード順
			xobjSvf.AddItemAssign "Text表示順" , "コード順"
		Case 2 '数量順
			xobjSvf.AddItemAssign "Text表示順" , "数量順"
		Case 3 '金額順
			xobjSvf.AddItemAssign "Text表示順" , "金額順"
		Case 4 '粗利順
			xobjSvf.AddItemAssign "Text表示順" , "粗利順"
	End Select
	
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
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
			SubPdfWin = window.open('../tar040/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)

		//-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If

	if apintPageMode = P_CON_DISP_MEISAI then 
%>
		<script Language="JavaScript">
		<!--
			//詳細分析ﾎﾞﾀﾝを表示
			asjSetImgBunsekiDisplay(1);
		//-->
		</script>
<%	End If 

	afOpenReportHTML = True
End Function
%>

<%
Function afOpenGraphHTML()
'************************************************************************
'*  関数名　　: Function afOpenGraphHTML() 
'*  版数　　　: 001
'*  機能概要　: グラフ表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功
'*  　　　　　: False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'*  　　　　　: Rev 11.8.5 実数グラフ時のタイトルの誤りを修正 by 田坂
'************************************************************************
	Dim xIdx
	Dim xstrSql
	Dim xobjSvf
	Dim xstrTitle
	Dim xarrTempTbl()
	Dim xintTempCnt
	
On Error Resume Next
	
	afOpenGraphHTML = False
	
	'★ タイトル作成
	xstrTitle = ""
	xstrTitle = xstrTitle & "ﾒﾆｭｰ部門別売上"

	'グラフ出力(実数グラフ/構成比グラフ)
	If apstrReqOutputGraph = "1" Then
		xstrTitle = xstrTitle & "（金額・数量）"
	Else
		xstrTitle = xstrTitle & "（構成比）"
	End If

	if apstrselTenpoCd = "0" then
		'店舗選択無しの場合
		If apstrselKigyoCd = "0" Then
			'企業選択無しの場合
			xstrTitle = xstrTitle & " 【全店舗合計】 "
		Else
			'企業選択有りの場合、企業名取得
			xstrSql = "SELECT 企業略称 FROM M_企業 WHERE 企業CD = " & apstrselKigyoCd
			'SQL実行
			Select Case cfMkArraySearchData(xstrSql, xintTempCnt, xarrTempTbl, False)
				Case SQL_NG, SQL_DATA_NONE
					Call csOutputLogTxt(err.number, "afOpenGraphHTML(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error", apstrPrcID)
					Exit Function
			End Select
			xstrTitle = xstrTitle & " 【" & xarrTempTbl(0, 0) & " 合計】 "
		End If
	Else
		'店舗選択有りの場合
		If InStr(apstrselTenpoCd, ",") <> 0 Then
			'店舗複数選択の場合
			xstrTitle = xstrTitle & " 【合計】 "
		Else
			'店舗選択が一つだけの場合、店舗名取得
			xstrSql = xstrSql & "SELECT 店舗名称"
			xstrSql = xstrSql & "  FROM M_店舗"
			xstrSql = xstrSql & "   INNER JOIN ( "
			xstrSql = xstrSql &     cfGetSelectedTenpoSubQuery(apintScreenId, aplngKigyoCd, apstrUserID, 0, "", apstrselKigyoCd, apstrselTenpoCd)
			xstrSql = xstrSql & "   ) WK_店舗選択 "
			xstrSql = xstrSql & "   ON M_店舗.企業CD = WK_店舗選択.企業CD "
			xstrSql = xstrSql & "   AND M_店舗.店舗CD = WK_店舗選択.店舗CD"

			'SQL実行
			Select Case cfMkArraySearchData(xstrSql, xintTempCnt, xarrTempTbl, False)
				Case SQL_NG, SQL_DATA_NONE
					Call csOutputLogTxt(err.number, "afOpenGraphHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPrcID)
					Exit Function
			End Select
			xstrTitle = xstrTitle & " 【" & xarrTempTbl(0, 0) & "】 "
			
		End If
	End If 
	Select Case apintReqJyoken
		Case 1
			If apstrDateFrom = apstrDateTo Then
				xstrTitle = xstrTitle & apstrDateFrom & "年度　"
			Else
				xstrTitle = xstrTitle & apstrDateFrom & "年度～" & apstrReqDateTo & "年度　"
			End If
		Case 2
			If apstrDateFrom = apstrDateTo Then
				xstrTitle = xstrTitle & apstrDateFrom & "月度　"
			Else
				xstrTitle = xstrTitle & apstrDateFrom & "月度～" & apstrDateTo & "月度　"
			end If
		Case "3"
			If apstrDateFrom = apstrDateTo Then
				xstrTitle = xstrTitle & apstrDateFrom & "　"
			Else
				xstrTitle = xstrTitle & apstrDateFrom & "～" & apstrDateTo & "　"
			End If
	End Select
	Select Case apstrSort
		Case 1 'コード順
			xstrTitle = xstrTitle & "(コード順)"
		Case 2 '数量順
			xstrTitle = xstrTitle & "(数量順)"
		Case 3 '金額順
			xstrTitle = xstrTitle & "(金額順)"
		Case 4 '粗利順
			xstrTitle = xstrTitle & "(粗利順)"
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	If apstrReqOutputGraph = "1" Then
		'実数グラフ
		xobjSvf.pLayoutFileName = "tar040g_1.xml"
	Else
		'構成比グラフ
		xobjSvf.pLayoutFileName = "tar040g_2.xml"
	End If
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "タイトル" , xstrTitle
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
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
			SubPdfWin = window.open('../tar040/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)

		//-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If
	
	'正常終了
	afOpenGraphHTML = True

End Function
%>


<%
Sub asMakeHTML_Meisai()
'************************************************************************
'*  関数名　　: Sub asMakeHTML_Meisai() 
'*  版数　　　: 001
'*  機能概要　: 明細出力処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'*          　: Rev 11.8.5 コード順時のセル背景色追加 by 田坂
'************************************************************************
	Dim xstrBackBtn
	Dim xstrNextBtn
	Dim xstrBtnTable
	Dim xintSelectIdx
	Dim xIdx
	Dim xstrBGColor
	Dim xstrBorder
	Dim xstrMenuGroupName

	'構成比計算用
	Dim xcurS_Kosei
	Dim xcurK_Kosei
	Dim xcurA_Kosei

	'メニュー部門合計表示用
	Dim xblnGokeiFlg
	Dim xlngSuryo_Kei
	Dim xcurS_Kosei_Kei
	Dim xlngKingaku_Kei
	Dim xcurK_Kosei_Kei
	Dim xlngGenka_Kei
	Dim xlngArari_Kei
	Dim xcurA_Kosei_Kei

	Dim xIdxForColor	'色設定用

	if apstrReqOutputContent = "2" and apintSelTenpoCnt = 1 and apstrSelTenpoCd_Meisai = "99999" and apstrSelKigyoCd_Meisai = "99999999" then
	
%>
	<div id="divError" style="width:100%; height: auto !important;">
	  <table border="0" cellspacing="0" cellpadding="0" align="center" width="100%" height="50px">
		<tr valign="center">
			<td nowrap align="center">
				<span style="color: red; font-weight: bold;"><% = MSG_ERR018 %></span>
			</td>
		</tr>
	  </table>
	</div>
<%
		exit sub
	end if

	'初期化
	xstrBackBtn = "hidden"
	xstrNextBtn = "hidden"
	xstrBtnTable = "display:none;"

	if apintTenpoKbn = 1 then
		'店舗セレクトボックスの現在選択されているデータ位置を取得(本部ログイン時のみ)
		for xIdx = 0 to ubound(apstrSelTenpoData, 2)
			if (cstr(apstrSelTenpoData(0, xIdx)) = cstr(apstrSelTenpoCd_Meisai)) and _
			   (cstr(apstrSelTenpoData(2, xIdx)) = cstr(apstrSelKigyoCd_Meisai)) then 
				xintSelectIdx = xIdx
			end if
		next
	
		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		if 0 < xintSelectIdx then
			xstrBackBtn = "visible"
		end if 
	
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		if xintSelectIdx < ubound(apstrSelTenpoData, 2) then
			xstrNextBtn = "visible"
		end if
	end if
	
	'いずれかのボタンが表示されている場合はボタン領域を表示
	if xstrBackBtn = "visible" or xstrNextBtn = "visible" then
		xstrBtnTable = "display:block;"
	end if


%>
  <form name="frmMeisai">
<!-- 前へ / 次へ ボタン -->
<div id="divMeisai_jouken" style="width:850px;">
	<br>
	<table style="<%=xstrBtnTable%>;">
	  <tr>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" id="btnPrevData" alt="前のデータ"
	           onclick="asjBtnMovePage('0');" style="visibility:<%=xstrBackBtn%>" />
	    </td>
	    <td width="10px">&nbsp;</td>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" id="btnNextData" alt="次のデータ"
	           onclick="asjBtnMovePage('1');" style="visibility:<%=xstrNextBtn%>" />
	    </td>
	  </tr>
	</table>


<!-- 検索条件表示部 -->
	<% Call asMakeKensakuInfoHTML %>

<!-- PDF出力ﾎﾞﾀﾝ表示 -->
<% '本部ログイン時
	if apintTenpoKbn = 1 Then %>
		<br>
		<table>
			<tr>
<% '選択店舗が一件以上存在する場合
   if apintSelTenpoCnt > 1 then %>
			  <td>
				<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnOutPDFAll" alt="全店舗PDF出力"
		           onclick="asjOutPDFAllOnClick();" />&nbsp;&nbsp;&nbsp;
			  </td>
<% end if %>
		      <td>
		        <img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnOutPDF" alt="選択店舗PDF出力"
		           onclick="asjOutPDFOnClick();" />
		      </td>
			</tr>
		</table>
<% else %>
		<br>
		<table>
			<tr>
			  <td>
				<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnOutPDFAll" alt="データ出力"
		           onclick="asjOutPDFOnClick();" />&nbsp;&nbsp;&nbsp;
			  </td>
			</tr>
		</table>
<% end if %>
</div>


<!-- ページ遷移用hidden -->
	<input type="hidden" name="hidSelPos" value="<%=xintSelectIdx%>">
	<input type="hidden" name="hidDateTime" value="<%=apstrDateTime%>">
	<input type="hidden" name="hidKigyoCd" value="<%=aplngKigyoCd%>">
	<input type="hidden" name="selMeisaiList">

	<input type="hidden" id="hidblnDiffKigyo" value="<%=apblnDiffKigyo%>">

<%
	if apintReqJyoken <> 3 and apblnDiffKigyo = false Then
		apstrReportDate = apstrReportDate & "  " & Left (apstrUpdDateFrom, 4)    & "年"
		apstrReportDate = apstrReportDate & Mid  (apstrUpdDateFrom, 6, 2) & "月"
		apstrReportDate = apstrReportDate & Right(apstrUpdDateFrom, 2)    & "日 ～ "
		apstrReportDate = apstrReportDate & Left (apstrUpdDateTo, 4)      & "年"
		apstrReportDate = apstrReportDate & Mid  (apstrUpdDateTo, 6, 2)   & "月"
		apstrReportDate = apstrReportDate & Right(apstrUpdDateTo, 2)      & "日"
	end if
%>
	<script Language="JavaScript">
		$("#hidTaishoubi").val("<%=apstrReportDate%>");
	</script>
<%
	if aparrMeisaiDataCount = 0 and apblnDiffKigyo = "True" then
%>

  </form>
	<script Language="JavaScript">
	<!--
		//詳細分析ﾎﾞﾀﾝを表示
		asjSetImgBunsekiDisplay(1);
		
		// 選択されている店舗CDをfrmKensakuに移送
		frmKensaku.hidSelMeisaiKigyoCd.value = '<%=apstrSelKigyoCd_Meisai%>';
		frmKensaku.hidSelMeisaiTenpoCd.value = '<%=apstrSelTenpoCd_Meisai%>';

		// 検索条件Cookie保存
		asjSetCookieForPageMove();

		$("#btnOutPDFAll").show();
		$("#btnOutPDF").hide();
//		$("#taishoubi").text("  ：   "+$("#hidTaishoubi").val());

	-->
	</script>
<%
		call asEditError(3, 1)
		exit sub
	end if
%>

<!-- 明細部 -->
	<br>
	<div id="divMeisaiTable">
	<table class="tbl_radius tbl_shadow tbl_center" style="width:1000px;">
		<colgroup>
			<col width="200px" />
			<col width="200px" />
			<col width="80px" />
			<col width="60px" />
			<col width="80px" />
			<col width="60px" />
			<col width="80px" />
			<col width="80px" />
			<col width="60px" />
		</colgroup>
		<tr>
	  		<td class="cell_header cell_center">メニューグループ</td>
			<td class="cell_header cell_center">メニュー部門</td>
			<td class="cell_header cell_center">数量</td>
			<td class="cell_header cell_center">構成比</td>
			<td class="cell_header cell_center">金額</td>
			<td class="cell_header cell_center">構成比</td>
			<td class="cell_header cell_center">原価</td>
			<td class="cell_header cell_center">粗利</td>
			<td class="cell_header cell_center">構成比</td>
		</tr>
<%
		'初期化
		xblnGokeiFlg = false
		xIdxForCodeSortColor = 0

		for xIdx = 0 to ubound(aparrMeisaiData,2)
			'初期化
			xcurS_Kosei = 0
			xcurK_Kosei = 0
			xcurA_Kosei = 0
			xstrMenuGroupName = ""
			xcurS_Kosei_Kei = 0
			xcurK_Kosei_Kei = 0
			xcurA_Kosei_Kei = 0

			'構成比の計算
			if Ccur(cfNullToZero(aparrMeisaiData(COL_SURYO_KEI,xIdx))) > 0 then
				xcurS_Kosei = Ccur(cfNullToZero(aparrMeisaiData(COL_SURYO,xIdx))) / Ccur(cfNullToZero(aparrMeisaiData(COL_SURYO_KEI,xIdx))) * 100
			end if
			if Ccur(cfNullToZero(aparrMeisaiData(COL_KINGAKU_KEI,xIdx))) > 0 then
				xcurK_Kosei = Ccur(cfNullToZero(aparrMeisaiData(COL_KINGAKU,xIdx))) / Ccur(cfNullToZero(aparrMeisaiData(COL_KINGAKU_KEI,xIdx))) * 100
			end if
			if Ccur(cfNullToZero(aparrMeisaiData(COL_ARARI_KEI,xIdx))) > 0 then
				xcurA_Kosei = Ccur(cfNullToZero(aparrMeisaiData(COL_ARARI,xIdx))) / Ccur(aparrMeisaiData(COL_ARARI_KEI,xIdx)) * 100
			end if

			if xIdx = 0 then
				'メニュー部門名称表示
				xstrMenuGroupName = aparrMeisaiData(COL_MENU_GROUP_CD,xIdx) & ":" & aparrMeisaiData(COL_MENU_GROUP,xIdx) 
				xstrBorder = "border-style:none none none solid;"
				'出力順が「コード順」の場合、メニュー部門合計用のワーク作成
				if apstrSort = "1" then
					xlngSuryo_Kei = Ccur(cfNullToZero(aparrMeisaiData(COL_SURYO,xIdx)))
					xlngKingaku_Kei = Ccur(cfNullToZero(aparrMeisaiData(COL_KINGAKU,xIdx))) 
					xlngGenka_Kei = Ccur(cfNullToZero(aparrMeisaiData(COL_GENKA,xIdx)))
					xlngArari_Kei = Ccur(cfNullToZero(aparrMeisaiData(COL_ARARI,xIdx)))
				end if
			else
				'メニュー部門名称が違う場合
				if CStr(aparrMeisaiData(COL_MENU_GROUP_CD,xIdx - 1)) = CStr(aparrMeisaiData(COL_MENU_GROUP_CD,xIdx)) then
					'メニュー部門名称非表示
					xstrBorder = "border-style:none none none solid;"
					'出力順が「コード順」の場合、メニュー部門合計用のワーク作成
					if apstrSort = "1" then
						xlngSuryo_Kei = xlngSuryo_Kei + Ccur(cfNullToZero(aparrMeisaiData(COL_SURYO,xIdx)))
						xlngKingaku_Kei = xlngKingaku_Kei + Ccur(cfNullToZero(aparrMeisaiData(COL_KINGAKU,xIdx))) 
						xlngGenka_Kei = xlngGenka_Kei + Ccur(cfNullToZero(aparrMeisaiData(COL_GENKA,xIdx)))
						xlngArari_Kei = xlngArari_Kei + Ccur(cfNullToZero(aparrMeisaiData(COL_ARARI,xIdx)))
					end if
				else
					'メニュー部門名称表示
					xstrMenuGroupName = aparrMeisaiData(COL_MENU_GROUP_CD,xIdx) & ":" & aparrMeisaiData(COL_MENU_GROUP,xIdx) 
					xstrBorder = "border-style:solid none none solid;"
					if apstrSort = "1" then
						xblnGokeiFlg = true
					end if
				end if
			end if

			'合計表示判定
			if xblnGokeiFlg = true then
				'構成比の計算
				if Ccur(cfNullToZero(aparrMeisaiData(COL_SURYO_KEI,xIdx))) > 0 then
					xcurS_Kosei_Kei = xlngSuryo_Kei / Ccur(cfNullToZero(aparrMeisaiData(COL_SURYO_KEI,xIdx))) * 100
				end if
				if Ccur(cfNullToZero(aparrMeisaiData(COL_KINGAKU_KEI,xIdx))) > 0 then
					xcurK_Kosei_Kei = xlngKingaku_Kei / Ccur(cfNullToZero(aparrMeisaiData(COL_KINGAKU_KEI,xIdx))) * 100
				end if
				if Ccur(cfNullToZero(aparrMeisaiData(COL_ARARI_KEI,xIdx))) > 0 then
					xcurA_Kosei_Kei = xlngArari_Kei / Ccur(aparrMeisaiData(COL_ARARI_KEI,xIdx)) * 100
				end if
%>
				<tr>
	  				<td class="cell_header cell_center" colspan="2">メニューグループ計</td>
	  				<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=cfChgKingaku(xlngSuryo_Kei)%></td>
	  				<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=FormatNumber(xcurS_Kosei_Kei,1 ,-1 ,0 ,-1)%>%</td>
	  				<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=cfChgKingaku(xlngKingaku_Kei)%></td>
	  				<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=FormatNumber(xcurK_Kosei_Kei,1 ,-1 ,0 ,-1)%>%</td>
	  				<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=cfChgKingaku(xlngGenka_Kei)%></td>
	  				<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=cfChgKingaku(xlngArari_Kei)%></td>
	  				<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=FormatNumber(xcurA_Kosei_Kei,1 ,-1 ,0 ,-1)%>%</td>
				</tr>
<%
				'初期化(値は現在の値をセット)
				xblnGokeiFlg = false			
				xlngSuryo_Kei = Ccur(cfNullToZero(aparrMeisaiData(COL_SURYO,xIdx)))
				xlngKingaku_Kei = Ccur(cfNullToZero(aparrMeisaiData(COL_KINGAKU,xIdx))) 
				xlngGenka_Kei = Ccur(cfNullToZero(aparrMeisaiData(COL_GENKA,xIdx)))
				xlngArari_Kei = Ccur(cfNullToZero(aparrMeisaiData(COL_ARARI,xIdx)))
				
				'メニューグループ計出力時に色設定インデックス初期化
				xIdxForColor = 0
			end if

			'偶数行を白、奇数行を黄色に設定
			if xIdxForColor mod 2 = 0 then
				xstrBGColor = P_CON_DISP_WHITE
			else
				xstrBGColor = P_CON_DISP_YELLOW
			end if
			xIdxForColor = xIdxForColor + 1
%>
			<tr>
	  			<td style="<%=xstrBorder%>" class="<%=P_CON_DISP_WHITE%> cell_left"><%=xstrMenuGroupName%></td>
	  			<td class="<%=xstrBGColor%> cell_left"><%=aparrMeisaiData(COL_MENU_BUMON_CD,xIdx)%>:<%=aparrMeisaiData(COL_MENU_BUMON,xIdx)%></td>
	  			<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_SURYO,xIdx))%></td>
	  			<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(xcurS_Kosei,1 ,-1 ,0 ,-1)%>%</td>
	  			<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_KINGAKU,xIdx))%></td>
	  			<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(xcurK_Kosei,1 ,-1 ,0 ,-1)%>%</td>
	  			<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_GENKA,xIdx))%></td>
	  			<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_ARARI,xIdx))%></td>
	  			<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(xcurA_Kosei,1 ,-1 ,0 ,-1)%>%</td>
			</tr>
<%

		next

		'出力順が「コード順」の場合の最終行メニュー部門合計
		if apstrSort = "1" then
			'構成比の計算
			if Ccur(cfNullToZero(aparrMeisaiData(COL_SURYO_KEI,0))) > 0 then
				xcurS_Kosei_Kei = xlngSuryo_Kei / Ccur(cfNullToZero(aparrMeisaiData(COL_SURYO_KEI,0))) * 100
			end if
			if Ccur(cfNullToZero(aparrMeisaiData(COL_KINGAKU_KEI,0))) > 0 then
				xcurK_Kosei_Kei = xlngKingaku_Kei / Ccur(cfNullToZero(aparrMeisaiData(COL_KINGAKU_KEI,0))) * 100
			end if
			if Ccur(cfNullToZero(aparrMeisaiData(COL_ARARI_KEI,0))) > 0 then
				xcurA_Kosei_Kei = xlngArari_Kei / Ccur(aparrMeisaiData(COL_ARARI_KEI,0)) * 100
			end if
%>
			<tr>
	  			<td class="cell_header cell_center" colspan="2">メニューグループ計</td>
	  			<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=cfChgKingaku(xlngSuryo_Kei)%></td>
	  			<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=FormatNumber(xcurS_Kosei_Kei,1 ,-1 ,0 ,-1)%>%</td>
	  			<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=cfChgKingaku(xlngKingaku_Kei)%></td>
	  			<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=FormatNumber(xcurK_Kosei_Kei,1 ,-1 ,0 ,-1)%>%</td>
	  			<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=cfChgKingaku(xlngGenka_Kei)%></td>
	  			<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=cfChgKingaku(xlngArari_Kei)%></td>
	  			<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=FormatNumber(xcurA_Kosei_Kei,1 ,-1 ,0 ,-1)%>%</td>
			</tr>
<%		
		end if
%>



<!-- 明細部_合計 -->
		<tr>
	  		<td class="cell_header cell_center" colspan="2">合計</td>
	  		<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=cfChgKingaku(cfNullToZero(aparrMeisaiData(COL_SURYO_KEI,0)))%></td>
	  		<td class="<%=P_CON_DISP_GOKEI%> cell_right">&nbsp;</td>
	  		<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=cfChgKingaku(cfNullToZero(aparrMeisaiData(COL_KINGAKU_KEI,0)))%></td>
	  		<td class="<%=P_CON_DISP_GOKEI%> cell_right">&nbsp;</td>
	  		<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=cfChgKingaku(cfNullToZero(aparrMeisaiData(COL_GENKA_KEI,0)))%></td>
	  		<td class="<%=P_CON_DISP_GOKEI%> cell_right"><%=cfChgKingaku(cfNullToZero(aparrMeisaiData(COL_ARARI_KEI,0)))%></td>
	  		<td class="<%=P_CON_DISP_GOKEI%> cell_right">&nbsp;</td>
		</tr>

	</table>
	</div>
	
	
  </form>

<script Language="JavaScript">
<!--


	//詳細分析ﾎﾞﾀﾝを表示
	asjSetImgBunsekiDisplay(1);
	
	// 選択されている店舗CDをfrmKensakuに移送
	frmKensaku.hidSelMeisaiKigyoCd.value = '<%=apstrSelKigyoCd_Meisai%>';
	frmKensaku.hidSelMeisaiTenpoCd.value = '<%=apstrSelTenpoCd_Meisai%>';

	// 検索条件Cookie保存
	asjSetCookieForPageMove();

-->
</script>

<%
End Sub
%>


<%
Sub asMakeKensakuInfoHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************	
Dim xIdx
Dim xstrSelectBoxValue		'ｾﾚｸﾄﾎﾞｯｸｽの値(店舗CD,企業CDのｶﾝﾏ区切り)
Dim xstrDiv
Dim xKigyoTitle
Dim xstrReportDate
Dim xstrDispTenpoNm			'表示店舗名称
Dim xcolWidth				'日付表示幅
Dim xstrSortName			'出力順

	'個別JavaScript読み込み
	Call asCreateJavascript_crw

	if apintTenpoKbn = 1 Then
		If (apintScreenId = 1 Or apintScreenId = 2) Then
			xstrDiv = "width:872px;height:60px;"
		else
			xstrDiv = "width:872px;height:40px;"
		end if
	else
		xstrDiv = "width:872px;height:20px;"
	end if

'	if Cstr(apstrSelKigyoCd_Meisai) <> "99999999" then
	if aparrMeisaiDataCount > 0 then
		xstrReportDate = aparrMeisaiData(COL_TAISYOBI,0)
	end if
'	end if

	if apintReqJyoken = 3 Then
		xcolWidth = "300px" 
	else
		xcolWidth = "500px"
	end if
	
	'ソート順
	Select Case apstrSort
		Case 1 'コード順
			xstrSortName = "コード順"
		Case 2 '数量順
			xstrSortName = "数量順"
		Case 3 '金額順
			xstrSortName = "金額順"
		Case 4 '粗利順
			xstrSortName = "粗利順"
	End Select

%>
<!-- 検索条件表示部 -->
	<div class="divMeisaiFrame">
		<table>
		  <colgroup>
		    <col width="60px">
		    <col width="<%=xcolWidth%>">
		    <col width="60px">
		    <col width="100px">
		    <col />
		  </colgroup>
		  <tr>
		    <td>対象日</td>
		    <td id="taishoubi">：&nbsp;&nbsp; <%=xstrReportDate%></td>
		    <td>出力順</td>
		    <td>：&nbsp;&nbsp; <%=xstrSortName%></td>
		  </tr>


<% 'ジー、ザーでログインした場合、企業名を表示する
   '合計時は表示しない
	'If CStr(apstrSelTenpoCd_Meisai) <> "99999" then
		If (apintScreenId = 1 Or apintScreenId = 2) Then
			If Cstr(apintScreenId) = "1" Then
				xKigyoTitle = "企業名(R)"
			End If
			If Cstr(apintScreenId) = "2" Then
				xKigyoTitle = "企業名(E)"
			End If
%>
			<tr>
				<td><%=xKigyoTitle%></td>
				<td>：&nbsp;&nbsp; <%=apstrDispKigyoNm%></td>
			</tr>
<%
		End If
	'End If
%>
		  
<% '店舗ログイン時は表示しない
	if apintTenpoKbn = 1 Then %>
		  <tr>
			<td>店舗名</td>
		    <td colspan="3">：&nbsp;&nbsp;
			  <select name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
<%				for xIdx = 0 to ubound(apstrSelTenpoData, 2) 
					xstrDispTenpoNm = ""
					xstrSelectBoxValue = apstrSelTenpoData(0, xIdx) & "," & apstrSelTenpoData(2, xIdx)
					if cstr(apstrSelTenpoData(0, xIdx)) = "99999" and _
					   cstr(apstrSelTenpoData(2, xIdx)) = "99999999" then
						xstrDispTenpoNm = "★総合計★"
					else
						xstrDispTenpoNm = apstrSelTenpoData(1, xIdx)
					end if
					if cstr(apstrSelTenpoData(0, xIdx)) = cstr(apstrSelTenpoCd_Meisai) and _
					   cstr(apstrSelTenpoData(2, xIdx)) = cstr(apstrSelKigyoCd_Meisai) then  %>
						<option value="<%=xstrSelectBoxValue%>" selected><%=xstrDispTenpoNm%></option>
<%                  else %>
				        <option value="<%=xstrSelectBoxValue%>"><%=xstrDispTenpoNm%></option>
<%                  end if %>
<%              next %>
			  </select>
		    </td>
		  </tr>
<%  else %>
	<input type="hidden" name="selTenpoMeisai" value="<%=apstrselTenpoCd%>">
<%  end if %>
		</table>
	</div>
<%
End Sub
%>

<%
Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetKigyoNm() 
'*  版数　　　: 001
'*  機能概要　: 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数　　　: 
'*  戻り値　　: True:成功
'*  　　　　　: False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
	
On Error Resume Next

	'初期化
	afGetKigyoNm = false
	
	xSql = "SELECT 企業略称 FROM M_企業 WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = " & xKigyoCd & " "
	
	'SQL実行
	select case cfMkArraySearchData(xSql,xCnt,xData,false)
	case SQL_NG
		Call asEditError(SQL_NG, 1)
		Call csOutputLogTxt(Err.Number, "afGetKigyoNm(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPrcID)
		exit function
	case SQL_DATA_NONE
		Call asEditError(SQL_DATA_NONE, 1)
		exit function
	end select
	
	apstrDispKigyoNm = xData(0,0)
	
	afGetKigyoNm = true
End Function
%>
