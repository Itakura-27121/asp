<!-- crw.asp Rev 14.10.21 -->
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
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="error_js.asp"-->
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 帳票プレビュー表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.6.15 新規作成 by 江崎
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
Dim apstrPrcID					'起動元ﾌﾟﾛｸﾞﾗﾑ名(tar640:通常 tar641:FCｼﾞｰ tar642:FCｻﾞｰ tar643:SVR)				
Dim apintScreenId				'呼出元判別用CD(0:tar640 1:tar641 2:tar642 2:tar643)
Dim apstrDateTime				'作成日時
Dim aplngKigyoCd				'企業CD
Dim aplngTenpoCd				'店舗CD
Dim apintKigyoKbn				'企業区分
Dim apintTenpoKbn				'店舗区分(0:店舗 1:本部 2:配送部門)
Dim apstrKitenbi				'基点日

Dim apstrUriZeiKbn				'売上金額(1:純売上(税込) 2:純売上(税抜) 3:総売上(税込) 4:総売上(税抜))
Dim apstrKaiPage				'改頁条件(1:店舗単位 2:なし)
Dim apstrTaisyoKikan			'対象期間(1:単日指定 2:範囲指定)
Dim apstrFromDate				'開始日(yyyy/mm/dd)
Dim apstrToDate					'終了日(yyyy/mm/dd)
Dim apstrFromToDate				'対象範囲(ワーク出力用 yyyy年mm月dd日～yyyy年mm月dd日)
Dim apstrMeisaiFromToDate		'対象範囲(明細表示用 yyyy年mm月dd日 ～ yyyy年mm月dd日)
Dim apstrselKigyoCd				'選択企業CD
Dim apstrselTenpoCd				'選択店舗CD

Dim aparrKigyoData()			'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoData()			'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim apstrSql					'帳票/明細出力用SQL
Dim apstrSelTenpoCd_Meisai		'明細選択店舗ｺｰﾄﾞ
Dim apstrSelKigyoCd_Meisai		'明細選択企業ｺｰﾄﾞ
'Dim apintDispMode				'表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
Dim apstrSelTenpoData()			'明細画面の店舗ﾘｽﾄ
Dim apintSelTenpoCnt			'明細画面の店舗件数

Dim apstrDispKigyoNm			'(ｼﾞｰｻﾞｰのみ)表示企業名称

Dim apintPageMode				'ﾍﾟｰｼﾞﾓｰﾄﾞ(1:前へ/次へﾎﾞﾀﾝで遷移)

'----------------------------------------------
'　売上データ
'----------------------------------------------
'検索結果データ
Dim aparrTblData()
'検索結果件数
'配列の添字
Const T_COL_KIGYO_CD  = 0		' 企業名称
Const T_COL_TENPO_CD  = 1		' 店舗CD
Const T_COL_TENKO     = 2		' 天候
Const T_COL_Y_KYAKUSU = 3		' 予算客数
Const T_COL_Y_URIAGE  = 4		' 予算売上
Const T_COL_J_KYAKUSU = 5		' 実績客数
Const T_COL_J_URIAGE  = 6		' 実績売上

'----------------------------------------------
'　売上データをワーク作成用に編集
'----------------------------------------------
'ワーク作成用
Dim aparrInsWorkData()				
'配列の添字
Const COL_TENKO         = 0		' 天候
Const COL_TENKI         = 1		' 天気
Const COL_NISSU         = 2		' 日数
Const COL_Y_NISSU       = 3		' 予算日数
Const COL_NISSUHI       = 4		' 日数構成比
Const COL_Y_KYAKUSU     = 5		' 予算客数
Const COL_Y_KYAKUHI     = 6		' 予算客数構成比
Const COL_Y_HEIKINKYAKU = 7		' 予算平均客数
Const COL_Y_KYAKUTANKA  = 8		' 予算客単価
Const COL_Y_URIAGE      = 9		' 予算売上
Const COL_Y_URIAGEHI    = 10	' 予算売上構成比
Const COL_Y_HEIKINURI   = 11	' 予算平均売上
Const COL_J_KYAKUSU     = 12	' 実績客数
Const COL_J_KYAKUHI     = 13	' 実績客数構成比
Const COL_J_HEIKINKYAKU = 14	' 実績平均客数
Const COL_KYAKU_YOSANHI = 15	' 客数予算比
Const COL_J_KYAKUTANKA  = 16	' 実績客単価
Const COL_J_URIAGE      = 17 	' 実績売上
Const COL_J_URIAGEHI    = 18	' 実績売上構成比
Const COL_J_HEIKINURI   = 19	' 実績平均売上
Const COL_URI_YOSANHI   = 20	' 売上予算比

'----------------------------------------------
'　明細表示用データ
'----------------------------------------------
'検索結果データ
Dim aparrMeisaiData()

'----------------------------------------------
'　表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
'----------------------------------------------
Const P_CON_MEISAI_DISP = 1
Const P_CON_PREVIEW = 2

'----------------------------------------------
'　画面モード【0:コマンド押下でのcall 1:明細画面からのcall(次へ・前へ)】
'----------------------------------------------
Const P_CON_DISP_COMMAND = 0
Const P_CON_DISP_MEISAI = 1
Const P_CON_DISP_MEISAI_PREVIEW = 2

'----------------------------------------------
'　明細部の色
'----------------------------------------------
Const P_CON_DISP_WHITE = "cell_field_even"
Const P_CON_DISP_YELLOW = "cell_field_odd"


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
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
'************************************************************************
	Dim xblnDataChkFlg				'対象ﾃﾞｰﾀﾁｪｯｸﾌﾗｸﾞ
	Dim xstrWkKigyoCd				'配列より取得した企業ｺｰﾄﾞ
	Dim xstrWkTenpoCd				'配列より取得した店舗ｺｰﾄﾞ
	Dim xstrCompTenpoCd				'比較用店舗ｺｰﾄﾞ
	Dim xIdx						'ｶｳﾝﾀ
	Dim xIdy						'ｶｳﾝﾀ

	Dim xintYearF
	Dim xintMonthF
	Dim xintDateF
	Dim xintYearT
	Dim xintMonthT
	Dim xintDateT

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	apstrSessionID	 = session.SessionID							'ｾｯｼｮﾝID
	apstrUserID      = Session("LogonId")							'ﾕｰｻﾞID
	apstrPrcID       = LCase(SESSION("PROCID"))						'起動元ﾌﾟﾛｸﾞﾗﾑ名(tar640:通常 tar641:FCｼﾞｰ tar642:FCｻﾞｰ tar643:SVR)
	apintScreenId    = Right(SESSION("PROCID"),1)					'呼出元判別用CD(0:tar640 1:tar641 2:tar642 2:tar643)

	apstrTaisyoKikan = Cstr(Request("TaisyoKikan"))					'対象期間
	'FROM
	xintYearF        = Request("TaisyoFrom_Year")					'年
	xintMonthF       = Request("TaisyoFrom_Month")					'月
	xintDateF        = Request("TaisyoFrom_Day")					'日
	'TO 
	xintYearT        = Request("TaisyoTo_Year")						'年
	xintMonthT       = Request("TaisyoTo_Month")					'月
	xintDateT        = Request("TaisyoTo_Day")						'日
	apstrKaiPage     = Request("KaiPage")							'改頁条件
	apintDispMode    = Cint(Request("DispMode"))					'表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】

	aplngKigyoCd     = Request("KigyoCd")							'企業CD
	aplngTenpoCd     = Request("TenpoCd")							'店舗CD
	apintKigyoKbn    = Request("KigyoKbn")							'企業区分
	apintTenpoKbn    = Cint(Request("TenpoKbn"))					'店舗区分
	apintPageMode    = Cint(Request("PageMoveMode"))				'ﾍﾟｰｼﾞﾓｰﾄﾞ(1:前へ/次へﾎﾞﾀﾝで遷移)

	if apintPageMode = P_CON_DISP_COMMAND then
		apstrDateTime    = cfSetDatetime							'現在日時
	else
		apstrDateTime    = Request("DateTime")						'現在日時
	end if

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
	'対象期間(yyyy/mm/dd)
	apstrFromDate  = Cstr(xintYearF) & "/" & _
				     right("0"& Cstr(xintMonthF),2) & "/" & _
				     right("0"& Cstr(xintDateF),2)

	
	if apstrTaisyoKikan = "2" then
		apstrToDate    = Cstr(xintYearT) & "/" & _
					     right("0"& Cstr(xintMonthT),2) & "/" & _
					     right("0"& Cstr(xintDateT),2)
	else
		apstrToDate = apstrFromDate
	end if


	if apstrTaisyoKikan = "2" then
		if apstrFromDate = apstrToDate then
			'抽出範囲取得(ワーク出力用 yyyy年mm月dd日)
			apstrFromToDate = left(apstrFromDate,4) & "年" & mid(apstrFromDate,6,2) & "月" & right(apstrFromDate,2) & "日" & _
							  " (" & Format(apstrFromDate,"aaa") & ")"
			apstrMeisaiFromToDate = left(apstrFromDate,4) & "年" & mid(apstrFromDate,6,2) & "月" & right(apstrFromDate,2) & "日" & _
							  " (" & Format(apstrFromDate,"aaa") & ")"
		else
			'抽出範囲取得(ワーク出力用 yyyy年mm月dd日～yyyy年mm月dd日)
			apstrFromToDate = left(apstrFromDate,4) & "年" & mid(apstrFromDate,6,2) & "月" & right(apstrFromDate,2) & "日～" & _
							  left(apstrToDate,4) & "年" & mid(apstrToDate,6,2) & "月" & right(apstrToDate,2) & "日"
			apstrMeisaiFromToDate = left(apstrFromDate,4) & "年" & mid(apstrFromDate,6,2) & "月" & right(apstrFromDate,2) & "日 ～ " & _
							  left(apstrToDate,4) & "年" & mid(apstrToDate,6,2) & "月" & right(apstrToDate,2) & "日"
		end if
	else
		'抽出範囲取得(ワーク出力用 yyyy年mm月dd日)
		apstrFromToDate = left(apstrFromDate,4) & "年" & mid(apstrFromDate,6,2) & "月" & right(apstrFromDate,2) & "日" & _
						  " (" & Format(apstrFromDate,"aaa") & ")"
		apstrMeisaiFromToDate = left(apstrFromDate,4) & "年" & mid(apstrFromDate,6,2) & "月" & right(apstrFromDate,2) & "日" & _
						  " (" & Format(apstrFromDate,"aaa") & ")"
	end if


	'売上金額
	select case Request("Uriage")
	case 1
		'純売上(税込)
		apstrUriZeiKbn = "純売上(税込)"
	case 2
		'純売上(税抜)
		apstrUriZeiKbn = "純売上(税抜)"
	case 3
		'総売上(税込)
		apstrUriZeiKbn = "総売上(税込)"
	case 4
		'総売上(税抜)
		apstrUriZeiKbn = "総売上(税抜)"
	end select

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
	'　ワークデータ作成
	'----------------------------------------------
	if apintPageMode = P_CON_DISP_COMMAND then
		'トランザクション
		objConn.BeginTrans
		If Not afInsertWorkData() Then
			objConn.RollbackTrans
			Exit Sub
		Else
			'コミット
			objConn.CommitTrans
		end If
	end if


	'----------------------------------------------
	'　結果表示処理(明細表示/帳票出力)
	'----------------------------------------------
	if (apintDispMode = P_CON_MEISAI_DISP) and _
	   (Cint(apintTenpoKbn) = 1) then
		'店舗ﾘｽﾄを取得(明細・本部ﾛｸﾞｲﾝ)
		if afGetTenpoData = false then exit sub
	end if

	'SQL作成
	if afMakeDataSql <> SQL_SUCCESS then exit sub
	
	if apintDispMode = P_CON_MEISAI_DISP then
		'明細作成
		Call asMakeHTML_Meisai
	else
		'帳票表示
		if Not(afOpenReportHTML) then
			call asEditError(MSG_ERR001, 1)
			exit sub
		end if
	end if


	'----------------------------------------------
	'　操作監視履歴に終了を記録
	'----------------------------------------------
	if PG_KANSHI = "ON" then
		call cfSrchWriteLog(false, apstrDateTime)
	end If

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
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
'************************************************************************
	Dim xblnDataChkFlg				'対象ﾃﾞｰﾀﾁｪｯｸﾌﾗｸﾞ
	Dim xstrWkKigyoCd				'配列より取得した企業ｺｰﾄﾞ
	Dim xstrWkTenpoCd				'配列より取得した店舗ｺｰﾄﾞ
	Dim xstrCompTenpoCd				'比較用店舗ｺｰﾄﾞ
	Dim xIdx						'ｶｳﾝﾀ
	Dim xIdy						'ｶｳﾝﾀ
	
On Error Resume Next

	afInsertWorkData = False

	'----------------------------------------------
	'　処理対象企業、店舗の設定
	'----------------------------------------------

	If Not afSetOutputKigyoTenpo() Then Exit Function

	xblnDataChkFlg = false

	For xIdx = 0 To ubound(aparrKigyoData)
		'処理対象企業CD、店舗CDのセット
		xstrWkKigyoCd    = aparrKigyoData(xIdx)
		xstrWkTenpoCd	 = aparrTenpoData(xIdx)

		'処理対象店舗がある場合のみ以降の処理を行う
		If xstrWkTenpoCd <> "" Then
			'売上ﾃﾞｰﾀ取得
			select case afGetData(xstrWkKigyoCd, xstrWkTenpoCd)
			case SQL_NG			'ｴﾗｰ時処理を抜ける
				Call asEditError(SQL_NG, 1)
				exit Function
			case SQL_DATA_NONE  'ﾃﾞｰﾀ無し･･･次の企業へ
			case SQL_SUCCESS    '成功
			
				'明細の横(天候、日数、構成比･･･)、縦(晴、曇、雨･･･)の配列を宣言
				'ﾜｰｸﾃｰﾌﾞﾙには登録しないが、構成比を求めるため、合計行も宣言
				redim aparrInsWorkData(20,6)
				xstrCompTenpoCd = aparrTblData(T_COL_TENPO_CD,0)

				'対象ﾃﾞｰﾀのﾙｰﾌﾟ
				for xIdy = 0 to ubound(aparrTblData,2)
					'===店舗CDﾌﾞﾚｲｸ===	
					if CInt(xstrCompTenpoCd) <> CInt(aparrTblData(T_COL_TENPO_CD,xIdy)) then
						'構成比、平均値等の計算
						call asCalData
						'SVA_天気別売上情報に登録
						if not afInsWork(xstrWkKigyoCd,xstrCompTenpoCd) then
							call asEditError(SQL_NG, 1)
							exit Function
						end if
						redim aparrInsWorkData(20,6)
						xstrCompTenpoCd = aparrTblData(T_COL_TENPO_CD,xIdy)
					end if
				
					'===ブレイクするまで===取得データを集計
					call asAddData(xIdy)
				next

				'==終了処理==
				'構成比、平均値等の計算
				call asCalData				
				'SVA_天気別売上情報に出力
				if not afInsWork(xstrWkKigyoCd,aparrTblData(T_COL_TENPO_CD,ubound(aparrTblData,2)))	then
					call asEditError(SQL_NG, 1)
					exit Function
				end if

				'ﾃﾞｰﾀ有
				xblnDataChkFlg = true
			end select
		end if
	Next


	'1件も該当データがなかった場合
	if xblnDataChkFlg = false then 
		call asEditError(SQL_DATA_NONE, 1)
		exit Function
	end if

	'帳票出力用項目の更新
	if Not(afUpdateWK()) then exit Function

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
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
'************************************************************************
	Dim xstrSql					'SQL文
	Dim xIdx					'ｲﾝﾃﾞｯｸｽ
	Dim xintTempCnt				'表示対象企業・店舗ｶｳﾝﾄ
	Dim xarrTempTbl()			'表示対象企業・店舗ﾃﾞｰﾀ
	Dim xintDataCnt				'結果ﾃﾞｰﾀｶｳﾝﾄ
	
On Error Resume Next
	
	afSetOutputKigyoTenpo = False
	
	xstrSql = "SELECT DISTINCT M_店舗.企業CD, M_店舗.店舗CD FROM M_店舗 "
	xstrSql = xstrSql & "INNER JOIN ( "
	xstrSql = xstrSql &  cfGetSelectedTenpoSubQuery(apintScreenId, aplngKigyoCd, apstrUserID, 0, "", apstrselKigyoCd, apstrselTenpoCd)
	xstrSql = xstrSql & ") WK_店舗選択 "
	xstrSql = xstrSql & " ON WK_店舗選択.企業CD = M_店舗.企業CD AND WK_店舗選択.店舗CD = M_店舗.店舗CD "
	xstrSql = xstrSql & " ORDER BY 店舗CD "

	'SQL実行
	Select Case cfMkArraySearchData(xstrSql, xintTempCnt, xarrTempTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error", apstrPrcID)
			Call asEditError(SQL_NG, 1)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Call asEditError(SQL_DATA_NONE, 1)
			Exit Function
	End Select

	'取得データを企業別に分類しながら配列にセット
	For xIdx = 0 To (xintTempCnt - 1)
		If xIdx = 0 Then
			'初回時、データセット
			Redim aparrKigyoData(0)
			Redim aparrTenpoData(0)
			xintDataCnt = 1
			aparrKigyoData(0) = Trim(CStr(xarrTempTbl(0, 0)))
			aparrTenpoData(0) = Trim(CStr(xarrTempTbl(1, 0)))
		Else
			'２回目以降、企業ブレイクを監視
			If Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx))) Then
				'企業か業態のブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoData(xintDataCnt)
				Redim Preserve aparrTenpoData(xintDataCnt)
				aparrKigyoData(xintDataCnt)    = Trim(CStr(xarrTempTbl(0, xIdx)))
				aparrTenpoData(xintDataCnt) = Trim(CStr(xarrTempTbl(1, xIdx)))
				xintDataCnt = xintDataCnt + 1
			Else
				'同一企業の場合、店舗CDを追加
				aparrTenpoData(xintDataCnt - 1) = aparrTenpoData(xintDataCnt - 1) & "," & Trim(CStr(xarrTempTbl(1, xIdx)))
			End If
		End If
	Next
	
	afSetOutputKigyoTenpo = True
End Function
%>

<%
Function afGetData(xKigyoCd, xTenpoCd)
'************************************************************************
'*  関数名　　: Function afGetData()
'*  版数　　　: 001
'*  機能概要　: 処理対象のデータを取得
'*  引数　　　: xKigyoCd　企業ｺｰﾄﾞ
'*  　　　　　: xTenpoCd　店舗ｺｰﾄﾞ
'*  戻り値　　: SQL_SUCCESS　　成功
'*  　　　　　: SQL_DATA_NONE　ﾃﾞｰﾀ無し
'*  　　　　　: SQL_NG 　　　　異常終了
'*  備考　　　:
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
'************************************************************************
Dim xstrSql 
Dim xDataCnt

	xstrSql = "select  A_日別売上F.企業CD,"
	xstrSql = xstrSql & " A_日別売上F.店舗CD,"
	xstrSql = xstrSql & " CASE WHEN 5 <= 天候 THEN 5 ELSE 天候 END 天候,"
	xstrSql = xstrSql & " A_日別売上予算F.客数 as 予算客数,"
	xstrSql = xstrSql & " A_日別売上予算F.金額 as 予算売上,"
	xstrSql = xstrSql & " A_日別売上F.客数 as 実績客数,"
	select case apstrUriZeiKbn
	case "総売上(税抜)"
			xstrSql = xstrSql & " 総売上 as 実績売上"	
	case "総売上(税込)"               
			xstrSql = xstrSql & " 総売上 + 消費税 as 実績売上"
	case "純売上(税抜)"
			xstrSql = xstrSql & " 純売上 as 実績売上"
	case "純売上(税込)"
			xstrSql = xstrSql & " 純売上 + 消費税 as 実績売上"
	end select

	xstrSql = xstrSql & " from "
	
	xstrSql = xstrSql & cfGetJissekiDataSubQuery("A_日別売上F",apstrFromDate,apstrToDate,apintScreenId,aplngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)

	xstrSql = xstrSql & " left join "
	xstrSql = xstrSql & cfGetJissekiDataSubQuery("A_日別売上予算F",apstrFromDate,apstrToDate,apintScreenId,aplngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)

	xstrSql = xstrSql & "    on  A_日別売上F.企業CD = A_日別売上予算F.企業CD"
	xstrSql = xstrSql & "    and A_日別売上F.店舗CD = A_日別売上予算F.店舗CD"
	xstrSql = xstrSql & "    and A_日別売上F.売上日 = A_日別売上予算F.売上日"
	xstrSql = xstrSql & " where A_日別売上F.企業CD = " & xKigyoCd 
	xstrSql = xstrSql & "   and A_日別売上F.店舗CD in ( " & xTenpoCd & ")"
	xstrSql = xstrSql & " and A_日別売上F.売上日 between '" & apstrFromDate &"' and '" & apstrToDate & "'"
	xstrSql = xstrSql & " order by 1,2 "

	select case cfMkArraySearchData(xstrSql, xDataCnt, aparrTblData, False)
		case SQL_SUCCESS
			afGetData = SQL_SUCCESS
		case SQL_DATA_NONE
			afGetData = SQL_DATA_NONE
			exit function
		case SQL_NG
			call asEditError(SQL_NG, 1)
			call csOutputLogTxt(err.number, "afGetData(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error",apstrPrcID)
			afGetData = SQL_NG
			exit function
	end select
	
end function
%>

<%
Sub asCalData()
'************************************************************************
'*  関数名　　: Sub asCalData()
'*  版数　　　: 001
'*  機能概要　: 集計データより構成比、客単価、平均等を計算
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
'************************************************************************

Dim xIdx '行IDX
	
	for xIdx = 0 to 5    '(未入力,晴,曇,雨,雪,その他)
		' 日数構成比 
		if ccur(aparrInsWorkData(COL_NISSU,6)) <> 0 then
			aparrInsWorkData(COL_NISSUHI,xIdx) = _
			FormatNumber(ccur(aparrInsWorkData(COL_NISSU,xIdx)) / ccur(aparrInsWorkData(COL_NISSU,6)),3,,,0)
		end if
		' 予算客数構成比
		if ccur(aparrInsWorkData(COL_Y_KYAKUSU,6)) <> 0 then
			aparrInsWorkData(COL_Y_KYAKUHI,xIdx) = _
			FormatNumber(ccur(aparrInsWorkData(COL_Y_KYAKUSU,xIdx)) / ccur(aparrInsWorkData(COL_Y_KYAKUSU,6)),3,,,0)
		end if 
		' 予算平均客数 (予算客数/予算日数)
		if ccur(aparrInsWorkData(COL_Y_NISSU,xIdx))  <> 0 then
			aparrInsWorkData(COL_Y_HEIKINKYAKU,xIdx) = _
			FormatNumber(ccur(aparrInsWorkData(COL_Y_KYAKUSU,xIdx)) / ccur(aparrInsWorkData(COL_Y_NISSU,xIdx)),0,,,0) 
		end if 
		' 予算客単価 　(予算売上/予算客数)
		if ccur(aparrInsWorkData(COL_Y_KYAKUSU,xIdx))  <> 0 then
			aparrInsWorkData(COL_Y_KYAKUTANKA,xIdx) = _
			FormatNumber(ccur(aparrInsWorkData(COL_Y_URIAGE,xIdx)) / ccur(aparrInsWorkData(COL_Y_KYAKUSU,xIdx)),0,,,0) 
		end if 
		' 予算売上構成比 
		if ccur(aparrInsWorkData(COL_Y_URIAGE,6))  <> 0 then
			aparrInsWorkData(COL_Y_URIAGEHI,xIdx) = _
			FormatNumber(ccur(aparrInsWorkData(COL_Y_URIAGE,xIdx)) /  ccur(aparrInsWorkData(COL_Y_URIAGE,6)),3,,,0) 
		end if 
		' 予算平均売上 (予算売上/予算日数)
		if ccur(aparrInsWorkData(COL_Y_NISSU,xIdx))  <> 0 then
			aparrInsWorkData(COL_Y_HEIKINURI,xIdx) = _
			FormatNumber(ccur(aparrInsWorkData(COL_Y_URIAGE,xIdx)) / ccur(aparrInsWorkData(COL_Y_NISSU,xIdx)),0,,,0)  
		end if 
		' 実績客数構成比
		if ccur(aparrInsWorkData(COL_J_KYAKUSU,6))  <> 0 then
			aparrInsWorkData(COL_J_KYAKUHI,xIdx) = _
			FormatNumber(ccur(aparrInsWorkData(COL_J_KYAKUSU,xIdx)) /  ccur(aparrInsWorkData(COL_J_KYAKUSU,6)),3,,,0)  
		end if 
		' 実績平均客数 (実績客数/日数)
		if ccur(aparrInsWorkData(COL_NISSU,xIdx))  <> 0 then
			aparrInsWorkData(COL_J_HEIKINKYAKU,xIdx) = _
			FormatNumber(ccur(aparrInsWorkData(COL_J_KYAKUSU,xIdx))  / ccur(aparrInsWorkData(COL_NISSU,xIdx)),0,,,0) 
		end if 
		' 客数予算比 　(実績客数/予算客数)
		if ccur(aparrInsWorkData(COL_Y_KYAKUSU,xIdx))  <> 0 then
			aparrInsWorkData(COL_KYAKU_YOSANHI,xIdx) = _
			FormatNumber(ccur(aparrInsWorkData(COL_J_KYAKUSU,xIdx))  / ccur(aparrInsWorkData(COL_Y_KYAKUSU,xIdx)),3,,,0)   
		end if 
		' 実績客単価 　(実績売上/実績客数)
		if ccur(aparrInsWorkData(COL_J_KYAKUSU,xIdx))  <> 0 then
			aparrInsWorkData(COL_J_KYAKUTANKA,xIdx) = _
			FormatNumber(ccur(aparrInsWorkData(COL_J_URIAGE,xIdx))  / ccur(aparrInsWorkData(COL_J_KYAKUSU,xIdx)),0,,,0) 
		end if 
		' 実績売上構成比 
		if ccur(aparrInsWorkData(COL_J_URIAGE,6))  <> 0 then
			aparrInsWorkData(COL_J_URIAGEHI,xIdx) = _
			FormatNumber(ccur(aparrInsWorkData(COL_J_URIAGE,xIdx))  /  ccur(aparrInsWorkData(COL_J_URIAGE,6)),3,,,0)   
		end if 
		' 実績平均売上 (実績客数/日数)
		if ccur(aparrInsWorkData(COL_NISSU,xIdx))  <> 0 then
			aparrInsWorkData(COL_J_HEIKINURI,xIdx) = _
			FormatNumber(ccur(aparrInsWorkData(COL_J_URIAGE,xIdx))  / ccur(aparrInsWorkData(COL_NISSU,xIdx)),0,,,0) 
		end if 
		' 売上予算比   (実績売上/予算売上) 
		if ccur(aparrInsWorkData(COL_Y_URIAGE,xIdx))  <> 0 then
			aparrInsWorkData(COL_URI_YOSANHI,xIdx) = _
			FormatNumber(ccur(aparrInsWorkData(COL_J_URIAGE,xIdx))  / ccur(aparrInsWorkData(COL_Y_URIAGE,xIdx)),3,,,0) 
		end if 
	next
	
end sub
%>

<%
Function afInsWork(xKigyoCd,xTenpoCd)
'************************************************************************
'*  関数名　　: Function afInsWork()
'*  版数　　　: 001
'*  機能概要　: SVA_天気別売上情報に登録
'*  引数　　　: xKigyoCd　企業ｺｰﾄﾞ
'*  　　　　　: xTenpoCd　店舗ｺｰﾄﾞ
'*  戻り値　　: True:成功
'*  　　　　　: False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
'************************************************************************
	Dim xstrSql
	Dim xIdx
	Dim xFCKigyoCd			'FC企業CD
	Dim xCnt				'処理件数
	Dim xNewPageKey			'改頁Key
	Dim xOutputCond			'出力条件

	afInsWork = false

On Error Resume Next
	
	'FC企業CD
	if apstrPrcID = "tar641" or apstrPrcID = "tar642" then 
		xFCKigyoCd = Request("KigyoCd")
	else
		xFCKigyoCd = 0
	end if

	'出力条件の編集("上"の文字をなくす)
	xOutputCond = replace(apstrUriZeiKbn,"上","")


	for xIdx = 0 to 5	'(未入力,晴,曇,雨,雪,その他)

		'ﾍﾟｰｼﾞｷｰ設定
		if apstrKaiPage = "1" then
			'店舗単位(企業:8桁ﾌｫｰﾏｯﾄ＋店舗:4桁ﾌｫｰﾏｯﾄ)
			xNewPageKey = cfZeroFmt(xKigyoCd,8) & cfZeroFmt(xTenpoCd,4)
		else
			'なし(企業:8桁ﾌｫｰﾏｯﾄ)
			xNewPageKey = cfZeroFmt(xKigyoCd,8)
		end if

		if aparrInsWorkData(COL_NISSU,xIdx) <> "" then '日数が0件の場合出力しない
	
			xstrSql = "insert into SVA_天気別売上状況 ( "
			xstrSql = xstrSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称,"
			xstrSql = xstrSql & " 企業名称R, 天候, 天気, 日数, 予算日数, 日数構成比, "
			xstrSql = xstrSql & " 予算客数, 予算客数構成比,  予算平均客数, 予算客単価, "
			xstrSql = xstrSql & " 予算売上, 予算売上構成比, 予算平均売上, "
			xstrSql = xstrSql & " 実績客数, 実績客数構成比, 実績平均客数, 客数予算比, "
			xstrSql = xstrSql & " 実績客単価, 実績売上, 実績売上構成比, 実績平均売上, "
			xstrSql = xstrSql & " 売上予算比, 改頁Key, 出力条件, 対象期間) "
			xstrSql = xstrSql & " select '" & apstrSessionID & "', '" & apstrDateTime & "', "
			xstrSql = xstrSql &   xKigyoCd & "," 
			xstrSql = xstrSql &   xKigyoCd & ", M_企業.企業略称 as 企業名称L, "	
			xstrSql = xstrSql &   xTenpoCd & ", M_店舗.店舗名称, "
			xstrSql = xstrSql &  "M_企業.企業略称 as 企業名称R, "

			'天候，天気
			select case  xIdx
			case 0
				xstrSql = xstrSql & " 6, '未入力', "
			case 1
				xstrSql = xstrSql & " 1, '晴', "
			case 2
				xstrSql = xstrSql & " 2, '曇', "
			case 3
				xstrSql = xstrSql & " 3, '雨', "
			case 4
				xstrSql = xstrSql & " 4, '雪', "
			case 5
				xstrSql = xstrSql & " 5, 'その他', "
			end select

			xstrSql = xstrSql & aparrInsWorkData(COL_NISSU,xIdx) & ", "								'日数
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_Y_NISSU,xIdx)) & ", "				'予算日数
			xstrSql = xstrSql & aparrInsWorkData(COL_NISSUHI,xIdx) & ", "							'日数構成比
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_Y_KYAKUSU,xIdx)) & ", "			'予算客数
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_Y_KYAKUHI,xIdx)) & ", "			'予算客数構成比			
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_Y_HEIKINKYAKU,xIdx)) & ", "		'予算平均客数
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_Y_KYAKUTANKA,xIdx)) & ", "		'予算客単価
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_Y_URIAGE,xIdx)) & ", "			'予算売上
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_Y_URIAGEHI,xIdx)) & ", "			'予算売上構成比
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_Y_HEIKINURI,xIdx)) & ", "			'予算平均売上
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_J_KYAKUSU,xIdx)) & ", "			'実績客数
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_J_KYAKUHI,xIdx)) & ", "			'実績客数構成比
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_J_HEIKINKYAKU,xIdx)) & ", "		'実績平均客数
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_KYAKU_YOSANHI,xIdx)) & ", "		'客数予算比
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_J_KYAKUTANKA,xIdx)) & ", "		'実績客単価
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_J_URIAGE,xIdx)) & ", "			'実績売上	
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_J_URIAGEHI,xIdx)) & ", "			'実績売上構成比
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_J_HEIKINURI,xIdx)) & ", "			'実績平均売上
			xstrSql = xstrSql & cfNullToZero(aparrInsWorkData(COL_URI_YOSANHI,xIdx)) & ", "			'売上予算比

			xstrSql = xstrSql & "'" & xNewPageKey & "', "					'改頁Key 
			xstrSql = xstrSql & "'" & xOutputCond & "', "					'出力条件 
			xstrSql = xstrSql & "'" & apstrFromToDate & "' "				'対象期間 	
			xstrSql = xstrSql & " FROM ( SELECT 企業CD, 企業略称 FROM M_企業 WHERE 企業CD = " & xKigyoCd &") AS M_企業"
			xstrSql = xstrSql & " left join M_店舗 on M_企業.企業CD = M_店舗.企業CD and M_店舗.店舗CD = " &  xTenpoCd
			xstrSql = xstrSql & " left join M_企業 as M_企業FC on M_企業FC.企業CD = " & xFCKigyoCd		
	
			'Sql実行
			objConn.execute xstrSql,xCnt
			'エラー
			if err<>0 then
				call csOutputLogTxt(err.number, "afInsWork(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error",apstrPrcID)
				exit Function
			end if	
		end if

	next
	
	afInsWork = true
	
end function
%>

<%
Sub asAddData(xIdx)
'************************************************************************
'*  関数名　　: Sub asAddData()
'*  版数　　　: 001
'*  機能概要　: 取得データを集計
'*  引数　　　: xIdx　対象ｲﾝﾃﾞｯｸｽ
'*  備考　　　:
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
'************************************************************************

Dim xLowIdx '行IDX
	
	'天候を行Idxに使用
	xLowIdx = aparrTblData(T_COL_TENKO,xIdx)

	'日数
	aparrInsWorkData(COL_NISSU,xLowIdx) = aparrInsWorkData(COL_NISSU,xLowIdx) + 1 
	aparrInsWorkData(COL_NISSU,6) = aparrInsWorkData(COL_NISSU,6) + 1  '合計
	'予算日数
	if aparrTblData(T_COL_Y_KYAKUSU, xIdx) <> "" then
		aparrInsWorkData(COL_Y_NISSU,xLowIdx) = aparrInsWorkData(COL_Y_NISSU,xLowIdx) + 1
		aparrInsWorkData(COL_Y_NISSU,6) = aparrInsWorkData(COL_Y_NISSU,6) + 1 '合計
	end if
	'予算客数
	if aparrTblData(T_COL_Y_KYAKUSU, xIdx) <> "" then
		aparrInsWorkData(COL_Y_KYAKUSU,xLowIdx) = ccur(aparrInsWorkData(COL_Y_KYAKUSU,xLowIdx)) + ccur(aparrTblData(T_COL_Y_KYAKUSU,xIdx))
		aparrInsWorkData(COL_Y_KYAKUSU,6) = ccur(aparrInsWorkData(COL_Y_KYAKUSU,6)) + ccur(aparrTblData(T_COL_Y_KYAKUSU,xIdx))
	end if
	'予算売上
	if aparrTblData(T_COL_Y_URIAGE, xIdx) <> "" then	
		aparrInsWorkData(COL_Y_URIAGE,xLowIdx) = ccur(aparrInsWorkData(COL_Y_URIAGE,xLowIdx)) + ccur(aparrTblData(T_COL_Y_URIAGE,xIdx))
		aparrInsWorkData(COL_Y_URIAGE,6) = ccur(aparrInsWorkData(COL_Y_URIAGE,6)) + ccur(aparrTblData(T_COL_Y_URIAGE,xIdx))
	end if
	'実績客数
	if aparrTblData(T_COL_J_KYAKUSU,xIdx) <> "" then
		aparrInsWorkData(COL_J_KYAKUSU,xLowIdx) = ccur(aparrInsWorkData(COL_J_KYAKUSU,xLowIdx)) + ccur(aparrTblData(T_COL_J_KYAKUSU,xIdx))
		aparrInsWorkData(COL_J_KYAKUSU,6) = ccur(aparrInsWorkData(COL_J_KYAKUSU,6)) + ccur(aparrTblData(T_COL_J_KYAKUSU,xIdx))
	end if
	'実績売上
	if aparrTblData(T_COL_J_URIAGE,xIdx) <> "" then
		aparrInsWorkData(COL_J_URIAGE,xLowIdx) = ccur(aparrInsWorkData(COL_J_URIAGE,xLowIdx)) + ccur(aparrTblData(T_COL_J_URIAGE,xIdx))
		aparrInsWorkData(COL_J_URIAGE,6) = ccur(aparrInsWorkData(COL_J_URIAGE,6)) + ccur(aparrTblData(T_COL_J_URIAGE,xIdx))	
	end if
end sub
%>

<%
Function afUpdateWK()
'************************************************************************
'*  関数名　　: Function afUpdateWK() 
'*  版数　　　: 001
'*  機能概要　: 帳票出力用項目の更新
'*  引数　　　: 無し
'*  戻り値　　: True:成功
'*  　　　　　: False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
'************************************************************************
	Dim xstrSql
	Dim xCnt
	Dim xIdx

	'帳票表示設定関数戻り値
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	
	afUpdateWK = False

On Error Resume Next
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	if not cfGetRptDispConf(aplngKigyoCd, aplngTenpoCd, apintKigyoKbn, _
							"WK_TBL", "企業CD", "店舗CD", _
							xstrJoinSql, _
							xstrItemKigyoCD_L, xstrItemKigyoNM_L , _
							xstrItemKigyoDisp_R, xstrItemTenpoNM , _
							false) then					
		'エラー
		call asEditError(SQL_NG, 1)
		call csOutputLogTxt(err.number, "afUpdateWK(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",apstrPrcID)
		exit function
	end if

	'----------------------------------------------
	'　企業情報をUPDATE
	'----------------------------------------------		
	xstrSql = ""	
	xstrSql = xstrSql & "UPDATE SVA_天気別売上状況 set "
	xstrSql = xstrSql & " 企業CDL=WK_企業CDL"
	xstrSql = xstrSql & ",企業名称L=WK_企業名称L"
	xstrSql = xstrSql & ",企業名称R=WK_企業名称R" 
	xstrSql = xstrSql & ",店舗名称=WK_店舗名称"
	xstrSql = xstrSql & " FROM ("
	xstrSql = xstrSql & " select "
	xstrSql = xstrSql & " SESSIONID,"
	xstrSql = xstrSql & " 作成日時,"
	xstrSql = xstrSql & " WK_TBL.企業CD,"
	xstrSql = xstrSql & " WK_TBL.店舗CD,"
	xstrSql = xstrSql & xstrItemKigyoCD_L	  & " AS WK_企業CDL"	& ","
	xstrSql = xstrSql & xstrItemKigyoNM_L   & " AS WK_企業名称L"	& ","
	xstrSql = xstrSql & xstrItemKigyoDisp_R & " AS WK_企業名称R"	& ","
	xstrSql = xstrSql & xstrItemTenpoNM     & " AS WK_店舗名称 " 
	xstrSql = xstrSql & " from SVA_天気別売上状況 WK_TBL "
	xstrSql = xstrSql & xstrJoinSql
	xstrSql = xstrSql & ") WK_TBL"

	xstrSql = xstrSql & " WHERE WK_TBL.SESSIONID=SVA_天気別売上状況.SESSIONID"
	xstrSql = xstrSql & "   and WK_TBL.作成日時= SVA_天気別売上状況.作成日時"
	xstrSql = xstrSql & "   and WK_TBL.企業CD=SVA_天気別売上状況.企業CD"
	xstrSql = xstrSql & "   and WK_TBL.店舗CD=SVA_天気別売上状況.店舗CD"
	xstrSql = xstrSql & "   and SVA_天気別売上状況.SESSIONID = '" & apstrSessionID & "'"
	xstrSql = xstrSql & "   and SVA_天気別売上状況.作成日時  = '" & apstrDateTime & "'"

	'Sql実行
	objConn.commandtimeout = 120
	Server.ScriptTimeout = 120
	objConn.EXECUTE xstrSql,xCnt
	
	'エラーチェック
	if err<>0 then
		call asEditError(SQL_NG, 1)
		call csOutputLogTxt(err.number, "afUpdateWK(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error",apstrPrcID)
		exit Function		
	end if
	
	afUpdateWK = true
	
end function
%>

<%
Function afMakeDataSql()
'************************************************************************
'*  関数名　　: Function afMakeDataSql() 
'*  版数　　　: 001
'*  機能概要　: 明細ﾃﾞｰﾀ取得/帳票用のSQL文を作成
'*  引数　　　: 無し
'*  引数　　　: 無し
'*  戻り値　　: True:成功
'*  　　　　　: False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
'************************************************************************
	Dim xCnt
	Dim xExecuteFlg
	Dim xIdx

	'リストの中身をチェックし、店舗のデータが存在しない場合は、店舗コードと企業コードを条件にしない
	if (apintDispMode = P_CON_MEISAI_DISP) And (apintTenpoKbn = 1) then
		xExecuteFlg = false
		for xIdx = 0 to ubound(apstrSelTenpoData, 2)
			if (cstr(apstrSelTenpoData(0, xIdx)) = cstr(apstrSelTenpoCd_Meisai)) and _
			   (cstr(apstrSelTenpoData(2, xIdx)) = cstr(apstrSelKigyoCd_Meisai)) then 
				xExecuteFlg = true
			end if
		next
	else
		xExecuteFlg = true
	end if

	apstrSql = ""
	apstrSql = apstrSql & "SELECT "
	apstrSql = apstrSql & "       天候,"
	apstrSql = apstrSql & "       天気,"
	apstrSql = apstrSql & "       日数,"
	apstrSql = apstrSql & "       予算日数,"
	apstrSql = apstrSql & "       日数構成比,"
	apstrSql = apstrSql & "       予算客数,"
	apstrSql = apstrSql & "       予算客数構成比,"
	apstrSql = apstrSql & "       予算平均客数,"
	apstrSql = apstrSql & "       予算客単価,"
	apstrSql = apstrSql & "       予算売上,"
	apstrSql = apstrSql & "       予算売上構成比,"
	apstrSql = apstrSql & "       予算平均売上,"
	apstrSql = apstrSql & "       実績客数,"
	apstrSql = apstrSql & "       実績客数構成比,"
	apstrSql = apstrSql & "       実績平均客数,"
	apstrSql = apstrSql & "       客数予算比,"
	apstrSql = apstrSql & "       実績客単価,"
	apstrSql = apstrSql & "       実績売上,"
	apstrSql = apstrSql & "       実績売上構成比,"
	apstrSql = apstrSql & "       実績平均売上,"
	apstrSql = apstrSql & "       売上予算比,"
	apstrSql = apstrSql & "       改頁Key,"
	apstrSql = apstrSql & "       出力条件,"
	apstrSql = apstrSql & "       対象期間,"
	apstrSql = apstrSql & "       SESSIONID,"
	apstrSql = apstrSql & "       作成日時,"
	apstrSql = apstrSql & "       企業CD,"
	apstrSql = apstrSql & "       企業CDL,"
	apstrSql = apstrSql & "       企業名称L,"
	apstrSql = apstrSql & "       店舗CD,"
	apstrSql = apstrSql & "       店舗名称,"
	apstrSql = apstrSql & "       企業名称R "
	'********  改ページ処理'
	if apstrKaiPage = "1" then   '店舗単位選択有
		apstrSql = apstrSql & ", RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー,"	
	else
		apstrSql = apstrSql & ", RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) AS 改ページキー,"	
	end if
	'ワーク抽出ＳＱＬ
	apstrSql = apstrSql & " case when 企業CD = " & aplngKigyoCd 
	apstrSql = apstrSql & "   then 0 " 
	apstrSql = apstrSql & "   else 企業CD end as OrderKey, "
	apstrSql = apstrSql & "'" & apstrPrcID & "' as PrcID " 
	apstrSql = apstrSql & " from SVA_天気別売上状況"
	apstrSql = apstrSql & " where SESSIONID = '" & apstrSessionID & "'"
	apstrSql = apstrSql & " and 作成日時 = '" & apstrDateTime & "'"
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
	apstrSql = apstrSql & " order by OrderKey, 店舗CD "

	'明細の場合ﾃﾞｰﾀを取得
	if apintDispMode = P_CON_MEISAI_DISP then
		select case cfMkArraySearchData(apstrSql, xCnt, aparrMeisaiData, False)
			case SQL_SUCCESS
				afMakeDataSql = SQL_SUCCESS
			case SQL_DATA_NONE
				call asEditError(SQL_DATA_NONE, 1)
				afMakeDataSql = SQL_DATA_NONE
				exit function
			case SQL_NG
				call asEditError(SQL_NG, 1)
				call csOutputLogTxt(err.number, "afMakeDataSql(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error",apstrPrcID)
				afMakeDataSql = SQL_NG
				exit function
		end select
	end if

End Function
%>

<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar640.xml"
	
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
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
			SubPdfWin = window.open('../tar640/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)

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
Sub asMakeHTML_Meisai()
'************************************************************************
'*  関数名　　: Sub asMakeHTML_Meisai() 
'*  版数　　　: 001
'*  機能概要　: 明細出力処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
'*          　: Rev 11.8.5 合計の計算のバグを修正 by 田坂
'************************************************************************
	Dim xstrBackBtn
	Dim xstrNextBtn
	Dim xstrBtnTable
	Dim xintSelectIdx
	Dim xIdx
	Dim xstrBGColor

	'合計計算用
	Dim xlngCal_Nissu
	Dim xlngCal_Y_Nissu
	Dim xlngCal_Y_Kyakusu
	Dim xlngCal_Y_Heikinkyaku
	Dim xlngCal_Y_Kyakutanka
	Dim xlngCal_Y_Uriage
	Dim xlngCal_Y_Heikinuri
	Dim xlngCal_J_Kyakusu
	Dim xlngCal_J_Heikinkyaku
	Dim xlngCal_J_Kyakutanka
	Dim xlngCal_J_Uriage
	Dim xlngCal_J_Heikinuri
	Dim xlngCal_Kyaku_Yosanhi
	Dim xlngCal_Uri_Yosanhi
	
	'初期化
	xstrBackBtn = "hidden"
	xstrNextBtn = "hidden"
	xstrBtnTable = "display:none;"

	if Cint(apintTenpoKbn) = 1 then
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

<div id="divMeisai_jouken" style="width:770px;">
<!-- 前へ / 次へ ボタン -->	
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
	if Cint(apintTenpoKbn) = 1 Then %>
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

<!-- 明細部 -->
	<br>
	<div id="divMeisaiTable">
	<table class="tbl_radius tbl_shadow tbl_center"  style="width:1500px;">
	  <colgroup>
	    <col width="100px" />
	    <col width="80px" />
	    <col width="80px" />
	    <col width="100px" />
	    <col width="80px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="80px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="80px" />
	    <col width="100px" />
	    <col width="80px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="80px" />
	    <col width="100px" />
	    <col width="80px" />
	  </colgroup>

	  <tr>
	    <td class="cell_header cell_center" rowspan="2">天気</td>
	    <td class="cell_header cell_center" rowspan="2">日数</td>
	    <td class="cell_header cell_center" rowspan="2">構成比</td>
	    <td class="cell_header cell_center" colspan="7">予算</td>
	    <td class="cell_header cell_center" colspan="9">実績</td>
	  </tr>
	  <tr>
	  	<td class="cell_header cell_center">総客数</td>
	    <td class="cell_header cell_center">構成比</td>
	    <td class="cell_header cell_center">平均客数</td>
	    <td class="cell_header cell_center">客単価</td>
	    <td class="cell_header cell_center">売上金額</td>
	    <td class="cell_header cell_center">構成比</td>
	    <td class="cell_header cell_center">平均売上</td>
	    <td class="cell_header cell_center">総客数</td>
	    <td class="cell_header cell_center">構成比</td>
	    <td class="cell_header cell_center">平均客数</td>
	    <td class="cell_header cell_center">予算比</td>
	    <td class="cell_header cell_center">客単価</td>
	    <td class="cell_header cell_center">売上金額</td>
	    <td class="cell_header cell_center">構成比</td>
	    <td class="cell_header cell_center">平均売上</td>
	    <td class="cell_header cell_center">予算比</td>
	  </tr>
<%
	'初期化
	xlngCal_Y_Nissu = 0
	xlngCal_Nissu = 0
	xlngCal_Y_Kyakusu = 0
	xlngCal_Y_Heikinkyaku = 0
	xlngCal_Y_Kyakutanka = 0
	xlngCal_Y_Uriage = 0
	xlngCal_Y_Heikinuri = 0
	xlngCal_J_Kyakusu = 0
	xlngCal_J_Heikinkyaku = 0
	xlngCal_J_Kyakutanka = 0
	xlngCal_J_Uriage = 0
	xlngCal_J_Heikinuri = 0
	xlngCal_Kyaku_Yosanhi = 0
	xlngCal_Uri_Yosanhi = 0

	for xIdx = 0 to ubound(aparrMeisaiData,2)
		xstrBGColor = P_CON_DISP_WHITE
		if xIdx mod 2 = 0 then
			'偶数行は背景色を変更
			xstrBGColor = P_CON_DISP_YELLOW
		end if 

		'合計の計算を行う
		xlngCal_Y_Nissu       = xlngCal_Y_Nissu + CLng(aparrMeisaiData(COL_Y_NISSU,xIdx))
		xlngCal_Nissu         = xlngCal_Nissu + CLng(aparrMeisaiData(COL_NISSU,xIdx))
		xlngCal_Y_Kyakusu     = xlngCal_Y_Kyakusu + CLng(aparrMeisaiData(COL_Y_KYAKUSU,xIdx))
		xlngCal_Y_Uriage      = xlngCal_Y_Uriage + CLng(aparrMeisaiData(COL_Y_URIAGE,xIdx))
		xlngCal_J_Kyakusu     = xlngCal_J_Kyakusu + CLng(aparrMeisaiData(COL_J_KYAKUSU,xIdx))
		xlngCal_J_Uriage      = xlngCal_J_Uriage + CLng(aparrMeisaiData(COL_J_URIAGE,xIdx))
%>
	  <tr>
	  	<td class="<%=xstrBGColor%> cell_center"><%=aparrMeisaiData(COL_TENKI,xIdx)%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_NISSU,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(aparrMeisaiData(COL_NISSUHI,xIdx)*100,1,-1,0,0)%>%</td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_Y_KYAKUSU,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(aparrMeisaiData(COL_Y_KYAKUHI,xIdx)*100,1,-1,0,0)%>%</td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_Y_HEIKINKYAKU,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_Y_KYAKUTANKA,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_Y_URIAGE,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(aparrMeisaiData(COL_Y_URIAGEHI,xIdx)*100,1,-1,0,0)%>%</td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_Y_HEIKINURI,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_J_KYAKUSU,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(aparrMeisaiData(COL_J_KYAKUHI,xIdx)*100,1,-1,0,0)%>%</td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_J_HEIKINKYAKU,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(aparrMeisaiData(COL_KYAKU_YOSANHI,xIdx)*100,1,-1,0,0)%>%</td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_J_KYAKUTANKA,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_J_URIAGE,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(aparrMeisaiData(COL_J_URIAGEHI,xIdx)*100,1,-1,0,0)%>%</td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_J_HEIKINURI,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(aparrMeisaiData(COL_URI_YOSANHI,xIdx)*100,1,-1,0,0)%>%</td>
	  </tr>
<%
	next

	'平均客数(総客数/日数)、平均売上(売上金額/日数)を求める
	if xlngCal_Y_Nissu > 0 then
		xlngCal_Y_Heikinkyaku = cfRoundFormatNumber(xlngCal_Y_Kyakusu / xlngCal_Y_Nissu,0)
		xlngCal_Y_Heikinuri = cfRoundFormatNumber(xlngCal_Y_Uriage / xlngCal_Y_Nissu,0)
	end if
	if xlngCal_Nissu > 0 then
		xlngCal_J_Heikinkyaku = cfRoundFormatNumber(xlngCal_J_Kyakusu / xlngCal_Nissu,0)
		xlngCal_J_Heikinuri = cfRoundFormatNumber(xlngCal_J_Uriage / xlngCal_Nissu,0)
	end if

	'客単価を求める(売上金額/総客数)
	if xlngCal_Y_Kyakusu <> 0 then
		xlngCal_Y_Kyakutanka = cfRoundFormatNumber(xlngCal_Y_Uriage / xlngCal_Y_Kyakusu,0)
	end if
	if xlngCal_J_Kyakusu <> 0 then
		xlngCal_J_Kyakutanka = cfRoundFormatNumber(xlngCal_J_Uriage / xlngCal_J_Kyakusu,0)
	end if

	'予算比を求める(実績/予算*100)
	if xlngCal_Y_Kyakusu <> 0 then
		xlngCal_Kyaku_Yosanhi = xlngCal_J_Kyakusu / xlngCal_Y_Kyakusu * 100
	end if
	if xlngCal_Y_Uriage <> 0 then
		xlngCal_Uri_Yosanhi = xlngCal_J_Uriage / xlngCal_Y_Uriage * 100
	end if

%>
<!-- 合計 -->
	  <tr>
	  	<td class="cell_header cell_center cell_center">合計</td>
	  	<td class="sub_cell_field cell_right"><%=FormatNumber(xlngCal_Nissu,0,0,0,-1)%></td>
	  	<td class="sub_cell_field cell_right">&nbsp;</td>
	  	<td class="sub_cell_field cell_right"><%=cfChgKingaku(xlngCal_Y_Kyakusu)%></td>
	  	<td class="sub_cell_field cell_right">&nbsp;</td>
	  	<td class="sub_cell_field cell_right"><%=cfChgKingaku(xlngCal_Y_Heikinkyaku)%></td>
	  	<td class="sub_cell_field cell_right"><%=cfChgKingaku(xlngCal_Y_Kyakutanka)%></td>
	  	<td class="sub_cell_field cell_right"><%=cfChgKingaku(xlngCal_Y_Uriage)%></td>
	  	<td class="sub_cell_field cell_right">&nbsp;</td>
	  	<td class="sub_cell_field cell_right"><%=cfChgKingaku(xlngCal_Y_Heikinuri)%></td>
	  	<td class="sub_cell_field cell_right"><%=cfChgKingaku(xlngCal_J_Kyakusu)%></td>
	  	<td class="sub_cell_field cell_right">&nbsp;</td>
	  	<td class="sub_cell_field cell_right"><%=cfChgKingaku(xlngCal_J_Heikinkyaku)%></td>
	  	<td class="sub_cell_field cell_right"><%=cfRoundFormatNumber(xlngCal_Kyaku_Yosanhi,1)%>%</td>
	  	<td class="sub_cell_field cell_right"><%=cfChgKingaku(xlngCal_J_Kyakutanka)%></td>
	  	<td class="sub_cell_field cell_right"><%=cfChgKingaku(xlngCal_J_Uriage)%></td>
	  	<td class="sub_cell_field cell_right">&nbsp;</td>
	  	<td class="sub_cell_field cell_right"><%=cfChgKingaku(xlngCal_J_Heikinuri)%></td>
	  	<td class="sub_cell_field cell_right"><%=cfRoundFormatNumber(xlngCal_Uri_Yosanhi,1)%>%</td>
	  </tr>
	</table>
	</div>
	
<!-- ページ遷移用hidden -->
	<input type="hidden" name="hidSelPos" value="<%=xintSelectIdx%>">
	<input type="hidden" name="hidDateTime" value="<%=apstrDateTime%>">
	<input type="hidden" name="hidKigyoCd" value="<%=aplngKigyoCd%>">
	<input type="hidden" name="selMeisaiList">
	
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
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
'************************************************************************	
Dim xIdx
Dim xstrSelectBoxValue		'ｾﾚｸﾄﾎﾞｯｸｽの値(店舗CD,企業CDのｶﾝﾏ区切り)
Dim xKigyoTitle

	'個別JavaScript読み込み
	Call asCreateJavascript_crw

%>
<!-- 検索条件表示部 -->
	<div class="divMeisaiFrame">
		<table>
		  <colgroup>
		    <col width="60px">
		    <col width="350px">
		    <col width="60px">
		    <col />
		  </colgroup>
		  <tr>
		    <td>対象日</td>
		    <td>：&nbsp;&nbsp;<%=apstrMeisaiFromToDate%></td>
		    <td>売上金額</td>
		    <td>：&nbsp;&nbsp;<%=apstrUriZeiKbn%></td>
		  </tr>

<% 'ジー、ザーでログインした場合、企業名を表示する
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
			<td>：&nbsp;&nbsp;<%=apstrDispKigyoNm%></td>
		</tr>
<%
	End If
%>
		  
<% '店舗ログイン時は表示しない
	if Cint(apintTenpoKbn) = 1 Then %>
		  <tr>
			<td>店舗名</td>
		    <td colspan="3">：&nbsp;&nbsp;<select name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
<%				for xIdx = 0 to ubound(apstrSelTenpoData, 2) 
					xstrSelectBoxValue = apstrSelTenpoData(0, xIdx) & "," & apstrSelTenpoData(2, xIdx)
					if cstr(apstrSelTenpoData(0, xIdx)) = cstr(apstrSelTenpoCd_Meisai) and _
					   cstr(apstrSelTenpoData(2, xIdx)) = cstr(apstrSelKigyoCd_Meisai) then  %>
						<option value="<%=xstrSelectBoxValue%>" selected><%=apstrSelTenpoData(1, xIdx)%></option>
<%                  else %>
						<option value="<%=xstrSelectBoxValue%>"><%=apstrSelTenpoData(1, xIdx)%></option>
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
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  版数　　　: 001
'*  機能概要　: 店舗セレクトボックス内容を取得する
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
'************************************************************************
	Dim xstrSql
	Dim xCnt
	Dim xResult
	
	afGetTenpoData = false
	
	'SQL作成
	xstrSql = ""
	xstrSql = xstrSql & " SELECT"
	xstrSql = xstrSql & "     店舗CD"
	xstrSql = xstrSql & "     , 店舗名称"
	xstrSql = xstrSql & "     , 企業CD "
	xstrSql = xstrSql & " FROM"
	xstrSql = xstrSql & "     SVA_天気別売上状況 "
	xstrSql = xstrSql & " WHERE"
	xstrSql = xstrSql & "     SESSIONID = '" & apstrSessionID & "'"
	xstrSql = xstrSql & "     AND 作成日時 = '" & apstrDateTime & "'"
	xstrSql = xstrSql & " GROUP BY"
	xstrSql = xstrSql & "     企業CD"
	xstrSql = xstrSql & "     , 店舗CD"
	xstrSql = xstrSql & "     , 店舗名称 "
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
			afGetTenpoData = true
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
	if (apintScreenId = 1 Or apintScreenId = 2) then
		If Not(afGetKigyoNm(apstrSelKigyoCd_Meisai)) then
			exit function
		end if
	end if

end function
%>

<%
Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetKigyoNm() 
'*  版数　　　: 001
'*  機能概要　: 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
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
		Call asEditError(SQL_NG, 1)
		exit function
	case SQL_DATA_NONE
		Call asEditError(SQL_DATA_NONE, 1)
		exit function
	end select
	
	apstrDispKigyoNm = xData(0,0)
	
	afGetKigyoNm = true
End Function
%>
