<!-- crw.asp -->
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
'*  更新履歴　    : Rev 11.6.17 新規作成 by 江崎
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'*                : Rev 18.1.31  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) SQLNCLI使用停止 by tamura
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
Dim apstrPrcID					'起動元ﾌﾟﾛｸﾞﾗﾑ名(tar220:通常 tar221:FCｼﾞｰ tar222:FCｻﾞｰ tar223:SVR)				
Dim apintScreenId				'呼出元判別用CD(0:tar220 1:tar221 2:tar222 2:tar223)
Dim apstrDateTime				'作成日時
Dim aplngKigyoCd				'企業CD
Dim aplngTenpoCd				'店舗CD
Dim apintKigyoKbn				'企業区分
Dim apintTenpoKbn				'店舗区分(0:店舗 1:本部 2:配送部門)
Dim apstrKitenbi				'基点日

Dim apintYear					'選択された年度
Dim apintMonth					'選択された月
Dim apstrSysDate				'ｼｽﾃﾑ日付
Dim apstrShimeStartDate			'月度開始日(売上基本ﾏｽﾀ)
Dim apstrShimeEndDate			'月度終了日(売上基本ﾏｽﾀ)

Dim apstrUriZeiKbn				'売上金額(1:純売上(税込) 2:純売上(税抜) 3:総売上(税込) 4:総売上(税抜))
Dim apstrselKigyoCd				'選択企業CD
Dim apstrselTenpoCd				'選択店舗CD
Dim apstrOutputContent			'出力内容

Dim aparrKigyoData()			'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoData()			'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim apstrSql					'帳票/明細出力用SQL
Dim apstrSelTenpoCd_Meisai		'明細選択店舗ｺｰﾄﾞ
Dim apstrSelKigyoCd_Meisai		'明細選択企業ｺｰﾄﾞ
Dim apintDispMode				'表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
Dim apstrSelTenpoData()			'明細画面の店舗ﾘｽﾄ
Dim apintSelTenpoCnt			'明細画面の店舗件数
Dim apstrDispKigyoNm			'(ｼﾞｰｻﾞｰのみ)表示企業名称

Dim apintPageMode				'ﾍﾟｰｼﾞﾓｰﾄﾞ(1:前へ/次へﾎﾞﾀﾝで遷移)
Dim apintblnDiffKessan			'対象期間判定用

'----------------------------------------------
'　明細表示用データ
'----------------------------------------------
'検索結果データ
Dim aparrMeisaiData()
'明細のｲﾝﾃﾞｯｸｽ
Const COL_HIDUKE           = 8		' 売上日
Const COL_DISP_HIDUKE      = 9		' 表示日付
Const COL_YOBI             = 10		' 曜日
Const COL_TENKI            = 11		' 天気
Const COL_N_URIAGE         = 12		' 売上高_日計
Const COL_N_KUMISU         = 13		' 組数_日計
Const COL_N_KUMITANKA      = 14		' 組単価_日計
Const COL_N_KYAKUSU        = 15		' 客数_日計
Const COL_N_KYAKUTANKA     = 16		' 客単価_日計
Const COL_N_KAITENRITU     = 17		' 回転率_日計
Const COL_N_SEKITANKA      = 18		' 席単価_日計
Const COL_N_TUBOTANKA      = 19		' 坪単価_日計
Const COL_N_ROUDOH         = 20		' 労働Ｈ_日計
Const COL_N_JINURIAGE      = 21		' 人事売上高_日計
Const COL_N_JINSEKKYAKU    = 22		' 人事接客数_日計
Const COL_R_URIAGE         = 23		' 売上高_累計
Const COL_R_KUMISU         = 24		' 組数_累計
Const COL_R_KUMITANKA      = 25		' 組単価_累計
Const COL_R_KYAKUSU        = 26		' 客数_累計
Const COL_R_KYAKUTANKA     = 27		' 客単価_累計
Const COL_R_KAITENRITU     = 28		' 回転率_累計
Const COL_R_SEKITANKA      = 29		' 席単価_累計
Const COL_R_TUBOTANKA      = 30		' 坪単価_累計
Const COL_R_ROUDOH         = 31		' 労働Ｈ_累計
Const COL_R_JINURIAGE      = 32		' 人事売上高_累計
Const COL_R_JINSEKKYAKU    = 33		' 人事接客数_累計
Const COL_TAISYOBI	       = 34		' 対象日



'----------------------------------------------
'　表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
'----------------------------------------------
Const P_CON_MEISAI_DISP = 1
Const P_CON_PREVIEW = 2

'----------------------------------------------
'　画面モード【0:コマンド押下でのcall 1:明細画面からのcall(次へ・前へ) 2:プレビュー(選択店舗/全店舗)】
'----------------------------------------------
Const P_CON_DISP_COMMAND = 0
Const P_CON_DISP_MEISAI = 1

'----------------------------------------------
'　明細部の色
'----------------------------------------------
Const P_CON_DISP_WHITE   = "cell_field_odd"
Const P_CON_DISP_YELLOW  = "cell_field_even"

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End
	End If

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
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
'************************************************************************

	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	apstrSessionID	 = session.SessionID							'ｾｯｼｮﾝID
	apstrUserID      = Session("LogonId")							'ﾕｰｻﾞID
	apstrPrcID       = LCase(SESSION("PROCID"))						'起動元ﾌﾟﾛｸﾞﾗﾑ名(tar640:通常 tar641:FCｼﾞｰ tar642:FCｻﾞｰ tar643:SVR)
	apintScreenId    = Right(SESSION("PROCID"),1)					'呼出元判別用CD(0:tar640 1:tar641 2:tar642 2:tar643)
	aplngKigyoCd     = Request("KigyoCd")							'企業CD
	aplngTenpoCd     = Request("TenpoCd")							'店舗CD
	apintKigyoKbn    = Request("KigyoKbn")							'企業区分
	apintTenpoKbn    = Cint(Request("TenpoKbn"))					'店舗区分
	apintblnDiffKessan  = Request("DiffKessan")						'店舗区分

	'対象年月
	apintYear        = Request("Taisyo_Year")						'年
	apintMonth       = right("00" & Request("Taisyo_Month"),2)		'月
	apintDispMode    = Cint(Request("DispMode"))					'表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
	apintPageMode    = Cint(Request("PageMoveMode"))				'ﾍﾟｰｼﾞﾓｰﾄﾞ(1:前へ/次へﾎﾞﾀﾝで遷移)

	if apintPageMode = P_CON_DISP_COMMAND then
		apstrDateTime    = cfSetDatetime							'現在日時
	else
		apstrDateTime    = Request("DateTime")						'現在日時
	end if
	
	'出力内容
	if Cint(apintTenpoKbn) = 1 Then
		'本部ログイン時
		apstrOutputContent = Request("OutputContent")
	else
		'店舗ログイン時
		apstrOutputContent = "0"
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
	If Cint(apintTenpoKbn) = 1 Then
		'本部ログインの場合
		apstrselTenpoCd = Request("selMeisaiList")
		if Request("MeisaiSelTenpo") <> "" and _
		   Request("MeisaiSelKigyo") <> "" then
		    '総合計の場合は画面用にコードを変換（店舗４桁、企業９桁）
		    If Cstr(Request("MeisaiSelTenpo")) = "99999" Then
				apstrSelTenpoCd_Meisai = 9999
				apstrSelKigyoCd_Meisai = 999999999
			Else				
				apstrSelTenpoCd_Meisai = CLng(Request("MeisaiSelTenpo"))
				apstrSelKigyoCd_Meisai = CLng(Request("MeisaiSelKigyo"))
			End If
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
		If Not afInsertWorkData() Then
			Exit Sub
		end If
	end if


	'----------------------------------------------
	'　結果表示処理(明細表示/帳票出力)
	'----------------------------------------------
		if (apintDispMode = P_CON_MEISAI_DISP) and _
			(Cint(apintTenpoKbn) = 1) then
			'店舗ﾘｽﾄを取得(明細・本部ﾛｸﾞｲﾝ)
			if afGetTenpoData = false then exit sub
		End If
		
		'SQL作成
	if afMakeDataSql <> SQL_SUCCESS then exit sub

	if apintDispMode = P_CON_MEISAI_DISP then
		'明細作成
		Call asMakeHTML_Meisai
	else
		'帳票表示
		if Not(afOpenReportHTML) then
			call asEditError(SQL_NG, 1)
			exit sub
		end if
	end if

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
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
'************************************************************************
	Dim xIdx						'ｶｳﾝﾀ
	Dim xstrWkKigyoCd				'配列より取得した企業ｺｰﾄﾞ
	Dim xstrMonth					'入力月度
	Dim xintCompKessanbi			'決算日比較用
	Dim xblnDiffKessan				'決算日同一ﾁｪｯｸﾌﾗｸﾞ
	
On Error Resume Next

	afInsertWorkData = False

	'入力月度設定
	xstrMonth = apintYear & "/" & apintMonth

	'対象企業の取得
	If Not afSetOutputKigyoTenpo() Then Exit Function

	xblnDataChkFlg = false
	xblnDiffKessan = false
	apintblnDiffKessan = false

	For xIdx = 0 To ubound(aparrKigyoData,2)
		'処理対象企業CDのｾｯﾄ
		xstrWkKigyoCd    = aparrKigyoData(0,xIdx)
		
		if xIdx = 0 then
			'比較用決算日をｾｯﾄ
			xintCompKessanbi = Cint(aparrKigyoData(1,xIdx))
		end if

		'企業の月度の日を取得
		call csGetGetudoDate(xstrMonth,aparrKigyoData(1,xIdx),aparrKigyoData(3,xIdx),apstrShimeStartDate,apstrShimeEndDate)	'対象日取得

		'ﾜｰｸに登録
		if not afInsWork(xstrWkKigyoCd) then
			call asEditError(SQL_NG, 1)
			exit Function
		end if
			
		'企業の決算日が異なる場合
		if xintCompKessanbi <> Cint(aparrKigyoData(1,xIdx)) then
			xblnDiffKessan = true
			apintblnDiffKessan = true
		end if

	Next
	
	'出力内容が"総合計"で、企業の決算日が異なる場合、明細を出力しない
	if apstrOutputContent = "1" and _
	   xblnDiffKessan = true then
	   call asEditError(3, 1)
	   exit Function
	end if

	'累計・週計・月計・比率作成処理
	if afSumDataInsert = false then
		call asEditError(SQL_NG, 1)
		exit Function
	end if

	'帳票出力用項目の更新
	if Not(afUpdateWK()) then exit Function

	'企業の決算日が同じ/出力内容で「総合計」を選択された場合、総合計表示
	if xblnDiffKessan = false and _
	   apstrOutputContent <> "0" then
		if afInsertGokei = false then
			call asEditError(SQL_NG, 1)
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
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
'************************************************************************
	Dim xstrSql					'SQL文
	Dim xintTempCnt				'検索結果件数
	
On Error Resume Next

	afSetOutputKigyoTenpo = False

	'表示対象企業取得(企業単位)
	xstrSql = " SELECT "
	xstrSql = xstrSql & "      M_企業.企業CD,"
	xstrSql = xstrSql & "      Max(M_企業.決算日) as 決算日,"
	xstrSql = xstrSql & "      Max(M_企業.決算月) as 決算月,"
	xstrSql = xstrSql & "      Max(M_企業.月度ﾌﾗｸﾞ) as 月度ﾌﾗｸﾞ,"
	xstrSql = xstrSql & "      Max(M_企業.年度ﾌﾗｸﾞ) as 年度ﾌﾗｸﾞ,"
	xstrSql = xstrSql & "      Max(M_企業.企業略称) as 企業略称 "
	xstrSql = xstrSql & " FROM M_企業"
    xstrSql = xstrSql & " LEFT JOIN M_企業修正"
    xstrSql = xstrSql & " ON M_企業.企業CD=M_企業修正.企業CD "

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
Function afInsWork(xKigyoCd)
'************************************************************************
'*  関数名　　: Function afInsWork()
'*  版数　　　: 001
'*  機能概要　: SVA_店舗稼動状況表に登録
'*  引数　　　: xKigyoCd　企業ｺｰﾄﾞ
'*  戻り値　　: True:成功
'*  　　　　　: False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
'*            : Rev 18.1.31  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) SQLNCLI使用停止 by tamura
'************************************************************************
	Dim xstrSql
	Dim xFCKigyoCd			'FC企業CD
	Dim xCnt				'処理件数

	afInsWork = false

On Error Resume Next
	
	'FC企業CD
	If (apintScreenId = 1 Or apintScreenId = 2) Then
		xFCKigyoCd = Request("KigyoCd")
	else
		xFCKigyoCd = 0
	end if

	xstrSql = xstrSql & "INSERT INTO SVA_店舗稼動状況表 "
	xstrSql = xstrSql & "(SESSIONID"
	xstrSql = xstrSql & ",作成日時"
	xstrSql = xstrSql & ",企業CD"
	xstrSql = xstrSql & ",店舗CD"
	xstrSql = xstrSql & ",売上日"
	xstrSql = xstrSql & ",表示日付"
	xstrSql = xstrSql & ",曜日"
	xstrSql = xstrSql & ",天候"
	xstrSql = xstrSql & ",純売上"
	xstrSql = xstrSql & ",組数"
	xstrSql = xstrSql & ",組単価"
	xstrSql = xstrSql & ",客数"
	xstrSql = xstrSql & ",客単価"
	xstrSql = xstrSql & ",回転率"
	xstrSql = xstrSql & ",席単価"
	xstrSql = xstrSql & ",坪単価"
	xstrSql = xstrSql & ",実労働時間"
	xstrSql = xstrSql & ",人時売上高"
	xstrSql = xstrSql & ",人時接客数"
	xstrSql = xstrSql & ",対象日"
	xstrSql = xstrSql & ") "
	
	xstrSql = xstrSql & " SELECT "
	xstrSql = xstrSql & "'" & apstrSessionID & "' AS SESSIONID"
	xstrSql = xstrSql & ",'" & apstrDateTime & "' AS 作成日時"
	xstrSql = xstrSql & ",TEMP_店舗.企業CD"
	xstrSql = xstrSql & ",TEMP_店舗.店舗CD"
	xstrSql = xstrSql & ",TEMP_期間.日付"
	'表示日付
	xstrSql = xstrSql & ",SUBSTRING(TEMP_期間.日付,6,5) AS 表示日付"
	'曜日
	xstrSql = xstrSql & ",SUBSTRING(DATENAME(DW,日付),1,1) AS 曜日"
	'天候
	xstrSql = xstrSql & ",TEMP_日別売上F.天候"
	'純売上
	xstrSql = xstrSql & ",(CASE WHEN TEMP_日別売上F.純売上 IS NULL THEN 0 ELSE TEMP_日別売上F.純売上 END) AS 純売上"
	'組数
	xstrSql = xstrSql & ",(CASE WHEN TEMP_日別売上F.組数 IS NULL THEN 0 ELSE TEMP_日別売上F.組数 END) AS 組数"
	'組単価
	xstrSql = xstrSql & ",(CASE WHEN"
	xstrSql = xstrSql &			" (CASE WHEN TEMP_日別売上F.組数 IS NULL THEN 0 ELSE TEMP_日別売上F.組数 END) = 0 THEN 0"
	xstrSql = xstrSql &			" ELSE (CASE WHEN TEMP_日別売上F.純売上 IS NULL THEN 0 ELSE TEMP_日別売上F.純売上 END)/TEMP_日別売上F.組数 END) AS 組単価"
	'客数
	xstrSql = xstrSql & ",(CASE WHEN TEMP_日別売上F.客数 IS NULL THEN 0 ELSE TEMP_日別売上F.客数 END) AS 客数"
	'客単価
	xstrSql = xstrSql & ",(CASE WHEN"
	xstrSql = xstrSql &			" (CASE WHEN TEMP_日別売上F.客数 IS NULL THEN 0 ELSE TEMP_日別売上F.客数 END) = 0 THEN 0"
	xstrSql = xstrSql &			" ELSE (CASE WHEN TEMP_日別売上F.純売上 IS NULL THEN 0 ELSE TEMP_日別売上F.純売上 END)/TEMP_日別売上F.客数 END) AS 客単価"
	'回転率
	xstrSql = xstrSql & ",ROUND((CASE WHEN"
	xstrSql = xstrSql &			" (CASE WHEN TEMP_日別売上F.席数 IS NULL THEN 0 ELSE TEMP_日別売上F.席数 END) = 0 THEN 0"
	xstrSql = xstrSql &			" ELSE (CASE WHEN TEMP_日別売上F.客数 IS NULL THEN 0 ELSE TEMP_日別売上F.客数 END)/TEMP_日別売上F.席数 END),2) AS 回転率"
	'席単価
	xstrSql = xstrSql & ",(CASE WHEN"
	xstrSql = xstrSql &			" (CASE WHEN TEMP_日別売上F.席数 IS NULL THEN 0 ELSE TEMP_日別売上F.席数 END) = 0 THEN 0"
	xstrSql = xstrSql &			" ELSE (CASE WHEN TEMP_日別売上F.純売上 IS NULL THEN 0 ELSE TEMP_日別売上F.純売上 END)/TEMP_日別売上F.席数 END) AS 席単価"
	'坪単価
	xstrSql = xstrSql & ",(CASE WHEN"
	xstrSql = xstrSql &			" (CASE WHEN TEMP_日別売上F.坪数 IS NULL THEN 0 ELSE TEMP_日別売上F.坪数 END) = 0 THEN 0"
	xstrSql = xstrSql &			" ELSE (CASE WHEN TEMP_日別売上F.純売上 IS NULL THEN 0 ELSE TEMP_日別売上F.純売上 END)/TEMP_日別売上F.坪数 END) AS 坪単価"
	'人時売上高
	xstrSql = xstrSql & ",(CASE WHEN TEMP_日別売上F.実労働時間 IS NULL THEN 0 ELSE TEMP_日別売上F.実労働時間 END) AS 実労働時間"
	xstrSql = xstrSql & ",(CASE WHEN"
	xstrSql = xstrSql &			" (CASE WHEN TEMP_日別売上F.実労働時間 IS NULL THEN 0 ELSE TEMP_日別売上F.実労働時間 END) = 0 THEN 0"
	xstrSql = xstrSql &			" ELSE ROUND((CASE WHEN TEMP_日別売上F.純売上 IS NULL THEN 0 ELSE TEMP_日別売上F.純売上 END)/TEMP_日別売上F.実労働時間,0) END) AS 人時売上高"
	'人時接客数
	xstrSql = xstrSql & ",(CASE WHEN"
	xstrSql = xstrSql &			" (CASE WHEN TEMP_日別売上F.実労働時間 IS NULL THEN 0 ELSE TEMP_日別売上F.実労働時間 END) = 0 THEN 0"
	xstrSql = xstrSql &			" ELSE ROUND((CASE WHEN TEMP_日別売上F.客数 IS NULL THEN 0 ELSE TEMP_日別売上F.客数 END)/TEMP_日別売上F.実労働時間,3) END) AS 人時接客数"
	'対象日(yyyy年mm月度 yyyy年mm月dd日 ～ yyyy年mm月dd日)
	xstrSql = xstrSql & ",'" & apintYear & "年" & apintMonth & "月度　"
	xstrSql = xstrSql & left(apstrShimeStartDate,4) & "年" & mid(apstrShimeStartDate,6,2) & "月" & right(apstrShimeStartDate,2) & "日 ～ " 
	xstrSql = xstrSql & left(apstrShimeEndDate,4) & "年" & mid(apstrShimeEndDate,6,2) & "月" & right(apstrShimeEndDate,2) & "日' AS 対象日 "

	xstrSql = xstrSql & " FROM "
	xstrSql = xstrSql & "  (SELECT 年月日 AS 日付 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 BETWEEN '" & apstrShimeStartDate & "' AND '" & apstrShimeEndDate & "') TEMP_期間 "
	xstrSql = xstrSql & " CROSS JOIN "
	xstrSql = xstrSql & "  (SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称"
	xstrSql = xstrSql & "   FROM M_店舗 "

	xstrSql = xstrSql & "   INNER JOIN ( "
	xstrSql = xstrSql &                 cfGetSelectedTenpoSubQuery(apintScreenId, aplngKigyoCd, apstrUserID, 0, "", apstrselKigyoCd, apstrselTenpoCd)
	xstrSql = xstrSql & "              ) WK_店舗選択 "
	xstrSql = xstrSql & "   ON M_店舗.企業CD = WK_店舗選択.企業CD "
	xstrSql = xstrSql & "	AND M_店舗.店舗CD = WK_店舗選択.店舗CD"

	xstrSql = xstrSql & "   WHERE  EXISTS(SELECT A_日別売上F.店舗CD "
	xstrSql = xstrSql & "                   FROM "
		
	xstrSql = xstrSql & cfGetJissekiDataSubQuery("A_日別売上F",apstrShimeStartDate,apstrShimeEndDate,apintScreenId,aplngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)

	xstrSql = xstrSql & "				   WHERE A_日別売上F.企業CD = " & xKigyoCd
	xstrSql = xstrSql & "				     AND A_日別売上F.売上日 >= '" & apstrShimeStartDate & "' "
	xstrSql = xstrSql & "				     AND A_日別売上F.売上日 <= '" & apstrShimeEndDate & "' "
	xstrSql = xstrSql & "				     AND A_日別売上F.企業CD = M_店舗.企業CD "
	xstrSql = xstrSql & "				     AND A_日別売上F.店舗CD = M_店舗.店舗CD)) TEMP_店舗 "
	xstrSql = xstrSql & " LEFT JOIN "
	xstrSql = xstrSql & "  (SELECT A_日別売上F.企業CD"
	xstrSql = xstrSql & "         ,A_日別売上F.売上日"
	xstrSql = xstrSql & "         ,A_日別売上F.曜日区分"
	xstrSql = xstrSql & "         ,A_日別売上F.天候"

	select case apstrUriZeiKbn
	case "総売上(税抜)"
			xstrSql = xstrSql & " ,総売上  AS 純売上"	
	case "総売上(税込)"               
			xstrSql = xstrSql & " ,総売上 + 消費税 + 値割引税  AS 純売上"
	case "純売上(税抜)"
			xstrSql = xstrSql & " ,純売上  AS 純売上"
	case "純売上(税込)"
			xstrSql = xstrSql & " ,純売上 + 消費税  AS 純売上"
	end select

	xstrSql = xstrSql & "         ,A_日別売上F.組数"
	xstrSql = xstrSql & "         ,A_日別売上F.客数"
	xstrSql = xstrSql & "         ,B_WK日別実働時間F.実労働時間"
	xstrSql = xstrSql & "         ,M_店舗.店舗CD,M_店舗.店舗名称"
	xstrSql = xstrSql & "         ,M_店舗.坪数"
	xstrSql = xstrSql & "         ,M_店舗.席数"
	xstrSql = xstrSql & "   FROM "
		
	xstrSql = xstrSql & cfGetJissekiDataSubQuery("A_日別売上F",apstrShimeStartDate,apstrShimeEndDate,apintScreenId,aplngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)

	xstrSql = xstrSql & "   INNER JOIN M_店舗"
	xstrSql = xstrSql & "      ON A_日別売上F.企業CD = M_店舗.企業CD"
	xstrSql = xstrSql & "     AND A_日別売上F.店舗CD = M_店舗.店舗CD"
	xstrSql = xstrSql & "   LEFT JOIN "
	xstrSql = xstrSql & "     (SELECT VA_日別実働時間.企業CD"
	xstrSql = xstrSql & "            ,VA_日別実働時間.年月日"
	xstrSql = xstrSql & "            ,VA_日別実働時間.店舗CD"
	xstrSql = xstrSql & "            ,SUM(VA_日別実働時間.実労働時間) AS 実労働時間"
	xstrSql = xstrSql & "        FROM VA_日別実働時間"
	xstrSql = xstrSql & "       GROUP BY VA_日別実働時間.企業CD,VA_日別実働時間.年月日,VA_日別実働時間.店舗CD"
	xstrSql = xstrSql & "     )AS B_WK日別実働時間F"
	xstrSql = xstrSql & "     ON A_日別売上F.企業CD = B_WK日別実働時間F.企業CD"
	xstrSql = xstrSql & "    AND A_日別売上F.店舗CD = B_WK日別実働時間F.店舗CD"
	xstrSql = xstrSql & "    AND A_日別売上F.売上日 = B_WK日別実働時間F.年月日"

	xstrSql = xstrSql & "    INNER JOIN ( "
	xstrSql = xstrSql &      cfGetSelectedTenpoSubQuery(apintScreenId, aplngKigyoCd, apstrUserID, 0, "", apstrselKigyoCd, apstrselTenpoCd)
	xstrSql = xstrSql & "    ) WK_店舗選択 "
	xstrSql = xstrSql & "     ON A_日別売上F.企業CD = WK_店舗選択.企業CD "
	xstrSql = xstrSql & "    AND A_日別売上F.店舗CD = WK_店舗選択.店舗CD"

	xstrSql = xstrSql & "   WHERE A_日別売上F.企業CD = " & xKigyoCd
	xstrSql = xstrSql & "     AND A_日別売上F.売上日 >= '" & apstrShimeStartDate & "'"
	xstrSql = xstrSql & "     AND A_日別売上F.売上日 <= '" & apstrShimeEndDate & "'"
	xstrSql = xstrSql & "  ) TEMP_日別売上F "


	xstrSql = xstrSql & "  ON TEMP_店舗.企業CD = TEMP_日別売上F.企業CD"
	xstrSql = xstrSql & " AND TEMP_店舗.店舗CD = TEMP_日別売上F.店舗CD"
	xstrSql = xstrSql & " AND TEMP_期間.日付 = TEMP_日別売上F.売上日 "
	xstrSql = xstrSql & " ORDER BY TEMP_店舗.店舗CD,TEMP_期間.日付"

	'Sql実行
	objConn.execute xstrSql,xCnt

	'エラー
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsWork(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error",apstrPrcID)
		exit Function
	end if	
	
	afInsWork = true
	
end function
%>

<%
Function afSumDataInsert()
'************************************************************************
'*  関数名　　: Function afSumDataInsert()
'*  版数　　　: 001
'*  機能概要　: 累計・比率・総合計データ作成処理
'*  引数　　　: xKigyoCd　企業ｺｰﾄﾞ
'*  　　　　　: xTenpoCd　店舗ｺｰﾄﾞ
'*  戻り値　　: True:成功
'*  　　　　　: False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
'************************************************************************
	Dim xstrSql
	Dim xintCnt

On Error Resume Next
	
	afSumDataInsert = False
	
	'累計データを登録
	xstrSql = xstrSql & "UPDATE  "
	xstrSql = xstrSql & "   SVA_店舗稼動状況表  "
	xstrSql = xstrSql & "SET  "
	xstrSql = xstrSql & "   純売上累計     = 計.純売上累計, "
	xstrSql = xstrSql & "   組数累計       = 計.組数累計, "
	xstrSql = xstrSql & "   組単価累計     = ROUND(計.組単価累計,0), "
	xstrSql = xstrSql & "   客数累計       = 計.客数累計, "
	xstrSql = xstrSql & "   客単価累計     = ROUND(計.客単価累計,0), "
	xstrSql = xstrSql & "   実労働時間累計 = 計.実労働時間累計,  "
	xstrSql = xstrSql & "   回転率累計     = ROUND(計.回転率累計,2), "
	xstrSql = xstrSql & "   席単価累計     = ROUND(計.席単価累計,0), "
	xstrSql = xstrSql & "   坪単価累計     = ROUND(計.坪単価累計,0), "
	xstrSql = xstrSql & "   人時売上高累計 = 計.人時売上高累計, "
	xstrSql = xstrSql & "   人時接客数累計 = 計.人時接客数累計 "
	
	xstrSql = xstrSql & "FROM ( "
	xstrSql = xstrSql & "SELECT SVA_店舗稼動状況表.企業CD, "
	xstrSql = xstrSql & "SVA_店舗稼動状況表.店舗CD, "
	xstrSql = xstrSql & "SVA_店舗稼動状況表.売上日, "
	'純売上累計
	xstrSql = xstrSql & "SUM(CASE WHEN WK.純売上 IS NULL THEN 0 ELSE WK.純売上 END) 純売上累計, "
	'組数累計
	xstrSql = xstrSql & "SUM(CASE WHEN WK.組数 IS NULL THEN 0 ELSE WK.組数 END) 組数累計, "
	'組単価累計
	xstrSql = xstrSql & "(CASE WHEN SUM(CASE WHEN WK.組数 IS NULL THEN 0 ELSE WK.組数 END) = 0 THEN 0 ELSE ROUND((SUM(CASE WHEN WK.純売上 IS NULL THEN 0 ELSE WK.純売上 END) / SUM(CASE WHEN WK.組数 IS NULL THEN 0 ELSE WK.組数 END)) ,0) END) 組単価累計, "
	'客数累計
	xstrSql = xstrSql & "SUM(CASE WHEN WK.客数 IS NULL THEN 0 ELSE WK.客数 END) 客数累計, "
	'客単価累計
	xstrSql = xstrSql & "(CASE WHEN SUM(CASE WHEN WK.客数 IS NULL THEN 0 ELSE WK.客数 END) = 0 THEN 0 ELSE ROUND((SUM(CASE WHEN WK.純売上 IS NULL THEN 0 ELSE WK.純売上 END) / SUM(CASE WHEN WK.客数 IS NULL THEN 0 ELSE WK.客数 END)) ,0) END) 客単価累計, "
	'実労働時間累計
	xstrSql = xstrSql & "SUM(CASE WHEN WK.実労働時間 IS NULL THEN 0 ELSE ROUND(WK.実労働時間,2) END) 実労働時間累計, "
	'回転率累計
	xstrSql = xstrSql & "(CASE WHEN SUM((CASE WHEN WK.純売上=0 THEN 0 ELSE 席数 END)) = 0 THEN 0 ELSE SUM(CASE WHEN WK.客数 IS NULL THEN 0 ELSE WK.客数 END) / SUM((CASE WHEN WK.純売上=0 THEN 0 ELSE 席数 END)) END) 回転率累計,  "
	'席単価累計
	xstrSql = xstrSql & "(CASE WHEN SUM((CASE WHEN WK.純売上=0 THEN 0 ELSE 席数 END)) = 0 THEN 0 ELSE SUM(CASE WHEN WK.純売上 IS NULL THEN 0 ELSE WK.純売上 END) / SUM((CASE WHEN WK.純売上=0 THEN 0 ELSE 席数 END)) END) 席単価累計,  "
	'坪単価累計
	xstrSql = xstrSql & "(CASE WHEN SUM((CASE WHEN WK.純売上=0 THEN 0 ELSE 坪数 END)) = 0 THEN 0 ELSE SUM(CASE WHEN WK.純売上 IS NULL THEN 0 ELSE WK.純売上 END) / SUM((CASE WHEN WK.純売上=0 THEN 0 ELSE 坪数 END)) END) 坪単価累計,  "	
	'人時売上高累計
	xstrSql = xstrSql & "(CASE WHEN SUM(CASE WHEN WK.実労働時間 IS NULL THEN 0 ELSE WK.実労働時間 END)  = 0 THEN 0 ELSE ROUND(SUM(CASE WHEN WK.純売上 IS NULL THEN 0 ELSE WK.純売上 END) / SUM(CASE WHEN WK.実労働時間 IS NULL THEN 0 ELSE WK.実労働時間 END) ,0) END) 人時売上高累計, "
	'人時接客数累計
	xstrSql = xstrSql & "(CASE WHEN SUM(CASE WHEN WK.実労働時間 IS NULL THEN 0 ELSE WK.実労働時間 END) = 0 THEN 0 ELSE ROUND(SUM(CASE WHEN WK.客数 IS NULL THEN 0 ELSE WK.客数 END) / SUM(CASE WHEN WK.実労働時間 IS NULL THEN 0 ELSE WK.実労働時間 END),3) END) 人時接客数累計 "
	
	xstrSql = xstrSql & "FROM SVA_店舗稼動状況表 "
	xstrSql = xstrSql & "INNER JOIN SVA_店舗稼動状況表 WK "
	xstrSql = xstrSql & "ON SVA_店舗稼動状況表.企業CD = WK.企業CD "
	xstrSql = xstrSql & "AND SVA_店舗稼動状況表.店舗CD = WK.店舗CD "
	xstrSql = xstrSql & "AND SVA_店舗稼動状況表.売上日 >= WK.売上日 "
	xstrSql = xstrSql & "AND SVA_店舗稼動状況表.SESSIONID = WK.SESSIONID "
	xstrSql = xstrSql & "AND SVA_店舗稼動状況表.作成日時 = WK.作成日時 "
	xstrSql = xstrSql & "LEFT JOIN M_店舗 "
	xstrSql = xstrSql & "ON WK.企業CD = M_店舗.企業CD "
	xstrSql = xstrSql & "AND WK.店舗CD = M_店舗.店舗CD "
	xstrSql = xstrSql & "WHERE SVA_店舗稼動状況表.SESSIONID='" & apstrSessionID & "' "
	xstrSql = xstrSql & "AND SVA_店舗稼動状況表.作成日時 ='" & apstrDateTime & "' "
	xstrSql = xstrSql & "GROUP BY SVA_店舗稼動状況表.企業CD, "
	xstrSql = xstrSql & "SVA_店舗稼動状況表.店舗CD, "
	xstrSql = xstrSql & "SVA_店舗稼動状況表.売上日)計 "
	xstrSql = xstrSql & "WHERE SVA_店舗稼動状況表.SESSIONID='" & apstrSessionID & "' "
	xstrSql = xstrSql & "AND SVA_店舗稼動状況表.作成日時 ='" & apstrDateTime & "' "
	xstrSql = xstrSql & "AND SVA_店舗稼動状況表.企業CD = 計.企業CD "
	xstrSql = xstrSql & "AND SVA_店舗稼動状況表.店舗CD = 計.店舗CD "
	xstrSql = xstrSql & "AND SVA_店舗稼動状況表.売上日 = 計.売上日 "
	
	'Sql実行
	objConn.execute xstrSql,xintCnt
	'エラー
	if err<>0 then
		call csOutputLogTxt(err.number, "afSumDataInsert(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error",apstrPrcID)
		exit Function
	end if	

	'正常終了
	afSumDataInsert = True

end function
%>

<%
Function afInsertGokei()
'************************************************************************
'*  関数名　　: Function afInsertGokei() 
'*  版数　　　: 001
'*  機能概要　: 総合計作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功
'*  　　　　　: False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
'************************************************************************
	Dim xstrSql
	Dim xintCnt

On Error Resume Next
	
	afInsertGokei = false

	xstrSql = "INSERT INTO SVA_店舗稼動状況表 "
	xstrSql = xstrSql & "( "
	xstrSql = xstrSql & "SESSIONID,作成日時,企業CD,企業CDL,企業名称L,"
	xstrSql = xstrSql & " 店舗CD,店舗名称,企業名称R,売上日,表示日付,曜日,天候, "
	xstrSql = xstrSql & " 純売上,組数,組単価,客数,客単価,回転率,席単価,坪単価, "
	xstrSql = xstrSql & " 実労働時間,人時売上高,人時接客数,純売上累計,組数累計,組単価累計, "
	xstrSql = xstrSql & " 客数累計,客単価累計, 回転率累計,席単価累計,坪単価累計, "
	xstrSql = xstrSql & " 実労働時間累計,人時売上高累計,人時接客数累計,対象日 "
	xstrSql = xstrSql & ") "
		
	xstrSql = xstrSql & "SELECT TEMP_店舗稼動状況表.SESSIONID, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.作成日時, "
	xstrSql = xstrSql & "999999999 AS 企業CD, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.企業CDL, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.企業名称L, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.店舗CD, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.店舗名称, "
	xstrSql = xstrSql & "Null, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.売上日, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.表示日付, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.曜日, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.天候, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.純売上, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.組数, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.組単価, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.客数, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.客単価, "
	xstrSql = xstrSql & "ROUND(TEMP_店舗稼動状況表.回転率,2) 回転率, "
	xstrSql = xstrSql & "ROUND(TEMP_店舗稼動状況表.席単価,0) 席単価, "
	xstrSql = xstrSql & "ROUND(TEMP_店舗稼動状況表.坪単価,0) 坪単価, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.実労働時間, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.人時売上高, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.人時接客数, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.純売上累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.組数累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.組単価累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.客数累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.客単価累計, "
	xstrSql = xstrSql & "(CASE WHEN SUM(CASE WHEN WK.純売上 = 0 THEN 0 ELSE 席数 END) = 0 THEN 0 ELSE ROUND(TEMP_店舗稼動状況表.客数累計 / SUM(CASE WHEN WK.純売上 = 0 THEN 0 ELSE 席数 END),2) END) 回転率累計, "
	xstrSql = xstrSql & "(CASE WHEN SUM(CASE WHEN WK.純売上 = 0 THEN 0 ELSE 席数 END) = 0 THEN 0 ELSE ROUND(TEMP_店舗稼動状況表.純売上累計 / SUM(CASE WHEN WK.純売上 = 0 THEN 0 ELSE 席数 END),0) END) 席単価累計, "
	xstrSql = xstrSql & "(CASE WHEN SUM(CASE WHEN WK.純売上 = 0 THEN 0 ELSE 坪数 END) = 0 THEN 0 ELSE ROUND(TEMP_店舗稼動状況表.純売上累計 / SUM(CASE WHEN WK.純売上 = 0 THEN 0 ELSE 坪数 END),0) END) 坪単価累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.実労働時間累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.人時売上高累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.人時接客数累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.対象日 "
	xstrSql = xstrSql & "FROM ( "
		
	xstrSql = xstrSql & "SELECT "
	xstrSql = xstrSql & "'" & apstrSessionID & "' SESSIONID, "
	xstrSql = xstrSql & "'" & apstrDateTime & "' 作成日時, "
	xstrSql = xstrSql & "99999999 AS 企業CD, "
		
	xstrSql = xstrSql & "企業CDL,企業名称L,9999 AS 店舗CD,'総 合 計' AS 店舗名称, "
	xstrSql = xstrSql & "売上日,表示日付,曜日,'' 天候, "	
	xstrSql = xstrSql & "SUM(純売上) AS 純売上,SUM(組数) AS 組数, "
	xstrSql = xstrSql & "(CASE WHEN SUM(組数)=0 THEN 0 ELSE SUM(純売上)/SUM(組数) END) AS 組単価,SUM(客数) AS 客数, "
	xstrSql = xstrSql & "(CASE WHEN SUM(CASE WHEN 純売上 = 0 THEN 0 ELSE 客数 END)=0 THEN 0 ELSE SUM(純売上)/SUM(CASE WHEN 純売上 = 0 THEN 0 ELSE 客数 END) END) AS 客単価,(CASE WHEN SUM(CASE WHEN 客数 = 0 THEN 0 ELSE 席数 END)=0 THEN 0 ELSE SUM(客数)/SUM(CASE WHEN 客数 = 0 THEN 0 ELSE 席数 END) END) AS 回転率, "
	xstrSql = xstrSql & "(CASE WHEN SUM(CASE WHEN 純売上 = 0 THEN 0 ELSE 席数 END) = 0 THEN 0 ELSE SUM(純売上) / SUM(CASE WHEN 純売上 = 0 THEN 0 ELSE 席数 END) END) AS 席単価, "
	xstrSql = xstrSql & "(CASE WHEN SUM(CASE WHEN 純売上 = 0 THEN 0 ELSE 坪数 END) = 0 THEN 0 ELSE SUM(純売上) / SUM(CASE WHEN 純売上 = 0 THEN 0 ELSE 坪数 END) END) AS 坪単価, "
	xstrSql = xstrSql & "SUM(実労働時間) AS 実労働時間, "
	xstrSql = xstrSql & "(CASE WHEN SUM(実労働時間) = 0 THEN 0 ELSE SUM(純売上)/SUM(実労働時間) END) AS 人時売上高, "
	xstrSql = xstrSql & "(CASE WHEN SUM(実労働時間) = 0 THEN 0 ELSE SUM(客数)/SUM(実労働時間) END) AS 人時接客数, "
	xstrSql = xstrSql & "SUM(純売上累計) AS 純売上累計, "
	xstrSql = xstrSql & "SUM(組数累計) AS 組数累計, "
	xstrSql = xstrSql & "(CASE WHEN SUM(組数累計) = 0 THEN 0 ELSE SUM(純売上累計) / SUM(組数累計) END) AS 組単価累計, "
	xstrSql = xstrSql & "SUM(客数累計) AS 客数累計, "
	xstrSql = xstrSql & "(CASE WHEN SUM(客数累計) = 0 THEN 0 ELSE SUM(純売上累計) / SUM(客数累計) END) AS 客単価累計, "
	xstrSql = xstrSql & "SUM(実労働時間累計) AS 実労働時間累計, "
	xstrSql = xstrSql & "(CASE WHEN SUM(実労働時間累計) = 0 THEN 0 ELSE SUM(純売上累計) / SUM(実労働時間累計) END) AS 人時売上高累計, "
	xstrSql = xstrSql & "(CASE WHEN SUM(実労働時間累計) = 0 THEN 0 ELSE ROUND(SUM(客数累計) / SUM(実労働時間累計),3) END) AS 人時接客数累計, "

	xstrSql = xstrSql & "対象日 "
		
	xstrSql = xstrSql & "FROM SVA_店舗稼動状況表 "
	xstrSql = xstrSql & "LEFT JOIN M_店舗 "
	xstrSql = xstrSql & "ON SVA_店舗稼動状況表.企業CD = M_店舗.企業CD "
	xstrSql = xstrSql & "AND SVA_店舗稼動状況表.店舗CD = M_店舗.店舗CD "
	xstrSql = xstrSql & "WHERE SESSIONID = '" & apstrSessionID & "' "
	xstrSql = xstrSql & "AND 作成日時 = '" & apstrDateTime & "' "
	xstrSql = xstrSql & "GROUP BY "
	xstrSql = xstrSql &          "売上日,表示日付,曜日,対象日,企業CDL,企業名称L " 
		
	xstrSql = xstrSql & ") TEMP_店舗稼動状況表 "
	xstrSql = xstrSql & "INNER JOIN SVA_店舗稼動状況表 WK  "
	xstrSql = xstrSql & "ON    TEMP_店舗稼動状況表.売上日 >= WK.売上日 AND  "
	xstrSql = xstrSql & "      TEMP_店舗稼動状況表.SESSIONID = WK.SESSIONID AND  "
	xstrSql = xstrSql & "      TEMP_店舗稼動状況表.作成日時 = WK.作成日時  "
	xstrSql = xstrSql & "LEFT JOIN M_店舗 ON WK.企業CD = M_店舗.企業CD AND  "
	xstrSql = xstrSql & "      WK.店舗CD = M_店舗.店舗CD  "
	xstrSql = xstrSql & "GROUP BY  "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.SESSIONID, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.作成日時, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.企業CDL, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.企業名称L, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.店舗CD, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.店舗名称, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.売上日, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.表示日付, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.曜日, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.天候, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.純売上, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.組数, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.組単価, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.客数, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.客単価, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.回転率, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.席単価, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.坪単価, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.実労働時間, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.人時売上高, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.人時接客数, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.純売上累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.組数累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.組単価累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.客数累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.客単価累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.実労働時間累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.人時売上高累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.人時接客数累計, "
	xstrSql = xstrSql & "TEMP_店舗稼動状況表.対象日 "
	
	'Sql実行
	objConn.execute xstrSql,xintCnt
	'エラー
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsertGokei(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error",apstrPrcID)
		exit Function
	end if	

	afInsertGokei = true

end function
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
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
'************************************************************************
	Dim xstrSql
	Dim xCnt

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
	xstrSql = xstrSql & "UPDATE SVA_店舗稼動状況表 set "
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
	xstrSql = xstrSql & " from SVA_店舗稼動状況表 WK_TBL "
	xstrSql = xstrSql & xstrJoinSql
	xstrSql = xstrSql & ") WK_TBL"

	xstrSql = xstrSql & " WHERE WK_TBL.SESSIONID=SVA_店舗稼動状況表.SESSIONID"
	xstrSql = xstrSql & "   and WK_TBL.作成日時= SVA_店舗稼動状況表.作成日時"
	xstrSql = xstrSql & "   and WK_TBL.企業CD=SVA_店舗稼動状況表.企業CD"
	xstrSql = xstrSql & "   and WK_TBL.店舗CD=SVA_店舗稼動状況表.店舗CD"
	xstrSql = xstrSql & "   and SVA_店舗稼動状況表.SESSIONID = '" & apstrSessionID & "'"
	xstrSql = xstrSql & "   and SVA_店舗稼動状況表.作成日時  = '" & apstrDateTime & "'"

	'Sql実行
	objConn.execute xstrSql,xCnt
	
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
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  版数　　　: 001
'*  機能概要　: 店舗セレクトボックス内容を取得する
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
'************************************************************************
	Dim xstrSql
	Dim xResult
	
	afGetTenpoData = false

	'SQL作成
	xstrSql = "SELECT 店舗CD"
	xstrSql = xstrSql & ",CASE WHEN REPLACE(店舗名称,' ','') = '総合計' THEN '★総合計★' ELSE 店舗名称 END AS 店舗名称"
	xstrSql = xstrSql & ",企業CD "
	xstrSql = xstrSql & "     , CASE WHEN 企業CD=" & aplngKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD "
	xstrSql = xstrSql & " FROM SVA_店舗稼動状況表 "
	xstrSql = xstrSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xstrSql = xstrSql & "   AND 作成日時 = '" & apstrDateTime & "'"
	'------------------------------------------------------
	'	出力内容
	'------------------------------------------------------
	select case apstrOutputContent
	case "0"
		'店舗明細
		xstrSql = xstrSql & " AND 企業CD <> 999999999 "  	
	case "1"
		'総合計
		xstrSql = xstrSql & " AND 企業CD = 999999999 "
	case "2"
		if apstrOutputContent = "2" and (apintblnDiffKessan = true Or apintblnDiffKessan = "True") then
			'店舗明細+総合計
			xstrSql = xstrSql & " UNION "
			xstrSql = xstrSql & " SELECT 9999 AS 店舗CD , '★総合計★' AS 店舗名称, 999999999 AS 企業CD "
			xstrSql = xstrSql & " , 999999999 as SORT企業CD "
			xstrSql = xstrSql & " FROM SVA_店舗稼動状況表 "
		end if
	end select

	xstrSql = xstrSql & " group by 企業CD,店舗CD, 店舗名称"
	xstrSql = xstrSql & " ORDER BY"
	xstrSql = xstrSql & "       SORT企業CD"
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
		if cstr(apstrSelKigyoCd_Meisai) = "999999999"  then
			'「選択なし」以外
			if apstrselKigyoCd <> "0" And (apstrOutputContent = "2" Or apstrOutputContent = "1") and apintblnDiffKessan <> true then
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
Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetKigyoNm() 
'*  版数　　　: 001
'*  機能概要　: 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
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
		Call asEditError(SQL_NG, 1)
		Call csOutputLogTxt(Err.Number, "afGetKigyoNm(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		exit function
	case SQL_DATA_NONE
		Call asEditError(SQL_DATA_NONE, 1)
		exit function
	end select
	
	apstrDispKigyoNm = xData(0,0)
	
	afGetKigyoNm = true
End Function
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
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
'************************************************************************
	Dim xCnt
	Dim xExecuteFlg
	Dim xIdx

	if (apintDispMode = P_CON_MEISAI_DISP) And (apintTenpoKbn = 1) then
		'リストの中身をチェックし、店舗のデータが存在しない場合は、店舗コードと企業コードを条件にしない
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
	apstrSQL = "SELECT * "
	apstrSQL = apstrSQL & ",RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー "
	apstrSQL = apstrSQL & ",CASE WHEN 企業CD=" & aplngKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD "
	apstrSQL = apstrSQL & " FROM SVA_店舗稼動状況表 "
	apstrSQL = apstrSQL & "WHERE SESSIONID = '" &apstrSessionID & "' "
	apstrSQL = apstrSQL & "AND 作成日時 = '" & apstrDateTime & "' "
	apstrSQL = apstrSQL & "AND 売上日 <= '" & left(apstrDateTime,10) & "' "


	'------------------------------------------------------
	'	出力内容
	'------------------------------------------------------
		select case apstrOutputContent
		case "0"
			'店舗明細
			apstrSql = apstrSql & " AND 企業CD <> 999999999 "  	
			if xExecuteFlg = true then	
				if apstrSelTenpoCd_Meisai <> "" and _
				   apstrSelKigyoCd_Meisai <> "" then
					apstrSql = apstrSql & " AND 店舗CD = " & apstrSelTenpoCd_Meisai
					apstrSql = apstrSql & " AND 企業CD = " & apstrSelKigyoCd_Meisai
				end if
			end if
		case "1"
			'総合計
			apstrSql = apstrSql & " AND 企業CD = 999999999 "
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
	apstrSql = apstrSql & " order by SORT企業CD, 店舗CD, 売上日 "
	select case cfMkArraySearchData(apstrSql, xCnt, aparrMeisaiData, False)
		case SQL_SUCCESS
			afMakeDataSql = SQL_SUCCESS
		case SQL_DATA_NONE
			'出力内容が"総合計"で、企業の決算日が異なる場合、明細を出力しない
			if apstrOutputContent = "2" and (apintblnDiffKessan = true Or apintblnDiffKessan = "True") And Cstr(apstrSelKigyoCd_Meisai)  = "999999999" then
				afMakeDataSql = SQL_SUCCESS
				exit Function
			Else		
			call asEditError(SQL_DATA_NONE, 1)
				afMakeDataSql = SQL_DATA_NONE
				exit function
			End If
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
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar220.xml"
	
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接入力
	xobjSvf.AddItemAssign "表示金額",Request("Uriage")
	
	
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
			SubPdfWin = window.open('../tar220/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)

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
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
'************************************************************************
	Dim xstrBackBtn
	Dim xstrNextBtn
	Dim xstrBtnTable
	Dim xintSelectIdx
	Dim xIdx
	Dim xstrBGColor
	Dim xstrTenki				'天気(編集用)
	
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

<div id="divMeisai_jouken" style="width:620px;">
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
<% '店舗ログイン時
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
<%
		If Cstr(apstrSelKigyoCd_Meisai) <> "999999999" Or (Cstr(apstrSelKigyoCd_Meisai) = "999999999" And (apintblnDiffKessan = False Or apintblnDiffKessan = "False")) Then
%>
		      <td>
		        <img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnOutPDF" alt="選択店舗PDF出力"
		           onclick="asjOutPDFOnClick();" />
		      </td>
<%
		End If
%>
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

<%
If apstrOutputContent = "2" and apintblnDiffKessan = "True" And Cstr(apstrSelKigyoCd_Meisai) = "999999999" Then
%>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="40%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red" ><strong><%=MSG_ERR018%><strong></font>
	</td></tr>
	</table>

<%
Else
%>
</div>

<!-- 明細部 -->
	<br>
	<div id="divMeisaiTable">
	<table class="tbl_radius tbl_shadow tbl_center" style="width:2000px;">
	  <colgroup>
	    <col width="80px" />
	    <col width="50px" />
	    <col width="50px" />
	    <col width="120px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="150px" />
	    <col width="150px" />
	    <col width="120px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="100px" />
	    <col width="150px" />
	    <col width="150px" />
	  </colgroup>

	  <tr>
	    <td class="cell_header cell_center" rowspan="2">日付</td>
	    <td class="cell_header cell_center" rowspan="2">曜</td>
	    <td class="cell_header cell_center" rowspan="2">天</td>
	    <td class="cell_header cell_center" colspan="11">日計</td>
	    <td class="cell_header cell_center" colspan="11">累計</td>
	  </tr>
	  <tr>
	  	<td class="cell_header cell_center">売上高</td>
	    <td class="cell_header cell_center">組数</td>
	    <td class="cell_header cell_center">組単価</td>
	    <td class="cell_header cell_center">客数</td>
	    <td class="cell_header cell_center">客単価</td>
	    <td class="cell_header cell_center">回転率</td>
	    <td class="cell_header cell_center">席単価</td>
	    <td class="cell_header cell_center">坪単価</td>
	    <td class="cell_header cell_center">労働Ｈ</td>
	    <td class="cell_header cell_center">人時売上高</td>
	    <td class="cell_header cell_center">人時接客数</td>
	  	<td class="cell_header cell_center">売上高</td>
	    <td class="cell_header cell_center">組数</td>
	    <td class="cell_header cell_center">組単価</td>
	    <td class="cell_header cell_center">客数</td>
	    <td class="cell_header cell_center">客単価</td>
	    <td class="cell_header cell_center">回転率</td>
	    <td class="cell_header cell_center">席単価</td>
	    <td class="cell_header cell_center">坪単価</td>
	    <td class="cell_header cell_center">労働Ｈ</td>
	    <td class="cell_header cell_center">人時売上高</td>
	    <td class="cell_header cell_center">人時接客数</td>
	  </tr>
<%

	for xIdx = 0 to ubound(aparrMeisaiData,2)
		xstrBGColor = P_CON_DISP_YELLOW
		if xIdx mod 2 = 0 then
			'偶数行は背景色を変更
			xstrBGColor = P_CON_DISP_WHITE
		end if
		
		'天気の編集(0:未入力 1:晴 2:曇 3:雨 4:雪 5以上:他)
		xstrTenki = ""
		select case aparrMeisaiData(COL_TENKI,xIdx)
		case "0",""
			'未入力
			xstrTenki = ""
		case "1"
			'晴
			xstrTenki = "晴"
		case "2"
			'曇
			xstrTenki = "曇"
		case "3"
			'雨
			xstrTenki = "雨"
		case "4"
			'雪
			xstrTenki = "雪"
		case else
			'他
			if isnull(aparrMeisaiData(COL_TENKI,xIdx)) then
				xstrTenki = ""
			else
				xstrTenki = "他"
			end if
		end select

%>
	  <tr>
	  	<td class="<%=xstrBGColor%> cell_center">
<%
		If cfCheckUseFunction_t("tar01" & Right(SESSION("PROCID"),1) ,False) Then
%>
	  	  <a href="#" alt="" onsubmit="return false;" onclick="asjMoveUriageNippo('<%=aparrMeisaiData(COL_HIDUKE,xIdx)%>');">
	  	    <%=aparrMeisaiData(COL_DISP_HIDUKE,xIdx)%>
	  	  </a>
<%
		Else
%>
			<%=aparrMeisaiData(COL_DISP_HIDUKE,xIdx)%>
<%
		End If
%>
	  	</td>
	  	<td class="<%=xstrBGColor%> cell_center"><%=aparrMeisaiData(COL_YOBI,xIdx)%></td>
	  	<td class="<%=xstrBGColor%> cell_center"><%=xstrTenki%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_N_URIAGE,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_N_KUMISU,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_N_KUMITANKA,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_N_KYAKUSU,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_N_KYAKUTANKA,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(aparrMeisaiData(COL_N_KAITENRITU,xIdx),2 ,-1 ,0 ,-1)%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_N_SEKITANKA,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_N_TUBOTANKA,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(aparrMeisaiData(COL_N_ROUDOH,xIdx),2 ,-1 ,0 ,-1)%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_N_JINURIAGE,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(aparrMeisaiData(COL_N_JINSEKKYAKU,xIdx),3 ,-1 ,0 ,-1) %></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_R_URIAGE,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_R_KUMISU,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_R_KUMITANKA,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_R_KYAKUSU,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_R_KYAKUTANKA,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(aparrMeisaiData(COL_R_KAITENRITU,xIdx),2 ,-1 ,0 ,-1)%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_R_SEKITANKA,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_R_TUBOTANKA,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(aparrMeisaiData(COL_R_ROUDOH,xIdx),2 ,-1 ,0 ,-1)%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=cfChgKingaku(aparrMeisaiData(COL_R_JINURIAGE,xIdx))%></td>
	  	<td class="<%=xstrBGColor%> cell_right"><%=FormatNumber(aparrMeisaiData(COL_R_JINSEKKYAKU,xIdx),3 ,-1 ,0 ,-1) %></td>
	  </tr>
<%

	next

%>
	</table>
	</div>
<%End If%>	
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
	<%
		'総合計の場合は移送用にコードを変換
		If Cstr(apstrSelKigyoCd_Meisai) = "999999999" Then
			apstrSelKigyoCd_Meisai = 99999999
			apstrSelTenpoCd_Meisai = 99999
		End If
	%>
	frmKensaku.hidSelMeisaiKigyoCd.value = '<%=apstrSelKigyoCd_Meisai%>';
	frmKensaku.hidSelMeisaiTenpoCd.value = '<%=apstrSelTenpoCd_Meisai%>';
	frmKensaku.hidSelMeisaiDiffKessan.value = '<%=apintblnDiffKessan%>';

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
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
'************************************************************************	
Dim xIdx
Dim xstrSelectBoxValue		'ｾﾚｸﾄﾎﾞｯｸｽの値(店舗CD,企業CDのｶﾝﾏ区切り)
Dim xKigyoTitle
Dim xstrReportDate

	'個別JavaScript読み込み
	Call asCreateJavascript_crw

	If Cstr(apstrSelKigyoCd_Meisai) <> "999999999" Or (Cstr(apstrSelKigyoCd_Meisai) = "999999999" And (apintblnDiffKessan = False Or apintblnDiffKessan = "False")) Then
		xstrReportDate = aparrMeisaiData(COL_TAISYOBI,0)
	End If

%>
<!-- 検索条件表示部 -->
	<div class="divKensakuFrame">
		<table>
		  <colgroup>
		    <col width="60px">
		    <col width="380px">
		    <col />
		  </colgroup>
		  <tr>
		    <td>対象日</td>
		    <td>：&nbsp;&nbsp;<%=xstrReportDate%></td>
		    <td>表示条件</td>
		    <td>：&nbsp;&nbsp;<%=apstrUriZeiKbn%></td>
		  </tr>

<% '合計時は表示しない
'	If CStr(apstrSelKigyoCd_Meisai) <> "999999999" then
		'ジー、ザーでログインした場合、企業名を表示する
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
'	End If
%>
		  
<% '店舗ログイン時は表示しない
	if Cint(apintTenpoKbn) = 1 Then%>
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
