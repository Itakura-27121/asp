<!-- meisai.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->

<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="meisai_workupdate.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->
<%
 Response.Buffer = TRUE
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細表示
'*  備考        :
'*  更新履歴    : Rev 12.11.7 新規作成 by 井上
'*              : Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'************************************************************************

'************************************************************************
' ■変数宣言 
'************************************************************************
Dim apstrSessionID              'SESSIONID
Dim aplngKigyoCd				'企業CD
Dim apintTenpoKbn				'店舗区分(1:本部/0:店舗)
Dim apintFcKbn					'FC区分
Dim apstrSearchTime				'検索実行ﾎﾞﾀﾝ押下時のシステム日付

'■検索条件
Dim apintHyojiKensu			'--- 表示件数（5/10/15/20/25）
Dim apintSetteiTani			'--- 設定単位（1:企業、2:業態、3:店舗）
Dim apstrSelGyotai          '--- 業態選択
Dim apintSelTenpo			'--- 店舗選択（表示順）
Dim apintSelTenpoCD			'--- 店舗選択（店舗CD）
Dim apstrSelHacchuBunrui	'--- 発注分類（"H" OR "G" ＋ 店舗CD OR 業態CD ＋発注分類CD）
Dim apstrSelShiire			'--- 仕入先選択
Dim apstrSelDaiBunrui		'--- 大分類選択
Dim apstrSelChuBunrui		'--- 中分類選択
Dim apstrSyokuzaiCd_From	'--- 食材ｺｰﾄﾞ（From）
Dim apstrSyokuzaiCd_To		'--- 食材ｺｰﾄﾞ（To）
Dim apintSyokuzaiCodeType   '--- 食材ｺｰﾄﾞ指定方法
Dim apstrSyokuzaiName		'--- 食材名称
Dim apintSettei             '--- 設定（1:設定済、2:未設定、3:全件）

'■画面明細出力用
Dim apstrMeisaiData()		'--- 明細表示用ﾃﾞｰﾀ
Dim apintMeisaiDataCnt		'--- 明細ﾃﾞｰﾀ件数
Dim apintPageIndex			'--- 明細表示ﾍﾟｰｼﾞIndex
Dim apintP_Start_DataIdx	'--- 明細表示先頭ﾃﾞｰﾀIndex
Dim apintP_End_DataIdx		'--- 明細表示末尾ﾃﾞｰﾀIndex
Dim apintSearchTable        '--- 検索対象テーブル判定
Dim apintMeisaiRowIdx       '--- 明細表示行数

'■検索条件表示項目名
Dim apstrSelGyotaiNm
Dim apstrSelTenpoNm
Dim apstrSelHacchuBunruiNm
Dim apstrSelShiireNm
Dim apstrSelDaiBunruiNm
Dim apstrSelChuBunruiNm

'■ワークテーブル更新用
Dim apintUpdateDataCnt
Dim apstrUpdateData()

'■複写登録用
Dim apintPhase
Dim apintCopySakiSetteiTani
Dim apintCopySakiCd

Dim apintErrorCd

'************************************************************************
' ■定数定義 
'************************************************************************
'--- 設定単位
Const P_CON_SETTEITANI_1 = "企業"
Const P_CON_SETTEITANI_2 = "業態"
Const P_CON_SETTEITANI_3 = "店舗"

'--- 設定
Const P_CON_SETTEI_1     = "設定済"
Const P_CON_SETTEI_2     = "未設定"
Const P_CON_SETTEI_3     = "全件"


	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	Call asMain()
	
	'----------------------------------------------
	'　ﾃﾞｰﾀﾍﾞｰｽ接続解除
	'----------------------------------------------
	Call cfCloseDatabase()


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成 by 井上
'*  　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
Dim objBASP
Dim xIdx
Dim xStr
Dim xArray

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	'----------------------------------------------
	'　セッション値の取得
	'----------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	apstrSessionID      = Session.SessionID				                       'SESSIONID
	aplngKigyoCd        = Trim(CStr(Session("wk_ComCD")))                      '企業CD
	apintFcKbn          = CInt(Right(Trim(CStr(SESSION("PROCID"))), 1))        'FC区分
	apintTenpoKbn       = 9									                   '店舗区分
	
	'----------------------------------------------
	'　引継ぎ項目値の取得
	'----------------------------------------------	
	apintSearchTable        = CInt(Request("hidSearchTable"))
	If apintSearchTable = 1 Then
		apstrSearchTime     = cfSetDatetime()				'システム日付
	Else
		apstrSearchTime     = Trim(CStr(Request("hidSearchTime")))
	End If
	apintPageIndex          = CInt(Trim(CStr(Request("hidPageIndex"))))
	
	apintHyojiKensu         = CInt(Trim(CStr(Request("hidHyojiKensu"))))
	apintSetteiTani         = CInt(Trim(CStr(Request("hidSetteiTani"))))
	apstrSelGyotai          = Trim(CStr(Request("hidSelGyotai")))
	apintSelTenpo           = CInt(Trim(CStr(Request("hidSelTenpo"))))
	apstrSelHacchuBunrui    = Trim(CStr(Request("hidSelHacchuBunrui")))
	apstrSelShiire          = Trim(CStr(Request("hidSelShiire")))
	apstrSelDaiBunrui       = Trim(CStr(Request("hidSelDaiBunrui")))
	apstrSelChuBunrui       = Trim(CStr(Request("hidSelChuBunrui")))
	apstrSyokuzaiCd_From    = Trim(CStr(Request("hidSyokuzaiCd_From")))
	apstrSyokuzaiCd_To      = Trim(CStr(Request("hidSyokuzaiCd_To")))
	apintSyokuzaiCodeType   = CInt(Trim(CStr(Request("hidSyokuzaiCodeType"))))
	apstrSyokuzaiName       = Trim(objBASP.Base64(Trim(CStr(Request("hidSyokuzaiName"))), 5))
	apintSettei             = CInt(Trim(CStr(Request("hidSettei"))))

	'複写登録用
	apintPhase              = CInt(Trim(CStr(Request("hidPhase"))))
	apintCopySakiSetteiTani = CInt(Trim(CStr(Request("hidCopySakiSetteiTani"))))
	apintCopySakiCd         = CInt(Trim(CStr(Request("hidCopySakiCd"))))
	
	If apintSearchTable = 2 Then
		apintUpdateDataCnt      = CInt(Trim(CStr(Request("hidUpdateDataCnt"))))
		If apintUpdateDataCnt <> 0 Then
			Redim apstrUpdateData(5, apintUpdateDataCnt - 1)
			For xIdx = 0 To apintUpdateDataCnt - 1
				apstrUpdateData(0, xIdx) = Trim(CStr(Request("hidUpdateCode_" & xIdx)))
				apstrUpdateData(1, xIdx) = CInt(Trim(CStr(Request("hidUpdateHacchuShienKbn_" & xIdx))))
				apstrUpdateData(2, xIdx) = CLng(Trim(CStr(Request("hidUpdateTeiryosu_" & xIdx))))
				apstrUpdateData(3, xIdx) = CInt(Trim(CStr(Request("hidUpdateTeiryoNissu_" & xIdx))))
				apstrUpdateData(4, xIdx) = CLng(cfNullToZero(Request("hidUpdHacchuTen_" & xIdx)))
				apstrUpdateData(5, xIdx) = CLng(cfNullToZero(Request("hidUpdTekiseiZaikoSu_" & xIdx)))
			Next
		End If
	End If
	
	Set objBASP = Nothing

	If apintHyojiKensu       = 0    Then apintHyojiKensu       = 10     End If
	If apintSetteiTani       = 0    Then apintSetteiTani       = 1      End If
	If apstrSelGyotai        = ""   Then apstrSelGyotai        = "0"    End If
	If apintSelTenpo         = ""   Then apintSelTenpo         = "0"    End If
	If apstrSelHacchuBunrui  = ""   Then apstrSelHacchuBunrui  = "0"    End If
	If apstrSelShiire        = ""   Then apstrSelShiire        = "0"    End If
	If apstrSelDaiBunrui     = ""   Then apstrSelDaiBunrui     = "0"    End If
	If apstrSelChuBunrui     = ""   Then apstrSelChuBunrui     = "0"    End If
	If apstrSyokuzaiCd_From  = ""   Then apstrSyokuzaiCd_From  = ""     End If
	If apstrSyokuzaiCd_To    = ""   Then apstrSyokuzaiCd_To    = ""     End If
	If apintSyokuzaiCodeType <> 1   Then apintSyokuzaiCodeType = 0      End If
	If apstrSyokuzaiName     = ""   Then apstrSyokuzaiName     = ""     End If
	If apintSettei           = 0    Then apintSettei           = 1      End If

	'ｴﾗｰｺｰﾄﾞ初期化
	apintErrorCd = 0

	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	If cfConnectDatabase = False Then Exit Sub

	'店舗が選択された場合、店舗データを取得
	If apintSetteiTani = 3 Then 
		If afGetTenpo() = False Then
			Exit Sub
		End If
	End If

	'■検索条件表示項目の名称取得
	If Not afGetKensakuItemName() Then
		Exit Sub
	End If

	'検索実行ﾎﾞﾀﾝ押下時
	If apintSearchTable = 1 Then

		objConn.BeginTrans

		'■ワークテーブルに登録する
		If Not(afInsert_WorkTable()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asErrorHTML(SQL_NG)
			Response.End()
			Exit Sub
		End If

		objConn.CommitTrans

	'ページ遷移時
	Else

		'■更新対象データが存在するか判定
		If apintUpdateDataCnt <> 0 Then

			objConn.BeginTrans
		
			'■ワークテーブルを更新する
			If Not(afUpdate_WorkTable()) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asErrorHTML(SQL_NG)
				Response.End()
				Exit Sub
			End If

			objConn.CommitTrans

		End If

	End If

	'■表示対象データの取得
	If (afGetData = False) Then
		Exit Sub
	End If

	'■明細HTML文作成
	Call asMakeMeisaiHTML()

	'■明細JavaScript作成
	Call asCreateJavascriptForMeisai()

End Sub
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: Function afGetTenpo
'*  機能概要　: 引継店舗データを取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成  by 井上
'************************************************************************
Dim xSql
Dim xCnt
Dim xSelTenpo()
Dim xTenpoCd

	afGetTenpo = False

	xSql = ""
	xSql = xSql & "SELECT 表示店舗CD"
	xSql = xSql & "      ,表示名称"
	xSql = xSql & "  FROM MT_店舗選択表示 WITH(NOLOCK)"
	xSql = xSql & " WHERE 表示企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 表示順 = " & apintSelTenpo
	'店舗ﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, xSelTenpo, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select

	apintSelTenpoCD   = CInt(cfNullToZero(xSelTenpo(0,0)))
	apstrSelTenpoNm   = Trim(CStr(cfNullToDefault(xSelTenpo(1,0),"")))

	afGetTenpo = True

End Function
%>

<%
Function afGetKensakuItemName()
'************************************************************************
'*  関数名　　: Function afGetKensakuItemName() 
'*  機能概要　: 検索条件項目の名称取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成  by 井上
'*  　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
Dim xSql
Dim xItemName
Dim xIdx
Dim xLoopCnt

	afGetKensakuItemName = False

	xLoopCnt = 5	'--- 1:業態、2:発注分類、3:仕入先、4:大分類、5:中分類

	For xIdx = 1 To xLoopCnt
		'--- 取得処理制御
		If xIdx = 1 And apintSetteiTani <> 2 Then
			xIdx = xIdx + 1
		End If

		xItemName = ""

		'--- 明細取得用SQL文作成
		Select Case xIdx
			Case 1	'--- 業態
				xSql = ""
				xSql = xSql & " SELECT 業態名称 FROM M_業態 WITH(NOLOCK)"
				xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
				xSql = xSql & "    AND 業態CD = " & CInt(Right(apstrSelGyotai,4))

			Case 2	'--- 発注分類
				If apstrSelHacchuBunrui = "0" Then
					xItemName = "選択無し"
				Else
					xSql = ""
					If CStr(Left(apstrSelHacchuBunrui, 1)) = "H" Then
						xSql = xSql & " SELECT 発注分類名称 "
						xSql = xSql & "   FROM M_発注分類 WITH(NOLOCK)"
						xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
						xSql = xSql & "    AND 店舗CD = " & CInt(Mid(apstrSelHacchuBunrui, 2, 4))
						xSql = xSql & "    AND 発注分類CD = " & CInt(Right(apstrSelHacchuBunrui, 4))
					Else
						xSql = xSql & " SELECT '(業態)' + 発注分類名称 "
						xSql = xSql & "   FROM M_業態発注分類 WITH(NOLOCK)"
						xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
						xSql = xSql & "    AND 業態CD = " & CInt(Mid(apstrSelHacchuBunrui, 2, 4))
						xSql = xSql & "    AND 発注分類CD = " & CInt(Right(apstrSelHacchuBunrui, 4))
					End If
				End If

			Case 3	'--- 仕入先
				If apstrSelShiire = "0" Then
					xItemName = "選択無し"
				Else
					xSql = ""
					xSql = xSql & " SELECT 仕入先略称 FROM M_企業仕入先 WITH(NOLOCK)"
					xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
					xSql = xSql &   " AND 仕入先CD = " & CLng(Right(apstrSelShiire,8))
				End If
			Case 4	'--- 大分類
				If apstrSelDaiBunrui = "0" Then
					xItemName = "選択無し"
				Else
					xSql = ""
					xSql = xSql & " SELECT 大分類名称 FROM M_大分類 WITH(NOLOCK)"
					xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
					xSql = xSql &   " AND 大分類CD = " & CInt(Right(apstrSelDaiBunrui,4))
				End If

			Case 5	'--- 中分類
				If apstrSelChuBunrui = "0" Then
					xItemName = "選択無し"
				Else
					xSql = ""
					xSql = xSql & " SELECT 中分類名称 FROM M_中分類 WITH(NOLOCK)"
					xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
					xSql = xSql & "   AND 大分類CD = " & CInt(Left(apstrSelChuBunrui, 4))
					xSql = xSql & "   AND 中分類CD = " & CInt(Right(apstrSelChuBunrui, 4))
				End If

		End Select

		If xItemName = "" Then
			'--- SQL実行
			Select Case cfGetSearchData(xSql,xItemName,False)
				Case SQL_NG
					Call csOutputLogTxt(Err.Number, "afGetKensakuItemName(meisai.asp)" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Case SQL_DATA_NONE
			End Select
		End If

		'--- 表示項目名を変数にセット
		Select Case xIdx
			Case 1
				apstrSelGyotaiNm       = Trim(CStr(cfNullToDefault(xItemName,"")))
			Case 2
				apstrSelHacchuBunruiNm = Trim(CStr(cfNullToDefault(xItemName,"")))
			Case 3
				apstrSelShiireNm       = Trim(CStr(cfNullToDefault(xItemName,"")))
			Case 4
				apstrSelDaiBunruiNm    = Trim(CStr(cfNullToDefault(xItemName,"")))
			Case 5
				apstrSelChuBunruiNm    = Trim(CStr(cfNullToDefault(xItemName,"")))
		End Select
	Next

	afGetKensakuItemName = True

End Function
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData() 
'*  機能概要　: 明細表示ﾃﾞｰﾀの取得
'*  引数　　　: 無し
'*  戻り値　　: 成功時:true / 失敗時:false
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成  by 井上
'*  　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
Dim xResult
Dim xSql
Dim xIdx
Dim xCnt

	afGetData = False

	'■SQL作成
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "       WK_TBL.企業食材CD"
	xSql = xSql & "     , WK_TBL.企業食材名称"
	If (apintPhase = 0 And apintSetteiTani <> 3) Or (apintPhase = 1 And apintCopySakiSetteiTani = 2) Then
		xSql = xSql & " , CASE WHEN WK_TBL.新仕入先開始日 <= '" & Left(apstrSearchTime,10) & "'"
		xSql = xSql & "        THEN TBL_新食材.規格"
		xSql = xSql & "        ELSE TBL_旧食材.規格"
		xSql = xSql & "   END"
	Else
		xSql = xSql & "  , CASE WHEN WK_TBL.店舗単価新仕入先開始日 IS NOT NULL AND WK_TBL.店舗単価新仕入先開始日 <= '" & Left(apstrSearchTime,10) & "' THEN TBL_新食材.規格"
		xSql = xSql & "         WHEN WK_TBL.店舗単価新仕入先開始日 IS NULL AND WK_TBL.地区単価新仕入先開始日 IS NOT NULL AND WK_TBL.地区単価新仕入先開始日 <= '" & Left(apstrSearchTime,10) & "' THEN TBL_新食材.規格"
		xSql = xSql & "         WHEN WK_TBL.店舗単価新仕入先開始日 IS NULL AND WK_TBL.地区単価新仕入先開始日 IS NULL AND WK_TBL.新仕入先開始日 <= '" & Left(apstrSearchTime,10) & "' THEN TBL_新食材.規格"
		xSql = xSql & "         ELSE TBL_旧食材.規格"
		xSql = xSql & "    END"
	End If
	xSql = xSql & "      , WK_TBL.発注支援計算方法"
	xSql = xSql & "      , WK_TBL.発注定量"
	xSql = xSql & "      , WK_TBL.定量日数"
	xSql = xSql & "      , WK_TBL.発注点"
	xSql = xSql & "      , WK_TBL.適正在庫数"
	xSql = xSql & "      , ISNULL(M_単位.単位名称, '') AS 単価単位"
	xSql = xSql & "  FROM (SELECT"
	xSql = xSql & "               WM_食材管理設定.企業食材CD"
	xSql = xSql & "             , M_企業食材.企業食材名称"
	If (apintPhase = 0 And apintSetteiTani = 3) Or (apintPhase = 1 And apintCopySakiSetteiTani = 3) Then
		xSql = xSql & "         , M_食材店舗単価.新仕入先開始日 AS 店舗単価新仕入先開始日"
		xSql = xSql & "         , M_食材地区単価.新仕入先開始日 AS 地区単価新仕入先開始日"
	End If
	xSql = xSql & "             , M_企業食材.新仕入先開始日"
	If (apintPhase = 0 And apintSetteiTani = 3) Or (apintPhase = 1 And apintCopySakiSetteiTani = 3) Then
		xSql = xSql & "         , M_食材店舗単価.旧食材ID AS 店舗単価旧食材ID"
		xSql = xSql & "         , M_食材地区単価.旧食材ID AS 地区単価旧食材ID"
	End If
	xSql = xSql & "             , M_企業食材.旧食材ID"
	If (apintPhase = 0 And apintSetteiTani = 3) Or (apintPhase = 1 And apintCopySakiSetteiTani = 3) Then
		xSql = xSql & "         , M_食材店舗単価.新食材ID AS 店舗単価新食材ID"
		xSql = xSql & "         , M_食材地区単価.新食材ID AS 地区単価新食材ID"
	End If
	xSql = xSql & "             , M_企業食材.新食材ID"
	xSql = xSql & "             , WM_食材管理設定.発注支援計算方法"
	xSql = xSql & "             , WM_食材管理設定.発注定量"
	xSql = xSql & "             , WM_食材管理設定.定量日数"
	xSql = xSql & "             , WM_食材管理設定.発注点"
	xSql = xSql & "             , WM_食材管理設定.適正在庫数"
	xSql = xSql & "          FROM M_企業食材 WITH(NOLOCK)"
	xSql = xSql & "         INNER JOIN WM_食材管理設定 WITH(NOLOCK)"
	xSql = xSql & "            ON M_企業食材.企業CD = WM_食材管理設定.企業CD"
	xSql = xSql & "           AND M_企業食材.企業食材CD = WM_食材管理設定.企業食材CD"
	If (apintPhase = 0 And apintSetteiTani = 3) Or (apintPhase = 1 And apintCopySakiSetteiTani = 3) Then
		xSql = xSql & "      LEFT JOIN M_店舗 WITH(NOLOCK)"
		xSql = xSql & "        ON WM_食材管理設定.企業CD = M_店舗.企業CD "
		xSql = xSql & "       AND WM_食材管理設定.店舗CD = M_店舗.店舗CD "
		xSql = xSql & "      LEFT JOIN M_食材地区単価 WITH(NOLOCK)"
		xSql = xSql & "        ON WM_食材管理設定.企業CD = M_食材地区単価.企業CD "
		xSql = xSql & "       AND M_店舗.地区CD = M_食材地区単価.地区CD "
		xSql = xSql & "       AND WM_食材管理設定.企業食材CD = M_食材地区単価.企業食材CD"
		xSql = xSql & "      LEFT JOIN M_食材店舗単価 WITH(NOLOCK)"
		xSql = xSql & "        ON WM_食材管理設定.企業CD = M_食材店舗単価.企業CD "
		xSql = xSql & "       AND WM_食材管理設定.店舗CD = M_食材店舗単価.店舗CD "
		xSql = xSql & "       AND WM_食材管理設定.企業食材CD = M_食材店舗単価.企業食材CD"
	End If
	xSql = xSql & "         WHERE WM_食材管理設定.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "           AND WM_食材管理設定.作成日時 = '" & apstrSearchTime & "'"
	xSql = xSql & "       ) WK_TBL"
	xSql = xSql & "  LEFT JOIN M_業者企業食材 TBL_旧食材 WITH(NOLOCK)"
	xSql = xSql & "    ON TBL_旧食材.食材ID ="
	If (apintPhase = 0 And apintSetteiTani = 3) Or (apintPhase = 1 And apintCopySakiSetteiTani = 3) Then
		xSql = xSql & "   CASE WHEN WK_TBL.店舗単価新仕入先開始日 IS NOT NULL THEN WK_TBL.店舗単価旧食材ID"
		xSql = xSql & "        WHEN WK_TBL.店舗単価新仕入先開始日 IS NULL AND WK_TBL.地区単価旧食材ID IS NOT NULL THEN WK_TBL.地区単価旧食材ID"
		xSql = xSql & "        ELSE WK_TBL.旧食材ID"
		xSql = xSql & "   END"
	ELSE 
		xSql = xSql & "   WK_TBL.旧食材ID"
	End If
	xSql = xSql & "  LEFT JOIN M_業者企業食材 TBL_新食材 WITH(NOLOCK)"
	xSql = xSql & "    ON TBL_新食材.食材ID ="
	If (apintPhase = 0 And apintSetteiTani = 3) Or (apintPhase = 1 And apintCopySakiSetteiTani = 3) Then
		xSql = xSql & "   CASE WHEN WK_TBL.店舗単価新仕入先開始日 IS NOT NULL THEN WK_TBL.店舗単価新食材ID"
		xSql = xSql & "        WHEN WK_TBL.店舗単価新仕入先開始日 IS NULL AND WK_TBL.地区単価新食材ID IS NOT NULL THEN WK_TBL.地区単価新食材ID"
		xSql = xSql & "        ELSE WK_TBL.新食材ID"
		xSql = xSql & "   END"
	ELSE
		xSql = xSql & "   WK_TBL.新食材ID"
	End If
	xSql = xSql & "  LEFT JOIN M_単位 "
	xSql = xSql & "    ON M_単位.単位CD = "
	If (apintPhase = 0 And apintSetteiTani <> 3) Or (apintPhase = 1 And apintCopySakiSetteiTani = 2) Then
		xSql = xSql & "   CASE WHEN WK_TBL.新仕入先開始日 <= '" & Left(apstrSearchTime,10) & "'"
		xSql = xSql & "        THEN TBL_新食材.単価単位"
		xSql = xSql & "        ELSE TBL_旧食材.単価単位"
		xSql = xSql & "   END"
	Else
		xSql = xSql & "    CASE WHEN WK_TBL.店舗単価新仕入先開始日 IS NOT NULL AND WK_TBL.店舗単価新仕入先開始日 <= '" & Left(apstrSearchTime,10) & "' THEN TBL_新食材.単価単位"
		xSql = xSql & "         WHEN WK_TBL.店舗単価新仕入先開始日 IS NULL AND WK_TBL.地区単価新仕入先開始日 IS NOT NULL AND WK_TBL.地区単価新仕入先開始日 <= '" & Left(apstrSearchTime,10) & "' THEN TBL_新食材.単価単位"
		xSql = xSql & "         WHEN WK_TBL.店舗単価新仕入先開始日 IS NULL AND WK_TBL.地区単価新仕入先開始日 IS NULL AND WK_TBL.新仕入先開始日 <= '" & Left(apstrSearchTime,10) & "' THEN TBL_新食材.単価単位"
		xSql = xSql & "         ELSE TBL_旧食材.単価単位"
		xSql = xSql & "    END"
	End If
	xSql = xSql & " ORDER BY WK_TBL.企業食材CD"

	xResult = cfMkArraySearchData(xSql, apintMeisaiDataCnt, apstrMeisaiData, False)
	Select Case xResult
	Case SQL_DATA_NONE
	'該当データ無し
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
	'エラー時
		Call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End Select

	afGetData = True

End Function
%>

<%
Function afInsert_WorkTable()
'************************************************************************
'*	関数名      : Function afInsert_WorkTable
'*	機能概要    : WM_食材管理設定への登録処理
'*	引数        : 
'*	戻り値      : True:正常時、False:異常時
'*	備考        :
'*	更新履歴    : Rev 12.11.7  新規作成 by 井上
'*              : Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'************************************************************************
Dim xRecCnt
Dim xErrNo
Dim xErrMsg

	afInsert_WorkTable = False

'エラー時も次のステップへ進む
On Error Resume Next

	'SQL文
	xStr = "INSERT INTO WM_食材管理設定 "
	xStr = xStr & " ( SESSIONID "
	xStr = xStr & " , 作成日時 "
	xStr = xStr & " , 企業CD "
	xStr = xStr & " , 業態CD "
	xStr = xStr & " , 店舗CD "
	xStr = xStr & " , 部門CD "
	xStr = xStr & " , 企業食材CD "
	xStr = xStr & " , 発注支援計算方法 "
	xStr = xStr & " , 発注定量 "
	xStr = xStr & " , 定量日数 "
	xStr = xStr & " , 発注点 "
	xStr = xStr & " , 適正在庫数 ) "
	xStr = xStr & " SELECT "
	xStr = xStr & "   '" & apstrSessionID & "' AS SESSIONID "
	xStr = xStr & " , '" & apstrSearchTime & "' AS 作成日時 "
	xStr = xStr & " , "  & aplngKigyoCd & " AS 企業CD "
	If apintPhase = 0 Then
		Select Case apintSetteiTani
		Case 1
			xStr = xStr & " , 0 AS 業態CD "
			xStr = xStr & " , 0 AS 店舗CD "
		Case 2
			xStr = xStr & " , " & CInt(Right(apstrSelGyotai,4)) & " AS 業態CD "
			xStr = xStr & " , 0 AS 店舗CD "
		Case 3
			xStr = xStr & " , 0 AS 業態CD "
			xStr = xStr & " , " & apintSelTenpoCD & " AS 店舗CD "
		End Select
	Else
		Select Case apintCopySakiSetteiTani
		Case 2
			xStr = xStr & " , " & apintCopySakiCd & " AS 業態CD "
			xStr = xStr & " , 0 AS 店舗CD "
		Case 3
			xStr = xStr & " , 0 AS 業態CD "
			xStr = xStr & " , " & apintCopySakiCd & " AS 店舗CD "
		End Select
	End If
	xStr = xStr & " , 0 AS 部門CD "
	xStr = xStr & " , WK_使用食材.企業食材CD"
	xStr = xStr & " , ISNULL(M_食材管理設定.発注支援計算方法,9) AS 発注支援計算方法 "
	xStr = xStr & " , ISNULL(M_食材管理設定.発注定量,0) AS 発注定量 "
	xStr = xStr & " , ISNULL(M_食材管理設定.定量日数,0) AS 定量日数 "
	xStr = xStr & " , ISNULL(M_食材管理設定.発注点,0) AS 発注点 "
	xStr = xStr & " , ISNULL(M_食材管理設定.適正在庫数,0) AS 適正在庫数 "
	'*** FROM文 ***
	xStr = xStr & "   FROM "
	'使用食材チェック
	'企業、業態時
	If (apintPhase = 0 And apintSetteiTani <> 3) Or (apintPhase = 1 And apintCopySakiSetteiTani = 2) Then
		xStr = xStr & " (SELECT "
		xStr = xStr & "         VM_企業業態食材WK.企業CD"
		If (apintPhase = 0 And apintSetteiTani = 2) Or (apintPhase = 1) Then
			xStr = xStr & "   , VM_企業業態食材WK.業態CD"
		End If
		xStr = xStr & "       , VM_企業業態食材WK.企業食材CD"
		xStr = xStr & "       , VM_企業業態食材WK.企業食材名称"
		xStr = xStr & "       , VM_企業業態食材WK.企業食材ｶﾅ名称"
		xStr = xStr & "       , VM_企業業態食材WK.新仕入先開始日"
		xStr = xStr & "       , M_業者企業食材.業者CD AS 仕入先CD"
		xStr = xStr & "       , M_業者企業食材.取扱開始日"
		If (apintPhase = 0 And apintSetteiTani = 2) Or (apintPhase = 1) Then
			xStr = xStr & "   , " & cfGetMinVarchar2("VM_企業業態食材WK.取扱終了日_発注仕入", "M_業者企業食材.取扱終了日", "'9999/99/99'") & " AS 取扱終了日"
		Else
			xStr = xStr & "   , M_業者企業食材.取扱終了日 AS 取扱終了日"
		End If
		xStr = xStr & "       , 新M_業者企業食材.業者CD AS 新仕入先CD"
		xStr = xStr & "       , 新M_業者企業食材.取扱開始日 AS 新取扱開始日"
		If (apintPhase = 0 And apintSetteiTani = 2) Or (apintPhase = 1) Then
			xStr = xStr & "   , " & cfGetMinVarchar2("VM_企業業態食材WK.取扱終了日_発注仕入", "新M_業者企業食材.取扱終了日", "'9999/99/99'") & " AS 新取扱終了日"
		Else
			xStr = xStr & "   , 新M_業者企業食材.取扱終了日 AS 新取扱終了日"
		End If
		xStr = xStr & "       , VM_企業業態食材WK.大分類CD"
		xStr = xStr & "       , VM_企業業態食材WK.中分類CD"
		xStr = xStr & "    FROM M_業者企業食材 新M_業者企業食材 WITH(NOLOCK)"
		xStr = xStr & "   RIGHT JOIN M_業者企業食材 WITH(NOLOCK)"
		xStr = xStr & "   RIGHT JOIN "
		xStr = xStr & "         (SELECT "
		xStr = xStr & "                 M_企業.企業CD "
		xStr = xStr & "               , M_企業.企業名称 "
		If (apintPhase = 0 And apintSetteiTani = 2) Or (apintPhase = 1) Then
			xStr = xStr & "           , M_業態.業態CD "
			xStr = xStr & "           , CASE WHEN M_企業食材.半製品区分=1 AND ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入,'')='' "
			xStr = xStr & "             THEN NULL "
			xStr = xStr & "             ELSE ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') "
			xStr = xStr & "             END 取扱終了日_発注仕入"
		End If
		xStr = xStr & "               , M_企業食材.企業食材CD "
		xStr = xStr & "               , M_企業食材.企業食材名称 "
		xStr = xStr & "               , M_企業食材.企業食材ｶﾅ名称 "
		xStr = xStr & "               , M_企業食材.新仕入先開始日 "
		xStr = xStr & "               , M_企業食材.旧食材ID "
		xStr = xStr & "               , M_企業食材.新食材ID "
		xStr = xStr & "               , M_企業食材.大分類CD "
		xStr = xStr & "               , M_企業食材.中分類CD "
		xStr = xStr & "            FROM M_企業 WITH(NOLOCK)"
		xStr = xStr & "           INNER JOIN M_企業食材 WITH(NOLOCK)"
		xStr = xStr & "              ON M_企業.企業CD = M_企業食材.企業CD"
		xStr = xStr & "           INNER JOIN M_業者企業食材 WITH(NOLOCK)"
		xStr = xStr & "              ON M_企業食材.企業CD = M_業者企業食材.企業CD"
		xStr = xStr & "             AND CASE WHEN 新仕入先開始日 <= REPLACE(CONVERT(varchar,GETDATE(),120),'-','/')"
		xStr = xStr & "                      THEN M_企業食材.新食材ID "
		xStr = xStr & "                      ELSE M_企業食材.旧食材ID "
		xStr = xStr & "                 END = M_業者企業食材.食材ID "
		xStr = xStr & "             AND M_企業食材.企業食材CD = M_業者企業食材.企業食材CD"
		If (apintPhase = 0 And apintSetteiTani = 2) Or (apintPhase = 1) Then
			xStr = xStr & "       INNER JOIN M_業態 WITH(NOLOCK) "
			xStr = xStr & "          ON M_業態.企業CD = M_企業.企業CD "
			xStr = xStr & "        LEFT JOIN (SELECT * FROM M_使用食材選択 WITH(NOLOCK) WHERE 区分=0) WK_業者使用食材"
			xStr = xStr & "          ON M_企業食材.企業CD     = WK_業者使用食材.企業CD "
			xStr = xStr & "         AND M_業態.業態CD         = WK_業者使用食材.KeyCD "
			xStr = xStr & "         AND M_企業食材.企業食材CD = WK_業者使用食材.企業食材CD "
			xStr = xStr & "        LEFT JOIN M_業態別食材終了日設定 WITH(NOLOCK)"
			xStr = xStr & "          ON M_業態別食材終了日設定.企業CD = M_業態.企業CD"
			xStr = xStr & "         AND M_業態別食材終了日設定.業態CD = M_業態.業態CD"
			xStr = xStr & "         AND M_業態別食材終了日設定.企業食材CD = M_企業食材.企業食材CD"
			xStr = xStr & "       WHERE WK_業者使用食材.企業食材CD IS NULL "
		End If
		xStr = xStr & "         ) AS VM_企業業態食材WK"
		xStr = xStr & "      ON M_業者企業食材.食材ID   = VM_企業業態食材WK.旧食材ID "
		xStr = xStr & "     AND M_業者企業食材.企業CD   = VM_企業業態食材WK.企業CD "
		xStr = xStr & "      ON 新M_業者企業食材.食材ID = VM_企業業態食材WK.新食材ID " 
		xStr = xStr & "     AND 新M_業者企業食材.企業CD = VM_企業業態食材WK.企業CD "
		xStr = xStr & "   WHERE ( ( M_業者企業食材.業者食材CD IS NOT NULL AND M_業者企業食材.業者食材CD <> '') "
		xStr = xStr & "           AND "
		xStr = xStr & "           ( M_業者企業食材.業者食材名称 IS NOT NULL AND M_業者企業食材.業者食材名称 <> '') "
		xStr = xStr & "         ) "
		xStr = xStr & "      OR ( ( 新M_業者企業食材.業者食材CD IS NOT NULL AND 新M_業者企業食材.業者食材CD <> '') "
		xStr = xStr & "           AND "
		xStr = xStr & "           ( 新M_業者企業食材.業者食材名称 IS NOT NULL AND 新M_業者企業食材.業者食材名称 <> '') "
		xStr = xStr & "         ) "
		xStr = xStr & " ) WK_使用食材"
	Else
		xStr = xStr & " (SELECT "
		xStr = xStr & "         VM_企業店舗食材WK.企業CD"
		xStr = xStr & "       , VM_企業店舗食材WK.店舗CD"
		xStr = xStr & "       , CONVERT(varchar, VM_企業店舗食材WK.企業食材CD) AS 企業食材CD"
		xStr = xStr & "       , VM_企業店舗食材WK.企業食材名称"
		xStr = xStr & "       , VM_企業店舗食材WK.企業食材ｶﾅ名称"
		xStr = xStr & "       , VM_企業店舗食材WK.半製品区分"
		xStr = xStr & "       , VM_企業店舗食材WK.新仕入先開始日"
		xStr = xStr & "       , M_業者企業食材.業者CD AS 仕入先CD"
		xStr = xStr & "       , M_業者企業食材.取扱開始日"
		xStr = xStr & "       , CASE WHEN VM_企業店舗食材WK.取扱終了日_発注仕入 > "
		xStr = xStr & "                   CASE WHEN M_業者企業食材.取扱終了日 > M_業者企業食材.取引終了日 "
		xStr = xStr & "                        THEN M_業者企業食材.取引終了日 "
		xStr = xStr & "                        ELSE M_業者企業食材.取扱終了日 "
		xStr = xStr & "                   END "
		xStr = xStr & "              THEN CASE WHEN M_業者企業食材.取扱終了日 > M_業者企業食材.取引終了日 "
		xStr = xStr & "                        THEN M_業者企業食材.取引終了日 "
		xStr = xStr & "                        ELSE M_業者企業食材.取扱終了日 "
		xStr = xStr & "                   END "
		xStr = xStr & "              ELSE VM_企業店舗食材WK.取扱終了日_発注仕入 "
		xStr = xStr & "         END AS 取扱終了日 "
		xStr = xStr & "       , 新M_業者企業食材.業者CD AS 新仕入先CD"
		xStr = xStr & "       , 新M_業者企業食材.取扱開始日 新取扱開始日"
		xStr = xStr & "       , CASE WHEN VM_企業店舗食材WK.取扱終了日_発注仕入 > "
		xStr = xStr & "                   CASE WHEN 新M_業者企業食材.取扱終了日 > 新M_業者企業食材.取引終了日 "
		xStr = xStr & "                        THEN 新M_業者企業食材.取引終了日 "
		xStr = xStr & "                        ELSE 新M_業者企業食材.取扱終了日 "
		xStr = xStr & "                   END "
		xStr = xStr & "              THEN CASE WHEN 新M_業者企業食材.取扱終了日 > 新M_業者企業食材.取引終了日 "
		xStr = xStr & "                        THEN 新M_業者企業食材.取引終了日 "
		xStr = xStr & "                        ELSE 新M_業者企業食材.取扱終了日 "
		xStr = xStr & "                   END "
		xStr = xStr & "              ELSE VM_企業店舗食材WK.取扱終了日_発注仕入 "
		xStr = xStr & "         END AS 新取扱終了日 "
		xStr = xStr & "       , VM_企業店舗食材WK.大分類CD "
		xStr = xStr & "       , VM_企業店舗食材WK.中分類CD "
		xStr = xStr & "    FROM "
		xStr = xStr & "         (SELECT VM_企業店舗食材TMP.* "
		xStr = xStr & "            FROM "
		xStr = xStr & "                 (SELECT M_店舗.企業CD"
		xStr = xStr & "                       , M_店舗.店舗CD"
		xStr = xStr & "                       , M_企業食材.企業食材CD"
		xStr = xStr & "                       , M_店舗.業態CD"
		xStr = xStr & "                       , M_企業食材.企業食材名称"
		xStr = xStr & "                       , M_企業食材.企業食材ｶﾅ名称"
		xStr = xStr & "                       , M_企業食材.半製品区分"
		xStr = xStr & "                       , CASE"
		xStr = xStr & "                             WHEN M_食材店舗単価.新仕入先開始日 IS NOT NULL THEN M_食材店舗単価.新仕入先開始日"
		xStr = xStr & "                             WHEN M_食材店舗単価.新仕入先開始日 IS NULL AND M_食材地区単価.新仕入先開始日 IS NOT NULL THEN M_食材地区単価.新仕入先開始日"
		xStr = xStr & "                             ELSE M_企業食材.新仕入先開始日"
		xStr = xStr & "                         END 新仕入先開始日"
		xStr = xStr & "                       , CASE"
		xStr = xStr & "                             WHEN M_食材店舗単価.新仕入先開始日 IS NOT NULL THEN M_食材店舗単価.旧食材ID"
		xStr = xStr & "                             WHEN M_食材店舗単価.新仕入先開始日 IS NULL AND M_食材地区単価.旧食材ID IS NOT NULL THEN M_食材地区単価.旧食材ID"
		xStr = xStr & "                             ELSE M_企業食材.旧食材ID"
		xStr = xStr & "                         END 旧食材ID"
		xStr = xStr & "                       , CASE"
		xStr = xStr & "                             WHEN M_食材店舗単価.新仕入先開始日 IS NOT NULL THEN M_食材店舗単価.新食材ID"
		xStr = xStr & "                             WHEN M_食材店舗単価.新仕入先開始日 IS NULL AND M_食材地区単価.新食材ID IS NOT NULL THEN M_食材地区単価.新食材ID"
		xStr = xStr & "                             ELSE M_企業食材.新食材ID"
		xStr = xStr & "                         END 新食材ID"
		xStr = xStr & "                       , M_企業食材.大分類CD"
		xStr = xStr & "                       , M_企業食材.中分類CD"
		xStr = xStr & "                       , CASE WHEN M_企業食材.配送区分=1 THEN ISNULL(M_配送店舗設定.配送部門CD,0) ELSE M_企業食材.配送部門CD END 配送部門CD"
		xStr = xStr & "                       , CASE WHEN M_企業食材.半製品区分=1 AND ISNULL(M_店舗別食材終了日設定.取扱終了日_発注仕入,'')='' AND ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入,'')='' "
		xStr = xStr & "                         THEN NULL "
		xStr = xStr & "                         ELSE " & cfGetMinVarchar2("M_店舗別食材終了日設定.取扱終了日_発注仕入", "M_業態別食材終了日設定.取扱終了日_発注仕入", "'9999/99/99'")
		xStr = xStr & "                         END 取扱終了日_発注仕入"
		xStr = xStr & "                    FROM M_店舗 WITH(NOLOCK)"
		xStr = xStr & "                   INNER JOIN M_企業食材 WITH(NOLOCK)"
		xStr = xStr & "                      ON M_店舗.企業CD = M_企業食材.企業CD "
		xStr = xStr & "                    LEFT JOIN M_食材地区単価 WITH(NOLOCK)"
		xStr = xStr & "                      ON M_店舗.企業CD = M_食材地区単価.企業CD "
		xStr = xStr & "                     AND M_店舗.地区CD = M_食材地区単価.地区CD "
		xStr = xStr & "                     AND M_企業食材.企業食材CD=M_食材地区単価.企業食材CD"
		xStr = xStr & "                   LEFT JOIN M_食材店舗単価 WITH(NOLOCK)"
		xStr = xStr & "                      ON M_店舗.企業CD = M_食材店舗単価.企業CD "
		xStr = xStr & "                     AND M_店舗.店舗CD = M_食材店舗単価.店舗CD "
		xStr = xStr & "                     AND M_企業食材.企業食材CD=M_食材店舗単価.企業食材CD"
		xStr = xStr & "                   LEFT JOIN M_配送店舗設定 WITH(NOLOCK)"
		xStr = xStr & "                      ON M_店舗.企業CD = M_配送店舗設定.企業CD "
		xStr = xStr & "                     AND M_店舗.店舗CD = M_配送店舗設定.店舗CD "
		xStr = xStr & "                   INNER JOIN M_企業 WITH(NOLOCK) ON M_店舗.企業CD = M_企業.企業CD"
		xStr = xStr & "                   LEFT JOIN M_店舗別食材終了日設定 WITH(NOLOCK)"
		xStr = xStr & "                      ON M_店舗.企業CD = M_店舗別食材終了日設定.企業CD"
		xStr = xStr & "                     AND M_店舗.店舗CD = M_店舗別食材終了日設定.店舗CD"
		xStr = xStr & "                     AND M_企業食材.企業食材CD = M_店舗別食材終了日設定.企業食材CD"
		xStr = xStr & "                   LEFT JOIN M_業態別食材終了日設定 WITH(NOLOCK)"
		xStr = xStr & "                      ON M_業態別食材終了日設定.企業CD = M_店舗.企業CD"
		xStr = xStr & "                     AND M_業態別食材終了日設定.業態CD = M_店舗.業態CD"
		xStr = xStr & "                     AND M_業態別食材終了日設定.企業食材CD = M_企業食材.企業食材CD"
		xStr = xStr & "                 ) AS VM_企業店舗食材TMP"
		xStr = xStr & "            LEFT JOIN (SELECT * FROM M_使用食材選択 WITH(NOLOCK) WHERE 区分=0) WK_業態食材 "
		xStr = xStr & "              ON VM_企業店舗食材TMP.企業CD = WK_業態食材.企業CD "
		xStr = xStr & "             AND VM_企業店舗食材TMP.業態CD = WK_業態食材.KeyCD "
		xStr = xStr & "             AND VM_企業店舗食材TMP.企業食材CD = WK_業態食材.企業食材CD "
		xStr = xStr & "            LEFT JOIN (SELECT * FROM M_使用食材選択 WITH(NOLOCK) WHERE 区分=1) WK_店舗食材 "
		xStr = xStr & "              ON VM_企業店舗食材TMP.企業CD = WK_店舗食材.企業CD "
		xStr = xStr & "             AND VM_企業店舗食材TMP.店舗CD = WK_店舗食材.KeyCD "
		xStr = xStr & "             AND VM_企業店舗食材TMP.企業食材CD = WK_店舗食材.企業食材CD "
		xStr = xStr & "           WHERE WK_業態食材.企業食材CD IS NULL "
		xStr = xStr & "             AND WK_店舗食材.企業食材CD IS NULL "
		xStr = xStr & "         ) AS VM_企業店舗食材WK "
		xStr = xStr & "    LEFT JOIN "
		xStr = xStr & "         (SELECT M_業者企業食材.* "
		xStr = xStr & "               , M_店舗仕入先選択.店舗CD "
		xStr = xStr & "               , ISNULL(M_店舗仕入先選択.取引終了日, '9999/99/99') AS 取引終了日 "
		xStr = xStr & "            FROM M_業者企業食材 WITH(NOLOCK) "
		xStr = xStr & "           INNER JOIN M_店舗仕入先選択 WITH(NOLOCK) "
		xStr = xStr & "              ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD "
		xStr = xStr & "             AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
		xStr = xStr & "         ) M_業者企業食材"
		xStr = xStr & "      ON M_業者企業食材.食材ID = VM_企業店舗食材WK.旧食材ID "
		xStr = xStr & "     AND M_業者企業食材.企業CD = VM_企業店舗食材WK.企業CD "
 		xStr = xStr & "     AND M_業者企業食材.店舗CD = CASE WHEN VM_企業店舗食材WK.配送部門CD<>0 THEN VM_企業店舗食材WK.配送部門CD ELSE VM_企業店舗食材WK.店舗CD END "
		xStr = xStr & "    LEFT JOIN"
		xStr = xStr & "         (SELECT M_業者企業食材.* "
		xStr = xStr & "               , M_店舗仕入先選択.店舗CD "
		xStr = xStr & "               , ISNULL(M_店舗仕入先選択.取引終了日, '9999/99/99') AS 取引終了日 "
		xStr = xStr & "            FROM M_業者企業食材 WITH(NOLOCK) "
		xStr = xStr & "           INNER JOIN M_店舗仕入先選択 WITH(NOLOCK) "
		xStr = xStr & "              ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD "
		xStr = xStr & "             AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
		xStr = xStr & "         ) 新M_業者企業食材 "
		xStr = xStr & "      ON 新M_業者企業食材.食材ID = VM_企業店舗食材WK.新食材ID "
		xStr = xStr & "     AND 新M_業者企業食材.企業CD = VM_企業店舗食材WK.企業CD "
		xStr = xStr & "     AND 新M_業者企業食材.店舗CD = CASE WHEN VM_企業店舗食材WK.配送部門CD<>0 THEN VM_企業店舗食材WK.配送部門CD ELSE VM_企業店舗食材WK.店舗CD END "
		xStr = xStr & "     AND ISNULL(VM_企業店舗食材WK.新食材ID,0) <> 0 "
		xStr = xStr & "   WHERE VM_企業店舗食材WK.半製品区分 = 0 "
		xStr = xStr & "     AND NOT ( M_業者企業食材.業者CD IS NULL "
		xStr = xStr & "               AND "
		xStr = xStr & "               新M_業者企業食材.業者CD IS NULL "
		xStr = xStr & "             ) "
		xStr = xStr & " ) WK_使用食材"
	End If
	'*** JOIN文 ***
	If apintPhase = 0 Then
		xStr = xStr & "  LEFT JOIN M_食材管理設定 WITH(NOLOCK)"
	Else
		xStr = xStr & " INNER JOIN M_食材管理設定 WITH(NOLOCK)"
	End If
	xStr = xStr & "     ON WK_使用食材.企業CD     = M_食材管理設定.企業CD"
	xStr = xStr & "    AND WK_使用食材.企業食材CD = M_食材管理設定.企業食材CD"
	Select Case apintSetteiTani
	Case 1
		xStr = xStr & " AND M_食材管理設定.業態CD = 0"
		xStr = xStr & " AND M_食材管理設定.店舗CD = 0"
	Case 2
		xStr = xStr & " AND M_食材管理設定.業態CD = " & CInt(Right(apstrSelGyotai,4))
		xStr = xStr & " AND M_食材管理設定.店舗CD = 0"
	Case 3
		xStr = xStr & " AND M_食材管理設定.業態CD = 0"
		xStr = xStr & " AND M_食材管理設定.店舗CD = " & apintSelTenpoCD
	End Select
	'*** WHERE文 ***
	xStr = xStr & " WHERE WK_使用食材.企業CD = " & aplngKigyoCd
	If apintPhase = 0 Then
		Select Case apintSetteiTani
		Case 2
			xStr = xStr & " AND WK_使用食材.業態CD = " & CInt(Right(apstrSelGyotai,4))
		Case 3
			xStr = xStr & " AND WK_使用食材.店舗CD = " & apintSelTenpoCD
		End Select
	Else
		Select Case apintCopySakiSetteiTani
		Case 2
			xStr = xStr & " AND WK_使用食材.業態CD = " & apintCopySakiCd
		Case 3
			xStr = xStr & " AND WK_使用食材.店舗CD = " & apintCopySakiCd
		End Select
	End If
	xStr = xStr & " AND ( ( WK_使用食材.新仕入先開始日 <= '" & Left(cfSetDatetime(),10) & "'"
	xStr = xStr & "         AND "
	xStr = xStr & "         WK_使用食材.新取扱開始日 <= '" & Left(cfSetDatetime(),10) & "'"
	xStr = xStr & "         AND "
	xStr = xStr & "         WK_使用食材.新取扱終了日 >= '" & Left(cfSetDatetime(),10) & "'"
	xStr = xStr & "       ) "
	xStr = xStr & "      OR "
	xStr = xStr & "       ( WK_使用食材.新仕入先開始日 > '" & Left(cfSetDatetime(),10) & "'"
	xStr = xStr & "         AND "
	xStr = xStr & "         WK_使用食材.取扱開始日 <= '" & Left(cfSetDatetime(),10) & "'"
	xStr = xStr & "         AND "
	xStr = xStr & "         WK_使用食材.取扱終了日 >= '" & Left(cfSetDatetime(),10) & "'"
	xStr = xStr & "       ) "
	xStr = xStr & "     ) "
	'以下、検索条件による絞り込み
	If apstrSelHacchuBunrui <> "0" Then
		xStr = xStr & " AND WK_使用食材.企業食材CD "
		xStr = xStr & "     IN (SELECT 食材CD "
		If CStr(Left(apstrSelHacchuBunrui, 1)) = "H" Then
			xStr = xStr & "       FROM M_ｵｰﾀﾞﾌﾞｯｸ "
			xStr = xStr & "      WHERE 企業CD = " & aplngKigyoCd
			xStr = xStr & "        AND 店舗CD = " & CInt(Mid(apstrSelHacchuBunrui, 2, 4))
			xStr = xStr & "        AND 発注分類CD = " & CInt(Right(apstrSelHacchuBunrui, 4))
		Else
			xStr = xStr & "       FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
			xStr = xStr & "      WHERE 企業CD = " & aplngKigyoCd
			xStr = xStr & "        AND 業態CD = " & CInt(Mid(apstrSelHacchuBunrui, 2, 4))
			xStr = xStr & "        AND 発注分類CD = " & CInt(Right(apstrSelHacchuBunrui, 4))
		End If
		xStr = xStr & "        ) "
	End If
	If apstrSelShiire <> "0" Then
		xStr = xStr & " AND ( ( WK_使用食材.新仕入先開始日 <= '" & Left(apstrSearchTime,10) & "'"
		xStr = xStr & "         AND "
		xStr = xStr & "         WK_使用食材.新仕入先CD = " & CLng(Right(apstrSelShiire,8))
		xStr = xStr & "       ) "
		xStr = xStr & "       OR "
		xStr = xStr & "       ( WK_使用食材.新仕入先開始日 > '" & Left(apstrSearchTime,10) & "'"
		xStr = xStr & "         AND "
		xStr = xStr & "         WK_使用食材.仕入先CD = " & CLng(Right(apstrSelShiire,8))
		xStr = xStr & "       ) "
		xStr = xStr & "     ) "
	End If
	If apstrSelDaiBunrui <> "0" Then
		xStr = xStr & " AND WK_使用食材.大分類CD =" & CInt(Right(apstrSelDaiBunrui,4))
	End If
	If apstrSelChuBunrui <> "0" Then
		xStr = xStr & " AND WK_使用食材.中分類CD =" & CInt(Right(apstrSelChuBunrui,4))
	End If
	If apintSyokuzaiCodeType = 0 Then
		If apstrSyokuzaiCd_From <> "" Then
			xStr = xStr & " AND WK_使用食材.企業食材CD = '" & apstrSyokuzaiCd_From & "'"
		End If
	Else
		If apstrSyokuzaiCd_From <> "" Then
			xStr = xStr & " AND WK_使用食材.企業食材CD >= '" & apstrSyokuzaiCd_From & "'"
		End If
		If apstrSyokuzaiCd_To <> "" Then
			xStr = xStr & " AND WK_使用食材.企業食材CD <= '" & apstrSyokuzaiCd_To & "'"
		End If
	End If
	If apstrSyokuzaiName <> "" Then
		xStr = xStr & " AND ( WK_使用食材.企業食材名称 Like '%" & apstrSyokuzaiName & "%'"
		xStr = xStr & "       OR "
		xStr = xStr & "       WK_使用食材.企業食材ｶﾅ名称 Like '%" & apstrSyokuzaiName & "%'"
		xStr = xStr & "     ) "
	End If
	Select Case apintSettei
	Case 1
		xStr = xStr & " AND M_食材管理設定.発注支援計算方法 IN (1, 2, 3, 4)"
	Case 2
		xStr = xStr & " AND ( M_食材管理設定.発注支援計算方法 IS NULL"
		xStr = xStr & "       OR "
		xStr = xStr & "       M_食材管理設定.発注支援計算方法 = 0 "
		xStr = xStr & "     ) "
	End Select
	
	'WM_食材管理設定に登録
	objConn.EXECUTE xStr, xRecCnt
	
	If err<>0 Then
		xErrNo  = err.number
		xErrMsg = err.Description
		'DBエラー発生時
		Call csOutputLogTxt(xErrNo, "afInsert_WorkTable(meisai.asp):" & xErrMsg & "【SQL】" & xStr, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, xErrNo, xErrMsg, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afInsert_WorkTable = True
	
End Function
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成 by 井上
'*  　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
Dim xCode
Dim xName
Dim xKikaku
Dim xHacchuShienKbn
Dim xTeiryosu
Dim xTeiryoNissu
Dim xHacchuTen
Dim xTekiseiZaikoSu

Dim xDataIdx		'--- ﾃﾞｰﾀのｲﾝﾃﾞｯｸｽ
Dim xMeisaiRowIdx	'--- 明細表示行のｲﾝﾃﾞｯｸｽ
Dim xIdx

	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

%>
<form name="frmMeisai" id="idFrmMeisai" action="default.asp" target="_self" method="POST" onsubmit="return false">
<%' ◆検索条件部作成◆ %>
	<% Call asMakeKensakuInfoHTML() %>

<%' ◆明細部◆ %>
	<br>
	<table class="tbl_radius tbl_shadow tbl_border" width="<%=P_CON_FRAME_MEISAI_WIDTH%>">
	<colgroup>
		<col width="100px">
		<col width="310px">
		<col width="auto">
		<col width="40px">
		<col width="80px">
		<col width="60px">
		<col width="60px">
		<col width="70px">
	</colgroup>
	<tr>
		<td class="cell_header cell_center">食材コード</td>
		<td class="cell_header cell_center">食材名称</td>
		<td class="cell_header cell_center">規格</td>
		<td class="cell_header cell_center">単位</td>
		<td class="cell_header cell_center">発注支援区分</td>
		<td class="cell_header cell_center">発注点</td>
		<td class="cell_header cell_center">定量数</td>
		<td class="cell_header cell_center">適正在庫数</td>
<!-- Rev 13.2.19により、コメントアウト
		<td class="cell_header cell_center">定量日数</td>
-->
	</tr>
<%
	'--- 最終ﾍﾟｰｼﾞの場合の末尾ﾃﾞｰﾀIndexの調整
	If apintMeisaiDataCnt <= apintP_End_DataIdx Then
		apintP_End_DataIdx = apintMeisaiDataCnt -1
	End If 
	
	'■初期化
	xDataIdx = apintP_Start_DataIdx
	xMeisaiRowIdx = 0
	
	Do until xDataIdx > apintP_End_DataIdx

		'--- 食材コード
		xCode           = Trim(CStr(cfNullToDefault(apstrMeisaiData(0, xDataIdx),"")))
		'--- 食材名称
		xName           = Trim(CStr(cfNullToDefault(apstrMeisaiData(1, xDataIdx),"")))
		'--- 規格
		xKikaku         = Trim(CStr(cfNullToDefault(apstrMeisaiData(2, xDataIdx),"")))
		'--- 発注支援区分
		xHacchuShienKbn = CInt(cfNullToZero(apstrMeisaiData(3, xDataIdx)))
		'--- 定量数・定量日数・発注点・適正在庫数
		xTeiryosu       = ""
		xTeiryoNissu    = ""
		xHacchuTen      = ""
		xTekiseiZaikoSu = ""
		Select Case xHacchuShienKbn
			Case 0, 9, 2
			'空白・対象外・計算
			Case 1
			'定量
				xTeiryosu       = CLng(cfNullToZero(apstrMeisaiData(4, xDataIdx)))
				xTeiryoNissu    = CInt(cfNullToZero(apstrMeisaiData(5, xDataIdx)))
			Case 3
			'適正(発注点)
				xHacchuTen      = CLng(cfNullToZero(apstrMeisaiData(6, xDataIdx)))
				xTekiseiZaikoSu = CLng(cfNullToZero(apstrMeisaiData(7, xDataIdx)))
			Case 4
			'定量(発注点)
				xHacchuTen      = CLng(cfNullToZero(apstrMeisaiData(6, xDataIdx)))
				xTeiryosu       = CLng(cfNullToZero(apstrMeisaiData(4, xDataIdx)))
		End Select
%>		
	<tr id="divMeisai_<%= xMeisaiRowIdx %>">
		<td class="cell_field cell_right"><%= xCode %></td>
		<input type="hidden" id="idhidCode_<%=xMeisaiRowIdx%>" name="hidCode_<%=xMeisaiRowIdx%>" value="<%= xCode %>">
		<td class="cell_field cell_left"><%= xName %></td>
		<td class="cell_field cell_left"><%= xKikaku %></td>
		<td class="cell_field cell_center"><%= Trim(CStr(cfNullToDefault(apstrMeisaiData(8, xDataIdx),""))) %></td>
		<td class="cell_field cell_center">
			<select id="idselHacchuShienKbn_<%=xMeisaiRowIdx%>" name="selHacchuShienKbn_<%=xMeisaiRowIdx%>" onchange="asjOnChangeHacchuShienKbn(<%=xMeisaiRowIdx%>)">
				<option value="9" <% If xHacchuShienKbn = 9 Then %> selected <% End If %>></option>
				<option value="0" <% If xHacchuShienKbn = 0 Then %> selected <% End If %>>対象外</option>
<!-- Rev 13.2.19により、コメントアウト
				<option value="1" <% If xHacchuShienKbn = 1 Then %> selected <% End If %>>定量</option>
				<option value="2" <% If xHacchuShienKbn = 2 Then %> selected <% End If %>>計算</option>
-->
				<option value="3" <% If xHacchuShienKbn = 3 Then %> selected <% End If %>>適正(発注点)</option>
				<option value="4" <% If xHacchuShienKbn = 4 Then %> selected <% End If %>>定量(発注点)</option>
			</select>
			<input type="hidden" id="idhidHacchuShienKbn_<%=xMeisaiRowIdx%>" name="hidHacchuShienKbn_<%=xMeisaiRowIdx%>" value="<%= xHacchuShienKbn %>">
		</td>
		<td class="cell_field cell_right">
			<input type="text"   id="idtxtHacchuTen_<%=xMeisaiRowIdx%>" class="txt_100per txtNum" maxlength="6" value="<%= xHacchuTen %>">
			<input type="hidden" id="idhidHacchuTen_<%=xMeisaiRowIdx%>" value="<%= CLng(cfNullToZero(apstrMeisaiData(6, xDataIdx))) %>">
		</td>
		<td class="cell_field cell_right">
			<input type="text"   id="idtxtTeiryosu_<%=xMeisaiRowIdx%>" class="txt_100per txtNum" maxlength="6" value="<%= xTeiryosu %>">
			<input type="hidden" id="idhidTeiryosu_<%=xMeisaiRowIdx%>" value="<%= CLng(cfNullToZero(apstrMeisaiData(4, xDataIdx))) %>">
		</td>
		<td class="cell_field cell_right">
			<input type="text"   id="idtxtTekiseiZaikoSu_<%=xMeisaiRowIdx%>" class="txt_100per txtNum" maxlength="6" value="<%= xTekiseiZaikoSu %>">
			<input type="hidden" id="idhidTekiseiZaikoSu_<%=xMeisaiRowIdx%>" value="<%= CLng(cfNullToZero(apstrMeisaiData(7, xDataIdx))) %>">
		</td>
<!-- Rev 13.2.19により、コメントアウト
		<td class="cell_field cell_right">
			<input type="text"   id="idtxtTeiryoNissu_<%=xMeisaiRowIdx%>" name="txtTeiryoNissu_<%=xMeisaiRowIdx%>" class="txtNum7 left" maxlength="2" value="<%= xTeiryoNissu %>">
			<input type="hidden" id="idhidTeiryoNissu_<%=xMeisaiRowIdx%>" name="hidTeiryoNissu_<%=xMeisaiRowIdx%>" value="<%= CInt(cfNullToZero(apstrMeisaiData(5, xDataIdx))) %>">
		</td>
-->			<%'上記でコメントアウトしたため、仮でhidden項目として設定%>
			<input type="hidden" id="idtxtTeiryoNissu_<%=xMeisaiRowIdx%>" name="txtTeiryoNissu_<%=xMeisaiRowIdx%>" value="<%= xTeiryoNissu %>">
			<input type="hidden" id="idhidTeiryoNissu_<%=xMeisaiRowIdx%>" name="hidTeiryoNissu_<%=xMeisaiRowIdx%>" value="<%= CInt(cfNullToZero(apstrMeisaiData(5, xDataIdx))) %>">
	</tr>
<%
		xDataIdx = xDataIdx + 1
		xMeisaiRowIdx = xMeisaiRowIdx + 1
	Loop
	apintMeisaiRowIdx = xMeisaiRowIdx
%>
	</table>

<%' 隠し項目作成 %>
	<input type="hidden" id="idhidPhase" name="hidPhase"     value="<%= P_CON_PHASE_SEARCH %>">
	<input type="hidden" name="hidErrorCd"                   value="<%= apintErrorCd %>">
	<%' ■検索条件項目 %>
	<input type="hidden" name="hidSetteiTani"                value="<%= apintSetteiTani %>">
	<input type="hidden" name="hidSearchTime"                value="<%= apstrSearchTime %>">
	<input type="hidden" id="idhidCopySakiSetteiTani" name="hidCopySakiSetteiTani" value="<%= apintCopySakiSetteiTani %>">
	<input type="hidden" id="idhidCopySakiCd"         name="hidCopySakiCd"         value="<%= apintCopySakiCd %>">
	<input type="hidden" name="hidMeisaiHyojiKensu"          value="<%= apintHyojiKensu %>">
	<input type="hidden" name="hidMeisaiSelGyotai"           value="<%= apstrSelGyotai %>">
	<input type="hidden" name="hidMeisaiSelTenpo"            value="<%= apintSelTenpo %>">
	<input type="hidden" name="hidMeisaiSelHacchuBunrui"     value="<%= apstrSelHacchuBunrui %>">
	<input type="hidden" name="hidMeisaiSelShiire"           value="<%= apstrSelShiire %>">
	<input type="hidden" name="hidMeisaiSelDaiBunrui"        value="<%= apstrSelDaiBunrui %>">
	<input type="hidden" name="hidMeisaiSelChuBunrui"        value="<%= apstrSelChuBunrui %>">
	<input type="hidden" name="hidMeisaiSyokuzaiCd_From"     value="<%= apstrSyokuzaiCd_From %>">
	<input type="hidden" name="hidMeisaiSyokuzaiCd_To"       value="<%= apstrSyokuzaiCd_To %>">
	<input type="hidden" name="hidMeisaiSyokuzaiCodeType"    value="<%= apintSyokuzaiCodeType %>">
	<input type="hidden" name="hidMeisaiSyokuzaiName"        value="<%= apstrSyokuzaiName %>">
	<input type="hidden" name="hidMeisaiSettei"              value="<%= apintSettei %>">
	<%' ■ページ遷移用hidden %>
	<input type="hidden" id="idhidPageIndex"    name="hidPageIndex"    value="<%= apintPageIndex %>">
	<input type="hidden" id="idhidMeisaiRowIdx" name="hidMeisaiRowIdx" value="<%= apintMeisaiRowIdx %>">
	<%' ■ワークテーブル更新対象データ %>
	<% For xIdx = 0 To apintMeisaiRowIdx - 1 %>
	<input type="hidden" id="idhidUpdCode_<%=xIdx%>"           name="hidUpdCode_<%=xIdx%>">
	<input type="hidden" id="idhidUpdHacchuShienKbn_<%=xIdx%>" name="hidUpdHacchuShienKbn_<%=xIdx%>">
	<input type="hidden" id="idhidUpdHacchuTen_<%=xIdx%>"      name="hidUpdHacchuTen_<%=xIdx%>">
	<input type="hidden" id="idhidUpdTeiryosu_<%=xIdx%>"       name="hidUpdTeiryosu_<%=xIdx%>">
	<input type="hidden" id="idhidUpdTekiseiZaikoSu_<%=xIdx%>" name="hidUpdTekiseiZaikoSu_<%=xIdx%>">
	<input type="hidden" id="idhidUpdTeiryoNissu_<%=xIdx%>"    name="hidUpdTeiryoNissu_<%=xIdx%>">
	<% Next %>
	<input type="hidden" id="idhidUpdCnt"     name="hidUpdCnt">
	<input type="hidden" id="idhidHyojiPhase" name="hidHyojiPhase" value="<%= apintPhase%>">
	<%
	'セッションチェック用hidden
	Call csSessionCheck_hiddenHtml()
	%>
</form>
<%
End Sub 

Sub asMakeKensakuInfoHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成  by 井上
'*  　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
Dim xIdx
Dim xDivWidth
Dim xDivHeight
Dim xBackBtn
Dim xNextBtn
Dim xTotalPage

Dim xSetteiTani
Dim xSetteiTaniName
Dim xSettei
Dim xShokuzaiCd
Dim xShokuzaiNm
		
	'■ﾍﾟｰｼﾞ、次へ/前へﾎﾞﾀﾝ表示制御
	'---初期化
	xBackBtn = "hidden"
	xNextBtn = "hidden"

	'--- 総ページ数
	xTotalPage = (Clng(apintMeisaiDataCnt) + Clng(apintHyojiKensu)-1) \ Clng(apintHyojiKensu)
	'--- 先頭ﾃﾞｰﾀIndex
	apintP_Start_DataIdx = apintHyojiKensu * apintPageIndex
	'--- 末尾ﾃﾞｰﾀIndex
	apintP_End_DataIdx	 = apintHyojiKensu * apintPageIndex + (apintHyojiKensu - 1)
	
	'--- 現在の選択位置が0よりも大きい場合は、「前へ」を表示
	If 0 < apintPageIndex Then
		xBackBtn = "visible"
	End If
	
	'--- 現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
	If (apintPageIndex + 1) < xTotalPage Then
		xNextBtn = "visible"
	End If
	
	'--- 設定単位
	Select Case apintSetteiTani
	Case 1
		xSetteiTani     = P_CON_SETTEITANI_1
		xSetteiTaniName = ""
	Case 2
		xSetteiTani     = P_CON_SETTEITANI_2
		xSetteiTaniName = " （" & apstrSelGyotaiNm & "）"
	Case 3
		xSetteiTani     = P_CON_SETTEITANI_3
		xSetteiTaniName = " （" & apstrSelTenpoNm & "）"
	End Select

	'--- 設定
	Select Case apintSettei
	Case 1
		xSettei         = P_CON_SETTEI_1
	Case 2
		xSettei         = P_CON_SETTEI_2
	Case 3
		xSettei         = P_CON_SETTEI_3
	End Select

	'--- 食材CD
	If apintSyokuzaiCodeType = 0 Then
		If apstrSyokuzaiCd_From <> "" Then
			xShokuzaiCd = apstrSyokuzaiCd_From
		Else
			xShokuzaiCd = "指定無し"
		End If
	Else
		If apstrSyokuzaiCd_From <> "" Or apstrSyokuzaiCd_To <> "" Then
			xShokuzaiCd = apstrSyokuzaiCd_From & "～" & apstrSyokuzaiCd_To
		Else
			xShokuzaiCd = "指定無し"
		End If
	End If

	'--- 食材名称
	If apstrSyokuzaiName <> "" Then
		xShokuzaiNm = apstrSyokuzaiName
	Else
		xShokuzaiNm = "指定無し"
	End If
%>
	
<% If apintPhase = 0 Then %>
	<%' ■検索条件表示部■ %>
	<div class="divKensakuFrame" style="width:<%= P_CON_FRAME_MEISAI_WIDTH %>;">
		<table width="100%">
		<colgroup>
			<col width="60px">
			<col width="5px">
			<col width="220px">
			<col width="70px">
			<col width="5px">
			<col width="260px">
			<col width="auto">
		</colgroup>
		<tr>
			<td>設定単位</td>
			<td>：</td>
			<td><%= xSetteiTani & xSetteiTaniName%></td>
			<td>食材絞込み</td>
			<td>：</td>
			<td nowrap>発注分類 （<%= apstrSelHacchuBunruiNm %>）</td>
			<td>仕入先 （<%= apstrSelShiireNm %>）</td>
		</tr>
		<tr>
			<td>設定</td>
			<td>：</td>
			<td colspan="3"><%= xSettei %></td>
			<td nowrap>大分類 （<%= apstrSelDaiBunruiNm %>）</td>
			<td>中分類 （<%= apstrSelChuBunruiNm %>）</td>
		</tr>
		<tr>
			<td colspan="5"></td>
			<td nowrap>食材CD （<%= xShokuzaiCd %>）</td>
			<td>食材名称 （<%= xShokuzaiNm %>）</td>
		</tr>
		</table>
	</div>
<% Else %>
	<div class="divMessageFrame">
		<table>
		<tr>
			<td><span class="forMessage">※複写内容を確認し、更新ボタンを押下してください。</span></td>
		</tr>
		</table>
	</div>
<% End If %>
	<br>

	<%' ■明細ヘッダ部■ %>
	<table width="927px">
	<tr>
		<td class="cell_left" width="120px">
			<img src="<%= G_CON_IMG_BTN_SUB_PREV_DATA %>" class="img_button" id="btnPrevData" alt="前のデータ" onclick="asjBtnMovePage('0');" style="visibility:<%= xBackBtn %>">
		</td>
		<td width="687px">
			<table width="687px">
			<tr>
				<td class="cell_header cell_center" nowrap>
					件数：<%= apintMeisaiDataCnt %>件 (
					<select id="selPage" name="selPage" onchange="asjselPageChange(this.value);">
						<%For xIdx = 1 to xTotalPage%><option value="<%= xIdx %>" <%If xIdx = apintPageIndex + 1 Then%>selected<%End If%>><%= xIdx %></option>
						<%Next%>
					</select>
					/ <% = xTotalPage %>ページ）
				</td>
			</tr>
			</table>
		</td>
		<td class="cell_right" width="120px">
			<img src="<%= G_CON_IMG_BTN_SUB_NEXT_DATA %>" class="img_button" id="btnNextData" alt="次のデータ" onclick="asjBtnMovePage('1');" style="visibility:<%= xNextBtn %>">
		</td>
	</tr>
	</table>
<%
End Sub
%>

<%
Sub asErrorHTML(vErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: vErrCd(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成 by 井上
'************************************************************************
	Dim xMsg  'エラーメッセージ
	
	'エラー分別
	Select Case vErrCd
		Case SQL_DATA_NONE
			'「検索データはありませんでした」
			xMsg = MSG_INF007
		Case ELSE
			'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xMsg = MSG_ERR001
	End Select
	
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'HTML作成
%>
<form name="frmMeisaiErr">
	<table align="center" height="200px" width="100%">
	<tr valign="center">
		<td nowrap align="center">
			<span class="forMessage"><% = xMsg %></span>
		</td>
	</tr>
	</table>
	<input type="hidden" id="idhidMeisaiRowIdx" name="hidMeisaiRowIdx" value="0">
</form>  
<%
End Sub
%>