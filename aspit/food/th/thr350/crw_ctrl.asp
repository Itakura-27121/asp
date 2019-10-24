<!-- crw_ctrl.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->

<!--#INCLUDE FILE="../thr350/common_vbs.asp"-->
<!--#INCLUDE FILE="../thr350/crw_view.asp"-->
<!--#INCLUDE FILE="../thr350/crw_js.asp"-->
<%
'************************************************************************
'*  ファイル名	: crw_ctrl.asp
'*  機能概要	: レポートのプレビュー画面を作成
'*  備考		:
'*  更新履歴　　: Rev 12.2.2 新規作成 by 高木
'************************************************************************
'■ 変数宣言
Dim	apintHyojiKensu		'--- 表示件数
Dim apintTitleKbn		'--- ﾀｲﾄﾙ区分（1:発注書、2:仕掛書）
Dim apintNouhinKbn		'--- 納品日区分（0:単日指定、1:範囲指定）
Dim apstrNouhinFrom		'--- 納品日From
Dim apstrNouhinTo		'--- 納品日To
Dim apstrLinkItems		'--- 引継ぎ情報格納変数
Dim apstrAllLinkItems	'--- 全引継ぎ情報格納変数
Dim apintHaisoBmnFlg	'--- 配送部門かのﾌﾗｸﾞ（0:仕入先、1:配送部門）

Dim apintResult
Dim apintKensakuHoko	'--- 検索方向
Dim apintRcdNum			'--- 検索開始ﾚｺｰﾄﾞ位置
Dim aplngMeisaiDataCnt	'--- 明細ﾃﾞｰﾀ件数
Dim apstrMeisaiData()	'--- 明細ﾃﾞｰﾀ

	'--- セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End()
	End If

	'--- 主処理
	call asMain_crw
	
	'--- ｴﾗｰ処理
	If apstrMessage <> "" Then
		'--- 操作監視履歴(検索終了)
		If PG_KANSHI = "ON" Then
			Call cfSrchWriteEndLog(false, apstrCreateDate)
		End If
		Call asMake_MessageHtml(apstrMessage)
		Response.End()
	End If

	'--- JavaScript関数呼出
	call asCreateJavascript_crw				'--- crw_js.asp
	Call csChkChgVal("frmMeisai.chkSelect")	'--- ﾁｪｯｸﾎﾞｯｸｽ選択制御


Sub asMain_crw()
'************************************************************************
'*	関数名		: asMain_crw 
'*	機能概要	: メイン
'*	引数		: 無し
'*  戻り値		: 成功時:true / 失敗時:false
'*	備考		:
'*  更新履歴　　: Rev 12.2.2 新規作成 by 高木
'************************************************************************

On Error Resume Next

	'■変数初期値ｾｯﾄ
	apstrSessionID	= Session.SessionID
	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_SEARCH, P_CON_PHASE_PREVIEW
		apstrCreateDate		= cfSetDatetime()
		apintKensakuHoko	= 0
		apintRcdNum			= 0
		
    Case else	'--- P_CON_PHASE_CHANGEPAGE,P_CON_PHASE_SELECT_PREVIEW
		apstrCreateDate		= Trim(CStr(Request("hidCreateDate")))
		apintKensakuHoko	= Trim(CStr(Request("hidKensakuHoukou")))
		apintRcdNum			= Trim(CStr(Request("hidRcdNumber")))
	
	End Select
	apstrID				= Trim(Cstr(Session("PROCID")))
	apintFcKbn			= Right(Trim(CStr(SESSION("PROCID"))), 1)
	apstrUserId			= Session("LogonId")						'ﾛｸﾞｲﾝﾕｰｻﾞｰID
    apintTenpoKbn		= Session("Wk_ComType")
	apstrKitenDay		= Request("hidKitenDay")
	apintTenpoKbn		= Request("hidTenpoKubun")

	apstrKigyoCd		= Trim(CStr(Session("wk_ComCD")))
	apstrTenpoCd		= Trim(CStr(Request("hidTenpoCd")))
	apstrShiiresakiCd	= Clng(Right(Trim(CStr(Request("hidShiiresakiCd"))),8))
	apintHaisoBmnFlg	= Clng(Left(Trim(CStr(Request("hidShiiresakiCd"))),1))
	apstrHaisoPtnCd		= Trim(CStr(Request("hidHaisoPtnCd")))
	
	apintHyojiKensu		= Trim(CStr(Request("hidHyojiKensu")))
	apintTitleKbn		= Trim(CStr(Request("hidTitleKbn")))
	apintNouhinKbn		= Trim(CStr(Request("hidNouhinbiKbn")))
	apstrNouhinFrom		= Trim(CStr(Request("hidselYear_From"))) & "/" & Trim(CStr(Request("hidselMonth_From"))) & "/" & Trim(CStr(Request("hidselDay_From")))
	Select Case apintNouhinKbn
	Case 1		'--- 単日指定
		apstrNouhinTo	= apstrNouhinFrom
	Case Else	'--- 範囲指定
		apstrNouhinTo	= Trim(CStr(Request("hidselYear_To"))) & "/" & Trim(CStr(Request("hidselMonth_To"))) & "/" & Trim(CStr(Request("hidselDay_To")))
	End Select

	apstrLinkItems		= Trim(CStr(Request("hidItems")))
	apstrAllLinkItems	= Trim(CStr(Request("hidAllItems")))


	'--- DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "asMain(crw_ctrl.asp):" & err.Description
		Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
		Exit Sub
	End If

	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_CHANGEPAGE, P_CON_PHASE_SELECT_PREVIEW
    
		'--- 項目「選択フラグ」の更新処理
		If Not(afUpdateWorkData()) Then
			Call cfCloseDatabase
			Exit Sub
		End If

		Select Case Cint(Request("processing"))
		Case P_CON_PHASE_CHANGEPAGE
			
			'--- 明細リスト取得(ﾃﾞｰﾀ配列格納)
			If Not(afGetMeisaiData(aplngMeisaiDataCnt, apstrMeisaiData)) Then
				Call cfCloseDatabase
				Exit Sub
			End If
				
			'--- 明細表示
		    Call asCreateHtml_Meisai

			asMain_crw = true
			exit Sub

		End Select
		
	Case Else	'--- P_CON_PHASE_SEARCH,P_CON_PHASE_PREVIEW

		'--- 操作監視履歴に開始を記録
		If PG_KANSHI = "ON" Then
			Call cfSrchWriteLog(False, apstrCreateDate)
		End If

		'--- WKデータ作成
		If Not afInsertWorkData() Then
			Call cfCloseDatabase
			Exit Sub
		End If
		
	End Select
			
	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_SEARCH
			
		'--- 明細リスト取得(ﾃﾞｰﾀ配列格納)
		If Not(afGetMeisaiData(aplngMeisaiDataCnt, apstrMeisaiData)) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	
		'--- 操作監視履歴(検索終了)
		If PG_KANSHI = "ON" Then
			Call cfSrchWriteEndLog(false, apstrCreateDate)
		End If

		'--- 明細表示
        Call asCreateHtml_Meisai
        
    Case Else	'--- P_CON_PHASE_PREVIEW, P_CON_PHASE_SELECT_PREVIEW
    
	    '----------------------------------------------
	    '　レポート生成・表示処理実行
	    '----------------------------------------------
	    If Not afOpenRpt() Then
		    Call cfCloseDatabase
		    Exit Sub
	    End If

    End Select
	
	'DB接続解除
	Call cfCloseDatabase

End Sub
%>

<%
Function afInsertWorkData()
'************************************************************************
'*	関数名		: afInsertWorkData 
'*	機能概要	: ﾜｰｸﾃﾞｰﾀ作成処理
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xCnt
Dim xInsSql

	'戻り値初期化
	afInsertWorkData = False

	'--- DELETE
	xSql = ""
	xSql = xSql & " DELETE FROM SVH_発注書"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & " AND 企業CD = " & apstrKigyoCd
	
	'--- SQL実行
	If Not(cfExecSql(xSql)) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkData(crw_ctrl.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
		Exit Function
	End If

	'--- INSERT対象ﾃﾞｰﾀ取得のSQL文を取得する
	if Not(afCreateWKSql(xInsSql)) then
		exit function
	end if

	'--- INSERT
	xSql = ""
	xSql = xSql & " INSERT INTO SVH_発注書"
	xSql = xSql & " ("
	xSql = xSql & "     SESSIONID"
	xSql = xSql & "     ,作成日時"
	xSql = xSql & "     ,仕入先CD"
	xSql = xSql & "     ,仕入先名称"
	xSql = xSql & "     ,企業CD"
	xSql = xSql & "     ,企業名称"
	xSql = xSql & "     ,店舗CD"
	xSql = xSql & "     ,店舗名称"
	xSql = xSql & "     ,部門CD"
	xSql = xSql & "     ,部門名称"
	xSql = xSql & "     ,納品日"
	xSql = xSql & "     ,本部配送部門CD"
	xSql = xSql & "     ,商品名"
	xSql = xSql & "     ,規格"
	xSql = xSql & "     ,企業食材CD"
	xSql = xSql & "     ,業者食材CD"
	xSql = xSql & "     ,配送パターンCD"
	xSql = xSql & "     ,配送パターン名称"
	xSql = xSql & "     ,選択フラグ"
	xSql = xSql & "     ,入数"
	xSql = xSql & "     ,発注数量"
	xSql = xSql & "     ,発注単位"
	xSql = xSql & "     ,発注単位名"
	xSql = xSql & "     ,単価"
	xSql = xSql & "     ,金額"
	xSql = xSql & "     ,備考"
	xSql = xSql & " )"
	xSql = xSql & xInsSql
	Call asOutputDebugModeSqlLogTxt("afInsertWorkData(crw_ctrl.asp)",xSql)

	'--- SQL実行
	If Not(cfExecSql(xSql)) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkData(crw_ctrl.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
		Exit Function
	End If

	'正常終了
	afInsertWorkData = True

End Function
%>

<%
Function afCreateWKSql(ByRef rSql)
'************************************************************************
'*  関数名		: Function afCreateWKSql()
'*  機能概要	: SQL作成(PDFレポート/明細表示時、wkINSERT用ﾃﾞｰﾀの取得)
'*  引数		: rSql	:引継ぎSQL文
'*  戻り値		: 成功:True / 失敗:False
'*  備考		:
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
Dim xSql			    '検索SQL文
Dim xstrJoinSql			'帳票表示設定取得用:結合SQL
Dim xstrItemKigyoCD_L   '帳票表示設定取得用:企業CDL
Dim xstrItemKigyoNM_L   '帳票表示設定取得用:企業名称L
Dim xstrItemKigyoDisp_R '帳票表示設定取得用:企業R
Dim xstrItemTenpoNM     '帳票表示設定取得用:店舗名称

	afCreateWKSql = false

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(apstrKigyoCd, Session("wk_BrcCd"), apintTenpoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkData(crw_ctrl.asp):帳票表示設定取得エラー " & err.Description & "【SQL】" & xstrJoinSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
		Exit Function
	End If

	'SQL作成
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     '" & apstrSessionID & "'"
	xSql = xSql & "		,'" & apstrCreateDate & "'"
	xSql = xSql & " 	,WK_TBL.仕入先CD"
	xSql = xSql & " 	,WK_TBL.仕入先名称"
	xSql = xSql & " 	,WK_TBL.企業CD"
	xSql = xSql & "     ," & xstrItemKigyoNM_L   & " AS 企業名称"
	xSql = xSql & " 	,WK_TBL.店舗CD"
	xSql = xSql & "     ," & xstrItemTenpoNM & " AS 店舗名称"
	xSql = xSql & " 	,WK_TBL.部門CD"
	xSql = xSql & " 	,WK_TBL.部門名称"
	xSql = xSql & " 	,WK_TBL.納品日"
	xSql = xSql & " 	,WK_TBL.本部配送部門CD"
	xSql = xSql & " 	,WK_TBL.企業食材名称"
	xSql = xSql & " 	,WK_TBL.規格"
	xSql = xSql & " 	,WK_TBL.企業食材CD"
	xSql = xSql & " 	,WK_TBL.業者食材CD"
	xSql = xSql & " 	,ISNULL( WK_TBL.配送ﾊﾟﾀｰﾝCD , 0 )"
	xSql = xSql & "     ,ISNULL( M_配送Ptn.配送ﾊﾟﾀｰﾝ名称 , '基本配送' )"
	select case Cint(Request("processing"))
    Case P_CON_PHASE_SEARCH
		xSql = xSql & " ,0 AS 選択フラグ"
    Case P_CON_PHASE_PREVIEW
		xSql = xSql & " ,1 AS 選択フラグ"
	end select
	xSql = xSql & " 	,WK_TBL.発注入数"
	xSql = xSql & " 	,WK_TBL.発注数量"
	xSql = xSql & " 	,WK_TBL.発注単位"
	xSql = xSql & " 	,WK_TBL.単位名称"
	xSql = xSql & "     ,CASE WHEN"
	xSql = xSql & "     ("
	xSql = xSql & "         WK_TBL.FC区分 = 1"
	xSql = xSql & "         AND WK_TBL.配送部門CD = 0"
	xSql = xSql & "     )"
	xSql = xSql & "     OR"
	xSql = xSql & "     ("
	xSql = xSql & "         WK_配送.配送FC = 1"
	xSql = xSql & "         AND WK_TBL.配送部門CD <> 0"
	xSql = xSql & "     )"
	xSql = xSql & "     THEN"
	xSql = xSql & "     CASE"
	xSql = xSql & "     WHEN WK_TBL.新単価開始日 <= WK_TBL.納品日 THEN CASE"
	xSql = xSql & "     WK_TBL.店舗新単価適用区分"
	xSql = xSql & "     WHEN 0 THEN ROUND( WK_TBL.本部新売価 * ( 1 + WK_TBL.店舗旧売価 / 100 )* 100 , 0 ) / 100"
	xSql = xSql & "     WHEN 1 THEN WK_TBL.店舗新売価 + WK_TBL.本部新売価"
	xSql = xSql & "     ELSE"
	xSql = xSql & "     WK_TBL.店舗新売価"
	xSql = xSql & "     END"
	xSql = xSql & "     ELSE"
	xSql = xSql & "     CASE"
	xSql = xSql & "     WK_TBL.店舗旧単価適用区分"
	xSql = xSql & "     WHEN 0 THEN ROUND( WK_TBL.本部旧売価 * ( 1 + WK_TBL.店舗旧売価 / 100 )* 100 , 0 ) / 100"
	xSql = xSql & "     WHEN 1 THEN WK_TBL.店舗旧売価 + WK_TBL.本部旧売価"
	xSql = xSql & "     ELSE"
	xSql = xSql & "     WK_TBL.店舗旧売価"
	xSql = xSql & "     END"
	xSql = xSql & "     END"
	xSql = xSql & "     ELSE"
	xSql = xSql & "     CASE"
	xSql = xSql & "     WHEN WK_TBL.新単価開始日 <= WK_TBL.納品日 THEN WK_TBL.本部新売価"
	xSql = xSql & "     ELSE"
	xSql = xSql & "     WK_TBL.本部旧売価"
	xSql = xSql & "     END"
	xSql = xSql & "     END AS 店舗売価"
	xSql = xSql & " 	,WK_TBL.発注金額"
	xSql = xSql & "     ,ISNULL( H_ｺﾒﾝﾄ.備考 , '' )"
	'--- FROM
	xSql = xSql & " FROM"
	xSql = xSql & "     ("	
	xSql = xSql & "         SELECT"
	xSql = xSql & "     		WK_発注.仕入先CD"
	xSql = xSql & "     		,CASE WHEN WK_発注.仕入先CD = 0 THEN ISNULL( '（配送）' + M_店舗.店舗名称 , '' ) ELSE ISNULL( M_仕入先.仕入先略称 , '' ) END AS 仕入先名称"
	xSql = xSql & "     		,WK_発注.企業CD"
	xSql = xSql & "     		,WK_発注.店舗CD"
	xSql = xSql & "     		,WK_発注.部門CD"
	xSql = xSql & "             ,ISNULL( M_部門.部門名称 , '' ) AS 部門名称"
	xSql = xSql & "     		,WK_発注.納品日"
	xSql = xSql & "     		,WK_発注.本部配送部門CD"
	xSql = xSql & "             ,M_企業食材.企業食材名称"
	xSql = xSql & "             ,IsNull( M_業者企業食材_店舗.規格 , IsNull ( M_業者企業食材_地区.規格 , M_業者企業食材.規格 )) AS 規格"
	xSql = xSql & "             ,WK_発注.企業食材CD"
	xSql = xSql & "             ,IsNull( M_業者企業食材_店舗.業者食材CD , IsNull ( M_業者企業食材_地区.業者食材CD , M_業者企業食材.業者食材CD )) AS 業者食材CD"
	xSql = xSql & "             ,IsNull( M_業者企業食材_店舗.配送ﾊﾟﾀｰﾝCD , IsNull ( M_業者企業食材_地区.配送ﾊﾟﾀｰﾝCD , M_業者企業食材.配送ﾊﾟﾀｰﾝCD )) AS 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "             ,IsNull( M_業者企業食材_店舗.発注入数 , IsNull ( M_業者企業食材_地区.発注入数 , M_業者企業食材.発注入数 )) AS 発注入数"
	xSql = xSql & "     		,WK_発注.発注数量"
	xSql = xSql & "             ,IsNull( M_業者企業食材_店舗.発注単位 , IsNull ( M_業者企業食材_地区.発注単位 , M_業者企業食材.発注単位 )) AS 発注単位"
	xSql = xSql & "             ,IsNull( M_発注単位_店舗.単位名称 , IsNull ( M_発注単位_地区.単位名称 , M_発注単位.単位名称 )) AS 単位名称"
	xSql = xSql & "             ,WK_発注.発注金額"
	xSql = xSql & "             ,M_店舗.FC区分"
	xSql = xSql & "             ,CASE WHEN M_企業食材.配送区分 = 1 THEN IsNull( M_配送店舗設定.配送部門CD , 0 )"
	xSql = xSql & "             ELSE"
	xSql = xSql & "             M_企業食材.配送部門CD"
	xSql = xSql & "             END"
	xSql = xSql & "             配送部門CD"
	xSql = xSql & "             ,IsNull( M_業者企業食材_店舗.新単価開始日 , IsNull ( M_業者企業食材_地区.新単価開始日 , M_業者企業食材.新単価開始日 )) AS 新単価開始日"
	xSql = xSql & "             ,IsNull( M_業者企業食材_店舗.本部旧売価 , IsNull ( M_業者企業食材_地区.本部旧売価 , M_業者企業食材.本部旧売価 )) AS 本部旧売価"
	xSql = xSql & "             ,IsNull( M_業者企業食材_店舗.本部新売価 , IsNull ( M_業者企業食材_地区.本部新売価 , M_業者企業食材.本部新売価 )) AS 本部新売価"
	xSql = xSql & "             ,IsNull( M_業者企業食材_店舗.店舗旧売価 , IsNull ( M_業者企業食材_地区.店舗旧売価 , M_業者企業食材.店舗旧売価 )) AS 店舗旧売価"
	xSql = xSql & "             ,IsNull( M_業者企業食材_店舗.店舗新売価 , IsNull ( M_業者企業食材_地区.店舗新売価 , M_業者企業食材.店舗新売価 )) AS 店舗新売価"
	xSql = xSql & "             ,IsNull( M_業者企業食材_店舗.店舗旧単価適用区分 , IsNull ( M_業者企業食材_地区.店舗旧単価適用区分 , M_業者企業食材.店舗旧単価適用区分 )) AS 店舗旧単価適用区分"
	xSql = xSql & "             ,IsNull( M_業者企業食材_店舗.店舗新単価適用区分 , IsNull ( M_業者企業食材_地区.店舗新単価適用区分 , M_業者企業食材.店舗新単価適用区分 )) AS 店舗新単価適用区分"
	xSql = xSql & " 		FROM"
	xSql = xSql & "     		("
	xSql = xSql & "         		SELECT"
	xSql = xSql & "             		WK_H.仕入先CD"
	xSql = xSql & "             		,WK_H.本部配送部門CD"
	xSql = xSql & "             		,WK_H.企業CD"
	xSql = xSql & "             		,WK_H.店舗CD"
	xSql = xSql & "             		,WK_H.部門CD"
	xSql = xSql & "             		,WK_H.納品日"
	xSql = xSql & "             		,WK_H.企業食材CD"
	xSql = xSql & "             		,SUM(ISNULL(WK_H.発注数量, 0)) 発注数量"
	xSql = xSql & "             		,SUM(ISNULL(WK_H.発注金額, 0)) 発注金額"
	xSql = xSql & "         		FROM"
	xSql = xSql & "						("
	xSql = xSql & "     		            SELECT"
	xSql = xSql & "     		                仕入先CD"
	xSql = xSql & "								,本部配送部門CD"
	xSql = xSql & "     		                ,企業CD"
	xSql = xSql & "     		                ,店舗CD"
	xSql = xSql & "     				                ,部門CD"
	xSql = xSql & "     		                ,納品日"
	xSql = xSql & "     		                ,企業食材CD"
	xSql = xSql & "     		                ,発注数量"
	xSql = xSql & "     		                ,発注金額"
	xSql = xSql & "     		            FROM"
	xSql = xSql & "     		                H_発注F"
	xSql = xSql & "     		            WHERE"
	xSql = xSql & "             		            企業CD = " & apstrKigyoCd
	xSql = xSql & "		    					AND 発注数量 > 0" 
	if apstrShiiresakiCd <> "0" then
		if apintHaisoBmnFlg = 1 then
			xSql = xSql & "		    			AND 本部配送部門CD = " & apstrShiiresakiCd 
		else
			xSql = xSql & "		    			AND 仕入先CD = " & apstrShiiresakiCd 
		end if
	end if
	xSql = xSql & "                     		AND 納品日 BETWEEN '" & apstrNouhinFrom & "' AND '" & apstrNouhinTo & "'"
	xSql = xSql & "      		           	UNION"
	xSql = xSql & "      		           	ALL"
	xSql = xSql & "      		           	SELECT"
	xSql = xSql & "      		           		仕入先CD"
	xSql = xSql & "								,本部配送部門CD"
	xSql = xSql & "      		               	,企業CD"
	xSql = xSql & "      				       	,店舗CD"
	xSql = xSql & "	      		               ,部門CD"
	xSql = xSql & "	      		               ,納品日"
	xSql = xSql & "	      		               ,企業食材CD"
	xSql = xSql & "	      		               ,発注予定数量"
	xSql = xSql & "	      		               ,発注予定金額"
	xSql = xSql & "	      		           	FROM"
	xSql = xSql & "			                     H_発注予定F"
	xSql = xSql & "	               			WHERE"
	xSql = xSql & "	                        		企業CD = " & apstrKigyoCd
	xSql = xSql & "		    					AND 発注予定数量 > 0" 
	if apstrShiiresakiCd <> "0" then
		if apintHaisoBmnFlg = 1 then
			xSql = xSql & "		    			AND 本部配送部門CD = " & apstrShiiresakiCd 
		else
			xSql = xSql & "		    			AND 仕入先CD = " & apstrShiiresakiCd 
		end if
	end if
	xSql = xSql & "                     		AND 納品日 BETWEEN '" & apstrNouhinFrom & "' AND '" & apstrNouhinTo & "'"
	xSql = xSql & "             	    		AND 発注日 = ''"
	xSql = xSql & "						)"
	xSql = xSql & "						WK_H"
	'--- 	店舗絞込み
	xSql = xSql & "                 WHERE"
	xSql = xSql & "                         EXISTS"
	xSql = xSql & "                     ("
	xSql = xSql & "                         SELECT"
	xSql = xSql & "                             'X'"
	xSql = xSql & "                         FROM"
	xSql = xSql & "                             M_店舗"
	xSql = xSql & "                         WHERE"
	xSql = xSql & "                                 WK_H.企業CD = M_店舗.企業CD"
	xSql = xSql & "                             AND WK_H.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "                     )"
	xSql = xSql & "                     AND EXISTS"
	xSql = xSql & "                     ("
	xSql = xSql & "                         SELECT"
	xSql = xSql & "                             'X'"
	xSql = xSql & "                         FROM"
	xSql = xSql & "                             MT_店舗選択表示"
	xSql = xSql & "                         WHERE"
	xSql = xSql & "                                 ﾛｸﾞｵﾝ企業CD = " & apstrKigyoCd
	if apstrTenpoCd <> "0" then
		xSql = xSql & "                         AND 表示順 = " & apstrTenpoCd 
	end if
	xSql = xSql & "                             AND 表示切替日 >= '" & apstrKitenDay & "'"
	xSql = xSql & "                             AND WK_H.企業CD = MT_店舗選択表示.表示企業CD"
	xSql = xSql & "                             AND WK_H.店舗CD = MT_店舗選択表示.表示店舗CD"
	xSql = xSql & "                     )"
	xSql = xSql & "         		GROUP BY"
	xSql = xSql & "             		WK_H.仕入先CD"
	xSql = xSql & "             		,WK_H.本部配送部門CD"
	xSql = xSql & "             		,WK_H.企業CD"
	xSql = xSql & "             		,WK_H.店舗CD"
	xSql = xSql & "             		,WK_H.部門CD"
	xSql = xSql & "             		,WK_H.納品日"
	xSql = xSql & "             		,WK_H.企業食材CD"
	xSql = xSql & "     		)"
	xSql = xSql & "     		WK_発注"
	'---		JOIN
	xSql = xSql & "             LEFT JOIN"
	xSql = xSql & "             M_店舗"
	xSql = xSql & "             M_配送部門"
	xSql = xSql & "             ON"
	xSql = xSql & "                 WK_発注.企業CD = M_配送部門.企業CD"
	xSql = xSql & "             AND WK_発注.本部配送部門CD = M_配送部門.店舗CD"
	'---		JOIN
	xSql = xSql & "             LEFT JOIN"
	xSql = xSql & "             M_企業仕入先"
	xSql = xSql & "             M_仕入先"
	xSql = xSql & "             ON"
	xSql = xSql & "                 WK_発注.企業CD = M_仕入先.企業CD"
	xSql = xSql & "             AND WK_発注.仕入先CD = M_仕入先.仕入先CD"
	'---		JOIN
	xSql = xSql & "             LEFT JOIN"
	xSql = xSql & "             M_配送店舗設定"
	xSql = xSql & "             ON"
	xSql = xSql & "                 WK_発注.企業CD = M_配送店舗設定.企業CD"
	xSql = xSql & "             AND WK_発注.店舗CD = M_配送店舗設定.店舗CD"
	'---		JOIN
	xSql = xSql & "             LEFT JOIN"
	xSql = xSql & "             M_食材店舗単価"
	xSql = xSql & "             ON"
	xSql = xSql & "                 WK_発注.企業CD = M_食材店舗単価.企業CD"
	xSql = xSql & "             AND WK_発注.店舗CD = M_食材店舗単価.店舗CD"
	xSql = xSql & "             AND WK_発注.企業食材CD = M_食材店舗単価.企業食材CD"
	'---		JOIN
	xSql = xSql & "             LEFT JOIN"
	xSql = xSql & "             M_業者企業食材 AS M_業者企業食材_店舗"
	xSql = xSql & "             ON"
	xSql = xSql & "                 CASE"
	xSql = xSql & "             WHEN M_食材店舗単価.新仕入先開始日 <= WK_発注.納品日 THEN M_食材店舗単価.新食材ID"
	xSql = xSql & "             ELSE"
	xSql = xSql & "             M_食材店舗単価.旧食材ID"
	xSql = xSql & "             END = M_業者企業食材_店舗.食材ID"
	'---		JOIN
	xSql = xSql & "             LEFT JOIN"
	xSql = xSql & "             M_単位"
	xSql = xSql & "             M_発注単位_店舗"
	xSql = xSql & "             ON"
	xSql = xSql & "                 M_業者企業食材_店舗.発注単位 = CONVERT( Varchar , M_発注単位_店舗.単位CD )"
	'---		JOIN
	xSql = xSql & "             LEFT JOIN"
	xSql = xSql & "             M_店舗"
	xSql = xSql & "             ON"
	xSql = xSql & "                 WK_発注.企業CD = M_店舗.企業CD"
	xSql = xSql & "             AND WK_発注.店舗CD = M_店舗.店舗CD"
	'---		JOIN
	xSql = xSql & "             LEFT JOIN"
	xSql = xSql & "             M_部門"
	xSql = xSql & "             ON"
	xSql = xSql & "                 WK_発注.企業CD = M_部門.企業CD"
	xSql = xSql & "             AND WK_発注.店舗CD = M_部門.店舗CD"
	xSql = xSql & "             AND WK_発注.部門CD = M_部門.部門CD"
	'---		JOIN
	xSql = xSql & "             LEFT JOIN"
	xSql = xSql & "             M_食材地区単価"
	xSql = xSql & "             ON"
	xSql = xSql & "                 WK_発注.企業CD = M_食材地区単価.企業CD"
	xSql = xSql & "             AND WK_発注.企業食材CD = M_食材地区単価.企業食材CD"
	xSql = xSql & "             AND M_店舗.地区CD = M_食材地区単価.地区CD"
	'---		JOIN
	xSql = xSql & "             LEFT JOIN"
	xSql = xSql & "             M_業者企業食材 AS M_業者企業食材_地区"
	xSql = xSql & "             ON"
	xSql = xSql & "                 CASE"
	xSql = xSql & "             WHEN M_食材地区単価.新仕入先開始日 <= WK_発注.納品日 THEN M_食材地区単価.新食材ID"
	xSql = xSql & "             ELSE"
	xSql = xSql & "             M_食材地区単価.旧食材ID"
	xSql = xSql & "             END = M_業者企業食材_地区.食材ID"
	'---		JOIN
	xSql = xSql & "             LEFT JOIN"
	xSql = xSql & "             M_単位"
	xSql = xSql & "             M_発注単位_地区"
	xSql = xSql & "             ON"
	xSql = xSql & "                 M_業者企業食材_地区.発注単位 = CONVERT( Varchar , M_発注単位_地区.単位CD )"
	'---		JOIN
	xSql = xSql & "             LEFT JOIN"
	xSql = xSql & "             M_企業食材"
	xSql = xSql & "             ON"
	xSql = xSql & "                 WK_発注.企業CD = M_企業食材.企業CD"
	xSql = xSql & "             AND WK_発注.企業食材CD = M_企業食材.企業食材CD"
	'---		JOIN
	xSql = xSql & "             LEFT JOIN"
	xSql = xSql & "             M_業者企業食材"
	xSql = xSql & "             ON"
	xSql = xSql & "                 CASE"
	xSql = xSql & "             WHEN M_企業食材.新仕入先開始日 <= WK_発注.納品日 THEN M_企業食材.新食材ID"
	xSql = xSql & "             ELSE"
	xSql = xSql & "             M_企業食材.旧食材ID"
	xSql = xSql & "             END = M_業者企業食材.食材ID"
	'---		JOIN
	xSql = xSql & "             LEFT JOIN"
	xSql = xSql & "             M_単位"
	xSql = xSql & "             M_発注単位"
	xSql = xSql & "             ON"
	xSql = xSql & "                 M_業者企業食材.発注単位 = CONVERT( Varchar , M_発注単位.単位CD )"
	xSql = xSql & "     )"
	xSql = xSql & "     WK_TBL"
	'--- JOIN
	xSql = xSql & "     LEFT JOIN"
	xSql = xSql & "     ("
	xSql = xSql & "         SELECT"
	xSql = xSql & "             企業CD"
	xSql = xSql & "             ,店舗CD"
	xSql = xSql & "             ,FC区分 配送FC"
	xSql = xSql & "         FROM"
	xSql = xSql & "             M_店舗"
	xSql = xSql & "         WHERE"
	xSql = xSql & "                 店舗区分 = 2"
	xSql = xSql & "     )"
	xSql = xSql & "     WK_配送"
	xSql = xSql & "     ON"
	xSql = xSql & "         WK_TBL.企業CD = WK_配送.企業CD"
	xSql = xSql & "     AND WK_TBL.配送部門CD = WK_配送.店舗CD"
	'--- JOIN
	xSql = xSql & "     LEFT JOIN"
	xSql = xSql & "     M_仕入先配送ﾊﾟﾀｰﾝ"
	xSql = xSql & "     M_配送Ptn"
	xSql = xSql & "     ON"
	xSql = xSql & "         WK_TBL.仕入先CD = M_配送Ptn.仕入先CD"
	xSql = xSql & "     AND WK_TBL.企業CD = M_配送Ptn.企業CD"
	xSql = xSql & "     AND WK_TBL.配送ﾊﾟﾀｰﾝCD = M_配送Ptn.配送ﾊﾟﾀｰﾝCD"
	'--- JOIN
	xSql = xSql & "     LEFT JOIN"
	xSql = xSql & "     H_発注書コメント"
	xSql = xSql & "     H_ｺﾒﾝﾄ"
	xSql = xSql & "     ON"
	xSql = xSql & "         WK_TBL.仕入先CD = H_ｺﾒﾝﾄ.仕入先CD"
	xSql = xSql & "     AND WK_TBL.企業CD = H_ｺﾒﾝﾄ.企業CD"
	xSql = xSql & "     AND WK_TBL.店舗CD = H_ｺﾒﾝﾄ.店舗CD"
	xSql = xSql & "     AND WK_TBL.部門CD = H_ｺﾒﾝﾄ.部門CD"
	xSql = xSql & "     AND WK_TBL.納品日 = H_ｺﾒﾝﾄ.納品日"
	xSql = xSql & "     AND WK_TBL.配送ﾊﾟﾀｰﾝCD = H_ｺﾒﾝﾄ.配送パターンCD"
	'--- 帳票設定のJOIN
	xSql = xSql & xstrJoinSql
	'--- WHERE
	if apstrHaisoPtnCd <> "99999" then
		xSql = xSql & " WHERE"
		xSql = xSql & "         WK_TBL.配送ﾊﾟﾀｰﾝCD = " & apstrHaisoPtnCd
	end if

	rSql = xSql

	afCreateWKSql = true

End Function
%>

<%
Function afCreatePreviewSql(ByRef rSql)
'************************************************************************
'*  関数名		: Function afCreatePreviewSql()
'*  機能概要	: SQL作成(PDFレポート/明細表示時、wkINSERT用ﾃﾞｰﾀの取得)
'*  引数		: rSql	:引継ぎSQL文
'*  戻り値		: 成功:True / 失敗:False
'*  備考		:
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xResult

	afCreatePreviewSql = false

	xSql = ""
	xSql = xSql & " SELECT"
	select case Cint(Request("processing"))
    Case P_CON_PHASE_SEARCH, P_CON_PHASE_CHANGEPAGE
    '--- 検索実行、ﾍﾟｰｼﾞ遷移時
		xSql = xSql & "     仕入先CD"
		xSql = xSql & "     ,仕入先名称"
		xSql = xSql & "     ,企業CD"
		xSql = xSql & "     ,企業名称"
		xSql = xSql & "     ,店舗CD"
		xSql = xSql & "     ,店舗名称"
		xSql = xSql & "     ,部門CD"
		xSql = xSql & "     ,部門名称"
		xSql = xSql & "     ,納品日"
		xSql = xSql & "     ,配送パターンCD"
		xSql = xSql & "     ,配送パターン名称"
		xSql = xSql & "     ,選択フラグ"
		xSql = xSql & "     ,SUM(ISNULL(発注数量, 0))"
		xSql = xSql & "     ,SUM(ISNULL(金額, 0))"
		xSql = xSql & "     ,備考"
		xSql = xSql & "     ,本部配送部門CD"

    Case P_CON_PHASE_PREVIEW, P_CON_PHASE_SELECT_PREVIEW
    '--- プレビュー、選択データ出力時
''		xSql = xSql & "     *"
		xSql = xSql & "     SESSIONID"
		xSql = xSql & "     ,作成日時"
		xSql = xSql & "     ,CASE WHEN 仕入先CD = 0 THEN 本部配送部門CD ELSE 仕入先CD END AS 仕入先CD"
		xSql = xSql & "     ,仕入先名称"
		xSql = xSql & "     ,企業CD"
		xSql = xSql & "     ,企業名称"
		xSql = xSql & "     ,店舗CD"
		xSql = xSql & "     ,店舗名称"
		xSql = xSql & "     ,部門CD"
		xSql = xSql & "     ,部門名称"
		xSql = xSql & "     ,納品日"
		xSql = xSql & "     ,本部配送部門CD"
		xSql = xSql & "     ,商品名"
		xSql = xSql & "     ,規格"
		xSql = xSql & "     ,企業食材CD"
		xSql = xSql & "     ,業者食材CD"
		xSql = xSql & "     ,配送パターンCD"
		xSql = xSql & "     ,配送パターン名称"
		xSql = xSql & "     ,選択フラグ"
		xSql = xSql & "     ,入数"
		xSql = xSql & "     ,発注数量"
		xSql = xSql & "     ,発注単位"
		xSql = xSql & "     ,発注単位名"
		xSql = xSql & "     ,単価"
		xSql = xSql & "     ,金額"
		xSql = xSql & "     ,備考"
		xSql = xSql & "     ,RIGHT('00000000' + CONVERT(Varchar,仕入先CD), 8)"
		xSql = xSql & "      + RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
		xSql = xSql & "      + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4)"
		xSql = xSql & "      + RIGHT('0000' + CONVERT(Varchar,部門CD), 4)"
		xSql = xSql & "      + SUBSTRING(納品日,1,4)"
		xSql = xSql & "      + SUBSTRING(納品日,6,2)"
		xSql = xSql & "      + SUBSTRING(納品日,9,2)"
		xSql = xSql & "      + RIGHT('00000000' + CONVERT(Varchar,本部配送部門CD), 8)"
		xSql = xSql & "      AS 改ページキー"
	
	end select
	'--- FROM
	xSql = xSql & " FROM"
	xSql = xSql & "     SVH_発注書"
	'--- WHERE
	xSql = xSql & " WHERE"
	xSql = xSql & "			SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "     AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "     AND 企業CD = " & apstrKigyoCd
	select case Cint(Request("processing"))
    Case P_CON_PHASE_PREVIEW, P_CON_PHASE_SELECT_PREVIEW
    '--- プレビュー、選択データ出力時
		xSql = xSql & " AND 選択フラグ = 1"

    Case P_CON_PHASE_SEARCH, P_CON_PHASE_CHANGEPAGE
    '--- 検索実行、ﾍﾟｰｼﾞ遷移時

		'--- GROUP BY
		xSql = xSql & " GROUP BY"
		xSql = xSql & "     仕入先CD"
		xSql = xSql & "     ,仕入先名称"
		xSql = xSql & "     ,企業CD"
		xSql = xSql & "     ,企業名称"
		xSql = xSql & "     ,店舗CD"
		xSql = xSql & "     ,店舗名称"
		xSql = xSql & "     ,部門CD"
		xSql = xSql & "     ,部門名称"
		xSql = xSql & "     ,納品日"
		xSql = xSql & "     ,配送パターンCD"
		xSql = xSql & "     ,配送パターン名称"
		xSql = xSql & "     ,選択フラグ"
		xSql = xSql & "     ,備考"
		xSql = xSql & "     ,本部配送部門CD"

	end select
	'--- ORDER BY
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     本部配送部門CD"
	xSql = xSql & "     ,企業CD"
	xSql = xSql & "     ,仕入先CD"
	xSql = xSql & "     ,配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "     ,納品日"
	xSql = xSql & "     ,店舗CD"
	xSql = xSql & "     ,部門CD"
	
	rSql = xSql

	afCreatePreviewSql = True

End Function
%>

<%
Function afGetMeisaiData(ByRef rMeisaiDataCnt, ByRef rMeisaiData)
'************************************************************************
'*  関数名		: afGetMeisaiData
'*  機能概要	: 明細表示用データ取得
'*  引数		: rMeisaiDataCnt：検索結果レコード数
'*				: rMeisaiData	：結果が格納される配列
'*  戻り値		: True:成功、False:失敗
'*  備考		:
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xResult

	afGetMeisaiData = false
	
	xSql = ""

	'--- 明細リスト取得のSQL文作成
	if Not(afCreatePreviewSql(xSql)) then
		Call cfCloseDatabase
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetMeisaiData(crw_ctrl.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
		exit function
	end if
	Call asOutputDebugModeSqlLogTxt("afGetMeisaiData(crw_ctrl.asp)",xSql)
	
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	apintResult = cfMkSearchTbl(xSql, apintKensakuHoko, apintHyojiKensu, apintRcdNum, rMeisaiDataCnt, rMeisaiData, false)

	Select Case apintResult
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetMeisaiData(crw_ctrl.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error",apstrID)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF007
		rMeisaiDataCnt = 0
		Erase rMeisaiData
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetMeisaiData = True

End Function
%>

<%
Function afUpdateWorkData()
'************************************************************************
'*	関数名		: afUpdateWorkData 
'*	機能概要	: ﾜｰｸﾃﾞｰﾀ更新処理
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xCnt
Dim xWhereItem


	'戻り値初期化
	afUpdateWorkData = False
	
	xWhereItem = ""
	xWhereItem = xWhereItem & " REPLACE("
	xWhereItem = xWhereItem & "		 STR(仕入先CD,8)"
	xWhereItem = xWhereItem & "		+STR(企業CD,8)"
	xWhereItem = xWhereItem & "		+STR(店舗CD,4)"
	xWhereItem = xWhereItem & "		+STR(部門CD,4)"
	xWhereItem = xWhereItem & "		+STR(SUBSTRING(納品日,1,4)"
	xWhereItem = xWhereItem & "			+SUBSTRING(納品日,6,2)"
	xWhereItem = xWhereItem & "			+SUBSTRING(納品日,9,2),8)"
	xWhereItem = xWhereItem & "		+STR(配送ﾊﾟﾀｰﾝCD,4)"
	xWhereItem = xWhereItem & "		+STR(本部配送部門CD,8)"
	xWhereItem = xWhereItem & "		,' ',0)"

	'--- 表示データの「選択フラグ」を初期化
	xSql = ""
	xSql = xSql & " UPDATE SVH_発注書 SET"
	xSql = xSql & "		選択フラグ = 0"
	xSql = xSql & " WHERE"
	xSql = xSql & " 		SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "		AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "		AND " & xWhereItem & " IN (" & apstrAllLinkItems & ")"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkData①(crw_ctrl.asp)",xSql)
	
	'--- SQL実行
	If Not(cfExecSql(xSql)) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkData(crw_ctrl.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
		Exit Function
	End If

	'--- 表示データの「選択フラグ」ﾁｪｯｸ済みﾃﾞｰﾀを更新(ﾁｪｯｸ済みありの場合)
	If apstrLinkItems <> "" Then
		xSql = ""
		xSql = xSql & " UPDATE SVH_発注書 SET"
		xSql = xSql & "		選択フラグ = 1"
		xSql = xSql & " WHERE"
		xSql = xSql & " 		SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "		AND 作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "		AND " & xWhereItem & " IN (" & apstrLinkItems & ")"
		Call asOutputDebugModeSqlLogTxt("afUpdateWorkData②(crw_ctrl.asp)",xSql)
	
		'--- SQL実行
		If Not(cfExecSql(xSql)) Then
			apstrMessage = MSG_ERR001
			apstrDetail = "afUpdateWorkData(crw_ctrl.asp):" & err.Description & "【SQL】" & xSql
			Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
			Exit Function
		End If
	End If

	'正常終了
	afUpdateWorkData = True

End Function
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名		: afOpenRpt
'*  機能概要	: レポート表示
'*  引数		: なし 
'*  戻り値		: true : 成功  false : 失敗
'*  備考		:
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xobjSvf		'帳票エンジン
Dim fName
Dim bRunSuccess
Dim iWhichRpt

On Error Resume Next
	
	afOpenRpt = False
	
	xSql = ""
	
	'--- 明細リスト取得のSQL文作成
	if Not(afCreatePreviewSql(xSql)) then
		Call cfCloseDatabase
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetMeisaiData(crw_ctrl.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
		exit function
	end if
	Call asOutputDebugModeSqlLogTxt("afOpenRpt(crw_ctrl.asp)",xSql)
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			apstrMessage = MSG_ERR001
			apstrDetail = "afOpenRpt(crw_ctrl.asp):" & err.Description & "【SQL】" & xSql
			Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apstrMessage = MSG_INF007

			Select Case Cint(Request("processing"))
			Case P_CON_PHASE_SELECT_PREVIEW
			%>
				<script type="text/javascript">
				<!--
					alert("一つ以上選択してください。")
				//-->
				</script>
			<%
				Response.End
			end select
			
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = apstrID & ".xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'直接設定(帳票タイトル)
	If apintTitleKbn = "1" Then
		xobjSvf.AddItemAssign "帳票タイトル" , "発注書"
	Else
		xobjSvf.AddItemAssign "帳票タイトル" , "仕掛書"
	End If

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(false, apstrCreateDate)
	End If
		
	'----------------------------------------------
	'画面出力準備(エラーメッセージ用)
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script type="text/javascript">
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
			SubPdfWin = window.open('../thr350/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
		//-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenRpt = True
End Function
%>
