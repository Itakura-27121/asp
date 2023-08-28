<!-- download_Control.asp -->
<%
	Response.Charset = "Shift_JIS"
	
'===============================================
'====										====
'====		ダウンロード条件入力用変数		====
'====										====
'===============================================
	'■変数宣言
	'企業設定値
	
	Dim aparrJyoken_EigyosyoTbl()	'--- 営業所ﾃﾞｰﾀ
	Dim aparrJyoken_EigyosyoCnt		'--- 営業所ﾃﾞｰﾀ

	'DLパターン配列
	'	列0 : ﾊﾟﾀｰﾝCD
	'	列1 : ﾊﾟﾀｰﾝ名称
	'	列2 : DLﾌｧｲﾙ名
	Dim aparrJyoken_DLPatternTbl()
	Dim apintJyoken_DLPatternCnt

'===============================================
'====										====
'====		ダウンロード実行処理用変数		====
'====										====
'===============================================
	'■変数宣言
	Dim agstrDownload_SessionId
	Dim agstrDownload_CreateDate
	Dim agstrDownload_TargetDateFrom
	Dim agstrDownload_TargetDateTo
%>

<%
'===============================================
'====										====
'====		ダウンロード条件入力用関数		====
'====										====
'===============================================


Function afGetShiiresakiInitialVal()
'************************************************************************
'*  関数名　　: Function afGetShiiresakiInitialVal() 
'*  機能概要　: ダウンロードパターンのリストを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*	更新履歴　: Rev 11.11.14 新規作成 by 高木
'*	        　: Rev 12.8.17  不正型変換対応 by 土井
'************************************************************************
Dim xSql
Dim xTempTbl()
Dim xTempCnt
	
	afGetShiiresakiInitialVal = False
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "		仕入先CD"
	xSql = xSql & "		,営業所CD"
	xSql = xSql & " FROM"
	xSql = xSql & "		M_仕入先営業所"
	xSql = xSql & " WHERE"
	xSql = xSql & "			仕入先CD = " & Session("WK_ComCd")
	xSql = xSql & " ORDER BY"
	xSql = xSql & "		仕入先CD"
	xSql = xSql & "		,営業所CD"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetShiiresakiInitialVal(default_Control.asp):" & err.description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apstrMessage = MSG_ERR001
			Exit Function
		Case SQL_DATA_NONE
			'Rev 12.8.17
			'apstrSelEigyosyoIniVal = cfZeroFmt(CDbl(Session("WK_ComCd"), 8)) & "0000"
			apstrSelEigyosyoIniVal = cfZeroFmt(CLng(Session("WK_ComCd")), 8) & "0000"
		Case SQL_SUCCESS
			'Rev 12.8.17
			'apstrSelEigyosyoIniVal = cfZeroFmt(CDbl(xTempTbl(0, 0)), 8) & cfZeroFmt(CInt(xTempTbl(1, 0)), 4)
			apstrSelEigyosyoIniVal = cfZeroFmt(CLng(xTempTbl(0, 0)), 8) & cfZeroFmt(CInt(xTempTbl(1, 0)), 4)
	End Select

	'正常終了
	afGetShiiresakiInitialVal = True
	
End Function
%>

<%
Function afGetDLPatternList()
'************************************************************************
'*  関数名　　: Function afGetDLPatternList() 
'*  機能概要　: ダウンロードパターンのリストを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*	更新履歴　: Rev 11.11.14 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xTempCnt
	
	afGetDLPatternList = False
	
	xSql = ""

	'ダウンロードパターンを取得
	If CStr(Session("wk_ComType")) = CON_SIIRE Then
	'--- 仕入先	

		xSql = xSql & " SELECT * FROM ("
		'--- 営業所なしﾃﾞｰﾀ
		xSql = xSql & " SELECT M_卸在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.DLﾌｧｲﾙ名"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.区分"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.企業CD"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.企業区分"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.DL対象"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.表示順"
		xSql = xSql & "   FROM M_卸在庫DLﾊﾟﾀｰﾝ"
		xSql = xSql & "  WHERE 企業CD IN (0, " & Session("WK_ComCd") & ")"
		xSql = xSql & "    AND 企業区分 IN (0, " & Session("wk_ComType") & ")"
		xSql = xSql & "    AND DL対象 = 0"
		xSql = xSql & "  UNION ALL"
		'--- 営業所ﾃﾞｰﾀ
		xSql = xSql & " SELECT M_卸在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.DLﾌｧｲﾙ名"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.区分"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.企業CD"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.企業区分"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.DL対象"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.表示順"
		xSql = xSql & "   FROM M_卸在庫DLﾊﾟﾀｰﾝ"
		xSql = xSql & "  WHERE 企業CD = " & Session("WK_ComCd")
		xSql = xSql & "   AND 店舗CD = " & Session("WK_BrcCd")
		xSql = xSql & "   AND 企業区分 = " & Session("wk_ComType")
		xSql = xSql & "   AND DL対象 = 1"
		xSql = xSql & " ) M_卸在庫DLﾊﾟﾀｰﾝ"
	Else
	'--- 本部・店舗

		xSql = xSql & " SELECT * FROM ("
		'--- 本部ﾃﾞｰﾀ
		xSql = xSql & " SELECT M_卸在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.DLﾌｧｲﾙ名"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.区分"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.企業CD"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.企業区分"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.DL対象"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.表示順"
		xSql = xSql & "   FROM M_卸在庫DLﾊﾟﾀｰﾝ"
		xSql = xSql & "  WHERE 企業CD IN (0, " & Session("WK_ComCd") & ")"
		xSql = xSql & "    AND 企業区分 IN (0, 3)"' & Session("wk_ComType")
		xSql = xSql & "    AND DL対象 = 0"
		xSql = xSql & "  UNION ALL"
		'--- 店舗ﾃﾞｰﾀ
		xSql = xSql & " SELECT M_卸在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.DLﾌｧｲﾙ名"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.区分"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.企業CD"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.企業区分"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.DL対象"
		xSql = xSql & "      , M_卸在庫DLﾊﾟﾀｰﾝ.表示順"
		xSql = xSql & "   FROM M_卸在庫DLﾊﾟﾀｰﾝ"
		xSql = xSql & "  WHERE 企業CD = " & Session("WK_ComCd")
		xSql = xSql & "   AND 店舗CD = " & Session("WK_BrcCd")
		xSql = xSql & "   AND 企業区分 = " & Session("wk_ComType")
		xSql = xSql & "   AND DL対象 = 1"
		xSql = xSql & " ) M_卸在庫DLﾊﾟﾀｰﾝ"
		
	End If

	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_卸在庫DLﾊﾟﾀｰﾝ.企業CD DESC"
	xSql = xSql & "     , M_卸在庫DLﾊﾟﾀｰﾝ.DL対象 DESC"
	xSql = xSql & "     , M_卸在庫DLﾊﾟﾀｰﾝ.表示順"
	xSql = xSql & "     , M_卸在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	Call asOutputDebugModeSqlLogTxt("afGetDLPatternList(download_Control.asp)", xSql)

	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintJyoken_DLPatternCnt, aparrJyoken_DLPatternTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDLPatternList(default_Control.asp):" & err.description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apstrMessage = MSG_ERR001
			Exit Function
	End Select

	'パターンの存在チェック
	If apintJyoken_DLPatternCnt = 0 Then
		apstrMessage = Replace(MSG_INF005, "{0}", "卸在庫DLパターン")
		Exit Function
	End If
	
	'--- DLﾊﾟﾀｰﾝ区分の初期値取得
	apintDLPatternKbn = aparrJyoken_DLPatternTbl(3, 0)

	'正常終了
	afGetDLPatternList = True
	
End Function
%>

<%
'===============================================
'====										====
'====		ダウンロード実行処理用関数		====
'====										====
'===============================================

Function afInsertDLJyokenToWorkTable()
'************************************************************************
'*  関数名　　: Function afInsertDLJyokenToWorkTable() 
'*  機能概要　: 検索条件をワークテーブルに登録する
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*	更新履歴　: Rev 11.11.14 新規作成 by 高木
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xintShimeDay		'締日
	Dim xintGatsudoFlag		'月度フラグ
	Dim xintShimeDayPA		'締日(PA)
	Dim xintGatsudoFlagPA	'月度フラグ(PA)
	Dim xstrStartDatePA		'範囲開始日(PA)
	Dim xstrEndDatePA		'範囲終了日(PA)
	
On Error Resume Next
	
	afInsertDLJyokenToWorkTable = False
	
	'ワーク登録キーを取得
	agstrDownload_SessionId = Session.SessionID
	agstrDownload_CreateDate = cfSetDatetime()
	

	'-----------------------------------------------
	' WH_卸在庫実績DL抽出条件にデータ登録
	'-----------------------------------------------
	'////////////// 削除 //////////////
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WH_卸在庫実績DL抽出条件"
	xSql = xSql & " WHERE SESSIONID = '" & agstrDownload_SessionId & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrDownload_CreateDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afInsertDLJyokenToWorkTable(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		apstrMessage = MSG_ERR001
		Exit Function
	End If
	'////////////// 登録 //////////////
	xSql = ""
	xSql = xSql & "INSERT INTO WH_卸在庫実績DL抽出条件"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業区分"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 選択企業CD"
	xSql = xSql & "     , DL企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 営業所CD"
	xSql = xSql & "     , 食材大分類"
	xSql = xSql & "     , 食材CD"
	xSql = xSql & "     , 食材CD条件"
	xSql = xSql & "     , 食材名"
	xSql = xSql & "     , 食材名条件"
	xSql = xSql & "     , 出力条件1"
	xSql = xSql & "     , 出力条件2"
	xSql = xSql & "     , 出力条件3"
	xSql = xSql & "     , 基点日From"
	xSql = xSql & "     , 基点日To"
	xSql = xSql & "     , 条件選択"
	xSql = xSql & "     , [％指定日付]"
	xSql = xSql & "     , [％指定From]"
	xSql = xSql & "     , [％指定To]"
	xSql = xSql & "     , 期間指定From"
	xSql = xSql & "     , 期間指定To"
	xSql = xSql & "     , 賞味期限From"
	xSql = xSql & "     , 賞味期限To"
	xSql = xSql & "     , ﾛｯﾄ番号From"
	xSql = xSql & "     , ﾛｯﾄ番号To"
	xSql = xSql & "     , 入出庫日From"
	xSql = xSql & "     , 入出庫日To"
	xSql = xSql & "     , 入出庫区分"
	xSql = xSql & "     , 入出庫区分詳細"
	xSql = xSql & "     , DLﾊﾟﾀｰﾝCD"
	xSql = xSql & "     , DLﾌｧｲﾙ名"
	xSql = xSql & "     , 圧縮形式"
	xSql = xSql & "     ) "
	xSql = xSql & "VALUES "
	xSql = xSql & "     ( '" & agstrDownload_SessionId & "'"	'--- SESSIONID
	xSql = xSql & "     , '" & agstrDownload_CreateDate & "'"	'--- 作成日時
	xSql = xSql & "     , " & Session("wk_ComType")				'--- 企業区分
	xSql = xSql & "     , " & Session("wk_ComCd")				'--- 企業CD
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then				'--- 選択企業CD
	'--- 仕入先ﾛｸﾞｲﾝ時
		xSql = xSql & "	, " & apSelKigyoList
	Else
	'--- 企業本部・店舗ﾛｸﾞｲﾝ時
		xSql = xSql & "	, " & CDbl(apSelShiireList)
	End If
	xSql = xSql & "     , " & CDbl(Left(Trim(CStr(Request("selDLPattern"))), 8))	'--- DL企業CD
	xSql = xSql & "     , " & Session("wk_BrcCd")									'--- 店舗CD
	xSql = xSql & "		, " & CInt(Right(apSelEigyosyoList, 4))						'--- 営業所CD
	xSql = xSql & "		, " & Right(apstrSelDaiBunrui, 4)							'--- 食材大分類
	xSql = xSql & "		, '" & Trim(CStr(Request("txtSyokuzaiCd"))) & "'"			'--- 食材CD
	xSql = xSql & "		, " & Trim(CStr(Request("rdoSyokuzaiCD")))					'--- 食材CD条件
	xSql = xSql & "		, '" & Trim(CStr(Request("txtSyokuzaiNm"))) & "'"			'--- 食材名
	xSql = xSql & "		, " & Trim(CStr(Request("rdoSyokuzaiNm")))					'--- 食材名条件
	If apintDLPatternKbn = "2" Then													'--- 出力条件1
	'---【DLﾊﾟﾀｰﾝ区分：入出庫区分】の場合初期値ｾｯﾄ
		xSql = xSql & "	, 1"
	Else
		xSql = xSql & "	, " & Trim(CStr(Request("rdoOutputJyoken")))
	End If
	If Trim(CStr(Request("chkOutputJyoken_1"))) = "1" Then							'--- 出力条件2
		xSql = xSql & "	, " & Trim(CStr(Request("chkOutputJyoken_1")))				
	Else
		xSql = xSql & "	, 0"	
	End If
	If Trim(CStr(Request("chkOutputJyoken_2"))) = "1" Then							'--- 出力条件3
		xSql = xSql & "	, " & Trim(CStr(Request("chkOutputJyoken_2")))				
	Else
		xSql = xSql & "	, 0"	
	End If
	xSql = xSql & "		, '" & Trim(CStr(Request("selBase_Year_From"))) & "/" & Trim(CStr(Request("selBase_Month_From"))) & "/" & Trim(CStr(Request("selBase_Day_From"))) & "'"
																					'--- 基点日From
	If apintDLPatternKbn <> "0" Or Trim(CStr(Request("selBase_Year_To"))) = "" Then	'--- 基点日To
	'---【DLﾊﾟﾀｰﾝ区分：賞味期限、入出庫区分】の場合初期値ｾｯﾄ
		xSql = xSql & "	, '9999/99/99'"
	Else
		xSql = xSql & "	, '" & Trim(CStr(Request("selBase_Year_To"))) &   "/" & Trim(CStr(Request("selBase_Month_To"))) &   "/" & Trim(CStr(Request("selBase_Day_To"))) & "'"
	End If
	If apintDLPatternKbn = "2" Then													'--- 条件選択
	'---【DLﾊﾟﾀｰﾝ区分：入出庫区分】の場合初期値ｾｯﾄ
		xSql = xSql & "	, 1"
	Else
		xSql = xSql & "	, " & Trim(CStr(Request("rdoAlertJyoken")))
	End If
	If apintDLPatternKbn = "2" Or Trim(CStr(Request("selPer_Year"))) = "" Then		'--- [％指定日付]
	'---【DLﾊﾟﾀｰﾝ区分：入出庫区分】の場合初期値ｾｯﾄ
		xSql = xSql & "	, ''"	
	Else
		xSql = xSql & "	, '" & Trim(CStr(Request("selPer_Year"))) & "/" & Trim(CStr(Request("selPer_Month"))) & "/" & Trim(CStr(Request("selPer_Day"))) & "'"
	End If
	If apintDLPatternKbn = "2" Or Trim(CStr(Request("txtPercentFrom"))) = "" Then	'--- [％指定From]
	'---【DLﾊﾟﾀｰﾝ区分：入出庫区分】の場合初期値ｾｯﾄ
		xSql = xSql & "	, 0"
	Else
		xSql = xSql & "	, " & Trim(CStr(Request("txtPercentFrom")))
	End If
	If apintDLPatternKbn = "2" Or  Trim(CStr(Request("txtPercentTo"))) = "" Then	'--- [％指定To]
	'---【DLﾊﾟﾀｰﾝ区分：入出庫区分】の場合初期値ｾｯﾄ
		xSql = xSql & "	, 0"
	Else
		xSql = xSql & "	, " & Trim(CStr(Request("txtPercentTo")))
	End If
	If apintDLPatternKbn = "2" Or Trim(CStr(Request("selKikanY_From"))) = "" Then	'--- 期間指定From
	'---【DLﾊﾟﾀｰﾝ区分：入出庫区分】の場合初期値ｾｯﾄ
		xSql = xSql & "	, '0000/00/00'"
	Else
		xSql = xSql & "	, '" & Trim(CStr(Request("selKikanY_From"))) & "/" & Trim(CStr(Request("selKikanM_From"))) & "/" & Trim(CStr(Request("selKikanD_From"))) & "'"
	End If
	If apintDLPatternKbn = "2" Or Trim(CStr(Request("selKikanY_To"))) = "" Then		'--- 期間指定To
	'---【DLﾊﾟﾀｰﾝ区分：入出庫区分】の場合初期値ｾｯﾄ
		xSql = xSql & "	, '9999/99/99'"
	Else
		xSql = xSql & "	, '" & Trim(CStr(Request("selKikanY_To"))) & "/" & Trim(CStr(Request("selKikanM_To"))) & "/" & Trim(CStr(Request("selKikanD_To"))) & "'"
	End If
	If Trim(CStr(Request("selSyoumikigenYear_From"))) = "" Then						'--- 賞味期限From
		xSql = xSql & "	, '0000/00/00'"
	Else
		xSql = xSql & "	, '" & Trim(CStr(Request("selSyoumikigenYear_From"))) & "/" & Trim(CStr(Request("selSyoumikigenMonth_From"))) & "/" & Trim(CStr(Request("selSyoumikigenDay_From"))) & "'"
	End If
	If Trim(CStr(Request("selSyoumikigenYear_To"))) = "" Then						'--- 賞味期限To
		xSql = xSql & "	, '9999/99/99'"
	Else
		xSql = xSql & "	, '" & Trim(CStr(Request("selSyoumikigenYear_To"))) & "/" & Trim(CStr(Request("selSyoumikigenMonth_To"))) & "/" & Trim(CStr(Request("selSyoumikigenDay_To"))) & "'"
	End If
	xSql = xSql & "		, '" & Trim(CStr(Request("txtLotNum_From"))) & "'"			'--- ﾛｯﾄ番号From
	If apintrdoLotNum = 1 Then														'--- ﾛｯﾄ番号To
	'--- 値指定の場合From値をToにｾｯﾄ	
		xSql = xSql & "		, '" & Trim(CStr(Request("txtLotNum_From"))) & "'"			
	Else
		xSql = xSql & "		, '" & Trim(CStr(Request("txtLotNum_To"))) & "'"			
	End If
	If apintDLPatternKbn = "0" Or Trim(CStr(Request("selNyushukkoYear_From"))) = "" Then	'--- 入出庫日From
	'---【DLﾊﾟﾀｰﾝ区分：食材】の場合初期値ｾｯﾄ
		xSql = xSql & "	, '0000/00/00'"
	Else
		xSql = xSql & "	, '" & Trim(CStr(Request("selNyushukkoYear_From"))) & "/" & Trim(CStr(Request("selNyushukkoMonth_From"))) & "/" & Trim(CStr(Request("selNyushukkoDay_From"))) & "'"
	End If
	If apintDLPatternKbn = "0" Or Trim(CStr(Request("selNyushukkoYear_To"))) = "" Then		'--- 入出庫日To
	'---【DLﾊﾟﾀｰﾝ区分：食材】の場合初期値ｾｯﾄ
		xSql = xSql & "	, '9999/99/99'"
	Else
		xSql = xSql & "	, '" & Trim(CStr(Request("selNyushukkoYear_To"))) & "/" & Trim(CStr(Request("selNyushukkoMonth_To"))) & "/" & Trim(CStr(Request("selNyushukkoDay_To"))) & "'"
	End If
Dim xKbn
Dim xKbnDetail
	Call afGetInsertData_NyushukkoKbn(xKbn, xKbnDetail)
	xSql = xSql & "		, '" & xKbn & "'"											'--- 入出庫区分
	xSql = xSql & "		, " & xKbnDetail											'--- 入出庫区分詳細
	xSql = xSql & "		, " & Cint(Mid(Trim(CStr(Request("selDLPattern"))), 9, 4))	'--- DLﾊﾟﾀｰﾝCD
	If Trim(CStr(Request("txtDlFileName"))) <> "" Then								'--- DLﾌｧｲﾙ名
		xSql = xSql & "	, '" & Trim(CStr(Request("txtDlFileName"))) & "'"
	Else
		xSql = xSql & "	, '" & Trim(CStr(Request("hidDlFileName_" & Trim(CStr(Request("selDLPattern")))))) & "'"
	End If
	xSql = xSql & "		, " & Trim(CStr(Request("rdoArchiveType")))					'--- 圧縮形式
	xSql = xSql & "     ) "

	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afInsertDLJyokenToWorkTable(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		apstrMessage = MSG_ERR001
		Exit Function
	End If
	
	'正常終了
	afInsertDLJyokenToWorkTable = True
	
End Function
%>

<%
Function afExecuteBatch()
'************************************************************************
'*  関数名　　: Function afExecuteBatch() 
'*  版数　　　: 001
'*  機能概要　: バッチ処理を実行する
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*	更新履歴　: Rev 11.11.14 新規作成 by 高木
'************************************************************************
	Dim xSql
	Dim xWshShell
	Dim xExe
	
On Error Resume Next
	
	afExecuteBatch = False
	
	'--------------------------------------------------
	' 処理状況ワークを作成
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO WT_処理状況2"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 処理率"
	xSql = xSql & "     , ﾌｧｲﾙ名"
	xSql = xSql & "     , 保存先ﾊﾟｽ"
	xSql = xSql & "     ) "
	xSql = xSql & "VALUES "
	xSql = xSql & "     ( '" & agstrDownload_SessionId & "'"
	xSql = xSql & "     , '" & agstrDownload_CreateDate & "'"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     ) "
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afExecuteBatch(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		apstrMessage = MSG_ERR001
		Exit Function
	End If
	
	'--------------------------------------------------
	' バッチ処理EXEを実行
	'--------------------------------------------------
	xExe = ""
	'★exeをSRC直下から個別フォルダに移動させ、以下の呼び出しパスを修正すること★
	xExe = xExe & SERVER_EXEPATH & "THP340.exe"
	xExe = xExe & " """ & agstrDownload_SessionId & """"
	xExe = xExe & " """ & agstrDownload_CreateDate & """"
	Call asOutputDebugModeSqlLogTxt("afExecuteBatch(download_Control.asp)", xExe)

	'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afExecuteBatch(download_Control.asp):" & err.Description, "Error", Session("PROCID"))
		apstrMessage = MSG_ERR001
		Exit Function
	End If
	
	'正常終了
	afExecuteBatch = True
	
End Function
%>

<%

'===============================================
'====										====
'====		表示文字列取得処理用関数		====
'====										====
'===============================================


Function afGetDispInfo_Shiire()
'************************************************************************
'*  関数名		: Function afGetDispInfo_Shiire()
'*  機能概要	: 仕入先の表示文字列取得
'*  引数		: 
'*  戻り値		: 取得文字列
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************
Dim xSql
Dim xTempCnt
Dim xTempTbl()
	
	afGetDispInfo_Shiire = ""
	
	If apSelShiireList = "0" Then
		afGetDispInfo_Shiire = "選択無し"
	Else
		xSql = ""
		xSql = xSql & "SELECT 仕入先略称"
		xSql = xSql & "  FROM M_企業仕入先"
		xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCd")
		xSql = xSql & "   AND 仕入先CD = " & CDbl(apSelShiireList)

		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_SUCCESS
			afGetDispInfo_Shiire = Trim(CStr(xTempTbl(0, 0)))
		End Select
	End If

End Function

Function afGetDispInfo_Kigyo()
'************************************************************************
'*  関数名		: Function afGetDispInfo_Kigyo()
'*  機能概要	: 企業の表示文字列取得
'*  引数		: 
'*  戻り値		: 取得文字列
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************
Dim xSql
Dim xTempCnt
Dim xTempTbl()
	
	afGetDispInfo_Kigyo = ""
	
	If apSelKigyoList = "0" Then
		afGetDispInfo_Kigyo = "選択無し"
	Else
		xSql = ""
		xSql = xSql & "SELECT 企業略称"
		xSql = xSql & "  FROM M_企業"
		xSql = xSql & " WHERE 企業CD =" & apSelKigyoList

		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_SUCCESS
			afGetDispInfo_Kigyo = Trim(CStr(xTempTbl(0, 0)))
		End Select
	End If

End Function

Function afGetDispInfo_Eigyosyo()
'************************************************************************
'*  関数名		: Function afGetDispInfo_Eigyosyo()
'*  機能概要	: 企業の表示文字列取得
'*  引数		: 
'*  戻り値		: 取得文字列
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************
Dim xSql
Dim xTempCnt
Dim xTempTbl()
	
	afGetDispInfo_Eigyosyo = ""
	
	If CDbl(apSelEigyosyoList) = "0" Then
		afGetDispInfo_Eigyosyo = "設定なし"
		
	ElseIf CDbl(apSelEigyosyoList) = "9999" Then
		afGetDispInfo_Eigyosyo = "全営業所"

	Else
		xSql = xSql & " SELECT"
		xSql = xSql & "		営業所名称"
		xSql = xSql & " FROM"
		xSql = xSql & "		M_仕入先営業所"
		xSql = xSql & " WHERE"
		xSql = xSql & "			仕入先CD = " & CDbl(Left(apSelEigyosyoList, 8))
		xSql = xSql & "		AND 営業所CD = " & CInt(Right(apSelEigyosyoList, 4))

		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_SUCCESS
			afGetDispInfo_Eigyosyo = Trim(CStr(xTempTbl(0, 0)))
		End Select
	End If

End Function

Function afGetDispInfo_DaiBunrui()
'************************************************************************
'*  関数名		: Function afGetDispInfo_DaiBunrui()
'*  機能概要	: 企業の表示文字列取得
'*  引数		: 
'*  戻り値		: 取得文字列
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************
Dim xSql
Dim xTempCnt
Dim xTempTbl()
	
	afGetDispInfo_DaiBunrui = ""
	
	If apstrSelDaiBunrui = "0" Then
		afGetDispInfo_DaiBunrui = "選択無し"
	Else
		xSql = ""
		xSql = xSql & "SELECT 大分類名称"
		xSql = xSql & "  FROM M_大分類"
		xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCd")
		xSql = xSql & "   AND 大分類CD = " & CInt(Right(apstrSelDaiBunrui, 4))

		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_SUCCESS
			afGetDispInfo_DaiBunrui = Trim(CStr(xTempTbl(0, 0)))
		End Select
	End If

End Function

Function afGetDispInfo_DateFeild(vKbn)
'************************************************************************
'*  関数名		: Function afGetDispInfo_DateFeild()
'*  機能概要	: 対象期間の表示文字列取得
'*  引数		: vKbn：表示内容の制御用区分
'*				:（0:基点日、1:％指定、2:期間指定、3:入出庫日、4:賞味期限）
'*  戻り値		: 取得文字列
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************
Dim xFrom
Dim xTo
Dim xStr

	afGetDispInfo_DateFeild = ""
	xFrom	= ""
	xTo		= ""
	xStr	= ""

	Select Case vKbn
	Case "0"
	'--- 基点日
	
		'--- DLﾊﾟﾀｰﾝ：食材(0) From、To表示
		If apintDLPatternKbn = 0 Then
			xFrom = Trim(CStr(Request("selBase_Year_From"))) & "/" & Trim(CStr(Request("selBase_Month_From"))) & "/" & Trim(CStr(Request("selBase_Day_From")))
			
			If Trim(CStr(Request("selBase_Year_To"))) <> "" Then
			'--- To入力あり
				xTo	= " ～ " & Trim(CStr(Request("selBase_Year_To"))) &   "/" & Trim(CStr(Request("selBase_Month_To"))) &   "/" & Trim(CStr(Request("selBase_Day_To")))
			End If

		'--- DLﾊﾟﾀｰﾝ：賞味期限、入出庫区分(1、2) Fromのみ表示
		Else
			xFrom = Trim(CStr(Request("selBase_Year_From"))) & "/" & Trim(CStr(Request("selBase_Month_From"))) & "/" & Trim(CStr(Request("selBase_Day_From")))
			
		End If
		
	Case "1"
	'--- ％指定
	
		xFrom = "指定なし"
		
		If Trim(CStr(Request("selPer_Year"))) <> "" Then
			'■ 日付
			xFrom = Trim(CStr(Request("selPer_Year"))) & "/" & Trim(CStr(Request("selPer_Month"))) & "/" & Trim(CStr(Request("selPer_Day"))) & " 時点で　"

			'■ ％指定
			If Trim(CStr(Request("txtPercentFrom"))) <> "" Then
			'--- From入力あり
				xStr = Trim(CStr(Request("txtPercentFrom"))) & "％ ～ " 
				
				If Trim(CStr(Request("txtPercentTo"))) <> "" Then
				'--- To入力あり
					xStr = xStr & Trim(CStr(Request("txtPercentTo"))) & "％ "
				End If
				xStr = xStr & "内にある食材を表示"
				
			Else
			'--- From入力なし
				xStr = "～ " & Trim(CStr(Request("txtPercentTo"))) & "％ 内にある食材を表示"
			End If
		End If
		
	Case "2"
	'--- 期間指定
	
		xFrom = "指定なし"

		If Trim(CStr(Request("selKikanY_From"))) <> "" Then
		'--- From入力あり
			xFrom = Trim(CStr(Request("selKikanY_From"))) & "/" & Trim(CStr(Request("selKikanM_From"))) & "/" & Trim(CStr(Request("selKikanD_From"))) & " ～ " 
			
			If Trim(CStr(Request("selKikanY_To"))) <> "" Then
			'--- To入力あり
				xTo = Trim(CStr(Request("selKikanY_To"))) & "/" & Trim(CStr(Request("selKikanM_To"))) & "/" & Trim(CStr(Request("selKikanD_To")))
			End If
			
		ElseIf Trim(CStr(Request("selKikanY_To"))) <> "" Then
		'--- To入力のみ
			xFrom	= ""
			xTo		= "～ " & Trim(CStr(Request("selKikanY_To"))) & "/" & Trim(CStr(Request("selKikanM_To"))) & "/" & Trim(CStr(Request("selKikanD_To")))
		End If
		
	Case "3"
	'--- 入出庫日
	
		xFrom = "指定なし"

		If Trim(CStr(Request("selNyushukkoYear_From"))) <> "" Then
		'--- From入力あり
			xFrom = Trim(CStr(Request("selNyushukkoYear_From"))) & "/" & Trim(CStr(Request("selNyushukkoMonth_From"))) & "/" & Trim(CStr(Request("selNyushukkoDay_From"))) & " ～ " 
			
			If Trim(CStr(Request("selNyushukkoYear_To"))) <> "" Then
			'--- To入力あり
				xTo = Trim(CStr(Request("selNyushukkoYear_To"))) & "/" & Trim(CStr(Request("selNyushukkoMonth_To"))) & "/" & Trim(CStr(Request("selNyushukkoDay_To")))
			End If
			
		ElseIf Trim(CStr(Request("selNyushukkoYear_To"))) <> "" Then
		'--- To入力のみ
			xFrom	= ""
			xTo		= "～ " & Trim(CStr(Request("selNyushukkoYear_To"))) & "/" & Trim(CStr(Request("selNyushukkoMonth_To"))) & "/" & Trim(CStr(Request("selNyushukkoDay_To")))
		End If

	Case "4"
	'--- 賞味期限
	
		xFrom = "指定なし"

		If Trim(CStr(Request("selSyoumikigenYear_From"))) <> "" Then
		'--- From入力あり
			xFrom = Trim(CStr(Request("selSyoumikigenYear_From"))) & "/" & Trim(CStr(Request("selSyoumikigenMonth_From"))) & "/" & Trim(CStr(Request("selSyoumikigenDay_From"))) & " ～ " 
			
			If Trim(CStr(Request("selSyoumikigenYear_To"))) <> "" Then
			'--- To入力あり
				xTo = Trim(CStr(Request("selSyoumikigenYear_To"))) & "/" & Trim(CStr(Request("selSyoumikigenMonth_To"))) & "/" & Trim(CStr(Request("selSyoumikigenDay_To")))
			End If
			
		ElseIf Trim(CStr(Request("selSyoumikigenYear_To"))) <> "" Then
		'--- To入力のみ
			xFrom	= ""
			xTo		= "～ " & Trim(CStr(Request("selSyoumikigenYear_To"))) & "/" & Trim(CStr(Request("selSyoumikigenMonth_To"))) & "/" & Trim(CStr(Request("selSyoumikigenDay_To")))
		End If

	End Select
	
	afGetDispInfo_DateFeild = xFrom & xTo & xStr

End Function

Function afGetDispInfo_SyokuzaiCD()
'************************************************************************
'*  関数名		: Function afGetDispInfo_SyokuzaiCD()
'*  機能概要	: 食材コードの表示文字列取得
'*  引数		: 
'*  戻り値		: 取得文字列
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************
Dim xStr

	afGetDispInfo_SyokuzaiCD = "指定なし"
	xStr = ""

	If Trim(CStr(Request("txtSyokuzaiCd"))) <> "" Then
		xStr = Trim(CStr(Request("txtSyokuzaiCd")))
	
		Select Case Trim(CStr(Request("rdoSyokuzaiCD")))
		Case "2"
			afGetDispInfo_SyokuzaiCD = xStr & "（完全一致）"
		Case "3"
			afGetDispInfo_SyokuzaiCD = xStr & "（前方一致）"
		Case "4"
			afGetDispInfo_SyokuzaiCD = xStr & "（後方一致）"
		End Select
	End If

End Function

Function afGetDispInfo_SyokuzaiNm()
'************************************************************************
'*  関数名		: Function afGetDispInfo_SyokuzaiNm()
'*  機能概要	: 食材名の表示文字列取得
'*  引数		: 
'*  戻り値		: 取得文字列
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************
Dim xStr

	afGetDispInfo_SyokuzaiNm = "指定なし"
	xStr = ""

	If Trim(CStr(Request("txtSyokuzaiNm"))) <> "" Then
		xStr = Trim(CStr(Request("txtSyokuzaiNm")))
	
		Select Case Trim(CStr(Request("rdoSyokuzaiNm")))
		Case "1"
			afGetDispInfo_SyokuzaiNm = xStr & "（曖昧）"
		Case "2"
			afGetDispInfo_SyokuzaiNm = xStr & "（完全一致）"
		Case "3"
			afGetDispInfo_SyokuzaiNm = xStr & "（前方一致）"
		Case "4"
			afGetDispInfo_SyokuzaiNm = xStr & "（後方一致）"
		End Select
	End If

End Function

Function afGetDispInfo_OutputJyoken()
'************************************************************************
'*  関数名		: Function afGetDispInfo_OutputJyoken()
'*  機能概要	: 出力条件の表示文字列取得
'*  引数		: 
'*  戻り値		: 取得文字列
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************
Dim xStr

	afGetDispInfo_OutputJyoken = ""
	xStr = ""
	
	'--- DLﾊﾟﾀｰﾝ：入出庫区分の場合表示なし
	If apintDLPatternKbn < 2 Then
		Select Case Trim(CStr(Request("rdoOutputJyoken")))
		Case "1"
			xStr = "全て"
		Case "2"
			xStr = "在庫数「0以下」を含まない"
		Case "3"
			xStr = "在庫数「0」以下"
		Case "4"
			xStr = "警告数以下"
		End Select
	End If
	
	If Trim(CStr(Request("chkOutputJyoken_1"))) = "1" Then
		xStr = xStr & "　在庫管理期間外食材を含む"
	End If			

	If Trim(CStr(Request("chkOutputJyoken_2"))) = "1" Then
		xStr = xStr & "　特売品のみ表示"
	End If			
	
	If xStr = "" Then xStr = "指定なし"
	
	afGetDispInfo_OutputJyoken = xStr

End Function

Function afGetDispInfo_AlertJyoken()
'************************************************************************
'*  関数名		: Function afGetDispInfo_AlertJyoken()
'*  機能概要	: アラート条件（条件選択）の表示文字列取得
'*  引数		: 
'*  戻り値		: 取得文字列
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************
Dim xStr

	afGetDispInfo_AlertJyoken = "指定なし"
	
	If Trim(CStr(Request("selPer_Year"))) <> "" Or Trim(CStr(Request("selKikanY_From"))) <> "" Then
	'--- ％指定、期間指定が入力されている場合
		Select Case Trim(CStr(Request("rdoAlertJyoken")))
		Case "1"
			afGetDispInfo_AlertJyoken = "出荷可能期限"
		Case "2"
			afGetDispInfo_AlertJyoken = "賞味期限"
		End Select
	End If
	
End Function

Function afGetDispInfo_LotNum()
'************************************************************************
'*  関数名		: Function afGetDispInfo_LotNum()
'*  機能概要	: ロット番号の表示文字列取得
'*  引数		: 
'*  戻り値		: 取得文字列
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************
Dim xFrom
Dim xTo

	afGetDispInfo_LotNum = "指定なし"
	xFrom = ""
	xTo = ""
	
	Select Case Trim(CStr(Request("rdoLotNum")))
	Case "1"
	'--- 値指定

		If Trim(CStr(Request("txtLotNum_From"))) <> "" Then
			xFrom = Trim(CStr(Request("txtLotNum_From")))
			afGetDispInfo_LotNum = ""
		End If
		
	Case "2"
	'--- 範囲指定

		If Trim(CStr(Request("txtLotNum_From"))) <> "" Then
		'--- From入力あり
			xFrom = Trim(CStr(Request("txtLotNum_From"))) & " ～ "
			
			If Trim(CStr(Request("txtLotNum_To"))) <> "" Then
			'--- To入力あり
				xTo = Trim(CStr(Request("txtLotNum_To")))
			End If
			
			afGetDispInfo_LotNum = ""

		ElseIf Trim(CStr(Request("txtLotNum_To"))) <> "" Then
		'--- Toのみ入力
			xTo = "～ " & Trim(CStr(Request("txtLotNum_To")))
			afGetDispInfo_LotNum = ""
		End If
	
	End Select
	
	afGetDispInfo_LotNum = afGetDispInfo_LotNum & xFrom & xTo

End Function

Function afGetDispInfo_NyushukkoKbn()
'************************************************************************
'*  関数名		: Function afGetDispInfo_NyushukkoKbn()
'*  機能概要	: 入出庫区分の表示文字列取得
'*  引数		: 
'*  戻り値		: 取得文字列
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************

	afGetDispInfo_NyushukkoKbn = ""

	Select Case Trim(CStr(Request("selNyushukkoKbn")))
	Case "0"
		afGetDispInfo_NyushukkoKbn = "選択無し"
	Case "1"
		afGetDispInfo_NyushukkoKbn = "通常入庫"
	Case "2"
		afGetDispInfo_NyushukkoKbn = "引当変更入庫"
	Case "3"
		afGetDispInfo_NyushukkoKbn = "返品入庫"
	Case "4"
		afGetDispInfo_NyushukkoKbn = "その他入庫"
	Case "5"

	Case "6"
		afGetDispInfo_NyushukkoKbn = "引当出庫"
	Case "7"
		afGetDispInfo_NyushukkoKbn = "メーカー返品"
	Case "8"
		afGetDispInfo_NyushukkoKbn = "廃棄"
	Case "9"
		afGetDispInfo_NyushukkoKbn = "その他出庫"
	Case "10"
		afGetDispInfo_NyushukkoKbn = "帳残調整"
	End Select

End Function

Function afGetDispInfo_DlPattern()
'************************************************************************
'*  関数名		: Function afGetDispInfo_DlPattern()
'*  機能概要	: DLパターンの表示文字列取得
'*  引数		: 
'*  戻り値		: 取得文字列
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************

Dim xSql
Dim xTempCnt
Dim xTempTbl()
Dim xstrDLPatternKigyoCd
Dim xstrDLPatternCode
Dim xstrDLPatternKigyoKbn

	xstrDLPatternCode = ""
	xstrDLPatternKigyoCd	= CDbl(Left(Trim(CStr(Request("selDLPattern"))), 8))
	xstrDLPatternCode		= CInt(Mid(Trim(CStr(Request("selDLPattern"))), 9,4))
	xstrDLPatternKigyoKbn	= CInt(Right(Trim(CStr(Request("selDLPattern"))), 1))

	xSql = ""
	xSql = xSql & "SELECT ﾊﾟﾀｰﾝ名称"
	xSql = xSql & "  FROM M_卸在庫DLﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE 企業区分 = " & xstrDLPatternKigyoKbn 'Session("wk_ComType")
	xSql = xSql & "   AND 企業CD = " & xstrDLPatternKigyoCd
	xSql = xSql & "   AND ﾊﾟﾀｰﾝCD = " & xstrDLPatternCode
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
	Case SQL_SUCCESS
		afGetDispInfo_DlPattern = "(" & xstrDLPatternCode & ")" & Trim(CStr(xTempTbl(0, 0)))
	End Select

End Function

Function afGetDispInfo_DlFileName()
'************************************************************************
'*  関数名		: Function afGetDispInfo_DlFileName()
'*  機能概要	: DLファイル名の表示文字列取得
'*  引数		: 
'*  戻り値		: 取得文字列
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************

	If Trim(CStr(Request("txtDlFileName"))) <> "" Then						'DLﾊﾟﾀｰﾝ名
		afGetDispInfo_DlFileName = Trim(CStr(Request("txtDlFileName")))
	Else
		afGetDispInfo_DlFileName = Trim(CStr(Request("hidDlFileName_" & Trim(CStr(Request("selDLPattern"))))))
	End If

End Function

Function afGetDispInfo_ArchiveType()
'************************************************************************
'*  関数名		: Function afGetDispInfo_ArchiveType()
'*  機能概要	: 圧縮形式の表示文字列取得
'*  引数		: 
'*  戻り値		: 取得文字列
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************

	afGetDispInfo_ArchiveType = ""

	Select Case Trim(CStr(Request("rdoArchiveType")))
	Case "1"
		afGetDispInfo_ArchiveType = "圧縮（CAB形式）"
	Case "2"
		afGetDispInfo_ArchiveType = "圧縮（ZIP形式）"
	Case "3"
		afGetDispInfo_ArchiveType = "非圧縮（指定出力形式）"
	End Select

End Function

Function afGetInsertData_NyushukkoKbn(ByRef rKbn, ByRef rKbnDetail)
'************************************************************************
'*  関数名		: Function afGetInsertData_NyushukkoKbn()
'*  機能概要	: 入出庫区分のWK登録ﾃﾞｰﾀｾｯﾄ
'*  引数		: rKbn		：入出庫区分
'*				: rKbnDetail：入出庫区分詳細
'*  戻り値		: なし
'*  備考		: 
'*  更新履歴	: Rev 11.11.15 新規作成 By 高木
'************************************************************************
	
	rKbn		= ""
	rKbnDetail	= ""

	If apintDLPatternKbn = "2" Then 
	'---【DLﾊﾟﾀｰﾝ区分：入出庫区分】の場合

		Select Case Trim(CStr(Request("selNyushukkoKbn")))
		Case "0"
			rKbn		= ""
			rKbnDetail	= "0"
		Case "1"
			rKbn		= "N"
			rKbnDetail	= "0"
		Case "2"
			rKbn		= "N"
			rKbnDetail	= "1"
		Case "3"
			rKbn		= "N"
			rKbnDetail	= "2"
		Case "4"
			rKbn		= "N"
			rKbnDetail	= "9"
		Case "5"

		Case "6"
			rKbn		= "S"
			rKbnDetail	= "1"
		Case "7"
			rKbn		= "S"
			rKbnDetail	= "2"
		Case "8"
			rKbn		= "S"
			rKbnDetail	= "3"
		Case "9"
			rKbn		= "S"
			rKbnDetail	= "9"
		Case "10"
			rKbn		= "C"
			rKbnDetail	= "4"
		End Select
	Else
	'---【DLﾊﾟﾀｰﾝ区分：食材、賞味期限】の場合、初期値ｾｯﾄ
		rKbn		= ""
		rKbnDetail	= "0"
	End If

End Function

%>
