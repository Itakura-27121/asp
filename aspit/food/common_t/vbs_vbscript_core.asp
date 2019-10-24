<!-- Rev 18.8.28 vbs_vbscript_core.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="vbs_vbscript_core_database.asp"--><% 'ＤＢアクセス関連 %>
<%
'************************************************************************
'*  モジュール名    : vbScript汎用関数（コア機能）
'*  機能概要        : 
'*  備考            : 今後作成予定の新型プロトタイプで使用予定の関数のみ追加
'*                  : 安易にこのaspに関数を追加しないこと。
'*                  : 迷った場合はvbs_vbscript_sub.aspに追加し、後からこちらへ移動すること。
'*  更新履歴        : Rev 14.7.9  vbs_vbscript.aspのRev 14.6.11から分離 by 吉村
'*                  :     実装関数のカテゴリ
'*                  :     ○ＤＢアクセス関連（パラメータ化クエリ対応関数群）
'*                  :     ○ログ出力関数（パラメータ化クエリ対応関数群）
'*                  :     ○アクションログ出力関数（パラメータ化クエリ対応関数群）
'*                  :     ○[L_ﾛｸﾞ]出力関数（パラメータ化クエリ対応関数群）
'*                  :     ○Ajax呼出時のパラメータリスト取得用
'*                  :     ○計算系関数群
'*                  :     ○判定系関数群
'*                  :     ○変換系関数群
'*                  :     ○数値操作・フォーマット処理関数群
'*                  :     ○日付操作・フォーマット系関数群
'*                  :     ○セッション・画面利用制御
'*                  :     ○デバイス判定関数
'*                  :     ○タイトル関連
'*                  :     ○デバッグモード向け共通処理
'*                  : Rev 14.7.10  以下の関数を追加 by 吉村
'*                  :     ○操作監視履歴用関数群（パラメータ化クエリ対応関数群）
'*                  :       ・cfSrchWriteLog_Param
'*                  :       ・cfSrchWriteEndLog_Param
'*                  : Rev 14.8.18  以下の関数を追加 by 吉村
'*                  :     ○情報取得関数群
'*                  :       ・cfGetServerName
'*                  : Rev 14.9.8   以下の関数を修正・LaVieTab PC-TE510S1に対応 by 吉村
'*                  :     ○デバイス判定関数
'*                  :       ・cfGetDeviceType
'*                  : Rev 14.10.2  パラメータクエリ実行時にOPTION(RECOMPILE)句を自動で付与 by 鈴木
'*                  : Rev 14.11.19 以下の関数を追加 by 吉村
'*                  :     ○日付操作・フォーマット系関数群
'*                  :       ・cfGetDaysInMonth
'*                  : Rev 14.12.18 以下の関数を追加 by 吉村
'*                  :     ○日付操作・フォーマット系関数群
'*                  :       ・cfFormatDateNengappi
'*                  :     ○セッション・画面利用制御
'*                  :       ・cfGetSecureToken
'*                  :       ・cfSecureCheck
'*                  : Rev 15.1.14 RequestDataMapにメソッドGetBoolNullToDefaultを追加 by 吉村
'*                  : Rev 15.1.21 以下の関数を修正・D000-000019に対応 by 山村
'*                  :     ○デバイス判定関数
'*                  :       ・cfGetDeviceType
'*                  : Rev 15.1.21 以下の関数を修正・バグ修正 by 吉村
'*                  :     ○日付操作・フォーマット系関数群
'*                  :       ・cfFormatDateNengappi
'*                  : Rev 15.3.4 以下の関数を追加 by 吉村
'*                  :     ○数値操作・フォーマット処理関数群
'*                  :       ・cfFormatCommaNumber
'*                  :       ・cfFormatCommaNumberTrimZero
'*                  : Rev 15.4.3 以下の関数を追加 by 吉村
'*                  :     ○情報取得関数群
'*                  :       ・csLoadCookie
'*                  :       ・csLoadCookieInt
'*                  :       ・csLoadCookieBool
'*                  : Rev 15.5.12 以下の関数を修正・D000-000013に対応 by 安田
'*                  :     ○デバイス判定関数
'*                  :       ・cfGetDeviceType
'*                  : Rev 15.6.22 デバイス判定対応 by 樋野
'*                  :     ○デバイス判定関数
'*                  :       ・cfGetDeviceType
'*                  : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 vbs_vbscript_core_database.aspのINCLUDEを追加 by 吉村
'*                  : Rev 15.10.15 セッション判定関数追加 by 鈴木
'*                  :     ○セッションチェック関数
'*                  :       ・cfValidateSessionConnection
'*                  : Rev 16.1.12  以下の関数を追加し、OPTION(RECOMPILE)句を付与処理を修正 by 吉村
'*                  :     ○ＤＢアクセス関連（パラメータ化クエリ対応関数群）
'*                  :       ・cfAddSqlToOptionRecompile
'*                  : Rev 16.2.2   RecompileOption追加対応 by 吉村
'*                  : Rev 16.2.25  No.15_015 食材ステータス管理 以下の関数を追加 by 吉村
'*                  :     ○ＳＱＬ部分文字列生成
'*                  :       ・cfGetMinVarchar3
'*                  :       ・cfGetMinVarchar2
'*                  :       ・cfGetMinVarchar1
'*                  : Rev 16.9.6   No.16_028 スマホ一発発注　他 以下の関数を追加 by 吉村
'*                  :     ○セッション・画面利用制御
'*                  :       ・cfValidateSessionAndRedirectLogon
'*                  :       ・cfStandardRedirectLogon
'*                  :       ・cfValidateSessionForMenuless
'*                  :       ・cfGetHtmlOfBookmarkProcess
'*                  :       ・csCreateHtml_BookmarkRequestPage
'*                  :       ・csCreateHtml_LogonRedirectPage
'*                  :       ・cfValidateLoginStatus
'*                  :       ・Class BookmarkEncoder
'*                  : Rev 16.11.2  No.16_028 スマホ一発発注　他 以下の関数を修正 by 吉村
'*                  :       ・Class SpecificInfo                ：新規追加
'*                  :       ・cfValidateSessionAndRedirectLogon ：引数を変更
'*                  :       ・cfStandardRedirectLogon           ：引数を変更
'*                  :       ・cfGetHtmlOfBookmarkProcess        ：↓に変更
'*                  :       ・csCreateCssOfBookmarkProcess      ：cfGetHtmlOfBookmarkProcessに代わって新規追加
'*                  :       ・csCreateHtmlOfBookmarkProcess     ：cfGetHtmlOfBookmarkProcessに代わって新規追加
'*                  :       ・csCreateHtml_BookmarkRequestPage  ：引数を変更
'*                  : Rev 16.11.9  仕入先営業所ログイン時のログインチェック不備を修正 by 高木
'*                  : Rev 16.12.26 以下の関数を追加 by 吉村
'*                  :     ○日付操作・フォーマット系関数群
'*                  :       ・cfFormatDateTimeYMDHM
'*                  :       ・cfFormatDateTimeNengappiHM
'*                  : Rev 16.12.27 セッション・画面利用制御の「SpecificInfo」にblnCompatibleBackToMenuを追加 by 吉村
'*                  : Rev 17.1.13  以下の関数を追加 by 吉村
'*                  :     ○計算系関数群
'*                  :       ・cfCalculateHasuByDigit
'*                  : Rev 17.1.27  以下の関数を追加 by 吉村
'*                  :     ○タイトル関連
'*                  :       ・csWriteTitle3
'*                  : Rev 17.2.14  以下の関数を追加 by 吉村
'*                  :     ○変換系関数群
'*                  :       ・cfURIEncode
'*                  :       ・cfURIDecode
'*                  : Rev 17.4.24  No.17_011 【タイムアウト・内部エラー改善②】エラー抑止のためcfGetStrCheckDate()を使用するように修正 by 吉村
'*                  : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*                  : Rev 17.11.15 No.17_034 PHPログオン対応 by 松尾
'*                  : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'*                  : Rev 18.8.28  No.18_014 ポータル機能強 簡単ログオンの場合に旧ログオン画面への遷移をやめる by 鈴木
'************************************************************************


'******
'*----- ＤＢアクセス関連（パラメータ化クエリ対応関数群・一部関数は今後使用禁止）
'******

Function cfAddSqlToOptionRecompile(ByVal vSql, ByVal vParameterList)
'************************************************************************
'*  関数名      : Function cfGetADODBCommand_Param
'*  機能概要    : SQL文にOPTION(RECOMPILE)句を付与して返却する
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*  戻り値      : SQL文
'*  備考        : 
'*  更新履歴    : Rev 16.1.12  新規作成 by 吉村
'*              : Rev 16.2.2   RecompileOption追加 by 吉村
'************************************************************************
	Dim xRecompileOption
	Dim xFlgSemicolon
	Dim xTmp
	If vParameterList Is Nothing Then
		xRecompileOption = G_CON_RECOMPILE_ANALYZE
	Else
		xRecompileOption = vParameterList.RecompileOption
	End If
	
	If xRecompileOption = G_CON_RECOMPILE_NONE Then
		'RECOMPILEなし
		cfAddSqlToOptionRecompile = vSql
		Exit Function
	End If
	
	'既にOPTIONがあるなら、RECOMPILEの追加なし
	If InStr(vSql, "OPTION") > 0 Then
		cfAddSqlToOptionRecompile = vSql
		Exit Function
	End If
	
	
	If xRecompileOption = G_CON_RECOMPILE_ANALYZE Then
		'RECOMPILE要否を解析
		xTmp = Replace(Replace(UCase(vSql), "FROM", ""), "JOIN", "")
		If Len(vSql) - Len(xTmp) < 8 Then
			'FROMとJOINが合わせて1個以下の場合、RECOMPILEの追加なし
			cfAddSqlToOptionRecompile = vSql
			Exit Function
		End If
	End If
	
	'OPTION(RECOMPILE)の付与
	xFlgSemicolon = False
	If InstrRev(vSql, ";") = Len(vSql) Then
		xFlgSemicolon = True
		vSql = Left(vSql, Len(vSql) - 1)
	End If
	vSql = vSql & " OPTION(RECOMPILE)"
	If xFlgSemicolon Then
		vSql = vSql & ";"
	End If
	
	cfAddSqlToOptionRecompile = vSql
	
End Function

Function cfGetADODBCommand_Param(ByVal vSql, ByVal vParameterList, ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfGetADODBCommand_Param
'*  機能概要    : ADODB.Commandオブジェクトを取得して返却する（CSVダウンロード用・パラメータ化クエリ対応版）
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vstrLogName    : LogName(IN)
'*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : ADODB.Commandオブジェクト
'*  備考        : 事前にDB接続を行うこと
'*              : 取得したADODB.Commandオブジェクトに対して、
'*              : Executeを呼び出すことでSQLを実行してレコードセットを取得できるが、
'*              : 「On Error Resume Next」によるエラー管理とレコードセットのクローズ処理を忘れないこと。
'*  更新履歴    : Rev 13.7.5   新規作成 by 吉村
'*              : Rev 14.10.2  OPTION(RECOMPILE)句を自動で付与 by 鈴木
'*              : Rev 16.1.12  OPTION(RECOMPILE)句の付与処理を修正し別関数に分離 by 吉村
'*              : Rev 16.2.2   RecompileOption追加 by 吉村
'************************************************************************
	Dim objCommand
	Dim xColCount
	Dim xIdx
	
	Call csOutputSqlLog_Param(err.number, err.Description, vPlaceName, vSql, vParameterList, "Debug", vstrLogName, vblnLogFlg)
	
On Error Resume Next
	
	vSql = cfAddSqlToOptionRecompile(vSql, vParameterList)
	
	Set objCommand = CreateObject("ADODB.Command")
	Set objCommand.activeconnection = objConn
	objCommand.CommandText = vSql
	objCommand.CommandType = adCmdText
	objCommand.Prepared = True
	If Not(vParameterList Is Nothing) Then
		If vParameterList.Count > 0 Then
			For xIdx = 0 To vParameterList.Count - 1
				objCommand.Parameters.Append vParameterList.CreateParameter(objCommand, xIdx)
			Next
		End If
		If vParameterList.CommandTimeout > 0 Then
			objConn.CommandTimeout = vParameterList.CommandTimeout
			objCommand.CommandTimeout = vParameterList.CommandTimeout
		End If
	End If
	
	Set cfGetADODBCommand_Param = objCommand
	
End Function

Function cfGetSearchData_Param(ByVal vSql, ByVal vParameterList, ByRef rResult, ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfGetSearchData_Param
'*  機能概要    : SQL検索結果を変数に格納（パラメータ化クエリ対応版）
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByRef rResult        : 結果が格納される変数(OUT)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vstrLogName    : LogName(IN)
'*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE ﾃﾞｰﾀ無し
'*              : SQL_SUCCESS   成功
'*  備考        : ★★★★★ 今後使用禁止 ★★★★★
'*              : vbs_vbscript_core_database.aspの「cfSelectFirstData_CPT」に差し替えること。
'*              : 戻り値のコードが増えているので注意。
'*              : ★★★★★ 今後使用禁止 ★★★★★
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 13.5.28  新規作成 by 吉村
'*              : Rev 13.6.14  パラメータリストをParameterListオブジェクトに変更 by 吉村
'*              : Rev 13.6.17  引数「ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg」を追加 by 吉村
'*              : Rev 13.7.25  エラー情報をグローバル変数に保持するように修正 by 吉村
'************************************************************************
	Dim objCommand
	Dim xColCount
	Dim xIdx
	
	cfGetSearchData_Param = SQL_NG
	
On Error Resume Next
	
	Set objCommand = cfGetADODBCommand_Param(vSql, vParameterList, vPlaceName, vstrLogName, vblnLogFlg)
	
	'SQL発行
	Set objRS = objCommand.Execute
	apErrNumber_Param      = Err.Number
	apErrDescription_Param = Err.Description
	apErrSource_Param      = Err.Source
	
	If apErrNumber_Param<>0 Then
		'DBアクセスエラー
		cfGetSearchData_Param = SQL_NG
		Call csOutputSqlLog_Param(err.number, err.Description, vPlaceName, vSql, vParameterList, "Error", vstrLogName, True)
		Exit Function
	End If
	
	If objRS.EOF Then
		'データ無し
		cfGetSearchData_Param = SQL_DATA_NONE
	Else
		'変数にデータを格納
		rResult = objRS(0)
		cfGetSearchData_Param = SQL_SUCCESS
	End If
	apErrNumber_Param      = Err.Number
	apErrDescription_Param = Err.Description
	apErrSource_Param      = Err.Source
	If apErrNumber_Param<>0 Then
		cfGetSearchData_Param = SQL_NG
		Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Error", vstrLogName, True)
	End If
	
	objRS.Close
	
	Set objCommand = Nothing
	
End Function

Function cfMkArraySearchData_Param(ByVal vSql, ByVal vParameterList, ByRef rRcdCount, ByRef rResultTbl(), ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfMkArraySearchData_Param
'*  機能概要    : SQL検索結果を配列変数に格納（パラメータ化クエリ対応版）
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByRef rRcdCount      : 検索結果レコード数(OUT)
'*              : ByRef rResultTbl     : 結果が格納される配列(OUT)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vstrLogName    : LogName(IN)
'*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE ﾃﾞｰﾀ無し
'*              : SQL_SUCCESS   成功
'*  備考        : ★★★★★ 今後使用禁止 ★★★★★
'*              : vbs_vbscript_core_database.aspの「cfSelectArrayData_CPT」に差し替えること。
'*              : 戻り値のコードが増えているので注意。
'*              : ★★★★★ 今後使用禁止 ★★★★★
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 13.5.28  新規作成 by 吉村
'*              : Rev 13.6.14  パラメータリストをParameterListオブジェクトに変更 by 吉村
'*              : Rev 13.6.17  引数「ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg」を追加 by 吉村
'*              : Rev 13.7.25  エラー情報をグローバル変数に保持するように修正 by 吉村
'************************************************************************
	Dim objCommand
	Dim xColCount
	Dim xRow
	Dim xIdx
	
	cfMkArraySearchData_Param = SQL_NG
	
	Erase rResultTbl
	
On Error Resume Next
	
	Set objCommand = cfGetADODBCommand_Param(vSql, vParameterList, vPlaceName, vstrLogName, vblnLogFlg)
	
	'SQL発行
	Set objRS = objCommand.Execute
	
	apErrNumber_Param      = Err.Number
	apErrDescription_Param = Err.Description
	apErrSource_Param      = Err.Source
	If apErrNumber_Param<>0 Then
		'DBアクセスエラー
		cfMkArraySearchData_Param = SQL_NG
		Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Error", vstrLogName, True)
		Exit Function
	End If
	
	If objRS.EOF Then
		'データ無し
		cfMkArraySearchData_Param = SQL_DATA_NONE
		rRcdCount = 0
	Else
		'配列にデータを格納
		xColCount = objRS.Fields.Count - 1  '結果格納配列の列数設定
		xRow = 0
		rRcdCount = 0
		Do Until objRS.EOF
			Redim Preserve rResultTbl(xColCount, xRow)
			For xIdx = 0 to xColCount
				rResultTbl(xIdx, xRow) = objRS(xIdx)
			Next
			rRcdCount = rRcdCount + 1
			objRS.MoveNext
			xRow = xRow + 1
		Loop
		cfMkArraySearchData_Param = SQL_SUCCESS
	End If
	apErrNumber_Param      = Err.Number
	apErrDescription_Param = Err.Description
	apErrSource_Param      = Err.Source
	If apErrNumber_Param<>0 Then
		cfMkArraySearchData_Param = SQL_NG
		Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Error", vstrLogName, True)
	End If
	
	objRS.Close
	
	Set objCommand = Nothing
	
End Function

Function cfIsExistData_Param(ByVal vSql, ByVal vParameterList, ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistData_Param
'*  機能概要    : SQL検索による存在チェック処理（パラメータ化クエリ対応版）
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vstrLogName    : LogName(IN)
'*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE ﾃﾞｰﾀ無し
'*              : SQL_SUCCESS   成功(データあり)
'*  備考        : ★★★★★ 今後使用禁止 ★★★★★
'*              : vbs_vbscript_core_database.aspの「cfIsExistData_CPT」に差し替えること。
'*              : 戻り値のコードが増えているので注意。
'*              : ★★★★★ 今後使用禁止 ★★★★★
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 13.6.14 新規作成 by 吉村
'*              : Rev 13.6.17 引数「ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg」を追加 by 吉村
'************************************************************************
	Dim objCommand
	Dim xColCount
	Dim xIdx
	
	cfIsExistData_Param = SQL_NG
	
On Error Resume Next
	
	Set objCommand = cfGetADODBCommand_Param(vSql, vParameterList, vPlaceName, vstrLogName, vblnLogFlg)
	
	'SQL発行
	Set objRS = objCommand.Execute
	
	apErrNumber_Param      = Err.Number
	apErrDescription_Param = Err.Description
	apErrSource_Param      = Err.Source
	If apErrNumber_Param<>0 Then
		'DBアクセスエラー
		cfIsExistData_Param = SQL_NG
		Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Error", vstrLogName, True)
		Exit Function
	End If
	
	If objRS.EOF Then
		'データ無し
		cfIsExistData_Param = SQL_DATA_NONE
	Else
		'データあり
		cfIsExistData_Param = SQL_SUCCESS
	End If
	apErrNumber_Param      = Err.Number
	apErrDescription_Param = Err.Description
	apErrSource_Param      = Err.Source
	If apErrNumber_Param<>0 Then
		cfIsExistData_Param = SQL_NG
		Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Error", vstrLogName, True)
	End If
	
	objRS.Close
	
	Set objCommand = Nothing
	
End Function

Function cfExecSql_Param(ByVal vSql, ByVal vParameterList, ByRef rRcdCount, ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfExecSql_Param
'*  機能概要    : 登録・更新・削除のSQL実行処理（パラメータ化クエリ対応版）
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByRef rRcdCount      : 実行結果レコード数(OUT)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vstrLogName    : LogName(IN)
'*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True  成功
'*              : False 異常終了
'*  備考        : ★★★★★ 今後使用禁止 ★★★★★
'*              : vbs_vbscript_core_database.aspの「cfExecuteSql_CPT」に差し替えること。
'*              : 戻り値がコードに変わっているので注意。
'*              : ★★★★★ 今後使用禁止 ★★★★★
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 13.6.14  新規作成 by 吉村
'*              : Rev 13.6.17  引数「ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg」を追加 by 吉村
'*              : Rev 13.7.25  エラー情報をグローバル変数に保持するように修正 by 吉村
'************************************************************************
	Dim objCommand
	Dim xIdx
	
	cfExecSql_Param = False
	
On Error Resume Next
	
	Set objCommand = cfGetADODBCommand_Param(vSql, vParameterList, vPlaceName, vstrLogName, vblnLogFlg)
	
	'SQL発行
	Call objCommand.Execute(rRcdCount)
	
	apErrNumber_Param      = Err.Number
	apErrDescription_Param = Err.Description
	apErrSource_Param      = Err.Source
	If apErrNumber_Param<>0 Then
		'DBアクセスエラー
		Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Error", vstrLogName, True)
		Exit Function
	End If
	
	cfExecSql_Param = True
	
	Set objCommand = Nothing
	
End Function

Class ParameterList
'************************************************************************
'*  クラス名    : Class ParameterList
'*  機能概要    : パラメータ化クエリのパラメータ情報リスト格納用クラス
'*  備考        : 
'*  更新履歴    : Rev 13.6.14  新規作成 by 吉村
'*              : Rev 16.2.2   RecompileOption追加 by 吉村
'************************************************************************
	Private m_Idx, m_Dictionary, m_CommandTimeout, m_RecompileOption
	
	Sub Class_Initialize()
	'************************************************************************
	'*  関数名      : Function Class_Initialize
	'*  機能概要    : 初期化用に必須
	'************************************************************************
		Set m_Dictionary = CreateObject("Scripting.Dictionary")
		m_Idx = 0
		m_CommandTimeout = 0
		m_RecompileOption = G_CON_RECOMPILE_ANALYZE
	End Sub
	
	Sub Class_Terminate()
	'************************************************************************
	'*  関数名      : Function Class_Terminate
	'*  機能概要    : 後処理用に必須
	'************************************************************************
		m_Dictionary.RemoveAll
	End Sub
	
	Public Sub AddVarchar(ByVal vValue, ByVal vLength)
	'************************************************************************
	'*  関数名      : Public Sub AddVarchar
	'*  機能概要    : 文字列型として情報追加
	'*  引数        : ByVal vValue      : 値(IN)
	'*              : ByVal vLength     : 長さ（バイト数）(IN)
	'************************************************************************
		Set m_Dictionary.Item(m_Idx) = New ParameterInfo
		Call m_Dictionary.Item(m_Idx).MakeVarchar("Param" & (m_Idx + 1), vLength, vValue)
		m_Idx = m_Idx + 1
	End Sub
	
	Public Sub AddNumeric(ByVal vValue, ByVal vTotalDigit, ByVal vDecDigit)
	'************************************************************************
	'*  関数名      : Public Sub AddNumeric
	'*  機能概要    : 数値型として情報追加
	'*  引数        : ByVal vValue      : 値(IN)
	'*              : ByVal vTotalDigit : 桁数（整数+小数）(IN)
	'*              : ByVal vDecDigit   : 小数部桁数(IN)
	'************************************************************************
		Set m_Dictionary.Item(m_Idx) = New ParameterInfo
		Call m_Dictionary.Item(m_Idx).MakeNumeric("Param" & (m_Idx + 1), vTotalDigit, vDecDigit, vValue)
		m_Idx = m_Idx + 1
	End Sub
	
	Public Sub AddMoney(ByVal vValue)
	'************************************************************************
	'*  関数名      : Public Sub AddMoney
	'*  機能概要    : 通貨型として情報追加
	'*  引数        : ByVal vValue      : 値(IN)
	'*  戻り値      : 現在のINDEX
	'************************************************************************
		Set m_Dictionary.Item(m_Idx) = New ParameterInfo
		Call m_Dictionary.Item(m_Idx).MakeMoney("Param" & (m_Idx + 1), vValue)
		m_Idx = m_Idx + 1
	End Sub
	
	Public Sub AddInteger(ByVal vValue)
	'************************************************************************
	'*  関数名      : Public Sub AddInteger
	'*  機能概要    : Integer型として情報追加
	'*  引数        : ByVal vValue      : 値(IN)
	'*  戻り値      : 現在のINDEX
	'************************************************************************
		Set m_Dictionary.Item(m_Idx) = New ParameterInfo
		Call m_Dictionary.Item(m_Idx).MakeInteger("Param" & (m_Idx + 1), vValue)
		m_Idx = m_Idx + 1
	End Sub
	
	Public Sub Clear()
	'************************************************************************
	'*  関数名      : Public Sub Clear
	'*  機能概要    : Addしていたパラメータを全てクリアします
	'*  引数        : ByVal vValue      : 値(IN)
	'*  戻り値      : 現在のINDEX
	'************************************************************************
		m_Dictionary.RemoveAll
		m_Idx = 0
		m_CommandTimeout = 0
	End Sub
	
	Public Function Count()
	'************************************************************************
	'*  関数名      : Public Function Count
	'*  機能概要    : パラメータ数を返却します
	'*  引数        : 無し
	'*  戻り値      : パラメータ数
	'************************************************************************
		Count = m_Dictionary.Count
	End Function
	
	Public Function GetValue(ByVal vIdx)
	'************************************************************************
	'*  関数名      : Public Function GetValue
	'*  機能概要    : 値の取得（SQLデバッグ出力用）
	'*  引数        : ByVal vIdx       : INDEX（0～）(IN)
	'*  戻り値      : パラメータとして設定した値（文字型の場合、シングルクォート付加）
	'************************************************************************
		GetValue = m_Dictionary.Item(vIdx).Value
	End Function
	
	Public Function CreateParameter(ByVal objCommand, ByVal vIdx)
	'************************************************************************
	'*  関数名      : Public Function CreateParameter
	'*  機能概要    : ADODB.Parameter オブジェクトの作成
	'*  引数        : ByVal objCommand : ADODB.Commandオブジェクト(IN)
	'*              : ByVal vIdx       : INDEX（0～）(IN)
	'*  戻り値      : ADODB.Parameter オブジェクト
	'************************************************************************
		Set CreateParameter = m_Dictionary.Item(vIdx).CreateParameter(objCommand)
	End Function
	
	Public Property Let CommandTimeout(vCommandTimeout)
	'************************************************************************
	'*  関数名      : Public Property Let CommandTimeout
	'*  機能概要    : CommandTimeoutの設定
	'*  引数        : ByVal vCommandTimeout : CommandTimeout値
	'************************************************************************
		m_CommandTimeout = vCommandTimeout
	End Property
	
	Public Property Get CommandTimeout()
	'************************************************************************
	'*  関数名      : Public Property Get CommandTimeout
	'*  機能概要    : CommandTimeoutの取得
	'*  引数        : 無し
	'*  戻り値      : CommandTimeout値
	'************************************************************************
		CommandTimeout = m_CommandTimeout
	End Property
	
	Public Property Let RecompileOption(vRecompileOption)
	'************************************************************************
	'*  関数名      : Public Property Let RecompileOption
	'*  機能概要    : RecompileOptionの設定
	'*  引数        : ByVal vRecompileOption : RecompileOption値(vbs_const.asp参照)
	'************************************************************************
		m_RecompileOption = vRecompileOption
	End Property
	
	Public Property Get RecompileOption()
	'************************************************************************
	'*  関数名      : Public Property Get RecompileOption
	'*  機能概要    : RecompileOptionの取得
	'*  引数        : 無し
	'*  戻り値      : RecompileOption値(vbs_const.asp参照)
	'************************************************************************
		RecompileOption = m_RecompileOption
	End Property
	
End Class

Class ParameterInfo
'************************************************************************
'*  クラス名    : Class ParameterInfo
'*  機能概要    : パラメータ化クエリのパラメータ情報格納用クラス
'*  備考        : 共通関数内部で使用するため各プログラムは直接使用しないこと
'*  更新履歴    : Rev 13.6.14 新規作成 by 吉村
'************************************************************************
	Private m_Name, m_Type, m_Size, m_Precision, m_NumericScale, m_Value
	
	Sub Class_Initialize()
	'************************************************************************
	'*  関数名      : Function Class_Initialize
	'*  機能概要    : 初期化用に必須
	'************************************************************************
	End Sub
	
	Sub Class_Terminate()
	'************************************************************************
	'*  関数名      : Function Class_Terminate
	'*  機能概要    : 後処理用に必須
	'************************************************************************
	End Sub
	
	Public Sub MakeVarchar(ByVal vName, ByVal vLength, ByVal vValue)
	'************************************************************************
	'*  関数名      : Public Sub MakeVarchar
	'*  機能概要    : 文字列型として情報設定
	'*  引数        : ByVal vName   : パラメータ名（"Param1"...）(IN)
	'*              : ByVal vLength : 長さ（バイト数）(IN)
	'*              : ByVal vValue  : 値(IN)
	'************************************************************************
		m_Name = vName
		m_Type = 200		'DataTypeEnum.adVarChar
		m_Size = vLength
		m_Value = vValue
	End Sub
	
	Public Sub MakeNumeric(ByVal vName, ByVal vTotalDigit, ByVal vDecDigit, ByVal vValue)
	'************************************************************************
	'*  関数名      : Public Sub MakeNumeric
	'*  機能概要    : 数値型として情報設定
	'*  引数        : ByVal vName       : パラメータ名（"Param1"...）(IN)
	'*              : ByVal vTotalDigit : 桁数（整数+小数）(IN)
	'*              : ByVal vDecDigit   : 小数部桁数(IN)
	'*              : ByVal vValue      : 値(IN)
	'************************************************************************
		m_Name = vName
		m_Type = 131		'DataTypeEnum.adNumeric
		m_Size = 19			'固定値
		m_Value = vValue
		m_Precision = vTotalDigit
		m_NumericScale = vDecDigit
	End Sub
	
	Public Sub MakeMoney(ByVal vName, ByVal vValue)
	'************************************************************************
	'*  関数名      : Public Sub MakeMoney
	'*  機能概要    : 通貨型として情報設定
	'*  引数        : ByVal vName   : パラメータ名（"Param1"...）(IN)
	'*              : ByVal vValue  : 値(IN)
	'************************************************************************
		m_Name = vName
		m_Type = 6		'DataTypeEnum.adCurrency
		m_Size = 8		'固定値
		m_Value = vValue
	End Sub
	
	Public Sub MakeInteger(ByVal vName, ByVal vValue)
	'************************************************************************
	'*  関数名      : Public Sub MakeInteger
	'*  機能概要    : Integer型として情報設定
	'*  引数        : ByVal vName   : パラメータ名（"Param1"...）(IN)
	'*              : ByVal vValue  : 値(IN)
	'************************************************************************
		m_Name = vName
		m_Type = 3		'DataTypeEnum.adInteger
		m_Size = 4		'固定値
		m_Value = vValue
	End Sub
	
	Public Property Get Value()
	'************************************************************************
	'*  関数名      : Public Property Get Value
	'*  機能概要    : 値の取得（SQLデバッグ出力用）
	'*  引数        : 無し
	'*  戻り値      : パラメータとして設定した値（文字型の場合、シングルクォート付加）
	'************************************************************************
		If IsEmpty(m_Value) Then
			Value = "Empty"
		Else
			If m_Type = 200 Then		'DataTypeEnum.adVarChar
				Value = "'" & m_Value & "'"
			Else
				Value = m_Value
			End If
		End If
	End Property
	
	Public Function CreateParameter(ByVal objCommand)
	'************************************************************************
	'*  関数名      : Public Function CreateParameter
	'*  機能概要    : ADODB.Parameter オブジェクトの作成
	'*  引数        : ByVal objCommand : ADODB.Commandオブジェクト(IN)
	'*  戻り値      : ADODB.Parameter オブジェクト
	'************************************************************************
		Set CreateParameter = objCommand.CreateParameter(m_Name, m_Type, 1, m_Size, m_Value)
		If m_Type = 131 Then	'DataTypeEnum.adNumeric
			CreateParameter.Precision = m_Precision
			CreateParameter.NumericScale = m_NumericScale
		End If
	End Function
	
End Class



'******
'*----- ＳＱＬ部分文字列生成
'******

'************************************************************************
'*  関数名      : cfGetMinVarchar3()
'*  機能概要    : 引数の中で最も早い小さい値を取得するSQL部分文字列の取得（３引数版）
'*  引数        : ByVal vstrVarchar1 : SQL項目名(IN)
'*              : ByVal vstrVarchar2 : SQL項目名(IN)
'*              : ByVal vstrVarchar3 : SQL項目名(IN)
'*              : ByVal vstrDefault  : NULL時のデフォルト値（例："'9999/99/99'"）(IN)
'*  戻り値      : SQL部分文字列
'*  備考        : ３つのSQL項目のうちより小さい方（日付ならば古い方）の値を取得するSQL文字列を返す。
'*              : SQL項目値がNULLの場合は、vstrDefaultとして扱われる。
'*              : 単に手で書くと間違えやすいのでVBScript関数化しただけ。
'*              : SQLServer関数化すると性能に影響があったため、SQL文字列を返すVBScript関数を作成。
'*  更新履歴    : Rev 16.2.25  No.15_015 食材ステータス管理 新規作成 By 吉村
'************************************************************************
Function cfGetMinVarchar3(ByVal vstrVarchar1, ByVal vstrVarchar2, ByVal vstrVarchar3, ByVal vstrDefault)
    cfGetMinVarchar3 = "CASE WHEN ISNULL(" & vstrVarchar1 & ", " & vstrDefault & ") < ISNULL(" & vstrVarchar2 & ", " & vstrDefault & ") AND ISNULL(" & vstrVarchar1 & ", " & vstrDefault & ") < ISNULL(" & vstrVarchar3 & ", " & vstrDefault & ") THEN ISNULL(" & vstrVarchar1 & ", " & vstrDefault & ") WHEN ISNULL(" & vstrVarchar2 & ", " & vstrDefault & ") < ISNULL(" & vstrVarchar3 & ", " & vstrDefault & ") THEN ISNULL(" & vstrVarchar2 & ", " & vstrDefault & ") ELSE ISNULL(" & vstrVarchar3 & ", " & vstrDefault & ") END"
End Function

'************************************************************************
'*  関数名      : cfGetMinVarchar2()
'*  機能概要    : 引数の中で最も早い小さい値を取得するSQL部分文字列の取得（２引数版）
'*  引数        : ByVal vstrVarchar1 : SQL項目名(IN)
'*              : ByVal vstrVarchar2 : SQL項目名(IN)
'*              : ByVal vstrDefault  : NULL時のデフォルト値（例："'9999/99/99'"）(IN)
'*  戻り値      : SQL部分文字列
'*  備考        : ２つのSQL項目のうちより小さい方（日付ならば古い方）の値を取得するSQL文字列を返す。
'*              : SQL項目値がNULLの場合は、vstrDefaultとして扱われる。
'*              : 単に手で書くと間違えやすいのでVBScript関数化しただけ。
'*              : SQLServer関数化すると性能に影響があったため、SQL文字列を返すVBScript関数を作成。
'*  更新履歴    : Rev 16.2.25  No.15_015 食材ステータス管理 新規作成 By 吉村
'************************************************************************
Function cfGetMinVarchar2(ByVal vstrVarchar1, ByVal vstrVarchar2, ByVal vstrDefault)
    cfGetMinVarchar2 = "CASE WHEN ISNULL(" & vstrVarchar1 & ", " & vstrDefault & ") < ISNULL(" & vstrVarchar2 & ", " & vstrDefault & ") THEN ISNULL(" & vstrVarchar1 & ", " & vstrDefault & ") ELSE ISNULL(" & vstrVarchar2 & ", " & vstrDefault & ") END"
End Function

'************************************************************************
'*  関数名      : cfGetMinVarchar1()
'*  機能概要    : 引数の中で最も早い小さい値を取得するSQL部分文字列の取得（１引数版）
'*  引数        : ByVal vstrVarchar1 : SQL項目名(IN)
'*              : ByVal vstrDefault  : NULL時のデフォルト値（例："'9999/99/99'"）(IN)
'*  戻り値      : SQL部分文字列
'*  備考        : ISNULLをラップしているだけ。
'*              : ２引数版や３引数版と並べて使えるケースが多かったため可読性を高めるために作成。
'*              : ※当初はISNULL(NULLIF(vstrVarchar1, ''), '9999/99/99')だったため差異が大きかった。
'*  更新履歴    : Rev 16.2.25  No.15_015 食材ステータス管理 新規作成 By 吉村
'************************************************************************
Function cfGetMinVarchar1(ByVal vstrVarchar1, ByVal vstrDefault)
    cfGetMinVarchar1 = "ISNULL(" & vstrVarchar1 & ", " & vstrDefault & ")"
End Function



'******
'*----- ログ出力関数（パラメータ化クエリ対応関数群）
'******

Sub csOutputSqlLog_Param(ByVal vErrCode, ByVal vErrDetail, ByVal vPlaceName, ByVal vSql, ByVal vParameterList, ByVal vstrErrorType, ByVal vstrLogName, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Sub csOutputSqlLog_Param
'*  機能概要    : SQL文字列出力用エラーログ
'*  引数        : ByVal vErrCode       : エラーコード(IN)
'*              : ByVal vErrDetail     : エラー詳細情報(IN)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vSql           : SQL(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vstrErrorType  : "Error"ｴﾗｰ;"Debug"ﾃﾞﾊﾞｯｸﾞ(IN)
'*              : ByVal vstrLogName    : LogName(IN)
'*              : ByVal vblnLogFlg     : ログ出力フラグ(True時のみログ出力)(IN)
'*  備考        : ＤＢアクセス関連クラスより呼ばれる
'*  更新履歴    : Rev 13.5.28 新規作成 by 吉村
'*              : Rev 13.6.14 パラメータリストをParameterListオブジェクトに変更 by 吉村
'*              : Rev 13.6.17 引数「ByVal vblnLogFlg」を追加 by 吉村
'*              : Rev 16.1.12  OPTION(RECOMPILE)句の付与処理を追加 by 吉村
'*              : Rev 16.2.2   RecompileOption追加対応 by 吉村
'************************************************************************
	If Not(vblnLogFlg) Then
		Exit Sub
	End If
	Dim xSql
	Dim xPos
	Dim xIdx
	xSql = cfAddSqlToOptionRecompile(vSql, vParameterList)
	If Not(vParameterList Is Nothing) Then
		If vParameterList.Count > 0 Then
			For xIdx = 0 To vParameterList.Count - 1
				xPos = InStr(xSql, "?")
				If xPos = 0 Then
					Exit For
				End If
				xSql = Left(xSql, xPos - 1) & vParameterList.GetValue(xIdx) & Mid(xSql, xPos + 1)
			Next
		End If
		If vParameterList.CommandTimeout > 0 Then
			Call csOutputLogTxt(vErrCode, vPlaceName & ":" & vErrDetail & "【Timeout】" & vParameterList.CommandTimeout & "【SQL】" & xSql, vstrErrorType, vstrLogName)
		Else
			Call csOutputLogTxt(vErrCode, vPlaceName & ":" & vErrDetail & "【SQL】" & xSql, vstrErrorType, vstrLogName)
		End If
	Else
		Call csOutputLogTxt(vErrCode, vPlaceName & ":" & vErrDetail & "【SQL】" & xSql, vstrErrorType, vstrLogName)
	End If
End Sub

Sub csOutputSqlLogError_Param(ByVal vPlaceName, ByVal vSql, ByVal vParameterList)
'************************************************************************
'*  関数名      : Sub csOutputSqlLogError_Param
'*  機能概要    : SQL文字列出力用エラーログ
'*  引数        : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vSql           : SQL(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*  備考        : strErrorTypeは"Error"固定
'*              : LogNameはSESSION("PROCID")固定
'*  更新履歴    : Rev 13.5.28  新規作成 by 吉村
'*              : Rev 13.6.14  パラメータリストをParameterListオブジェクトに変更 by 吉村
'*              : Rev 13.7.25  エラー情報をグローバル変数に保持するように修正 by 吉村
'************************************************************************
	apErrNumber_Param      = Err.Number
	apErrDescription_Param = Err.Description
	apErrSource_Param      = Err.Source
	Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Error", SESSION("PROCID"), True)
End Sub

Sub csOutputLogDebug(ByVal vPlaceName, ByVal vMessage, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Sub csOutputLogDebug
'*  機能概要    : 汎用メッセージ出力用デバッグログ
'*  引数        : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vMessage       : メッセージ(IN)
'*              : ByVal vblnLogFlg     : ログ出力フラグ(True時のみログ出力)(IN)
'*  備考        : strErrorTypeは"Debug"固定
'*              : LogNameはSESSION("PROCID")固定
'*  更新履歴    : Rev 13.7.5   新規作成 by 吉村
'*              : Rev 13.11.26 LogNameに"_DebugMode"の付与を追加 by 吉村
'************************************************************************
Dim xstrLogName
	If vblnLogFlg Then
		xstrLogName = SESSION("PROCID") & "_DebugMode"
		Call csOutputLogTxt(err.number, vPlaceName & ":" & vMessage, "Debug", xstrLogName)
	End If
End Sub



'******
'*----- アクションログ出力関数（パラメータ化クエリ対応関数群）
'******

Sub csPutActionLog_Param(ByVal vFileName, ByVal vShoriKubun, ByVal vSql, ByVal vParameterList, ByVal vProgramId, ByVal vUserType, ByVal vUserCd)
'************************************************************************
'*  関数名      : Sub csPutActionLog_Param
'*  機能概要    : アクションログ出力
'*  引数        : ByVal vFileName      : ログファイル名(IN)
'*              : ByVal vShoriKubun    : 処理区分（"登録"or"更新"or"削除"）(IN)
'*              : ByVal vSql           : SQL(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vProgramId     : プログラムID(IN)
'*              : ByVal vUserType      : 利用者区分("K":企業 or "S":仕入先 or "M":ﾒｰｶｰ)(IN)
'*              : ByVal vUserCd        : 利用者CD(企業の場合、企業CD  仕入先の場合、仕入先CD etc..)(IN)
'*  備考        : マスタ以外のテーブルの登録・更新・削除時用
'*  更新履歴    : Rev 14.4.1   新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xPos
	Dim xIdx
	xSql = vSql
	If Not(vParameterList Is Nothing) Then
		If vParameterList.Count > 0 Then
			For xIdx = 0 To vParameterList.Count - 1
				xPos = InStr(xSql, "?")
				If xPos = 0 Then
					Exit For
				End If
				xSql = Left(xSql, xPos - 1) & vParameterList.GetValue(xIdx) & Mid(xSql, xPos + 1)
			Next
		End If
	End If
	Call csPutActionLog(vFileName, vShoriKubun, xSql, vProgramId, vUserType, vUserCd)
End Sub



'******
'*----- 操作監視履歴用関数群（パラメータ化クエリ対応関数群）
'******

Function cfSrchWriteLog_Param(ByVal vCreateDateTime)
'************************************************************************
'*  関数名      : Sub cfSrchWriteLog_Param
'*  機能概要    : 操作監視履歴作成処理（開始）
'*  引数        : ByVal vCreateDateTime : 作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 事前にDB接続を行うこと
'*  更新履歴    : Rev 14.7.10  新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	cfSrchWriteLog_Param = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WZ_操作監視履歴] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[ProgramID]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ")"
	xSql = xSql & " VALUES "
	xSql = xSql & "(?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ")"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID:Varchar(20)
	Call xParameterList.AddVarchar(vCreateDateTime, 19)			'作成日時:Varchar(19)
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD:Numeric(8,0)
	Call xParameterList.AddNumeric(Session("wk_BrcCD"), 4, 0)	'店舗CD:Numeric(4,0)
	Call xParameterList.AddVarchar(Session("PROCID"), 15)		'ProgramID:Varchar(15)
	Call xParameterList.AddVarchar(Session("LogonID"), 50)		'ﾕｰｻﾞID:Varchar(50)
	'INSERT実行
	If cfExecSql_Param(xSql, xParameterList, xRcdCount, "cfSrchWriteLog_Param(vbs_vbscript_sub.asp)", Session("PROCID"), False) Then
		cfSrchWriteLog_Param = True
	End If
	Set xParameterList = Nothing
	
End Function

Function cfSrchWriteEndLog_Param(ByVal vCreateDateTime)
'************************************************************************
'*  関数名      : Sub cfSrchWriteEndLog_Param
'*  機能概要    : 操作監視履歴作成処理（終了）
'*  引数        : ByVal vCreateDateTime : 作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 事前にDB接続を行うこと
'*  更新履歴    : Rev 14.7.10  新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xTime
	Dim xDiff
	
	cfSrchWriteEndLog_Param = False
	
	xTime = cfFormatDateTime(Now)
	xDiff = DateDiff("s", vCreateDateTime, xTime)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WZ_操作監視履歴] SET"
	xSql = xSql & " [検索完了] = ?"
	xSql = xSql & ",[経過時間] = ?"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(xTime, 19)					'検索完了:Varchar(19)
	Call xParameterList.AddNumeric(xDiff, 5, 0)					'経過時間:Numeric(5,0)
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID:Varchar(20)
	Call xParameterList.AddVarchar(vCreateDateTime, 19)			'作成日時:Varchar(19)
	'UPDATE実行
	If cfExecSql_Param(xSql, xParameterList, xRcdCount, "cfSrchWriteEndLog_Param(vbs_vbscript_sub.asp)", Session("PROCID"), False) Then
		cfSrchWriteEndLog_Param = True
	End If
	Set xParameterList = Nothing
	
End Function



'******
'*----- [L_ﾛｸﾞ]出力関数（パラメータ化クエリ対応関数群）
'******

Sub csInsLog_Param(ByVal vintShoriKbn, ByVal vSql, ByVal vParameterList, ByVal vlngRecCnt)
'************************************************************************
'*  関数名      : Sub csInsLog_Param
'*  機能概要    : [L_ﾛｸﾞ]にログデータを登録する（パラメータ化クエリ対応版）
'*  引数        : ByVal vintShoriKbn    : 処理区分（0=参照,1=登録・更新・削除）(IN)
'*              : ByVal vSql            : 実行SQL文(IN)
'*              : ByVal vParameterList  : ParameterListオブジェクト(IN)
'*              : ByVal vlngRecCnt      : 実行レコード数(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.7.25  新規作成 by 吉村
'************************************************************************
	Call csInsLogDetail_Param(vintShoriKbn, vSql, vParameterList, vlngRecCnt, apErrNumber_Param, apErrDescription_Param)
End Sub

Sub csInsLogDetail_Param(ByVal vintShoriKbn, ByVal vSql, ByVal vParameterList, ByVal vlngRecCnt, ByVal vcurStatus, ByVal vstrDescription)
'************************************************************************
'*  関数名      : Sub csInsLogDetail_Param
'*  機能概要    : [L_ﾛｸﾞ]にログデータを登録する（パラメータ化クエリ対応版）
'*  引数        : ByVal vintShoriKbn    : 処理区分（0=参照,1=登録・更新・削除）(IN)
'*              : ByVal vSql            : 実行SQL文(IN)
'*              : ByVal vParameterList  : ParameterListオブジェクト(IN)
'*              : ByVal vlngRecCnt      : 実行レコード数(IN)
'*              : ByVal vcurStatus      : 実行結果（ERR.NUMBER）(IN)
'*              : ByVal vstrDescription : 実行結果（ERR.DESCRIPTION）(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.7.25  新規作成 by 吉村
'************************************************************************
	Dim logConnect		'Connectionオブジェクト
	Dim logCommand		'Commandオブジェクト
	Dim xLogSql
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xPos
	Dim xIdx
	
	xSql = vSql
	If Not(vParameterList Is Nothing) Then
		If vParameterList.Count > 0 Then
			For xIdx = 0 To vParameterList.Count - 1
				xPos = InStr(xSql, "?")
				If xPos = 0 Then
					Exit For
				End If
				xSql = Left(xSql, xPos - 1) & vParameterList.GetValue(xIdx) & Mid(xSql, xPos + 1)
			Next
		End If
	End If
	xLogSql = LeftB(xSql,2000)	'2000BYTEで切り捨て
	'xLogSql = Replace(xLogSql,"'",chr(34))						'シングルクォート⇒ダブルクォートは不要かも
	'vstrDescription = Replace(vstrDescription,"'",chr(34))		'シングルクォート⇒ダブルクォートは不要かも
	
	Set xParameterList = New ParameterList
	xSql = "INSERT INTO [L_ﾛｸﾞ] "
	xSql = xSql & "([ﾕｰｻﾞID]"
	xSql = xSql & ",[処理ID]"
	xSql = xSql & ",[処理区分]"
	xSql = xSql & ",[処理ｽﾃｰﾀｽ]"
	xSql = xSql & ",[処理MSG]"
	xSql = xSql & ",[処理SQL]"
	xSql = xSql & ",[処理件数]"
	xSql = xSql & ",[処理日時]"
	xSql = xSql & ")"
	xSql = xSql & " VALUES "
	xSql = xSql & "(?"	'<ﾕｰｻﾞID, varchar(50),>
	xSql = xSql & ",?"	'<処理ID, varchar(20),>
	xSql = xSql & ",?"	'<処理区分, numeric(1,0),>
	xSql = xSql & ",?"	'<処理ｽﾃｰﾀｽ, numeric(13,0),>
	xSql = xSql & ",?"	'<処理MSG, varchar(1000),>
	xSql = xSql & ",?"	'<処理SQL, varchar(8000),>
	xSql = xSql & ",?"	'<処理件数, numeric(13,0),>
	xSql = xSql & ",?"	'<処理日時, varchar(19),>
	xSql = xSql & ")"
	Call xParameterList.AddVarchar(Session("LogonID"), 50)
	Call xParameterList.AddVarchar(Session("PROCID"), 50)
	Call xParameterList.AddNumeric(vintShoriKbn, 1, 0)
	Call xParameterList.AddNumeric(vcurStatus, 13, 0)
	Call xParameterList.AddVarchar(vstrDescription, 1000)
	Call xParameterList.AddVarchar(xLogSql, 8000)
	Call xParameterList.AddNumeric(vlngRecCnt, 13, 0)
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)
	
On Error Resume Next
	'Call csOutputSqlLog_Param(err.number, err.Description, "csInsLogDetail_Param(vbs_vbscript.asp)", xSql, xParameterList, "Debug", SESSION("PROCID"), True)
	
	Select Case Session("DB_TYPE")
	Case "SQLserver"	'SQLServer用
		'[L_ﾛｸﾞ]登録用DB接続
		Set logConnect = CreateObject("ADODB.Connection")
		logConnect.Provider = "SQLOLEDB"
		logConnect.ConnectionString = Session("DB_CONNECTSTRING_MSSQL")
		logConnect.Open
		Set logCommand = CreateObject("ADODB.Command")
		Set logCommand.activeconnection = logConnect
		logCommand.CommandText = xSql
		logCommand.CommandType = adCmdText
		logCommand.Prepared = True
		For xIdx = 0 To xParameterList.Count - 1
			logCommand.Parameters.Append xParameterList.CreateParameter(logCommand, xIdx)
		Next
		logConnect.CommandTimeout = SQL_TIMEOUT
		
		'SQL発行
		Call logCommand.Execute(xRcdCount)
		
		'[L_ﾛｸﾞ]登録用DB接続解除
		Set logCommand = Nothing
		logConnect.Close
		Set logConnect = Nothing
	End Select
	
End Sub



'******
'*----- Ajax呼出時のパラメータリスト取得用
'******

Class RequestDataMap
'************************************************************************
'*  クラス名    : Class RequestMap
'*  機能概要    : Ajax呼出時のパラメータリスト取得用
'*  備考        : 
'*  更新履歴    : Rev 14.3.26  新規作成 by 吉村
'************************************************************************
	'利用者区分の定数名
	Private m_DataMap
	
	Sub Class_Initialize()
	'************************************************************************
	'*  関数名      : Function Class_Initialize
	'*  機能概要    : 初期化用に必須
	'************************************************************************
		Dim objBASP
		Dim xKey
		Dim xValue
		
		On Error Resume Next
		Set objBASP = Server.CreateObject("BASP21")
		Set m_DataMap = CreateObject("Scripting.Dictionary")
		If Request.ServerVariables("REQUEST_METHOD") = "POST" Then
			'POST
			For Each xKey In Request.Form
				xValue = objBASP.Base64(Trim(CStr(Request(xKey))), 5)
				xValue = Replace(xValue, """", "")
				xValue = Replace(xValue, "'", "")
				m_DataMap.Add xKey, xValue
			Next
		Else
			'GET
			For Each xKey In Request.QueryString
				xValue = objBASP.Base64(Trim(CStr(Request(xKey))), 5)
				xValue = Replace(xValue, """", "")
				xValue = Replace(xValue, "'", "")
				m_DataMap.Add xKey, xValue
			Next
		End If
		Set objBASP = Nothing
		On Error GoTo 0
	End Sub
	
	Sub Class_Terminate()
	'************************************************************************
	'*  関数名      : Function Class_Terminate
	'*  機能概要    : 後処理用に必須
	'************************************************************************
	End Sub
	
	Public Function GetStr(ByVal vName)
	'************************************************************************
	'*  関数名      : Public Function GetStr
	'*  機能概要    : 値の取得（文字列）
	'*  引数        : ByVal vName : Request名(IN)
	'*  戻り値      : Request値
	'************************************************************************
		GetStr = m_DataMap.Item(vName)
	End Function
	
	Public Function GetStrNullToDefault(ByVal vName, ByVal vDefault)
	'************************************************************************
	'*  関数名      : Public Function GetStrNullToDefault
	'*  機能概要    : 値の取得（文字列）
	'*  引数        : ByVal vName : Request名(IN)
	'*              : ByVal vDefault : デフォルト値(IN)
	'*  戻り値      : Request値、またはvDefault
	'************************************************************************
		GetStrNullToDefault = cfNullToDefault(m_DataMap.Item(vName), vDefault)
	End Function
	
	Public Function GetBool(ByVal vName)
	'************************************************************************
	'*  関数名      : Public Function GetBool
	'*  機能概要    : 値の取得（Bool型）
	'*  引数        : ByVal vName    : Request名(IN)
	'*  戻り値      : True:Request値が"1"の場合
	'************************************************************************
		GetBool = (m_DataMap.Item(vName) = "1")
	End Function
    
    Public Function GetBoolNullToDefault(ByVal vName, ByVal vDefault)
    '************************************************************************
    '*  関数名      : Public Function GetBoolNullToDefault
    '*  機能概要    : 値の取得（Bool型）
    '*  引数        : ByVal vName    : Request名(IN)
    '*              : ByVal vDefault : デフォルト値(IN)
    '*  戻り値      : (キー存在時)Request値＝"1"の場合True、Request値≠"1"の場合False、キーが存在しない場合:vDefault
    '*  備考        : 
    '*  更新履歴    : Rev 15.1.14  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
    '*              : Rev 15.1.27  No.14_003 勤怠シフト改修・５次 バグ修正 by 吉村
    '************************************************************************
        Dim xValue
        xValue = cfNullToDefault(m_DataMap.Item(vName), "")
        If xValue = "" Then
            GetBoolNullToDefault = CBool(vDefault)
        Else
            GetBoolNullToDefault = (xValue = "1")
        End If
    End Function
	
	Public Function GetInt(ByVal vName, ByVal vDefault)
	'************************************************************************
	'*  関数名      : Public Function GetInt
	'*  機能概要    : 値の取得（Int型）
	'*  引数        : ByVal vName    : Request名(IN)
	'*              : ByVal vDefault : デフォルト値(IN)
	'*  戻り値      : Request値、またはvDefault
	'************************************************************************
		GetInt = cfTryCInt(GetStr(vName), vDefault)
	End Function
	
	Public Function GetLng(ByVal vName, ByVal vDefault)
	'************************************************************************
	'*  関数名      : Public Function GetLng
	'*  機能概要    : 値の取得（Lng型）
	'*  引数        : ByVal vName    : Request名(IN)
	'*              : ByVal vDefault : デフォルト値(IN)
	'*  戻り値      : Request値、またはvDefault
	'************************************************************************
		GetLng = cfTryCLng(GetStr(vName), vDefault)
	End Function
	
	Public Function GetCur(ByVal vName, ByVal vDefault)
	'************************************************************************
	'*  関数名      : Public Function GetCur
	'*  機能概要    : 値の取得（Cur型）
	'*  引数        : ByVal vName    : Request名(IN)
	'*              : ByVal vDefault : デフォルト値(IN)
	'*  戻り値      : Request値、またはvDefault
	'************************************************************************
		GetCur = cfTryCCur(GetStr(vName), vDefault)
	End Function
	
	
End Class



'******
'*----- 計算系関数群
'******

Function cfCalculateHasuByDigit(ByVal vValue, ByVal vDigit, ByVal vMethod)
'************************************************************************
'*  関数名      : Function cfCalculateHasuByDigit
'*  機能概要    : 端数計算処理を行う
'*  引数        : ByVal vValue  : 計算対象数値
'*              : ByVal vDigit  : 端数桁数（0:1の位まで有効、1:小数第1位まで有効、2:小数第2位まで有効…、-1:10の位まで有効、-2:100の位まで有効…）
'*              : ByVal vMethod : 端数処理方法（0(Floor):切捨て、1(Round):四捨五入、2(Ceiling): 切上げ）
'*  戻り値      : 端数処理結果
'*  備考        : VB.NetのCalculateHasuByDigitに引数を合わせて実装
'*              : 端数桁数の使い方例
'*              : cfCalculateHasuByDigit(123.4567, 0, G_CON_HASU_SHORI_METHOD_FLOOR) = 123
'*              : cfCalculateHasuByDigit(123.4567, 1, G_CON_HASU_SHORI_METHOD_FLOOR) = 123.4
'*              : cfCalculateHasuByDigit(123.4567, 2, G_CON_HASU_SHORI_METHOD_FLOOR) = 123.45
'*              : cfCalculateHasuByDigit(123.4567, 3, G_CON_HASU_SHORI_METHOD_FLOOR) = 123.456
'*              : cfCalculateHasuByDigit(123.4567, -1, G_CON_HASU_SHORI_METHOD_FLOOR) = 120
'*              : cfCalculateHasuByDigit(123.4567, -2, G_CON_HASU_SHORI_METHOD_FLOOR) = 100
'*              : cfCalculateHasuByDigit(123.4567, -3, G_CON_HASU_SHORI_METHOD_FLOOR) = 0
'*  更新履歴    : Rev 17.1.13  新規作成 by 吉村
'************************************************************************
    Select Case vMethod
    Case G_CON_HASU_SHORI_METHOD_FLOOR, G_CON_HASU_SHORI_METHOD_ROUND, G_CON_HASU_SHORI_METHOD_CEILING
        '端数処理する
    Case Else
        '端数処理なし
        cfCalculateHasuByDigit = vValue
        Exit Function
    End Select
    
    Dim xValue
    Dim xTemp
    Dim xIdx
    
    '丸め位置を第一小数に移動
    xTemp = 1
    If vDigit >= 0 Then
        For xIdx = 0 To vDigit - 1
            xTemp = xTemp * 10
        Next
        xTemp = CCur(xTemp)
        xValue = CCur(vValue) * xTemp
    Else
        For xIdx = 0 To ((-1 * vDigit) - 1)
            xTemp = xTemp * 10
        Next
        xTemp = CCur(xTemp)
        xValue = CCur(vValue) / xTemp
    End If
    
    '丸めを実行
    Select Case vMethod
    Case G_CON_HASU_SHORI_METHOD_FLOOR
        '切捨て
        xValue = CCur(Fix(xValue))
    Case G_CON_HASU_SHORI_METHOD_ROUND
        '四捨五入
        xValue = CCur(FormatNumber(xValue, 0, , , 0))
    Case G_CON_HASU_SHORI_METHOD_CEILING
        '切上げ
        If CCur(Fix(xValue)) = xValue Then
            '既に整数
        Else
            If xValue > 0 Then
                xValue = CCur(Fix(xValue) + 1)
            Else
                xValue = CCur(Fix(xValue) - 1)
            End If
        End If
    End Select
    
    '移動した丸め位置を元に戻す
    If vDigit >= 0 Then
        xValue = xValue / xTemp
    Else
        xValue = xValue * xTemp
    End If
    
    cfCalculateHasuByDigit = xValue
    
End Function


Function cfRoundNumberFormat(ByVal vKubun, ByVal vNumber)
'************************************************************************
'*  関数名      : Function cfRoundNumberFormat
'*  機能概要    : 端数処理
'*  引数        : ByVal vKubun  : 0:切上、1:切捨、2:四捨五入
'*              : ByVal vNumber : 処理対象の数値
'*  戻り値      : 端数処理結果
'*  備考        :
'*  更新履歴    : Rev 12.11.7 新規作成 by tamura
'************************************************************************
Dim xNum
	
	select case vKubun
	case 0		'切上
		if Fix(ccur(vNumber)) = ccur(vNumber) Then
			xNum = vNumber
		Else
			if ccur(vNumber) > 0 then
				xNum = Fix(ccur(vNumber)) + 1
			else
				xNum = Fix(ccur(vNumber)) - 1
			end if
		End If	
	case 1		'切捨
		xNum = Fix(ccur(vNumber))
	case 2		'四捨五入
		xNum = cfRoundFormatNumber(ccur(vNumber),0)
	end select
	
	cfRoundNumberFormat = xNum
	
End Function



'******
'*----- 判定系関数群
'******

Function cfIIf(ByVal vExpr, ByVal vTruepart, ByVal vFalsepart)
'************************************************************************
'*  関数名      : Function cfIIf
'*  機能概要    : 式の評価によって、2 つの引数のうち 1 つを返します。
'*              : VBのIIf関数、C、Java、JavaScriptの三項演算子と同じです
'*  引数        : ByVal vExpr      : 評価対象の式
'*              : ByVal vTruepart  : expr が真 (True) の場合に返す値または式
'*              : ByVal vFalsepart : expr が偽 (False) の場合に返す値または式
'*  戻り値      : vExprが真の場合 vTruepart、偽の場合 vFalsepart
'*  備考        :
'*  更新履歴    : Rev 11.5.20  新規作成 by 吉村
'************************************************************************
	If vExpr Then cfIIf = vTruepart Else cfIIf = vFalsepart
End Function

Function cfNullToDefault(ByVal vValue, ByVal vDefault)
'************************************************************************
'*  関数名      : Function cfNullToDefault
'*  機能概要    : vValueがNullまたは""の場合にvDefaultを返却する
'*  引数        : ByVal vValue   : 元の値
'*              : ByVal vDefault : デフォルト値
'*  戻り値      : 元の値、またはデフォルト値
'*  備考        :
'*  更新履歴    : Rev 11.5.20  新規作成 by 吉村
'************************************************************************
	cfNullToDefault = cfIIf(IsNull(vValue) Or vValue = "", vDefault, vValue)
End Function



'******
'*----- 変換系関数群
'******

Function cfURIEncode(ByVal vValue)
'************************************************************************
'*  関数名      : Function cfURIEncode
'*  機能概要    : vValueをURIエンコードして返却する
'*  引数        : ByVal vValue   : 元の値
'*  戻り値      : URIエンコードした結果（例："あいうえお"→"%82%A0%82%A2%82%A4%82%A6%82%A8"）
'*  備考        : 親画面から渡された日本語文字列を元に、
'*              : Ajax処理で初期検索したい場合などに利用する。
'*  更新履歴    : Rev 17.2.14  新規作成 by 吉村
'************************************************************************
    Const X_CON_URI_ENCODE = 4
    Dim objBASP
    Set objBASP = Server.CreateObject("BASP21")
    cfURIEncode = objBASP.Base64(vValue, X_CON_URI_ENCODE)
    Set objBASP = Nothing
End Function


Function cfURIDecode(ByVal vValue)
'************************************************************************
'*  関数名      : Function cfURIDecode
'*  機能概要    : vValueをURIデコードして返却する
'*  引数        : ByVal vValue   : 元の値
'*  戻り値      : URIデコードした結果（例："%82%A0%82%A2%82%A4%82%A6%82%A8"→"あいうえお"）
'*  備考        : 通常はRequestDataMapを使用し、この関数を使わないようにすること。
'*  更新履歴    : Rev 17.2.14  新規作成 by 吉村
'************************************************************************
    Const X_CON_URI_DECODE = 5
    Dim objBASP
    Set objBASP = Server.CreateObject("BASP21")
    cfURIDecode = objBASP.Base64(vValue, X_CON_URI_DECODE)
    Set objBASP = Nothing
End Function


Function cfTryCStr(ByVal vValue)
'************************************************************************
'*  関数名      : Function cfTryCStr
'*  機能概要    : vValueがNullの場合に""を返却する
'*  引数        : ByVal vValue   : 元の値
'*  戻り値      : CStr(vValue)、または""
'*  備考        :
'*  更新履歴    : Rev 13.11.8  新規作成 by 吉村
'************************************************************************
	vValue = "" & vValue
	If IsNull(vValue) Then
		cfTryCStr = ""
	Else
		cfTryCStr = CStr(vValue)
	End If
End Function

Function cfTryCInt(ByVal vValue, ByVal vDefault)
'************************************************************************
'*  関数名      : Function cfTryCInt
'*  機能概要    : vValueがIsNumeric判定でFalseの場合にvDefaultを返却する
'*  引数        : ByVal vValue   : 元の値
'*              : ByVal vDefault : デフォルト値
'*  戻り値      : CInt(vValue)、またはvDefault
'*  備考        :
'*  更新履歴    : Rev 11.12.6  新規作成 by 吉村
'************************************************************************
	vValue = "" & vValue
	If IsNumeric(vValue) Then
		cfTryCInt = CInt(vValue)
	Else
		cfTryCInt = vDefault
	End If
End Function

Function cfTryCLng(ByVal vValue, ByVal vDefault)
'************************************************************************
'*  関数名      : Function cfTryCLng
'*  機能概要    : vValueがIsNumeric判定でFalseの場合にvDefaultを返却する
'*  引数        : ByVal vValue   : 元の値
'*              : ByVal vDefault : デフォルト値
'*  戻り値      : CLng(vValue)、またはvDefault
'*  備考        :
'*  更新履歴    : Rev 11.12.6  新規作成 by 吉村
'************************************************************************
	vValue = "" & vValue
	If IsNumeric(vValue) Then
		cfTryCLng = CLng(vValue)
	Else
		cfTryCLng = vDefault
	End If
End Function

Function cfTryCCur(ByVal vValue, ByVal vDefault)
'************************************************************************
'*  関数名      : Function cfTryCCur
'*  機能概要    : vValueがIsNumeric判定でFalseの場合にvDefaultを返却する
'*  引数        : ByVal vValue   : 元の値
'*              : ByVal vDefault : デフォルト値
'*  戻り値      : CCur(vValue)、またはvDefault
'*  備考        :
'*  更新履歴    : Rev 13.11.8  新規作成 by 吉村
'************************************************************************
	vValue = "" & vValue
	If IsNumeric(vValue) Then
		cfTryCCur = CCur(vValue)
	Else
		cfTryCCur = vDefault
	End If
End Function

Function cfYear(ByVal vstrDateTime)
'************************************************************************
'*  関数名      : Function cfYear
'*  機能概要    : 入力された日時（yyyy/MM/dd hh:mm:ss）から年を数値文字列で取得する
'*  引数        : ByVal vstrDateTime : 日時文字列(IN)
'*  戻り値      : yyyy部が数値の場合yyyy部4桁文字列、そうでない場合空文字""
'*  備考        :
'*  更新履歴    : Rev 13.11.6  新規作成 by 吉村
'************************************************************************
On Error Resume Next
	cfYear = ""
	cfYear = Left(vstrDateTime, 4)
End Function

Function cfMonth(ByVal vstrDateTime)
'************************************************************************
'*  関数名      : Function cfMonth
'*  機能概要    : 入力された日時（yyyy/MM/dd hh:mm:ss）から月を数値文字列で取得する
'*  引数        : ByVal vstrDateTime : 日時文字列(IN)
'*  戻り値      : MM部が数値の場合MM部2桁文字列、そうでない場合空文字""
'*  備考        :
'*  更新履歴    : Rev 13.11.6  新規作成 by 吉村
'************************************************************************
On Error Resume Next
	cfMonth = ""
	cfMonth = Mid(vstrDateTime, 6, 2)
End Function

Function cfDay(ByVal vstrDateTime)
'************************************************************************
'*  関数名      : Function cfDay
'*  機能概要    : 入力された日時（yyyy/MM/dd hh:mm:ss）から日を数値文字列で取得する
'*  引数        : ByVal vstrDateTime : 日時文字列(IN)
'*  戻り値      : dd部が数値の場合dd部2桁文字列、そうでない場合空文字""
'*  備考        :
'*  更新履歴    : Rev 13.11.6  新規作成 by 吉村
'************************************************************************
On Error Resume Next
	cfDay = ""
	cfDay = Mid(vstrDateTime, 9, 2)
End Function

Function cfHour(ByVal vstrDateTime)
'************************************************************************
'*  関数名      : Function cfHour
'*  機能概要    : 入力された日時（yyyy/MM/dd hh:mm:ss）から時を数値文字列で取得する
'*  引数        : ByVal vstrDateTime : 日時文字列(IN)
'*  戻り値      : hh部が数値の場合hh部2桁文字列、そうでない場合空文字""
'*  備考        :
'*  更新履歴    : Rev 13.11.6  新規作成 by 吉村
'************************************************************************
On Error Resume Next
	cfHour = ""
	cfHour = Mid(vstrDateTime, 12, 2)
End Function

Function cfMinute(ByVal vstrDateTime)
'************************************************************************
'*  関数名      : Function cfMinute
'*  機能概要    : 入力された日時（yyyy/MM/dd hh:mm:ss）から分を数値文字列で取得する
'*  引数        : ByVal vstrDateTime : 日時文字列(IN)
'*  戻り値      : mm部が数値の場合mm部2桁文字列、そうでない場合空文字""
'*  備考        :
'*  更新履歴    : Rev 13.11.6  新規作成 by 吉村
'************************************************************************
On Error Resume Next
	cfMinute = ""
	cfMinute = Mid(vstrDateTime, 15, 2)
End Function

Function cfSecond(ByVal vstrDateTime)
'************************************************************************
'*  関数名      : Function cfSecond
'*  機能概要    : 入力された日時（yyyy/MM/dd hh:mm:ss）から秒を数値文字列で取得する
'*  引数        : ByVal vstrDateTime : 日時文字列(IN)
'*  戻り値      : ss部が数値の場合ss部2桁文字列、そうでない場合空文字""
'*  備考        :
'*  更新履歴    : Rev 13.11.6  新規作成 by 吉村
'************************************************************************
On Error Resume Next
	cfSecond = ""
	cfSecond = Mid(vstrDateTime, 18, 2)
End Function



'******
'*----- 数値操作・フォーマット処理関数群
'******

Function cfFormatCommaNumber(ByVal vcurValue, ByVal vintShosuKeta)
'************************************************************************
'*  関数名      : Function cfFormatCommaNumber()
'*  機能概要    : 数値のカンマ区切りフォーマット処理
'*  引数        : ByVal vcurValue : 数値
'*              : ByVal vintShosuKeta : 小数部桁数
'*  戻り値      : 数値のカンマ区切りフォーマット済み文字列
'*  備考        : ※参考：数値に戻す場合はCCur(数値文字列)でよい
'*  更新履歴    : Rev 15.3.4   新規作成 by 吉村
'************************************************************************
Const X_CON_SHOW_ZERO   = -1    '-1:小数点の左側のゼロを表示する
Const X_CON_USE_MINUS   =  0    '0:マイナスの数をかっこで囲まない
Const X_CON_USE_COMMA   = -1    '-1:カンマで桁区切り
On Error Resume Next
    cfFormatCommaNumber = FormatNumber(vcurValue, vintShosuKeta, X_CON_SHOW_ZERO, X_CON_USE_MINUS, X_CON_USE_COMMA)
End Function

Function cfFormatCommaNumberTrimZero(ByVal vcurValue, ByVal vintShosuKeta)
'************************************************************************
'*  関数名      : Function cfFormatCommaNumberTrimZero()
'*  機能概要    : 数値のカンマ区切りフォーマット処理（小数部ゼロ埋め無し）
'*  引数        : ByVal vcurValue : 数値
'*              : ByVal vintShosuKeta : 小数部桁数
'*  戻り値      : 数値のカンマ区切りフォーマット済み文字列
'*  備考        : ※参考：数値に戻す場合はCCur(数値文字列)でよい
'*  更新履歴    : Rev 15.3.4   新規作成 by 吉村
'************************************************************************
Dim xTempStr
Dim xTempInt
Dim xTempDec
Dim xPos
    xTempStr = cfFormatCommaNumber(vcurValue, vintShosuKeta)
On Error Resume Next
    xPos = InstrRev(xTempStr, ".")
    If xPos > 0 Then
        xTempInt = Left(xTempStr, xPos - 1)
        xTempDec = Mid(xTempStr, xPos + 1, Len(xTempStr) - xPos)
        Do While Len(xTempDec) > 0
            If Right(xTempDec, 1) = "0" Then
                xTempDec = Left(xTempDec, Len(xTempDec) - 1)
            Else
                Exit Do
            End If
        Loop
        If Len(xTempDec) > 0 Then
            xTempStr = xTempInt & "." & xTempDec
        Else
            xTempStr = xTempInt
        End If
    End If
    cfFormatCommaNumberTrimZero = xTempStr
End Function

Function cfZeroFill(ByVal vcurNumber, ByVal vintDigit)
'************************************************************************
'*  関数名      : Function cfZeroFill
'*  機能概要    : vcurNumberにゼロ埋めフォーマットを実施する
'*  引数        : ByVal vcurNumber : 処理対象数値
'*              : ByVal vintDigit  : ゼロ埋め桁数
'*  戻り値      : ゼロ埋めフォーマット後文字列
'*  備考        : cfZeroFmtの改訂版
'*  更新履歴    : Rev 13.7.18  新規作成 by 吉村
'************************************************************************
	If IsNumeric(vcurNumber) And vintDigit > 0 Then
		cfZeroFill = Right(String(vintDigit, "0") & CCur(vcurNumber), vintDigit)
	Else
		cfZeroFill = CStr(vcurNumber)
	End If
End Function



'******
'*----- 日付操作・フォーマット系関数群
'******

Function cfGetDaysInMonth(ByVal vDate)
'************************************************************************
'*  関数名      : Function cfGetDaysInMonth
'*  機能概要    : 入力された日付について、該当月の日数を数値で取得する
'*  引数        : ByVal vDate : Date型オブジェクトまたは"yyyy/MM"文字列(IN)
'*  戻り値      : 該当月の日数
'*  備考        : 
'*  更新履歴    : Rev 14.11.19 新規作成 by 吉村
'************************************************************************
Dim xDate
    xDate = CDate(vDate)
    cfGetDaysInMonth = Day(DateSerial(Year(xDate), Month(xDate) + 1, 1) - 1)
End Function


Function cfFormatDateTime(ByVal vDate)
'************************************************************************
'*  関数名      : Function cfFormatDateTime
'*  機能概要    : 入力されたDate型オブジェクトを"YYYY/MM/DD HH:MM:SS"形式文字列で取得する
'*  引数        : ByVal vDate : Date型オブジェクト(IN)
'*  戻り値      : "YYYY/MM/DD HH:MM:SS"
'*  備考        : コンピュータの設定に依存しない
'*  更新履歴    : Rev 13.12.18 新規作成 by 吉村
'************************************************************************
	cfFormatDateTime = DatePart("yyyy",vDate) & "/" & Right("0" & DatePart("m",vDate), 2) & "/" & Right("0" & DatePart("d",vDate), 2) & " " & Right("0" & DatePart("h",vDate), 2) & ":" & Right("0" & DatePart("n",vDate), 2) & ":" & Right("0" & DatePart("s",vDate), 2)
End Function

Function cfFormatDateTime_YYYYMMDDHHMMSS(ByVal vDate)
'************************************************************************
'*  関数名      : Function cfFormatDateTime_YYYYMMDDHHMMSS
'*  機能概要    : 入力されたDate型オブジェクトを"yyyyMMddHHmmss"形式(区切り文字なし)文字列で取得する
'*  引数        : ByVal vDate : Date型オブジェクト(IN)
'*  戻り値      : "yyyyMMddHHmmss"
'*  備考        : コンピュータの設定に依存しない
'*  更新履歴    : Rev 14.2.26  新規作成 by 吉村
'************************************************************************
	cfFormatDateTime_YYYYMMDDHHMMSS = DatePart("yyyy",vDate) & Right("0" & DatePart("m",vDate), 2) & Right("0" & DatePart("d",vDate), 2) & Right("0" & DatePart("h",vDate), 2) & Right("0" & DatePart("n",vDate), 2) & Right("0" & DatePart("s",vDate), 2)
End Function

Function cfFormatDateYMD(ByVal vDate)
'************************************************************************
'*  関数名      : Function cfFormatDateYMD
'*  機能概要    : 入力されたDate型オブジェクトを"YYYY/MM/DD"形式文字列で取得する
'*  引数        : ByVal vDate : Date型オブジェクト(IN)
'*  戻り値      : "YYYY/MM/DD"
'*  備考        : コンピュータの設定に依存しない
'*  更新履歴    : Rev 13.12.18 新規作成 by 吉村
'************************************************************************
	cfFormatDateYMD = DatePart("yyyy",vDate) & "/" & Right("0" & DatePart("m",vDate), 2) & "/" & Right("0" & DatePart("d",vDate), 2)
End Function

Function cfFormatDateTimeYMDHM(ByVal vDate)
'************************************************************************
'*  関数名      : Function cfFormatDateTimeYMDHM
'*  機能概要    : 入力されたDate型オブジェクトを"YYYY/MM/DD HH:MM"形式文字列で取得する
'*  引数        : ByVal vDate : Date型オブジェクト(IN)
'*  戻り値      : "YYYY/MM/DD HH:MM"
'*  備考        : コンピュータの設定に依存しない
'*  更新履歴    : Rev 16.12.26 新規作成 by 吉村
'************************************************************************
	cfFormatDateTimeYMDHM = DatePart("yyyy",vDate) & "/" & Right("0" & DatePart("m",vDate), 2) & "/" & Right("0" & DatePart("d",vDate), 2) & " " & Right("0" & DatePart("h",vDate), 2) & ":" & Right("0" & DatePart("n",vDate), 2)
End Function

Function cfFormatDateNengappi(ByVal vDate)
'************************************************************************
'*  関数名      : Function cfFormatDateNengappi
'*  機能概要    : 入力されたDate型オブジェクトを"yyyy年MM月dd日"形式文字列で取得する
'*  引数        : ByVal vDate : Date型オブジェクト(IN)
'*  戻り値      : "yyyy年MM月dd日"
'*  備考        : コンピュータの設定に依存しない
'*  更新履歴    : Rev 14.12.18 新規作成 by 吉村
'*              : Rev 15.1.21  バグ修正 by 吉村
'************************************************************************
    cfFormatDateNengappi = DatePart("yyyy",vDate) & "年" & Right("0" & DatePart("m",vDate), 2) & "月" & Right("0" & DatePart("d",vDate), 2) & "日"
End Function

Function cfFormatDateTimeNengappiHM(ByVal vDate)
'************************************************************************
'*  関数名      : Function cfFormatDateTimeNengappiHM
'*  機能概要    : 入力されたDate型オブジェクトを"yyyy年MM月dd日 HH:MM"形式文字列で取得する
'*  引数        : ByVal vDate : Date型オブジェクト(IN)
'*  戻り値      : "yyyy年MM月dd日 HH:MM"
'*  備考        : コンピュータの設定に依存しない
'*  更新履歴    : Rev 16.12.26 新規作成 by 吉村
'************************************************************************
    cfFormatDateTimeNengappiHM = DatePart("yyyy",vDate) & "年" & Right("0" & DatePart("m",vDate), 2) & "月" & Right("0" & DatePart("d",vDate), 2) & "日 " & Right("0" & DatePart("h",vDate), 2) & ":" & Right("0" & DatePart("n",vDate), 2)
End Function



'******
'*----- セッション・画面利用制御
'******

Class SpecificInfo
'************************************************************************
'*  クラス名    : SpecificInfo
'*  機能概要    : 画面別固有情報オブジェクト
'*  備考        : このオブジェクトの値は画面側で設定し、共通部品などでは参照のみとすること
'*  更新履歴    : Rev 16.11.2  No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*              : Rev 16.12.27 blnCompatibleBackToMenuを追加 by 吉村
'************************************************************************
    Public strId                '固有ID
    Public lngSystemPortalId    'ポータルシステムID
    Public strTitleBrowser      '画面タイトル（※ブラウザのタイトルバーのもの）
    Public strSystemCss         '機能別スタイルCSS
    Public strProgramCss        'プログラム固有CSS
    Public strProgramJs         'プログラム固有JS
    Public blnCompatibleBackToMenu  '既存互換フラグ（メニューに戻るときの確認処理）
    
    Public Sub Class_Initialize() '初期化処理（定義必須）
        blnCompatibleBackToMenu = False
    End Sub
    Public Sub Class_Terminate() '後処理（定義必須）
    End Sub
    
    Public Property Get strComType()
    '************************************************************************
    '*  関数名      : Public Property Get strComType
    '*  機能概要    : ログオンユーザ利用者区分の取得
    '*  引数        : 無し
    '*  戻り値      : ログオンユーザ利用者区分
    '************************************************************************
        strComType = Trim(Session("ComType"))
    End Property
    
    Public Property Get strWkComType()
    '************************************************************************
    '*  関数名      : Public Property Get strWkComType
    '*  機能概要    : 利用者区分の取得
    '*  引数        : 無し
    '*  戻り値      : 利用者区分
    '************************************************************************
        strWkComType = Trim(Session("wk_ComType"))
    End Property
    
    Public Property Get IsAspit()
    '************************************************************************
    '*  関数名      : Public Property Get IsAspit
    '*  機能概要    : Aspit管理者か否かの取得
    '*  引数        : 無し
    '*  戻り値      : Aspit管理者か否か
    '************************************************************************
        IsAspit = (Trim(Session("ComType")) = CON_ASPIT)
    End Property
    
    Public Property Get IsTenpo()
    '************************************************************************
    '*  関数名      : Public Property Get IsTenpo
    '*  機能概要    : 店舗ユーザか否かの取得
    '*  引数        : 無し
    '*  戻り値      : 店舗ユーザか否か
    '************************************************************************
        IsTenpo = (Trim(Session("wk_ComType")) = CON_TENPO)
    End Property
    
    Public Property Get lngLogonKigyoCd()
    '************************************************************************
    '*  関数名      : Public Property Get lngLogonKigyoCd
    '*  機能概要    : ログオン企業CDの取得
    '*  引数        : 無し
    '*  戻り値      : ログオン企業CD
    '************************************************************************
        lngLogonKigyoCd = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    End Property
    
    Public Property Get lngLogonTenpoCd()
    '************************************************************************
    '*  関数名      : Public Property Get lngLogonTenpoCd
    '*  機能概要    : ログオン店舗CDの取得
    '*  引数        : 無し
    '*  戻り値      : ログオン店舗CD
    '************************************************************************
        lngLogonTenpoCd = cfTryCLng(Trim(Session("wk_BrcCd")), 0)
    End Property
    
    Public Property Get strLogonUserId()
    '************************************************************************
    '*  関数名      : Public Property Get strLogonUserId
    '*  機能概要    : ログオンユーザの取得
    '*  引数        : 無し
    '*  戻り値      : ログオンユーザ
    '************************************************************************
        strLogonUserId = Trim(Session("LogonId"))
    End Property
End Class

Function cfSessionCheck_t()
'************************************************************************
'*  関数名      : Function cfSessionCheck_t
'*  機能概要    : 新システム向けセッションチェック
'*  引数        : 無し
'*  戻り値      : True:チェックOK、False:チェックNG
'*  備考        : 今後は順次、以下のいずれかと差し替える方向
'*              : ・cfValidateSessionConnection（Ajax呼び出しされる画面）
'*              : ・cfValidateSessionAndRedirectLogon（非Ajax）
'*  更新履歴    : Rev 11.6.1   新規作成 by 鈴木
'*              : Rev 16.9.6   No.16_028 スマホ一発発注　他 無意味な関数呼び出しを削除 by 吉村
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
    Dim xblnConnected
    
    'セッションチェック処理後、リダイレクト処理を行う
    xblnConnected = cfValidateSessionForMenuless()
    cfSessionCheck_t = cfStandardRedirectLogon(xblnConnected, Nothing)
    
End Function


Function cfValidateSessionConnection()
'************************************************************************
'*  関数名      : Function cfValidateSessionConnection
'*  機能概要    : 新システム向けセッションチェック
'*              :   ・マルチウィンドウ操作時などに起こる中途半端なセッション状態のチェックに対応
'*              :   ・ProcIDの再セットに対応
'*  引数        : 無し
'*  戻り値      : True:チェックOK、False:チェックNG
'*  備考        : cfSessionCheck_t(Rev 11.6.1)をベースに作成
'*              : wk_ComCdなどが未設定の機能（TOP画面など）では利用しない事
'*              : 非Ajax画面ではRev 16.9.6以降、順次cfValidateSessionAndRedirectLogonに差し替えること。
'*              : Ajax呼び出しされる画面では、Rev 16.9.6以降もこのまま。
'*  更新履歴    : Rev 15.10.15 新規作成 by 鈴木
'*              : Rev 16.9.6   No.16_028 スマホ一発発注　他 無意味な関数呼び出しを削除 by 吉村
'*              : Rev 17.4.24  No.17_011 【タイムアウト・内部エラー改善②】エラー抑止のためcfGetStrCheckDate()を使用するように修正 by 吉村
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
    Dim xblnConnected
    Dim xstrAjaxProcID
    
    'セッションチェック処理後、リダイレクト処理を行う
    xblnConnected = cfValidateSessionForMenuless()
    cfValidateSessionConnection = cfStandardRedirectLogon(xblnConnected, Nothing)
    
    If cfValidateSessionConnection Then
        'Ajax共通関数でProcIDが指定されている場合、SESSIONに再セット
        xstrAjaxProcID = cfGetStrAjaxProcID()
        If xstrAjaxProcID <> "" Then
            SESSION("PROCID") = xstrAjaxProcID
        End If
    End If

End Function

Function cfGetStrCheckDate()
'************************************************************************
'*  関数名      : Function cfGetStrCheckDate
'*  機能概要    : Request("hidSessionCheck_SystemDate")の取得（エラー抑止）
'*  引数        : 無し
'*  戻り値      : Request("hidSessionCheck_SystemDate")
'*  備考        : エラー防止のため、「On Error Resume Next」を利用
'*              : Rev 17.11.27 No.17_034 PHPログオン対応で呼び出されなくなった
'*  更新履歴    : Rev 17.4.24  No.17_011 【タイムアウト・内部エラー改善②】新規作成 by 吉村
'************************************************************************
    cfGetStrCheckDate = ""
On Error Resume Next
    cfGetStrCheckDate = Trim(CStr(Request("hidSessionCheck_SystemDate")))
    If err <> 0 Then
        Call csOutputLogTxt(err.number, "cfGetStrCheckDate(vbs_vbscript_core.asp):" & err.Description, "Error", "common")
        Call csOutputLogTxt(err.number, "cfGetStrCheckDate(vbs_vbscript_core.asp):Request.QueryString=" & Request.QueryString, "Error", "common")
        Call csOutputLogTxt(err.number, "cfGetStrCheckDate(vbs_vbscript_core.asp):Request.Form=" & Request.Form, "Error", "common")
    End If
End Function

Function cfGetStrAjaxProcID()
'************************************************************************
'*  関数名      : Function cfGetStrAjaxProcID
'*  機能概要    : Request("__AjaxProcID__")の取得（エラー抑止）
'*  引数        : 無し
'*  戻り値      : Request("__AjaxProcID__")
'*  備考        : エラー防止のため、「On Error Resume Next」を利用
'*  更新履歴    : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) 新規作成 by 吉村み
'************************************************************************
    cfGetStrAjaxProcID = ""
On Error Resume Next
    cfGetStrAjaxProcID = Trim(CStr(Request("__AjaxProcID__")))
    If err <> 0 Then
        Call csOutputLogTxt(err.number, "cfGetStrAjaxProcID(vbs_vbscript_core.asp):" & err.Description, "Error", "common")
        Call csOutputLogTxt(err.number, "cfGetStrAjaxProcID(vbs_vbscript_core.asp):Request.QueryString=" & Request.QueryString, "Error", "common")
        Call csOutputLogTxt(err.number, "cfGetStrAjaxProcID(vbs_vbscript_core.asp):Request.Form=" & Request.Form, "Error", "common")
    End If
End Function

Function cfValidateSessionAndRedirectLogon(ByVal vobjSpecificInfo)
'************************************************************************
'*  関数名      : Function cfValidateSessionAndRedirectLogon
'*  機能概要    : 新システム向けセッションチェック(簡単ログオン対応・非Ajax用)
'*  引数        : ByVal vobjSpecificInfo : 画面別固有情報オブジェクト(※簡単ログオンリンク画面からの遷移が無い画面ならNothing可)
'*  戻り値      : True :後続処理の継続ＯＫ
'*              : False:リダイレクトまたは画面表示まで終了のため、後続処理中断
'*  備考        : ○作成ベース
'*              :   cfValidateSessionConnection(Rev 15.10.15)をベースに作成
'*              : 
'*              : ○対応機能
'*              : ・マルチウィンドウ操作時などに起こる中途半端なセッション状態のチェックに対応
'*              : ☆簡単ログオンリンク画面からの遷移時は、お気に入り追加用画面を表示
'*              : ☆簡単ログオン用ブックマークからの遷移時はログオン画面にリダイレクト
'*              : 
'*              : ○注意点
'*              : ・wk_ComCdなどが未設定の機能（TOP画面など）では利用しない事
'*              : ・vbs_html.aspのINCLUDEが前提。
'*              : ・Ajax呼び出しされる画面では使わないこと。
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*              : Rev 16.11.2  No.16_028 スマホ一発発注　他 引数を変更等 by 吉村
'*              : Rev 17.4.24  No.17_011 【タイムアウト・内部エラー改善②】エラー抑止のためcfGetStrCheckDate()を使用するように修正 by 吉村
'*              : Rev 17.11.15  No.17_034 PHPログオン対応 by 松尾
'************************************************************************
    Dim xblnConnected
    
    'セッションチェック処理後、リダイレクト処理を行う
    xblnConnected = cfValidateSessionForMenuless()
    cfValidateSessionAndRedirectLogon = cfStandardRedirectLogon(xblnConnected, vobjSpecificInfo)
    
End Function


Function cfValidateSessionForMenuless()
'************************************************************************
'*  関数名      : Function cfValidateSessionForMenuless
'*  機能概要    : 新システム向けセッションチェック(簡単ログオン対応・メニュー非経由画面用)
'*  引数        : 無し
'*  戻り値      : True :接続有効
'*              : False:切断状態
'*  備考        : ポータルTOP画面などのwk_ComCdなどが未設定の機能用のセッションチェック処理
'*              : ○注意点
'*              : ・cfValidateSessionAndRedirectLogonとは異なり、リダイレクトを全く行わない
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*              : Rev 17.11.15 No.17_034 PHPログオン対応 by 松尾
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
    Dim xobjConn
    
    cfValidateSessionForMenuless = False
On Error Resume Next
    'DB接続
    Set xobjConn = CreateObject("ADODB.Connection")
    xobjConn.Provider = "SQLOLEDB"
    xobjConn.ConnectionString = DB_CONNECTSTRING_MSSQL
    xobjConn.Open
    If err <> 0 Then
        'DB接続失敗
        Call csWriteLogForDebug(err.number, "cfValidateSessionForMenuless(vbs_vbscript_core.asp):DB接続失敗:" & err.Description, "Error", "common")
        Set xobjConn = Nothing
        Exit Function
    End If
    
    'ログオンチェック
    If Not cfValidateLogon_WithKU(xobjConn) Then
        xobjConn.Close
        Set xobjConn = Nothing
        Exit Function
    End If
    
    '・DB接続解放
    xobjConn.Close
    Set xobjConn = Nothing
    
    cfValidateSessionForMenuless = True
    
End Function

Function cfValidateLogon_WithKU(ByVal vobjConn)
'************************************************************************
'*  関数名      : Function cfValidateLogon_WithKU
'*  機能概要    : ログオンチェック処理（PHP対応セッションチェック処理部品・簡単ログオン対応あり）。
'*  引数        : ByVal vobjConn : ADODB.Connectionオブジェクト
'*  戻り値      : ログオンＮＧの場合False
'*  備考        : DB接続済みが前提
'*              : PHPのAspitAuthComponentの「validateLogon()」と同様の処理を実施
'*              : vbscript.asp版との差は簡単ログオン機能の有無
'*  更新履歴    : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
    Dim objBookmarkEncoder
    Dim xstrKuValue
    Dim xstrKuKigyoCd
    Dim xstrKuUserId
    Dim xstrAspitId
    Dim xstrSessionUpdate
    Dim xstrMenuId
    
    cfValidateLogon_WithKU = False
    
    
    xstrKuValue = Trim(CStr(Request("ku")))
    If xstrKuValue <> "" Then
        '簡単ログオン用ブックマークからの遷移時
        Set objBookmarkEncoder = New BookmarkEncoder
        If objBookmarkEncoder.Decode(xstrKuValue) Then
            xstrKuKigyoCd = objBookmarkEncoder.KigyoCd
            xstrKuUserId = objBookmarkEncoder.UserId
        Else
            Set objBookmarkEncoder = Nothing
            Exit Function
        End If
        Set objBookmarkEncoder = Nothing
    Else
        xstrKuKigyoCd = ""
        xstrKuUserId = ""
    End If
    
    '・ドメインクッキーからAspitID取得
    xstrAspitId       = Trim(CStr(Request.Cookies("AspitID")))
    xstrSessionUpdate = Trim(CStr(Request.Cookies("SessionUpdate")))
    xstrMenuId        = Trim(CStr(Request.Cookies("MenuId")))
    If Len(xstrAspitId) <> 60 Then
        'AspitID取得失敗or不正・未ログオン
        Call csWriteLogForDebug(err.number, "cfValidateLogon_WithKU(vbs_vbscript_core.asp):AspitID取得失敗or不正:" & err.Description, "Error", "common")
        Exit Function
    End If
    
    '・最終アクセス日時の更新
    If Not cfUpdateAccessDate(xstrAspitId, xstrKuKigyoCd, xstrKuUserId, vobjConn) Then
        'セッションタイムアウト
        Call csWriteLogForDebug(err.number, "cfValidateLogon_WithKU(vbs_vbscript_core.asp):セッションタイムアウト:" & err.Description, "Error", "common")
        Exit Function
    End If
    
    '・セッションのAspitID確認
    If xstrAspitId <> SESSION("AspitID") Or xstrSessionUpdate <> SESSION("SessionUpdate") Then
        If xstrAspitId <> SESSION("AspitID") Then
            Call csWriteLogForDebug(err.number, "cfValidateLogon_WithKU(vbs_vbscript_core.asp):セッション値の更新必要…" & vbCrLf & _
                                                "旧AspitID:" & SESSION("AspitID") & vbCrLf & "新AspitID:" & xstrAspitId, "Debug", "common")
        Else
            Call csWriteLogForDebug(err.number, "cfValidateLogon_WithKU(vbs_vbscript_core.asp):セッション値の更新必要…" & vbCrLf & _
                                                "旧SessionUpdate:" & SESSION("SessionUpdate") & vbCrLf & "新SessionUpdate:" & xstrSessionUpdate, "Debug", "common")
        End If
        'PHP未ログオン or 再ログオンの疑い・テーブルからログオン情報取得→SESSIONに設定
        If Not cfGetLogonInfoAndSetToSession(xstrAspitId, xstrSessionUpdate, vobjConn) Then
            '理論上考えられないが、エラー時はセッションタイムアウト扱い
            Call csWriteLogForDebug(err.number, "cfValidateLogon_WithKU(vbs_vbscript_core.asp):セッションタイムアウト2:" & err.Description, "Error", "common")
            Exit Function
        End If
    End If
    
    '・メニューIDセッション値 の更新
    If xstrKuValue <> "" Then
        '簡単ログオン用ブックマークからの遷移時は、メニューに戻る代わりにTOPに戻るようにする。
        Session("MenuId") = ""
    Else
        If IsNumeric(xstrMenuId) Then
            SESSION("MenuId") = xstrMenuId
        End If
    End If
    
    'ログオンチェックＯＫ
    cfValidateLogon_WithKU = True
    
End Function


Function cfStandardRedirectLogon(ByVal vblnConnected, ByVal vobjSpecificInfo)
'************************************************************************
'*  関数名      : Function cfStandardRedirectLogon
'*  機能概要    : セッションチェックの後続リダイレクト処理（基本的に内部用）
'*  引数        : ByVal vblnConnected      : セッションチェックの結果（True:接続有効、False:切断状態）
'*              : ByVal vobjSpecificInfo : 画面別固有情報オブジェクト(※簡単ログオンリンク画面からの遷移が無い画面ならNothing可)
'*  戻り値      : True :後続処理の継続ＯＫ
'*              : False:リダイレクトまたは画面表示まで終了のため、後続処理中断
'*  備考        : cfValidateSessionAndRedirectLogonから呼び出す以外は、
'*              : cfValidateSessionForMenuless()の利用画面であることが前提
'*              : ただし、ポータルTOP画面では使わないこと。
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*              : Rev 16.11.2  No.16_028 スマホ一発発注　他 引数を変更等 by 吉村
'************************************************************************
Const X_CON_LOGON_LINK_URL_PARTS = "tmfk70"
    
    cfStandardRedirectLogon = False
    
    If vblnConnected Then
        If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
            'デバイス対応チェック
            If agstrMultiDeviceFlag <> "1" Then
                'vbs_multidevice.aspを未INCLUDE → "この端末ではご利用できません。"画面にリダイレクト
                Response.Redirect (LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=4")
                Exit Function
            End If
        End If
        
        If InStr(Request.ServerVariables("HTTP_REFERER"), X_CON_LOGON_LINK_URL_PARTS) > 0 Then
            '簡単ログオンリンク画面からの遷移時 → お気に入り追加用画面を表示
            Call csCreateHtml_BookmarkRequestPage(vobjSpecificInfo)
        Else
            '通常の画面表示時 → 後続処理許可
            cfStandardRedirectLogon = True
        End If
    Else
        If Trim(CStr(Request("ku"))) <> "" Then
            '簡単ログオン用ブックマークからの遷移時 → ログオン画面にリダイレクトする画面を表示
            Call csCreateHtml_LogonRedirectPage()
        Else
            '通常のセッション切れ → セッションタイムアウト画面にリダイレクト
            Response.Redirect (LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=0")
        End If
    End If
    
End Function



Sub csCreateHtml_BookmarkRequestPage(ByVal vobjSpecificInfo)
'************************************************************************
'*  関数名      : Sub csCreateHtml_BookmarkRequestPage
'*  機能概要    : お気に入り追加用画面のHTMLを出力する(cfValidateSessionAndRedirectLogon用)
'*  引数        : ByVal vobjSpecificInfo : 画面別固有情報オブジェクト
'*  備考        : 
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*              : Rev 16.11.2  No.16_028 スマホ一発発注　他 引数を変更等 by 吉村
'************************************************************************
Dim xstrTitle
Dim xstrSubTitle
    xstrTitle = "ASPIT" & vobjSpecificInfo.strTitleBrowser & " - ショートカット"
    xstrSubTitle = vobjSpecificInfo.strTitleBrowser & "へのショートカットを作成できます"
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<html>
<head>
<%
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% = vobjSpecificInfo.strSystemCss %>">
<title>ASPIT<% cwStr(vobjSpecificInfo.strTitleBrowser) %> - ショートカット</title>
<style type="text/css">
<!--
<%
    Call csCreateCssOfBookmarkProcess(vobjSpecificInfo)
%>
-->
</style>
</head>
<body>
<div class="divHeader">
    <table width="800px">
    <tr height="80px">
        <td>
            <%'コマンド画面%>
            <div class="divCommand" style="z-index:11;">
                <div class="divImageBox">
                    <% Call csCommonCommandButton(vobjSpecificInfo.strTitleBrowser, Trim(Cstr(Request("hidStartMode"))), vobjSpecificInfo.lngSystemPortalId) %>
                    <img id="imgBackToPreUrl" class="img_right img_button" alt="戻る" title="戻る" src="<% cwStr(G_CON_IMG_CMD_BACK_TO_PREURL) %>" onclick="document.frmBack.submit()">
                </div>
            </div>
        </td>
    </tr>
    <tr>
        <td>
             <%'タイトル画面%>
            <div class="divTitle">
                <div class="divTitleBox1">
                    <div class="divTitleBox2">
                        <div class="divTitleBox3">
                            <% Call csWriteTitle2(xstrTitle, xstrSubTitle, False) %>
                        </div>
                    </div>
                </div>
            </div>
        </td>
    </tr>
    </table>
</div>
<%
    Call csCreateHtmlOfBookmarkProcess(vobjSpecificInfo)
%>
<form name="frmBack" action="<% cwStr(Request.ServerVariables("HTTP_REFERER")) %>" method="POST" target="_self" onsubmit="return false">
    <% Call csSessionCheck_hiddenHtml() %>
</form>
<script type="text/javascript">
    history.forward();
    <%' ヘルプボタン押下時処理 '%>
    var xImgHelp = document.getElementById("imgHelp");
    if (xImgHelp) {
        var xFuncShowHelp = (function() {
            window.open("../../../food/common_t/help/default.asp", "help", "toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
        });
        if (xImgHelp.addEventListener) {
            xImgHelp.addEventListener("click", xFuncShowHelp, false);
        } else if (xImgHelp.attachEvent)  {
            xImgHelp.attachEvent("onclick", xFuncShowHelp);
        }
    }
</script>
</body>
</html>
<%
End Sub

Sub csCreateCssOfBookmarkProcess(ByVal vobjSpecificInfo)
'************************************************************************
'*  関数名      : Sub csCreateCssOfBookmarkProcess
'*  機能概要    : お気に入り設定画面用CSSの作成
'*  引数        : ByVal vobjSpecificInfo : 画面別固有情報オブジェクト
'*  備考        : 
'*  更新履歴    : Rev 16.11.2  No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
%>
#imgBackToMenu {
    width:  148px;
    height: 152px;
}
#imgClose {
    width:  158px;
    height: 152px;
}
#imgBackToPreUrl {
    width:  158px;
    height: 152px;
}
div.divCommand {
    height: 155px;
}
div.divTitle {
    height: auto;
}
#divMain {
    position: relative;
    width: 800px;
    height: 300px;
}
#divOverview {
    margin: 20px 30px;
    width: 750px;
    height: 100px;
    padding: 5px;
    font-size: 19pt;
}
#divBookmarkProcess {
    margin: 50px 100px;
    width: 550px;
    height: 380px;
    border: 5px solid red;
    vertical-align: middle;
    padding: 10px;
    font-size: 25pt;
    font-weight: bold;
}
div.divTitleBox3 {
    font-size: 25pt;
}
span.spanSubTitle {
    font-size: 20pt;
}
<%
    Else
%>
#divMain {
    position: relative;
    width: 800px;
    height: 300px;
}
#divOverview {
    margin: 20px 30px;
    width: 750px;
    height: auto;
    padding: 5px;
    font-size: 13pt;
}
#divBookmarkProcess {
    margin: 40px 100px;
    width: 550px;
    height: auto;
    border: 5px solid red;
    vertical-align: middle;
    padding: 10px;
    font-size: 15pt;
    font-weight: bold;
}
<%
    End If
    If vobjSpecificInfo.strId = "portal" Then
%>
div.divImageBox {
    border-bottom-color: blue;
}
div.divTitleBox1 {
    border-left-color: blue;
}
div.divTitleBox2 {
    border-left-color: #9999FF;
}
<%
    End If
End Sub

Sub csCreateHtmlOfBookmarkProcess(ByVal vobjSpecificInfo)
'************************************************************************
'*  関数名      : Sub csCreateHtmlOfBookmarkProcess
'*  機能概要    : お気に入り設定画面用HTMLの作成
'*  引数        : ByVal vobjSpecificInfo : 画面別固有情報オブジェクト
'*  備考        : 
'*  更新履歴    : Rev 16.11.2  No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
Dim xUrl
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Or cfEqDeviceType(G_CON_DEVICE_TABLET) Then
        xUrl = LOAD_MAPPATH & "/food/common_t/help/bookmark/設定方法sp.pdf"
    Else
        xUrl = LOAD_MAPPATH & "/food/common_t/help/bookmark/設定方法pc.pdf"
    End If
%>
<div id="divMain">
    <div id="divOverview">
        この画面から<% cwStr(vobjSpecificInfo.strTitleBrowser) %>画面へのショートカットを作成すると<br>
        <% If vobjSpecificInfo.strId = "portal" Then %>
        企業コード・会員様コードの入力が不要になり、パスワード入力のみでログオンできるようになります。
        <% Else %>
        パスワード入力のみでログオンできるようになり、ログオン後すぐに<% cwStr(vobjSpecificInfo.strTitleBrowser) %>画面が表示されます。
        <% End If %>
    </div>
    <div id="divBookmarkProcess">
        <% cwStr(vobjSpecificInfo.strTitleBrowser) %>画面への簡単ログオン設定を行う場合は、<br>
        この画面のショートカットを作成してください。<br>
        <br>
        ショートカットの作成方法はこちら→<a href="<% cwStr(xUrl) %>" target="help">＜設定方法＞</a>
    </div>
</div>
<%
End Sub


Sub csCreateHtml_LogonRedirectPage()
'************************************************************************
'*  関数名      : Sub csCreateHtml_LogonRedirectPage
'*  機能概要    : ログオン画面にリダイレクトする画面のHTMLを出力する(cfValidateSessionAndRedirectLogon用)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*              : Rev 18.8.28  No.18_014 ポータル機能強 簡単ログオンの場合に旧ログオン画面への遷移をやめる by 鈴木
'************************************************************************
Dim xstrPath
    xstrPath = Trim(CStr(Request.ServerVariables("PATH_INFO")))
    If InStr(xstrPath, LOAD_MAPPATH) = 1 Then
        xstrPath = Mid(xstrPath, Len(LOAD_MAPPATH) + 1)
    Else
        xstrPath = ""
    End If
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<title>ポータルログオン画面</title>
<script type="text/javascript">
    history.forward();
</script>
</head>
<body>
<form name="frmRedirect" action="<% cwStr(LOAD_MAPPATH_2 & "/logon/index") %>" method="POST" target="_self" onsubmit="return false">
    <input type="hidden" name="kuValue" value="<% cwStr(Trim(CStr(Request("ku")))) %>">
    <input type="hidden" name="strPath" value="<% cwStr(xstrPath) %>">
</form>
</body>
<script type="text/javascript">
    document.frmRedirect.submit();
</script>
</html>
<%

End Sub

Class BookmarkEncoder
'************************************************************************
'*  クラス名    : BookmarkEncoder
'*  機能概要    : 簡単ログオン用のエンコード処理クラス
'*  備考        :
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    Private m_lngKigyoCd    '企業コード
    Private m_strUserId     'ユーザＩＤ
    Private m_strKuValue    'KU値（エンコード後文字列）
    
    Public Sub Class_Initialize() '初期化処理（定義必須）
        Call Clear()
    End Sub
    Public Sub Class_Terminate() '後処理（定義必須）
    End Sub
    Private Sub Clear()
        m_lngKigyoCd = 0
        m_strUserId  = ""
        m_strKuValue = ""
    End Sub
    
    Public Property Get KigyoCd()
    '************************************************************************
    '*  関数名      : Public Property Get KigyoCd
    '*  機能概要    : 企業コードの取得
    '*  引数        : 無し
    '*  戻り値      : 企業コード
    '************************************************************************
        KigyoCd = m_lngKigyoCd
    End Property
    
    Public Property Get UserId()
    '************************************************************************
    '*  関数名      : Public Property Get UserId
    '*  機能概要    : ユーザＩＤの取得
    '*  引数        : 無し
    '*  戻り値      : ユーザＩＤ
    '************************************************************************
        UserId = m_strUserId
    End Property
    
    Public Property Get KuValue()
    '************************************************************************
    '*  関数名      : Public Property Get KuValue
    '*  機能概要    : KU値（エンコード後文字列）の取得
    '*  引数        : 無し
    '*  戻り値      : KU値（エンコード後文字列）
    '************************************************************************
        KuValue = m_strKuValue
    End Property
    
    Public Function Encode(ByVal vlngKigyoCd, ByVal vstrUserId)
    '************************************************************************
    '*  関数名      : Public Function Encode
    '*  機能概要    : エンコード処理
    '*  引数        : ByVal vlngKigyoCd : 企業コード(IN)
    '*              : ByVal vstrUserId  : ユーザＩＤ(IN)
    '*  戻り値      : True:エンコード成功、False:エンコード失敗
    '*  備考        : エンコード結果はKuValueで取得すること
    '************************************************************************
        Dim xstrKigyoCd
        Dim xstrUserId
        Dim xMixed
        Dim xBase64
        
        Call Clear()
        On Error Resume Next
        
        m_lngKigyoCd = CLng(vlngKigyoCd)
        m_strUserId  = CStr(vstrUserId)
        
        xstrKigyoCd = Right("00000000" & CStr(m_lngKigyoCd), 8)
        xstrUserId  = Left(m_strUserId & "        ", 8)
        
        xMixed = Mid(xstrUserId,8,1) & Mid(xstrKigyoCd,1,1) & Mid(xstrUserId,7,1) & Mid(xstrKigyoCd,2,1) & Mid(xstrUserId,6,1) & Mid(xstrKigyoCd,3,1) & Mid(xstrUserId,5,1) & Mid(xstrKigyoCd,4,1) & Mid(xstrUserId,4,1) & Mid(xstrKigyoCd,5,1) & Mid(xstrUserId,3,1) & Mid(xstrKigyoCd,6,1) & Mid(xstrUserId,2,1) & Mid(xstrKigyoCd,7,1) & Mid(xstrUserId,1,1) & Mid(xstrKigyoCd,8,1)
        
        Dim objBASP
        Set objBASP = Server.CreateObject("BASP21")
        
        xBase64 = objBASP.Base64(xMixed, 0)
        m_strKuValue = Left(xBase64, Len(xBase64) - 2)
        
        If err = 0 Then
            Encode = True
        Else
            Encode = False
        End If
        Set objBASP = Nothing
    End Function
    
    Public Function Decode(ByVal vstrKuValue)
    '************************************************************************
    '*  関数名      : Public Function Decode
    '*  機能概要    : デコード処理
    '*  引数        : ByVal vstrKuValue : KU値（デコード対象文字列）(IN)
    '*  戻り値      : True:デコード成功、False:デコード失敗
    '*  備考        : デコード結果はUserId、KuValueで取得すること
    '************************************************************************
        Dim xstrKigyoCd
        Dim xstrUserId
        Dim xDecorded
        Dim xBase64
        
        Call Clear()
        On Error Resume Next
        
        m_strKuValue = CStr(vstrKuValue)
        
        Dim objBASP
        Set objBASP = Server.CreateObject("BASP21")
        
        xBase64 = m_strKuValue & "=="
        xDecorded = objBASP.Base64(xBase64, 1)
        
        xstrKigyoCd = Mid(xDecorded,2,1) & Mid(xDecorded,4,1) & Mid(xDecorded,6,1) & Mid(xDecorded,8,1) & Mid(xDecorded,10,1) & Mid(xDecorded,12,1) & Mid(xDecorded,14,1) & Mid(xDecorded,16,1)
        xstrUserId  = Mid(xDecorded,15,1) & Mid(xDecorded,13,1) & Mid(xDecorded,11,1) & Mid(xDecorded,9,1) & Mid(xDecorded,7,1) & Mid(xDecorded,5,1) & Mid(xDecorded,3,1) & Mid(xDecorded,1,1)
        
        m_lngKigyoCd = CLng(xstrKigyoCd)
        m_strUserId  = Trim(xstrUserId)
        
        
        If err = 0 Then
            Decode = True
        Else
            Decode = False
        End If
        Set objBASP = Nothing
    End Function
End Class






Function cfValidateLoginStatus()
'************************************************************************
'*  関数名      : Function cfValidateLoginStatus
'*  機能概要    : ログインチェック
'*  引数        : 無し
'*  戻り値      : True :後続処理の継続ＯＫ
'*              : False:リダイレクトのため、後続処理中断
'*  備考        : cfSessionSetの代替処理。
'*              : 事前にDB接続を行うこと。
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*              : Rev 16.11.9  仕入先営業所ログイン時のログインチェック不備を修正 by 高木
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    cfValidateLoginStatus = True
    
    Select Case CStr(Session("COMTYPE"))
    Case CON_SIIRE
        Set xParameterList = New ParameterList
        xSql = "SELECT * FROM M_仕入先 WHERE 仕入先CD = ?"
        Call xParameterList.AddNumeric(Session("ComCD"), 8, 0)
        Set xDBResult = cfIsExistData(xSql, xParameterList, "cfValidateLoginStatus(vbs_vbscript_core.asp)")
        If xDBResult.Code <> SQL_SUCCESS Then
            cfValidateLoginStatus = False
        Else
            If Session("BrcCD") <> "0" Then
                Set xParameterList = New ParameterList
                xSql = "SELECT * FROM M_仕入先営業所 WHERE 仕入先CD = ? AND 営業所CD = ?"
                Call xParameterList.AddNumeric(Session("ComCD"), 8, 0)
                Call xParameterList.AddNumeric(Session("BrcCD"), 3, 0)
                Set xDBResult = cfIsExistData(xSql, xParameterList, "cfValidateLoginStatus(vbs_vbscript_core.asp)")
                If xDBResult.Code <> SQL_SUCCESS Then
                    cfValidateLoginStatus = False
                End If
            End If
        End If
        
    Case CON_HONBU,CON_TENPO
        If Session("wk_ComCD") <> "0" Then
            Set xParameterList = New ParameterList
            xSql = "SELECT * FROM M_企業 WHERE 企業CD = ?"
            Call xParameterList.AddNumeric(Session("ComCD"), 8, 0)
            Set xDBResult = cfIsExistData(xSql, xParameterList, "cfValidateLoginStatus(vbs_vbscript_core.asp)")
            If xDBResult.Code <> SQL_SUCCESS Then
                cfValidateLoginStatus = False
            End If
        End If
        If Session("BrcCD") <> "0" Then
            Set xParameterList = New ParameterList
            xSql = "SELECT * FROM M_店舗 WHERE 企業CD = ? AND 店舗CD = ?"
            Call xParameterList.AddNumeric(Session("ComCD"), 8, 0)
            Call xParameterList.AddNumeric(Session("BrcCD"), 4, 0)
            Set xDBResult = cfIsExistData(xSql, xParameterList, "cfValidateLoginStatus(vbs_vbscript_core.asp)")
            If xDBResult.Code <> SQL_SUCCESS Then
                cfValidateLoginStatus = False
            End If
        End If
    Case Else
        Exit Function
    End Select
    
    If cfValidateLoginStatus = False Then
        'セッションタイムアウト画面にリダイレクト
        Response.Redirect ("../../../food/common/errorselect.asp?errorCd=1")
    End If
    
End Function



Function cfGetSecureToken()
'************************************************************************
'*  関数名      : Function cfGetSecureToken
'*  機能概要    : CSRF対策のトークン取得処理
'*  引数        : 無し
'*  戻り値      : CSRF対策のトークン
'*  備考        : 当面は固定で"SecureToken"を返却する
'*  更新履歴    : Rev 14.12.18 新規作成 by 吉村
'************************************************************************
    cfGetSecureToken = "SecureToken"
'MEMO
'○簡易実装案：セッションID
'    cfGetSecureToken = Session.SessionID
'○理想的な実装案：GUID
'・まず、以下をログイン時に実施して、セッション変数にGUIDを格納
'    Dim xTypeLib
'    Set xTypeLib = Server.CreateObject("Scriptlet.TypeLib")
'    Session("SecureToken") = xTypeLib.GUID
'    Set xTypeLib = Nothing
'・この関数でセッション変数からGUIDを取得して返却
'    cfGetSecureToken = Session("SecureToken")
End Function

Function cfSecureCheck()
'************************************************************************
'*  関数名      : Function cfGetSecureToken
'*  機能概要    : CSRF対策のチェック処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 更新系asp処理でセッションチェック後に使用すること。
'*              : False時はResponse.Endで以降の処理を中断すること。
'*              : 更新系asp処理以外では使用しないこと。
'*  更新履歴    : Rev 14.12.18 新規作成 by 吉村
'************************************************************************
    cfSecureCheck = False
    If cfGetSecureToken() = Request("SecureToken") Then
        cfSecureCheck = True
    Else
        Response.Redirect ("../../../food/common/errorselect.asp?errorCd=3")
    End If
End Function

Sub csSessionSetLogonDevice_t()
'************************************************************************
'*  関数名      : csSessionSetLogonDevice_t
'*  機能概要    : commonのcsSessionSetLogonDeviceの互換。
'*  引数        : なし
'*  備考        : この関数は新規に使用しないこと。
'*              : デバイス判定は
'*              :   Function cfEqDeviceType(ByVal vDeviceType)
'*              : で行うこと
'*  更新履歴    : Rev 12.1.16 新規作成 by 吉村
'*              : Rev 15.6.22  デバイス判定対応 by 樋野
'************************************************************************

    'ここにあった判定処理はログイン時に実施(Rev 15.6.22)

End Sub

Function cfCheckUseFunction_t(ByVal xProcId, ByVal xDBFlg)
'************************************************************************
'*  関数名      : Function cfCheckUseFunction_t
'*  機能概要    : 新システム向けユーザ使用チェック（リンク表示判断用）
'*  引数        : ByVal xProcId：ﾌﾟﾛｸﾞﾗﾑID
'*              : ByVal xDBFlg ：DB接続ﾌﾗｸﾞ
'*  戻り値      : True:チェックOK、False:チェックNG
'*  備考        :
'*  更新履歴    : Rev 11.9.3 新規作成 by 土井
'************************************************************************
Dim xValue

	cfCheckUseFunction_t = True

	On Error Resume Next

	If CLng(Session("ComType")) = 1 Then
		' 対象ﾕｰｻﾞが管理者ならば全ての画面は表示可能
		Exit Function
	End If
	
	If xDBFlg = "" Then 
		xDBFlg = False
	End If
	
	xStr = " select * from M_ﾒﾆｭｰ定義 where ﾒﾆｭｰID in ( "
	xStr = xStr & " select ﾒﾆｭｰ番号 from M_ﾒﾆｭｰ管理 where 企業CD = " & Session("ComCD")
	xStr = xStr & " and ユーザID = '" & Session("LogonID") & "' "
	xStr = xStr & " and LinkURL like '%" & xProcId & "%' ) "
	xStr = xStr & " and GPID = " & Session("ComType")
	xStr = xStr & " and ﾒﾆｭｰID not in ( "
	xStr = xStr & " select ﾒﾆｭｰID from M_未使用PGﾒﾆｭｰ "
	xStr = xStr & " where 企業CD = " & Session("ComCD")
	xStr = xStr & " and ユーザID = '" & Session("LogonID") & "' "
	xStr = xStr & " and GPID = " & Session("ComType")
	xStr = xStr & " and 表示ﾌﾗｸﾞ = 0"
	xStr = xStr & " and LinkURL like '%" & xProcId & "%' ) "

	Select Case cfGetSearchData(xStr, xValue, xDBFlg)
	Case SQL_DATA_NONE
		cfCheckUseFunction_t = False
	Case Else
	End Select

End Function



'******
'*----- 情報取得関数群
'******

Function cfGetServerName()
'************************************************************************
'*  関数名      : cfGetServerName
'*  機能概要    : サーバー名の取得
'*  引数        : なし
'*  戻り値      : サーバー名
'*  備考        : 
'*  更新履歴    : Rev 14.8.18 新規作成 by 吉村
'************************************************************************
	Dim xobjWshNetwork
	cfGetServerName = ""
On Error Resume Next
	Set xobjWshNetwork = CreateObject("WScript.Network")
	cfGetServerName = Left(xobjWshNetwork.ComputerName, 20)
	Set xobjWshNetwork = Nothing
End Function


Function csLoadCookie(ByVal vKey, ByVal vDefault)
'************************************************************************
'*  関数名      : csLoadCookie
'*  機能概要    : クッキー読込（文字列）
'*  引数        : ByVal vKey     : キー文字列
'*              : ByVal vDefault : デフォルト値
'*  戻り値      : クッキー読込んだ値、またはvDefault
'*  備考        : デフォルト値が不要な場合は、common/vbscript.aspの
'*              : cfGetRequestCookie(ByVal vKey)を使用すること。
'*  更新履歴    : Rev 15.4.3 新規作成 by 吉村
'************************************************************************
    csLoadCookie = cfNullToDefault(cfGetRequestCookie(vKey), vDefault)
End Function

Function csLoadCookieInt(ByVal vKey, ByVal vDefault)
'************************************************************************
'*  関数名      : csLoadCookieInt
'*  機能概要    : クッキー読込（Int型）
'*  引数        : ByVal vKey     : キー文字列
'*              : ByVal vDefault : デフォルト値
'*  戻り値      : クッキー読込んだ値、またはvDefault
'*  備考        : 
'*  更新履歴    : Rev 15.4.3 新規作成 by 吉村
'************************************************************************
    csLoadCookieInt = cfTryCInt(cfGetRequestCookie(vKey), vDefault)
End Function

Function csLoadCookieBool(ByVal vKey, ByVal vDefault)
'************************************************************************
'*  関数名      : csLoadCookieBool
'*  機能概要    : クッキー読込（Bool型）
'*  引数        : ByVal vKey     : キー文字列
'*              : ByVal vDefault : デフォルト値
'*  戻り値      : (クッキー存在時)クッキー値＝"1"の場合True、クッキー値≠"1"の場合False、クッキーが存在しない場合:vDefault
'*  備考        : 
'*  更新履歴    : Rev 15.4.3 新規作成 by 吉村
'************************************************************************
    Dim xValue
    xValue = cfNullToDefault(cfGetRequestCookie(vKey), "")
    If xValue = "" Then
        csLoadCookieBool = CBool(vDefault)
    Else
        csLoadCookieBool = (xValue = "1")
    End If
End Function


'******
'*----- デバイス判定関数
'******

Function cfEqDeviceType(ByVal vDeviceType)
'************************************************************************
'*  関数名      : Function cfEqDeviceType
'*  機能概要    : デバイス種別を判定して返却する。
'*  引数        : ByVal vDeviceType デバイス種別定数
'*  戻り値      : デバイスが指定に合致する場合True
'*  備考        : 使い方）
'*              : If cfEqDeviceType(G_CON_DEVICE_PC) Then
'*              :     'PCの場合
'*              : End If
'*              : If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
'*              :     'スマートフォンの場合
'*              : End If
'*              : If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
'*              :     'タブレットの場合
'*              : End If
'*              : If cfEqDeviceType(G_CON_DEVICE_IOS) Then
'*              :     'iPhone or iPadの場合
'*              : End If
'*              : If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
'*              :     'Androidの場合
'*              : End If
'*              : If cfEqDeviceType(G_CON_DEVICE_IPHONE) Then
'*              :     'iPhoneの場合
'*              : End If
'*              : If cfEqDeviceType(G_CON_DEVICE_IPAD) Then
'*              :     'iPadの場合
'*              : End If
'*              : If cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
'*              :     'Android携帯の場合
'*              : End If
'*              : If cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then
'*              :     'Androidタブレットの場合
'*              : End If
'*              : If cfEqDeviceType(G_CON_DEVICE_VX_100) Then
'*              :     'VX-100の場合
'*              : End If
'*  更新履歴    : Rev 11.6.30  新規作成 by 吉村
'************************************************************************
Dim xBitAnd
	'ビット演算で判定
	xBitAnd = CInt(CInt(vDeviceType) And cfGetDeviceType())
	If CInt(vDeviceType) = xBitAnd Then
		cfEqDeviceType = True
	Else
		cfEqDeviceType = False
	End If
End Function

Dim agintDeviceType
	agintDeviceType = 0

Function cfGetDeviceType()
'************************************************************************
'*  関数名      : Sub cfGetDeviceType
'*  機能概要    : デバイス種別を取得する（ユーザエージェントから判定）。
'*  引数        : なし
'*  戻り値      : 現時点では以下の値のいずれか
'*              : ・G_CON_DEVICE_PC(PC)
'*              : ・G_CON_DEVICE_IPHONE(iPhone)
'*              : ・G_CON_DEVICE_IPAD(iPad)
'*              : ・G_CON_DEVICE_ANDROID_PHONE(Android携帯)
'*              : ・G_CON_DEVICE_ANDROID_TABLET(Androidタブレット)
'*              : ・G_CON_DEVICE_ANDROID_VX_100(Androidタブレット扱いのVX-100)
'*  備考        : ★★★★★★★★★★★★★★★★★★★★★★★★★★★
'*              : ★                                                  ★
'*              : ★    共通関数内専用です！                          ★
'*              : ★    通常画面ではcfEqDeviceTypeを使用すること！！  ★
'*              : ★                                                  ★
'*              : ★★★★★★★★★★★★★★★★★★★★★★★★★★★
'*  更新履歴    : Rev 11.6.30  新規作成 by 吉村
'*              : Rev 13.9.11  VX-100の新型に対応 by 吉村
'*              : Rev 14.9.8   LaVieTab PC-TE510S1に対応 by 吉村
'*              : Rev 15.1.21  D000-000019に対応 by 山村
'*              : Rev 15.5.12  D000-000013に対応 by 安田
'*              : Rev 15.6.22  デバイス判定対応 by 樋野
'************************************************************************

    'ここにあった判定処理はログイン時に実施(Rev 15.6.22)

    cfGetDeviceType = CInt(Session("DeviceNumber"))

End Function



'******
'*----- タイトル関連
'******

Sub csWriteTitle(ByVal vstrTitle, ByVal vblnConst_DebugMode)
'************************************************************************
'*  関数名      : Sub csWriteTitle
'*  機能概要    : タイトル文字列の出力
'*  引数        : ByVal vstrTitle            : タイトル文字列(IN)
'*              : ByVal vblnConst_DebugMode  : デバッグモードフラグ(IN)
'*  備考        : 既存互換で残してある・新規での使用禁止
'*  更新履歴    : Rev 13.8.23  新規作成 by 吉村
'************************************************************************
	If vblnConst_DebugMode Then
		Response.Write vstrTitle & "<span class=""forMessage"" style=""font-size:12px;"">★デバッグモード★</span>"
	Else
		Response.Write vstrTitle
	End If
End Sub

Sub csWriteTitle2(ByVal vstrTitle, ByVal vstrSubTitle, ByVal vblnConst_DebugMode)
'************************************************************************
'*  関数名      : Sub csWriteTitle2
'*  機能概要    : タイトル文字列の出力
'*  引数        : ByVal vstrTitle            : タイトル文字列(IN)
'*              : ByVal vstrSubTitle         : サブタイトル文字列(IN)
'*              : ByVal vblnConst_DebugMode  : デバッグモードフラグ(IN)
'*  備考        : サブタイトル追加版
'*              : 既存互換で残してある・新規での使用禁止
'*  更新履歴    : Rev 13.10.29 新規作成 by 吉村
'************************************************************************
	Response.Write vstrTitle
	If vblnConst_DebugMode Then
		Response.Write "<span class=""forMessage"" style=""font-size:12px;"">★デバッグモード★</span>"
	End If
	If Not(IsNull(vstrSubTitle)) And vstrSubTitle <> "" Then
		Response.Write "<br /><span class=""spanSubTitle"">" & vstrSubTitle & "</span>"
	End If
End Sub

Sub csWriteTitle3(ByVal vstrTitle, ByVal vstrSubTitle, ByVal vblnConst_DebugMode)
'************************************************************************
'*  関数名      : Sub csWriteTitle3
'*  機能概要    : タイトル文字列の出力
'*  引数        : ByVal vstrTitle            : タイトル文字列(IN)
'*              : ByVal vstrSubTitle         : サブタイトル文字列(IN)
'*              : ByVal vblnConst_DebugMode  : デバッグモードフラグ(IN)
'*  備考        : JavaScriptによるタイトル文字列書き換えを想定版
'*  更新履歴    : Rev 17.1.27  新規作成 by 吉村
'************************************************************************
	Response.Write "<span class=""spanMainTitle"">" & vstrTitle & "</span>"
	If vblnConst_DebugMode Then
		Response.Write "<span class=""forMessage"" style=""font-size:12px;"">★デバッグモード★</span>"
	End If
	If Not(IsNull(vstrSubTitle)) And vstrSubTitle <> "" Then
		Response.Write "<br /><span class=""spanSubTitle"">" & vstrSubTitle & "</span>"
	End If
End Sub

Function cfGetSubTitle(ByVal vlngId, ByVal vintNo, ByVal vstrLogName, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfGetSubTitle
'*  機能概要    : サブタイトル取得処理
'*  引数        : ByVal vlngId      : ID(IN)
'*              : ByVal vintNo      : 枝番(IN)
'*              : ByVal vstrLogName : LogName(IN)
'*              : ByVal vblnLogFlg  : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : サブタイトル
'*  備考        : あらかじめDB接続しておくこと
'*  更新履歴    : Rev 13.10.29 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
	cfGetSubTitle = ""
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [ｻﾌﾞﾀｲﾄﾙ]"
	xSql = xSql & " FROM [MNT_ｻﾌﾞﾀｲﾄﾙ管理]"
	xSql = xSql & " WHERE [ID] = ?"
	xSql = xSql & " AND [ID枝番] = ?"
	Call xParameterList.AddNumeric(vlngId, 5, 0)			'ID:Numeric(5, 0)
	If IsNull(vintNo) Then
		Call xParameterList.AddNumeric(0, 2, 0)				'ID枝番:Numeric(2, 0)
	Else
		If IsNumeric(vintNo) Then
			Call xParameterList.AddNumeric(vintNo, 2, 0)	'ID枝番:Numeric(2, 0)
		Else
			Call xParameterList.AddNumeric(0, 2, 0)			'ID枝番:Numeric(2, 0)
		End If
	End If
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, cfGetSubTitle, "cfGetSubTitle(search_vbs.asp)", vstrLogName, vblnLogFlg)
	Case SQL_NG
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("cfGetSubTitle(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		cfGetSubTitle     = CStr(cfGetSubTitle)
	End Select
	Set xParameterList = Nothing
	
End Function



'******
'*----- デバッグモード向け共通処理
'******

Sub csCollectDebugInformation(ByRef rblnConst_DebugMode, ByRef rDebugInformation)
'************************************************************************
'*  関数名      : Sub csCollectDebugInformation
'*  機能概要    : デバッグモード向け情報収集処理
'*  引数        : ByRef rblnConst_DebugMode  : デバッグモードフラグ(IN・OUT)
'*              : ByRef rDebugInformation    : デバッグ情報コレクション(OUT)
'*  備考        : 
'*  更新履歴    : Rev 13.8.23  新規作成 by 吉村
'************************************************************************
	If Trim(Session("ComType")) = CON_ASPIT Then
		If Request("debug") = "on" Then
			rblnConst_DebugMode = True
		End If
	End If
	If rblnConst_DebugMode Then
		Set rDebugInformation = New DebugInformation
	End If
End Sub

Sub csWriteHtmlDebugInformation(ByVal vblnConst_DebugMode, ByVal vDebugInformation)
'************************************************************************
'*  関数名      : Sub csWriteHtmlDebugInformation
'*  機能概要    : デバッグモード向け情報のHTML出力処理
'*  引数        : ByVal vblnConst_DebugMode  : デバッグモードフラグ(IN)
'*              : ByVal vDebugInformation    : デバッグ情報コレクション(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.8.23  新規作成 by 吉村
'************************************************************************
	If vblnConst_DebugMode Then
		Call vDebugInformation.WriteHtml()
	End If
End Sub

Sub csWriteJavaScriptDebugInformation(ByVal vblnConst_DebugMode, ByVal vDebugInformation)
'************************************************************************
'*  関数名      : Sub csWriteJavaScriptDebugInformation
'*  機能概要    : デバッグモード向け情報のJavaScript出力処理
'*  引数        : ByVal vblnConst_DebugMode  : デバッグモードフラグ(IN)
'*              : ByVal vDebugInformation    : デバッグ情報コレクション(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.8.23  新規作成 by 吉村
'************************************************************************
	If vblnConst_DebugMode Then
		Call vDebugInformation.WriteJavaScript()
	End If
End Sub


Class DebugInformation
'************************************************************************
'*  クラス名    : Class DebugInformation
'*  機能概要    : デバッグモード時収集情報格納用クラス
'*  備考        : 
'*  更新履歴    : Rev 13.8.23  新規作成 by 吉村
'************************************************************************
	'利用者区分の定数名
	Private m_ComTypeConstName
	
	'************************************************************************
	'*  関数名      : Function Class_Initialize
	'*  機能概要    : 初期化用に必須
	'************************************************************************
	Sub Class_Initialize()
		'★★★ WriteHtml用の情報を収集しておく！！(DB接続先など・後日実装) ★★★
		'利用者区分の定数名
		Select Case Trim(Session("ComType"))
		Case CON_ASPIT
			m_ComTypeConstName = "CON_ASPIT"
		Case CON_SIIRE
			m_ComTypeConstName = "CON_SIIRE"
		Case CON_HONBU
			m_ComTypeConstName = "CON_HONBU"
		Case CON_TENPO
			m_ComTypeConstName = "CON_TENPO"
		Case CON_SV
			m_ComTypeConstName = "CON_SV"
		Case CON_MAKERKBN
			m_ComTypeConstName = "CON_MAKERKBN"
		End Select
	End Sub
	
	'************************************************************************
	'*  関数名      : Function Class_Initialize
	'*  機能概要    : 後処理用に必須
	'************************************************************************
	Sub Class_Terminate()
	End Sub
	
	'************************************************************************
	'*  関数名      : Public Sub WriteHtml
	'*  機能概要    : デバッグ情報HTML出力処理
	'*  引数        : 無し
	'************************************************************************
	Public Sub WriteHtml()
		'★★★ デバッグ情報HTMLを何か出力する！！(DB接続先など・後日実装) ★★★
	End Sub
	
	'************************************************************************
	'*  関数名      : Public Sub WriteJavaScript
	'*  機能概要    : デバッグ情報JavaScript出力処理
	'*  引数        : 無し
	'************************************************************************
	Public Sub WriteJavaScript()
		'★★★ デバッグ情報HTMLで使うJavaScriptを何か出力する！！(DB接続先など・後日実装) ★★★
	End Sub
	
End Class
%>
