<!-- Rev 14.7.9 vbs_vbscript.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="vbs_vbscript_core.asp"-->	<% 'VBScript標準関数ファイル（コア機能） %>
<!--#INCLUDE FILE="vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="vbs_vbscript_print.asp"-->	<% 'VBScript標準関数ファイル（帳票用機能） %>
<!--#INCLUDE FILE="vbs_vbscript_sub.asp"-->		<% 'VBScript標準関数ファイル（任意追加機能） %>
<%
'************************************************************************
'*  モジュール名    : vbScript汎用関数
'*  機能概要        : 
'*  備考            : 
'*  更新履歴        : Rev 14.7.9 以下の４ファイルに分割 by 吉村
'*                  :       ・vbs_vbscript_core.asp
'*                  :       ・vbs_vbscript_view.asp
'*                  :       ・vbs_vbscript_print.asp
'*                  :       ・vbs_vbscript_sub.asp
'************************************************************************
'*  更新履歴        : 以下、以前の更新履歴
'*                  : Rev 11.4.28  cfGetHelpURL()作成 by 吉村
'*                  : Rev 11.5.20  cfIIf,cfBoolToJs,cfCompareToChecked,
'*                  :     cfCompareToSelected,cfZeroToNull,cfNullToZero,
'*                  :     cfNullToDefault,cfCheckNullToDefault,
'*                  :     csConvertDateToYMD,csConvertTimeToHM,
'*                  :     csMakeNumberList,csMakeNumberList2,
'*                  :     csMakeNumberListStep作成 by 吉村
'*                  : Rev 11.6.1   cfSessionCheck_t()作成 by 鈴木
'*                  : Rev 11.6.27  cfVisibleHelp()作成 by 吉村
'*                  : Rev 11.6.30  cfEqDeviceType,cfGetDeviceType作成 by 吉村
'*                  :     cfCheckUseFunction_t作成 by 土井
'*                  : Rev 11.10.27  cfCommaEditing作成 by 吉村
'*                  : Rev 11.11.25  cfMakeJavaReportCommand作成 by 吉村
'*                  : Rev 11.12.6  cfTryCInt,cfTryCLng作成 by 吉村
'*                  : Rev 12.1.13  cfZeroToNullの型エラー回避対応、
'*                  :     一部の関数の説明文修正、並び替え by 吉村
'*                  : Rev 12.1.16 csSessionSetLogonDevice_tを追加 by 吉村
'*                  : Rev 12.4.24 cfGetBatchParamRptDispConf、cfUpdateBatchParamRptDispConfを追加 by 吉村
'*                  : Rev 12.11.7 cfRoundNumberFormat作成 by tamura
'*                  : Rev 13.3.28  cfGetBrowserName()追加
'*                  :              cfGetBrowserVersion()追加 by 田坂
'*                  : Rev 13.5.28  以下の関数を追加 by 吉村
'*                  :     ○パラメータ化クエリ対応関数
'*                  :       ・cfGetSearchData_Param(ByVal vSql, ByVal vParam(), ByRef rResult)
'*                  :       ・cfMkArraySearchData_Param(ByVal vSql, ByVal vParam(), ByRef rRcdCount, ByRef rResultTbl())
'*                  :       ・cfMkSearchTbl_Param(ByVal vSql, ByVal vParam(), ByVal vPageHoukou, ByVal vMax, ByRef rRcdNumber, ByRef rRcdCount, ByRef rResultTbl())
'*                  :     ○パラメータ化クエリ対応ログ出力支援関数
'*                  :       ・csOutputSqlLog_Param(ByVal vErrCode, ByVal vErrDetail, ByVal vPlaceName, ByVal vSql, ByVal vParam(), ByVal strErrorType, ByVal LogName)
'*                  :       ・csOutputSqlLogError_Param(ByVal vPlaceName, ByVal vSql, ByVal vParam())
'*                  :       ・csOutputSqlLogError(ByVal vPlaceName, ByVal vSql)
'*                  :       ・csOutputSqlLogDebug_Param(ByVal vPlaceName, ByVal vSql, ByVal vParam(), ByVal vblnFlag)
'*                  :       ・csOutputSqlLogDebug(ByVal vPlaceName, ByVal vSql, ByVal vblnFlag)
'*                  :     ○Request値をTrim＆型変換して取得する関数
'*                  :       ・cfRequestToCStr(vName)
'*                  :       ・cfRequestToCStrWithBASP(vName, objBASP)
'*                  :       ・cfRequestToCInt(vName, vDefault)
'*                  :       ・cfRequestToCLng(vName, vDefault)
'*                  :       ・cfRequestToCCur(vName, vDefault)
'*                  : Rev 13.6.14 ParameterListクラス・ParameterInfoクラスを追加
'*                  :             関数cfIsExistData_Param(ByVal vSql, ByVal vParameterList)を追加
'*                  :             パラメータ化クエリ対応関数のパラメータリストをParameterListオブジェクトに変更 by 吉村
'*                  : Rev 13.6.17 以下の関数に引数を追加・自動ログ出力機能を追加 by 吉村
'*                  :     ○パラメータ化クエリ対応関数
'*                  :       ・cfGetSearchData_Param(ByVal vSql, ByVal vParam(), ByRef rResult, ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'*                  :       ・cfMkArraySearchData_Param(ByVal vSql, ByVal vParam(), ByRef rRcdCount, ByRef rResultTbl(), ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'*                  :       ・cfIsExistData_Param(ByVal vSql, ByVal vParameterList, ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'*                  :       ・cfMkSearchTbl_Param(ByVal vSql, ByVal vParam(), ByVal vPageHoukou, ByVal vMax, ByRef rRcdNumber, ByRef rRcdCount, ByRef rResultTbl()
'*                  :                           , ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'*                  :       ・cfExecSql_Param(ByVal vSql, ByVal vParameterList, ByRef rRcdCount, ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'*                  : Rev 13.6.26  cfIsOperationGuaranteedBrowser()追加 by 田坂
'*                  : Rev 13.7.5   以下の関数を追加 by 吉村
'*                  :     ○パラメータ化クエリ対応関数
'*                  :       ・cfGetADODBCommand_Param(ByVal vSql, ByVal vParameterList, ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'*                  :     ○ログ出力支援関数
'*                  :       ・csOutputSqlLogDebug(ByVal vPlaceName, ByVal vSql, ByVal vblnFlag)
'*                  : Rev 13.7.11  以下の関数を追加 by 吉村
'*                  :     ○パラメータ化クエリ対応関数
'*                  :       ・cfMkSearchTblWithKeyIdx_Param(ByVal vSql, ByVal vParameterList, ByRef vPageHoukou, ByRef vKeyIdx, ByVal vMax, ByRef rRcdNumber, ByRef rRcdCount, ByRef rResultTbl(), _
'*                  :                                       ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'*                  : Rev 13.7.19  cfIsOperationGuaranteedBrowser 改修(IE10対応) by 田坂
'*                  : Rev 13.7.25  以下の関数を追加 by 吉村
'*                  :     ○旧共通関数のパラメータ化クエリ対応版
'*                  :       ・csInsLog_Param(ByVal vintShoriKbn, ByVal vSql, ByVal vParameterList, ByVal vlngRecCnt)
'*                  :       ・csInsLogDetail_Param(ByVal vintShoriKbn, ByVal vSql, ByVal vParameterList, ByVal vlngRecCnt, ByVal vcurStatus, ByVal vstrDescription)
'*                  :     パラメータ化クエリ対応関数でエラー情報をグローバル変数に保持するように修正
'*                  : Rev 13.8.23  以下の関数・クラスを追加 by 吉村
'*                  :     ○新システム向け・デバッグモード向け情報取扱関連
'*                  :       ・csCollectDebugInformation(ByRef rblnConst_DebugMode, ByRef rDebugInformation)
'*                  :       ・csWriteHtmlDebugInformation(ByVal vblnConst_DebugMode, ByVal vDebugInformation)
'*                  :       ・csWriteJavaScriptDebugInformation(ByVal vblnConst_DebugMode, ByVal vDebugInformation)
'*                  :       ・csWriteTitle(ByVal vstrTitle, ByVal vblnConst_DebugMode)
'*                  :     ○クラス
'*                  :       ・DebugInformation
'*                  : Rev 13.9.9   以下の関数を追加 by 吉村
'*                  :       ・cfHtmlEncode(vStr)
'*                  : Rev 13.9.11  関数cfGetDeviceTypeを、VX-100の新型に対応 by 吉村
'*                  : Rev 13.10.3  クラスParameterListにタイムアウト秒数を渡せるように修正 by 吉村
'*                  : Rev 13.10.29 サブタイトル取得・表示用関数追加（cfGetSubTitle、csWriteTitle2） by 吉村
'*                  : Rev 13.11.6  以下の関数を追加 by 吉村
'*                  :     ○日時操作向け関数群
'*                  :       ・cfYear(ByVal vstrDateTime)
'*                  :       ・cfMonth(ByVal vstrDateTime)
'*                  :       ・cfDay(ByVal vstrDateTime)
'*                  :       ・cfHour(ByVal vstrDateTime)
'*                  :       ・cfMinute(ByVal vstrDateTime)
'*                  :       ・cfSecond(ByVal vstrDateTime)
'*                  : Rev 13.11.8  以下の関数を追加 by 吉村
'*                  :       ・cfTryCStr(vValue)
'*                  :       ・cfTryCCur(vValue, vDefault)
'*                  : Rev 13.11.19 IE11対応 by 吉村
'*                  : Rev 13.11.29 以下の関数を追加 by 内田
'*                  :       ・cfCheckSpecialHoliday(vstrDateTime)
'*                  :       ・cfGetMonthWeekNumber(vstrDateTime)
'*                  : Rev 13.12.18 以下の関数を追加、および、cfGetMonthWeekNumberとcfGetMonthWeekNumberを移動 by 吉村
'*                  :     ○日時操作向け関数群
'*                  :       ・cfFormatDateTime(ByVal vDate)
'*                  :       ・cfFormatDateYMD(ByVal vDate)
'*                  : Rev 14.1.20  cfGetMonthWeekNumberの関数名をcfGetMonthWeeklyNumberに変更し
'*                  :       新たにcfGetMonthWeekNumber(vstrDateTime)関数を追加 by 内田
'*                  : Rev 14.2.14  cfUseSubHF_Checkを追加 by 内田
'*                  : Rev 14.2.26  以下の関数を追加、および、cfGetMonthWeekNumberとcfGetMonthWeekNumberを移動 by 吉村
'*                  :     ○日時操作向け関数群
'*                  :       ・cfFormatDateTime_YYYYMMDDHHMMSS(ByVal vDate)
'*                  : Rev 14.3.4   ログオン画面エラー対応 by 田坂
'*                  : Rev 14.3.26  以下のクラスを追加 by 吉村
'*                  :     ○クラス
'*                  :       ・RequestDataMap
'*                  : Rev 14.4.1   以下の関数を追加 by 吉村
'*                  :     ○パラメータ化クエリ対応アクションログ出力関数
'*                  :       ・csPutActionLog_Param(ByVal vFileName, ByVal vShoriKubun, ByVal vSql, ByVal vParameterList, ByVal vProgramId, ByVal vUserType, ByVal vUserCd)
'*                  : Rev 14.4.22  以下の関数を追加 by 吉村
'*                  :     ○日時操作向け関数群
'*                  :       ・cfFormatDateTime_NenGatsuHi_HH_MM(ByVal vDate)
'*                  : Rev 14.6.11  SQLデバッグ出力時に、値がIsEmptyならば、"Empty"と出力するように修正 by 吉村
'************************************************************************
%>
