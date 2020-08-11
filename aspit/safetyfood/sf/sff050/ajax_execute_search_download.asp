<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="common_vbs.asp"-->
<!--#INCLUDE FILE="sql_controler.asp"-->
<!--#INCLUDE FILE="jyoken/include.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*  ファイル名  : ajax_execute_search_download.asp
'*  機能概要    : 検索実行のajax処理(ダウンロード用)
'*  備考        :
'*  更新履歴    : Rev 11.7.24 新規作成 by 鈴木
'*              : Rev 13.9.24 項目選択ダウンロード対応 by 成尾
'*              : Rev 13.9.26  パラメータ化クエリ導入 by 吉村
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*              : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSqlControler
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xCount
	Dim xOrder
	Dim xShiteiCodeKbn
	Dim xMakeSqlFlg
	Dim xGroupCd
	'POST値保持用変数
	Dim xstrSessionId
	Dim xstrWorkDateTime
	Dim xstrShiiresakiCd
	Dim xstrKaikeiTanni
	Dim xstrKoumokuSentaku
	Dim xstrSSOLogonId
	Dim xstrSentakuKoumoku
	Dim xstrSentakuKoumokus
	
	
	Dim xintMeisaiKubun
	Dim xstrSearchTarget
	Dim xstrOrderKubun
	Dim xstrOrderTarget
	Dim xintJyokenId
	Dim xblnWorkDeleteFlag
	Dim xstrShutiryokuKubun
	
On Error Resume Next
	
	'POSTされた値を取得
	xstrSessionId      = Trim(CStr(Request("hidSessionId")))
	xstrWorkDateTime   = Trim(CStr(Request("hidWorkDateTime")))
	xstrShiiresakiCd   = Trim(CStr(Request("hidShiiresakiCd")))
	xstrKaikeiTanni    = Trim(CStr(Request("hidKaikeiTanni")))
	xintMeisaiKubun    = CInt(Trim(CStr(Request("hidMeisaiKubun"))))
	xstrSearchTarget   = Trim(CStr(Request("hidSearchTarget")))
	xstrOrderKubun     = Trim(CStr(Request("hidOrderKubun")))
	xstrOrderTarget    = Trim(CStr(Request("hidOrderTarget")))
	xintJyokenId       = CInt(Trim(CStr(Request("hidJyokenId"))))
	xblnWorkDeleteFlag = (Trim(CStr(Request("hidWorkDeleteFlag"))) = "1")
	xstrKoumokuSentaku  = Trim(CStr(Request("hidKoumokuSentaku")))
	xstrShutiryokuKubun = Trim(CStr(Request("hidShuturyokuKubun")))
	
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_sf) Then
		Call csOutputLogTxt(err.number, "(ajax_execute_search_download.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabaseSecond = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' 入力された検索条件の登録処理を行う
	'   ※検索IDが0以上の場合のみ登録処理を行う
	'--------------------------------------------------
	If xintJyokenId > 0 Then
		If Not afRegistWorkJyoken(xstrSessionId, xstrWorkDateTime, xintJyokenId)  Then
			Call csOutputLogTxt(err.number, "(ajax_execute_search_download.asp):検索条件登録失敗", "Error", SESSION("PROCID"))	
			Call asReturn(-99)
		End If
	End If
	
	
	'----------------------------------------------
	' グループコードを取得する
	'----------------------------------------------
	xGroupCd = ""
	If xintJyokenId > 0 Then
		'ワーク登録時に取得したグループコードを変数に保持
		xGroupCd = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GROUP_CD, 0)
	Else
		'ワーク未登録時はマスタから直接取得
		xGroupCd = afGetGroupCd(xstrKaikeiTanni)
	End If
	
	
	'--------------------------------------------------
	' ワークデータ初期化
	'   ※商品別データのみを対象とする
	'--------------------------------------------------
	xSql = ""
	If xblnWorkDeleteFlag Then
		'削除フラグOn ⇒ ワークデータ削除
		xSql = xSql & "DELETE "
		xSql = xSql & "  FROM WM_DFS検索結果"
		xSql = xSql & " WHERE SESSIONID = ?"
		xSql = xSql & "   AND 作成日時 = ?"
		xSql = xSql & "   AND WM_DFS検索結果.JIコード <> ''"
	Else
		'削除フラグOff ⇒ 出力順を初期化
		xSql = xSql & "UPDATE WM_DFS検索結果"
		xSql = xSql & "   SET 出力順 = 0"
		xSql = xSql & "  FROM WM_DFS検索結果"
		xSql = xSql & " WHERE SESSIONID = ?"
		xSql = xSql & "   AND 作成日時 = ?"
		xSql = xSql & "   AND WM_DFS検索結果.JIコード <> ''"
	End If
	'SQL実行
	Set xParameterList = New ParameterList
	Call xParameterList.AddVarchar(xstrSessionId, 20)		'SESSIONID:Varchar(20)
	Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	'作成日時:Varchar(19)
	xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
	If Not cfExecSql_Param(xSql, xParameterList, xCount, "ワークデータ初期化(ajax_execute_search_download.asp)", SESSION("PROCID"), apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Call asReturn(-99)
	End If
	Set xParameterList = Nothing
	
	'調査用ログ 2012/05/14 by 鈴木
	If Not xblnWorkDeleteFlag Then
		Call csPutActionLog("debug_action_sql_asp", "調査ログ", "[" & Session.SessionID & "]【SQL】" & xSql, SESSION("PROCID"), "S", Session("wk_ComCD"))
		Call csPutActionLog("debug_action_sql_asp", "調査ログ", "[" & Session.SessionID & "]更新対象：" & xCount & "件", SESSION("PROCID"), "S", Session("wk_ComCD"))
	End If
	
	Set xSqlControler = New SqlControler
	'----------------------------------------------
	' ワークデータ登録
	'    商品一覧かつ削除フラグがたっていない場合は処理を行わない
	'----------------------------------------------
	If (xintMeisaiKubun <> P_CON_MEISAI_KUBUN_SHOHIN) Or (xblnWorkDeleteFlag = True) Then

        If CLng(xstrOrderTarget) = P_CON_HYOJIJUN_SHITEI_CODE Then
            'JAN,KK,JI,メーカー商品でそれぞれ絞込んだデータをINSERTするため、ループ
            For xShiteiCodeKbn = 1 To 4
                If Not afChkMakeSqlFlg(xShiteiCodeKbn) Then
                    Call asReturn(-99)
                End If

                If xMakeSqlFlg Then
                    'SQL構築処理
                    If Not afMakeSql(xShiteiCodeKbn) Then
                        Call asReturn(-99)
                    End If
                    If Not afInsertWorkData() Then
                        Call asReturn(-99)
                    End If
                End If
            Next

        Else
            'SQL構築処理
            If Not afMakeSql(0) Then
                Call asReturn(-99)
            End If
            If Not afInsertWorkData() Then
                Call asReturn(-99)
            End If
        End If

		'ダウンロード可能件数をオーバーしている場合、エラー
		If xCount > P_CON_MAX_DOWNLOAD_COUNT Then
			Call asReturn(-50)
		End If
    Else
        '既にワーク登録済の場合
        'SQL構築処理
        If Not afMakeSql(0) Then
            Call asReturn(-99)
        End If
	End If
	
	
	'----------------------------------------------
	' 出力対象データのみ出力順を更新
	'----------------------------------------------
	'SQL実行
	xSql = xSqlControler.Sql_UpdateOrder_ForDownload()
	Set xParameterList = xSqlControler.ParameterList_UpdateOrder_ForDownload()
	xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
	If Not cfExecSql_Param(xSql, xParameterList, xCount, "ワーク更新(ajax_execute_search_download.asp)", SESSION("PROCID"), apblnConst_DebugMode) Then
		Set xSqlControler = Nothing
		Call asReturn(-99)
	End If
	
	'調査用ログ 2012/05/14 by 鈴木
	Call csPutActionLog("debug_action_sql_asp", "調査ログ", "[" & Session.SessionID & "]【SQL】" & xSql, SESSION("PROCID"), "S", Session("wk_ComCD"))
	Call csPutActionLog("debug_action_sql_asp", "調査ログ", "[" & Session.SessionID & "]更新対象：" & xCount & "件", SESSION("PROCID"), "S", Session("wk_ComCD"))
	
	
	
	If xstrShutiryokuKubun <> "" Then
	    If xCount > P_CON_MAX_DOWNLOAD_COUNT Then
	        'ダウンロード出力可能件数をオーバーしている場合、エラー
		    Call asReturn(-50)
	    End If
	Else
	    If xCount > P_CON_MAX_CATALOG_COUNT Then
	        'カタログ出力可能件数をオーバーしている場合、エラー
		    Call asReturn(-50)
	    End If
	End If
	
	'件数ゼロの場合、エラー
	If xCount = 0 Then
		Call asReturn(-10)
	End If
	
	'正常終了
	Call asReturn(0)
	
Function afMakeSql(vShiteiCodeKbn)
'************************************************************************
'*  関数名      : Function afMakeSql() 
'*  機能概要    : Sql構築処理
'*  引数        : vShiteiCodeKbn：指定コード区分（0:なし、1:JANｺｰﾄﾞ、2:KKｺｰﾄﾞ、3:JIｺｰﾄﾞ、4ﾒｰｶｰ商品ｺｰﾄﾞ）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'************************************************************************
    afMakeSql = False

    Call xSqlControler.SetEnable_ForDownload()
	Call xSqlControler.MakeSql(xintMeisaiKubun, xstrOrderTarget, xstrOrderKubun, xstrSearchTarget, xstrSessionId, xstrWorkDateTime, xstrShiiresakiCd, xstrKaikeiTanni, xGroupCd, vShiteiCodeKbn)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "(ajax_execute_search_download.asp):MakeSqlエラー：" & err.Description, "Error", SESSION("PROCID"))	
		Set xSqlControler = Nothing
		Exit Function
	End If

    afMakeSql = True

End Function

Function afInsertWorkData()
'************************************************************************
'*  関数名      : Function afInsertWorkData() 
'*  機能概要    : 商品データのワーク登録処理
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'************************************************************************

    afInsertWorkData = False

	'SQL実行
	xSql = xSqlControler.Sql_InsertWork_ForDownload()
	Set xParameterList = xSqlControler.ParameterList_InsertWork_ForDownload()
	xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
	If Not cfExecSql_Param(xSql, xParameterList, xCount, "ワーク登録(ajax_execute_search_download.asp)", SESSION("PROCID"), apblnConst_DebugMode) Then
		Set xSqlControler = Nothing
		Exit Function
	End If
    afInsertWorkData = True

End Function

Sub asReturn(xReturnCode)
'************************************************************************
'*  関数名　　: Function asReturn() 
'*  機能概要　: 呼び出し元にコードを返却する
'*  引数　　　: xReturnCode：返却コード
'*  備考　　　: 
'*  更新履歴　: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
	'DB接続解除
	Call cfCloseDatabase
	'HTMLレスポンスの生成
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Response.Write(xReturnCode)
	Response.End()
End Sub
%>