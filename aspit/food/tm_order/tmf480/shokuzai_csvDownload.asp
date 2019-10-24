<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf480/default_html.asp"-->
<!--#INCLUDE FILE="../tmf480/const.asp"-->
<!--#INCLUDE FILE="../tmf480/default_vbs.asp"-->
<% '変数宣言・値セット %>
<%
'************************************************************************
'*  ファイル名  : shokuzai_csvDownload.asp
'*  機能概要    : 検索処理
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
	'■変数宣言
	Dim agResult			    '処理結果(True:正常 False:異常)
	Dim apintSearchResult       '検索結果

	Dim apRcdTbl()              '検索結果テーブル
	Dim aplngRcdCount           '検索結果数
	Dim apKoumokuTbl()          '表示項目設定テーブル
	Dim apKoumokuCnt            '表示項目設定数
	Dim apKoumokuNmTbl()        '項目名テーブル
	Dim apKoumokuNmCnt          '項目名数
    
    Dim aglngShiiresaki         '仕入先コード
    Dim agintTokusyuFlg         '特殊フラグ
    Dim agintTokusyuFlg2        '特殊フラグ2
    Dim agintTokusyuFlg3        '特殊フラグ3
    Dim agintTokusyuFlg4        '特殊フラグ4
    Dim agintUseSafetyFoodKubun '食の安心情報ｻｰﾋﾞｽ使用区分（0:使用しない　1:使用する）
    Dim agintSetteiFlg          '表示項目設定フラグ(0:設定なし　1:設定あり)
    Dim agShouninFlg            '承認フラグ(0:承認済み  1:未承認)
    Dim agHeaderFlg             'ヘッダ出力フラグ(0:出力なし　1:出力あり)
        		
	'POSTされた値を取得
	apstrLogName    = cfRequestToCStr("hidLogName")
	apstrDateTime   = cfRequestToCStr("hidDateTime")
	aglngShiiresaki = cfRequestToCLng("hidSelectKigyo", 0)

	
	'値取得
	apstrSessionID = session.SessionID		'ｾｯｼｮﾝID
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMeisai_Search_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' エラー処理
	'--------------------------------------------------------
	Response.Clear()
	If agResult = false Then
	    'エラーメッセージ表示
        Response.Redirect "default.asp?hidShoriMode=" & P_CON_SHORI_MODE_DOWNLOAD_ERROR _
                        & "&hidDownloadResult=" & apintDefault_ErrCd
    End If
    
	Response.end
%>

<% 'メイン処理 %>
<%	
Sub asMeisai_Search_ajaxMain()
'************************************************************************
'*  関数名　　: Sub asMeisai_Search_ajaxMain()
'*  機能概要　: データ取得処理を実行
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴  : Rev 13.11.12 新規作成 by 原田
'*            : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'************************************************************************
    
    agResult = false
    '■食材特殊フォーマット使用フラグ（M_発注基本）による項目の表示制御
	If Not afGetFormat() Then Exit Sub
	
	'■食材特殊フォーマット使用フラグ（M_発注ｺﾝﾄﾛｰﾙ）による項目の表示制御
    If Not afGetFormat2() Then Exit Sub    
    
    '■食材特殊フォーマット使用フラグ（M_発注基本[食材親CD]）による項目の表示制御
	If Not afGetFormat3() Then Exit Sub
	
	'■N価利用区分による項目の表示制御
	If Not afGetFormat4() Then Exit Sub
	
	'■食の安心情報ｻｰﾋﾞｽ使用区分の取得
	If Not afGetSafetyFoodKubun(agintUseSafetyFoodKubun) Then Exit Sub
	
    '--------------------------------------------------
	' 表示項目設定を取得
	'--------------------------------------------------
	If Not afGetSettei() Then Exit Sub

    '--------------------------------------------------
    ' 表示項目名を取得
    '--------------------------------------------------
    If Not afGetName() Then Exit Sub
                
    '---------------------------------------------------------------
    'ダウンロードファイル表示設定データの取得（ヘッダ出力ありなし）
    '---------------------------------------------------------------
    If Not afGetHeader() Then Exit Sub
    
    '--------------------------------------------------
    ' ダウンロードデータを取得
    '--------------------------------------------------
    If Not afSet_DownLoadFile() Then Exit Sub

    agResult = True
End Sub
%>

<% '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ取得 %>
<%
Function afGetFormat()
'************************************************************************
'*  関数名      : Function afGetFormat()
'*  機能概要    : 食材特殊フォーマット使用フラグ（M_発注基本）による項目の表示制御
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode

    afGetFormat = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_発注基本].[食材特殊フォーマット使用フラグ] "
    xSql = xSql & " FROM [M_発注基本] " 
    xSql = xSql & " WHERE [M_発注基本].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    agintTokusyuFlg = xTempTbl(0,0)
		afGetFormat = True
    Case SQL_DATA_NONE
	    agintTokusyuFlg = 0
		afGetFormat = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<% '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2取得 %>
<%
Function afGetFormat2()
'************************************************************************
'*  関数名      : Function afGetFormat2()
'*  機能概要    : 食材特殊フォーマット使用フラグ2（M_発注ｺﾝﾄﾛｰﾙ）による項目の表示制御
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode

    afGetFormat2 = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " 0 "
    xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] " 
    xSql = xSql & " WHERE [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat2(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    agintTokusyuFlg2 = "1"
		afGetFormat2 = True
    Case SQL_DATA_NONE
	    agintTokusyuFlg2 = "0"
		afGetFormat2 = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<% '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3取得 %>
<%
Function afGetFormat3()
'************************************************************************
'*  関数名      : Function afGetFormat3()
'*  機能概要    : 食材特殊フォーマット使用フラグ3（M_発注基本）による項目の表示制御
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode

    afGetFormat3 = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_発注基本].[食材親ｺｰﾄﾞ使用区分] "
    xSql = xSql & " FROM [M_発注基本] " 
    xSql = xSql & " WHERE [M_発注基本].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat3(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    agintTokusyuFlg3 = xTempTbl(0,0)
		afGetFormat3 = True
    Case SQL_DATA_NONE
	    agintTokusyuFlg3 = "0"
		afGetFormat3 = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<!-- 特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4取得 -->
<%
Function afGetFormat4()
'************************************************************************
'*  関数名      : Function afGetFormat4
'*  機能概要    : N価利用区分による項目の表示制御
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode

    afGetFormat4 = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_取引設定].[N価使用区分] "
    xSql = xSql & " FROM [M_取引設定] " 
    xSql = xSql & " WHERE [M_取引設定].[企業CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    
    '--検索条件にて仕入先が選択されている場合
    If aglngShiiresaki <> 0 Then
        xSql = xSql & " AND 仕入先CD = ?"
        Call xParameterList.AddNumeric(aglngShiiresaki,8,0)	'企業CD…Numeric(8,0)
    End If    
    xSql = xSql & " AND N価使用区分 = 1"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat4(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    agintTokusyuFlg4 = "1"
		afGetFormat4 = True
    Case SQL_DATA_NONE
	    agintTokusyuFlg4 = "0"
		afGetFormat4 = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<% '表示項目設定を取得 %>
<%
Function afGetSettei()
'************************************************************************
'*  関数名      : Function afGetSettei()
'*  機能概要    : 表示項目設定を取得
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afGetSettei = False
    
    Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     M_企業食材一覧表示項目設定.表示対象区分 "
	xSql = xSql & "    ,M_企業食材一覧表示項目設定.出力ﾌｫｰﾏｯﾄ "
	xSql = xSql & " FROM M_企業食材一覧表示項目設定 "
	xSql = xSql & "     LEFT JOIN MNT_企業食材一覧表示項目 "
	xSql = xSql & "     ON M_企業食材一覧表示項目設定.項目ID = MNT_企業食材一覧表示項目.項目ID "	
	xSql = xSql & " WHERE M_企業食材一覧表示項目設定.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND M_企業食材一覧表示項目設定.表示対象区分 IN(0,2) "
    xSql = xSql & " AND MNT_企業食材一覧表示項目.項目ID > 0 "
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg) = 1 Then	
	    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
    ElseIf Cint(agintTokusyuFlg) <> 2 Then
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '自社管理項目' "
	    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
    End If
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg2) = 0 Then	
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '小数発注' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者小数発注' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
    If Cint(agintTokusyuFlg3) = 0 Then	
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '食材親CD' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4により判断
    If Cint(agintTokusyuFlg4) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If agintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
      
	xSql = xSql & " ORDER BY M_企業食材一覧表示項目設定.表示順 "
	
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apKoumokuCnt, apKoumokuTbl, "afGetSettei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    '■設定表示項目一覧のデフォルトデータ取得
	    If Not afGetSettei_Union() Then Exit Function
	    
		afGetSettei = True
		agintSetteiFlg = 1
    Case SQL_DATA_NONE
	    '■設定表示項目一覧のデフォルトデータ取得
	    If Not afGetSetteiDefault() Then 
	        Exit Function
	    Else
	        afGetSettei = True
	    End If
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select

    Set xParameterList = Nothing

End Function
%>

<% '表示項目設定を取得 %>
<%
Function afGetSettei_Union()
'************************************************************************
'*  関数名      : Function afGetSettei_Union()
'*  機能概要    : 表示項目設定を取得(UNION)
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afGetSettei_Union = False
    
    Set xParameterList = New ParameterList
	
	'SQL文
	xSql = " SELECT inview.* FROM ( "
	xSql = xSql & " SELECT "
	xSql = xSql & "     M_企業食材一覧表示項目設定.表示対象区分 "
	xSql = xSql & "    ,M_企業食材一覧表示項目設定.出力ﾌｫｰﾏｯﾄ "
	xSql = xSql & "    , ISNULL([M_企業食材一覧表示項目設定].[表示順], 0) b "
	xSql = xSql & "    , MNT_企業食材一覧表示項目.TBL項目名 "
	xSql = xSql & " FROM M_企業食材一覧表示項目設定 "
	xSql = xSql & "     LEFT JOIN MNT_企業食材一覧表示項目 "
	xSql = xSql & "     ON M_企業食材一覧表示項目設定.項目ID = MNT_企業食材一覧表示項目.項目ID "	
	xSql = xSql & " WHERE M_企業食材一覧表示項目設定.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND M_企業食材一覧表示項目設定.表示対象区分 IN(0,2) "
    xSql = xSql & " AND MNT_企業食材一覧表示項目.項目ID > 0 "
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg) = 1 Then	
	    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
    ElseIf Cint(agintTokusyuFlg) <> 2 Then
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '自社管理項目' "
	    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
    End If
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg2) = 0 Then	
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '小数発注' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者小数発注' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
    If Cint(agintTokusyuFlg3) = 0 Then	
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '食材親CD' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4により判断
    If Cint(agintTokusyuFlg4) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If agintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " UNION SELECT a.表示対象区分,a.出力ﾌｫｰﾏｯﾄ,ISNULL(a.DL表示順, 0),a.TBL項目名 "
    xSql = xSql & "     FROM  [MNT_企業食材一覧表示項目] AS a "
    xSql = xSql & "     LEFT JOIN [M_企業食材一覧表示項目設定] as b "
    xSql = xSql & "         ON a.[項目ID] = b.[項目ID] "
    xSql = xSql & "         AND b.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & "         AND b.表示対象区分 IN(0,2) "
    xSql = xSql & "         AND a.項目ID > 0 "
    
    xSql = xSql & "     WHERE a.選択必須項目区分 = 1 "
    xSql = xSql & "         AND b.企業CD IS NULL "    
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg) = 1 Then	
	    xSql = xSql & " AND a.TBL項目名 <> 'ロス管理対象区分' "
    ElseIf Cint(agintTokusyuFlg) <> 2 Then
        xSql = xSql & " AND a.TBL項目名 <> '自社管理項目' "
	    xSql = xSql & " AND a.TBL項目名 <> 'ロス管理対象区分' "
    End If
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg2) = 0 Then	
        xSql = xSql & " AND a.TBL項目名 <> '小数発注' "
        xSql = xSql & " AND a.TBL項目名 <> '業者小数発注' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND a.TBL項目名 <> '備考' "
        xSql = xSql & " AND a.TBL項目名 <> '備考2' "
        xSql = xSql & " AND a.TBL項目名 <> '備考3' "
        xSql = xSql & " AND a.TBL項目名 <> '業者備考' "
        xSql = xSql & " AND a.TBL項目名 <> '業者備考2' "
        xSql = xSql & " AND a.TBL項目名 <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
    If Cint(agintTokusyuFlg3) = 0 Then	
        xSql = xSql & " AND a.TBL項目名 <> '食材親CD' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4により判断
    If Cint(agintTokusyuFlg4) = 0 Then
        xSql = xSql & "     AND a.TBL項目名 <> '本部旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '新単価開始日2' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注入数2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位名称2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者新単価開始日2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注入数2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位名称2' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考2' "
        
        xSql = xSql & "     AND a.TBL項目名 <> '本部旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '新単価開始日3' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注入数3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位名称3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者新単価開始日3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注入数3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位名称3' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If agintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND a.TBL項目名 <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " ) inview "
	xSql = xSql & " ORDER BY b "
	
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apKoumokuCnt, apKoumokuTbl, "afGetSettei_Union(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetSettei_Union = True
		agintSetteiFlg = 1
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select
    
    Set xParameterList = Nothing

End Function
%>

<% '--ﾃﾞﾌｫﾙﾄﾃﾞｰﾀ取得 %>
<%
Function afGetSetteiDefault()
'************************************************************************
'*  関数名      : Function afGetSetteiDefault()
'*  機能概要    : 表示デフォルトデータ取得
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        : M_企業食材一覧表示項目に設定がない場合
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetSetteiDefault = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & "  MNT_企業食材一覧表示項目.表示対象区分 "
    xSql = xSql & " ,MNT_企業食材一覧表示項目.出力ﾌｫｰﾏｯﾄ "
    xSql = xSql & " FROM  MNT_企業食材一覧表示項目 "
    xSql = xSql & " WHERE MNT_企業食材一覧表示項目.表示区分 = 1 "
    xSql = xSql & " AND MNT_企業食材一覧表示項目.表示対象区分 IN(0,2) "
    xSql = xSql & " AND MNT_企業食材一覧表示項目.DL表示順 > 0 "
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg) = 1 Then	
	    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
    ElseIf Cint(agintTokusyuFlg) <> 2 Then
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '自社管理項目' "
	    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
    End If
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg2) = 0 Then	
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '小数発注' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者小数発注' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
    If Cint(agintTokusyuFlg3) = 0 Then	
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '食材親CD' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4により判断
    If Cint(agintTokusyuFlg4) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If agintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " ORDER BY MNT_企業食材一覧表示項目.DL表示順 "

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apKoumokuCnt, apKoumokuTbl, "afGetSetteiDefault(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetSetteiDefault = True
		agintSetteiFlg = 0
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select
    
    Set xParameterList = Nothing
	
End Function
%>


<% '表示項目名取得 %>
<%
Function afGetName()
'************************************************************************
'*  関数名      : Function afGetName()
'*  機能概要    : 設定表示項目一覧のデータ取得
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetName = False
    
    Set xParameterList = New ParameterList

	'SQL文
    Select Case agintSetteiFlg
    '表示項目設定あり
    Case 1 :
        xSql = xSql & " SELECT MNT_企業食材一覧表示項目.TBL項目名 "
        xSql = xSql & " FROM   MNT_企業食材一覧表示項目 "
        xSql = xSql & " INNER JOIN M_企業食材一覧表示項目設定 "
        xSql = xSql & "     ON MNT_企業食材一覧表示項目.項目ID = M_企業食材一覧表示項目設定.項目ID "
        xSql = xSql & " WHERE M_企業食材一覧表示項目設定.企業CD = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
        xSql = xSql & " AND M_企業食材一覧表示項目設定.項目ID <> 0 "
        xSql = xSql & " AND M_企業食材一覧表示項目設定.表示対象区分 IN(0,2) "
        
        '食材特殊フォーマット使用フラグ
	    If Cint(agintTokusyuFlg) = 1 Then	
		    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
	    ElseIf Cint(agintTokusyuFlg) <> 2 Then
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '自社管理項目' "
		    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
	    End If
        
        '食材特殊フォーマット使用フラグ
	    If Cint(agintTokusyuFlg2) = 0 Then	
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '小数発注' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者小数発注' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考2' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考3' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考2' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考3' "
	    End If
	    
	    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
        If Cint(agintTokusyuFlg3) = 0 Then	
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '食材親CD' "
        End If
        
        '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4により判断
        If Cint(agintTokusyuFlg4) = 0 Then
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
            
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
        End If
        
        '食の安心情報ｻｰﾋﾞｽを使用しない場合
        If agintUseSafetyFoodKubun = 0 Then
            xSql = xSql & " AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
        End If
    
        xSql = xSql & " ORDER BY M_企業食材一覧表示項目設定.表示順 "
        
    '表示項目設定なし
    Case Else:
        xSql = xSql & " SELECT MNT_企業食材一覧表示項目.TBL項目名 "
        xSql = xSql & " FROM   MNT_企業食材一覧表示項目 "
        xSql = xSql & " WHERE MNT_企業食材一覧表示項目.表示対象区分 IN(0,2) "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.DL表示順 > 0 "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.項目ID <> 0 "
        
        '食材特殊フォーマット使用フラグ
	    If Cint(agintTokusyuFlg) = 1 Then	
		    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
	    ElseIf Cint(agintTokusyuFlg) <> 2 Then
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '自社管理項目' "
		    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
	    End If
        
        '食材特殊フォーマット使用フラグ
	    If Cint(agintTokusyuFlg2) = 0 Then	
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '小数発注' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者小数発注' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考2' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考3' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考2' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考3' "
	    End If
	    
	    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
        If Cint(agintTokusyuFlg3) = 0 Then	
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '食材親CD' "
        End If
        
        '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4により判断
        If Cint(agintTokusyuFlg4) = 0 Then
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
            
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
        End If
        
        '食の安心情報ｻｰﾋﾞｽを使用しない場合
        If agintUseSafetyFoodKubun = 0 Then
            xSql = xSql & " AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
        End If
    
        xSql = xSql & " ORDER BY MNT_企業食材一覧表示項目.DL表示順 "
    End Select
      
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apKoumokuNmCnt, apKoumokuNmTbl, "afGetName(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    'ダウンロード時にデータがあればN価分をUNION
	    If agintSetteiFlg = 1 Then
	        If Not afGetName_Union() Then Exit Function
	    End If
		afGetName = True
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select
    
    Set xParameterList = Nothing
End Function
%>

<% '表示項目名取得(UNION) %>
<%
Function afGetName_Union()
'************************************************************************
'*  関数名      : Function afGetName_Union()
'*  機能概要    : 設定表示項目一覧のデータ取得(UNION)
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afGetName_Union = False
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT inview.* FROM ( "
	xSql = xSql & " SELECT MNT_企業食材一覧表示項目.TBL項目名 "
    xSql = xSql & "      , M_企業食材一覧表示項目設定.表示順 AS b "
    xSql = xSql & " FROM   MNT_企業食材一覧表示項目 "
    xSql = xSql & " INNER JOIN M_企業食材一覧表示項目設定 "
    xSql = xSql & "     ON MNT_企業食材一覧表示項目.項目ID = M_企業食材一覧表示項目設定.項目ID "
    xSql = xSql & " WHERE M_企業食材一覧表示項目設定.企業CD = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & "   AND M_企業食材一覧表示項目設定.項目ID > 0 "
    xSql = xSql & "   AND M_企業食材一覧表示項目設定.表示対象区分 = 2 "
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg) = 1 Then	
	    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
    ElseIf Cint(agintTokusyuFlg) <> 2 Then
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '自社管理項目' "
	    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
    End If
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg2) = 0 Then	
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '小数発注' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者小数発注' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
    If Cint(agintTokusyuFlg3) = 0 Then	
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '食材親CD' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4により判断
    If Cint(agintTokusyuFlg4) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If agintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " UNION SELECT a.TBL項目名,a.DL表示順 "
    xSql = xSql & "     FROM  [MNT_企業食材一覧表示項目] AS a "
    xSql = xSql & "     LEFT JOIN [M_企業食材一覧表示項目設定] as b "
    xSql = xSql & "         ON a.[項目ID] = b.[項目ID] "
    xSql = xSql & "         AND b.企業CD = ? "
    xSql = xSql & "         AND b.項目ID > 0 "
    xSql = xSql & "         AND b.表示対象区分 = 2 "    
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)    
    xSql = xSql & "     WHERE a.選択必須項目区分 = 1 "
    xSql = xSql & "         AND b.企業CD IS NULL "    
      
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg) = 1 Then	
	    xSql = xSql & " AND a.TBL項目名 <> 'ロス管理対象区分' "
    ElseIf Cint(agintTokusyuFlg) <> 2 Then
        xSql = xSql & " AND a.TBL項目名 <> '自社管理項目' "
	    xSql = xSql & " AND a.TBL項目名 <> 'ロス管理対象区分' "
    End If
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg2) = 0 Then	
        xSql = xSql & " AND a.TBL項目名 <> '小数発注' "
        xSql = xSql & " AND a.TBL項目名 <> '業者小数発注' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND a.TBL項目名 <> '備考' "
        xSql = xSql & " AND a.TBL項目名 <> '備考2' "
        xSql = xSql & " AND a.TBL項目名 <> '備考3' "
        xSql = xSql & " AND a.TBL項目名 <> '業者備考' "
        xSql = xSql & " AND a.TBL項目名 <> '業者備考2' "
        xSql = xSql & " AND a.TBL項目名 <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
    If Cint(agintTokusyuFlg3) = 0 Then	
        xSql = xSql & " AND a.TBL項目名 <> '食材親CD' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4により判断
    If Cint(agintTokusyuFlg4) = 0 Then
        xSql = xSql & "     AND a.TBL項目名 <> '本部旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '新単価開始日2' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注入数2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位名称2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者新単価開始日2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注入数2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位名称2' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考2' "
        
        xSql = xSql & "     AND a.TBL項目名 <> '本部旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '新単価開始日3' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注入数3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位名称3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者新単価開始日3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注入数3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位名称3' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If agintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND a.TBL項目名 <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " ) inview "
    xSql = xSql & " ORDER BY b " 
    
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apKoumokuNmCnt, apKoumokuNmTbl, "afGetName_Union(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetName_Union = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = 99
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select
    
    Set xParameterList = Nothing
End Function
%>

<% '表示ﾃﾞｰﾀ取得 %>
<%
Function afSelectMeisai_Data()
'************************************************************************
'*  関数名      : Function afSelectMeisai_Data()
'*  機能概要    : 表示データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14. 8.20 「半製品取扱開始日・終了日」の表示対応 by 末永
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xIdx
    Dim xSql
    Dim xParameterList
    Dim xKoumokuNm
    Dim objCommand
    
    afSelectMeisai_Data = False
    
    Set xParameterList = New ParameterList
	
	'項目名の文字列作成
	
	For xIdx = 0 To apKoumokuNmCnt-1
	    If apKoumokuNmTbl(0,xIdx) = "取扱開始日" Then
            xKoumokuNm = xKoumokuNm + ", CASE WHEN 取扱開始日 = '0000/00/00' THEN '' "
            xKoumokuNm = xKoumokuNm + "  ELSE 取扱開始日 END AS 取扱開始日 "
	    Else
	        xKoumokuNm = xKoumokuNm + "," + apKoumokuNmTbl(0,xIdx)
	    End If
	Next
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "  配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & " ,本部配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & " ,備考 "
	xSql = xSql & " ,備考2 "
	xSql = xSql & " ,備考3 "
	xSql = xSql & " ,業者備考 "
	xSql = xSql & " ,業者備考2 "
	xSql = xSql & " ,業者備考3 "
	xSql = xSql &   xKoumokuNm
	
	'N価使用区分が1の場合のみ
    If agintTokusyuFlg4 = 1 Then
	    xSql = xSql & " ,[2価使用区分]"
	    xSql = xSql & " ,[3価使用区分]"
	End If
	
	xSql = xSql & " FROM  WTM_企業食材一覧 "
	xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	    '企業CD…Numeric(8,0)
    xSql = xSql & "  AND  SESSIONID = ?"
	xSql = xSql & "  AND  作成日時  = ?"
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	xSql = xSql & " ORDER BY WTM_企業食材一覧.企業食材CD,WTM_企業食材一覧.企業食材名称"
	
	'コマンドオブジェクト取得
On Error Resume Next    'Require For Download. （ダウンロード処理のため必要）
	Set objCommand = cfGetADODBCommand_Param(xSql, xParameterList, "(afSelectMeisai_Data(shokuzai_csvDownload.asp))", apstrLogName, apblnConst_DebugMode)
	'SQL発行
	Set objRS = objCommand.Execute  'Require For Download. （ダウンロード処理のため必要）
	
	If err<>0 Then
		'DBアクセスエラー
		Call csOutputSqlLog_Param(err.number, err.Description, "(afSelectMeisai_Data(shokuzai_csvDownload.asp))", xSql, xParameterList, "Error", apstrLogName, True)
        apintDefault_ErrCd = 99
	Else
	    afSelectMeisai_Data = True
	End If
	
	Set objCommand = Nothing
    Set xParameterList = Nothing

End Function
%>

<%
Function afGetHeader()
'************************************************************************
'*  関数名      : Function afGetHeader()
'*  機能概要    : ダウンロードファイル表示設定データの取得(ヘッダ出力フラグ)
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode

    afGetHeader = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_企業食材一覧表示項目設定].[表示順] "
    xSql = xSql & " FROM [M_企業食材一覧表示項目設定] " 
    xSql = xSql & " WHERE [M_企業食材一覧表示項目設定].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND [M_企業食材一覧表示項目設定].[項目ID] = 0 "  

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHeader(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    If ISNULL(xTempTbl(0,0)) Then  
	        agHeaderFlg = 0
	    Else
	        agHeaderFlg = xTempTbl(0,0)
	    End If
		afGetHeader = True
    Case SQL_DATA_NONE
	    agHeaderFlg = 0
		afGetHeader = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select
    
    Set xParameterList = Nothing
	
End Function
%>


<%'ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ取得 %>
<%
Function afSet_DownLoadFile()
'************************************************************************
'*	関数名		: afSet_DownLoadFile 
'*	機能概要	: ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙの取得
'*	引数		: 無し
'*	備考		:
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
Dim xHed
Dim xColCount
Dim xIdx

    afSet_DownLoadFile = false 
    
    'ﾀﾞｳﾝﾛｰﾄﾞ
	Response.Expires = 0
	Response.Buffer = true
	Response.Clear
	'HTTPヘッダ
	Response.AddHeader "Content-Disposition","filename=M_Ksyokuzai.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=x-sjis"
	Response.ContentType = "application/x-download"
	
	'--------------------------------------------------
    ' 表示データを取得(レコードセット)
    '--------------------------------------------------
    If Not afSelectMeisai_Data() Then
        Exit Function
    End If

	'ヘッダ部データ取得
	If agHeaderFlg = "0" Then
        For xIdx=0 To Ubound(apKoumokuNmTbl,2)
            If xIdx=0 Then
                xHed = xHed & apKoumokuNmTbl(0,xIdx)
            Else
                xHed = xHed & "," & apKoumokuNmTbl(0,xIdx)
            End If
        Next
        
        'N価使用区分が1の場合のみ
        If agintTokusyuFlg4 = 1 Then
            xHed = xHed & ",2価使用区分"
            xHed = xHed & ",3価使用区分"
        End If
        
        xHed = xHed & ",最終行ﾌﾗｸﾞ"
    End If
  
    'ヘッダ出力
    If agHeaderFlg = "0" Then
        Response.Write xHed
        Response.Write VbNewLine
    End If
    
    'N価使用区分が1の場合のみ
    If agintTokusyuFlg4 = 1 Then    	
	    xColCount = objRS.Fields.Count -2 '-2はN価分
	Else
	    xColCount = objRS.Fields.Count
	End If
	
	Do Until objRS.EOF
	    Response.Write afReaLine(xColCount, vbCrLf)
		objRS.MoveNext
	Loop
    
    Response.flush
    objRS.Close
    afSet_DownLoadFile = true 
     	
End Function
%>

<%
Function afReaLine(ByVal vColCount, ByVal vstrLineEnd)
'************************************************************************
'*  関数名      : Sub afReaLine()
'*  機能概要    : CSV出力用に一行読込
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : グローバル変数objRSを利用
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
	Dim xCol
	Dim xBuf
	Dim xSub
	xBuf = ""
	xSub = ""
	For xCol = P_CON_DL_START To vColCount -1
		If xCol > P_CON_DL_START Then
			xBuf = xBuf & ","
		End If
		
		xSub = objRS(xCol)
		
		'配送ﾊﾟﾀｰﾝｺｰﾄﾞ=0 なら 配送ﾊﾟﾀｰﾝ名称='基本配送'
		Select Case apKoumokuNmTbl(0,xCol-P_CON_DL_START)
		Case "配送ﾊﾟﾀｰﾝ名称"
		    If objRS(0) = "0" Then
		        xSub = "基本配送"
		    End If
		    
		'本部配送ﾊﾟﾀｰﾝｺｰﾄﾞ=0 なら 本部配送ﾊﾟﾀｰﾝ名称='基本配送'
		Case "本部配送ﾊﾟﾀｰﾝ名称"
		    If objRS(1) = "0" Then
		        xSub = "基本配送"
		    End If
		
		'備考（１～３）、業者備考（１～３）
		Case "備考","備考2","備考3","業者備考","業者備考2","業者備考3"
		    If Not ISNULL(xSub) Then
    		    xSub = Replace(xSub, vbCrLf, " ")
    		End If
		End Select 
		
		Select Case apKoumokuTbl(1, xCol-P_CON_DL_START)
		    Case "0"  xBuf = xBuf & xSub
		    Case "1"  xBuf = xBuf & """" & xSub & """"
		    Case "2"  xBuf = xBuf & """[" & xSub & "]"""
		End Select		
	Next
	
	'N価使用区分が1の場合のみ
    If agintTokusyuFlg4 = 1 Then
	    xBuf = xBuf & ","
	    xBuf = xBuf & objRS("2価使用区分")
	    xBuf = xBuf & ","
	    xBuf = xBuf & objRS("3価使用区分")
	End If
	
	xBuf = xBuf & ",e"
	afReaLine = xBuf & vstrLineEnd
End Function
%>
