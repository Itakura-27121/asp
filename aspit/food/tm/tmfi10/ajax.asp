<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ajax.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : ajax.asp
'*  機能概要    : ajaxサーバー側処理
'*  備考        :
'*  更新履歴    : Rev11.6.10 新規作成 by 田坂
'*              : Rev 22.1.20  No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="common_js.asp"-->
<%
'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_IMG_BTN_SUB_ADD_GROUP = "images/SubAddGroup.gif"    'グループ追加ボタン

CONST P_CON_NEXT_PAGE_PROCESS = 1   '次ページ処理

CONST P_CON_SELECT = 0      '参照
CONST P_CON_INS_UPD_DEL = 1 '登録・更新・削除

'************************************************************************
' 変数定義
'************************************************************************
'検索画面用変数
Dim apstrTblData()		        '検索結果データ
Dim aplngTotalData		        '検索データ総数
Dim apstrResultFlg              '検索結果フラグ

Dim apstrTblData_SelectCheck()  '検索結果データ(選択チェック用)

Dim apWhereSql

'セッションチェック
If Not(cfSessionCheck_t) Then
	Response.End
End If

Select Case Cint(Request("processing"))
Case P_CON_PHASE_INSERT
    Call asInsert()
Case P_CON_PHASE_UPDATE
    Call asUpdate()
Case P_CON_PHASE_DELETE
    Call asDelete()
Case P_CON_PHASE_SELECT
    Call asMakehtml_KensakuKekka()
Case P_CON_PHASE_INSERT_CHECK,P_CON_PHASE_UPDATE_CHECK
    Call asMakehtml_ExistenceCheck()
Case P_CON_PHASE_DISPLAY_LIST
    Call asMakehtml_List()
End Select

'************************************************************************
'*	関数名	  : asMakehtml_ExistenceCheck
'*	機能概要  : 既存データの存在チェック
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
Sub asMakehtml_ExistenceCheck()
    dim xSql
    dim xResult

    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     企業CD  "
    xSql = xSql & " FROM "
    xSql = xSql & "     MT_分析ｸﾞﾙｰﾌﾟ  "
    xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD = " & Session("Wk_ComCD")
    xSql = xSql & "     AND 分析ｸﾞﾙｰﾌﾟCD = " & Request("AnalysisGroupCode")

	'検索データの取得
	select case cfGetSearchData(xSql,xResult,true)
	case SQL_DATA_NONE
	'データ無し処理
	    If Cint(Request("processing")) = P_CON_PHASE_UPDATE_CHECK Then
%>
        <span><% = Replace(MSG_ERR017,"{0}",Request("AnalysisGroupCode")) %></span>
<%
        End If
		exit sub
	case SQL_NG
	'エラー時の処理
	    Call csInsLog(P_CON_SELECT,xSql,0,Err.Number,Err.Description,True)
		Call csOutputLogTxt(Err.Number, "asSelect(ajax.asp):" & Err.Description & "【SQL】" & xSql, "Error",P_CON_PROGRAM_ID)
		exit sub
	Case Else
	'データ有り処理
	    If Cint(Request("processing")) = P_CON_PHASE_INSERT_CHECK Then
%>
        <span><% = Replace(MSG_ERR016,"{0}",Request("AnalysisGroupCode")) %></span>
<%
        End If
	end select

End Sub

'************************************************************************
'*	関数名	  : asInsert
'*	機能概要  : 登録処理
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
Function asInsert()
    CONST CON_FUNCTION_NAME = "asInsert"
    dim xSql

	'DB接続
	If Not afConnectDatabase(CON_FUNCTION_NAME) Then
		Exit Function
	End If

    'トランザクション開始
    objConn.BeginTrans

    xSql = ""
    xSql = xSql & " INSERT INTO MT_分析ｸﾞﾙｰﾌﾟ "
    xSql = xSql & " ( "
    xSql = xSql & "     企業CD "
    xSql = xSql & "     ,分析ｸﾞﾙｰﾌﾟCD "
    xSql = xSql & "     ,分析ｸﾞﾙｰﾌﾟ名称 "
    xSql = xSql & "     ,ﾕｰｻﾞID "
    xSql = xSql & "     ,更新日付 "
    xSql = xSql & " ) "
    xSql = xSql & " VALUES "
    xSql = xSql & " ( "
    xSql = xSql & "     " & Session("Wk_ComCD")
    xSql = xSql & "     ," & Request("AnalysisGroupCode")
    xSql = xSql & "     ,'" & afDecode("AnalysisGroupName") & "' "
    xSql = xSql & "     ,'" & Session("LogonID") & "'"
    xSql = xSql & "     ,'" & cfSetDatetime() & "'"
    xSql = xSql & " ) "    

	'SQL実行
    If Not afExecuteSql(xSql,CON_FUNCTION_NAME) Then
        Exit Function
    End If
	
    'コミット
	objConn.CommitTrans
	
'	'DB切断
	Call cfCloseDatabase
	
End Function

'************************************************************************
'*	関数名	  : asUpdate
'*	機能概要  : 更新処理
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
Function asUpdate()
    CONST CON_FUNCTION_NAME = "asUpdate"
    Dim xSql
    Dim xInsertStoreCD

	'DB接続
	If Not afConnectDatabase(CON_FUNCTION_NAME) Then
		Exit Function
	End If

    'トランザクション開始
    objConn.BeginTrans

    '分析グループ名称更新
    xSql = ""
    xSql = xSql & " UPDATE MT_分析ｸﾞﾙｰﾌﾟ  "
    xSql = xSql & " SET "
    xSql = xSql & "      分析ｸﾞﾙｰﾌﾟ名称 = '" & afDecode("AnalysisGroupName") & "' "
    xSql = xSql & "     , ﾕｰｻﾞID = '" & Session("LogonID") & "'"
    xSql = xSql & "     , 更新日付 = '" & cfSetDatetime() & "'"
    xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD = " & Session("Wk_ComCD")
    xSql = xSql & " AND 分析ｸﾞﾙｰﾌﾟCD = " & Request("AnalysisGroupCode")

	'SQL実行
    If Not afExecuteSql(xSql,CON_FUNCTION_NAME) Then
        Exit Function
    End If
    	
    '分析グループ設定削除
    If Len(Request("DeleteStoreCD")) Then
        xSql = ""
        xSql = xSql & " DELETE  "
        xSql = xSql & " FROM "
        xSql = xSql & "     MT_分析ｸﾞﾙｰﾌﾟ設定 "
        xSql = xSql & " WHERE "
        xSql = xSql & "     企業CD = " & Session("Wk_ComCD")
        xSql = xSql & "     AND 分析ｸﾞﾙｰﾌﾟCD = " & Request("AnalysisGroupCode")
        xSql = xSql & "     AND 店舗CD IN (" & Request("DeleteStoreCD") & ") "	
    
        If Not afExecuteSql(xSql,CON_FUNCTION_NAME) Then
            Exit Function
        End If
    End If
    
    '分析グループ設定挿入
    dim xArrInsertStoreCD
    xArrInsertStoreCD= Split(Request("InsertStoreCD"), ",")
    For Each xInsertStoreCD In xArrInsertStoreCD
'    For Each xInsertStoreCD In Split(Request("InsertStoreCD"), ",")
        xSql = ""
        xSql = xSql & " INSERT INTO MT_分析ｸﾞﾙｰﾌﾟ設定 "
        xSql = xSql & " ( "
        xSql = xSql & "     企業CD "
        xSql = xSql & "     ,分析ｸﾞﾙｰﾌﾟCD "
        xSql = xSql & "     ,店舗CD "
        xSql = xSql & "     ,ﾕｰｻﾞID "
        xSql = xSql & "     ,更新日付 "
        xSql = xSql & " ) "
        xSql = xSql & " VALUES "
        xSql = xSql & " ( "
        xSql = xSql & "     " & Session("Wk_ComCD")
        xSql = xSql & "     ," & Request("AnalysisGroupCode")
        xSql = xSql & "     ," & xInsertStoreCD
        xSql = xSql & "     ,'" & Session("LogonID") & "'"
        xSql = xSql & "     ,'" & cfSetDatetime() & "'"
        xSql = xSql & " ) "

 	   'SQL実行
       If Not afExecuteSql(xSql,CON_FUNCTION_NAME) Then
            Exit Function
        End If
    Next

    'コミット
	objConn.CommitTrans
	
	'DB切断
	Call cfCloseDatabase
	
End Function

'************************************************************************
'*	関数名	  : asDelete
'*	機能概要  : 削除処理
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
Function asDelete()
    CONST CON_FUNCTION_NAME = "asDelete"
    dim xSql

	'DB接続
	If Not afConnectDatabase(CON_FUNCTION_NAME) Then
		Exit Function
	End If

    'トランザクション開始
    objConn.BeginTrans
    
    xSql = ""
    xSql = xSql & " DELETE "
    xSql = xSql & " FROM "
    xSql = xSql & "     MT_分析ｸﾞﾙｰﾌﾟ "
    xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD = " & Session("Wk_ComCD")
    xSql = xSql & " AND 分析ｸﾞﾙｰﾌﾟCD = " & Request("AnalysisGroupCode")
    
	'SQL実行
    If Not afExecuteSql(xSql,CON_FUNCTION_NAME) Then
        Exit Function
    End If

    xSql = ""
    xSql = xSql & " DELETE "
    xSql = xSql & " FROM "
    xSql = xSql & "     MT_分析ｸﾞﾙｰﾌﾟ設定 "
    xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD = " & Session("Wk_ComCD")
    xSql = xSql & " AND 分析ｸﾞﾙｰﾌﾟCD = " & Request("AnalysisGroupCode")
    
	'SQL実行
    If Not afExecuteSql(xSql,CON_FUNCTION_NAME) Then
        Exit Function
    End If

    'コミット
	objConn.CommitTrans
	
	'DB切断
	Call cfCloseDatabase
	
End Function

'************************************************************************
'*	関数名	  : afConnectDatabase
'*	機能概要  : DB接続処理
'*	引数	  : vFunctionName：ファンクション名
'*	戻り値    : True：成功、False：失敗
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
Function afConnectDatabase(vFunctionName)
	'DB接続
	If Not cfConnectDatabase Then
		'エラーログ
		Call csOutputLogTxt(Err.number, vFunctionName & "(ajax.asp):" & Err.Description, "Error", P_CON_LOG_NAME)
		
		afConnectDatabase = False
		Exit Function
	End If
	afConnectDatabase = True
End Function

'************************************************************************
'*	関数名	  : afExecuteSql
'*	機能概要  : SQL実行
'*	引数	  : vSql            ：Sql文
'*	    	  : vFunctionName   ：ファンクション名
'*	戻り値    : True：成功、False：失敗
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
Function afExecuteSql(Byval vSql,Byval vFunctionName)
    Dim xRecCnt
    xRecCnt = 0

    'SQL実行
    objConn.Execute vSql,xRecCnt
    
    'L_ログ
	Call csInsLog(P_CON_INS_UPD_DEL,vSql,xRecCnt,Err.Number,Err.Description,True)

	If Err.Number Then
    'DBエラー発生時

        'エラーログ
		Call csOutputLogTxt(Err.Number, vFunctionName & "(ajax.asp):" & Err.Description & "【SQL】" & vSql, "Error",P_CON_PROGRAM_ID)

		'ロールバック
		objConn.RollbackTrans

    	'DB切断
		Call cfCloseDatabase

		afExecuteSql = False

		Exit Function
	End If
	afExecuteSql = true
End Function

'************************************************************************
'*	関数名	  : asSelect
'*	機能概要  : 検索結果抽出
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
Sub asSelect()
    dim xSql
    dim xRcdNumber
    dim xtemp

    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     CASE B.分析ｸﾞﾙｰﾌﾟCD  "
    xSql = xSql & "         WHEN " & Request("AnalysisGroupCode") & " THEN 'checked'  "
    xSql = xSql & "         ELSE ''  "
    xSql = xSql & "         END "
    xSql = xSql & "     , TE.店舗CD "
    xSql = xSql & "     , TE.店舗名称 "
    Select Case Request("SortOrder")
    Case 1
        xSql = xSql & "     , TE.業態CD "
        xSql = xSql & "     , G.業態名称 "
    Case 2
        xSql = xSql & "     , TE.地区CD "
        xSql = xSql & "     , TI.地区名称 "
    Case 3
        xSql = xSql & "     , '-' "
        xSql = xSql & "     , '' "
    End Select
    xSql = xSql & " FROM "
    xSql = xSql & "     M_店舗 TE  "
    xSql = xSql & "     LEFT JOIN MT_分析ｸﾞﾙｰﾌﾟ設定 B  "
    xSql = xSql & "         ON TE.企業CD = B.企業CD  "
    xSql = xSql & "         AND TE.店舗CD = B.店舗CD "
    xSql = xSql & "         AND B.分析ｸﾞﾙｰﾌﾟCD = " & Request("AnalysisGroupCode")
    xSql = xSql & "     , M_業態 G "
    xSql = xSql & "     , M_地区 TI  "
    
    '抽出条件
    apWhereSql = ""
    apWhereSql = apWhereSql & " WHERE "
    apWhereSql = apWhereSql & "     TE.企業CD = G.企業CD  "
    apWhereSql = apWhereSql & "     AND TE.業態CD = G.業態CD  "
    apWhereSql = apWhereSql & "     AND TE.企業CD = TI.企業CD  "
    apWhereSql = apWhereSql & "     AND TE.地区CD = TI.地区CD  "
    apWhereSql = apWhereSql & "     AND TE.企業CD = " & Session("Wk_ComCD")
    
    '業態CD
    apWhereSql = apWhereSql & afMakeSql_int("TE.業態CD","CategoryCode")
    
    '業態名称
    apWhereSql = apWhereSql & afMakeSql_str("G.業態名称","CategoryName")

    '地区CD
    apWhereSql = apWhereSql & afMakeSql_int("TE.地区CD","AreaCode")

    '地区名称
    apWhereSql = apWhereSql & afMakeSql_str("TI.地区名称","AreaName")

    '店舗CD
    apWhereSql = apWhereSql & afMakeSql_int("TE.店舗CD","StoreCode")

    '店舗名称
    apWhereSql = apWhereSql & afMakeSql_str("TE.店舗名称","StoreName")
    
    '坪数
    apWhereSql = apWhereSql & afMakeSql_int("TE.坪数","FloorSpace")

    '席数
    apWhereSql = apWhereSql & afMakeSql_int("TE.席数","Seats")

    '設定店舗
    Select Case Request("SetStore")
    Case 1
        apWhereSql = apWhereSql & "     AND B.分析ｸﾞﾙｰﾌﾟCD = " & Request("AnalysisGroupCode")
    Case 2
        apWhereSql = apWhereSql & "     AND (B.分析ｸﾞﾙｰﾌﾟCD <> " & Request("AnalysisGroupCode") & " or B.分析ｸﾞﾙｰﾌﾟCD is null) "
    Case 3
        
    End Select
    
    xSql = xSql & apWhereSql

    '表示順    
    xSql = xSql & " ORDER BY "
    Select Case Request("SortOrder")
    Case 1
        xSql = xSql & "     TE.業態CD,TE.店舗CD "
    Case 2
        xSql = xSql & "     TE.地区CD,TE.店舗CD "
    Case 3
        xSql = xSql & "     TE.店舗CD "
    End Select

	'検索データの取得
	apstrResultFlg = cfMkSearchTbl(xSql,P_CON_NEXT_PAGE_PROCESS,Request("DisplayCount"),Request("RcdNumber"),aplngTotalData,apstrTblData,true)
	
	'L_ログ
    Call csInsLog(P_CON_SELECT,xSql,aplngTotalData,Err.Number,Err.Description,True)
    
	select case apstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		exit sub
	case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(Err.Number, "asSelect(ajax.asp):" & Err.Description & "【SQL】" & xSql, "Error",P_CON_PROGRAM_ID)
		exit sub
	end select

    '検索データの取得(チェックボックス用)
	select case cfMkArraySearchData(xSql,xtemp,apstrTblData_SelectCheck,true)
	case SQL_DATA_NONE
	'データ無し処理
		exit sub
	case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(Err.Number, "asSelect(ajax.asp):" & Err.Description & "【SQL】" & xSql, "Error",P_CON_PROGRAM_ID)
		exit sub
	end select

End Sub

'************************************************************************
'*	関数名	  : afMakeSql_int
'*	機能概要  : 検索条件を生成(数値型)
'*	引数	  : vColumn ：カラム名
'*	    	  : vId     ：loadで渡される変数
'*	戻り値    : Sql文
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
Function afMakeSql_int(Byval vColumn,Byval vId)
    Dim xSql
    Select Case Request(vId & "_SearchMethod")
    Case 1
        If Len(Request(vId & "_From")) Then
            xSql = xSql & "     AND " & vColumn & " = " & Request(vId & "_From")
        End If
    Case 2,""
        If Len(Request(vId & "_From")) Then
            xSql = xSql & "     AND " & Request(vId & "_From") & " <= " & vColumn
        End If
        If Len(Request(vId & "_To")) Then
            xSql = xSql & "     AND " & vColumn & " <= " & Request(vId & "_To")
        End If
    End Select
    
    afMakeSql_int = xSql

End Function

'************************************************************************
'*	関数名	  : afMakeSql_str
'*	機能概要  : 検索条件を生成(文字列型)
'*	引数	  : vColumn ：カラム名
'*	    	  : vId     ：loadで渡される変数
'*	戻り値    : Sql文
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
Function afMakeSql_str(Byval vColumn,Byval vId)
    Dim xSql
    Select Case Request(vId & "_SearchMethod")
    Case 1
        If Len(Request(vId)) Then
            xSql = xSql & "     AND " & vColumn & " LIKE '%" & afDecode(vId) & "%' "
        End If
    Case 2
        If Len(Request(vId)) Then
            xSql = xSql & "     AND " & vColumn & " = '" & afDecode(vId) & "' "
        End If
    Case 3
        If Len(Request(vId)) Then
            xSql = xSql & "     AND " & vColumn & " LIKE '" & afDecode(vId) & "%' "
        End If
    Case 4
        If Len(Request(vId)) Then
            xSql = xSql & "     AND " & vColumn & " LIKE '%" & afDecode(vId) & "' "
        End If
    End Select
    
    afMakeSql_str = xSql

End Function

'************************************************************************
'*	関数名	  : asMakehtml_KensakuKekka
'*	機能概要  : 検索結果Html作成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
Sub asMakehtml_KensakuKekka()

    Call asSelect()

Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
Dim xTotalPage		'総ﾍﾟｰｼﾞ数
Dim xNowPage		'現在のﾍﾟｰｼﾞ
Dim xIdx			'カウンタ
Dim xIndex
Dim xChecked        '"Checked"格納用
Dim xCheckedCode
Dim xDeleteCode
Dim xCheckedCodeArray

Dim xCategoryAreaTemp
Dim xCategoryArea

	'ページ判定処理
	'初期設定(次へ・前へ非表示)
	apblnNextBtn="hidden"
	apblnBackBtn="hidden"
	
	select case apstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="hidden"
		apblnBackBtn="visible"
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn="visible"
		apblnBackBtn="visible"
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn="visible"
		apblnBackBtn="hidden"
	case SQL_DATA_NONE
%>
        <table class="tbl_radius tbl_shadow common_search_tbl_margin tablewidth tablemargin_bottom_0">
            <tr>
            	<td class="cell_center" colspan="3">
                    <span class="common_search_result_nodata error_massage"><% = MSG_INF007 %></span>
            	</td>
            </tr>
        </table>
<%
        Exit Sub
	end select
	
	'総ページ数
	xTotalPage = (aplngTotalData + Request("DisplayCount") - 1) \ Request("DisplayCount") 
	
	'現在のページ番号
    xNowPage = Request("RcdNumber") / Request("DisplayCount") + 2

    '削除用コード生成
    xIndex = 0
    Do Until xIndex > ubound(apstrTblData_SelectCheck,2)
                
        if apstrTblData_SelectCheck(0,xIndex) = "checked" then
            if len(xDeleteCode) then
                xDeleteCode = xDeleteCode + ","
            end if
            xDeleteCode = xDeleteCode & apstrTblData_SelectCheck(1,xIndex)
        end if
        xIndex = xIndex + 1
    Loop

    'チェックボックス用配列生成
    if Request("CheckedCode") <> "undefined" and Request("CheckedCode") <> "" then
        xCheckedCode = Request("CheckedCode")
    else
        xCheckedCode = xDeleteCode
    end if
    xCheckedCodeArray = split(xCheckedCode,",")

%>
        <table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth" >
            <tr>
            	<td class="sub_cell_header common_search_cell_title">
					<table width="100%">
						<tr>
							<td class="common_search_cell_title" style="padding:0px 0px 0px 145px;">検 索 条 件
							</td>
							<td align="right">
							    <img src="<% = G_CON_IMG_BTN_SUB_SEARCH_AGAIN %>" id="imgSearchAgain" alt="再検索" class="img_right img_button">
							</td>
						</tr>
					</table>
            	</td>
            </tr>
        </table>
        <br>
        <table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth">
            <tr>
            	<td class="common_search_cell_header cell_left common_search_cell_title">
					<table width="100%">
						<tr>
            				<td class="common_search_cell_title">検 索 結 果</td>
							<td style="padding:2px 0px 0px 0px;">
            					<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgPrevData" alt="前のデータ" class="img_button" style="visibility:<%=apblnBackBtn%>;" onclick="asjSearch(<% = xNowPage - 1 %>);">
							</td>
							<td class="common_search_cell_title">
            					件数：<% = aplngTotalData %>件(
        						<select class="selNum2 " id="selSearchShain_DispMaxCnt" onchange="asjSearch(this.value)">
									<%	For xIdx = 1 To xTotalPage %>
									<option value="<% = xIdx %>" <% If xIdx = xNowPage Then Response.Write "selected" %>><% = xIdx %></option>
									<%	Next %>
        						</select>
							/ <% = xTotalPage %>)
							</td>
							<td style="padding:2px 0px 0px 0px;">
            					<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgPrevData" alt="次のデータ" class="img_button" style="visibility:<%=apblnNextBtn%>;" onclick="asjSearch(<% = xNowPage + 1 %>);">
							</td>
						</tr>
					</table>
            	</td>
            </tr>
        </table>
        <br>
        <table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth">
            <tr>
            	<td class="sub_cell_header cell_center" width="57px">選択</td>
            	<td class="sub_cell_header cell_center" width="90px">店舗CD</td>
            	<td class="sub_cell_header cell_center">店舗名称</td>
            </tr>
        </table>
            
        <div class="divScroll">
        <table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth" style="margin:0px">
<%
            xIndex = 0
            Do Until xIndex > ubound(apstrTblData,2)
                
                '業態名・地区名制御
                If Cstr(xCategoryAreaTemp) <> Cstr(apstrTblData(3,xIndex)) Then
                    xCategoryAreaTemp = apstrTblData(3,xIndex)
                    If apstrTblData(3,xIndex) = "-" Then
                        xCategoryArea = ""
                    Else
                        xCategoryArea = apstrTblData(4,xIndex)
                    End If
%>
            <tr>
            	<td class="sub_cell_header sub_cell_header3 cell_center">
            	    <input type="checkbox" class="chkSelectAll" name="chkSelectAll" value="<% = apstrTblData(3,xIndex) %>">
            	</td>
            	<td class="sub_cell_header sub_cell_header3 cell_left" colspan="2"><% = xCategoryArea %></td>
            </tr>
<%
                End If
                
                '選択チェック制御
                dim xCode
                xChecked = ""
                For each xCode in xCheckedCodeArray
                    if cStr(apstrTblData(1,xIndex)) = xCode then
                            xChecked = "Checked"
                        exit for
                    end if
                Next
%>          
            <tr>
            	<td class="sub_cell_field cell_center" width="57px">
            	    <input type="checkbox" class="<% = apstrTblData(3,xIndex) %>" name="chkSelect" value="<% = apstrTblData(1,xIndex) %>" <% = xChecked %>>
            	</td>
            	<td class="sub_cell_field cell_right" width="90px"><% = apstrTblData(1,xIndex) %></td>
            	<td class="sub_cell_field cell_left"><% = apstrTblData(2,xIndex) %></td>
            </tr>
<%            
                xIndex = xIndex + 1
            Loop
%>
        </table>
        </div>
        <input type="hidden" class="hid_CheckedCode" id="hid_CheckedCode" name="hid_CheckedCode" value="<% = xCheckedCode %>">
        <input type="hidden" id="hid_DeleteCode" name="hid_DeleteCode" value="<% = xDeleteCode %>">

<script Language="JavaScript">
<!--
//=================================================
// 画面ロード時
//=================================================
$(function() {
    //全チェック制御
    var jchkAll
    $("input[name='chkSelectAll']").each(function() {
        jchkAll = true;
        $("." + $(this).val()).each(function() {
        
            if (!$(this).attr("checked")){
                jchkAll = false;
                return true;
            }
        });
        $(this).attr("checked", jchkAll);
    });
})
-->
</script>

<%
End Sub

'************************************************************************
'*	関数名	  : afDecode
'*	機能概要  : デコード処理
'*	引数	  : デコード対象
'*	戻り値    : デコード後文字列
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
Function afDecode(Byval vArgument)
    Const URI_DECODE = 5
    Dim objBASP
    
    Set objBASP = Server.CreateObject("BASP21")
    afDecode = objBASP.Base64(Request(vArgument),URI_DECODE)
End Function


'************************************************************************
'*  関数名      : asMakehtml_List 
'*  機能概要    : リスト画面Html作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.6.10  新規作成 by 田坂
'*              : Rev 22.1.20  No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Sub asMakehtml_List()
    Dim xCounter
    Dim xCounter_Store
    Dim xAnalysisGroupCode
    Dim xHref
    
    Call asMainCreateList()
%>
<div style="width: 620px; padding: 2px; text-align: right;">
    <img src="<% = P_CON_IMG_BTN_SUB_ADD_GROUP %>" id="imgAddGroup" alt="グループ追加" class="img_button">
</div>
<table class="tbl_radius tbl_shadow">
    <tr>
    	<td class="cell_header cell_center">分析グループコード</td>
    	<td class="cell_header cell_center" colspan="4">分析グループ名称</td>
    </tr>
<%
    xCounter = 0
    xAnalysisGroupCode = ""
    Do until xCounter >= aplngTotalData
        If Cstr(xAnalysisGroupCode) <> Cstr(apstrTblData(0,xCounter)) Then
        
        	xHref="<a href=""javascript:asjOpenKensaku('" & apstrTblData(0,xCounter) & "','" & apstrTblData(1,xCounter) & "');"">"
%>
            <tr>
            	<td class="cell_field cell_right"><% = xHref %><% = apstrTblData(0,xCounter) %></td>
            	<td class="cell_field cell_left" colspan="2" width="383px"><% = xHref %><% = apstrTblData(1,xCounter) %></td>
            	<td class="cell_field cell_right" width="60px"><% = apstrTblData(2,xCounter) %>件</td>
<%
            If apstrTblData(2,xCounter) = 0 Then
%>
            	<td class="cell_field cell_center" width="30px"></td>
<%
            Else
%>
            	<td class="cell_field cell_center" width="30px"><img src="<% = G_CON_IMG_BTN_MAXIMIZE %>" id="imgOpenHierarchy<% = apstrTblData(0,xCounter) %>" class="img_button" alt="階層開く" onclick="asjHierarchy(<% = apstrTblData(0,xCounter) %>)"></td>
<%
            End If
%>
            </tr>
<%
            xAnalysisGroupCode = apstrTblData(0,xCounter)
            xCounter_Store = 0
        End If

        If Not isNull(apstrTblData(3,xCounter)) then
%>
            <tr class="Hierarchy Hierarchy<% = apstrTblData(0,xCounter) %>">
<%
            If xCounter_Store = 0 Then
%>
            	<td class="cell_header cell_center" rowspan="<% = apstrTblData(2,xCounter) %>">設定店舗</td>
<%
            End If
%>
    	        <td class="cell_field cell_right"><% = apstrTblData(3,xCounter) %></td>
    	        <td class="cell_field cell_left" style="border-style:solid none"><% = apstrTblData(4,xCounter) %></td>
    	        <td class="cell_field" style="border-style:solid none"></td>
    	        <td class="cell_field" style="border-style:solid solid solid none"></td>
    	    </tr>
<%
        End If
        xCounter_Store = xCounter_Store + 1
        xCounter = xCounter + 1
    Loop
%>
</table>

<script Language="JavaScript">
<!--
//=================================================
// 画面ロード時
//=================================================
$(function() {
    //階層非表示
    $(".Hierarchy").hide()
})
-->
</script>

<%
End Sub

'************************************************************************
'*  関数名　　: asMainCreateList() 
'*  機能概要　: 表示データ抽出
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev11.6.10 新規作成 by 田坂
'************************************************************************
Sub asMainCreateList()
    dim xSql
    dim xRtn

    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     B.分析ｸﾞﾙｰﾌﾟCD "
    xSql = xSql & "     , B.分析ｸﾞﾙｰﾌﾟ名称 "
    xSql = xSql & "     , (  "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             COUNT(BS2.分析ｸﾞﾙｰﾌﾟCD)  "
    xSql = xSql & "         FROM "
    xSql = xSql & "             MT_分析ｸﾞﾙｰﾌﾟ設定 BS2  "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             BS2.企業CD = BS.企業CD  "
    xSql = xSql & "             AND BS2.分析ｸﾞﾙｰﾌﾟCD = BS.分析ｸﾞﾙｰﾌﾟCD "
    xSql = xSql & "     ) AS 件数 "
    xSql = xSql & "     , T.店舗CD "
    xSql = xSql & "     , T.店舗名称  "
    xSql = xSql & " FROM "
    xSql = xSql & "     MT_分析ｸﾞﾙｰﾌﾟ B  "
    xSql = xSql & "     LEFT JOIN MT_分析ｸﾞﾙｰﾌﾟ設定 BS  "
    xSql = xSql & "         ON B.企業CD = BS.企業CD  "
    xSql = xSql & "         AND B.分析ｸﾞﾙｰﾌﾟCD = BS.分析ｸﾞﾙｰﾌﾟCD  "
    xSql = xSql & "     LEFT JOIN M_店舗 T  "
    xSql = xSql & "         ON B.企業CD = T.企業CD  "
    xSql = xSql & "         AND BS.店舗CD = T.店舗CD  "
    xSql = xSql & " WHERE "
    xSql = xSql & "     B.企業CD = " & Session("Wk_ComCD")
    xSql = xSql & " ORDER BY "
    xSql = xSql & "     B.分析ｸﾞﾙｰﾌﾟCD "
	
	xRtn = cfMkArraySearchData(xSql,aplngTotalData,apstrTblData,True)
	
	'L_ログ
    Call csInsLog(P_CON_SELECT,xSql,aplngTotalData,Err.Number,Err.Description,True)

	'検索データの取得
	select case xRtn
	case SQL_DATA_NONE
	'データ無し処理
		redim preserve apstrTblData(3,0)
		exit sub
	case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(Err.Number, "asMainCreateList(ajax.asp):" & Err.Description & "【SQL】" & xSql, "Error",P_CON_PROGRAM_ID)
		exit sub
	end select
	
end sub
%>