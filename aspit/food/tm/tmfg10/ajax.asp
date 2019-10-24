<%@ Language=VBScript %>
<% Option Explicit %>

<!-- ajax.asp Rev 11.6.9 -->
<%
Response.Charset = "Shift_JIS"
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名: ajax.asp
'*  機能概要　: ajaxサーバー側処理
'*  備考　　　:
'*  更新履歴　: Rev11.6.9 新規作成 by oisi
'************************************************************************
%>

<%
'************************************************************************
' 定数定義
'************************************************************************
CONST P_CON_PHASE_DISPLAY_LIST = 0  'リスト画面表示
CONST P_CON_PHASE_INSERT = 1        '登録処理
CONST P_CON_PHASE_UPDATE = 2        '更新処理
CONST P_CON_PHASE_DELETE = 3        '削除処理
CONST P_CON_PHASE_SELECT = 4        '検索処理
CONST P_CON_PHASE_INSERT_CHECK = 5  '登録チェック処理
CONST P_CON_PHASE_UPDATE_CHECK = 6  '更新チェック処理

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

Dim apWhereSql

Select Case Cint(Request("processing"))
Case P_CON_PHASE_UPDATE
Case P_CON_PHASE_DELETE
Case P_CON_PHASE_SELECT
    Call asMakehtml_KensakuKekka()
End Select
%>

<%
Sub asSelect()
'************************************************************************
'*	関数名	  : asSelect
'*	機能概要  : 検索結果抽出
'*	引数	  : 無し
'*	戻り値    : 無し
'*	備考	  :
'*  更新履歴　: Rev11.6.9 新規作成 by oisi
'************************************************************************
    dim xSql
    dim xRcdNumber
    dim xtemp
	
	'SELECT
	xSql = ""
	xSql = xSql & "SELECT M_食材在庫情報_卸.業者CD"
	xSql = xSql & "		, 0"
	xSql = xSql & "		, '選択なし'"
	xSql = xSql & "		, ( CASE WHEN M_卸在庫警告ﾒｰﾙ送信設定.営業所CD IS NULL"
	xSql = xSql & "			THEN ''"
	xSql = xSql & "			ELSE '有'"
	xSql = xSql & "			END"
	xSql = xSql & "		  )"
	'FROM
	xSql = xSql & "  FROM M_食材在庫情報_卸"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "		  M_卸在庫警告ﾒｰﾙ送信設定"
	xSql = xSql & "	   ON M_食材在庫情報_卸.業者CD = M_卸在庫警告ﾒｰﾙ送信設定.仕入先CD"
	xSql = xSql & "	  AND M_卸在庫警告ﾒｰﾙ送信設定.営業所CD = 0"
	'WHERE
	xSql = xSql & " WHERE M_食材在庫情報_卸.業者CD = " & Session("wk_ComCd")
	if Trim(CStr(Request("EigyoshoCodeType"))) = "1" then
		if Trim(CStr(Request("EigyoshoCode_From"))) <> "" then
			xSql = xSql & "	AND 0 = " & Trim(CStr(Request("EigyoshoCode_From")))
		end if
	else
		if Trim(CStr(Request("EigyoshoCode_From"))) <> "" then
			xSql = xSql & "   AND 0 >= " & Trim(CStr(Request("EigyoshoCode_From")))
		end if
		if Trim(CStr(Request("EigyoshoCode_To"))) <> "" then
			xSql = xSql & "	AND 0 <= " & Trim(CStr(Request("EigyoshoCode_To")))
		end if
	end if
	if Trim(CStr(afDecode("EigyoshoName"))) <> "" then
		select case Trim(CStr(Request("EigyoshoNameType")))
		case "1"
			xSql = xSql & "	AND '選択なし' LIKE '%" & Trim(CStr(afDecode("EigyoshoName"))) & "%'"
		case "2"
			xSql = xSql & "	AND '選択なし' = '" & Trim(CStr(afDecode("EigyoshoName"))) & "'"
		case "3"
			xSql = xSql & "	AND '選択なし' LIKE '" & Trim(CStr(afDecode("EigyoshoName"))) & "%'"
		case "4"
			xSql = xSql & "	AND '選択なし' LIKE '%" & Trim(CStr(afDecode("EigyoshoName"))) & "'"
		end select
	end if
	if Trim(CStr(Request("SendMailConfig"))) = "1" then
		xSql = xSql & "	AND M_卸在庫警告ﾒｰﾙ送信設定.営業所CD IS NOT NULL"
	elseif Trim(CStr(Request("SendMailConfig"))) = "2" then
		xSql = xSql & "	AND M_卸在庫警告ﾒｰﾙ送信設定.営業所CD IS NULL"
	end if
	'SELECT
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_仕入先営業所.仕入先CD"
	xSql = xSql & "		, M_仕入先営業所.営業所CD"
	xSql = xSql & "		, M_仕入先営業所.営業所略称"
	xSql = xSql & "		, ( CASE WHEN M_卸在庫警告ﾒｰﾙ送信設定.営業所CD IS NULL"
	xSql = xSql & "			THEN ''"
	xSql = xSql & "			ELSE '有'"
	xSql = xSql & "			END"
	xSql = xSql & "		  )"
	'FROM
	xSql = xSql & "  FROM M_仕入先営業所"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "		  (SELECT *"
	xSql = xSql & "			 FROM M_食材在庫情報_卸"
	xSql = xSql & "			WHERE 在庫管理区分2 = 0"
	xSql = xSql & "		  ) M_食材在庫情報_卸"
	xSql = xSql & "	   ON M_仕入先営業所.仕入先CD = M_食材在庫情報_卸.業者CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "		  M_卸在庫警告ﾒｰﾙ送信設定"
	xSql = xSql & "	   ON M_仕入先営業所.仕入先CD = M_卸在庫警告ﾒｰﾙ送信設定.仕入先CD"
	xSql = xSql & "	  AND M_仕入先営業所.営業所CD = M_卸在庫警告ﾒｰﾙ送信設定.営業所CD"
	'WHERE
	xSql = xSql & " WHERE M_仕入先営業所.仕入先CD = " & Session("wk_ComCd")
	if Trim(CStr(Request("EigyoshoCodeType"))) = "1" then
		if Trim(CStr(Request("EigyoshoCode_From"))) <> "" then
			xSql = xSql & "	AND M_仕入先営業所.営業所CD = " & Trim(CStr(Request("EigyoshoCode_From")))
		end if
	else
		if Trim(CStr(Request("EigyoshoCode_From"))) <> "" then
			xSql = xSql & "   AND M_仕入先営業所.営業所CD >= " & Trim(CStr(Request("EigyoshoCode_From")))
		end if
		if Trim(CStr(Request("EigyoshoCode_To"))) <> "" then
			xSql = xSql & "	AND M_仕入先営業所.営業所CD <= " & Trim(CStr(Request("EigyoshoCode_To")))
		end if
	end if
	if Trim(CStr(afDecode("EigyoshoName"))) <> "" then
		select case Trim(CStr(Request("EigyoshoNameType")))
		case "1"
			xSql = xSql & "	AND M_仕入先営業所.営業所略称 LIKE '%" & Trim(CStr(afDecode("EigyoshoName"))) & "%'"
		case "2"
			xSql = xSql & "	AND M_仕入先営業所.営業所略称 = '" & Trim(CStr(afDecode("EigyoshoName"))) & "'"
		case "3"
			xSql = xSql & "	AND M_仕入先営業所.営業所略称 LIKE '" & Trim(CStr(afDecode("EigyoshoName"))) & "%'"
		case "4"
			xSql = xSql & "	AND M_仕入先営業所.営業所略称 LIKE '%" & Trim(CStr(afDecode("EigyoshoName"))) & "'"
		end select
	end if
	if Trim(CStr(Request("SendMailConfig"))) = "1" then
		xSql = xSql & "	AND M_卸在庫警告ﾒｰﾙ送信設定.営業所CD IS NOT NULL"
	elseif Trim(CStr(Request("SendMailConfig"))) = "2" then
		xSql = xSql & "	AND M_卸在庫警告ﾒｰﾙ送信設定.営業所CD IS NULL"
	end if
	'ORDER BY    
	xSql = xSql & " ORDER BY 2"

	'検索データの取得
	apstrResultFlg = cfMkSearchTbl(xSql,P_CON_NEXT_PAGE_PROCESS,Request("DisplayCount"),Request("RcdNumber"),aplngTotalData,apstrTblData,true)

	select case apstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		exit sub
	case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(Err.Number, "asSelect(ajax.asp):" & Err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit sub
	end select

End Sub
%>

<%
Sub asMakehtml_KensakuKekka()
'************************************************************************
'*	関数名	  : asMakehtml_KensakuKekka
'*	機能概要  : 検索結果Html作成
'*	引数	  : 無し
'*	戻り値    : 無し
'*	備考	  :
'*  更新履歴　: Rev11.6.9 新規作成 by oisi
'************************************************************************

    Call asSelect()

Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
Dim xTotalPage		'総ﾍﾟｰｼﾞ数
Dim xNowPage		'現在のﾍﾟｰｼﾞ
Dim xIdx			'カウンタ
Dim xIndex
Dim xHref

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
        <span class="common_search_result_nodata"><% = MSG_INF007 %></span>
<%
        Exit Sub
	end select
	
	'総ページ数
	xTotalPage = (aplngTotalData + Request("DisplayCount") - 1) \ Request("DisplayCount") 
	
	'現在のページ番号
    xNowPage = Request("RcdNumber") / Request("DisplayCount") + 2
%>
        <table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth tablemargin_top_0" style="width:100%;">
            <tr>
            	<td class="sub_cell_header cell_left" colspan="3">
            	    検索結果
            	    <img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgPrevData" alt="前のデータ" class="img_button" style="visibility:<%=apblnBackBtn%>;" onclick="asjSearch(<% = xNowPage - 1 %>);">
            	    件数：<% = aplngTotalData %>件(
        		    <select class="selNum2" id="selSearchShain_DispMaxCnt" onchange="asjSearch(this.value)">
						<%	For xIdx = 1 To xTotalPage %>
						<option value="<% = xIdx %>" <% If xIdx = xNowPage Then Response.Write "selected" %>><% = xIdx %></option>
						<%	Next %>
        		    </select>
                    / <% = xTotalPage %>)
            	    <img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgPrevData" alt="次のデータ" class="img_button" style="visibility:<%=apblnNextBtn%>;" onclick="asjSearch(<% = xNowPage + 1 %>);">
            	</td>
            </tr>
            
            <div id="KensakuKekka">
				<tr>
					<td class="sub_cell_header cell_center">設定</td>
					<td class="sub_cell_header cell_center">営業所CD</td>
					<td class="sub_cell_header cell_center">営業所名称</td>
				</tr>
<%
		xIndex = 0
		Do Until xIndex > ubound(apstrTblData,2)
        	xHref="<a href=""javascript:asjOpenMeisai('" & apstrTblData(1,xIndex) & "');"">"
%>
				<tr>
					<td class="sub_cell_field cell_center"><% = xHref %><% = apstrTblData(3,xIndex) %></td>
					<td class="sub_cell_field cell_center"><% = xHref %><% = apstrTblData(1,xIndex) %></td>
					<td class="sub_cell_field cell_left"><% = xHref %><% = apstrTblData(2,xIndex) %></td>
				</tr>
<%            
			xIndex = xIndex + 1
		Loop
%>
<%
End Sub
%>

<%
Function afConnectDatabase(vFunctionName)
'************************************************************************
'*	関数名	  : afConnectDatabase
'*	機能概要  : DB接続処理
'*	引数	  : vFunctionName：ファンクション名
'*	戻り値    : True：成功、False：失敗
'*	備考	  :
'*  更新履歴　: Rev11.6.9 新規作成 by oisi
'************************************************************************
	'DB接続
	If Not cfConnectDatabase Then
		'エラーログ
		Call csOutputLogTxt(Err.number, vFunctionName & "(ajax.asp):" & Err.Description, "Error", P_CON_LOG_NAME)
		
		afConnectDatabase = False
		Exit Function
	End If
	afConnectDatabase = True
End Function
%>

<%
Function afExecuteSql(Byval vSql,Byval vFunctionName)
'************************************************************************
'*	関数名	  : afExecuteSql
'*	機能概要  : SQL実行
'*	引数	  : vSql            ：Sql文
'*	    	  : vFunctionName   ：ファンクション名
'*	戻り値    : True：成功、False：失敗
'*	備考	  :
'*  更新履歴　: Rev11.6.9 新規作成 by oisi
'************************************************************************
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
%>

<%
Function afDecode(Byval vArgument)
'************************************************************************
'*	関数名	  : afDecode
'*	機能概要  : デコード処理
'*	引数	  : デコード対象
'*	戻り値    : デコード後文字列
'*	備考	  :
'*  更新履歴　: Rev11.6.9 新規作成 by oisi
'************************************************************************
    Const URI_DECODE = 5
    Dim objBASP
    
    Set objBASP = Server.CreateObject("BASP21")
    afDecode = objBASP.Base64(Request(vArgument),URI_DECODE)
End Function
%>
