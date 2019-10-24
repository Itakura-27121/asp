<!-- user_config -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: user_config.asp
'*	機能概要		: ユーザ設定画面
'*	備考			: 
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************


Function afGetUserListData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetUserListData
'*	機能概要		: ユーザリストデータ取得処理
'*	引数			: ByRef rListTbl：ユーザリストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
	
	afGetUserListData = False
	
	'SQL文
	xStr = "SELECT DISTINCT [ﾕｰｻﾞID]"
	xStr = xStr & " FROM [M_ユーザ]"
	If CStr(Session("WK_ComType")) = CON_HONBU Then
		xStr = xStr & " WHERE [利用者区分] IN (" & CON_HONBU & ", " & CON_TENPO & ")"
	Else
		xStr = xStr & " WHERE [利用者区分]=" & Session("WK_ComType")
	End If
	xStr = xStr & "   AND [企業CD]=" & Session("WK_ComCd")
	asOutputDebugModeSqlLogTxt("afGetUserListData(user_config.asp)")
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetUserListData(user_config.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetUserListData = True
	
End Function

Function afGetSsoData(ByVal vPageHoukou, ByVal vMax, ByRef rRcdNumber, ByRef rRcdCount, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetSsoData
'*	機能概要		: ユーザリストデータ取得処理
'*	引数			: ByVal vPageHoukou：0:初回,1:次ページ,2:前ページ(IN)
'*					: ByVal vMax：1ページ最大表示件数(IN)
'*					: ByRef rRcdNumber：検索開始レコード位置(IN/OUT)
'*					: ByRef rRcdCount：検索結果レコード数(OUT)
'*					: ByRef rListTbl：ユーザリストデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
	
	afGetSsoData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [POSTﾕｰｻﾞID]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & " FROM [MT_環境設定_SSOﾕｰｻﾞ変換]"
	xStr = xStr & " WHERE [利用者区分]=" & Session("WK_ComType")
	xStr = xStr & "   AND [企業CD]=" & Session("WK_ComCd")
	asOutputDebugModeSqlLogTxt("afGetSsoData(user_config.asp)")
	
	apSsoSearchResult = cfMkSearchTbl(xStr, vPageHoukou, vMax, rRcdNumber, rRcdCount, rListTbl, False)
	Select Case apSsoSearchResult
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetSsoData(user_config.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_DEL
		apstrMessage = MSG_ERR002
	Case SQL_DATA_NONE
		rRcdNumber = 0
		rRcdCount = 0
		Erase rListTbl
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetSsoData = True
	
End Function

Function afUpdateUserConfigData()
'************************************************************************
'*	関数名			: Function afUpdateUserConfigData
'*	機能概要		: ユーザリストデータ更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
Dim xPostUserId
Dim xConvertUserId
Dim xRecCnt
Dim xIdx
	
	afUpdateUserConfigData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	For xIdx = 0 To CLng(Request("hidSelectCount")) - 1
		xPostUserId = CStr(Request("hidPostUser" & xIdx))
		xConvertUserId = CStr(Request("selConvertUserId" & xIdx))
		If InStr(Request("chkDelete"), xPostUserId) = 0 And xConvertUserId <> "" And Not(IsNull(xConvertUserId)) Then
			'SQL文
			xStr = "DELETE FROM [MT_環境設定_SSOﾕｰｻﾞ変換]"
			xStr = xStr & " WHERE [利用者区分]=" & Session("WK_ComType")
			xStr = xStr & "   AND [企業CD]=" & Session("WK_ComCd")
			xStr = xStr & "   AND [POSTﾕｰｻﾞID] = '" & xPostUserId & "'"
			asOutputDebugModeSqlLogTxt("afUpdateUserConfigData(user_config.asp)")
			
			'DELETE実行
			objConn.execute xStr, xRecCnt
			
			If err<>0 Then
				'DBエラー発生時
				apstrMessage = MSG_ERR001
				apstrDetail = "afUpdateUserConfigData(config.asp):" & err.Description & "【SQL】" & xStr
				Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
				Exit Function
			End If
			
			'SQL文
			xStr = "INSERT INTO [MT_環境設定_SSOﾕｰｻﾞ変換]"
			xStr = xStr & "([利用者区分]"
			xStr = xStr & ",[企業CD]"
			xStr = xStr & ",[ﾕｰｻﾞID]"
			xStr = xStr & ",[POSTﾕｰｻﾞID]"
			xStr = xStr & ",[更新ﾕｰｻﾞID]"
			xStr = xStr & ",[更新日付])"
			xStr = xStr & "VALUES"
			xStr = xStr & "(" & Session("WK_ComType")		'<利用者区分, numeric,>
			xStr = xStr & "," & Session("WK_ComCd")			'<企業CD, numeric,>
			xStr = xStr & ",'" & xConvertUserId & "'"		'<ﾕｰｻﾞID, varchar(8),>
			xStr = xStr & ",'" & xPostUserId & "'"			'<POSTﾕｰｻﾞID, varchar(20),>
			xStr = xStr & ",'" & SESSION("LogonID") & "'"	'<更新ﾕｰｻﾞID, varchar(8),>
			xStr = xStr & ",'" & cfSetDateTime() & "')"		'<更新日付, varchar(19),>
			asOutputDebugModeSqlLogTxt("afInsertUserConfigData(config.asp)")
			
			'INSERT実行
			objConn.execute xStr, xRecCnt
			
			If err<>0 Then
				'DBエラー発生時
				apstrMessage = MSG_ERR001
				apstrDetail = "afUpdateUserConfigData(config.asp):" & err.Description & "【SQL】" & xStr
				Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
				Exit Function
			End If
		End If
	Next
	
	afUpdateUserConfigData = True
	
End Function

Function afInsertUserConfigData()
'************************************************************************
'*	関数名			: Function afInsertUserConfigData
'*	機能概要		: ユーザリストデータ追加処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
Dim xPostUserId
Dim xListCnt
Dim xListTbl()
Dim xRecCnt
Dim xIdx
	
	afInsertUserConfigData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	For xIdx = 0 To CLng(Request("hidAddCount")) - 1
		xPostUserId = CStr(Request("txtAddPostUser" & xIdx))
		If xPostUserId <> "" And Not(IsNull(xPostUserId)) Then
			'SQL文
			xStr = "SELECT [POSTﾕｰｻﾞID]"
			xStr = xStr & " FROM [MT_環境設定_SSOﾕｰｻﾞ変換]"
			xStr = xStr & " WHERE [利用者区分]=" & Session("WK_ComType")
			xStr = xStr & "   AND [企業CD]=" & Session("WK_ComCd")
			xStr = xStr & "   AND [POSTﾕｰｻﾞID]='" & xPostUserId & "'"
			asOutputDebugModeSqlLogTxt("afInsertUserConfigData(config.asp)")
			
			Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
			Case SQL_NG
				apstrMessage = MSG_ERR001
				apstrDetail = "afInsertUserConfigData(config.asp):" & err.Description & "【SQL】" & xStr
				Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
				Exit Function
			Case SQL_DATA_NONE
				'SQL文
				xStr = "INSERT INTO [MT_環境設定_SSOﾕｰｻﾞ変換]"
				xStr = xStr & "([利用者区分]"
				xStr = xStr & ",[企業CD]"
				xStr = xStr & ",[ﾕｰｻﾞID]"
				xStr = xStr & ",[POSTﾕｰｻﾞID]"
				xStr = xStr & ",[更新ﾕｰｻﾞID]"
				xStr = xStr & ",[更新日付])"
				xStr = xStr & "VALUES"
				xStr = xStr & "(" & Session("WK_ComType")							'<利用者区分, numeric,>
				xStr = xStr & "," & Session("WK_ComCd")								'<企業CD, numeric,>
				xStr = xStr & ",'" & Request("selAddConvertUserId" & xIdx) & "'"	'<ﾕｰｻﾞID, varchar(8),>
				xStr = xStr & ",'" & xPostUserId & "'"								'<POSTﾕｰｻﾞID, varchar(20),>
				xStr = xStr & ",'" & SESSION("LogonID") & "'"						'<更新ﾕｰｻﾞID, varchar(8),>
				xStr = xStr & ",'" & cfSetDateTime() & "')"							'<更新日付, varchar(19),>
				asOutputDebugModeSqlLogTxt("afInsertUserConfigData(config.asp)")
				
				'INSERT実行
				objConn.execute xStr, xRecCnt
				
				If err<>0 Then
					'DBエラー発生時
					apstrMessage = MSG_ERR001
					apstrDetail = "afInsertUserConfigData(config.asp):" & err.Description & "【SQL】" & xStr
					Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
					Exit Function
				End If
			Case Else
				'PostUser「xPostUserId」は既に登録済みです
				apstrMessage = Replace(MSG_INF014, "{0}", xPostUserId)
				Exit Function
			End Select
		End If
	Next
	
	afInsertUserConfigData = True
	
End Function

Function afDeleteUserConfigData()
'************************************************************************
'*	関数名			: Function afDeleteUserConfigData
'*	機能概要		: ユーザリストデータ削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeleteUserConfigData = False
	
	If Request("chkDelete") = "" Then
		afDeleteUserConfigData = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [MT_環境設定_SSOﾕｰｻﾞ変換]"
	xStr = xStr & " WHERE [利用者区分]=" & Session("WK_ComType")
	xStr = xStr & "   AND [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & "   AND [POSTﾕｰｻﾞID] IN (" & Request("chkDelete") & ")"
	asOutputDebugModeSqlLogTxt("afDeleteUserConfigData(user_config.asp)")
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteUserConfigData(user_config.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	End If
	
	afDeleteUserConfigData = True
	
End Function

Sub asMake_UserConfigHtml()
'************************************************************************
'*	関数名			: Sub asMake_UserConfigHtml
'*	機能概要		: ユーザ設定画面のHTML作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
Dim xPOSTUser			'POSTUser
Dim xConvertUserId		'変換ユーザID

Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル
Dim xVisibleSelPage		'ページセレクト表示スタイル
Dim xSelectCount
Dim xRow
Dim xIdx
	' 現在ページ
	xPage = apSsoRcdNumber/CInt(P_CON_PAGE_MAX)+1
	' 総ページ数
	xPageMax = (apSsoRcdCount + CInt(P_CON_PAGE_MAX) - 1) \ CInt(P_CON_PAGE_MAX)
	If apSsoSearchResult = BUTTON_BACK Or apSsoSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apSsoSearchResult = BUTTON_NEXT Or apSsoSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
	If apSsoSearchResult = BUTTON_BACK Or apSsoSearchResult = BUTTON_NEXT Or apSsoSearchResult = BUTTON_BOTH Then
		xVisibleSelPage = "visible"
	Else
		xVisibleSelPage = "hidden"
	End If
%>
<div>
	<form action="portal.asp" method="post" name="frmMain" onsubmit="return false">
	<%	If apSsoRcdCount > 0 Then %>
	<table>
	<tr>
		<td width="75px">&nbsp</td>
		<td width="90px" class="cell_center" onclick="asjMoveFirstPage();">
			<span class="forLinkText" style="visibility:<% = xVisibleBtnPrev %>;">最初のページ</span>
		</td>
		<td width="95px" class="cell_center">
			<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgBtnPrev" alt="前のデータ" class="img_button"
			 onclick="asjMovePrevPage();" style="visibility:<% = xVisibleBtnPrev %>;" />
		</td>
		<td width="80px" class="cell_center">
			<select size="1" id="selPage" onchange="asjMovePage(this.value)" class="selNum2" style="visibility:<% = xVisibleSelPage %>;">
				<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% If xIdx = xPage Then Response.Write "selected" %>><% = xIdx %></option>
				<%	Next %>
			</select>
		</td>
		<td width="95px" class="cell_center">
			<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgSearchShainNext" alt="次のデータ" class="img_button"
			 onclick="asjMoveNextPage();" style="visibility:<% = xVisibleBtnNext %>;" />
		</td>
		<td width="90px" class="cell_center" onclick="asjMoveLastPage();">
			<span class="forLinkText" style="visibility:<% = xVisibleBtnNext %>;">最後のページ</span>
		</td>
		<td width="140px">
			件数：<% = apSsoRcdCount %>件(<% = xPageMax %>ページ)
		</td>
	</tr>
	</table>
	<%	End If %>
	<table class="tbl_radius tbl_shadow tbl_border" id="tblUserConfig">
	<colgroup>
		<col width="80px" />
		<col width="540px" />
		<col width="30px" />
	</colgroup>
	<tbody id="tbodyUserConfig">
<%
	If apSsoRcdCount > 0 Then
		For xRow = LBound(apSsoDataTbl, 2) To UBound(apSsoDataTbl, 2)
			xPOSTUser = apSsoDataTbl(0, xRow)
			xConvertUserId = apSsoDataTbl(1, xRow)
%>
	<tr>
		<td class="cell_header" nowrap>ユーザ変換</td>
		<td class="cell_field" nowrap>
			<table>
			<tr>
				<td width="65px">POSTUser：</td>
				<td width="150px">
					<label class="lblPostUser"><% = xPOSTUser %></label>
					<input type="hidden" name="hidPostUser<% = xRow %>" value="<% = xPOSTUser %>">
				</td>
				<td width="5px">&nbsp;</td>
				<td width="90px">変換ユーザID</td>
				<td width="220px">
					<select id="selConvertUserId<% = xRow %>" name="selConvertUserId<% = xRow %>" class="sel_100per" onchange="asjOnChangeConvertUserId(this)">
						<option value="" <% If xConvertUserId = "" Then Response.Write "selected" %>></option>
						<%	Call csMakeList(apUserListTbl, 0, 0, xConvertUserId, False, apUserListCnt) %>
					</select>
				</td>
			</tr>
			</table>
		</td>
		<td class="cell_field cell_center">
			<input type="checkbox" name="chkDelete" value="'<% = xPOSTUser %>'" />
		</td>
	</tr>
<%
		Next
		
		xSelectCount = UBound(apSsoDataTbl, 2) - LBound(apSsoDataTbl, 2) + 1
	Else
		xSelectCount = 0
	End If
%>
	</tbody>
	</table>
	
	<div id="divAddUser">
		<img src="<% = G_CON_IMG_BTN_SUB_ADD_USER %>" id="imgUserAdd" alt="ユーザ追加" class="img_button img_right"
		 onclick="asjUserAdd();" />
	</div>
	
	<table class="tbl_radius tbl_shadow tbl_border" id="tblUserAddBase">
	<tbody id="tbodyUserAddBase">
	<tr>
		<td class="cell_header" nowrap>ユーザ変換</td>
		<td class="cell_field" nowrap>
			<table>
			<tr>
				<td width="65px">POSTUser：</td>
				<td width="150px">
					<input type="text" class="txtAlphabet txt_100per txtAddPostUser" maxlength="20" value="" disabled />
				</td>
				<td width="5px">&nbsp;</td>
				<td width="90px">変換ユーザID</td>
				<td width="220px">
					<select class="sel_100per selAddConvertUserId" disabled>
						<option value="" selected></option>
						<%	Call csMakeList(apUserListTbl, 0, 0, Null, False, apUserListCnt) %>
					</select>
				</td>
			</tr>
			</table>
		</td>
		<td class="cell_field cell_center">&nbsp;</td>
	</tr>
	</tbody>
	</table>
	<input type="hidden" name="hidMode" value="<% = P_CON_MODE_USER_CONFIG %>" >
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidUpdateFlg" value="false">
	<input type="hidden" name="hidRcdNumber" value="<% = apSsoRcdNumber %>">
	<input type="hidden" name="hidPageMax" value="<% = xPageMax %>">
	<input type="hidden" name="hidSelectCount" value="<% = xSelectCount %>" />
	<input type="hidden" name="hidAddCount" value="0" />
	</form>
</div>
<%
End Sub
%>
