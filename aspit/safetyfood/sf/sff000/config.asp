<!-- config -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: config.asp
'*	機能概要		: 環境設定画面
'*	備考			: 
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'*	        		: Rev 25.6.9  V2A9-1090 食の安心情報サービス通知機能追加（s-1329）by 伊藤
'************************************************************************


Function afGetConfigData(ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetConfigData
'*	機能概要		: 環境設定データ取得処理
'*	引数			: ByRef rListTbl：企業マスタデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
Dim xListCnt
	
	afGetConfigData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [SSO使用区分]"
	xStr = xStr & ",[TOPﾎﾞﾀﾝ制御]"
	xStr = xStr & ",[TOPURL]"
	xStr = xStr & ",[企業ﾛｺﾞ画像]"
	xStr = xStr & ",[ｼｽﾃﾑﾀｲﾄﾙ画像]"
	xStr = xStr & ",[ｼｽﾃﾑｱｲｺﾝ画像]"
	xStr = xStr & ",[SSO遷移先URL]"
	xStr = xStr & ",[他ｼｽﾃﾑ遷移区分]"
	xStr = xStr & ",[ﾍﾙﾌﾟ表示区分]"
	xStr = xStr & " FROM [M_環境設定_ﾎﾟｰﾀﾙ_基本設定]"
	xStr = xStr & " WHERE [利用者区分]=" & Session("WK_ComType")
	xStr = xStr & "   AND [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & "   AND [ｼｽﾃﾑID]=3"
	asOutputDebugModeSqlLogTxt("afGetConfigData(config.asp)")
	
	Select Case cfMkArraySearchData(xStr, xListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetConfigData(config.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		ReDim Preserve rListTbl(8, 0)
		rListTbl(0, 0) = 0
		rListTbl(1, 0) = 0
		rListTbl(2, 0) = ""
		rListTbl(3, 0) = ""
		rListTbl(4, 0) = ""
		rListTbl(5, 0) = ""
		rListTbl(6, 0) = ""
		rListTbl(7, 0) = 0
		rListTbl(8, 0) = 1
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetConfigData = True
	
End Function

Function afGetTargetData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetTargetData
'*	機能概要		: 遷移先リストデータ取得処理
'*	引数			: ByRef rListTbl：遷移先リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
	
	afGetTargetData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " '' AS 遷移先URL"
	xStr = xStr & ",'' AS 遷移先名称"
	xStr = xStr & ", -999 AS 表示順"
	xStr = xStr & " "
	xStr = xStr & "UNION"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " 遷移先URL"
	xStr = xStr & ",遷移先名称"
	xStr = xStr & ",表示順"
	xStr = xStr & " FROM MNT_環境設定_ﾎﾟｰﾀﾙ_遷移"
	xStr = xStr & " WHERE ｼｽﾃﾑID = 3"
	xStr = xStr & " AND 企業区分 = 0"
	xStr = xStr & " AND 設定企業CD = 0"
	xStr = xStr & " AND NOT EXISTS"
	xStr = xStr & " (SELECT 'X' FROM MNT_環境設定_ﾎﾟｰﾀﾙ_遷移"
	xStr = xStr & " WHERE ｼｽﾃﾑID = 3"
	xStr = xStr & " AND 企業区分 = " & Session("WK_ComType")
	xStr = xStr & " AND 設定企業CD = " & Session("WK_ComCd")
	xStr = xStr & " )"
	xStr = xStr & " "
	xStr = xStr & "UNION"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " 遷移先URL"
	xStr = xStr & ",遷移先名称"
	xStr = xStr & ",表示順"
	xStr = xStr & " FROM MNT_環境設定_ﾎﾟｰﾀﾙ_遷移"
	xStr = xStr & " WHERE ｼｽﾃﾑID = 3"
	xStr = xStr & " AND 企業区分 = " & Session("WK_ComType")
	xStr = xStr & " AND 設定企業CD = " & Session("WK_ComCd")
	xStr = xStr & " "
	xStr = xStr & "ORDER BY 表示順"
	asOutputDebugModeSqlLogTxt("afGetTargetData(config.asp)")
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetTargetData(config.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_NONE
		rListCnt = 0
		Erase rListTbl
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetTargetData = True
	
End Function

Function afUpdateConfigData()
'************************************************************************
'*	関数名			: Function afUpdateConfigData
'*	機能概要		: 環境設定データ更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xRecCnt
	
	afUpdateConfigData = False
	
	'SQL文
	xStr = "SELECT [ｼｽﾃﾑID]"
	xStr = xStr & " FROM [M_環境設定_ﾎﾟｰﾀﾙ_基本設定]"
	xStr = xStr & " WHERE [利用者区分]=" & Session("WK_ComType")
	xStr = xStr & "   AND [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & "   AND [ｼｽﾃﾑID]=3"
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateConfigData(config.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_NONE
		'SQL文
		xStr = "INSERT INTO [M_環境設定_ﾎﾟｰﾀﾙ_基本設定]"
		xStr = xStr & "([利用者区分]"
		xStr = xStr & ",[企業CD]"
		xStr = xStr & ",[ｼｽﾃﾑID]"
		xStr = xStr & ",[企業ﾛｺﾞ画像]"
		xStr = xStr & ",[TOPﾎﾞﾀﾝ制御]"
		xStr = xStr & ",[TOPURL]"
		xStr = xStr & ",[ｼｽﾃﾑｱｲｺﾝ画像]"
		xStr = xStr & ",[SSO遷移先URL]"
		xStr = xStr & ",[他ｼｽﾃﾑ遷移区分]"
		xStr = xStr & ",[SSO使用区分]"
		xStr = xStr & ",[ﾍﾙﾌﾟ表示区分]"
		xStr = xStr & ",[ﾕｰｻﾞID]"
		xStr = xStr & ",[更新日付])"
		xStr = xStr & "VALUES"
		xStr = xStr & "(" & Session("WK_ComType")						'<利用者区分, numeric,>
		xStr = xStr & "," & Session("WK_ComCd")							'<企業CD, numeric,>
		xStr = xStr & ",3"												'<ｼｽﾃﾑID, numeric,>
		xStr = xStr & ",''"												'<企業ﾛｺﾞ画像, varchar(20),>
		xStr = xStr & "," & Request("rdoTopButtonCtl")					'<TOPﾎﾞﾀﾝ制御, numeric,>
		xStr = xStr & ",'" & Request("txtTopURL") & "'"					'<TOPURL, varchar(100),>
		xStr = xStr & ",''"												'<ｼｽﾃﾑｱｲｺﾝ画像, varchar(20),>
		xStr = xStr & ",'" & Request("selTargetUrl") & "'"				'<SSO遷移先URL, varchar(100),>
		xStr = xStr & "," & Request("rdoTransOther")					'<他ｼｽﾃﾑ遷移区分, numeric,>
		xStr = xStr & "," & afIIf(Request("chkSsoUseKbn") = "1", 1, 0)	'<SSO使用区分, numeric,>
		xStr = xStr & "," & Request("rdoShowHelp")						'<ﾍﾙﾌﾟ表示区分, numeric,>
		xStr = xStr & "," & "'" & SESSION("LogonID") & "'"				'<ﾕｰｻﾞID, varchar(8),>
		xStr = xStr & ",'" & cfSetDateTime() & "')"						'<更新日付, varchar(19),>
	Case Else
		'SQL文
		xStr = "UPDATE [M_環境設定_ﾎﾟｰﾀﾙ_基本設定]"
		xStr = xStr & " SET"
		xStr = xStr & "  [TOPﾎﾞﾀﾝ制御] = " & Request("rdoTopButtonCtl")
		xStr = xStr & ", [TOPURL] = '" & Request("txtTopURL") & "'"
		xStr = xStr & ", [SSO遷移先URL] = '" & Request("selTargetUrl") & "'"
		xStr = xStr & ", [他ｼｽﾃﾑ遷移区分] = " & Request("rdoTransOther")
		xStr = xStr & ", [SSO使用区分] = " & afIIf(Request("chkSsoUseKbn") = "1", 1, 0)
		xStr = xStr & ", [ﾍﾙﾌﾟ表示区分] = " & Request("rdoShowHelp")
		xStr = xStr & ", [ﾕｰｻﾞID] = '" & SESSION("LogonID") & "'"
		xStr = xStr & ", [更新日付] = '" & cfSetDatetime() & "'"
		xStr = xStr & " WHERE [利用者区分]=" & Session("WK_ComType")
		xStr = xStr & "   AND [企業CD]=" & Session("WK_ComCd")
		xStr = xStr & "   AND [ｼｽﾃﾑID]=3"
	End Select
	asOutputDebugModeSqlLogTxt("afUpdateConfigData(config.asp)")
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateConfigData(config.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	End If
	
	afUpdateConfigData = True
	
End Function

Sub asMake_ConfigHtml()
'************************************************************************
'*	関数名			: Sub asMake_ConfigHtml
'*	機能概要		: 環境設定画面のHTML作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'*	        		: Rev 25.6.9  V2A9-1090 食の安心情報サービス通知機能追加（s-1329）by 伊藤
'************************************************************************
Const CON_SSO_SF_URL = "https://www.example.com"
Const CON_HEAD_WIDTH = "130px"
Const CON_BODY_WIDTH = "640px"
Dim xSsoUseKbn
Dim xTopButtonCtl
Dim xTopURL
Dim xLogoImage
Dim xTitleImage
Dim xIconImage
Dim xTarget
Dim xTransOther
Dim xShowHelp
	xSsoUseKbn		 = CInt(apConfigTbl(0, 0))
	xTopButtonCtl	 = CInt(apConfigTbl(1, 0))
	xTopURL			 = CStr(afIIf(IsNull(apConfigTbl(2, 0)), "", apConfigTbl(2, 0)))
	xLogoImage		 = CStr(afIIf(IsNull(apConfigTbl(3, 0)), "", apConfigTbl(3, 0)))
	xTitleImage		 = CStr(afIIf(IsNull(apConfigTbl(4, 0)), "", apConfigTbl(4, 0)))
	xIconImage		 = CStr(afIIf(IsNull(apConfigTbl(5, 0)), "", apConfigTbl(5, 0)))
	xTarget			 = CStr(afIIf(IsNull(apConfigTbl(6, 0)), "", apConfigTbl(6, 0)))
	xTransOther		 = CInt(apConfigTbl(7, 0))
	xShowHelp		 = CInt(apConfigTbl(8, 0))
%>
<div>
	<form action="portal.asp" method="post" name="frmMain" onsubmit="return false">
	<table class="tbl_radius tbl_shadow tbl_border" id="tblConfig1">
	<colgroup>
		<col width="<% = CON_HEAD_WIDTH %>" />
		<col width="<% = CON_BODY_WIDTH %>" />
	</colgroup>
	<tr>
		<td class="cell_header2" nowrap>ｼﾝｸﾞﾙｻｲﾝｵﾝ設定</td>
		<td class="cell_field2" nowrap>
			<input type="checkbox" id="chkSsoUseKbn" name="chkSsoUseKbn"
			 value="1" <% = cfCompareToChecked(xSsoUseKbn, "1") %> />
			<label for="chkSsoUseKbn">利用する</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header2" nowrap>TOPﾎﾞﾀﾝ制御</td>
		<td class="cell_field2" nowrap>
			<input type="radio" id="rdoTopButtonCtl_0" name="rdoTopButtonCtl"
			 value="0" <% = cfCompareToChecked(xTopButtonCtl, 0) %> />
			<label for="rdoTopButtonCtl_0">ASPITの既定</label>
			
			<input type="radio" id="rdoTopButtonCtl_1" name="rdoTopButtonCtl"
			 value="1" <% = cfCompareToChecked(xTopButtonCtl, 1) %> />
			<label for="rdoTopButtonCtl_1">下記URLへ連携</label>
			
			<input type="radio" id="rdoTopButtonCtl_2" name="rdoTopButtonCtl"
			 value="2" <% = cfCompareToChecked(xTopButtonCtl, 2) %> />
			<label for="rdoTopButtonCtl_2">画面を閉じる</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header2" nowrap>TOPURL</td>
		<td class="cell_field2" nowrap>
			<input type="text" id="txtTopURL" name="txtTopURL" class="txt_100per" maxlength="100" value="<% = xTopURL %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header2" nowrap>企業ﾛｺﾞ画像</td>
		<td class="cell_field2" nowrap><% = xLogoImage %></td>
	</tr>
	<tr>
		<td class="cell_header2" nowrap>ﾀｲﾄﾙ画像</td>
		<td class="cell_field2" nowrap><% = xTitleImage %></td>
	</tr>
	<tr>
		<td class="cell_header2" nowrap>ｼｽﾃﾑｱｲｺﾝ画像</td>
		<td class="cell_field2" nowrap><% = xIconImage %></td>
	</tr>
	<tr>
		<td class="cell_header2" nowrap>遷移先機能</td>
		<td class="cell_field2" nowrap>
			<select id="selTargetUrl" name="selTargetUrl">
				<%	Call asMakeTargetList(apTargetTbl, 0, 1, xTarget, False, apTargetCnt) %>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_header2" nowrap>他ｼｽﾃﾑへの遷移</td>
		<td class="cell_field2" nowrap>
			<input type="radio" id="rdoTransOther_0" name="rdoTransOther"
			 value="0" <% = cfCompareToChecked(xTransOther, 0) %> />
			<label for="rdoTransOther_0">可</label>
			
			<input type="radio" id="rdoTransOther_1" name="rdoTransOther"
			 value="1" <% = cfCompareToChecked(xTransOther, 1) %> />
			<label for="rdoTransOther_1">不可</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header2" nowrap>ﾍﾙﾌﾟ(ﾏﾆｭｱﾙ)表示</td>
		<td class="cell_field2" nowrap>
			<input type="radio" id="rdoShowHelp_1" name="rdoShowHelp"
			 value="1" <% = cfCompareToChecked(xShowHelp, 1) %> />
			<label for="rdoShowHelp_1">可</label>
			
			<input type="radio" id="rdoShowHelp_0" name="rdoShowHelp"
			 value="0" <% = cfCompareToChecked(xShowHelp, 0) %> />
			<label for="rdoShowHelp_0">不可</label>
		</td>
	</tr>
	</table>
	
	<table class="tbl_radius tbl_shadow tbl_border" id="tblConfig2">
	<colgroup>
		<col width="<% = CON_HEAD_WIDTH %>" />
		<col width="<% = CON_BODY_WIDTH %>" />
	</colgroup>
	<tr>
		<td class="cell_header" nowrap>ｼﾝｸﾞﾙｻｲﾝｵﾝ指定URL</td>
		<td class="cell_field" nowrap><% = CON_SSO_SF_URL %></td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="4" nowrap>POSTﾃﾞｰﾀ</td>
		<td class="cell_field" nowrap>ssoKigyoCd=<% = Session("Wk_ComCD") %>(固定)</td>
	</tr>
	<tr>
		<td class="cell_field" nowrap>ssoKigyokbn=<% = Session("Wk_ComType") %>(固定)</td>
	</tr>
	<tr>
		<td class="cell_field" nowrap>
			ssoUserIDHenkan=0 or 1（ﾕｰｻﾞ変換を使用する場合は1をｾｯﾄ）
		</td>
	</tr>
	<tr>
		<td class="cell_field" nowrap>
			ssoUserID=任意
		</td>
	</tr>
	</table>
		<%	Call csSessionCheck_hiddenHtml() %>
		<input type="hidden" name="hidMode" value="<% = P_CON_MODE_CONFIG %>" >
		<input type="hidden" name="hidPhase">
	</form>
</div>
<%
End Sub

Sub asMakeTargetList(ByVal apvalTblData(), _
				ByVal apintValIdx,ByVal apintDispIdx, _
				ByVal apstrSelValue,ByVal apbolNoSelect, _
				ByVal apintRecCnt)
'************************************************************************
'*  関数名　　: Sub asMakeTargetList()
'*  機能概要　: リストボックス作成関数
'*			　: csMakeListは空文字に対応できない為個別対応
'*  引数　　　: ByVal apvalTblData()	リストボックス格納配列名	
'*  　　　　　: ByVal apintValIdx		リストボックスVALUE値テーブル指定添え字
'*  　　　　　: ByVal apintDispIdx		リストボックス表示項目テーブル添え字
'*  　　　　　: ByVal apstrSelValue		リストボックス初期選択行VALUE値
'*  　　　　　: ByVal apbolNoSelect		TRUE=「選択無し」表示あり,FALSE=「選択無し」表示無し
'*  　　　　　: ByVal apintRecCnt		取得レコード件数
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
DIM xintIdx		'繰り返し処理用添え字
Dim xstrHTML	'HTML文格納変数
	
	'「選択無し」表示あり
	If apbolNoSelect Then
		if apstrSelValue="NOSELECT" then
			Response.Write "<option value='NOSELECT' selected>選択なし</option>"
		else
			Response.Write "<option value='NOSELECT'>選択なし</option>"
		end if
	End If
	
	If apintRecCnt = 0 Then
		Exit Sub
	End If
	
	xintIdx = 0
	
	Do until xintIdx > ubound(apvalTblData,2)
		
		xstrHTML = Chr(13) & "<option value=""" & apvalTblData(apintValIdx,xintIdx)
		
		'選択行のVALUE値が設定してある場合、その行を選択行にする。
		'NULL値の場合は選択行は先頭行となる。
		If IsNull(apstrSelValue) Then
			xstrHTML = xstrHTML &  """>"
		ELSEIf Cstr(apstrSelValue) = Cstr(apvalTblData(apintValIdx,xintIdx)) Then
			xstrHTML = xstrHTML &  """ selected>"
		Else
			xstrHTML = xstrHTML &  """>"
		End If
		xstrHTML = xstrHTML & apvalTblData(apintDispIdx,xintIdx) & "</option>"
		Response.Write xstrHTML
		xintIdx = xintIdx + 1
	loop
	
End sub
%>
