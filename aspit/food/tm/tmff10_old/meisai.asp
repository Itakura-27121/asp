<!-- search.asp -->
<%
'************************************************************************
'*	ファイル名　: meisai.asp
'*  機能概要　　: シフトパターン明細画面
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
%>

<%
Function afGetSelectPatternData()
'************************************************************************
'*  関数名　　: Function afGetSelectPatternData() 
'*  機能概要　: 選択シフトパターンデータを取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetSelectPatternData = False

	xSql = ""
	xSql = xSql & " SELECT ﾊﾟﾀｰﾝCD, ﾊﾟﾀｰﾝ名称, 開始時刻, 終了時刻 "
	xSql = xSql & "   FROM M_ｼﾌﾄﾊﾟﾀｰﾝ"
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCode
	xSql = xSql & "    AND ﾊﾟﾀｰﾝCD = " & apintPatternCode
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'DBエラー時の処理
			Call csOutputLogTxt(err.number, "afGetSelectPatternData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'データ無し処理
			aplngErrorCd = P_CON_ERR_DATA_DELETED
			Exit Function
	End Select

	'値設定
	apintPatternCode     = xData(0,0)	'ﾊﾟﾀｰﾝCD
	apstrPatternName     = xData(1,0)	'ﾊﾟﾀｰﾝ名称
	apstrPatternTimeFrom = xData(2,0)	'ﾊﾟﾀｰﾝ時刻(From)[hh:mm]
	apstrPatternTimeTo   = xData(3,0)	'ﾊﾟﾀｰﾝ時刻(To)[hh:mm]

	afGetSelectPatternData = True

End Function
%>

<%
Sub asMakeHtml_SelectResult()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_SelectResult() 
'*  機能概要　: 選択シフトパターンデータを表示
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
%>
<form name="frmMeisai">

    <div id="divButtonBlock" style="width: 550px; margin-top:10px; margin-bottom:10px;">
		<span style="color: red; font-weight: bold; float: left;"><%= apstrMeisaiMessage %></span>
		<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_right img_button" onclick="document.frmMeisai.reset();" />
	</div>

	<table id="tblMain" width="550px" class="tbl_radius tbl_shadow tbl_border tbl_Tab">
	<colgroup>
		<col width="140px" />
		<col width="auto" />
	</colgroup>
	<tr>
		<td class="cell_header cell_center" nowrap>パターンコード</td>
		<td class="cell_field clearfix" nowrap>
<%		If apstrPhase = P_CON_PHASE_SELECT Then %>
		    <label id="idPatternCode"><%= apintPatternCode %></label>
<%		Else %>
			<input type="text" id="idPatternCode" class="txtNum3 left" maxlength="2" value="<%= apintPatternCode %>" />
			<img src="<%= G_CON_IMG_ICON_REQUIRED %>" class="right" />
<%		End If %>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>パターン名称</td>
		<td class="cell_field clearfix" nowrap>
			<table height="100%" class="left">
			<tr><td align="left">
				<input type="text" id="idPatternName" class="left" style="width: 240px; ime-mode:active;" maxlength="30" value="<%= apstrPatternName %>">
			</td>
			<td align="left">全角15文字まで</td><tr>
			</table>
			<img src="<%= G_CON_IMG_ICON_REQUIRED %>" class="right" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>パターン時刻</td>
		<td class="cell_field clearfix" nowrap>
			<div class="left">
				<select id="idSelPatternTimeFromHour" class="selNum2">
				<%Call asMakeDropBox_Time(0,apstrPatternTimeFrom,False)%>
				</select>
				<label>：</label>
				<select id="idSelPatternTimeFromMinute" class="selNum2">
				<%Call asMakeDropBox_Time(1,apstrPatternTimeFrom,False)%>
				</select>
				<label>&nbsp;～&nbsp;</label>
				<select id="idSelPatternTimeToHour" class="selNum2">
				<%Call asMakeDropBox_Time(0,apstrPatternTimeTo,False)%>
				</select>
				<label>：</label>
				<select id="idSelPatternTimeToMinute" class="selNum2">
				<%Call asMakeDropBox_Time(1,apstrPatternTimeTo,False)%>
				</select>
			</div>
			<img src="<%= G_CON_IMG_ICON_REQUIRED %>" class="right" />
		</td>
	</tr>
	</table>

</form>
<%
End Sub
%>

<%
Function afInsertData()
'************************************************************************
'*  関数名　　: Function afInsertData() 
'*  機能概要　: 新規登録処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xRecCnt

On Error Resume Next

	afInsertData = False


	'データ存在チェック
	xSql = ""
	xSql = xSql & " SELECT 企業CD "
	xSql = xSql & "   FROM M_ｼﾌﾄﾊﾟﾀｰﾝ"
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCode
	xSql = xSql & "    AND ﾊﾟﾀｰﾝCD = " & apintPatternCode
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'DBエラー時
			Call csOutputLogTxt(err.number, "afInsertData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_SUCCESS
		'既にデータが存在
			aplngErrorCd = P_CON_ERR_DATA_REGISTERED
			'明細表示用メッセージ
			apstrMeisaiMessage = afSetErrorMessage(aplngErrorCd)
			Exit Function
	End Select


	objConn.BeginTrans	'トランザクション開始

	'データ登録
	xSql = ""
	xSql = xSql & "INSERT INTO M_ｼﾌﾄﾊﾟﾀｰﾝ ("
	xSql = xSql & "  企業CD "
	xSql = xSql & ", ﾊﾟﾀｰﾝCD "
	xSql = xSql & ", ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & ", 開始時刻 "
	xSql = xSql & ", 終了時刻 "
	xSql = xSql & ", ﾕｰｻﾞID "
	xSql = xSql & ", 更新日付 "
	xSql = xSql & " ) VALUES ( "
	xSql = xSql &        aplngKigyoCode
	xSql = xSql & ","  & apintPatternCode
	xSql = xSql & ",'" & apstrPatternName & "'"
	xSql = xSql & ",'" & apstrPatternTimeFrom & "'"
	xSql = xSql & ",'" & apstrPatternTimeTo & "'"
	xSql = xSql & ",'" & Session("LogonID") & "'"
	xSql = xSql & ",'" & cfSetDateTime() & "'"
	xSql = xSql & " ) "
	objConn.EXECUTE xSql,xRecCnt
	If Err=0 Then
		'成功
		Call csInsLog(1, xSql, xRecCnt, Err.number, Err.description,False)
	Else
		'エラー
		Call csOutputLogTxt(err.number, "afInsertData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		aplngErrorCd = P_CON_ERR_DB_ERROR
		objConn.RollbackTrans 'ロールバック
		Exit Function
	End If
	
	objConn.CommitTrans 'コミット


	afInsertData = True

End Function
%>

<%
Function afUpdateData()
'************************************************************************
'*  関数名　　: Function afUpdateData() 
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xRecCnt

On Error Resume Next

	afUpdateData = False


	'データ存在チェック
	xSql = ""
	xSql = xSql & " SELECT 企業CD "
	xSql = xSql & "   FROM M_ｼﾌﾄﾊﾟﾀｰﾝ"
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCode
	xSql = xSql & "    AND ﾊﾟﾀｰﾝCD = " & apintPatternCode
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'DBエラー時
			Call csOutputLogTxt(err.number, "afUpdateData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'データ無し(他のユーザーに削除されている)
			aplngErrorCd = P_CON_ERR_DATA_DELETED
			Exit Function
	End Select


	objConn.BeginTrans	'トランザクション開始

	'データ更新
	xSql = ""
	xSql = xSql & " UPDATE M_ｼﾌﾄﾊﾟﾀｰﾝ SET "
	xSql = xSql & "  企業CD    = "  & aplngKigyoCode
	xSql = xSql & ", ﾊﾟﾀｰﾝCD   = "  & apintPatternCode
	xSql = xSql & ", ﾊﾟﾀｰﾝ名称 = '" & apstrPatternName & "'"
	xSql = xSql & ", 開始時刻  = '" & apstrPatternTimeFrom & "'"
	xSql = xSql & ", 終了時刻  = '" & apstrPatternTimeTo & "'"
	xSql = xSql & ", ﾕｰｻﾞID    = '" & Session("LogonID")  & "'"
	xSql = xSql & ", 更新日付  = '" & cfSetDatetime()  & "'"
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCode
	xSql = xSql & "    AND ﾊﾟﾀｰﾝCD = "  & apintPatternCode
	objConn.EXECUTE xSql,xRecCnt
	If Err=0 Then
		'成功
		Call csInsLog(1, xSql, xRecCnt, Err.number, Err.description,False)
	Else
		'エラー
		Call csOutputLogTxt(err.number, "afUpdateData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		aplngErrorCd = P_CON_ERR_DB_ERROR
		objConn.RollbackTrans 'ロールバック
		Exit Function
	End If
	
	objConn.CommitTrans 'コミット


	afUpdateData = True

End Function
%>

<%
Function afDeleteData()
'************************************************************************
'*  関数名　　: Function afDeleteData() 
'*  機能概要　: 削除処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xRecCnt

On Error Resume Next

	afDeleteData = False


	objConn.BeginTrans	'トランザクション開始

	'データ削除
	xSql = ""
	xSql = xSql & " DELETE FROM M_ｼﾌﾄﾊﾟﾀｰﾝ "
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCode
	xSql = xSql & "    AND ﾊﾟﾀｰﾝCD = "  & apintPatternCode
	objConn.EXECUTE xSql,xRecCnt
	If Err=0 Then
		'成功
		Call csInsLog(1, xSql, xRecCnt, Err.number, Err.description,False)
	Else
		'エラー
		Call csOutputLogTxt(err.number, "afDeleteData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		aplngErrorCd = P_CON_ERR_DB_ERROR
		objConn.RollbackTrans 'ロールバック
		Exit Function
	End If
	
	objConn.CommitTrans 'コミット


	afDeleteData = True

End Function
%>