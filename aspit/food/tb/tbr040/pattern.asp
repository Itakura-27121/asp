<!-- pattern.asp Rev 12.3.15 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************

'************************************************************************
'*  ファイル名　  : pattern.asp
'*  機能概要　　　: 帳票出力ﾊﾟﾀｰﾝ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************

'◆◆変数宣言◆◆
Dim apStrSyukeiPattern()
Dim apIntSyukeiPatternCnt
Dim apStrSyukeiSetItem()
Dim apIntSyukeiSetItemCnt
Dim apStrSyukeiItem()
Dim apIntSyukeiItemCnt
Dim apstrDateTime

Sub asPatternSet()
'************************************************************************
'*	関数名			: Sub asPatternSet
'*	機能概要		: 帳票出力ﾊﾟﾀｰﾝ処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴        : 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
	
	'DB接続
	If Not cfConnectDatabase() Then
		apintErrorCd = 99
		Exit Sub
	End If
	
	'現在日時
	apstrDateTime	= Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	Select Case Request("hidPhase")
	Case "UPDATE"
		'更新ボタン押下処理
		If Request("hidPatternCd") = "0" Then
			'新規作成を選択しているので、insert
			If afInsertSyukeiPattern() = False Then
				apintErrorCd = 99
				Exit Sub
			End If
			
			If afInsertSyukeiItem() = False Then
				apintErrorCd = 99
				Exit Sub
			End If
		Else
			If afUpdateSyukeiPattern() = False Then
				apintErrorCd = 99
				Exit Sub
			End If
			If afUpdateSyukeiItem() = False Then
				apintErrorCd = 99
				Exit Sub
			End If
		End If
		apintErrorCd = 20
	Case "DELETE"
		'削除ボタン押下処理
		If afDeleteSyukeiPattern() = False Then
			apintErrorCd = 99
			Exit Sub
		End If
		
		If afDeleteSyukeiItem() = False Then
			apintErrorCd = 99
			Exit Sub	
		End If
		apintErrorCd = 30
	End Select
	
	'M_勤怠集計表ﾊﾟﾀｰﾝ取得
	If afGetSyukeiPattern() = False Then
		apintErrorCd = 99
		Exit Sub
	End If

	'M_勤怠集計表ﾊﾟﾀｰﾝ詳細取得
	If afGetSyukeiItem() = False Then
		apintErrorCd = 99
		Exit Sub
	End If
	
	'M_勤怠集計表設定項目取得
	If afGetSyukeiSetItem() = False Then
		apintErrorCd = 99
		Exit Sub
	End If
	
End Sub

Function afCreatePatternSetHtml()
'************************************************************************
'*	関数名			: Function afCreatePatternSetHtml
'*	機能概要		: 帳票出力ﾊﾟﾀｰﾝ設定画面HTMLの作成
'*	引数			: 無し
'*	備考			:
'*  更新履歴        : 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
	Dim xIdx
%>
<form action="default.asp" method="post" name="frmPatternSet" id="idFrmPatternSet">
	<div align="center">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">帳票出力ﾊﾟﾀｰﾝ</div><STRONG></STRONG>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" id="idCloseBtn" class="PopupCloser img_right img_button" onclick="cfClosePopup()"/>
		<div style="clear:both;"></div>
	</div>
	<table class="tbl_radius tbl_shadow tbl_border" width="420px" height="60px">
		<tr>
			<td class="cell_header cell_center" width="140px">
					パターン名
			</td>
			<td class="cell_field" width="280px">
				<select id="idSelPattern" name="patternCd" class="sel_100per" style="margin-bottom:5px;" onchange="asjSetPatternForPattern(this.value)">
					<option value="0" selected>新規作成</option>
					<% If apIntSyukeiPatternCnt > 0 Then
					       For xIdx = 0 To UBound(apStrSyukeiPattern, 2)%>
					<option value="<%= apStrSyukeiPattern(0, xIdx)%>"><%= apStrSyukeiPattern(1, xIdx) %></option>
					    <% Next
					   End If %>
				</select>
				<input type="hidden" id="idHidPatternCd" name="hidPatternCd">
				<input type="text" id="idTxtPattern" name="patternName" value=""  style="width:100%;float:left" maxlength="30">
				<input type="hidden" id="idHidPatternName" name="hidPatternName">
			</td>
		</tr>
	</table>
	<br>
	<% 'プルダウン変更時のラジオボタンの選択値
	   If apIntSyukeiItemCnt > 0 Then
	       For xIdx = 0 To UBound(apStrSyukeiItem,2) %>
	           <input type="hidden" id="idHidPattern<%= apStrSyukeiItem(0,xIdx)%>" name="hidPattern" value="<%= apStrSyukeiItem(1,xIdx) %>">
	    <% Next
	   End If
	%>
	<table class="tbl_radius tbl_shadow tbl_border" width="420px">
		<tr>
			<td class="cell_header cell_left" width="140px">
				①
			</td>
			<td class="cell_header cell_left" width="140px">
				②
			</td>
		    <td class="cell_header cell_left" width="140px">
				③
			</td>
		</tr>
		<tr>
			<td class="cell_field cell_left">
				<label for="item1_0">
				<input type="radio" id="item1_0" name="item1" value="0" checked>選択無し</input>
				</label>
				<% If apIntSyukeiSetItemCnt > 0 Then
				       For xIdx = 0 To UBound(apStrSyukeiSetItem, 2) %>
				    <br>
				    <label for="item1_<%=xIdx+1%>">
					<input type="radio" id="item1_<%=xIdx+1%>" name="item1" value="<%= apStrSyukeiSetItem(0, xIdx) %>"><%= apStrSyukeiSetItem(1, xIdx) %></input>
					</label>
					<% Next
				   End If %>
				   <input type="hidden" id="idHidItem1" name="hidItem1">
			</td>
			<td class="cell_field cell_left">
				<label for="item2_0">
				<input type="radio" id="item2_0" name="item2" value="0" checked>選択無し</input>
				</label>
				<% If apIntSyukeiSetItemCnt > 0 Then
				       For xIdx = 0 To UBound(apStrSyukeiSetItem, 2) %>
				    <br>
				    <label for="item2_<%=xIdx+1%>">
					<input type="radio" id="item2_<%=xIdx+1%>" name="item2" value="<%= apStrSyukeiSetItem(0, xIdx) %>"><%= apStrSyukeiSetItem(1, xIdx) %></input>
					</label>
					<% Next
				   End If %>
				   <input type="hidden" id="idHidItem2" name="hidItem2">
			</td>
			<td class="cell_field cell_left">
				<label for="item3_0">
				<input type="radio" id="item3_0" name="item3" value="0" checked>選択無し</input>
				</label>
				<% If apIntSyukeiSetItemCnt > 0 Then
				       For xIdx = 0 To UBound(apStrSyukeiSetItem, 2) %>
				    <br>
				    <label for="item3_<%=xIdx+1%>">
					<input type="radio" id="item3_<%=xIdx+1%>" name="item3" value="<%= apStrSyukeiSetItem(0, xIdx) %>"><%= apStrSyukeiSetItem(1, xIdx) %></input>
					</label>
					<% Next
				   End If %>
				   <input type="hidden" id="idHidItem3" name="hidItem3">
			</td>
		</tr>
	</table>
	</div>
	<div style="width:420px">
		<%'削除ボタン%>
		<img src="<%= G_CON_IMG_BTN_SUB_DELETE %>" alt="削除" id="idDeleteBtn" class="img_button img_nodisp" style="float:right" onclick="if(!afjDelete()){return false;};" />
		<%'更新ボタン%>
		<img src="<%= G_CON_IMG_BTN_SUB_UPDATE %>" alt="更新" id="idUpdateBtn" class="img_button img_right" onclick="if(!afjUpdate()){return false;};" />
	</div>
	<input type="hidden" id="idHidPhase" name="hidPhase">
	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
</form>
<%
	afCreatePatternSetHtml = True
	
End Function

Function afGetSyukeiPattern()
'************************************************************************
'*  ファイル名　  : Function afGetSyukeiPattern
'*  機能概要　　　: M_勤怠集計表ﾊﾟﾀｰﾝ取得
'*  戻り値　　　　: True:取得成功 / False:取得失敗
'*  備考　　　　　:
'*  更新履歴　　　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
Dim xSql

	afGetSyukeiPattern = True
	
	'勤怠集計表ﾊﾟﾀｰﾝからデータ取得
	xSql = ""
	xSql = xSql & " SELECT DISTINCT M_勤怠集計表ﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD, M_勤怠集計表ﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xSql = xSql & " FROM M_勤怠集計表ﾊﾟﾀｰﾝ"
	xSql = xSql & " LEFT JOIN M_勤怠集計表ﾊﾟﾀｰﾝ詳細 ON M_勤怠集計表ﾊﾟﾀｰﾝ.企業CD = M_勤怠集計表ﾊﾟﾀｰﾝ詳細.企業CD"
	xSql = xSql & " WHERE M_勤怠集計表ﾊﾟﾀｰﾝ.企業CD =" & Session("Wk_ComCd")
	
	Select Case cfMkArraySearchData(xSql, apIntSyukeiPatternCnt, apStrSyukeiPattern, False)
	Case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afGetSyukeiPattern(pattern.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrorCd = 99
		Exit Function
	End Select
	
	afGetSyukeiPattern = True

End Function

Function afGetSyukeiItem()
'************************************************************************
'*  ファイル名　  : Function afGetSyukeiItem
'*  機能概要　　　: M_勤怠集計表ﾊﾟﾀｰﾝ詳細取得
'*  戻り値　　　　: True:取得成功 / False:取得失敗
'*  備考　　　　　:
'*  更新履歴　　　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
Dim xSql
Dim xData()
Dim xCnt
Dim xIdx
Dim xIdy
DIm xVal

	afGetSyukeiItem = True
	
	'勤怠集計表詳細ﾊﾟﾀｰﾝからデータ取得
	xSql = ""
	xSql = xSql & " SELECT M_勤怠集計表ﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD, M_勤怠集計表ﾊﾟﾀｰﾝ詳細.項目CD"
	xSql = xSql & " FROM M_勤怠集計表ﾊﾟﾀｰﾝ"
	xSql = xSql & " LEFT JOIN M_勤怠集計表ﾊﾟﾀｰﾝ詳細 ON M_勤怠集計表ﾊﾟﾀｰﾝ.企業CD = M_勤怠集計表ﾊﾟﾀｰﾝ詳細.企業CD"
	xSql = xSql & " AND M_勤怠集計表ﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = M_勤怠集計表ﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝCD"
	xSql = xSql & " WHERE M_勤怠集計表ﾊﾟﾀｰﾝ.企業CD =" & Session("Wk_ComCd")
	
	Select Case cfMkArraySearchData(xSql, apIntSyukeiItemCnt, xData, False)
	Case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afGetSyukeiItem(pattern.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrorCd = 99
		Exit Function
	End Select
	
	Redim apStrSyukeiItem(1,0)
	xVal = apStrSyukeiItem(0,0)
	xIdy = 0
	For xIdx = 0 To apIntSyukeiItemCnt-1
		If xIdx = 0 Or Clng(xVal) <> Clng(xData(0,xIdx)) Then
			If xIdx <> 0 Then
				xIdy = xIdy + 1
				Redim Preserve apStrSyukeiItem(1,xIdy)
			End If 
			apStrSyukeiItem(0,xIdy) = xData(0,xIdx)
			apStrSyukeiItem(1,xIdy) = xData(1,xIdx)
			xVal = apStrSyukeiItem(0,xIdy)
		Else
			If IsEmpty(apStrSyukeiItem(1,xIdy)) Then
				apStrSyukeiItem(1,xIdy) = xData(1,xIdx)
			Else
				apStrSyukeiItem(1,xIdy) = apStrSyukeiItem(1,xIdy) & ":" & xData(1,xIdx)
			End If
		End If
	Next
	
	afGetSyukeiItem = True

End Function

Function afGetSyukeiSetItem()
'************************************************************************
'*  ファイル名　  : Function afGetSyukeiSetItem
'*  機能概要　　　: M_勤怠集計表設定項目取得
'*  戻り値　　　　: True:取得成功 / False:取得失敗
'*  備考　　　　　:
'*  更新履歴　　　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
Dim xSql

	afGetSyukeiSetItem = True
	
	'勤怠集計表設定項目からデータ取得
	xSql = ""
	xSql = xSql & " SELECT 項目CD, 項目名"
	xSql = xSql & " FROM  M_勤怠集計表設定項目"
	
	Select Case cfMkArraySearchData(xSql, apIntSyukeiSetItemCnt, apStrSyukeiSetItem, False)
	Case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afGetSyukeiSetItem(pattern.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrorCd = 99
		Exit Function
	End Select
	
	afGetSyukeiSetItem = True

End Function

Function afInsertSyukeiPattern()
'************************************************************************
'*  ファイル名　  : Function afInsertSyukeiPattern
'*  機能概要　　　: M_勤怠集計表ﾊﾟﾀｰﾝへ登録
'*  戻り値　　　　: True:取得成功 / False:取得失敗
'*  備考　　　　　:
'*  更新履歴　　　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt

	afInsertSyukeiPattern = False

	objConn.BeginTrans
	
	xSql = ""
	xSql = xSql & " INSERT INTO [M_勤怠集計表ﾊﾟﾀｰﾝ]"
	xSql = xSql & " ([企業CD]"
	xSql = xSql & ", [ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ", [ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & ", [ﾕｰｻﾞID]"
	xSql = xSql & ", [更新日付])"
	xSql = xSql & " SELECT "
	xSql = xSql & Session("Wk_ComCd")
	xSql = xSql & ", CASE WHEN MAX([ﾊﾟﾀｰﾝCD]) IS NULL THEN 1 ELSE MAX([ﾊﾟﾀｰﾝCD])+1 END"
	xSql = xSql & ", '" & Request("hidPatternName") & "'"
	xSql = xSql & ", '" & Session("LOGONID") & "'"
	xSql = xSql & ", '" & apstrDateTime & "'"
	xSql = xSql & " FROM [M_勤怠集計表ﾊﾟﾀｰﾝ]"
	xSql = xSql & " WHERE [企業CD] =" & Session("Wk_ComCd")
	
	objConn.execute xSql,xCnt
	
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsertSyukeiPattern(pattern.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	End If
	'L_ﾛｸﾞ
	Call csInsLog(1, xSql, xCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afInsertSyukeiPattern = True
	
End Function

Function afInsertSyukeiItem()
'************************************************************************
'*  ファイル名　  : Function afInsertSyukeiItem
'*  機能概要　　　: M_勤怠集計表ﾊﾟﾀｰﾝ詳細へ登録
'*  戻り値　　　　: True:取得成功 / False:取得失敗
'*  備考　　　　　:
'*  更新履歴　　　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx
	Dim xMax

	afInsertSyukeiItem = False
	
	'ﾊﾟﾀｰﾝCDの最大値を取得
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " MAX([ﾊﾟﾀｰﾝCD])"
	xSql = xSql & " FROM [M_勤怠集計表ﾊﾟﾀｰﾝ詳細]"
	xSql = xSql & " WHERE [企業CD] =" & Session("Wk_ComCd")
	
	Select Case cfGetSearchData(xSql, xMax, False)
	Case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afGetSyukeiSetItem(pattern.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrorCd = 99
		Exit Function
	End Select
	
	If isNull(xMax) Then
		xMax = 1
	Else
		xMax = Clng(xMax) + 1
	End If
	
	For xIdx = 1 To 3
		xSql = ""
		xSql = xSql & " INSERT INTO [M_勤怠集計表ﾊﾟﾀｰﾝ詳細]"
		xSql = xSql & " ([企業CD] "
		xSql = xSql & ", [ﾊﾟﾀｰﾝCD] "
		xSql = xSql & ", [表示順] "
		xSql = xSql & ", [項目CD] "
		xSql = xSql & ", [ﾕｰｻﾞID] "
		xSql = xSql & ", [更新日付])"
		xSql = xSql & " VALUES ("
		xSql = xSql & Session("Wk_ComCd")
		xSql = xSql & "," & xMax
		xSql = xSql & "," & xIdx
		xSql = xSql & "," & Request("hidItem" & xIdx & "")
		xSql = xSql & ", '" & Session("LOGONID") & "'"
		xSql = xSql & ", '" & apstrDateTime & "')"
	
		objConn.execute xSql,xCnt
	
		'エラー
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afInsertSyukeiItem(pattern.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		End If
		'L_ﾛｸﾞ
		Call csInsLog(1, xSql, xCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	Next
	
	objConn.CommitTrans
	
	afInsertSyukeiItem = True
	
End Function

Function afUpdateSyukeiPattern()
'************************************************************************
'*  ファイル名　  : Function afUpdateSyukeiPattern
'*  機能概要　　　: M_勤怠集計表ﾊﾟﾀｰﾝの更新
'*  戻り値　　　　: True:取得成功 / False:取得失敗
'*  備考　　　　　:
'*  更新履歴　　　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt

	afUpdateSyukeiPattern = False

	objConn.BeginTrans

	xSql = ""
	xSql = xSql & " UPDATE [M_勤怠集計表ﾊﾟﾀｰﾝ] SET"
	xSql = xSql & " [ﾊﾟﾀｰﾝ名称] = '" & Request("hidPatternName") & "'"
	xSql = xSql & ", [ﾕｰｻﾞID]  = '" & Session("LOGONID") & "'"
	xSql = xSql & ", [更新日付] = '" & apstrDateTime & "'"
	xSql = xSql & " WHERE [企業CD]= " & Session("Wk_ComCd")
	xSql = xSql & " AND [ﾊﾟﾀｰﾝCD]= " & Request("hidPatternCd")
	
	objConn.execute xSql,xCnt
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afUpdateSyukeiPattern(pattern.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	End If
	
	'L_ﾛｸﾞ
	Call csInsLog(1, xSql, xCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
		
	afUpdateSyukeiPattern = True
	
End Function

Function afUpdateSyukeiItem()
'************************************************************************
'*  ファイル名　  : Function afUpdateSyukeiItem
'*  機能概要　　　: M_勤怠集計表ﾊﾟﾀｰﾝ詳細の更新
'*  戻り値　　　　: True:取得成功 / False:取得失敗
'*  備考　　　　　:
'*  更新履歴　　　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx

	afUpdateSyukeiItem = False

	For xIdx = 1 To 3
		xSql = ""
		xSql = xSql & " UPDATE [M_勤怠集計表ﾊﾟﾀｰﾝ詳細] SET"
		xSql = xSql & " [項目CD] = " & Request("hidItem" & xIdx & "") 
		xSql = xSql & ", [ﾕｰｻﾞID]  = '" & Session("LOGONID") & "'"
		xSql = xSql & ", [更新日付] = '" & apstrDateTime & "'"
		xSql = xSql & " WHERE [企業CD]= " & Session("Wk_ComCd")
		xSql = xSql & " AND [ﾊﾟﾀｰﾝCD]= " & Request("hidPatternCd")
		xSql = xSql & " AND [表示順]= " & xIdx
	
		objConn.execute xSql,xCnt
	
		'エラー
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afUpdateSyukeiItem(pattern.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		End If
		'L_ﾛｸﾞ
		Call csInsLog(1, xSql, xCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	Next
	
	objConn.CommitTrans
	
	afUpdateSyukeiItem = True
	
End Function

Function afDeleteSyukeiPattern()
'************************************************************************
'*  ファイル名　  : Function afDeleteSyukeiPattern
'*  機能概要　　　:M_勤怠集計表ﾊﾟﾀｰﾝの削除
'*  戻り値　　　　: True:取得成功 / False:取得失敗
'*  備考　　　　　:
'*  更新履歴　　　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt

	afDeleteSyukeiPattern = False

	objConn.BeginTrans
	
	xSql = ""
	xSql = "DELETE [M_勤怠集計表ﾊﾟﾀｰﾝ]"
	xSql = xSql & " WHERE [企業CD]= " & Session("Wk_ComCd")
	xSql = xSql & " AND [ﾊﾟﾀｰﾝCD]= " & Request("hidPatternCd")
	
	objConn.execute xSql,xCnt
	
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afDeleteSyukeiPattern(pattern.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	End If
	
	'L_ﾛｸﾞ
	Call csInsLog(1, xSql, xCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afDeleteSyukeiPattern = True
End Function

Function afDeleteSyukeiItem()
'************************************************************************
'*  ファイル名　  : Function afDeleteSyukeiItem
'*  機能概要　　　: M_勤怠集計表ﾊﾟﾀｰﾝ詳細の削除
'*  戻り値　　　　: True:取得成功 / False:取得失敗
'*  備考　　　　　:
'*  更新履歴　　　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt

	afDeleteSyukeiItem = False

	xSql = ""
	xSql = "DELETE [M_勤怠集計表ﾊﾟﾀｰﾝ詳細] "
	xSql = xSql & " WHERE [企業CD]= " & Session("Wk_ComCd")
	xSql = xSql & " AND [ﾊﾟﾀｰﾝCD]= " & Request("hidPatternCd")
	
	objConn.execute xSql,xCnt
	
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afDeleteSyukeiItem(pattern.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	End If
	
	'L_ﾛｸﾞ
	Call csInsLog(1, xSql, xCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	objConn.CommitTrans
	
	afDeleteSyukeiItem = True
End Function
%>