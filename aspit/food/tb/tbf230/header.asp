<!-- header.asp -->
<%
'************************************************************************
'*	ファイル名　: header.asp
'*  機能概要　　: ヘッダー画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%
Function afGetData_Header()
'************************************************************************
'*  関数名　　: Function afGetData_Header()
'*  機能概要　: ヘッダー情報の取得処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetData_Header = False

	xSql = ""
	xSql = xSql & " SELECT M_企業.企業略称 "
	xSql = xSql & "      , M_店舗.店舗名称"
	xSql = xSql & "   FROM M_企業 "
	xSql = xSql & "  INNER JOIN M_店舗 "
	xSql = xSql & "     ON M_企業.企業CD = M_店舗.企業CD "
	xSql = xSql & "  WHERE M_企業.企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND M_店舗.店舗CD = " & aplngTenpoCd
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "asMakeHtml_Header(header.asp):" & err.Description & "【SQL】" & xSql, "Error", P_CON_PROCID)
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			aplngErrorCd = P_CON_ERR_TENPO_MASTER_NONE
			Exit Function
	End Select
	
	'企業名称・店舗名称
	apstrKigyoNm = xData(0, 0)
	apstrTenpoNm = xData(1, 0)

	afGetData_Header = True

End Function
%>

<%
Sub asMakeHtml_Header()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Header()
'*  機能概要　: ヘッダー部メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%'■タイトル部%>
<div id="divHeaderTitle">
	<div id="divHeaderTitleName">
		<div class="left HeaderTitleFont"><%= P_CON_TITLE %></div>
	</div>
	<div id="divHeaderKigyoTenpo">
		<div class="left HeaderKigyoTenpoPosition">企業名：<%= apstrKigyoNm %></div>
		<div class="left HeaderKigyoTenpoPosition">店舗名：<%= apstrTenpoNm %></div>
	</div>
	<div id="divHeaderButton">
<%	If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	<%	If apstrErrorMsg <> ""Then
			'二重ログインメッセージ%>
		<table id="tblDoubleLoginMsg" class="forMessage"><tr><td align="center" nowrap><%=apstrErrorMsg%></td></tr></table>
	<%	End If%>
		<img src="<%= G_CON_IMG_BTN_PORTAL_TOGGLE_UP %>" name="imgHeaderCommandSwitch" id="IDimgHeaderCommandSwitch"
		 class="img_button" alt="画面上部を隠す">
<%	Else%>
		<table>
		<tr>
			<td align="center">
	<%	If apstrErrorMsg <> ""Then
			'二重ログインメッセージ%>
				<table style="border-style: double;	border-color: red;" class="forMessage"><tr><td align="center" nowrap><%=apstrErrorMsg%></td></tr></table>
	<%	End If%>
			</td>
		</tr>
		<tr>
			<td align="right">
				<img src="<%= G_CON_IMG_BTN_PORTAL_TOGGLE_UP %>" name="imgHeaderCommandSwitch" id="IDimgHeaderCommandSwitch"
				 class="img_button" alt="画面上部を隠す">
			</td>
		</tr>
		</table>
<%	End If%>
	</div>
</div>

<%'■各ボタン部%>
<div id="divHeaderCommand" class="divImageBox positionClear">
	<%'■左側%>
<%	If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
	'PC以外%>
	<img src="<%= G_CON_IMG_CMD_CONFIG_GPSALLOW %>" class="left img_button" alt="許可範囲設定" onclick="asOpenSetGPSWindow();">
<%	End If%>

	<%'■右側%>
	<img src="<%= G_CON_IMG_CMD_END %>"    id="imgEnd"    class="right img_button" alt="終了">
	<img src="<%= G_CON_IMG_CMD_LOGOFF %>" id="imgLogoff" class="right img_button" alt="ログオフ">
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call asCommonCommandButton(P_CON_TITLE,3,SYS_PORTAL_ID_KINTAI)%>
	<img src="<%= G_CON_IMG_CMD_REDISPLAY %>" id="imgDisplayReload" class="right img_button" alt="画面再表示">

	<%'■画面再表示用フォーム%>
	<form name="frmReload" method="post" action="default.asp" onsubmit="return false;"></form>

	<%'■ログオフ・終了用フォーム%>
	<form name="frmLogoff" method="post" action="logoff.asp" onsubmit="return false;">
		<input type="hidden" name="hidPhase">		<%'フェーズ%>
		<input type="hidden" name="hidKigyoCode">	<%'企業CD%>
		<input type="hidden" name="hidTenpoCode">	<%'店舗CD%>
		<input type="hidden" name="hidCookieId">	<%'認証ID%>
	</form>

</div>
<%
End Sub
%>
