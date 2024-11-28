<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>

<%
'検索部変数
Dim apstrSystemDate	'システム日付[yyyy/mm/dd]
%>

<%
Function afMain_Kensaku()
'************************************************************************
'*  関数名　　　: Function afMain_Kensaku()
'*  機能概要　　: 検索部ﾃﾞｰﾀ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
Dim xLogonTenpoIdx

	afMain_Kensaku = False


	'基点日取得
	If Not afGetKitenbi() Then Exit Function

	'店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, False) Then
		apintErrCd = P_CON_ERR_M_TENPO_NONE
		Exit Function
	End If
	
	'企業リストの存在チェック
	If Not cfIsExsistKigyoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, False) Then
		apintErrCd = P_CON_ERR_M_TENPO_NONE
		Exit Function
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, False) Then
		apintErrCd = P_CON_ERR_M_TENPO_NONE
		Exit Function
	End If


	afMain_Kensaku = True

End Function
%>

<%
Function afGetKitenbi()
'************************************************************************
'*  関数名　　　: Function afGetKitenbi()
'*  機能概要　　: 初期表示用の月度開始日(閉店店舗用の基点日としても使用)取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()		'決算ﾃﾞｰﾀ
Dim xKessanbi	'決算日
Dim xGatsudoFlg	'月度フラグ
Dim xGatsudo
Dim xGatsudoStart
Dim xGatsudoEnd


	afGetKitenbi = False

	'決算日を抽出
	xSql = ""
	xSql = xSql & " SELECT 締日, 月度ﾌﾗｸﾞ "
	xSql = xSql & "   FROM M_小口現金基本 "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afGetKitenbi(kensaku.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_M_KOGUCHI_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select

	'決算日を求める
	xKessanbi   = Right("00" & xData(0,0) , 2)	'決算日
	xGatsudoFlg = xData(1,0)					'月度ﾌﾗｸﾞ
	apstrSystemDate = Left(cfSetDatetime(), 10)

	'月度を検索
	Call csGetGetudo(apstrSystemDate, xKessanbi, xGatsudoFlg, xGatsudo)
	'月度開始日検索
	Call csGetGetudoDate(xGatsudo, xKessanbi, xGatsudoFlg, xGatsudoStart, xGatsudoEnd)

	'基点日設定
	apstrKitenbi = xGatsudoStart


	afGetKitenbi = True

End function
%>

<%
Sub asMakeHtml_Kensaku()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_Kensaku()
'*  機能概要　　: 検索画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xKigyoTitle
Dim xKigyoCode
Dim xTenpoMulti
Dim xTenpoNoSel
Dim xTextNameStyle

	xKigyoTitle = ""
	xKigyoCode  = aplngLogonKigyoCd
	Select Case CStr(Session("PROCID"))
		Case P_CON_SEE , P_CON_SOR
		'ｼﾞｰ・ｻﾞｰ
			If Cstr(Session("PROCID")) = P_CON_SEE Then
				xKigyoTitle = "企業名(R)"
			Else
				xKigyoTitle = "企業名(E)"
			End If
		Case P_CON_SVR
		'SVR
			xKigyoCode = 0
	End Select

	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xTenpoMulti = "multiple"
		xTenpoNoSel = 1
		xTextNameStyle = "width:200px;"
	Else
		xTenpoMulti = ""
		xTenpoNoSel = 0
		xTextNameStyle = "width:80%;"
	End If
%>
<form action="default.asp" method="POST" name="frmKensaku" id="idFrmKensaku" onsubmit="return false;">

<table width="100%">

<tr><td>

<table align="left" class="tbl_radius tbl_border" style="width:100%;">

<colgroup>
<%	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
	<col width="80px">
	<col width="*">
	<col width="80px">
	<col width="*">
<%	Else%>
	<col width="80px">
	<col width="*">
<%	End If%>
</colgroup>

	<%'購入日%>
    <tr>
		<td class="cell_header" nowrap rowspan="3">購入日</td>
		<td class="cell_field"  colspan="3">
			<input type="radio" name="rdoKounyuDateKubun" id="idrdoKounyuDateKubun_0" onclick="afInnerHtml_Date();" value="0">
				<label for="idrdoKounyuDateKubun_0">単日指定</label>
			<input type="radio" name="rdoKounyuDateKubun" id="idrdoKounyuDateKubun_1" onclick="afInnerHtml_Date();" value="1" checked>
				<label for="idrdoKounyuDateKubun_1">範囲指定</label>
		</td>
	</tr>
    <tr>
		<td class="cell_field" colspan="3" id="spnDate_From"></td>
	</tr>
    <tr>
		<td class="cell_field nodisp" colspan="3" id="spnDate_To"></td>
	</tr>

<%	'企業名
	If CStr(xKigyoTitle) = "" Then'本部・店舗・SVR%>
			<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%= xKigyoCode %>">
<%	Else'ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ%>
	<tr>
		<td class='cell_header' nowrap><%=xKigyoTitle%></td>
		<td class='cell_field' colspan="3">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per"></select>
			<input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="">
			<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="1">
		</td>
	</tr>
<%	End If

	'店舗名
	If CStr(Session("wk_ComType")) <> CON_TENPO Then'店舗以外%>
	<tr>
		<td nowrap class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field" colspan="3">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" <%=xTenpoMulti%> size="5"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="<%=xTenpoNoSel%>">
		</td>
	</tr>
<%	ElseIf Cstr(xKigyoTitle) = "" Then'店舗ﾛｸﾞｲﾝ%>
		<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, True)%>">
<%	End If%>

	<%'購入先名%>
    <tr>
		<td class="cell_header" nowrap>購入先名</td>
		<td class="cell_field"  nowrap>
			＊ <input type="text" name="txtKounyuSaki" id="idtxtKounyuSaki" class="imeActive" style="<%=xTextNameStyle%>" maxlength="100"> ＊
		</td>
<%	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
	</tr>
	<tr>
<%	End If%>
	<%'伝票番号%>
		<td class="cell_header" nowrap>伝票番号</td>
		<td class="cell_field"  nowrap>
			<input type="text" name="txtDenpyoFr" id="idtxtDenpyoFrom" class="txtNum10" maxlength="8">
			&nbsp;～&nbsp;
			<input type="text" name="txtDenpyoTo" id="idtxtDenpyoTo" class="txtNum10" maxlength="8">
		</td>
	</tr>

	<%'確認%>
    <tr>
		<td class="cell_header" nowrap>確認</td>
		<td class="cell_field" colspan="3">
			<input type="radio" name="rdoKakunin" id="idrdoKakunin_9" value="9" checked >
				<label for="idrdoKakunin_9">全て</label>
			<input type="radio" name="rdoKakunin" id="idrdoKakunin_0" value="0">
				<label for="idrdoKakunin_0">未確認</label>
			<input type="radio" name="rdoKakunin" id="idrdoKakunin_1" value="1">
				<label for="idrdoKakunin_1">確認済</label>
		</td>
	</tr>

	<%'事業者情報%>
    <tr>
		<td class="cell_header" nowrap>事業者情報</td>
		<% If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
		<td class="cell_field" colspan="4">
			<input type="radio" name="rdoJigyosha" id="idrdoJigyosha_9" value="9" checked >
			<label for="idrdoJigyosha_9">全て</label>
			<input type="radio" name="rdoJigyosha" id="idrdoJigyosha_1" value="0">
			<label for="idrdoJigyosha_1">選択無し</label>
			<input type="radio" name="rdoJigyosha" id="idrdoJigyosha_2" value="1">
			<label for="idrdoJigyosha_2">登録番号あり</label>
			<input type="radio" name="rdoJigyosha" id="idrdoJigyosha_3" value="2">
			<label for="idrdoJigyosha_3">登録番号なし</label>
		</td>
		<% Else %>
		<td class="cell_field" colspan="4">
		    <table>
		        <tbody>
			        <tr>
				        <td>
			                <input type="radio" name="rdoJigyosha" id="idrdoJigyosha_9" value="9" checked >
			                <label for="idrdoJigyosha_9">全て</label>
		    	            <input type="radio" name="rdoJigyosha" id="idrdoJigyosha_1" value="0">
			                <label for="idrdoJigyosha_1">選択無し</label>
		                </td>
			        </tr>
				    <tr>
				        <td>
			                <input type="radio" name="rdoJigyosha" id="idrdoJigyosha_2" value="1">
		    	            <label for="idrdoJigyosha_2">登録番号あり</label>
		    	            <input type="radio" name="rdoJigyosha" id="idrdoJigyosha_3" value="2">
		    	            <label for="idrdoJigyosha_3">登録番号なし</label>
		                </td> 
			        </tr>
	    	    </tbody>
	    	</table>
		</td>
		<% End If %>
	</tr>

</table>

</td></tr>
<tr><td>

<table align="right">
	<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<tr>
		<td>
			<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="imgReset" class="img_button img_right" alt="入力リセット">
		</td>
	</tr>
</table>

</td></tr>
</table>

	<%'ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenbi%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
	<%'店舗検索レイヤー用hidden項目 %>
<%	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
	<input type="hidden" id="idSearch_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" value="50">
<%	End If%>
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensakuMeisai">

	<%'検索条件保持hidden項目%>
	<input type="hidden" id="idhidDateFrom">
	<input type="hidden" id="idhidDateTo">

	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>
</form>

<%
End Sub
%>
