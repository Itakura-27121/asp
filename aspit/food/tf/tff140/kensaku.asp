<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
%>

<%
'検索部変数
Dim apstrNowGatsudo		'システム日付の月度[yyyy/mm]
Dim apstrDefaultGatsudo	'初期表示の月度[yyyy/mm]
%>

<%
Function afMain_Kensaku()
'************************************************************************
'*  関数名　　　: Function afMain_Kensaku()
'*  機能概要　　: 検索部ﾃﾞｰﾀ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************

	afMain_Kensaku = False


	'小口現金マスタから月度を取得
	If Not afGetKoguchiMaster() Then Exit Function


	afMain_Kensaku = True

End Function
%>

<%
Function afGetKoguchiMaster()
'************************************************************************
'*  関数名　　　: Function afGetKoguchiMaster()
'*  機能概要　　: 初期表示用の月度取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()		'マスタデータ
Dim xSystemDate	'システム日付[yyyy/mm/dd]
Dim xGatsudo
Dim xGatsudoStart
Dim xGatsudoEnd


	afGetKoguchiMaster = False

	'決算日を抽出
	xSql = ""
	xSql = xSql & " SELECT 締日, 月度ﾌﾗｸﾞ "
	xSql = xSql & "   FROM M_小口現金基本 "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afGetKoguchiMaster(kensaku.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_M_KOGUCHI_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select

	'締日・月度ﾌﾗｸﾞをセット
	apstrShimebi     = Right("00" & xData(0,0) , 2)	'締日
	apstrGatsudoFlag = xData(1,0)					'月度ﾌﾗｸﾞ
	xSystemDate      = Left(cfSetDatetime(), 10)

	'月度を検索
	Call csGetGetudo(xSystemDate, apstrShimebi, apstrGatsudoFlag, xGatsudo)
	'本日の月度
	apstrNowGatsudo     = xGatsudo
	apstrDefaultGatsudo = xGatsudo
	'初期表示はシステム月度－１ヶ月
	apstrDefaultGatsudo = DateAdd("m", -1, apstrDefaultGatsudo)
	apstrDefaultGatsudo = DatePart("yyyy", apstrDefaultGatsudo) & "/" & Right("0" & DatePart("m", apstrDefaultGatsudo), 2)


	afGetKoguchiMaster = True

End function
%>

<%
Sub asMakeHtml_Kensaku()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_Kensaku()
'*  機能概要　　: 検索画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xYearStart
Dim xYearEnd

	xYearStart = CLng(Left(apstrNowGatsudo, 4)) - 2
	xYearEnd   = CLng(Left(apstrNowGatsudo, 4))
%>
<form action="default.asp" method="POST" name="frmKensaku" id="idFrmKensaku" onsubmit="return false;">

<table width="100%">

<tr><td>

<table align="left" class="tbl_radius tbl_border" style="width:100%;">

<colgroup>
	<col width="80px">
	<col width="*">
</colgroup>
	<%'締年月%>
    <tr>
		<td class="cell_header cell_left" nowrap>締年月</td>
		<td class="cell_field  cell_left" nowrap>
	<%	If Trim(CStr(Session("ComType"))) = CON_ASPIT Then%>
			<input type="text" name="Taisho_Year" id="idTaisho_Year" class="txtNum4" maxlength="4" value="<%= CLng(Left(apstrDefaultGatsudo, 4)) %>">年
	<%	Else%>
			<select name="Taisho_Year" id="idTaisho_Year" class="selNum4">
		<%	For xIdx = xYearStart To xYearEnd
				If xIdx = CLng(Left(apstrDefaultGatsudo, 4)) Then%>
				<option value="<%= xIdx %>" selected><%= xIdx %></option>
		<%		Else%>
				<option value="<%= xIdx %>"><%= xIdx %></option>
		<%		End If
			Next%>
			</select>年&nbsp;
	<%	End If%>
			<select name="Taisho_Month" id="idTaisho_Month" class="selNum2">
		<%	For xIdx = 1 To 12
				If xIdx = CLng(Right(apstrDefaultGatsudo, 2)) Then%>
				<option value="<%= Right("0" & xIdx, 2) %>" selected><%= xIdx %></option>
		<%		Else%>
				<option value="<%= Right("0" & xIdx, 2) %>"><%= xIdx %></option>
		<%		End If
			Next%>
			</select>月度
		</td>
	</tr>
	<%'処理区分%>
	<tr>
		<td class="cell_header cell_left" nowrap>処理区分</td>
		<td class="cell_field  cell_left" nowrap>
			<input type="radio" name="rdoShime" id="rdoShime_0" value="0" checked>
				<label for="rdoShime_0">締処理</label>
			&nbsp;&nbsp;&nbsp;&nbsp;
			<input type="radio" name="rdoShime" id="rdoShime_1" value="1">
				<label for="rdoShime_1">締解除処理</label>
		</td>
	</tr>
	<%'店舗CD%>
	<tr>
		<td class="cell_header cell_left" nowrap>店舗CD</td>
		<td class="cell_field  cell_left" nowrap>
			<input type="text" class="txtNum5" maxlength="4" name="txtTenpoCodeFrom" id="idtxtTenpoCodeFrom">
			～
			<input type="text" class="txtNum5" maxlength="4" name="txtTenpoCodeTo" id="idtxtTenpoCodeTo">
			&nbsp;&nbsp;
			<input type="radio" name="rdoTenpoCodeKubun" id="rdoTenpoCodeKubun_0" value="0" onclick="asClickTenpoRadio();" checked>
				<label for="rdoTenpoCodeKubun_0">値指定</label>
			<input type="radio" name="rdoTenpoCodeKubun" id="rdoTenpoCodeKubun_1" value="1" onclick="asClickTenpoRadio();">
				<label for="rdoTenpoCodeKubun_1">範囲指定</label>
		</td>
	</tr>
	<%'店舗名%>
	<tr>
		<td class="cell_header cell_left" nowrap>店舗名</td>
		<td class="cell_field  cell_left" nowrap>
			<input type="text" class="txt_100per" maxlength="30" style="ime-mode:active;" name="txtTenpoName" id="idtxtTenpoName">
		</td>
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
	<%'小口現金基本マスタの値%>
	<input type="hidden" id="idhidShimebi"     value="<%= apstrShimebi %>">		<%'締日%>
	<input type="hidden" id="idhidGatsudoFlag" value="<%= apstrGatsudoFlag %>">	<%'月度フラグ%>
	<%'検索項目の保持%>
	<input type="hidden" id="idhidKensakuGatsudo">
	<input type="hidden" id="idhidKensakuShimeKbn">
	<input type="hidden" id="idhidKensakuTenpoCdKbn">
	<input type="hidden" id="idhidKensakuTenpoCdFrom">
	<input type="hidden" id="idhidKensakuTenpoCdTo">
	<input type="hidden" id="idhidKensakuTenpoNm">
	<%'明細部の保持%>
	<input type="hidden" id="idhidSessionId">
	<input type="hidden" id="idhidSystemDate">
	<input type="hidden" id="idhidCheckTenpoCd">
	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>
</form>

<%
End Sub
%>
