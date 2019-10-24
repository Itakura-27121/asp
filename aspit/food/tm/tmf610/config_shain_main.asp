<!-- config_shain_main -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: config_shain_main.asp
'*	機能概要		: 従業員マスタ画面表示
'*	備考			:
'*	更新履歴		: Rev 11.5.13  新規作成 by 吉村
'*					: Rev 11.9.6   検索条件保持対応、管理区分2,3追加対応 by 池松
'*					: Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*					: Rev 12.4.11  No.303 新勤怠管理(2次フェーズ) by 神田
'*					: Rev 12.9.04  更新後表示内容追加対応 by 佐藤
'*					: Rev 12.6.30  従業員区分、給与区分変更時警告メッセージ表示 by 田坂
'*					: Rev 14.9.11   その他タブ・研修情報枠の追加 by 藤本
'*					: Rev YY.M.DD   勤怠ｼﾌﾄ3次対応 by 藤本
'*	　　　　		: Rev 15.6.8   応援交通費対応 by 田中
'*	　　　　		: Rev 15.8.12  従業員別応援先店舗マスタ登録にてエラーとなる不具合対応 by 高木
'*                  : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*				    : Rev 15.11.13 No15-053 エラー検知対応 by 力久
'*                  : Rev 17.10.20 【保守対応】ジーログイン時に所属店舗が正しく初期選択されない不具合対応（help-1572） by 末永
'************************************************************************
Dim xShainKbnNm	'社員区分名称

Dim xTenpoName
Dim xTenpoName_N
Dim xIdx_ShiftPattern
'セレクトボックスの初期値設定用変数
Dim xShukkinKbnTbl	'出勤区分0～7
Dim xShukkinFromTbl	'出勤時間開始0～7
Dim xShukkinToTbl	'出勤時間終了0～7
Dim xBaseFromTbl	'基本開始時間0～7
Dim xBaseToTbl		'基本終了時間0～7
Dim xBaseKinmuTbl	'基本勤務時間0～7
Dim xRestFromTbl	'休憩開始時間0～7
Dim xRestFromTbl_2	'休憩開始時間2_0～1_7
Dim xRestFromTbl_3	'休憩開始時間3_0～2_7
Dim xRestToTbl		'休憩終了時間0～7
Dim xRestToTbl_2	'休憩終了時間2_0～1_7
Dim xRestToTbl_3	'休憩終了時間3_0～2_7
Dim apstrProcId

Const P_CON_YEN          = "円"
Const P_CON_KOTSUHIFUTAN = "交通費負担："

'従業員別応援先店舗の変数
Dim xAllOuenTenpoChecked
Dim xOuenTenpoChecked
Dim xOuenKotsuhi
Dim xKotsuhiSiharaimoto
Dim xKotsuhiSiharaimotoInit
Dim xFcOwnerIndex

    'ID取得
	 apstrProcId = Cstr(Session("PROCID"))

	xFcOwnerIndex = 0
	If afIsTMF611() Then
		xFcOwnerIndex = 1
	End If

	Select Case CLng(apDataTbl(P_CON_COL_SHAINKBN, 0))
	Case 0
		xShainKbnNm = "社員"
	Case 1
		xShainKbnNm = "パート"
	Case 2
		xShainKbnNm = "アルバイト"
	End Select
	xShukkinKbnTbl	= Array(apDataTbl(P_CON_COL_SHUKKINKBN_SUN, 0), _
							apDataTbl(P_CON_COL_SHUKKINKBN_MON, 0), _
							apDataTbl(P_CON_COL_SHUKKINKBN_TUE, 0), _
							apDataTbl(P_CON_COL_SHUKKINKBN_WED, 0), _
							apDataTbl(P_CON_COL_SHUKKINKBN_THU, 0), _
							apDataTbl(P_CON_COL_SHUKKINKBN_FRI, 0), _
							apDataTbl(P_CON_COL_SHUKKINKBN_SAT, 0), _
							apDataTbl(P_CON_COL_SHUKKINKBN_SYU, 0))
	xShukkinFromTbl = Array(apDataTbl(P_CON_COL_SHUKKIN_F_SUN, 0), _
							apDataTbl(P_CON_COL_SHUKKIN_F_MON, 0), _
							apDataTbl(P_CON_COL_SHUKKIN_F_TUE, 0), _
							apDataTbl(P_CON_COL_SHUKKIN_F_WED, 0), _
							apDataTbl(P_CON_COL_SHUKKIN_F_THU, 0), _
							apDataTbl(P_CON_COL_SHUKKIN_F_FRI, 0), _
							apDataTbl(P_CON_COL_SHUKKIN_F_SAT, 0), _
							apDataTbl(P_CON_COL_SHUKKIN_F_SYU, 0))
	xShukkinToTbl	= Array(apDataTbl(P_CON_COL_SHUKKIN_T_SUN, 0), _
							apDataTbl(P_CON_COL_SHUKKIN_T_MON, 0), _
							apDataTbl(P_CON_COL_SHUKKIN_T_TUE, 0), _
							apDataTbl(P_CON_COL_SHUKKIN_T_WED, 0), _
							apDataTbl(P_CON_COL_SHUKKIN_T_THU, 0), _
							apDataTbl(P_CON_COL_SHUKKIN_T_FRI, 0), _
							apDataTbl(P_CON_COL_SHUKKIN_T_SAT, 0), _
							apDataTbl(P_CON_COL_SHUKKIN_T_SYU, 0))
	xBaseFromTbl	= Array(apDataTbl(P_CON_COL_BASE_F_SUN, 0), _
							apDataTbl(P_CON_COL_BASE_F_MON, 0), _
							apDataTbl(P_CON_COL_BASE_F_TUE, 0), _
							apDataTbl(P_CON_COL_BASE_F_WED, 0), _
							apDataTbl(P_CON_COL_BASE_F_THU, 0), _
							apDataTbl(P_CON_COL_BASE_F_FRI, 0), _
							apDataTbl(P_CON_COL_BASE_F_SAT, 0), _
							apDataTbl(P_CON_COL_BASE_F_SYU, 0))
	xBaseToTbl		= Array(apDataTbl(P_CON_COL_BASE_T_SUN, 0), _
							apDataTbl(P_CON_COL_BASE_T_MON, 0), _
							apDataTbl(P_CON_COL_BASE_T_TUE, 0), _
							apDataTbl(P_CON_COL_BASE_T_WED, 0), _
							apDataTbl(P_CON_COL_BASE_T_THU, 0), _
							apDataTbl(P_CON_COL_BASE_T_FRI, 0), _
							apDataTbl(P_CON_COL_BASE_T_SAT, 0), _
							apDataTbl(P_CON_COL_BASE_T_SYU, 0))
	xBaseKinmuTbl	= Array(apDataTbl(P_CON_COL_BASEKINMU_SUN, 0), _
							apDataTbl(P_CON_COL_BASEKINMU_MON, 0), _
							apDataTbl(P_CON_COL_BASEKINMU_TUE, 0), _
							apDataTbl(P_CON_COL_BASEKINMU_WED, 0), _
							apDataTbl(P_CON_COL_BASEKINMU_THU, 0), _
							apDataTbl(P_CON_COL_BASEKINMU_FRI, 0), _
							apDataTbl(P_CON_COL_BASEKINMU_SAT, 0), _
							apDataTbl(P_CON_COL_BASEKINMU_SYU, 0))
	xRestFromTbl	= Array(apDataTbl(P_CON_COL_REST_F_SUN, 0), _
							apDataTbl(P_CON_COL_REST_F_MON, 0), _
							apDataTbl(P_CON_COL_REST_F_TUE, 0), _
							apDataTbl(P_CON_COL_REST_F_WED, 0), _
							apDataTbl(P_CON_COL_REST_F_THU, 0), _
							apDataTbl(P_CON_COL_REST_F_FRI, 0), _
							apDataTbl(P_CON_COL_REST_F_SAT, 0), _
							apDataTbl(P_CON_COL_REST_F_SYU, 0))
	xRestFromTbl_2	= Array(apDataTbl(P_CON_COL_REST_F_SUN_2, 0), _
							apDataTbl(P_CON_COL_REST_F_MON_2, 0), _
							apDataTbl(P_CON_COL_REST_F_TUE_2, 0), _
							apDataTbl(P_CON_COL_REST_F_WED_2, 0), _
							apDataTbl(P_CON_COL_REST_F_THU_2, 0), _
							apDataTbl(P_CON_COL_REST_F_FRI_2, 0), _
							apDataTbl(P_CON_COL_REST_F_SAT_2, 0), _
							apDataTbl(P_CON_COL_REST_F_SYU_2, 0))
	xRestFromTbl_3	= Array(apDataTbl(P_CON_COL_REST_F_SUN_3, 0), _
							apDataTbl(P_CON_COL_REST_F_MON_3, 0), _
							apDataTbl(P_CON_COL_REST_F_TUE_3, 0), _
							apDataTbl(P_CON_COL_REST_F_WED_3, 0), _
							apDataTbl(P_CON_COL_REST_F_THU_3, 0), _
							apDataTbl(P_CON_COL_REST_F_FRI_3, 0), _
							apDataTbl(P_CON_COL_REST_F_SAT_3, 0), _
							apDataTbl(P_CON_COL_REST_F_SYU_3, 0))
	xRestToTbl		= Array(apDataTbl(P_CON_COL_REST_T_SUN, 0), _
							apDataTbl(P_CON_COL_REST_T_MON, 0), _
							apDataTbl(P_CON_COL_REST_T_TUE, 0), _
							apDataTbl(P_CON_COL_REST_T_WED, 0), _
							apDataTbl(P_CON_COL_REST_T_THU, 0), _
							apDataTbl(P_CON_COL_REST_T_FRI, 0), _
							apDataTbl(P_CON_COL_REST_T_SAT, 0), _
							apDataTbl(P_CON_COL_REST_T_SYU, 0))
	xRestToTbl_2	= Array(apDataTbl(P_CON_COL_REST_T_SUN_2, 0), _
							apDataTbl(P_CON_COL_REST_T_MON_2, 0), _
							apDataTbl(P_CON_COL_REST_T_TUE_2, 0), _
							apDataTbl(P_CON_COL_REST_T_WED_2, 0), _
							apDataTbl(P_CON_COL_REST_T_THU_2, 0), _
							apDataTbl(P_CON_COL_REST_T_FRI_2, 0), _
							apDataTbl(P_CON_COL_REST_T_SAT_2, 0), _
							apDataTbl(P_CON_COL_REST_T_SYU_2, 0))
	xRestToTbl_3	= Array(apDataTbl(P_CON_COL_REST_T_SUN_3, 0), _
							apDataTbl(P_CON_COL_REST_T_MON_3, 0), _
							apDataTbl(P_CON_COL_REST_T_TUE_3, 0), _
							apDataTbl(P_CON_COL_REST_T_WED_3, 0), _
							apDataTbl(P_CON_COL_REST_T_THU_3, 0), _
							apDataTbl(P_CON_COL_REST_T_FRI_3, 0), _
							apDataTbl(P_CON_COL_REST_T_SAT_3, 0), _
							apDataTbl(P_CON_COL_REST_T_SYU_3, 0))
%>
<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
	<div id="divButtonBlock" style="width: 900px; margin-top:10px; margin-bottom:10px;">
		<span style="color: red; font-weight: bold; float: left;"><% = agstrMessage %></span>
		<!-- 更新後表示内容 -->
		<table width="900px">
		<tr>
			<td class="cell_right">
				<input type="radio" id="rdoKoshinDisp_0" name="rdoKoshinDisp" value="0" />
				<label for="rdoKoshinDisp_0">更新後従業員検索結果へ</label>
				
				<input type="radio" id="rdoKoshinDisp_1" name="rdoKoshinDisp" value="1" />
				<label for="rdoKoshinDisp_1">更新後従業員検索条件へ</label>
				
				<input type="radio" id="rdoKoshinDisp_2" name="rdoKoshinDisp" value="2" checked />
				<label for="rdoKoshinDisp_2">更新後従業員検索を表示しない</label>
			</td>
		</tr>
		</table>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_right img_button" />
		<img src="<% = P_CON_IMG_BTN_SEARCH_LAST_NUM %>" id="imgLastNumber" alt="最終番号検索" class="img_right img_button" />
	</div>
	<div id="divTab">
		<table width="150px" id="tabMain" class="tbl_TabHead">
		<tr>
			<td class="cell_tab cell_tab_on cell_center cell_tab" id="cellMain" nowrap>基本情報</td>
		</tr>
		</table>
		<table width="150px" id="tabEtc" class="tbl_TabHead">
		<tr>
			<td class="cell_tab cell_tab_off cell_center cell_tab" id="cellEtc" nowrap>その他情報</td>
		</tr>
		</table>
		<table width="150px" id="tabWork" class="tbl_TabHead">
		<tr>
			<td class="cell_tab cell_tab_off cell_center cell_tab" id="cellWork" nowrap>勤務設定</td>
		</tr>
		</table>
		<table width="150px" id="tabOuen" class="tbl_TabHead">
		<tr>
			<td class="cell_tab cell_tab_off cell_center cell_tab" id="cellOuen" nowrap>応援可能先店舗</td>
		</tr>
		</table>
		<table width="900px" style="clear:both;">
		<tr>
			<td style="height: 5px; background-color: #ff3333; font-size: 1pt;">&nbsp</td>
		</tr>
		</table>
	</div>
	<%'基本情報タブ--------------------------------------------------------------------------------------------------%>
	<table id="tblMain" width="900px" class="tbl_radius tbl_shadow tbl_border tbl_Tab">
	<%	If afIsTMF611() Then %>
	<tr>
		<td class="cell_header cell_center" nowrap>企業名</td>
		<td class="cell_field" colspan="3" nowrap>
			<%	If agstrPhase = P_CON_PHASE_SELECT Then %>
				<% = apKigyoTbl(1,0) %>
				<input type="hidden" id="hidDefaultTenpo" value="<% = apDataTbl(P_CON_COL_TENPO, 0) %>" />
				<input type="hidden" id="hidDefaultBusyo" value="<% = apDataTbl(P_CON_COL_BUSYO, 0) %>" />
				<input type="hidden" id="hidDefaultTenpo_N" value="<% = apDataTbl(P_CON_COL_TENPO_N, 0) %>" />
				<input type="hidden" id="hidDefaultBusyo_N" value="<% = apDataTbl(P_CON_COL_BUSYO_N, 0) %>" />
				<input type="hidden" id="hidDefaultKanriKubun"  value="<% = apDataTbl(P_CON_COL_KANRIKUBUN, 0) %>" />
				<input type="hidden" id="hidDefaultKanriKubun2" value="<% = apDataTbl(P_CON_COL_KANRIKUBUN2, 0) %>" />
				<input type="hidden" id="hidDefaultKanriKubun3" value="<% = apDataTbl(P_CON_COL_KANRIKUBUN3, 0) %>" />
				<select id="selKigyo" name="selKigyo" class="sel_100per" style="display:none;" >
					<%	Call csMakeList(apKigyoTbl, 0, 1, apDataTbl(P_CON_COL_KIGYOCD, 0), False, apKigyoCnt) %>
				</select>
			<%	Else %>
				<select id="selKigyo" name="selKigyo" class="sel_100per" onchange="frmMain.hidKigyoCd.value = this.value;asjChangeKigyoCd(1);">
					<%	Call csMakeList(apKigyoTbl, 0, 1, apDataTbl(P_CON_COL_KIGYOCD, 0), False, apKigyoCnt) %>
				</select>
				<% If Request("hidPhase") = P_CON_PHASE_COPY Then %>
					<input type="hidden" id="hidDefaultTenpo" value="<% = apDataTbl(P_CON_COL_TENPO, 0) %>" />
					<input type="hidden" id="hidDefaultBusyo" value="<% = apDataTbl(P_CON_COL_BUSYO, 0) %>" />
					<input type="hidden" id="hidDefaultTenpo_N" value="<% = apDataTbl(P_CON_COL_TENPO_N, 0) %>" />
					<input type="hidden" id="hidDefaultBusyo_N" value="<% = apDataTbl(P_CON_COL_BUSYO_N, 0) %>" />
					<input type="hidden" id="hidDefaultKanriKubun"  value="<% = apDataTbl(P_CON_COL_KANRIKUBUN, 0) %>" />
					<input type="hidden" id="hidDefaultKanriKubun2" value="<% = apDataTbl(P_CON_COL_KANRIKUBUN2, 0) %>" />
					<input type="hidden" id="hidDefaultKanriKubun3" value="<% = apDataTbl(P_CON_COL_KANRIKUBUN3, 0) %>" />
				<% End If %>
			<%	End If %>
		</td>
	</tr>
	<%	End If %>
	<tr>
		<td width="120px" class="cell_header cell_center" nowrap>従業員コード</td>
		<td width="270px" class="cell_field clearfix" nowrap>
			<input type="hidden" id="hidKigyoCd" name="hidKigyoCd" value="<% = apDataTbl(P_CON_COL_KIGYOCD, 0) %>" />
			<%	If agstrPhase = P_CON_PHASE_SELECT Then %>
			<% = apDataTbl(P_CON_COL_SHAINCD, 0) %>
			<%	Else %>
			<input type="text" id="txtShainCd" name="txtShainCd" class="txtNum8 left" maxlength="8" value="<% = apDataTbl(P_CON_COL_SHAINCD, 0) %>"
			 onblur="frmMain.hidShainCd.value = this.value;$('#lblShainCd').html(this.value);$('#lblShainCd_Ouen').html(this.value);$('#lblShainCd_Etc').html(this.value);" />
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>" class="right" />
			<%	End If %>
			<input type="hidden" id="hidShainCd" name="hidShainCd" value="<% = apDataTbl(P_CON_COL_SHAINCD, 0) %>">
		</td>
		<td width="100px" class="cell_header cell_center" nowrap>従業員区分<img src="<% = G_CON_IMG_ICON_CONSTRUCTION %>" alt="従業員区分、給与区分を運用途中で変更するとデータの不整合が発生する場合があります。"/></td>
		<td class="cell_field" nowrap>
			<select id="selShainKbn" name="selShainKbn" class="sel_100per"
			 onblur="$('#lblShainKbn').html($('#selShainKbn option:selected').text());$('#lblShainKbn_Ouen').html($('#selShainKbn option:selected').text());$('#lblShainKbn_Etc').html($('#selShainKbn option:selected').text());">
				<%
					If apintTenpoKbn = 1 Then
						Call csMakeList(apShainKbnTbl, 0, 1, apDataTbl(P_CON_COL_SHAINKBN, 0), False, 3)
					Else
						Call csMakeList(apShainKbnTbl, 0, 1, apDataTbl(P_CON_COL_SHAINKBN, 0), False, 2)
					End If
				%>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>氏名</td>
		<td class="cell_field clearfix" nowrap>
			<input type="text" id="hidShainNm" name="hidShainNm" class="left" style="width: 180px" maxlength="20"
			 value="<% = apDataTbl(P_CON_COL_SYAINNM, 0) %>" onblur="$('#lblShainNm').html(this.value);$('#lblShainNm_Ouen').html(this.value);$('#lblShainNm_Etc').html(this.value);" />
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>" class="right" />
		</td>
		<td class="cell_header cell_center" nowrap>ｶﾅ氏名</td>
		<td class="cell_field clearfix" nowrap>
			<input type="text" id="hidKana" name="hidKana" class="left" style="width: 180px" maxlength="20" value="<% = apDataTbl(P_CON_COL_KANA, 0) %>" />
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>" class="right" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" rowspan=3 nowrap>管理区分</td>
		<td class="cell_field" colspan="3" nowrap>
			<select id="selKanriKubun" name="selKanriKubun"  class="sel_100per">
			<%
				xKanriKbnSelected = apDataTbl(P_CON_COL_KANRIKUBUN, 0)
				If (IsNull(xKanriKbnSelected) Or IsEmpty(xKanriKbnSelected) Or xKanriKbnSelected = "0") Then
					xKanriKbnSelected = "NOSELECT"
				End If
				If IsArray(apKanriKbnNm) Then
					Call csMakeList(apKanriKbnNm, 0, 1, xKanriKbnSelected, True, (UBound(apKanriKbnNm, 2) - LBound(apKanriKbnNm, 2) + 1))
				Else
					Response.Write "<option value=""NOSELECT"" selected>選択なし</option>"
				End If
			%>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_field" colspan="3" nowrap>
			<select id="selKanriKubun2" name="selKanriKubun2" class="sel_100per">
			<%
				xKanriKbnSelected = apDataTbl(P_CON_COL_KANRIKUBUN2, 0)
				If (IsNull(xKanriKbnSelected) Or IsEmpty(xKanriKbnSelected) Or xKanriKbnSelected = "0") Then
					xKanriKbnSelected = "NOSELECT"
				End If
				If IsArray(apKanriKbnNm) Then
					Call csMakeList(apKanriKbnNm, 0, 1, xKanriKbnSelected, True, (UBound(apKanriKbnNm, 2) - LBound(apKanriKbnNm, 2) + 1))
				Else
					Response.Write "<option value=""NOSELECT"" selected>選択なし</option>"
				End If
			%>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_field" colspan="3" nowrap>
			<select id="selKanriKubun3" name="selKanriKubun3" class="sel_100per">
			<%
				xKanriKbnSelected = apDataTbl(P_CON_COL_KANRIKUBUN3, 0)
				If (IsNull(xKanriKbnSelected) Or IsEmpty(xKanriKbnSelected) Or xKanriKbnSelected = "0") Then
					xKanriKbnSelected = "NOSELECT"
				End If
				If IsArray(apKanriKbnNm) Then
					Call csMakeList(apKanriKbnNm, 0, 1, xKanriKbnSelected, True, (UBound(apKanriKbnNm, 2) - LBound(apKanriKbnNm, 2) + 1))
				Else
					Response.Write "<option value=""NOSELECT"" selected>選択なし</option>"
				End If
			%>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>応援可否</td>
		<td class="cell_field" nowrap>
			<select id="selOuen" name="selOuen" class="sel_100per">
				<%	Call csMakeList(apOuenKbnTbl, 0, 1, apDataTbl(P_CON_COL_OUEN, 0), False, 2) %>
			</select>
		</td>
		<td class="cell_header cell_center" nowrap>性別</td>
		<td class="cell_field" nowrap>
			<select id="selSeibetsu" name="selSeibetsu" class="sel_100per">
				<%	Call csMakeList(apSeibetsuTbl, 0, 1, apDataTbl(P_CON_COL_SEIBETSU, 0), False, 2) %>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>出勤管理区分</td>
		<td class="cell_field" nowrap>
			<select id="selShuttaikin" name="selShuttaikin" class="sel_100per" onChange="asSyukkinKbnChange();">
				<%	Call csMakeList(apShuttaikinKbnTbl, 0, 1, apDataTbl(P_CON_COL_SHUTTAIKIN, 0), False, 2) %>
			</select>
		</td>
		<td class="cell_header cell_center" nowrap>既婚情報</td>
		<td class="cell_field" nowrap>
			<select id="selKikon" name="selKikon" class="sel_100per">
				<%	Call csMakeList(apKikonKbnTbl, 0, 1, apDataTbl(P_CON_COL_KIKON, 0), False, 2) %>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>ｼﾌﾄ用ﾗﾝｸ</td>
		<td class="cell_field" nowrap>
			<select id="selShift" name="selShift" class="sel_100per">
				<%	Call csMakeList(apShiftRankTbl, 0, 1, apDataTbl(P_CON_COL_SHIFT, 0), False, 3) %>
			</select>
		</td>
		<td class="cell_header cell_center" nowrap>控除</td>
		<td class="cell_field" nowrap>
			<select id="selKoujo" name="selKoujo" class="sel_100per">
				<%	Call csMakeList(apKoujoKbnTbl, 0, 1, apDataTbl(P_CON_COL_KOUJO, 0), False, 2) %>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>生年月日</td>
		<td class="cell_field" colspan="3" nowrap>
			<%	Call csConvertDateToYMD(apDataTbl(P_CON_COL_BIRTHDAY, 0), xYear, xMonth, xDay) %>
			<input type="text" id="txtBirthday_Year" name="txtBirthday_Year" class="txtNum4"
			 value="<% = xYear %>" maxlength="4" />年
			<input type="text" id="txtBirthday_Month" name="txtBirthday_Month" class="txtNum2"
			 value="<% = xMonth %>" maxlength="2" />月
			<input type="text" id="txtBirthday_Day" name="txtBirthday_Day" class="txtNum2"
			 value="<% = xDay %>" maxlength="2" />日
			<img src="<% = G_CON_IMG_CALENDER %>" id="imgCalenderBirthday" alt="生年月日" class="img_button"
			 onclick="csSetCalender('txtBirthday_Year', 'txtBirthday_Month', 'txtBirthday_Day', '生年月日', null, null, null, null, 370, 300)" />
			<input type="hidden" id="hidBirthday" name="hidBirthday" value="<% = apDataTbl(P_CON_COL_BIRTHDAY, 0) %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>郵便番号</td>
		<td class="cell_field" colspan="3" nowrap>
			<input type="text" id="hidYubin" name="hidYubin" class="txtZipCode" maxlength="8" value="<% = apDataTbl(P_CON_COL_YUBIN, 0) %>" />
			(例) 999-9999
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>住所１</td>
		<td class="cell_field" colspan="3" nowrap>
			<input type="text" id="hidAddress1" name="hidAddress1" class="txt_100per" maxlength="50" value="<% = apDataTbl(P_CON_COL_ADDRESS1, 0) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>住所２</td>
		<td class="cell_field" colspan="3" nowrap>
			<input type="text" id="hidAddress2" name="hidAddress2" class="txt_100per" maxlength="50" value="<% = apDataTbl(P_CON_COL_ADDRESS2, 0) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>電話番号</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidTel" name="hidTel" class="txtTel" maxlength="12" value="<% = apDataTbl(P_CON_COL_TEL, 0) %>" />
			(例) 999-999-9999
		</td>
		<td class="cell_header cell_center" nowrap>携帯番号</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidKeitai" name="hidKeitai" class="txtTel" maxlength="13" value="<% = apDataTbl(P_CON_COL_KEITAI, 0) %>" />
			(例) 999-9999-9999
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>ﾒｰﾙｱﾄﾞﾚｽ</td>
		<td class="cell_field" colspan="3" nowrap>
			<input type="text" id="hidMail" name="hidMail" class="txt_100per" maxlength="50" value="<% = apDataTbl(P_CON_COL_MAIL, 0) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>入社年月日</td>
		<td class="cell_field clearfix" nowrap>
			<%	Call csConvertDateToYMD(apDataTbl(P_CON_COL_NYUSYABI, 0), xYear, xMonth, xDay) %>
			<span class="left" id="txtNyusyabi">
			<input type="text" id="txtNyusyabi_Year" name="txtNyusyabi_Year" class="txtNum4"
			 value="<% = xYear %>" maxlength="4" />年
			<input type="text" id="txtNyusyabi_Month" name="txtNyusyabi_Month" class="txtNum2"
			 value="<% = xMonth %>" maxlength="2" />月
			<input type="text" id="txtNyusyabi_Day" name="txtNyusyabi_Day" class="txtNum2"
			 value="<% = xDay %>" maxlength="2" />日
			<img src="<% = G_CON_IMG_CALENDER %>" id="imgCalenderNyusyabi" alt="入社年月日" class="img_button"
			 onclick="csSetCalender('txtNyusyabi_Year', 'txtNyusyabi_Month', 'txtNyusyabi_Day', '入社年月日', null, null, null, null, 540, 300)" />
			<input type="hidden" id="hidNyusyabi" name="hidNyusyabi" value="<% = apDataTbl(P_CON_COL_NYUSYABI, 0) %>">
			</span>
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>" class="right" />
		</td>
		<input type="hidden" id="hidJugyoinNyusyabiEditFlg" value="1" >
		<td class="cell_header cell_center" nowrap>退社年月日</td>
		<td class="cell_field" nowrap>
			<%	Call csConvertDateToYMD(apDataTbl(P_CON_COL_TAISYABI, 0), xYear, xMonth, xDay) %>
			<input type="text" id="txtTaisyabi_Year" name="txtTaisyabi_Year" class="txtNum4"
			 value="<% = xYear %>" maxlength="4" />年
			<input type="text" id="txtTaisyabi_Month" name="txtTaisyabi_Month" class="txtNum2"
			 value="<% = xMonth %>" maxlength="2" />月
			<input type="text" id="txtTaisyabi_Day" name="txtTaisyabi_Day" class="txtNum2"
			 value="<% = xDay %>" maxlength="2" />日
			<img src="<% = G_CON_IMG_CALENDER %>" id="imgCalenderTaisyabi" alt="退社年月日" class="img_button"
			 onclick="csSetCalender('txtTaisyabi_Year', 'txtTaisyabi_Month', 'txtTaisyabi_Day', '退社年月日', null, null, null, null, 570, 370)" />
			<input type="hidden" id="hidTaisyabi" name="hidTaisyabi" value="<% = apDataTbl(P_CON_COL_TAISYABI, 0) %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>新店開始日</td>
		<td class="cell_field" colspan="3" nowrap>
			<%	Call csConvertDateToYMD(apDataTbl(P_CON_COL_TENPOKAISHI, 0), xYear, xMonth, xDay) %>
			<input type="text" id="txtTenpoKaishi_Year" name="txtTenpoKaishi_Year" class="txtNum4"
			 value="<% = xYear %>" maxlength="4" onchange="asjCheckTenpoKaishi();asTenpoLblDispInit();" />年
			<input type="text" id="txtTenpoKaishi_Month" name="txtTenpoKaishi_Month" class="txtNum2"
			 value="<% = xMonth %>" maxlength="2" onchange="asjCheckTenpoKaishi();asTenpoLblDispInit();" />月
			<input type="text" id="txtTenpoKaishi_Day" name="txtTenpoKaishi_Day" class="txtNum2"
			 value="<% = xDay %>" maxlength="2" onchange="asjCheckTenpoKaishi();asTenpoLblDispInit();" />日
			<img src="<% = G_CON_IMG_CALENDER %>" id="imgCalenderTenpoKaishi" alt="新店開始日" class="img_button"
			 onclick="csSetCalender('txtTenpoKaishi_Year', 'txtTenpoKaishi_Month', 'txtTenpoKaishi_Day', '新店開始日', null, asjCheckTenpoKaishi, null, null, 570, 300)" />
			<input type="hidden" id="selTenpoKaishi" name="selTenpoKaishi" value="<% = apDataTbl(P_CON_COL_TENPOKAISHI, 0) %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" colspan="2" nowrap>旧所属</td>
		<td class="cell_header cell_center" colspan="2" nowrap>新所属</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>店舗名</td>
		<td class="cell_field" nowrap>
			<select id="selTenpo" name="selTenpo" class="sel_100per"
			 onblur="$('#lblTenpoName').html($('#selTenpo option:selected').text());">
			<%
				xIsClosed = True
				For xIdx = LBound(apTenpoTbl, 2) To UBound(apTenpoTbl, 2)
					If CStr(apDataTbl(P_CON_COL_TENPO, 0)) = CStr(apTenpoTbl(0 + xFcOwnerIndex, xIdx)) Then
						xIsClosed = False
						Response.Write "<option value=""" & apTenpoTbl(0 + xFcOwnerIndex, xIdx) & """ selected>" & apTenpoTbl(1 + xFcOwnerIndex, xIdx) & "</option>"
					Else
						Response.Write "<option value=""" & apTenpoTbl(0 + xFcOwnerIndex, xIdx) & """>" & apTenpoTbl(1 + xFcOwnerIndex, xIdx) & "</option>"
					End If
				Next
				'■閉店店舗の時は店舗追加■
				If xIsClosed Then
					Response.Write "<option value=""" & CStr(apDataTbl(P_CON_COL_TENPO, 0)) & """ selected>" & apTenpoNm & "</option>"
				End If
			%>
			</select>
		</td>
		<td class="cell_header cell_center" nowrap>新店舗名</td>
		<td class="cell_field" nowrap>
			<select id="selTenpo_N" name="selTenpo_N" class="sel_100per"
			onblur="$('#lblTenpoName_N').html($('#selTenpo_N option:selected').text());">
				<option value=""></option>
			<%
				xIsClosed = (CStr(apDataTbl(P_CON_COL_TENPO_N, 0)) <> 0)
				For xIdx = LBound(apTenpoTbl, 2) To UBound(apTenpoTbl, 2)
					If CStr(apDataTbl(P_CON_COL_TENPO_N, 0)) = CStr(apTenpoTbl(0 + xFcOwnerIndex, xIdx)) Then
						xIsClosed = False
						Response.Write "<option value=""" & apTenpoTbl(0 + xFcOwnerIndex, xIdx) & """ selected>" & apTenpoTbl(1 + xFcOwnerIndex, xIdx) & "</option>"
					Else
						Response.Write "<option value=""" & apTenpoTbl(0 + xFcOwnerIndex, xIdx) & """>" & apTenpoTbl(1 + xFcOwnerIndex, xIdx) & "</option>"
					End If
				Next
				'■閉店店舗の時は店舗追加■
				If xIsClosed Then
					Response.Write "<option value=""" & CStr(apDataTbl(P_CON_COL_TENPO_N, 0)) & """ selected>" & apTenpoNm_N & "</option>"
				End If
			%>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>部署名</td>
		<td class="cell_field" nowrap>
			<select id="selBusyo" name="selBusyo" class="sel_100per">
				<%	Call csMakeList(apBusyoTbl, 0, 1, apDataTbl(P_CON_COL_BUSYO, 0), False, apBusyoCnt) %>
			</select>
			<%'部署セレクト用hidden項目 %>
			<input type="hidden" id="selBusyo_InitValue"       aspitignore="true" value="<% cwStr(cfIIf(CStr(Request("hidPhase"))=P_CON_PHASE_NEW,"",apDataTbl(P_CON_COL_BUSYO, 0))) %>">
			<input type="hidden" id="selBusyo_FlagNoSelect"    aspitignore="true" value="0">
            <input type="hidden" id="selBusyo_FlagManageBusho" aspitignore="true">
            <input type="hidden" id="selBusyo_ShiborikomiKbn"  aspitignore="true">
            <% If afIsTMF611() Then %>
                <input type="hidden" id="selBusyo_IdKigyoSelect" aspitignore="true" value="selKigyo">
            <% End If %>
            <input type="hidden" id="selBusyo_IdTenpoSelect"   aspitignore="true" value="selTenpo">
		</td>
		<td class="cell_header cell_center" nowrap>新部署名</td>
		<td class="cell_field" nowrap>
			<select id="selBusyo_N" name="selBusyo_N" class="sel_100per">
				<option value=""></option>
				<%	Call csMakeList(apBusyoTbl, 0, 1, apDataTbl(P_CON_COL_BUSYO_N, 0), False, apBusyoCnt) %>
			</select>
			<%'部署セレクト用hidden項目 %>
			<input type="hidden" id="selBusyo_N_InitValue"       aspitignore="true" value="<% cwStr(cfIIf(CStr(Request("hidPhase"))=P_CON_PHASE_NEW,"",apDataTbl(P_CON_COL_BUSYO_N, 0))) %>">
			<input type="hidden" id="selBusyo_N_FlagNoSelect"    aspitignore="true" value="2">
            <input type="hidden" id="selBusyo_N_FlagManageBusho" aspitignore="true">
            <input type="hidden" id="selBusyo_N_ShiborikomiKbn"  aspitignore="true">
            <% If afIsTMF611() Then %>
                <input type="hidden" id="selBusyo_N_IdKigyoSelect" aspitignore="true" value="selKigyo">
            <% End If %>
            <input type="hidden" id="selBusyo_N_IdTenpoSelect"   aspitignore="true" value="selTenpo_N">
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" colspan="4" nowrap>人件費情報</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>給与区分<img src="<% = G_CON_IMG_ICON_CONSTRUCTION %>" alt="従業員区分、給与区分を運用途中で変更するとデータの不整合が発生する場合があります。"/></td>
		<td class="cell_field" colspan="3" nowrap>
			<input type="radio" id="selKyuyo_2" name="selKyuyo"
			 value="2" <% = cfCompareToChecked(CLng(apDataTbl(P_CON_COL_KYUYO, 0)), 2) %> />
			<label for="selKyuyo_2">時給</label>
			
			<input type="radio" id="selKyuyo_1" name="selKyuyo"
			 value="1" <% = cfCompareToChecked(CLng(apDataTbl(P_CON_COL_KYUYO, 0)), 1) %> />
			<label for="selKyuyo_1">日給</label>
			
			<input type="radio" id="selKyuyo_0" name="selKyuyo"
			 value="0" <% = cfCompareToChecked(CLng(apDataTbl(P_CON_COL_KYUYO, 0)), 0) %> />
			<label for="selKyuyo_0">月給</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>新単価開始日</td>
		<td class="cell_field" colspan="3" nowrap>
			<%	Call csConvertDateToYMD(apDataTbl(P_CON_COL_TANKAKAISHI, 0), xYear, xMonth, xDay) %>
			<input type="text" id="txtTankaKaishi_Year" name="txtTankaKaishi_Year" class="txtNum4"
			 value="<% = xYear %>" maxlength="4" onchange="asjCheckTankaKaishi();" />年
			<input type="text" id="txtTankaKaishi_Month" name="txtTankaKaishi_Month" class="txtNum2"
			 value="<% = xMonth %>" maxlength="2" onchange="asjCheckTankaKaishi();" />月
			<input type="text" id="txtTankaKaishi_Day" name="txtTankaKaishi_Day" class="txtNum2"
			 value="<% = xDay %>" maxlength="2" onchange="asjCheckTankaKaishi();" />日
			<img src="<% = G_CON_IMG_CALENDER %>" id="imgCalenderTankaKaishi" alt="新単価開始日" class="img_button"
			 onclick="csSetCalender('txtTankaKaishi_Year', 'txtTankaKaishi_Month', 'txtTankaKaishi_Day', '新単価開始日', null, asjCheckTankaKaishi, null, null, 735, 300)" />
			<input type="hidden" id="hidTankaKaishi" name="hidTankaKaishi" value="<% = apDataTbl(P_CON_COL_TANKAKAISHI, 0) %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" colspan="2" nowrap>旧時給情報</td>
		<td class="cell_header cell_center" colspan="2" nowrap>新時給情報</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>基本単価</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidKihonTanka" name="hidKihonTanka" class="txtNum7" maxlength="5" value="<% = apDataTbl(P_CON_COL_KIHONTANKA, 0) %>" />
			<input type="hidden" id="hidBfrKihonTanka" name="hidBfrKihonTanka" value="<% = apDataTbl(P_CON_COL_KIHONTANKA, 0) %>" />
		</td>
		<td class="cell_header cell_center" nowrap>新基本単価</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidKihonTanka_N" name="hidKihonTanka_N" class="txtNum7" maxlength="5" value="<% = apDataTbl(P_CON_COL_KIHONTANKA_N, 0) %>" />
			<input type="hidden" id="hidBfrKihonTanka_N" name="hidBfrKihonTanka_N" value="<% = apDataTbl(P_CON_COL_KIHONTANKA_N, 0) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>単価１</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidTanka1" name="hidTanka1" class="txtNum7" maxlength="5" value="<% = apDataTbl(P_CON_COL_TANKA1, 0) %>" />
			<input type="hidden" id="hidBfrTanka1" name="hidBfrTanka1" value="<% = apDataTbl(P_CON_COL_TANKA1, 0) %>" />
		</td>
		<td class="cell_header cell_center" nowrap>新単価１</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidTanka1_N" name="hidTanka1_N" class="txtNum7" maxlength="5" value="<% = apDataTbl(P_CON_COL_TANKA1_N, 0) %>" />
			<input type="hidden" id="hidBfrTanka1_N" name="hidBfrTanka1_N"value="<% = apDataTbl(P_CON_COL_TANKA1_N, 0) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>単価２</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidTanka2" name="hidTanka2" class="txtNum7" maxlength="5" value="<% = apDataTbl(P_CON_COL_TANKA2, 0) %>" />
			<input type="hidden" id="hidBfrTanka2" name="hidBfrTanka2" value="<% = apDataTbl(P_CON_COL_TANKA2, 0) %>" />
		</td>
		<td class="cell_header cell_center" nowrap>新単価２</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidTanka2_N" name="hidTanka2_N" class="txtNum7" maxlength="5" value="<% = apDataTbl(P_CON_COL_TANKA2_N, 0) %>" />
			<input type="hidden" id="hidBfrTanka2_N" name="hidBfrTanka2_N" value="<% = apDataTbl(P_CON_COL_TANKA2_N, 0) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>単価３</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidTanka3" name="hidTanka3" class="txtNum7" maxlength="5" value="<% = apDataTbl(P_CON_COL_TANKA3, 0) %>" />
			<input type="hidden" id="hidBfrTanka3" name="hidBfrTanka3" value="<% = apDataTbl(P_CON_COL_TANKA3, 0) %>" />
		</td>
		<td class="cell_header cell_center" nowrap>新単価３</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidTanka3_N" name="hidTanka3_N" class="txtNum7" maxlength="5" value="<% = apDataTbl(P_CON_COL_TANKA3_N, 0) %>" />
			<input type="hidden" id="hidBfrTanka3_N" name="hidBfrTanka3_N" value="<% = apDataTbl(P_CON_COL_TANKA3_N, 0) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>単価４</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidTanka4" name="hidTanka4" class="txtNum7" maxlength="5" value="<% = apDataTbl(P_CON_COL_TANKA4, 0) %>" />
			<input type="hidden" id="hidBfrTanka4" name="hidBfrTanka4" value="<% = apDataTbl(P_CON_COL_TANKA4, 0) %>" />
		</td>
		<td class="cell_header cell_center" nowrap>新単価４</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidTanka4_N" name="hidTanka4_N" class="txtNum7" maxlength="5" value="<% = apDataTbl(P_CON_COL_TANKA4_N, 0) %>" />
			<input type="hidden" id="hidBfrTanka4_N" name="hidBfrTanka4_N" value="<% = apDataTbl(P_CON_COL_TANKA4_N, 0) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>単価UP適用</td>
		<td class="cell_field" nowrap>
			<select id="hidUpKbn" name="hidUpKbn" class="sel_100per">
				<%	Call csMakeList(apUpKbnTbl, 0, 1, apDataTbl(P_CON_COL_UPKBN, 0), False, 3) %>
			</select>
			<input type="hidden" id="hidBfrUpKbn" name="hidBfrUpKbn" value="<% = apDataTbl(P_CON_COL_UPKBN, 0) %>" />
		</td>
		<td class="cell_header cell_center" nowrap>新単価UP適用</td>
		<td class="cell_field" nowrap>
			<select id="hidUpKbn_N" name="hidUpKbn_N" class="sel_100per">
				<%	Call csMakeList(apUpKbnTbl, 0, 1, apDataTbl(P_CON_COL_UPKBN_N, 0), False, 3) %>
			</select>
			<input type="hidden" id="hidBfrUpKbn_N" name="hidBfrUpKbn_N" value="<% = apDataTbl(P_CON_COL_UPKBN_N, 0) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" colspan="2" nowrap>旧情報</td>
		<td class="cell_header cell_center" colspan="2" nowrap>新情報</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>日給</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidDaily" name="hidDaily" class="txtNum7" maxlength="5" value="<% = apDataTbl(P_CON_COL_DAILY, 0) %>" />
			<input type="hidden" id="hidBfrDaily" name="hidBfrDaily" value="<% = apDataTbl(P_CON_COL_DAILY, 0) %>" />
		</td>
		<td class="cell_header cell_center" nowrap>新日給</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidDaily_N" name="hidDaily_N" class="txtNum7" maxlength="5" value="<% = apDataTbl(P_CON_COL_DAILY_N, 0) %>" />
			<input type="hidden" id="hidBfrDaily_N" name="hidBfrDaily_N" value="<% = apDataTbl(P_CON_COL_DAILY_N, 0) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>月給</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidGekkyu" name="hidGekkyu" class="txtNum7" maxlength="7" value="<% = apDataTbl(P_CON_COL_GEKKYU, 0) %>" />
			<input type="hidden" id="hidBfrGekkyu" name="hidBfrGekkyu" value="<% = apDataTbl(P_CON_COL_GEKKYU, 0) %>" />
		</td>
		<td class="cell_header cell_center" nowrap>新月給</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidGekkyu_N" name="hidGekkyu_N" class="txtNum7" maxlength="7" value="<% = apDataTbl(P_CON_COL_GEKKYU_N, 0) %>" />
			<input type="hidden" id="hidBfrGekkyu_N" name="hidBfrGekkyu_N" value="<% = apDataTbl(P_CON_COL_GEKKYU_N, 0) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>新交通費開始日</td>
		<td class="cell_field" colspan="3" nowrap>
			<%	Call csConvertDateToYMD(apDataTbl(P_CON_COL_KOUTSUHIKAISHI, 0), xYear, xMonth, xDay) %>
			<input type="text" id="txtKotsuhiKaishi_Year" name="txtKotsuhiKaishi_Year" class="txtNum4"
			 value="<% = xYear %>" maxlength="4" onchange="asjCheckKotsuhiKaishi();" />年
			<input type="text" id="txtKotsuhiKaishi_Month" name="txtKotsuhiKaishi_Month" class="txtNum2"
			 value="<% = xMonth %>" maxlength="2" onchange="asjCheckKotsuhiKaishi();" />月
			<input type="text" id="txtKotsuhiKaishi_Day" name="txtKotsuhiKaishi_Day" class="txtNum2"
			 value="<% = xDay %>" maxlength="2" onchange="asjCheckKotsuhiKaishi();" />日
			<img src="<% = G_CON_IMG_CALENDER %>" id="img2" alt="新交通費開始日" class="img_button"
			 onclick="csSetCalender('txtKotsuhiKaishi_Year', 'txtKotsuhiKaishi_Month', 'txtKotsuhiKaishi_Day', '新交通費開始日', null, asjCheckKotsuhiKaishi, null, null, 1000, 300)" />
			<input type="hidden" id="hidKotsuhiKaishi" name="hidKotsuhiKaishi" value="<% = apDataTbl(P_CON_COL_KOUTSUHIKAISHI, 0) %>">

		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>交通費</td>
		<td class="cell_field" nowrap>
			<input type="text" id="Text4" name="hidKoutsuhi" class="txtNum7" maxlength="5" value="<% = apDataTbl(P_CON_COL_KOUTSUHI, 0) %>" />
		</td>
		<td class="cell_header cell_center" nowrap>新交通費</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidKoutsuhi_N" name="hidKoutsuhi_N" class="txtNum7" maxlength="5" value="<% = apDataTbl(P_CON_COL_KOUTSUHI_N, 0) %>" />

		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>交通費支給区分</td>
		<td class="cell_field" nowrap>
			<select id="Select1" name="selKoutsuhiKbn" class="sel_100per">
				<%	Call csMakeList(apKoutsuhiKbnTbl, 0, 1, apDataTbl(P_CON_COL_KOUTSUHIKBN, 0), False, 3) %>
			</select>		</td>
		<td class="cell_header cell_center" nowrap>交通費上限</td>
		<td class="cell_field" nowrap>
			<input type="text" id="hidKoutsuhiLimit" name="hidKoutsuhiLimit" class="txtNum7" maxlength="6"
			 value="<% = cfZeroToNull(apDataTbl(P_CON_COL_KOUTSUHI_LIMIT, 0)) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>備考</td>
		<td class="cell_field" colspan="3" nowrap>
			<input type="text" id="txtBiko" name="txtBiko" class="txt_100per" maxlength="100" value="<% = apDataTbl(P_CON_COL_BIKO, 0) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>評価</td>
		<td class="cell_field" colspan="3" nowrap>
			<input type="text" id="txtHyoka" name="txtHyoka" class="txt_100per" maxlength="20" value="<% = apDataTbl(P_CON_COL_HYOKA, 0) %>" />
		</td>
	</tr>
<%	If agblnImgDeleteVisible Then
	'管理者ログインの場合%>
	<tr>
		<td class="cell_header cell_center" nowrap>ﾊﾟｽﾜｰﾄﾞ</td>
		<td class="cell_field" colspan="3" nowrap>
<%		If CStr(apDataTbl(P_CON_COL_TIMERECORDER_PW, 0)) <> "" Then%>
			<span style="width:50px;"><%= apDataTbl(P_CON_COL_TIMERECORDER_PW, 0) %></span>
			<input type="checkbox" name="chkTimeRecorderPW" id="idChkTimeRecorderPW" value="1">
				<label for="idChkTimeRecorderPW">ﾊﾟｽﾜｰﾄﾞを削除</label>
<%		Else%>
			<span style="width:50px;">未設定</span>
<%		End If%>
			<span style="width:200px;">※ﾀｲﾑﾚｺｰﾀﾞｰとｼﾌﾄ申請で使用</span>
		</td>
	</tr>
<%	End If%>
	</table>
	<%'その他情報タブ--------------------------------------------------------------------------------------------------%>
	<table id="tblEtc" width="900px" class="tbl_radius tbl_shadow  tbl_Tab" style="display:none;">
	<tr>
		<td style="padding:0px;">
		<table width="900px">
		<tr>
			<td width="130px" class="cell_header cell_left" name="syosai" nowrap>従業員CD</td>
			<td width="748px" class="cell_field" nowrap>
				<label id="lblShainCd_Etc"><% = apDataTbl(P_CON_COL_SHAINCD, 0) %></label>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap>氏名</td>
			<td class="cell_field" nowrap>
				<label id="lblShainNm_Etc"><% = apDataTbl(P_CON_COL_SYAINNM, 0) %></label>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap>従業員区分</td>
			<td class="cell_field" nowrap>
				<label id="lblShainKbn_Etc"><% = xShainKbnNm %></label>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" colspan="4" nowrap>
				<table width="100%">
				<tr>
					<td width="115px"><img src="<% = P_CON_IMG_BTN_KENSYU_JOHO_SYUSEI %>" id="imgSyusei" alt="研修情報修正" class="img_left img_button" style="margin-top:1px;"/></td>
					<td class="cell_noborder cell_center" style="color:white;">研修者情報</td>
					<td width="115px">&nbsp;</td>
				</tr>
				</table>
			</td>
		</tr>
		</table>
		<div id="KensyuKihonInfoExist_Yes">
		<table width="900px" class="tbl_border" style="margin-top:-1px;">
			<tr>
				<td width="130px" class="cell_header cell_center" nowrap>研修者区分</td>
				<td width="300px" class="cell_field cell_left" nowrap>
					<span id="rdoKensyusyaYesNo_edit">
						<input type="radio" name="rdoKensyusyaYesNo" id="rdoKensyusyaYes" value="0" <% = cfCompareToChecked(apDataTbl(P_CON_COL_KENSYUSYA_KUBUN,0), 0) %>>
						<label for="rdoKensyusyaYes">研修者ではない</label>
						<input type="radio" name="rdoKensyusyaYesNo" id="rdoKensyusyaNo" value="1" <% = cfCompareToChecked(apDataTbl(P_CON_COL_KENSYUSYA_KUBUN,0), 1) %>>
						<label for="rdoKensyusyaNo">研修者である</label>
					</span>
					<span id="rdoKensyusyaYesNo_noedit">
						<% if( CDbl(apDataTbl(P_CON_COL_KENSYUSYA_KUBUN,0)) = 0 )Then %>
						研修者ではない
						<% Else %>
						研修者である
						<% End If %>
					</span>
				</td>
				<td width="110px" class="cell_header cell_center" nowrap>研修完了日</td>
				<td class="cell_field cell_left" nowrap>
					<div>
					<table width="100%">
					<tr><td>
						<span id="KensyuKanryoDateArea_edit">
					    	<input type="text"  id="dateKensyuKanryoDate_Y" name="dateKensyuKanryoDate_Y" class="txtNum5" style="text-align:left;" maxlength="4" 
					    			value="<% = cfIIF(Left(apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0),4)="9999","",Left(apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0),4)) %>" />年
							<select id="dateKensyuKanryoDate_M" name="dateKensyuKanryoDate_M">
								<% Call csMakeNumberList(1, 12, 2, cfIIF(MID(apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0),6,2)="99","",MID(apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0),6,2)) , "") %>
							</select>
							月
							<select id="dateKensyuKanryoDate_D" name="dateKensyuKanryoDate_D" >
								<% Call csMakeNumberList(1, 31, 2, cfIIF(Right(apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0),2)="99","",Right(apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0),2)), "") %>
							</select>日
							<img name="imgKensyuKanryoDate_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" 
								onclick="csSetCalender('dateKensyuKanryoDate_Y', 'dateKensyuKanryoDate_M', 'dateKensyuKanryoDate_D', '研修完了日', null, null, null, null, 200, 300)" />
						</span>
						<span id="KensyuKanryoDateArea_noedit">
							<% if( ISNULL(apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0)) = False AND apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0) <> "" AND apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0) <> "9999/99/99" )Then %>
					    	<% = Left(apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0),4) %>年<% = MID(apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0),6,2) %>月<% = Right(apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0),2) %>日
					    	<% End If %>
						</span>
					</td></tr>
					</table>
					</div>
				</td>
			</tr>
			<tr id="KensyuKikan_top">
				<td class="cell_header cell_center" id="KensyuKikanLabel" rowspan="3" nowrap>研修期間</td>
				<td class="cell_field cell_left" colspan="3" nowrap>
				<span id="rdoKensyukikanSettei_edit">
					<input type="radio" name="rdoKensyukikanSettei" id="rdoKensyukikanSettei_junkyo" value="0" <% = cfCompareToChecked(apDataTbl(P_CON_COL_KENSYU_KIKAN_SETTEI_KUBUN, 0), 0) %>>
					<label for="rdoKensyukikanSettei_junkyo">勤怠基本マスタに準拠</label>
					<input type="radio" name="rdoKensyukikanSettei" id="rdoKensyukikanSettei_kojin" value="1" <% = cfCompareToChecked(apDataTbl(P_CON_COL_KENSYU_KIKAN_SETTEI_KUBUN, 0), 1) %>>
					<label for="rdoKensyukikanSettei_kojin">個人設定</label>
				</span>
				<span id="rdoKensyukikanSettei_noedit">
					<% if( CDbl(apDataTbl(P_CON_COL_KENSYU_KIKAN_SETTEI_KUBUN, 0)) = 0 )Then %>
					勤怠基本マスタに準拠
					<% Else %>
					個人設定
					<% End If %>
				</span>
			</tr>
			<tr id="KihonJunkyoWaku">
				<td class="cell_field cell_center" name="KensyuKikan_Exist" nowrap>
					<span id="KensyuKikanKubunLabel">
					</span>
				</td>
				<td class="cell_field" name="KensyuKikan_Exist" colspan="2" nowrap>
					<span id="KensyuKikanLabel_Kihon">
					</span>
				</td>
				<td class="cell_field cell_center" id="KensyuKikan_noExist" name="KensyuKikan_noExist" colspan="3" nowrap>
					勤怠基本マスタに研修情報に関する設定がありません
				</td>
			</tr>
			<tr id="KojinSetteiWaku">
				<td class="cell_field cell_border_left"  id="KojinSetteiWaku_edit" nowrap>
					<span id="rdoKensyuKikan_Syain">
					<input type="radio" name="rdoKensyuKikan" id="rdoKensyuKikan_0" value="0" <% = cfCompareToChecked(apDataTbl(P_CON_COL_KENSYU_KIKAN_KUBUN, 0), 0) %>>
					<label for="rdoKensyuKikan_0">在籍期間</label>
					<input type="radio" name="rdoKensyuKikan" id="rdoKensyuKikan_1" value="1" <% = cfCompareToChecked(apDataTbl(P_CON_COL_KENSYU_KIKAN_KUBUN, 0), 1) %>>
					<label for="rdoKensyuKikan_1">勤務日数</label>
					<input type="radio" name="rdoKensyuKikan" id="rdoKensyuKikan_2" value="2" <% = cfCompareToChecked(apDataTbl(P_CON_COL_KENSYU_KIKAN_KUBUN, 0), 2) %>>
					<label for="rdoKensyuKikan_2">勤務時間</label>
					</span>
				</td>
				<td class="cell_field cell_left" id="KojinSetteiWaku_noedit" nowrap>
					<% Select Case CDbl(apDataTbl(P_CON_COL_KENSYU_KIKAN_KUBUN, 0)) %>
					<% Case 0 %>
						在籍期間
					<% Case 1 %>
						勤務日数
					<% Case Else %>
						勤務時間
					<% End Select %>
				</td>
				<td class="cell_field"  colspan="2" nowrap>
					<div>
					<table width="100%">
						<span id="idGatuhiTanni">
						<input type="radio" name="GatuhiTanni" id="rdoGatuhiTanni_0"
						 value="0" <% = cfCompareToChecked(apDataTbl(P_CON_COL_KENSYU_KIKAN_GATUBI_KUBUN, 0), 0) %>>
						 <label for="rdoGatuhiTanni_0">月</label>
						<input type="radio" name="GatuhiTanni" id="rdoGatuhiTanni_1"
							 value="1" <% = cfCompareToChecked(apDataTbl(P_CON_COL_KENSYU_KIKAN_GATUBI_KUBUN, 0), 1)%>>
						<label for="rdoGatuhiTanni_1" style="padding-right:20px">日</label>
						</span>
						<span id="Label_Of_NYUUSYABIYORI">
						</span>
						<input type="text" name="KensyuKikan" id="KensyuKikan" class="txtNum3" maxlength="3" value="<% = apDataTbl(P_CON_COL_KENSYU_KIKAN, 0) %>" />
						<span id="KensyuKikan_noedit"><% = apDataTbl(P_CON_COL_KENSYU_KIKAN, 0) %></span>
						<span id="KensyuKikanLabel_Kojin_KAGETU_NICHI">
						</span>
						<span id="KensyuKikanLabel_Kojin_KIKAN">
						</span>
					</table>
					</div>
				</td>
			</tr>
			<input type="hidden" name="hidKensyuKikan" id="hidKensyuKikan_1" value="" />
			<input type="hidden" name="hidKensyuKikan" id="hidKensyuKikan_2" value="" />
			<input type="hidden" name="hidKensyuKikan" id="hidKensyuKikan_3" value="" />
			<input type="hidden" name="hidKensyuKikan" id="hidKensyuKikan_4" value="" />
			<input type="hidden" name="hidKensyuKikan" id="hidKensyuKikan_5" value="" />
		</table>
		</div>
		<div id="KensyuKihonInfoExist_No">
		<table width="100%">
		<tr>
			<td class="cell_field cell_center" colspan="4" style="color: red;" nowrap>研修者情報を使用する場合は、勤怠基本マスタにて研修期間を設定してください</td>
		</tr>
		</table>
		</div>
		<div id="Jinkenhi">
			<table width="100%" style="margin-top:-2px;" class="tbl_border">
				<tr>
					<td class="cell_header cell_center" colspan="2">警告管理情報</td>
				</tr>
				<tr>
					<td width="130px" class="cell_header cell_center" nowrap>労働時間警告管理設定</td>
					<td width="747px" class="cell_field cell_left" nowrap>
						<select id="selRodoJikanKeikokuKubun" name="selRodoJikanKeikokuKubun" style="width:100%;">
							<option value="-1"></option>
							<% Call csMakeList(apWorkTimeWarningTbl, 1, 2, apDataTbl(P_CON_COL_WORK_KEIKOKU_KBN_CD,0), False, apWorkTimeWarningCnt) %>
						</select>
						<input type="hidden" id="hidRodoJikanKeikokuKubun_InitValue" name="hidRodoJikanKeikokuKubun_InitValue" value="<%=apDataTbl(P_CON_COL_WORK_KEIKOKU_KBN_CD,0)%>" >
					</td>
				</tr>
				<tr>
					<td class="cell_header cell_center" nowrap>人件費警告金額設定</td>
					<td class="cell_field cell_left" nowrap>
						年間の累計人件費に対してのチェック金額　　　　　
						<input type="text" id="txtJinkenhiKeikokuKin" name="txtJinkenhiKeikokuKin" class="txtNum4" maxlength="4" 
							value="<% = cfZeroToNull(CDbl(apDataTbl(P_CON_COL_JINKENHI_KEIKOKU_MAN,0))) %>"/>
						万円　　　※0円の場合は未設定となります
					</td>
				</tr>
			</table>
		</div>
		<div id="Jinkenhi">
			<table width="100%" style="margin-top:-2px;" class="tbl_border">
				<tr>
					<td class="cell_header cell_center" colspan="2">外国人の就労における必要書類の有効期間設定</td>
				</tr>
				<tr>
					<td width="130px" class="cell_header cell_center" nowrap>旅券（パスポート）</td>
					<td class="cell_field cell_left" nowrap>
						<input id="txtPassportKigen_Year_F" class="txtNum4" maxLength="4" name="txtPassportKigen_Year_F"
							value="<% = cfiif(Left(apDataTbl(P_CON_COL_PASSPORT_KIGEN_F,0),4)="0000","",Left(apDataTbl(P_CON_COL_PASSPORT_KIGEN_F,0),4)) %>" >年
						<select id="txtPassportKigen_Month_F"  class="txtNum2" name="txtPassportKigen_Month_F">
							<% Call csMakeNumberList(1, 12, 2, cfiif(Mid(apDataTbl(P_CON_COL_PASSPORT_KIGEN_F,0),6,2)="00","",Mid(apDataTbl(P_CON_COL_PASSPORT_KIGEN_F,0),6,2)) , "") %>
						</select>月
						<select id="txtPassportKigen_Day_F"  class="txtNum2" name="txtPassportKigen_Day_F">
							<% Call csMakeNumberList(1, 31, 2, cfiif(Right(apDataTbl(P_CON_COL_PASSPORT_KIGEN_F,0),2)="00","",Right(apDataTbl(P_CON_COL_PASSPORT_KIGEN_F,0),2)) , "") %>
						</select>日
						<IMG onclick="csSetCalender('txtPassportKigen_Year_F', 'txtPassportKigen_Month_F', 'txtPassportKigen_Day_F', '旅券（パスポート） (FROM)', null, null, null, null, 370, 300)" 
							id=imgCalenderPassportKigen_F class=img_button alt='旅券（パスポート） (FROM)' src="<%= G_CON_IMG_CALENDER %>">
						<input type="hidden" id="hidPassportKigen_F" name="hidPassportKigen_F" value="0000/00/00" />
						<span style="padding:30px,30px;">～</span>
						<input id="txtPassportKigen_Year_T" class="txtNum4" maxLength="4" name="txtPassportKigen_Year_T"
							value="<% = cfiif(Left(apDataTbl(P_CON_COL_PASSPORT_KIGEN_T,0),4)="9999","",Left(apDataTbl(P_CON_COL_PASSPORT_KIGEN_T,0),4)) %>"  >年
						<select id="txtPassportKigen_Month_T"  class="txtNum2" name="txtPassportKigen_Month_T">
							<% Call csMakeNumberList(1, 12, 2,  cfiif(Mid(apDataTbl(P_CON_COL_PASSPORT_KIGEN_T,0),6,2)="99","",Mid(apDataTbl(P_CON_COL_PASSPORT_KIGEN_T,0),6,2)), "") %>
						</select>月
						<select id="txtPassportKigen_Day_T"  class="txtNum2" name="txtPassportKigen_Day_T">
							<% Call csMakeNumberList(1, 31, 2,  cfiif(Right(apDataTbl(P_CON_COL_PASSPORT_KIGEN_T,0),2)="99","",Right(apDataTbl(P_CON_COL_PASSPORT_KIGEN_T,0),2)), "") %>
						</select>日
						<IMG onclick="csSetCalender('txtPassportKigen_Year_T', 'txtPassportKigen_Month_T', 'txtPassportKigen_Day_T', '旅券（パスポート） (TO)', null, null, null, null, 370, 300)" 
							id=imgCalenderPassportKigen_T class=img_button alt='旅券（パスポート） (TO)' src="<%= G_CON_IMG_CALENDER %>">
						<input type="hidden" id="hidPassportKigen_T" name="hidPassportKigen_T" value="9999/99/99" />
					</td>
				</tr>
				<tr>
					<td class="cell_header cell_center" nowrap>入国査証（ビザ）</td>
					<td class="cell_field cell_left" nowrap>
						<input id="txtVisaKigen_Year_F" class="txtNum4" maxLength="4" name="txtVisaKigen_Year_F"
							value="<% = cfiif(Left(apDataTbl(P_CON_COL_VISA_KIGEN_F,0),4)="0000","",Left(apDataTbl(P_CON_COL_VISA_KIGEN_F,0),4)) %>" >年
						<select id="txtVisaKigen_Month_F"  class="txtNum2" name="txtVisaKigen_Month_F">
							<% Call csMakeNumberList(1, 12, 2, cfiif(Mid(apDataTbl(P_CON_COL_VISA_KIGEN_F,0),6,2)="00","",Mid(apDataTbl(P_CON_COL_VISA_KIGEN_F,0),6,2)), "") %>
						</select>月
						<select id="txtVisaKigen_Day_F"  class="txtNum2" name="txtVisaKigen_Day_F">
							<% Call csMakeNumberList(1, 31, 2, cfiif(Right(apDataTbl(P_CON_COL_VISA_KIGEN_F,0),2)="00","",Right(apDataTbl(P_CON_COL_VISA_KIGEN_F,0),2)), "") %>
						</select>日
						<IMG onclick="csSetCalender('txtVisaKigen_Year_F', 'txtVisaKigen_Month_F', 'txtVisaKigen_Day_F', '入国査証（ビザ） (FROM)', null, null, null, null, 370, 300)" 
							id=imgCalenderPassportKigen_F class=img_button alt='入国査証（ビザ） (FROM)' src="<%= G_CON_IMG_CALENDER %>">
						<input type="hidden" id="hidVisaKigen_F" name="hidVisaKigen_F" value="0000/00/00" />
						<span style="padding:30px,30px;">～</span>
						<input id="txtVisaKigen_Year_T" class="txtNum4" maxLength="4" name="txtVisaKigen_Year_T"
							value="<% = cfiif(Left(apDataTbl(P_CON_COL_VISA_KIGEN_T,0),4)="9999","",Left(apDataTbl(P_CON_COL_VISA_KIGEN_T,0),4)) %>" >年
						<select id="txtVisaKigen_Month_T"  class="txtNum2" name="txtVisaKigen_Month_T">
							<% Call csMakeNumberList(1, 12, 2, cfiif(Mid(apDataTbl(P_CON_COL_VISA_KIGEN_T,0),6,2)="99","",Mid(apDataTbl(P_CON_COL_VISA_KIGEN_T,0),6,2)), "") %>
						</select>月
						<select id="txtVisaKigen_Day_T"  class="txtNum2" name="txtVisaKigen_Day_T">
							<% Call csMakeNumberList(1, 31, 2, cfiif(Right(apDataTbl(P_CON_COL_VISA_KIGEN_T,0),2)="99","",Right(apDataTbl(P_CON_COL_VISA_KIGEN_T,0),2)), "") %>
						</select>日
						<IMG onclick="csSetCalender('txtVisaKigen_Year_T', 'txtVisaKigen_Month_T', 'txtVisaKigen_Day_T', '入国査証（ビザ） (TO)', null, null, null, null, 370, 300)" 
							id=imgCalenderPassportKigen_T class=img_button alt='入国査証（ビザ） (TO)' src="<%= G_CON_IMG_CALENDER %>">
						<input type="hidden" id="hidVisaKigen_T" name="hidVisaKigen_T" value="9999/99/99" />
					</td>
				</tr>
				<tr>
					<td class="cell_header cell_center" nowrap>在留期間</td>
					<td class="cell_field cell_left" nowrap>
						<input id="txtZairyuKikan_Year_F" class="txtNum4" maxLength="4" name="txtZairyuKikan_Year_F"
							value="<% = cfiif(Left(apDataTbl(P_CON_COL_ZAIRYU_KIGEN_F,0),4)="0000","",Left(apDataTbl(P_CON_COL_ZAIRYU_KIGEN_F,0),4)) %>" >年
						<select id="txtZairyuKikan_Month_F"  class="txtNum2" name="txtZairyuKikan_Month_F">
							<% Call csMakeNumberList(1, 12, 2,  cfiif(Mid(apDataTbl(P_CON_COL_ZAIRYU_KIGEN_F,0),6,2)="00","",Mid(apDataTbl(P_CON_COL_ZAIRYU_KIGEN_F,0),6,2)), "") %>
						</select>月
						<select id="txtZairyuKikan_Day_F"  class="txtNum2" name="txtZairyuKikan_Day_F">
							<% Call csMakeNumberList(1, 31, 2, cfiif(Right(apDataTbl(P_CON_COL_ZAIRYU_KIGEN_F,0),2)="00","",Right(apDataTbl(P_CON_COL_ZAIRYU_KIGEN_F,0),2)), "") %>
						</select>日
						<IMG onclick="csSetCalender('txtZairyuKikan_Year_F', 'txtZairyuKikan_Month_F', 'txtZairyuKikan_Day_F', '在留期間 (FROM)', null, null, null, null, 370, 300)" 
							id=imgCalenderPassportKigen_F class=img_button alt='在留期間 (FROM)' src="<%= G_CON_IMG_CALENDER %>">
							
						<input type="hidden" id="hidZairyuKikan_F" name="hidZairyuKikan_F" value="0000/00/00" />
						
						<span style="padding:30px,30px;">～</span>
						
						<input id="txtZairyuKikan_Year_T" class="txtNum4" maxLength="4" name="txtZairyuKikan_Year_T"
							value="<% = cfiif(Left(apDataTbl(P_CON_COL_ZAIRYU_KIGEN_T,0),4)="9999","",Left(apDataTbl(P_CON_COL_ZAIRYU_KIGEN_T,0),4)) %>" >年
						<select id="txtZairyuKikan_Month_T"  class="txtNum2" name="txtZairyuKikan_Month_T">
							<% Call csMakeNumberList(1, 12, 2, cfiif(Mid(apDataTbl(P_CON_COL_ZAIRYU_KIGEN_T,0),6,2)="99","",Mid(apDataTbl(P_CON_COL_ZAIRYU_KIGEN_T,0),6,2)), "") %>
						</select>月
						<select id="txtZairyuKikan_Day_T"  class="txtNum2" name="txtZairyuKikan_Day_T">
							<% Call csMakeNumberList(1, 31, 2, cfiif(Right(apDataTbl(P_CON_COL_ZAIRYU_KIGEN_T,0),2)="99","",Right(apDataTbl(P_CON_COL_ZAIRYU_KIGEN_T,0),2)), "") %>
						</select>日
						<IMG onclick="csSetCalender('txtZairyuKikan_Year_T', 'txtZairyuKikan_Month_T', 'txtZairyuKikan_Day_T', '在留期間 (TO)', null, null, null, null, 370, 300)" 
							id=imgCalenderPassportKigen_T class=img_button alt='在留期間 (TO)' src="<%= G_CON_IMG_CALENDER %>">
						<input type="hidden" id="hidZairyuKikan_T" name="hidZairyuKikan_T" value="9999/99/99" />
					</td>
				</tr>
			</table>
		</div>
		</td>
	</tr>
    <input type="hidden" id="hidProcId"  value="<%= apstrProcId %>">
	<%' 社員マスタ内の研修情報 %>
	<input type="hidden" id="hidRdoKensyusyaYesNo_FromSyainM" value="<% = apDataTbl(P_CON_COL_KENSYUSYA_KUBUN, 0) %>">
	<input type="hidden" id="hiddateKensyuKanryoDate_FromSyainM" value="<% = apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0) %>">
	<input type="hidden" id="hidRdoKensyukikanSettei_FromSyainM" value="<% = apDataTbl(P_CON_COL_KENSYU_KIKAN_SETTEI_KUBUN, 0) %>">
	<input type="hidden" id="hidRdoKensyukikanKubun_FromSyainM" value="<% = apDataTbl(P_CON_COL_KENSYU_KIKAN_KUBUN, 0) %>">
	<input type="hidden" id="hidRdoKensyukikanGatuhiTanni_FromSyainM" value="<% = apDataTbl(P_CON_COL_KENSYU_KIKAN_GATUBI_KUBUN, 0) %>">
	<input type="hidden" id="hidRdoKensyukikan_FromSyainM" value="<% = apDataTbl(P_CON_COL_KENSYU_KIKAN, 0) %>">

	<%' 勤怠基本マスタ内の研修情報 %>
	<div id="KintaiKihon_hidden">
	<input type="hidden" id="hidRdoKensyukikanKubun_FromKihonM_syain" name="hidRdoKensyukikanKubun_FromKihonM_syain" value="<% = agstrKintaiK(P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN_KUBUN, 0) %>">
	<input type="hidden" id="hidRdoKensyukikanGatuhiTanni_FromKihonM_syain" name="hidRdoKensyukikanGatuhiTanni_FromKihonM_syain" value="<% = agstrKintaiK(P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN_GETUHI_KUBUN, 0) %>">
	<input type="hidden" id="hidKensyukikan_FromKihonM_syain" name="hidKensyukikan_FromKihonM_syain" value="<% = agstrKintaiK(P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN, 0) %>">
	<input type="hidden" id="hidRdoKensyukikanKubun_FromKihonM_part" name="hidRdoKensyukikanKubun_FromKihonM_part" value="<% = agstrKintaiK(P_CON_COL_KIHON_PART_KENSYU_KIKAN_KUBUN, 0) %>">
	<input type="hidden" id="hidRdoKensyukikanGatuhiTanni_FromKihonM_part" name="hidRdoKensyukikanGatuhiTanni_FromKihonM_part" value="<% = agstrKintaiK(P_CON_COL_KIHON_PART_KENSYU_KIKAN_GETUHI_KUBUN, 0) %>">
	<input type="hidden" id="hidKensyukikan_FromKihonM_part" name="hidKensyukikan_FromKihonM_part" value="<% = agstrKintaiK(P_CON_COL_KIHON_PART_KENSYU_KIKAN, 0) %>">
	<input type="hidden" id="hidRdoKensyukikanKubun_FromKihonM_arbeit" name="hidRdoKensyukikanKubun_FromKihonM_arbeit" value="<% = agstrKintaiK(P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN_KUBUN, 0) %>">
	<input type="hidden" id="hidRdoKensyukikanGatuhiTanni_FromKihonM_arbeit" name="hidRdoKensyukikanGatuhiTanni_FromKihonM_arbeit" value="<% = agstrKintaiK(P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN_GETUHI_KUBUN, 0) %>">
	<input type="hidden" id="hidKensyukikan_FromKihonM_arbeit" name="hidKensyukikan_FromKihonM_arbeit" value="<% = agstrKintaiK(P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN, 0) %>">
	<input type="hidden" id="hidKensyusyaInfoSyuseiBtnClickedFlg" name="hidKensyusyaInfoSyuseiBtnClickedFlg" value="<%=cfNullToDefault(Request("hidKensyusyaInfoSyuseiBtnClickedFlg"), "0")%>" >
	<input type="hidden" id="hidJugyoinKihonInfoEditFlg" value="1" >
	<% If( ISNULL(agstrKintaiK(P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN,0)) = false OR _
		ISNULL(agstrKintaiK(P_CON_COL_KIHON_PART_KENSYU_KIKAN,0)) = false  OR _
		 ISNULL(agstrKintaiK(P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN,0)) = false ) Then %>
	<input type="hidden" id="KensyuKihonInfoExist" name="KensyuKihonInfoExist" value="1">
	<input type="hidden" id="BfrKensyuKihonInfoExist" name="BfrKensyuKihonInfoExist" value="1" >
	<% Else %>
	<input type="hidden" id="KensyuKihonInfoExist" name="KensyuKihonInfoExist" value="0">
	<input type="hidden" id="BfrKensyuKihonInfoExist" name="BfrKensyuKihonInfoExist" value="0" >
	<% End If %>
	</div>
	
	
	
	</table>
	<%'勤怠設定タブ--------------------------------------------------------------------------------------------------%>
	<table id="tblWork" width="900px" class="tbl_radius tbl_shadow tbl_border tbl_Tab"  style="display:none;">
	<tr>
		<td class="cell_header cell_left" colspan="2" nowrap>従業員CD</td>
		<td class="cell_field" colspan="6" nowrap>
			<label id="lblShainCd"><% = apDataTbl(P_CON_COL_SHAINCD, 0) %></label>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_left" colspan="2" nowrap>氏名</td>
		<td class="cell_field" colspan="6" nowrap>
			<label id="lblShainNm"><% = apDataTbl(P_CON_COL_SYAINNM, 0) %></label>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_left" colspan="2" nowrap>従業員区分</td>
		<td class="cell_field" colspan="6" nowrap>
			<label id="lblShainKbn"><% = xShainKbnNm %></label>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_left" colspan="2" nowrap>所属店舗</td>
		<td class="cell_field" colspan="2" nowrap>
			<label id="lblTenpoName"><% = xTenpoName %></label>
		</td>
		<td class="cell_header cell_left" nowrap>新所属店舗</td>
		<td class="cell_field" colspan="3" nowrap>
			<label id="lblTenpoName_N"><% = xTenpoName_N %></label>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_left" colspan="2" nowrap>休憩時間一括設定</td>
		<td class="cell_field" colspan="6" nowrap>
			<%'入力補助機能(休憩時間一括設定) %>
			<select id="selRestSupportF_Hour" class="selNum2">
				<%	Call csMakeNumberList2(0, 23, 2, "", "") %>
			</select> ：
			<select id="selRestSupportF_Minute" class="selNum2">
				<%	Call csMakeNumberListStep(0, 45, 15, 2, "", "", True) %>
			</select> ～
			<select id="selRestSupportT_Hour" class="selNum2">
				<%	Call csMakeNumberList2(0, 23, 2, "", "") %>
			</select> ：
			<select id="selRestSupportT_Minute" class="selNum2">
				<%	Call csMakeNumberListStep(0, 45, 15, 2, "", "", True) %>
			</select>
			<span style="padding-left:50px;"></span> 
			<input type="radio" id="rdoIkkatuSettei_1" name="rdoIkkatuSettei" value="1" checked/>
			<label for="rdoIkkatuSettei_1">休憩時間１</label>
			<input type="radio" id="rdoIkkatuSettei_2" name="rdoIkkatuSettei" value="2" />
			<label for="rdoIkkatuSettei_2">休憩時間２</label>
			<input type="radio" id="rdoIkkatuSettei_3" name="rdoIkkatuSettei" value="3" />
			<label for="rdoIkkatuSettei_3">休憩時間３</label>
			<span style="padding-left:20px;"></span> 
			<input type="button" value="設定" onclick="asjRestTimeSupport()" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" colspan="2">出勤可能曜日</td>
		<td class="cell_header cell_center" colspan="1" width="220px">ｼﾌﾄ時間</td>
		<td class="cell_header cell_center" colspan="1" width="120px">休憩時間1</td>
		<td class="cell_header cell_center" colspan="1" width="120px">休憩時間2</td>
		<td class="cell_header cell_center" colspan="2" width="120px">休憩時間3</td>
		<td class="cell_header cell_center" colspan="1" width="150px">基本勤務時間</td>
	</tr>
	<%
		For xIdx = LBound(agstrWeekdayIdList, 1) To UBound(agstrWeekdayIdList, 1)
			xId = agstrWeekdayIdList(xIdx)
	%>
	<tr>
		<td width="20px" class="cell_header cell_center" rowspan="3" valign="middle"><% = agstrWeekdayNmList(xIdx) %></td>
		<td width="75px" class="cell_header" nowrap>ｼﾌﾄﾊﾟﾀｰﾝ</td>
		<td class="cell_field" nowrap>
			<%'出勤区分0～7 %>
			<input type="hidden" id="hidShukkinKbn_<% = xId %>" name="hidShukkinKbn_<% = xId %>" value="<% = xShukkinKbnTbl(xIdx) %>" />
			<%'入力補助機能(シフトパターン) %>
			<select id="selShiftPattern_<% = xId %>" name="selShiftPattern_<% = xId %>" style="width:220px;"
			 onchange="asjOnchangeShiftPattern('<% = xId %>')">
			</select>
			<input type="hidden" id="selShiftPattern_<% = xId %>_InitValue" name="selShiftPattern_<% = xId %>_InitValue" value="<% = apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_0+xIdx,0) %>" />
			<input type="hidden" id="selShiftPattern_<% = xId %>_InitFlag" name="selShiftPattern_<% = xId %>_InitFlag" value="true" />
			<input type="hidden" id="selShiftPattern_<% = xId %>_EnableNoConfig" name="selShiftPattern_<% = xId %>_EnableNoConfig" value="1" />
			<input type="hidden" id="selShiftPattern_<% = xId %>_FlagNoSelect" name="selShiftPattern_<% = xId %>_FlagNoSelect" value="1" />
			<input type="hidden" id="hidShiftPattern_<% = xId %>" name="hidShiftPattern_<% = xId %>" value="<% = apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_0+xIdx,0) %>" />
			<% If( CDbl(apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_0+xIdx,0)) > -1 )Then %>
				<input type="hidden" id="hidFlgSyukkinTimeEdit_onShift_<% = xId %>" name="hidFlgSyukkinTimeEdit_onShift_<% = xId %>" value="1" />
			<% Else %>
				<input type="hidden" id="hidFlgSyukkinTimeEdit_onShift_<% = xId %>" name="hidFlgSyukkinTimeEdit_onShift_<% = xId %>" value="0" />
			<% End If %>
		</td>
		<td class="cell_field" colspan="2"  style="font-size:10px;color:red;border-right-width:0px;" nowrap>※自動休憩の反映は、休憩時間1のみです。</td>
		<td class="cell_field" width="60px" style="border-left-width:0px;">&nbsp;</td>
		<td class="cell_header cell_center" width="60px" nowrap>超過時間</td>
		<td class="cell_field" nowrap>
			<%'基本勤務時間0～7 %>
			<%	Call csConvertTimeToHM(afTime(xBaseKinmuTbl(xIdx)), xHour, xMinute) %>
			<select id="selBaseKinmu_Hour_<% = xId %>" name="selBaseKinmu_Hour_<% = xId %>" class="selNum2">
				<%	Call csMakeNumberList2(0, 24, 2, xHour, null) %>
			</select>時間
			<select id="selBaseKinmu_Minute_<% = xId %>" name="selBaseKinmu_Minute_<% = xId %>" class="selNum2">
				<%	Call csMakeNumberListStep(0, 45, 15, 2, xMinute, null, True) %>
			</select>分
			<input type="hidden" id="hidBaseKinmu_<% = xId %>" name="hidBaseKinmu_<% = xId %>" value="<% = xBaseKinmuTbl(xIdx) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>開始時間</td>
		<td class="cell_field" nowrap>
			<%'出勤時間開始0～7 %>
			<%	Call csConvertTimeToHM(xShukkinFromTbl(xIdx), xHour, xMinute) %>
			<select id="selShukkin_F_Hour_<% = xId %>" name="selShukkin_F_Hour_<% = xId %>" class="selNum2 Shukkin_<% = xId %> ShiftTimeSelect">
				<%	Call csMakeNumberList2(0, 23, 2, xHour, null) %>
			</select> ：
			<select id="selShukkin_F_Minute_<% = xId %>" name="selShukkin_F_Minute_<% = xId %>" class="selNum2 Shukkin_<% = xId %> ShiftTimeSelect">
				<%	Call csMakeNumberListStep(0, 45, 15, 2, xMinute, null, True) %>
			</select>
			<input type="hidden" id="hidShukkin_F_<% = xId %>" name="hidShukkin_F_<% = xId %>" value="<% = xShukkinFromTbl(xIdx) %>" />
		</td>
		<td class="cell_field" nowrap>
			<%'休憩開始時間1_0～7 %>
			<%	Call csConvertTimeToHM(xRestFromTbl(xIdx), xHour, xMinute) %>
			<select id="selRest1_F_Hour_<% = xId %>" name="selRest1_F_Hour_<% = xId %>" class="selNum2 selRest1_F_Hour Kyukei_<% = xId %> ">
				<%	Call csMakeNumberList2(0, 23, 2, xHour, "") %>
			</select> ：
			<select id="selRest1_F_Minute_<% = xId %>" name="selRest1_F_Minute_<% = xId %>" class="selNum2 selRest1_F_Minute Kyukei_<% = xId %> ">
				<%	Call csMakeNumberListStep(0, 45, 15, 2, xMinute, "", True) %>
			</select>
			<input type="hidden" id="hidRest1_F_<% = xId %>" name="hidRest1_F_<% = xId %>" value="<% = xRestFromTbl(xIdx) %>" />
		</td>
		<td class="cell_field" nowrap>
			<%'休憩開始時間2_0～7 %>
			<%	Call csConvertTimeToHM(xRestFromTbl_2(xIdx), xHour, xMinute) %>
			<select id="selRest2_F_Hour_<% = xId %>" name="selRest2_F_Hour_<% = xId %>" class="selNum2 selRest2_F_Hour Kyukei_<% = xId %> ">
				<%	Call csMakeNumberList2(0, 23, 2, xHour, "") %>
			</select> ：
			<select id="selRest2_F_Minute_<% = xId %>" name="selRest2_F_Minute_<% = xId %>" class="selNum2 selRest2_F_Minute Kyukei_<% = xId %> ">
				<%	Call csMakeNumberListStep(0, 45, 15, 2, xMinute, "", True) %>
			</select>
			<input type="hidden" id="hidRest2_F_<% = xId %>" name="hidRest2_F_<% = xId %>" value="<% = xRestFromTbl_2(xIdx) %>" />
		</td>
		<td class="cell_field" colspan="2" nowrap>
			<%'休憩開始時間3_0～7 %>
			<%	Call csConvertTimeToHM(xRestFromTbl_3(xIdx), xHour, xMinute) %>
			<select id="selRest3_F_Hour_<% = xId %>" name="selRest3_F_Hour_<% = xId %>" class="selNum2 selRest3_F_Hour Kyukei_<% = xId %> ">
				<%	Call csMakeNumberList2(0, 23, 2, xHour, "") %>
			</select> ：
			<select id="selRest3_F_Minute_<% = xId %>" name="selRest3_F_Minute_<% = xId %>" class="selNum2 selRest3_F_Minute Kyukei_<% = xId %> ">
				<%	Call csMakeNumberListStep(0, 45, 15, 2, xMinute, "", True) %>
			</select>
			<input type="hidden" id="hidRest3_F_<% = xId %>" name="hidRest3_F_<% = xId %>" value="<% = xRestFromTbl_3(xIdx) %>" />
		</td>
		<td class="cell_field" nowrap>
			<%'基本開始時間0～7 %>
			<%	Call csConvertTimeToHM(xBaseFromTbl(xIdx), xHour, xMinute) %>
			<select id="selBase_F_Hour_<% = xId %>" name="selBase_F_Hour_<% = xId %>" class="selNum2">
				<%	Call csMakeNumberList2(0, 23, 2, xHour, null) %>
			</select> ：
			<select id="selBase_F_Minute_<% = xId %>" name="selBase_F_Minute_<% = xId %>" class="selNum2">
				<%	Call csMakeNumberListStep(0, 45, 15, 2, xMinute, null, True) %>
			</select>
			<input type="hidden" id="hidBase_F_<% = xId %>" name="hidBase_F_<% = xId %>" value="<% = xBaseFromTbl(xIdx) %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>終了時間</td>
		<td class="cell_field" nowrap>
			<%'出勤時間終了0～7 %>
			<%	Call csConvertTimeToHM(xShukkinToTbl(xIdx), xHour, xMinute) %>
			<select id="selShukkin_T_Hour_<% = xId %>" name="selShukkin_T_Hour_<% = xId %>" class="selNum2 Shukkin_<% = xId %> ShiftTimeSelect">
				<%	Call csMakeNumberList2(0, 23, 2, xHour, null) %>
			</select> ：
			<select id="selShukkin_T_Minute_<% = xId %>" name="selShukkin_T_Minute_<% = xId %>" class="selNum2 Shukkin_<% = xId %> ShiftTimeSelect">
				<%	Call csMakeNumberListStep(0, 45, 15, 2, xMinute, null, True) %>
			</select>
			<input type="hidden" id="hidShukkin_T_<% = xId %>" name="hidShukkin_T_<% = xId %>" value="<% = xShukkinToTbl(xIdx) %>" />
		</td>
		<td class="cell_field" nowrap>
			<%'休憩終了時間1_0～7 %>
			<%	Call csConvertTimeToHM(xRestToTbl(xIdx), xHour, xMinute) %>
			<select id="selRest1_T_Hour_<% = xId %>" name="selRest1_T_Hour_<% = xId %>" class="selNum2 selRest1_T_Hour Kyukei_<% = xId %> ">
				<%	Call csMakeNumberList2(0, 23, 2, xHour, "") %>
			</select> ：
			<select id="selRest1_T_Minute_<% = xId %>" name="selRest1_T_Minute_<% = xId %>" class="selNum2 selRest1_T_Minute Kyukei_<% = xId %> ">
				<%	Call csMakeNumberListStep(0, 45, 15, 2, xMinute, "", True) %>
			</select>
			<input type="hidden" id="hidRest1_T_<% = xId %>" name="hidRest1_T_<% = xId %>" value="<% = xRestToTbl(xIdx) %>" />
		</td>
		<td class="cell_field" nowrap>
			<%'休憩終了時間2_0～7 %>
			<%	Call csConvertTimeToHM(xRestToTbl_2(xIdx), xHour, xMinute) %>
			<select id="selRest2_T_Hour_<% = xId %>" name="selRest2_T_Hour_<% = xId %>" class="selNum2 selRest2_T_Hour Kyukei_<% = xId %> ">
				<%	Call csMakeNumberList2(0, 23, 2, xHour, "") %>
			</select> ：
			<select id="selRest2_T_Minute_<% = xId %>" name="selRest2_T_Minute_<% = xId %>" class="selNum2 selRest2_T_Minute Kyukei_<% = xId %> ">
				<%	Call csMakeNumberListStep(0, 45, 15, 2, xMinute, "", True) %>
			</select>
			<input type="hidden" id="hidRest2_T_<% = xId %>" name="hidRest2_T_<% = xId %>" value="<% = xRestToTbl_2(xIdx) %>" />
		</td>
		<td class="cell_field" colspan="2" nowrap>
			<%'休憩終了時間3_0～7 %>
			<%	Call csConvertTimeToHM(xRestToTbl_3(xIdx), xHour, xMinute) %>
			<select id="selRest3_T_Hour_<% = xId %>" name="selRest3_T_Hour_<% = xId %>" class="selNum2 selRest3_T_Hour Kyukei_<% = xId %> ">
				<%	Call csMakeNumberList2(0, 23, 2, xHour, "") %>
			</select> ：
			<select id="selRest3_T_Minute_<% = xId %>" name="selRest3_T_Minute_<% = xId %>" class="selNum2 selRest3_T_Minute Kyukei_<% = xId %> ">
				<%	Call csMakeNumberListStep(0, 45, 15, 2, xMinute, "", True) %>
			</select>
			<input type="hidden" id="hidRest3_T_<% = xId %>" name="hidRest3_T_<% = xId %>" value="<% = xRestToTbl_3(xIdx) %>" />
		</td>
		<td class="cell_field" nowrap>
			<%'基本終了時間0～7 %>
			<%	Call csConvertTimeToHM(xBaseToTbl(xIdx), xHour, xMinute) %>
			<select id="selBase_T_Hour_<% = xId %>" name="selBase_T_Hour_<% = xId %>" class="selNum2">
				<%	Call csMakeNumberList2(0, 23, 2, xHour, null) %>
			</select> ：
			<select id="selBase_T_Minute_<% = xId %>" name="selBase_T_Minute_<% = xId %>" class="selNum2">
				<%	Call csMakeNumberListStep(0, 45, 15, 2, xMinute, null, True) %>
			</select>
			<input type="hidden" id="hidBase_T_<% = xId %>" name="hidBase_T_<% = xId %>" value="<% = xBaseToTbl(xIdx) %>" />
		</td>
	</tr>
	<%	Next %>
	</table>
	<%'応援可能左記店舗タブ--------------------------------------------------------------------------------------------------%>
	<table id="tblOuen" width="900px" class="tbl_radius tbl_shadow  tbl_Tab" style="display:none;">
	<tr>
		<td style="padding:0px;">
		<table width="900px" class="tbl_border">
		<tr>
			<td width="100px" class="cell_header cell_left" nowrap>従業員CD</td>
			<td class="cell_field" nowrap>
				<label id="lblShainCd_Ouen"><% = apDataTbl(P_CON_COL_SHAINCD, 0) %></label>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap>氏名</td>
			<td class="cell_field" nowrap>
				<label id="lblShainNm_Ouen"><% = apDataTbl(P_CON_COL_SYAINNM, 0) %></label>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap>従業員区分</td>
			<td class="cell_field" nowrap>
				<label id="lblShainKbn_Ouen"><% = xShainKbnNm %></label>
			</td>
		</tr>
		</table>
		<table width="900px" class="tbl_border">
		<tr>
			<td width="460px" class="cell_header cell_center" nowrap>店舗名</td>
			<td class="cell_header cell_center" nowrap>応援可否</td>
			<td class="cell_header cell_center" nowrap>応援交通費</td>
		</tr>
		<tr>
			<td class="cell_all_ouen cell_left">全店舗応援</td>
			<td class="cell_all_ouen cell_center">
<%	xAllOuenTenpoChecked = ""
	If CStr(apOuenTenpoDataCnt) = "0" Then
		xAllOuenTenpoChecked = "checked"
	End If%>
				<input type="checkbox" name="chkAllTenpoOuen" value="1" <%= xAllOuenTenpoChecked %> onclick="asSetDisable_OuenTenpo();">
			</td>
			<td class="cell_all_ouen cell_center"></td>
		</tr>
<%
	For xIdx = LBound(apTenpoTbl, 2) To UBound(apTenpoTbl, 2)
		xOuenTenpoChecked = ""
        xOuenKotsuhi = 0
        xKotsuhiSiharaimoto = 0
        xKotsuhiSiharaimotoInit = 0
        '新規で応援先設定する場合
        If apOuenTenpoDataCnt = 0 Then
            xKotsuhiSiharaimoto = apTenpoTbl(3, xIdx)
        End If
        '既存で応援先設定がある場合
		For xIdx2 = 0 To CLng(apOuenTenpoDataCnt) - 1
			If CStr(apTenpoTbl(0 + xFcOwnerIndex, xIdx)) = CStr(apOuenTenpoDataTbl(P_CON_OUEN_OUENTENPOCD, xIdx2)) Then
				xOuenTenpoChecked = "checked"
                xOuenKotsuhi = apOuenTenpoDataTbl(P_CON_OUEN_OUENKOTSUHI, xIdx2)
                xKotsuhiSiharaimoto = apOuenTenpoDataTbl(P_CON_OUEN_KOTSUHISIHARAIMOTO, xIdx2)
                xKotsuhiSiharaimotoInit = 1
				Exit For
			End If
		Next%>
        <%
        If xKotsuhiSiharaimotoInit = 0 Then
            xKotsuhiSiharaimoto = apTenpoTbl(3, xIdx)
        End If
        %>
		<tr class="trFcOwner trFcOwner_<%= apTenpoTbl(0, xIdx) %>">
			<td class="cell_field cell_left">&nbsp;&nbsp;<%= apTenpoTbl(1 + xFcOwnerIndex, xIdx) %></td>
			<td class="cell_field cell_center">
				<input type="checkbox" name="chkTenpoOuen" value="<%= CStr(apTenpoTbl(0 + xFcOwnerIndex, xIdx)) %>" <%= xOuenTenpoChecked %> onclick="asSetDisabled_OuenTranseCost();">
			</td>
			<td class="cell_field cell_left">
                <input type="text" id="txtOuenKotsuhi_<%=xIdx%>" name="txtOuenKotsuhi" class="txtNum10 txtOuenKotsuhi" maxlength="5" 
                       value="<%=xOuenKotsuhi%>">
                <label id="lblKotsuhiFutan_<%=xIdx%>" name="lblKotsuhiFutan_<%=xIdx%>"><%=P_CON_YEN%>　<%=P_CON_KOTSUHIFUTAN%></label>
				<input type="radio" value="0" id="rdoShiharai0_<%=xIdx%>" name="rdoShiharai_<%=xIdx%>" class="rdoShiharai<%=xIdx%>" onclick="hidrdoShiharai.value = this.value;" <%If xKotsuhiSiharaimoto="0" Then Response.Write("checked") End If%>/><label for="rdoShiharai0_<%=xIdx%>" id="lblShiharai0_<%=xIdx%>">応援元</label>
				<input type="radio" value="1" id="rdoShiharai1_<%=xIdx%>" name="rdoShiharai_<%=xIdx%>" class="rdoShiharai<%=xIdx%>" onclick="hidrdoShiharai.value = this.value;" <%If xKotsuhiSiharaimoto="1" Then Response.Write("checked") End If%>/><label for="rdoShiharai1_<%=xIdx%>" id="lblShiharai1_<%=xIdx%>">応援先</label>
				<input type="hidden" id="hidOuenKotsuhi" name="hidOuenKotsuhi" value="<%=xOuenKotsuhi%>" />					
				<input type="hidden" id="hidrdoShiharai" name="hidrdoShiharai" value="<%=xKotsuhiSiharaimoto%>" />					
			</td>
		</tr>
<%	Next%>
				<input type="hidden" id="hidtenpogyo" name="hidtenpogyo" value="<%=UBound(apTenpoTbl, 2)%>" />					
		</table>
		</td>
	</tr>
	<tr>
		<td class="cell_right">
			<input type="button" name="btnOuenTenpoAllClear" value="全選択解除" onclick="asSetClear_OuenTenpo()">
		</td>
	</tr>
	</table>

	<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
	<input type="hidden" id="hidPhase" name="hidPhase" value="<%=agstrPhase%>"/>
	<input type="hidden" id="hidIsCopy" value="<% = cfIIf(CStr(Request("hidPhase")) <> P_CON_PHASE_NEW, 1, 0) %>"/>
	<input type="hidden" id="hidID" name="hidID" value="<% = apDataTbl(P_CON_COL_ID, 0) %>" />
	<input type="hidden" id="hidShoninKbn" name="hidShoninKbn" value="<% = apDataTbl(P_CON_COL_SHONINKBN, 0) %>" />
	<input type="hidden" id="hidTenpoNm" name="hidTenpoNm" value="<% = apTenpoNm %>" />
	<input type="hidden" id="hidTenpoNm_N" name="hidTenpoNm_N" value="<% = apTenpoNm_N %>" />

	<input type="hidden" id="hidOuenTabPush" name="hidOuenTabPush" />
    
	
<%	'検索条件保持用hidden %>
	<input type="hidden" name="hidSearchDispMaxCnt"  value="<%=apstrSearchDispMaxCnt%>" />
	<input type="hidden" name="hidSearchSortOrder"   value="<%=apstrSearchSortOrder%>" />
	<input type="hidden" name="hidSearchSelKigyoCd"  value="<%=apstrSearchSelKigyoCd%>" />
	<input type="hidden" name="hidSearchSelTenpoCd"  value="<%=apstrSearchSelTenpoCd%>" />
	<input type="hidden" name="hidSearchSelBushoCd"  value="<%=apstrSearchSelBushoCd%>" />
	<input type="hidden" name="hidSearchShainCdFrom" value="<%=apstrSearchShainCdFrom%>" />
	<input type="hidden" name="hidSearchShainCdTo"   value="<%=apstrSearchShainCdTo%>" />
	<input type="hidden" name="hidSearchCdType"      value="<%=apstrSearchCdType%>" />
	<input type="hidden" name="hidSearchShainNm"	 value="<%=apstrSearchShainNm%>" />
	<input type="hidden" name="hidSearchNmType"      value="<%=apstrSearchNmType%>" />
	<input type="hidden" name="hidSearchRetire"      value="<%=apstrSearchRetire%>" />
	<input type="hidden" name="hidSearchShonin"      value="<%=apstrSearchShonin%>" />
	<input type="hidden" name="hidSearchKanriKubun"  value="<%=apstrSearchKanriKubun%>" />
	<input type="hidden" name="hidSearchKanriKubun2" value="<%=apstrSearchKanriKubun2%>" />
	<input type="hidden" name="hidSearchKanriKubun3" value="<%=apstrSearchKanriKubun3%>" />
	<input type="hidden" name="hidSearchYukokigenYear" value="<%=apstrSearchYukokigenYear%>" />
	<input type="hidden" name="hidSearchYukokigenMonth" value="<%=apstrSearchYukokigenMonth%>" />
	<input type="hidden" name="hidSearchYukokigenDay" value="<%=apstrSearchYukokigenDay%>" />
	<input type="hidden" name="hidSearchHoukou"   id="hidSearchHoukou" value="<%=apstrSearchHoukou%>" />
	<input type="hidden" name="hidSearchRecNo"    id="hidSearchRecNo" value="<%=apstrSearchRecNo%>" />
	<input type="hidden" name="hidSearchExecFlg"  id="hidSearchExecFlg" value="<%=apstrSearchExecFlg%>" />
	<input type="hidden" name="hidSearchClickFlg" id="hidSearchClickFlg" value="<%=Request("hidSearchClickFlg")%>" />

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= agintDefault_FcMode %>" />
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>" />
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>" />
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= agstrDefault_KitenDay %>" />
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= 9 %>" />
    <input type="hidden" id="hidSearchFcMode"              name="hidSearchFcMode"         value="<%=agintDefault_FcMode%>" />
	<input type="hidden" id="hidSearchLogonKigyoCd"        name="hidSearchLogonKigyoCd"   value="<%=aplngLogonKigyoCd%>" />
	<input type="hidden" id="hidSearchLogonUserId"         name="hidSearchLogonUserId"    value="<%=apstrLogonUserId%>" />
	<input type="hidden" id="hidSearchDebugMode"           name="hidSearchDebugMode"      value="<%=agblnDegugMode%>" />

</form>
