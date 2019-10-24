<%
'************************************************************************
'*	ファイル名		: kensaku_tablet_smartphone.asp
'*	機能概要		: 食材検索画面（明細検索）
'*	備考			:
'*  更新履歴        : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
<%
Sub cfSearhSyokuzai_KensakuHtml()
'************************************************************************
'*	関数名			: Function cfSearhSyokuzai_KensakuHtml()
'*	機能概要		: 食材検索画面（明細行追加画面）を表示
'*	引数			: xKigyoCode	   : 企業CD
'*					: xTenpoCodeId	   : 店舗CDをvalueに持つ部品のID
'*					: xShiiresakiId	   : 仕入先CDをvalueに持つ部品のID
'*					: xShiireDateId	   : 仕入日をvalueに持つ部品のID
'*					: xJsFunction	   : 選択時に呼び出すJavaScript関数
'*					: xDivIdReturnPage : 戻る押下時の遷移先DivのID
'*	備考			:
'*  更新履歴        : Rev 14. 3. 6 新規作成 by安田
'************************************************************************

	Dim xIdx
	Dim xMaxCount			'データ表示件数
	Dim xWidth
'	Dim apintKoushinFlg
'	
'	If apTankaHensyuFlg Then
'		apintKoushinFlg = 0
'	Else
'		apintKoushinFlg = 1
'	End If
%>
	<%'ｽﾏｰﾄﾌｫﾝ
	If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
		xWidth = "98%"
	'ﾀﾌﾞﾚｯﾄ
	Else
		xWidth = "600px"
	End If%>
<div id="divSearchPage_Syokuzai" class="slide">
	<form id="frmSyokuzaiSearch">
	<%'ヘッダ部%>
	<div class="global-header">
	<table width="<% = xWidth%>" style="margin-left: auto; margin-right: auto;">
		<tr>
			<td align="left">
				<table>
				<tr>
					<td>
					<%'ｽﾏｰﾄﾌｫﾝ
					If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then%>
						<div id="divSearchSyokuzai_ReturnBtn" style="width:70px; height:36px; position:relative; top:0px; left:0px;">
						<canvas id="canvasSearchSyokuzai_ReturnBtn" width="70px" height="36px"></canvas>
						<font id="fontSearchSyokuzai_ReturnBtn" class="arrowBtn" onclick="asjClearSubWin_Return();">戻　る</font>
						<script>
						<!--
						cfArrowBoxFill("canvasSearchSyokuzai_ReturnBtn", 70, 36, 9, 4, "left");
						cfArrowBoxStroke("canvasSearchSyokuzai_ReturnBtn", 70, 36, 9, 4, "left", "dimgray");
						-->
						</script>
						</div>
					<%'ﾀﾌﾞﾚｯﾄ
					Else%>
						<div id="divSearchSyokuzai_ReturnBtn" style="width:80px; height:48px; position:relative; top:0px; left:0px;">
						<canvas id="canvasSearchSyokuzai_ReturnBtn" width="80px" height="48px"></canvas>
						<font id="fontSearchSyokuzai_ReturnBtn" class="arrowBtn" onclick="asjClearSubWin_Return();">戻　る</font>
						<script>
						<!--
						cfArrowBoxFill("canvasSearchSyokuzai_ReturnBtn", 80, 48, 16, 4, "left");
						cfArrowBoxStroke("canvasSearchSyokuzai_ReturnBtn", 80, 48, 16, 4, "left", "dimgray");
						-->
						</script>
						</div>
					<%End If%>
					</td>
				</tr>
				</table>
			</td>
		</tr>
		</table>
	</div>
	
	<%'メイン部%>
	<div class="global-main">
		
		<%'検索部%>
		<div id="divSearchSyokuzai_KensakuBlock">
			<form name="frmSearchSyokuzai">
				<table class="tbl_radius tbl_shadow tbl_border" width="<% = xWidth%>" style="margin-left: auto; margin-right: auto;">
				<tr class="cell_searchtitle">
					<td width="100%" colspan="2">
						検索条件
					</td>
				</tr>
				<tr>
					<td class="cell_header" width="25%">表示件数</td>
					<td class="cell_field" width="*">
						<table>
						<tr>
							<td style="width:80px">
								<select id="sel_MaxCount" name="sel_MaxCount" style="width:100%">
								<% For xIdx = 0 To UBound(aparrMaxCount) %>
									<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>>
											<% = aparrMaxCount(xIdx) %></option>
								<% Next %>
								</select>
							</td>
							<td width="25px" align="left">件
							</td>
						</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td class="cell_header">大分類</td>
					<td class="cell_field">
						<table width="100%">
						<tr>
							<td>
								<select id="idDaiBunruiSelector" name="selDaiBunruiList" style="width:100%">
								</select>
								<input type="hidden" id="idDaiBunruiSelector_FlagNoSelect"		value="2">
								<input type="hidden" id="idDaiBunruiSelector_IdKigyoSelect"		value="idKigyoSelector">
							</td>
						</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td class="cell_header">中分類</td>
					<td class="cell_field">
						<table width="100%">
						<tr>
							<td>
								<select id="idChuBunruiSelector" name="idChuBunruiList" style="width:100%">
								</select>
								<input type="hidden" id="idChuBunruiSelector_FlagNoSelect"		value="2">
								<input type="hidden" id="idChuBunruiSelector_IdKigyoSelect"		value="idKigyoSelector">
								<input type="hidden" id="idChuBunruiSelector_IdDaiBunrui"		value="idDaiBunruiSelector">
							</td>
						</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td class="cell_header">コード</td>
					<td class="cell_field">
						<table>
						<tr>
							<td width="100%">
								<span style="width:150px;">
									<textarea name="txtSyokuzaiCode" id="txtSyokuzaiCode" rows="3" style="display:none;width:100px; ime-mode:disabled;"></textarea>
									<input type="text" name="txtSyokuzaiCode_From" id="txtSyokuzaiCode_From" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
								</span>
								<span style="vertical-align: top;">
									&nbsp;～&nbsp;
									<input type="text" name="txtSyokuzaiCode_To" id="txtSyokuzaiCode_To" value="" maxlength="13" style="width:140px; ime-mode:disabled;vertical-align: top;">
								</span><br>
								<input type="radio" value="0" name="rdoShokuzai" id="rdoShokuzai_0">
								<label for="rdoShokuzai_0">値指定</label>
								<input type="radio" value="1" name="rdoShokuzai" id="rdoShokuzai_1">
								<label for="rdoShokuzai_1">複数指定</label>
								<input type="radio" value="2" name="rdoShokuzai" id="rdoShokuzai_2">
								<label for="rdoShokuzai_2">前方一致</label>			
								<input type="radio" value="3" name="rdoShokuzai" id="rdoShokuzai_3">
								<label for="rdoShokuzai_3">範囲指定</label>	
							</td>
						</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td class="cell_header">名称</td>
					<td class="cell_field">
						<table width="100%">
						<tr>
							<td width="20px" align="center">＊</td>
							<td width="*"><input id="txtSyokuzaiNm" name="txtSyokuzaiNm" type="text" style="width:100%" value="" /></td>
							<td width="20px" align="center">＊</td>
						</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td class="cell_header">規格</td>
					<td class="cell_field">
						<table width="100%">
						<tr>
							<td width="20px" align="center">＊</td>
							<td width="*"><input type="text" name="txtKikaku" id="txtKikaku" value="" maxlength="20" style="width:100%; ime-mode:disabled;">	</td>
							<td width="20px" align="center">＊</td>
						</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td class="cell_header">取扱</td>
					<td class="cell_field">
						<table width="100%">
						<tr>
							<td>
								<input type="radio" value="0" name="rdoToriatukaiSyokuzai" id="rdoToriatukaiSyokuzai_0" checked>
								<label for="rdoToriatukaiSyokuzai_0">取扱中</label>
								<input type="radio" value="1" name="rdoToriatukaiSyokuzai" id="rdoToriatukaiSyokuzai_1">
								<label for="rdoToriatukaiSyokuzai_1">全て</label>
								<input type="radio" value="2" name="rdoToriatukaiSyokuzai" id="rdoToriatukaiSyokuzai_2">
								<label for="rdoToriatukaiSyokuzai_2">取扱終了</label>
							</td>
						</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td class="cell_header">配送ﾊﾟﾀｰﾝ</td>
					<td class="cell_field">
						<table width="100%">
						<tr>
							<td>
								<select id="idShiiresakiHaisouPatternSelectorLayer" name="selShiiresakiHaisouPattern_Layer" class="sel_100per">
								</select>
								<input type="hidden" id="idShiiresakiHaisouPatternSelectorLayer_InitValue"         value="0">
								<input type="hidden" id="idShiiresakiHaisouPatternSelectorLayer_FlagNoSelect"      value="1">
								<input type="hidden" id="idShiiresakiHaisouPatternSelectorLayer_ValueType"         value="<% = 100 %>">
								<input type="hidden" id="idShiiresakiHaisouPatternSelectorLayer_IdKigyoSelect"     value="idKigyoSelector">
								<input type="hidden" id="idShiiresakiHaisouPatternSelectorLayer_SpecialValueType"  value="1">
							</td>
						</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td class="cell_header">オーダーブック</td>
					<td class="cell_field">
						<table width="100%">
						<tr>
							<td>
								<input type="radio" value="0" name="rdoOrderBookTouroku" id="rdoOrderBookTouroku_0" checked>
								<label for="rdoOrderBookTouroku_0">全て</label>
								<input type="radio" value="1" name="rdoOrderBookTouroku" id="rdoOrderBookTouroku_1">
								<label for="rdoOrderBookTouroku_1">登録済</label>
							</td>
						</tr>
						</table>
					</td>
				</tr>
				<tr class="cell_searchtitle">
					<td width="100%" colspan="2" align="right" style="padding:5 5 5 5;">
						<table>
						<tr>
							<td>
								<table id="tblSearchSyokuzai_ResetBtn" width="100px" class="tblResetBtn" onclick="asjClearSubWin();">
								<tr>
									<td>クリア</td>
								</tr>
								</table>
							</td>
							<td>
								<table id="tblSearchSyokuzai_SearchBtn" width="100px" class="tblSearchBtn img_button" name="imgSubSearch"  >
								<tr>
									<td><img src="../../common/ajax/images/megane.png"></td>
									<td>検　索</td>
								</tr>
								</table>
							</td>
						</tr>
						</table>
					</td>
				</tr>
				</table>
			</form>
		</div>
		
		<%
		'--------------------------------------------------
		' メッセージ表示部
		'--------------------------------------------------
		Call asCreateHtml_Common_Message_Layer
		%>
		
		<%'明細部%>
		<div id="divDummyMeisaiLayer" style="margin-top:10px;">
			
		</div>
		
		<!--仕入単価/店舗単価編集Flg-->
		<input type="hidden" name="hidTankaHensyuJoken"  value="<%'= apintKoushinFlg %>">
		<!--選択企業CD-->
		<input type="hidden" name="hidSentakuKigyoCd"  value="<%'= xKigyoCode %>">
	</div>
	</form>
</div>
<%
End Sub
%>

