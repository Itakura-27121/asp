<!-- Rev24.06.17 meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai() 
'*  機能概要	: 明細画面のHTMLを出力する
'*  引数		: 無し
'*  備考		:
'*  更新履歴    : Rev 11.7.24  新規作成 by 鈴木
'*              : Rev 12.4.16  タブレット端末での表示に対応 by 鈴木
'*              : Rev 13.9.24  項目選択ダウンロード対応 by 成尾
'*  			: Rev 13.10.31 画像ファイル名 取得方法変更 by tamura
'*				: Rev 16.11.16 No.16_037 国分商品検索画面改修(登録日/発売日/ﾘﾆｭｰｱﾙ日/終売日/価格改定日の追加) by 藤本 
'*  			: Rev 17.11.13 No.17_065 商品情報検索システム改修_2次 by 矢俣
'*              : Rev 19.1.7  No.18_050 国分様商品情報検索機能改修(s-892) by 松尾み
'*              : Rev 22.7.7   V2A9-301 iOS15・iPadOS15対応 by 中間
'*              : Rev 23.2.22   V2A9-419 ios16-android12対応 by メーダーヴィ
'*  			: Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'************************************************************************	
	
	'-------------------------------------------------------
	' メッセージ表示部のHTML出力
	'-------------------------------------------------------
	Call asCreateHtml_Common_Message()
	
	
	'-------------------------------------------------------
	' ページヘッダ出力
	'-------------------------------------------------------
	Call asCreateHtml_Meisai_PageHeaderFooter()
		
	
	'-------------------------------------------------------
	'Ajax処理関連のHTML出力
	'-------------------------------------------------------
	Call asCreateHtml_Common_AjaxWait()
	
	
	'-------------------------------------------------------
	' 明細区分別のHTMLを出力
	'-------------------------------------------------------
	Select Case CInt(Trim(CStr(Request("hidMeisaiKubun"))))
		Case P_CON_MEISAI_KUBUN_SHOHIN
			Call asCreateHtml_Meisai_Shohin()
		Case P_CON_MEISAI_KUBUN_MAKER, P_CON_MEISAI_KUBUN_MAKER_KOKUBU
			Call asCreateHtml_Meisai_Maker()
		Case P_CON_MEISAI_KUBUN_CATEGORY
			Call asCreateHtml_Meisai_Category()
	End Select
	
	'-------------------------------------------------------
	' 各種レイヤーHTMLを出力
	'-------------------------------------------------------
	Call asCreateHtml_ShohinInfoLayer()			'商品情報レイヤー
	Call asCreateHtml_ToriatsukaiInfoLayer()	'取扱情報レイヤー
	Call asCreateHtml_HanbaiJissekiLayer()		'販売実績レイヤー
	Call asCreateHtml_DownloadLayer()			'ダウンロードレイヤー
	Call asCreateHtml_SelectDownloadLayer()     '項目選択ダウンロードレイヤー	
	
End Sub
%>


<%
Sub asCreateHtml_Meisai_PageHeaderFooter()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai_PageHeader() 
'*  版数		: 001
'*  機能概要	: 明細画面のHTMLを出力する(ページヘッダ・フッタ)
'*  備考		:
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'*  			: Rev 17.11.13 No.17_065 商品情報検索システム改修_2次 by 矢俣
'************************************************************************
Dim xIdx
%>
<table style="width:900px;margin-top:10px;" >
<colgroup>
	<col width="80px">
	<col width="170px">    
	<col width="100px">
	<col width="60px">
	<col width="60px">
	<col width="60px">
	<col width="170px">
	<col width="190px">
</colgroup>
<tr>
    <td class="cell_left" nowrap>
    	<input type="image" src="<%= G_CON_IMG_BTN_SUB_RETURN%>" alt="戻る" class="img_button">
    </td>
    <td style="white-space: nowrap;">
        (1つ前の条件入力画面に戻る)
    </td>
	<td class="cell_right">
		<%If (apMeisai_PageCnt <> 1) And (apMeisai_CurrentPage <> 1) Then%>
		<input type="image" src="<%= P_CON_IMG_BUTTON_PAGE_FIRST%>" alt="最初のページ" class="img_button">
		<%End If%>
	</td>
	<td class="cell_center">
		<%If (apMeisai_PageCnt <> 1) And (apMeisai_CurrentPage <> 1) Then%>
		<input type="image" src="<%= P_CON_IMG_BUTTON_PAGE_PREV%>" alt="前のデータ" class="img_button">
		<%End If%>
	</td>
	<td class="cell_center">
		<%If apMeisai_PageCnt <> 1 Then%>
		<select id="idSelectMeisaiPage" onchange="afMovePage(this.value);">
			<%For xIdx = 1 To apMeisai_PageCnt%>
			<option value="<%= xIdx%>" <%= cfCompareToSelected(apMeisai_CurrentPage, xIdx)%>><%= xIdx%></option>
			<%Next%>
		</select>
		<%End If%>
	</td>
	<td class="cell_center">
		<%If (apMeisai_PageCnt <> 1) And (apMeisai_CurrentPage <> apMeisai_PageCnt) Then%>
		<input type="image" src="<%= P_CON_IMG_BUTTON_PAGE_NEXT%>" alt="次のデータ" class="img_button">
		<%End If%>
	</td>
	<td class="cell_left">
		<%If (apMeisai_PageCnt <> 1) And (apMeisai_CurrentPage <> apMeisai_PageCnt) Then%>
		<input type="image" src="<%= P_CON_IMG_BUTTON_PAGE_LAST%>" alt="最後のページ" class="img_button">
		<%End If%>
	</td>
	<td class="cell_right">
		件数：<%= apMeisai_MeisaiCount%>件(<%= apMeisai_PageCnt%>ぺージ)
	</td>
</tr>
</table>
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai_Shohin()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai_Shohin() 
'*  版数		: 001
'*  機能概要	: 明細画面のHTMLを出力する(商品一覧)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.7.24  新規作成 by 鈴木
'*              : Rev 13.8.8  国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'*  			: Rev13.10.31 画像ファイル名 取得方法変更 by tamura
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'*				: Rev 16.11.16 No.16_037 国分商品検索画面改修(登録日/発売日/ﾘﾆｭｰｱﾙ日/終売日/価格改定日の追加) by 藤本 
'*              : Rev 17.10.5 No.17_050 ｵｰﾌﾟﾝ価格表示対応 by 松尾
'*  			: Rev 17.11.13 No.17_065 商品情報検索システム改修_2次 by 矢俣
'************************************************************************
	Dim xClass
	Dim xIdx
%>

<%'商品情報部%>
<div class="LargeSegmentBlock FullWidth">
	<%'ヘッダ + 表示切替ボタン%>
	<div class="LargeSegmentTitleHeader">
		<table width="100%">
		<tr>
			<td class="cell_left">
				商品一覧
			</td>
			<td class="cell_right">
				<input type="image" src="<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>" class="LargeSegmentToggleButton img_button" alt="商品一覧の表示を切り替えます">
			</td>
		</tr>
		</table>
	</div>
	<%'表示切替領域%>
	<div id="idLargeSegmentToggleBlock_ShnMeisai" class="LargeSegmentToggleBlock">
		<%'見出し%>
		<div class="LargeSegmentMidashi">
			<%Call asCreateHtml_Meisai_Midashi("商品")%>
		</div>
		<%'商品情報明細%>
		<% If Trim(CStr(Request("hidWithImage"))) = "1" Then %>
		<%'画像あり%>
		<%For xIdx = 0 To UBound(apMeisai_InfoTbl,2)%>
		<div class="ShohinMeisaiBlock_<%If xIdx Mod 2 = 1 Then%>Odd<%Else%>Even<%End If%>">
			<table width="100%">
			<colgroup>
				<col width="6%">
				<col width="6%">
				<col width="7%">
				<col width="30%">
				<col width="*">
			</colgroup>
			<tr>
                <%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_NOTHINGDATA_FLAG, xIdx) <> "1" Then %>
                <%'通常明細行 %>
				<td height="100%">
					<table height="100%">
					<tr height="30%">
						<td>&nbsp;</td>
					</tr>
					<tr height="*">
						<td>
							<input type="checkbox" class="MeisaiCheckBox" id="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>" <%= cfCompareToChecked(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_SELECTED_FLAG, xIdx), "1")%>>
							<label for="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>．</label>
						</td>
					</tr>
					<%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_END_SALE_FLAG, xIdx) = 1 Then%>
					<tr height="10%">
						<td>
							<span style="color:red;">終売</span>
						</td>
					</tr>
					<%End If%>
					<tr height="30%">
						<td>
                            <%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_IMG_CAUTION_PASS, xIdx) <> "" Then%>
							    <img src="<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_IMG_CAUTION_PASS, xIdx)%>">
                            <%End If%>
						</td>
					</tr>
					</table>
				</td>
				<td>
					<% = apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_PBSHN_FLAG, xIdx) %>
				</td>
				<td>
					<%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_IMAGE_FILE_NAME, xIdx) <> "" Then%>
					<img src="<%= P_CON_IMAGE_ALIAS & apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_IMAGE_FILE_NAME, xIdx)%>" onError="this.src='<%= G_CON_IMG_ICON_NOIMAGE%>'" class="ShohinImage">
					<%Else%>
					<img src="<%= G_CON_IMG_ICON_NOIMAGE%>" class="ShohinImage">
					<%End If%>
				</td>
				<td>
					<table width="100%">
					<tr height="20px">
						<td colspan="2">
							<span name="linkMeisaiShohinName" id="linkMeisaiShohinName_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>" class="ShohinMeisaiName forLinkText">
								<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_NAME, xIdx)%>&nbsp;
							</span>
						</td>
					</tr>
					<tr height="20px">
						<td width="50%">
							規格：<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KIKAKU, xIdx)%>
						</td>
						<td width="50%">
							入数：<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_IRISU, xIdx)%>
						</td>
					</tr>
					<tr height="20px">
						<td colspan="2">
							メーカー名：
							<%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MAKER_FLAG, xIdx) = "1" Then%>
							<span class="CategoryMeisaiName forLinkText" onclick="afShohinMeisai_JyokenKokubuMaker('<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MAKER_CODE, xIdx)%>');"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MAKER_NAME, xIdx)%>&nbsp;</span>
							<%Else%>
							<span class="CategoryMeisaiName forLinkText" onclick="afShohinMeisai_JyokenJanMaker('<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JAN_MAKER_CODE, xIdx)%>');"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JAN_MAKER_NAME, xIdx)%>&nbsp;</span>
							<%End If%>
						</td>
					</tr>
					</table>
				</td>
				<td>
					<table width="100%">
					<tr height="20px">
						<td width="38%">
							JANコード：<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JAN_CODE, xIdx)%>
						</td>
						<td width="30%">
							<%If SESSION("PROCID") = P_CON_PGID_SSO Then%>
							<%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KK_CODE, xIdx) = "" Then%>
							KKコード：<span style="color:red;">取扱無し</span>
							<%Else%>
							KKコード：<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KK_CODE, xIdx)%>
							<%End If%>
							<%End If%>
						</td>
                        <td width="*">
                            JIコード：<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JI_CODE, xIdx)%>
                        </td>

					</tr>
					<tr height="20px">
						<td colspan="2">
                            <%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_NOTHINGDATA_FLAG, xIdx) <> "1" Then %>
							カテゴリ：<span class="CategoryMeisaiName forLinkText" onclick="afShohinMeisai_JyokenCategory('<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_CATEGORY_CODE_DAI, xIdx)%>','<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_CATEGORY_CODE_CHU, xIdx)%>','<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_CATEGORY_CODE_SHO, xIdx)%>');"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_CATEGORY, xIdx)%></span>
                            <%End If %>
						</td>
                        <td colspan="1" nowrap>
                            メーカー商品コード：<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MAKER_PRODUCT_CODE, xIdx)%>
                        </td>
					</tr>
					<tr height="20px">
						<td colspan="2">
							<%If SESSION("PROCID") = P_CON_PGID_SSO Then%>
							    取扱(会計単位)：
							    <%Select Case apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KAIKEI_FLAG, xIdx)%>
							    <%Case "0"%>
							        <span style="color:red;">無</span>
							    <%Case "1"%>
							        <%If Session("KokubuGroupType") = P_CON_KOKUBU_GROUPTYPE_GROUPOUT Then%>
							            <span style="color:red;">未</span>
							        <%Else%>
							            <span name="linkToriatsukaiInfo" id="linkToriatsukaiInfo_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>" class="forLinkText" style="color:red;">未</span>
							        <%End If%>
							    <%Case "2"%>
                                    <%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_DELETE_FLAG, xIdx) = "2" Then%>
                                        <%If Session("KokubuGroupType") = P_CON_KOKUBU_GROUPTYPE_GROUPOUT Then%>
							                <span style="color:red;">消</span>
							            <%Else%>
							                <span name="linkToriatsukaiInfo" id="linkToriatsukaiInfo_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>" class="forLinkText" style="color:red;">消</span>
							            <%End If%>
                                    <%Else%>
							            <%If Session("KokubuGroupType") = P_CON_KOKUBU_GROUPTYPE_GROUPOUT Then%>
							                <span>有</span>
							            <%Else%>
							                <span name="linkToriatsukaiInfo" id="linkToriatsukaiInfo_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>" class="forLinkText">有</span>
							            <%End If%>
                                    <%End If%>
							    <%End Select%>
							<%End If%>
							<%If cfNullToDefault(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_SHIIRETANKA, xIdx), "") <> "" Then%>
							　   <span style="display: inline-block;line-height:20px;">仕入単価：
                                 <%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_DELETE_FLAG, xIdx) <> "2" Then%>
                                    <% = Cstr(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_SHIIRETANKA, xIdx)) %>
                                 <%End If%>
							　   </span>
							<%End If%>
							<%If cfNullToDefault(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KOURITANKA, xIdx), "") <> "" Then%>
							　   <span style="display: inline-block;line-height:20px;">小売単価：
                                 <%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_DELETE_FLAG, xIdx) <> "2" Then%>
                                    <% = Cstr(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KOURITANKA, xIdx)) %>
                                 <%End If%>
							　   </span>
							<%End If%>
						</td>
					</tr>
					</table>
				</td>
                <%Else %>
                <%'該当無し行 %>
				<td height="100%">
					<table height="100%">
					<tr height="30%">
						<td>&nbsp;</td>
					</tr>
					<tr height="*">
						<td>
                            <input type="checkbox" style="visibility:hidden">
							<label for="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>．</label>
						</td>
					</tr>
					<tr height="30%">
						<td>
						</td>
					</tr>
					</table>
				</td>
				<td></td>
				<td></td>
				<td> 該当無し</td>
				<td>
					<table width="100%">
					<tr height="20px">
						<td width="38%">
							JANコード：<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JAN_CODE, xIdx)%>
						</td>
						<td width="30%">
							<%If SESSION("PROCID") = P_CON_PGID_SSO Then%>
							KKコード：<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KK_CODE, xIdx)%>
							<%End If%>
						</td>
                        <td width="*">
                            JIコード：<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JI_CODE, xIdx)%>
                        </td>
					</tr>
					<tr height="20px">
						<td colspan="2">
						</td>
                        <td colspan="1" nowrap>
                            メーカー商品コード：<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MAKER_PRODUCT_CODE, xIdx)%>
                        </td>
					</tr>
					<tr height="20px">
						<td colspan="2">
						</td>
					</tr>
					</table>
				</td>                
                <%End If %>
			</tr>
			</table>
		</div>
		<%'hidden情報%>
		<input type="hidden" id="hidJICode_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>" value="<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JI_CODE, xIdx)%>">
		<%Next%>
		<% Else %>
		<%'画像なし%>
		<div class="scroll-wrapper" style="overflow-x: scroll;">
		<table class="tbl_radius tbl_shadow tbl_border">
		<tr>
			<td nowrap class="cell_header cell_center">&nbsp;</td>
			<%If SESSION("PROCID") = P_CON_PGID_SSO Then%>
			<td nowrap class="cell_header cell_center">取扱</td>
			<%End If%>
			<td nowrap class="cell_header cell_center">PB</td>
			<td nowrap class="cell_header cell_center">メーカー名</td>
			<td nowrap class="cell_header cell_center">JANコード</td>
			<%If SESSION("PROCID") = P_CON_PGID_SSO Then%>
			<td nowrap class="cell_header cell_center">KKコード</td>
			<%End If%>
            <td nowrap class="cell_header cell_center">JIコード</td>
			<td nowrap class="cell_header cell_center">商品名称</td>
			<td nowrap class="cell_header cell_center">規格</td>
			<td nowrap class="cell_header cell_center">入数</td>
			<td nowrap class="cell_header cell_center">仕入単価</td>
			<td nowrap class="cell_header cell_center">小売単価</td>
			<td nowrap class="cell_header cell_center">カテゴリ</td>
            <td nowrap class="cell_header cell_center">メーカー商品コード</td>
            <td nowrap class="cell_header cell_center">登録日</td>
            <td nowrap class="cell_header cell_center">発売日</td>
            <td nowrap class="cell_header cell_center">ﾘﾆｭｰｱﾙ日</td>
            <td nowrap class="cell_header cell_center">終売日</td>
            <td nowrap class="cell_header cell_center">価格改定日</td>
            <td nowrap class="cell_header cell_center">更新日</td>
		</tr>
		<%For xIdx = 0 To UBound(apMeisai_InfoTbl,2)
			xClass = cfIIf(xIdx Mod 2 = 1, "ShohinMeisaiBlock_Odd", "ShohinMeisaiBlock_Even")
		%>
		<tr>
            <%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_NOTHINGDATA_FLAG, xIdx) <> "1" Then %>
			<td nowrap class="cell_field <% = xClass %> cell_left">
				<table height="100%">
				<tr>
					<td nowrap>
						<input type="checkbox" class="MeisaiCheckBox" id="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>" <%= cfCompareToChecked(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_SELECTED_FLAG, xIdx), "1")%>>
                        <label for="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>．</label>
					</td>
					<%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_END_SALE_FLAG, xIdx) = 1 Then%>
					<td nowrap>
						<span style="color:red;">終売</span>
					</td>
					<%End If%>
					<td nowrap>
                        <%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_IMG_CAUTION_PASS, xIdx) <> "" Then%>
						    <img src="<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_IMG_CAUTION_PASS, xIdx)%>">
                        <%End If%>
					</td>
				</tr>
				</table>
			</td>
			<%If SESSION("PROCID") = P_CON_PGID_SSO Then%>
			<td nowrap class="cell_field <% = xClass %> cell_center">
				<%Select Case apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KAIKEI_FLAG, xIdx)%>
				<%Case "0"%>
				    <span style="color:red;">無</span>
				<%Case "1"%>
				    <%If Session("KokubuGroupType") = P_CON_KOKUBU_GROUPTYPE_GROUPOUT Then%>
				        <span style="color:red;">未</span>
				    <%Else%>
				        <span name="linkToriatsukaiInfo" id="linkToriatsukaiInfo_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>" class="forLinkText" style="color:red;">未</span>
				    <%End If%>
				<%Case "2"%>
                    <%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_DELETE_FLAG, xIdx) = "2" Then%>
                        <%If Session("KokubuGroupType") = P_CON_KOKUBU_GROUPTYPE_GROUPOUT Then%>
				    	    <span style="color:red;">消</span>
				    	<%Else%>
				    		<span name="linkToriatsukaiInfo" id="linkToriatsukaiInfo_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>" class="forLinkText" style="color:red;">消</span>
				    	<%End If%>
                    <%Else%>
				        <%If Session("KokubuGroupType") = P_CON_KOKUBU_GROUPTYPE_GROUPOUT Then%>
				            <span>有</span>
				        <%Else%>
				            <span name="linkToriatsukaiInfo" id="linkToriatsukaiInfo_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>" class="forLinkText">有</span>
                        <%End If%>
				    <%End If%>
				<%End Select%>
			</td>
			<%End If%>
			<td nowrap class="cell_field <% = xClass %> cell_left">
				<% = apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_PBSHN_FLAG, xIdx) %>
			</td>
			<td nowrap class="cell_field <% = xClass %> cell_left">
				<%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MAKER_FLAG, xIdx) = "1" Then%>
				<span class="CategoryMeisaiName forLinkText" onclick="afShohinMeisai_JyokenKokubuMaker('<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MAKER_CODE, xIdx)%>');"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MAKER_NAME, xIdx)%>&nbsp;</span>
				<%Else%>
				<span class="CategoryMeisaiName forLinkText" onclick="afShohinMeisai_JyokenJanMaker('<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JAN_MAKER_CODE, xIdx)%>');"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JAN_MAKER_NAME, xIdx)%>&nbsp;</span>
				<%End If%>
			</td>
			<td nowrap class="cell_field <% = xClass %> cell_left">
				<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JAN_CODE, xIdx)%>
			</td>
			<%If SESSION("PROCID") = P_CON_PGID_SSO Then%>
			<td nowrap class="cell_field <% = xClass %> cell_left">
				<%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KK_CODE, xIdx) = "" Then%>
				<span style="color:red;">取扱無し</span>
				<%Else%>
				<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KK_CODE, xIdx)%>
				<%End If%>
			</td>
			<%End If%>
            <td nowrap class="cell_field <% = xClass %> cell_left">
                <%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JI_CODE, xIdx)%>
            </td>
			<td nowrap class="cell_field <% = xClass %> cell_left">
				<span name="linkMeisaiShohinName" id="linkMeisaiShohinName_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>" class="ShohinMeisaiName forLinkText">
					<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_NAME, xIdx)%>&nbsp;
				</span>
				<%'hidden情報%>
				<input type="hidden" id="hidJICode_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>" value="<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JI_CODE, xIdx)%>">
			</td>
			<td nowrap class="cell_field <% = xClass %> cell_left">
				<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KIKAKU, xIdx)%>
			</td>
			<td nowrap class="cell_field <% = xClass %> cell_right">
				<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_IRISU, xIdx)%>
			</td>
			<td nowrap class="cell_field <% = xClass %> cell_right">
				<%If cfNullToDefault(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_SHIIRETANKA, xIdx), "") <> "" Then%>
                    <%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_DELETE_FLAG, xIdx) <> "2" Then%>
				        <% = Cstr(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_SHIIRETANKA, xIdx)) %>
                    <%End If%>
				<%End If%>
			</td>
			<td nowrap class="cell_field <% = xClass %> cell_right">
				<%If cfNullToDefault(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KOURITANKA, xIdx), "") <> "" Then%>
                    <%If apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_DELETE_FLAG, xIdx) <> "2" Then%>
				        <% = Cstr(apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KOURITANKA, xIdx)) %>
                    <%End If%>
				<%End If%>
			</td>
			<td nowrap class="cell_field <% = xClass %> cell_left">
				<span class="CategoryMeisaiName forLinkText" onclick="afShohinMeisai_JyokenCategory('<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_CATEGORY_CODE_DAI, xIdx)%>','<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_CATEGORY_CODE_CHU, xIdx)%>','<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_CATEGORY_CODE_SHO, xIdx)%>');"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_CATEGORY, xIdx)%></span>
			</td>
            <td nowrap class="cell_field <% = xClass %> cell_left">
                <%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MAKER_PRODUCT_CODE, xIdx)%>
            </td>
            <td nowrap class="cell_field <% = xClass %> cell_left">
                <%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_TOUROKU_DATE, xIdx)%>
            </td>            <td nowrap class="cell_field <% = xClass %> cell_left">
                <%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_HATSUBAI_DATE, xIdx)%>
            </td>            <td nowrap class="cell_field <% = xClass %> cell_left">
                <%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_RENEWAL_DATE, xIdx)%>
            </td>            <td nowrap class="cell_field <% = xClass %> cell_left">
                <%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_SYUBAI_DATE, xIdx)%>
            </td>            <td nowrap class="cell_field <% = xClass %> cell_left">
                <%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KAKAKU_KAITEI_DATE, xIdx)%>
            </td>            <td nowrap class="cell_field <% = xClass %> cell_left">
                <%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KOSHIN_DATE_LAST, xIdx)%>
            </td>
            <%Else %>
			<td nowrap class="cell_field <% = xClass %> cell_left">
				<table height="100%">
				<tr>
					<td nowrap>
                        <input type="checkbox" style="visibility:hidden">
                        <label for="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>"><%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>．</label>
					</td>
				</tr>
				</table>
			</td>
			<%If SESSION("PROCID") = P_CON_PGID_SSO Then%>
			<td nowrap class="cell_field <% = xClass %> cell_center"></td>
			<%End If%>
			<td nowrap class="cell_field <% = xClass %> cell_left"></td>
			<td nowrap class="cell_field <% = xClass %> cell_left"></td>
			<td nowrap class="cell_field <% = xClass %> cell_left">
				<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JAN_CODE, xIdx)%>
			</td>
			<%If SESSION("PROCID") = P_CON_PGID_SSO Then%>
			<td nowrap class="cell_field <% = xClass %> cell_left">
				<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_KK_CODE, xIdx)%>
			</td>
			<%End If%>
            <td nowrap class="cell_field <% = xClass %> cell_left">
                <%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JI_CODE, xIdx)%>
            </td>
			<td nowrap class="cell_field <% = xClass %> cell_left">
                該当無し
				<%'hidden情報%>
				<input type="hidden" id="hidJICode_<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_ORDER, xIdx)%>" value="<%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_JI_CODE, xIdx)%>">
			</td>
			<td nowrap class="cell_field <% = xClass %> cell_left"></td>
			<td nowrap class="cell_field <% = xClass %> cell_right"></td>
			<td nowrap class="cell_field <% = xClass %> cell_right"></td>
			<td nowrap class="cell_field <% = xClass %> cell_right"></td>
			<td nowrap class="cell_field <% = xClass %> cell_left"></td>
            <td nowrap class="cell_field <% = xClass %> cell_left">
                <%= apMeisai_InfoTbl(P_CON_MEISAI_SHOHIN_MAKER_PRODUCT_CODE, xIdx)%>
            </td>
			<td nowrap class="cell_field <% = xClass %> cell_left"></td>
			<td nowrap class="cell_field <% = xClass %> cell_left"></td>
			<td nowrap class="cell_field <% = xClass %> cell_left"></td>
			<td nowrap class="cell_field <% = xClass %> cell_left"></td>
			<td nowrap class="cell_field <% = xClass %> cell_left"></td>
			<td nowrap class="cell_field <% = xClass %> cell_left"></td>
            <%End If %>
		</tr>
		<%Next%>
		</table>
		</div>
		<% End If %>
	</div>
</div>

<div style="height:3em">
    <%Call asCreateHtml_Meisai_PageHeaderFooter() %>
</div>

<div style="display: grid; grid-template-columns: 1fr 1fr 1fr;">
    <%'ページ情報部%>
    <div class="LargeSegmentBlock HalfWidth" style="float:left; margin-bottom:5px;">
	    <%Call asCreateHtml_Meisai_PageInfo()%>
    </div>
    <%'選択済商品部%>
    <div class="LargeSegmentBlock HalfWidth" style="float:left; margin-bottom:5px;">
	    <%Call asCreateHtml_Meisai_SelectedList("商品")%>
    </div>
</div>
<div style="clear:both;">
</div>
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai_Maker()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai_Maker() 
'*  版数		: 001
'*  機能概要	: 明細画面のHTMLを出力する(メーカー/国分メーカー一覧)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
%>
<div style="display: grid; grid-template-columns: 1fr 1fr 1fr;">
    <div class="HalfWidth" style="float:left; margin-top:8px;">
	    <%'見出し%>
	    <div class="LargeSegmentMidashi">
		    <%
		    If CInt(Trim(CStr(Request("hidMeisaiKubun")))) = P_CON_MEISAI_KUBUN_MAKER Then
			    Call asCreateHtml_Meisai_Midashi("JANメーカー")
		    Else
			    Call asCreateHtml_Meisai_Midashi("メーカー")
		    End If
		    %>
	    </div>
	    <%'メーカー明細%>
	    <div class="ShohinMeisaiBlock_Even">
		    <table width="98%">
		    <tr>
			    <td width="100%" style="text-align:right;">商品数</td>
		    </tr>
		    </table>
	    </div>
	    <%For xIdx = 0 To UBound(apMeisai_InfoTbl,2)%>
	    <div class="ShohinMeisaiBlock_<%If xIdx Mod 2 = 1 Then%>Even<%Else%>Odd<%End If%>">
		    <table width="98%">
		    <colgroup>
			    <col width="17%">
			    <col width="72%">
			    <col width="*">
		    </colgroup>
		    <tr>
			    <td>
				    <input type="checkbox" class="MeisaiCheckBox" id="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_MAKER_ORDER, xIdx)%>" <%= cfCompareToChecked(apMeisai_InfoTbl(P_CON_MEISAI_MAKER_SELECTED_FLAG, xIdx), "1")%>>
				    <label for="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_MAKER_ORDER, xIdx)%>"><%= apMeisai_InfoTbl(P_CON_MEISAI_MAKER_ORDER, xIdx)%>．</label>
			    </td>
			    <td width>
				    <%If CInt(Trim(CStr(Request("hidMeisaiKubun")))) = P_CON_MEISAI_KUBUN_MAKER_KOKUBU Then%>
				    <span class="MakerMeisaiName forLinkText" onclick="afShohinMeisai_JyokenKokubuMaker('<%= apMeisai_InfoTbl(P_CON_MEISAI_MAKER_CODE, xIdx)%>');"><%= apMeisai_InfoTbl(P_CON_MEISAI_MAKER_CODE, xIdx)%>&nbsp;<%= apMeisai_InfoTbl(P_CON_MEISAI_MAKER_NAME, xIdx)%></span>
				    <%Else%>
				    <span class="MakerMeisaiName forLinkText" onclick="afShohinMeisai_JyokenJanMaker('<%= apMeisai_InfoTbl(P_CON_MEISAI_MAKER_CODE, xIdx)%>');"><%= apMeisai_InfoTbl(P_CON_MEISAI_MAKER_CODE, xIdx)%>&nbsp;<%= apMeisai_InfoTbl(P_CON_MEISAI_MAKER_NAME, xIdx)%></span>
				    <%End If%>
			    </td>
			    <td class="cell_right">
				    <%= FormatNumber(apMeisai_InfoTbl(P_CON_MEISAI_MAKER_SHN_COUNT, xIdx), 0, 0, 0, -1)%>
			    </td>
		    </tr>
		    </table>
	    </div>
	    <%Next%>
    </div>
    <div class="HalfWidth" style="float:left;">
	    <%'ページ情報%>
	    <div class="LargeSegmentBlock">
		    <%Call asCreateHtml_Meisai_PageInfo()%>
	    </div>
	    <%'選択済メーカー%>
	    <div class="LargeSegmentBlock" style="margin-top:10px;">
		    <%Call asCreateHtml_Meisai_SelectedList("メーカー")%>
	    </div>
    </div>
</div>
<div style="clear:both;">
</div>
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai_Category()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai_Category() 
'*  版数		: 001
'*  機能概要	: 明細画面のHTMLを出力する(ｶﾃｺﾞﾘｰ一覧)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
%>
<div class="HalfWidth" style="float:left; margin-top:8px;">
	<%'見出し%>
	<div class="LargeSegmentMidashi">
		<%Call asCreateHtml_Meisai_Midashi("カテゴリ")%>
	</div>
	<%'カテゴリ明細%>
	<div class="ShohinMeisaiBlock_Even">
		<table width="98%">
		<tr>
			<td width="100%" style="text-align:right;">商品数</td>
		</tr>
		</table>
	</div>
	<%For xIdx = 0 To UBound(apMeisai_InfoTbl,2)%>
	<div class="ShohinMeisaiBlock_<%If xIdx Mod 2 = 1 Then%>Even<%Else%>Odd<%End If%>">
		<table width="98%">
		<colgroup>
			<col width="17%">
			<col width="70%">
			<col width="*">
		</colgroup>
		<tr>
			<td>
				<input type="checkbox" class="MeisaiCheckBox" id="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_ORDER, xIdx)%>" <%= cfCompareToChecked(apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_SELECTED_FLAG, xIdx), "1")%>>
				<label for="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_ORDER, xIdx)%>"><%= apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_ORDER, xIdx)%>．</label>
			</td>
			<td width>
				<span class="CategoryMeisaiName forLinkText" onclick="afShohinMeisai_JyokenCategory('<%= apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_CODE_DAI, xIdx)%>','<%= apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_CODE_CHU, xIdx)%>','<%= apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_CODE_SHO, xIdx)%>');"><%= apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_NAME, xIdx)%>&nbsp;</span>
			</td>
			<td class="cell_right">
				<%= FormatNumber(apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_SHN_COUNT, xIdx), 0, 0, 0, -1)%>
			</td>
		</tr>
		</table>
	</div>
	<%Next%>
</div>
<div class="HalfWidth" style="float:left;">
	<%'ページ情報%>
	<div class="LargeSegmentBlock">
		<%Call asCreateHtml_Meisai_PageInfo()%>
	</div>
	<%'選択済カテゴリ%>
	<div class="LargeSegmentBlock" style="margin-top:10px;">
		<%Call asCreateHtml_Meisai_SelectedList("カテゴリ")%>
	</div>
</div>
<div style="clear:both;">
</div>
<%
	Exit Sub
%>
<table width="900px">
<colgroup>
	<col width="500px" style="vertical-align:top;">
	<col width="400px" style="vertical-align:top;">
</colgroup>
<tr>
	<td>
		<%'見出し%>
		<div class="LargeSegmentMidashi">
			<%Call asCreateHtml_Meisai_Midashi("カテゴリ")%>
		</div>
		<%'カテゴリ明細%>
		<div class="ShohinMeisaiBlock_Even">
			<table width="95%">
			<tr>
				<td width="100%" style="text-align:right;">商品数</td>
			</tr>
			</table>
		</div>
		<%For xIdx = 0 To UBound(apMeisai_InfoTbl,2)%>
		<div class="ShohinMeisaiBlock_<%If xIdx Mod 2 = 1 Then%>Even<%Else%>Odd<%End If%>">
			<table width="95%">
			<colgroup>
				<col width="12%">
				<col width="65%">
				<col width="*">
			</colgroup>
			<tr>
				<td>
					<input type="checkbox" class="MeisaiCheckBox" id="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_ORDER, xIdx)%>" <%= cfCompareToChecked(apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_SELECTED_FLAG, xIdx), "1")%>>
					<label for="idMeisaiCheckBox_<%= apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_ORDER, xIdx)%>"><%= apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_ORDER, xIdx)%>．</label>
				</td>
				<td width>
					<span class="CategoryMeisaiName forLinkText" onclick="afShohinMeisai_JyokenCategory('<%= apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_CODE_DAI, xIdx)%>','<%= apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_CODE_CHU, xIdx)%>','<%= apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_CODE_SHO, xIdx)%>');"><%= apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_NAME, xIdx)%>&nbsp;</span>
				</td>
				<td class="cell_right">
					<%= FormatNumber(apMeisai_InfoTbl(P_CON_MEISAI_CATEGORY_SHN_COUNT, xIdx), 0, 0, 0, -1)%>
				</td>
			</tr>
			</table>
		</div>
		<%Next%>
	</td>
	<td>
		<%'ページ情報%>
		<div class="LargeSegmentBlock FullWidth" style="width:100%; margin-top:0px;">
			<%Call asCreateHtml_Meisai_PageInfo()%>
		</div>
		<%'選択済カテゴリ%>
		<div class="LargeSegmentBlock FullWidth" style="width:100%; margin-top:10px;">
			<%Call asCreateHtml_Meisai_SelectedList("カテゴリ")%>
		</div>	
	</td>
</tr>
</table>
<%
End Sub
%>


<%
Sub asCreateHtml_Meisai_Midashi(xMidashiTitle)
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai_Midashi() 
'*  版数		: 001
'*  機能概要	: 明細画面のHTMLを出力する(見出し)
'*  引数		: xMidashiTitle : 見出しタイトル
'*  備考		:
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
%>
<!--
<table width="100%" height="100%">
-->
<table width="100%">
<tr>
	<td class="cell_left" width="30%">
		<input type="checkbox" id="chkMeisaiChecker"><label for="chkMeisaiChecker">全選択</label>
	</td>
	<td class="cell_center" width="*">
		<table>
		<tr>
			<td>
				<img src="<%= P_CON_IMG_ICON_GOGLE%>">
			</td>
			<td nowrap>
				&nbsp;<%= xMidashiTitle%>一覧
			</td>
		</tr>
		</table>
	</td>
	<td class="cell_right" width="30%">
		&nbsp;
	</td>
</tr>
</table>
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai_PageInfo()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai_PageInfo() 
'*  版数		: 001
'*  機能概要	: 明細画面のHTMLを出力する(ページ情報)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
%>
<div class="LargeSegmentTitleHeader">
	<table width="100%">
	<tr>
		<td class="cell_left">
			ページ情報
		</td>
		<td class="cell_right">
			<input type="image" src="<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>" class="LargeSegmentToggleButton img_button" alt="ﾍﾟｰｼﾞ情報の表示を切り替えます">
		</td>
	</tr>
	</table>
</div>
<div id="idLargeSegmentToggleBlock_PageInfo" class="LargeSegmentToggleBlock">
	<%'見出し + クリアボタン%>
	<div class="LargeSegmentMidashi LargeSegmentMidashi_Gray">
		<table width="100%">
		<tr>
			<td class="cell_right" width="45%"><img src="<%= P_CON_IMG_ICON_HEADER_PAGE%>"></td>
			<td nowrap class="cell_center" width="10%">&nbsp;ページ情報</td>
			<td class="cell_right" width="45%"></td>
		</tr>
		</table>
	</div>
	<%'ページ情報明細%>
	<%For xIdx = 1 To apMeisai_PageCnt%>
	<span name="linkPageJump" id="linkPageJumpA_<%= xIdx%>" class="PageInfoBlock <%If apMeisai_CurrentPage <> xIdx Then%>forLinkText<%End If%>">
		Page<%= xIdx%>.
	</span>&nbsp;
	<span name="linkPageJump" id="linkPageJumpB_<%= xIdx%>" class="PageInfoBlock <%If apMeisai_CurrentPage <> xIdx Then%>forLinkText<%End If%>">
		<%= apMeisai_PageTbl(1, xIdx-1)%>
	</span>
	<br>
	<%Next%>
</div>
<%
End Sub
%>



<%
Sub asCreateHtml_Meisai_SelectedList(xTargetName)
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai_SelectedList() 
'*  版数		: 001
'*  機能概要	: 明細画面のHTMLを出力する(選択済みリスト)
'*  引数		: xTargetName : 選択対象名
'*  備考		:
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
%>
<div class="LargeSegmentTitleHeader">
	<table width="100%">
	<tr>
		<td class="cell_left">
			選択済<%= xTargetName%>
		</td>
		<td class="cell_right">
			<input type="image" src="<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>" class="LargeSegmentToggleButton img_button" alt="選択済<%= xTargetName%>の表示を切り替えます">
		</td>
	</tr>
	</table>
</div>
<div id="idLargeSegmentToggleBlock_Selected" class="LargeSegmentToggleBlock">
	<div class="LargeSegmentMidashi LargeSegmentMidashi_Gray">
		<table width="100%">
		<tr>
			<td class="cell_right" width="45%">
				<img src="<%= P_CON_IMG_ICON_HEADER_SELECT%>">
			</td>
			<td class="cell_center" nowrap width="10%">
				&nbsp;選択済<%= xTargetName%>
			</td>
			<td class="cell_right" width="45%">
			</td>
		</tr>
		</table>
	</div>
	<div id="SelectedMeisaiListBlock">	
	</div>
</div>
<%
End Sub
%>
