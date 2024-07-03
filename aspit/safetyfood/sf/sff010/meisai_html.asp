<!-- Rev24.06.17 meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : meisai_html.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 20.7.23）
'*  更新履歴    : Rev 20.7.23  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'*  			: Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'************************************************************************

Dim apPopTenkaiName
Dim apPopTenkaiData0
Dim apPopTenkaiData1
Dim apPopTenkaiData2
Dim apPopTenkaiData3

Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Meisai() 
'*  機能概要	: 明細画面のHTMLを出力する
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'*              : Rev13.8.8  国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'               : Rev13.09.18 デフォルト画面対応 by 内田
'*  			: Rev13.10.31 画像ファイル名 取得方法変更 by tamura
'               : Rev18.7.23  仕入割戻マスタが存在しない場合の表示不具合対応 by 鈴木
'************************************************************************

	'-------------------------------------------------------
	' レイヤーHTMLを出力
	'-------------------------------------------------------
	Call asCreateHtml_KomokuExplainLayer()
	Call asCreateJavascriptHtml_ItemPopupLayer()
'	Call asCreateHtml_CatalogLayer()
	Call asCreateJavascriptHtml_CatalogLayer()
	Call asCreateHtml_DownloadLayer
	Call asCreateJavascriptHtml_DownloadLayer()
	Call asCreateHtml_Common_AjaxWait()
	Call asCreateHtml_SelectDownloadLayer()     '項目選択ダウンロードレイヤー
    Call asCreateJavascriptHtml_SelectDownloadLayer()
%>

<!-- 表示部 -->
<form name="frmMeisai" method="post" action="default.asp" target="_self" onsubmit="return false">
<%
	If CInt(Trim(CStr(apCommand_CategoryTbl(P_SPECIAL_LAYOUT, agintKomokuCategoryIndex)))) = 1 Then
		'特殊ﾚｲｱｳﾄの場合
		Call asCreateHtml_MeisaiDefault()
	Else
	    If apMeisai_MeisaiCount = 1 Then
		    Call asCreateHtml_MeisaiSingle()
	    Else
		    Call asCreateHtml_MeisaiMulti()	
	    End If
	End If
%>
	<!--hidden項目-->
	<input type="hidden" name="hidInitFlg" value="1">
	<input type="hidden" name="hidSessionID" value="<%= agstrSessionID %>">
	<input type="hidden" name="hidWorkDateTime" value="<%= agstrDefault_WorkDateTime %>">
	<input type="hidden" name="hidBaseDate" value="<%= agstrBaseDate %>">
	<input type="hidden" name="hidJICode" value="<%= agstrJICode %>">
	<input type="hidden" name="hidKaikeiUnit" value="<%= agstrKaikeiUnit %>">
	<input type="hidden" name="hidGroupCd" value="<%= agstrGroupCd %>">
	<input type="hidden" name="hidStartMode" value="2">
	<input type="hidden" name="hidDataCategory">
	<input type="hidden" name="hidKomokuCategory">
	<input type="hidden" name="hidProgramGroupOutFlg" value="<%= agstrProgramGroupOutFlg %>">
</form>
<%
End Sub
%>

<%
Sub asCreateHtml_MeisaiSingle()
'************************************************************************
'*  関数名		: Sub asCreateHtml_MeisaiSingle() 
'*  版数		: 001
'*  機能概要	: 明細画面のHTMLを出力する（1アイテム指定時）
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'               : Rev13.09.18 管理仕入価格対応 by 内田
'*  			: Rev13.10.31 画像ファイル名 取得方法変更 by tamura
'*      	    : Rev17.10.5  箱代・瓶樽代を小数点第二位まで固定表示するように修正 by 松尾
'************************************************************************
	Dim xAlwaysFlg				'常時表示フラグ
	Dim xAlwaysCnt				'常時表示項目数
	Dim xKomokuReferenceFlg		'項目説明フラグ
	Dim xIndex
	Dim xIndex2
	Dim xIndex3

	'常時表示項目数カウント
	xAlwaysCnt = 0
	For xIndex = 0 to apMeisai_KomokuCnt -1
		'常時表示項目数カウント
		If apMeisai_KomokuTbl(P_CON_ALWAYS_OUTPUT, xIndex) = "1" Then
			xAlwaysCnt = xAlwaysCnt + 1
		Else
			Exit For
		End If		
	Next
%>

<table class="">
	<%	
	'データ表示
	For xIndex = 0 to apMeisai_KomokuCnt -1
		If apMeisai_KomokuTbl(P_CON_ALWAYS_OUTPUT, xIndex) = "1" Then
			'常時表示フラグON
			xAlwaysFlg = 1
		Else
			xAlwaysFlg = 0
		End If
		If apMeisai_KomokuTbl(P_CON_KOMOKU_EXPLAIN, xIndex) <> "" Then	
			'項目説明有り
			xKomokuReferenceFlg = 1
		Else
			xKomokuReferenceFlg = 0
		End If
	%>
	<tr>
	<!-- 常時表示項目の表示 -->
	<% If xAlwaysFlg = 1 Then %>
		<td class="cell_header cell_header_ssf010" nowrap>
		<!-- 項目説明有(説明文をレイヤ表示) -->
		<% If xKomokuReferenceFlg = 1 Then %>
			<a class="cell_font01" href="javascript:void(0)" 
				onClick="afOpenPopupItemLayer();afDisplayMessage_ItemLayer('<%=apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex)%>','<%=apMeisai_KomokuTbl(P_CON_KOMOKU_EXPLAIN, xIndex)%>');">
			<font class="cell_font01"><% = apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) %>
			</font></a>
		<!-- 項目説明無 -->
		<% Else %>
			<% = apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) %>		
		<% End If %>
		</td>
		<td class="cell_field cell_field_always">
		<!-- 項目数 <= 表示データ数の場合のみ、取得データを表示 -->
		<% If CInt(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex)) <= CInt(ubound(apMeisai_InfoTbl,1)) Then %>
			<% = apMeisai_InfoTbl(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex), 0) %>
		<% End If %>
		</td>
		<!-- 画像の表示 -->
		<% If xIndex = 0 Then %>
			<td class="cell_field_img" rowspan="<%=xAlwaysCnt%>">
			<!-- 画像データ有 -->
			<% If Trim(apMeisai_InfoTbl(P_CON_IMG_INDEX, 0)) <> "" Then %> 
				<img src="<%= P_CON_IMAGE_ALIAS & apMeisai_InfoTbl(P_CON_IMG_INDEX, 0)%>" onError="this.src='<%= G_CON_IMG_ICON_NOIMAGE_DETAIL%>'" class="ShohinImage" alt="<%=apMeisai_InfoTbl(P_CON_IMG_INDEX, 0)%>">
			<!-- 画像データ無(NoImage表示) -->
			<% Else %>
				<img src="<%= G_CON_IMG_ICON_NOIMAGE_DETAIL %>" class="ShohinImage" alt="画像なし">
			<% End If %>
			</td>
		<% End If %>

	<!-- 単独表示項目の表示 -->
	<% Else %>
		<td class="cell_header3 cell_header_ssf010" nowrap>
		<!-- 項目説明有(説明文をレイヤ表示) -->
		<% If xKomokuReferenceFlg = 1 Then %>
			<a class="cell_font02" href="javascript:void(0)" 
				onClick="afOpenPopupItemLayer();afDisplayMessage_ItemLayer('<%=apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex)%>','<%=apMeisai_KomokuTbl(P_CON_KOMOKU_EXPLAIN, xIndex)%>');">
			<font class="cell_font02">
			<% = apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) %>
			</font></a>		
		<!-- 項目説明無 -->
		<% Else %>
			<% = apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) %>
		<% End If %>
		</td>
		<td class="cell_field cell_field_normal" colspan="2">
		<!-- 項目数 <= 表示データ数の場合のみ、取得データを表示 -->
		<% If CInt(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex)) <= CInt(ubound(apMeisai_InfoTbl,1)) Then %>
			<!-- POP展開の場合、POP展開数に応じて内部でテーブル作成 -->
			<% 
			If CInt(apMeisai_KomokuTbl(P_CON_POP_TENKAI, xIndex)) = 1 _
				AND apMeisai_InfoTbl(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex), 0)<>"" _
				AND apMeisai_SiireWarimodosiData(0, 0) <> "" Then
				'項目名を$区切りで展開
				apPopTenkaiName = Split(apMeisai_KomokuTbl(P_CON_POP_TENKAI_NAME, xIndex),"$")
			%>
				<table width="100%">
				<tr bgcolor="gold">
				<% For xIndex2 = 0 to Ubound(apPopTenkaiName) %>
				<td class="cell_field_pop_td cell_field_pop_td2" align="center"><% = apPopTenkaiName(xIndex2) %></td>
					<!-- データをそれぞれ格納 -->
					<%
					'データを$区切りで展開
					select case xIndex2
					case 0
						If apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) = "仕入割戻" Then
							apPopTenkaiData0 = Split(apMeisai_SiireWarimodosiData(xIndex2, 0),"$")
						Else
							apPopTenkaiData0 = Split(apMeisai_InfoTbl(CInt(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex))+xIndex2, 0),"$")
						End If
					case 1
						If apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) = "仕入割戻" Then
							apPopTenkaiData1 = Split(apMeisai_SiireWarimodosiData(xIndex2, 0),"$")
						Else
							apPopTenkaiData1 = Split(apMeisai_InfoTbl(CInt(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex))+xIndex2, 0),"$")
						End If
					case 2
						If apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) = "仕入割戻" Then
							apPopTenkaiData2 = Split(apMeisai_SiireWarimodosiData(xIndex2, 0),"$")
						Else
							apPopTenkaiData2 = Split(apMeisai_InfoTbl(CInt(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex))+xIndex2, 0),"$")
						End If
					case 3
						If apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) = "仕入割戻" Then
							apPopTenkaiData3 = Split(apMeisai_SiireWarimodosiData(xIndex2, 0),"$")
						Else
							apPopTenkaiData3 = Split(apMeisai_InfoTbl(CInt(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex))+xIndex2, 0),"$")
						End If
					end select
				  Next 
				%>
				</tr>
				<% For xIndex3 = 0 to Ubound(apPopTenkaiData0) %>				
				<tr bgcolor="lightyellow">
					<% For xIndex2 = 0 to Ubound(apPopTenkaiName) %>
					<td class="cell_field_pop_td">&nbsp;
					<% 
					select case xIndex2
					case 0
						Response.write apPopTenkaiData0(xIndex3)
					case 1
						if ubound(apPopTenkaiData1) >= 0 then
							Response.write apPopTenkaiData1(xIndex3)
						end if
					case 2
						if ubound(apPopTenkaiData2) >= 0 then
							Response.write apPopTenkaiData2(xIndex3)
						end if
					case 3
						if ubound(apPopTenkaiData3) >= 0 then
							Response.write apPopTenkaiData3(xIndex3)
						end if
					end select
					%>
					</td>
					<% Next %>
				</tr>
				<% Next %>
				</table>
			<% Else %>
                <% If apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) = "箱代" Then %>
                    <% If Not IsNull(apMeisai_InfoTbl(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex), 0)) Then %><% = FormatNumber(apMeisai_InfoTbl(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex), 0), 2, -1) %><% End If %>
                <% ElseIf apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) = "瓶・樽代" Then %>
                    <% If Not IsNull(apMeisai_InfoTbl(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex), 0)) Then %><% = FormatNumber(apMeisai_InfoTbl(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex), 0), 2, -1) %><% End If %>
                <% Else %>
			    	<% = apMeisai_InfoTbl(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex), 0) %>
                <% End If %>
			<% End If %>
		<% End If %>
		</td>
	<% End If %>
	</tr>
	<%
	Next
	%>	
</table>

<%
End Sub
%>


<%
Sub asCreateHtml_MeisaiMulti()
'************************************************************************
'*  関数名		: Sub asCreateHtml_MeisaiMulti() 
'*  版数		: 001
'*  機能概要	: 明細画面のHTMLを出力する（複数アイテム指定時）
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'               : Rev13.09.18 管理仕入価格対応 by 内田
'*  			: Rev13.10.31 画像ファイル名 取得方法変更 by tamura
'************************************************************************
	Dim xAlwaysFlg				'常時表示フラグ
	Dim xAlwaysCnt				'常時表示項目数
	Dim xKomokuReferenceFlg		'項目説明フラグ
	Dim xKomokuHyojiFlg			'項目表示フラグ
	Dim xIndex
	Dim xIndex2
	Dim xIndex3
	Dim xIndex4

	'常時表示項目数カウント
	xAlwaysCnt = 0	
	For xIndex = 0 to apMeisai_KomokuCnt -1
		'常時表示項目数カウント
		If apMeisai_KomokuTbl(P_CON_ALWAYS_OUTPUT, xIndex) = "1" Then
			xAlwaysCnt = xAlwaysCnt + 1
		Else
			Exit For
		End If		
	Next
%>

<table>
	<%
	'データ表示
	For xIndex = 0 to apMeisai_KomokuCnt -1
		If apMeisai_KomokuTbl(P_CON_ALWAYS_OUTPUT, xIndex) = "1" Then
			'常時表示フラグON
			xAlwaysFlg = 1
		Else
			xAlwaysFlg = 0
		End If
		If apMeisai_KomokuTbl(P_CON_KOMOKU_EXPLAIN, xIndex) <> "" Then	
			'項目説明有り
			xKomokuReferenceFlg = 1
		Else
			xKomokuReferenceFlg = 0
		End If
	%>
	<tr>
		<!-- 取得データ件数分表示 -->
		<% 
		For xIndex2 = 0 to apMeisai_MeisaiCount
			If xIndex2 mod 2 = 0 Then
				xKomokuHyojiFlg = 1		'項目表示
			Else
				xKomokuHyojiFlg = 0		'項目非表示
			End If
		%>
			<% If apMeisai_MeisaiCount <> xIndex2 Then %>

			<!-- 常時表示項目の表示 -->
			<% If xAlwaysFlg = 1 Then %>
			  <% If xKomokuHyojiFlg = 1 Then %>
				<td class="cell_header cell_header_ssf010" nowrap>
				<!-- 項目説明有(説明文をレイヤ表示) -->
				<% If xKomokuReferenceFlg = 1 Then %>
					<a class="cell_font01" href="javascript:void(0)"
						onClick="afOpenPopupItemLayer();afDisplayMessage_ItemLayer('<%=apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex)%>','<%=apMeisai_KomokuTbl(P_CON_KOMOKU_EXPLAIN, xIndex)%>');">
					<font class="cell_font01"><% = apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) %>
					</font></a>
				<!-- 項目説明無 -->
				<% Else %>
					<% = apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) %>		
				<% End If %>
				</td>
			  <% End If %>
				<td class="cell_field" nowrap>
				<!-- 項目数 <= 表示データ数の場合のみ、取得データを表示 -->
				<% If CInt(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex)) <= CInt(ubound(apMeisai_InfoTbl,1)) Then %>
					<% = apMeisai_InfoTbl(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex), xIndex2) %>
				<% End If %>
				</td>
				<!-- 画像の表示 -->
				<% If xIndex = 0 Then %>
					<td class="cell_field_img" rowspan="<%=xAlwaysCnt%>">
					<!-- 画像データ有 -->
					<% If Trim(apMeisai_InfoTbl(P_CON_IMG_INDEX, xIndex2)) <> "" Then %> 
						<img src="<%= P_CON_IMAGE_ALIAS & apMeisai_InfoTbl(P_CON_IMG_INDEX, xIndex2)%>" onError="this.src='<%= G_CON_IMG_ICON_NOIMAGE_DETAIL%>'" class="ShohinImage_2" alt="<%=apMeisai_InfoTbl(P_CON_IMG_INDEX, xIndex2)%>">
					<!-- 画像データ無(NoImage表示) -->
					<% Else %>
						<img src="<%= G_CON_IMG_ICON_NOIMAGE_DETAIL %>" class="ShohinImage" alt="画像なし">
					<% End If %>
					</td>
				<% End If %>

			<!-- 単独表示項目の表示 -->
			<% Else %>
			  <% If xKomokuHyojiFlg = 1 Then %>
				<td class="cell_header3 cell_header_ssf010" nowrap>
				<!-- 項目説明有(説明文をレイヤ表示) -->
				<% If xKomokuReferenceFlg = 1 Then %>
					<a class="cell_font02" href="javascript:void(0)" onClick="">
					<font class="cell_font02">
					<% = apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) %>
					</font></a>		
				<!-- 項目説明無 -->
				<% Else %>
					<% = apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) %>		
				<% End If %>
				</td>
			  <% End If %>
				<td class="cell_field" colspan="2">
				<!-- 項目数 <= 表示データ数の場合のみ、取得データを表示 -->
				<% If CInt(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex)) <= CInt(ubound(apMeisai_InfoTbl,1)) Then %>
					<!-- POP展開の場合、POP展開数に応じて内部でテーブル作成 -->
					<% 
					If CInt(apMeisai_KomokuTbl(P_CON_POP_TENKAI, xIndex)) = 1 _
					    AND apMeisai_InfoTbl(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex), xIndex2)<>"" _
					    AND apMeisai_SiireWarimodosiCnt > 0 Then
						'項目名を$区切りで展開
						apPopTenkaiName = Split(apMeisai_KomokuTbl(P_CON_POP_TENKAI_NAME, xIndex),"$")
					%>
					<% 
					If apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) <> "仕入割戻" OR (apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) = "仕入割戻" AND apMeisai_SiireWarimodosiData(0, xIndex2) <> "") Then 
					%>						
					<div style="vertical-align: top;">
					<table width="100%"><tr><td>
						<table width="100%">
						<tr bgcolor="gold">
						<% For xIndex3 = 0 to Ubound(apPopTenkaiName) 
						%>
						<td class="cell_field_pop_td cell_field_pop_td2" align="center"><% = apPopTenkaiName(xIndex3) %></td>
							<!-- データをそれぞれ格納 -->
							<%
							select case xIndex3
							case 0
								If apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) = "仕入割戻" Then
									apPopTenkaiData0 = Split(apMeisai_SiireWarimodosiData(xIndex3, xIndex2),"$")
								Else
									apPopTenkaiData0 = Split(apMeisai_InfoTbl(CInt(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex))+xIndex3, xIndex2),"$")
								End If
							case 1
								If apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) = "仕入割戻" Then
									apPopTenkaiData1 = Split(apMeisai_SiireWarimodosiData(xIndex3, xIndex2),"$")
								Else
									apPopTenkaiData1 = Split(apMeisai_InfoTbl(CInt(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex))+xIndex3, xIndex2),"$")
								End If
							case 2
								If apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) = "仕入割戻" Then
									apPopTenkaiData2 = Split(apMeisai_SiireWarimodosiData(xIndex3, xIndex2),"$")
								Else
									apPopTenkaiData2 = Split(apMeisai_InfoTbl(CInt(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex))+xIndex3, xIndex2),"$")
								End If
							case 3
								If apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) = "仕入割戻" Then
									apPopTenkaiData3 = Split(apMeisai_SiireWarimodosiData(xIndex3, xIndex2),"$")
								Else
									apPopTenkaiData3 = Split(apMeisai_InfoTbl(CInt(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex))+xIndex3, xIndex2),"$")
								End If
							end select
						  Next 
						%>
						</tr>
						<% For xIndex4 = 0 to Ubound(apPopTenkaiData0) %>				
						<tr bgcolor="lightyellow">
							<% For xIndex3 = 0 to Ubound(apPopTenkaiName) %>
							<td class="cell_field_pop_td">&nbsp;
							<% 
							select case xIndex3
							case 0
								Response.write apPopTenkaiData0(xIndex4)
							case 1
								if ubound(apPopTenkaiData1) >= 0 then
									Response.write apPopTenkaiData1(xIndex4)
								end if
							case 2
								if ubound(apPopTenkaiData1) >= 0 then
									Response.write apPopTenkaiData2(xIndex4)
								end if
							case 3
								if ubound(apPopTenkaiData3) >= 0 then
									Response.write apPopTenkaiData3(xIndex4)
								end if
							end select
							%>
							</td>
							<% Next %>
						</tr>
						<% Next %>
						</table>
					</td></tr></table></div>
					<% Else %>
					<div id="idDivPopTenkai">
					<span class="#idDivPopTenkai">
					<!--<% = apPopTenkaiName(0) %>-->
					</span></div>
					<% End If %>
					<% Else %>
							<% = apMeisai_InfoTbl(apMeisai_KomokuTbl(P_CON_KOMOKU_NO, xIndex), xIndex2) %>
					<% End If %>
				<% End If %>
				</td>
			<% End If %>

			<!-- 項目を最終行に表示 -->
			<% ElseIf xKomokuHyojiFlg = 1 Then %>
			<% If xAlwaysFlg = 1 Then %>
				<td class="cell_header cell_header_ssf010" nowrap>
				<!-- 項目説明有(説明文をレイヤ表示) -->
				<% If xKomokuReferenceFlg = 1 Then %>
					<a class="cell_font01" href="javascript:void(0)"
						onClick="afOpenPopupItemLayer();afDisplayMessage_ItemLayer('<%=apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex)%>','<%=apMeisai_KomokuTbl(P_CON_KOMOKU_EXPLAIN, xIndex)%>');">
					<font class="cell_font01"><% = apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) %>
					</font></a>
				<!-- 項目説明無 -->
				<% Else %>
					<% = apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) %>		
				<% End If %>
				</td>
			<% Else %>
				<td class="cell_header3 cell_header_ssf010" nowrap>
				<!-- 項目説明有(説明文をレイヤ表示) -->
				<% If xKomokuReferenceFlg = 1 Then %>
					<a class="cell_font02" href="javascript:void(0)" onClick="">
					<font class="cell_font02">
					<% = apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) %>
					</font></a>		
				<!-- 項目説明無 -->
				<% Else %>
					<% = apMeisai_KomokuTbl(P_CON_KOMOKU_NAME, xIndex) %>		
				<% End If %>
				</td>
			<% End If %>
			<% End If %>

		<% Next %>
	</tr>
	<%
	Next
	%>	
</table>

<%
End Sub
%>


<%
Sub asCreateHtml_MeisaiDefault()
'************************************************************************
'*  関数名		: Sub asCreateHtml_MeisaiDefault() 
'*  機能概要	: 明細画面のHTMLを出力する（初期表示）
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev13.09.18 新規作成 by 内田
'*      	    : Rev17.10.5  箱代・瓶樽代を小数点第二位まで固定表示するように修正 by 松尾
'*      	    : Rev17.11.27 画像がデフォルトで表示とそれに伴うレイアウト調整、ケースサイズ重量の追加  by 矢俣
'************************************************************************
	Dim xIndex
	Dim xIndex2
	Dim xIndex3

%>
<div style="page-break-inside: avoid;">
<table class="table_default">
    <tr>    <!-- 幅調整のためのヘッダ -->
        <td style="width:3%"></td>
        <td style="width:4%"></td>
        <td style="width:4%"></td>
        <td style="width:5%"></td>
        <td style="width:4%"></td>
        <%For xIndex = 5 to 24 %>
            <td style="width:4%"></td>
        <%Next %>
    </tr>
    <tr>    <!-- KK商品コード～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(0) %></td>
        <td class="cell_field cell_border_sp" colspan=3><% = apMeisai_InfoTbl(P_CON_KKCODE, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=13><% = apMeisai_InfoTbl(P_CON_SYOHIN_NAME, 0) %></td>
        <!-- 画像の表示 -->
	    <td class="cell_field_img" colspan=6 rowspan=7>
	    <!-- 画像データ有 -->
	    <% If Trim(apMeisai_InfoTbl(P_CON_GAZOU_INDEX, 0)) <> "" Then %> 
		    <img src="<%= P_CON_IMAGE_ALIAS & apMeisai_InfoTbl(P_CON_GAZOU_INDEX, 0)%>" onError="this.src='<%= G_CON_IMG_ICON_NOIMAGE_DETAIL%>'" class="ShohinImage" alt="<%=apMeisai_InfoTbl(P_CON_GAZOU_INDEX, 0)%>">
	    <!-- 画像データ無(NoImage表示) -->
	    <% Else %>
		    <img src="<%= G_CON_IMG_ICON_NOIMAGE_DETAIL %>" class="ShohinImage" alt="画像なし">
	    <% End If %>
	    </td>

    </tr>
    <tr>    <!-- JANコード～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(1) %></td>
        <td class="cell_field cell_border_sp" colspan=3><% = apMeisai_InfoTbl(P_CON_JANCODE, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(2) %></td>
        <td class="cell_field cell_border_sp" colspan=5><% = apMeisai_InfoTbl(P_CON_GTIN, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(3) %></td>
        <td class="cell_field cell_border_sp" colspan=3><% = apMeisai_InfoTbl(P_CON_IRISU, 0) %></td>
    </tr>
    <tr>    <!-- SDPコード～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(4) %></td>
        <td class="cell_field cell_border_sp" colspan=3><% = apMeisai_InfoTbl(P_CON_SDPCODE, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(102) %></td>
        <td class="cell_field cell_border_sp" colspan=3><% = apMeisai_InfoTbl(P_CON_JICODE, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=4 align="center" nowrap><% = afKomoku_Reference(5) %></td>
        <td class="cell_field cell_border_sp" colspan=3><% = apMeisai_InfoTbl(P_CON_MAKER_PVCODE, 0) %></td>
    </tr>
    <tr>    <!-- 商品部門～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(6) %></td>
        <td class="cell_field cell_border_sp" colspan=3><% = apMeisai_InfoTbl(P_CON_SYOHIN_BUMON, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(7) %></td>
        <td class="cell_field cell_border_sp" colspan=10><% = apMeisai_InfoTbl(P_CON_CATEGORY, 0) %></td>
    </tr>
    <tr>    <!-- 統計部門～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(8) %></td>
        <td class="cell_field cell_border_sp" colspan=3><% = apMeisai_InfoTbl(P_CON_TOKEI_BUMON, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(9) %></td>
        <td class="cell_field cell_border_sp" colspan=10><% = apMeisai_InfoTbl(P_CON_TOKEICODE, 0) %></td>
    </tr>
    <tr>    <!-- 予算グループ～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(10) %></td>
        <td class="cell_field cell_border_sp" colspan=9><% = apMeisai_InfoTbl(P_CON_YOSANGROUPCODE, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(11) %></td>
        <td class="cell_field cell_border_sp" colspan=5><% = apMeisai_InfoTbl(P_CON_YOSANKANRI, 0) %></td>
    </tr>
    <tr>    <!-- 予算～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(12) %></td>
        <td class="cell_field cell_border_sp" colspan=5><% = apMeisai_InfoTbl(P_CON_YOSANCODE, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(13) %></td>
        <td class="cell_field cell_border_sp" colspan=8><% = apMeisai_InfoTbl(P_CON_MAKERCODE, 0) %></td>
    </tr>
    <tr>    <!-- 容量～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(16) %></td>
        <td class="cell_field cell_border_sp" colspan=5><% = apMeisai_InfoTbl(P_CON_YORYO, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(18) %></td>
        <td class="cell_field cell_border_sp" colspan=4><% = apMeisai_InfoTbl(P_CON_KOKEI_WEIGHT, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=10></td>
    <tr>    <!-- 荷姿～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(14) %></td>
        <td class="cell_field cell_border_sp" colspan=5><% = apMeisai_InfoTbl(P_CON_NISUGATA, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(15) %></td>
        <td class="cell_field cell_border_sp" colspan=4><% = apMeisai_InfoTbl(P_CON_YOKI_KEITAI, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=4 align="center" nowrap><% = afKomoku_Reference(19) %></td>
        <td class="cell_field cell_border_sp" colspan=6><% = apMeisai_InfoTbl(P_CON_SENDO_KANRI, 0) %></td>
    </tr>

    <tr>    <!-- 原産国／県～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(20) %></td>
        <td class="cell_field cell_border_sp" colspan=9><% = apMeisai_InfoTbl(P_CON_GENSANKOKU, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(21) %></td>
        <td class="cell_field cell_border_sp" colspan=2><% = apMeisai_InfoTbl(P_CON_HOKAN, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(22) %></td>
        <td class="cell_field cell_border_sp" colspan=2><% = apMeisai_InfoTbl(P_CON_PBSIGN, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(23) %></td>
        <td class="cell_field cell_border_sp" colspan=3><% = apMeisai_InfoTbl(P_CON_FUTEIKAN, 0) %></td>
    </tr>
    <tr>    <!-- 酒類属性・種別度数～ -->
        <td class="cell_header cell_border_sp" rowspan=4 nowrap style="padding:0px"><% = afKomoku_Reference(24) %></td>
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(25) %></td>
        <td class="cell_field cell_border_sp" colspan=9><% = apMeisai_InfoTbl(P_CON_SYUBETU_DOSU, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(26) %></td>
        <td class="cell_field cell_border_sp" colspan=11><% = apMeisai_InfoTbl(P_CON_JIISYURUI, 0) %></td>
    </tr>
    <tr>    <!-- 味～ -->
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(27) %></td>
        <td class="cell_field cell_border_sp" colspan=3><% = apMeisai_InfoTbl(P_CON_AJI, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(28) %></td>
        <td class="cell_field cell_border_sp" colspan=5><% = apMeisai_InfoTbl(P_CON_TYPE1, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(29) %></td>
        <td class="cell_field cell_border_sp" colspan=4><% = apMeisai_InfoTbl(P_CON_TYPE2, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(30) %></td>
        <td class="cell_field cell_border_sp " colspan=3><% = apMeisai_InfoTbl(P_CON_EKISUBUN, 0) %></td>
    </tr>
    <tr>    <!-- ｱﾙｺｰﾙ度数～ -->
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(31) %></td>
        <td class="cell_field cell_border_sp" colspan=3><% = apMeisai_InfoTbl(P_CON_ALCOHOL_DOSU, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(32) %></td>
        <td class="cell_field cell_border_sp" colspan=5><% = apMeisai_InfoTbl(P_CON_SANDO, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(33) %></td>
        <td class="cell_field cell_border_sp" colspan=2><% = apMeisai_InfoTbl(P_CON_NIHONSYUDO, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(34) %></td>
        <td class="cell_field cell_border_sp" colspan=5><% = apMeisai_InfoTbl(P_CON_YOKI_KAISYU, 0) %></td>
    </tr>
    <tr>    <!-- 箱代～ -->
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(35) %></td>
        <td class="cell_field cell_border_sp" colspan=3><% If Not IsNull(apMeisai_InfoTbl(P_CON_HAKODAI, 0)) Then %><% = FormatNumber(apMeisai_InfoTbl(P_CON_HAKODAI, 0), 2, -1) %><% End If %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(36) %></td>
        <td class="cell_field cell_border_sp" colspan=5><% If Not IsNull(apMeisai_InfoTbl(P_CON_BINTARUDAI, 0)) Then %><% = FormatNumber(apMeisai_InfoTbl(P_CON_BINTARUDAI, 0), 2, -1) %><% End If %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(106) %></td>
        <td class="cell_field cell_border_sp " colspan=3><% = apMeisai_InfoTbl(P_CON_KK_SHOHIZEI_KBN, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=2 align="center" nowrap><% = afKomoku_Reference(107) %></td>
        <td class="cell_field cell_border_sp " colspan=3><% = apMeisai_InfoTbl(P_CON_SHOUHIZEI_RATE, 0) %></td>
    </tr>
    <tr>    <!-- ケースサイズ縦～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(37) %></td>
        <td class="cell_field cell_border_sp" colspan=4 align="right"><% = apMeisai_InfoTbl(P_CON_CASESIZE_LENGTH, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(40) %></td>
        <td class="cell_field cell_border_sp" colspan=4 align="right"><% = apMeisai_InfoTbl(P_CON_BARASIZE_LENGTH, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(43) %></td>
        <td class="cell_field cell_border_sp" colspan=4 align="right"><% = apMeisai_InfoTbl(P_CON_BALLSIZE_LENGTH, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=4 rowspan=4 nowrap>&nbsp;</td>
    </tr>
    <tr>    <!-- ケースサイズ横～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(38) %></td>
        <td class="cell_field cell_border_sp" colspan=4 align="right"><% = apMeisai_InfoTbl(P_CON_CASESIZE_WIDTH, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(41) %></td>
        <td class="cell_field cell_border_sp" colspan=4 align="right"><% = apMeisai_InfoTbl(P_CON_BARASIZE_WIDTH, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(44) %></td>
        <td class="cell_field cell_border_sp" colspan=4 align="right"><% = apMeisai_InfoTbl(P_CON_BALLSIZE_WIDTH, 0) %></td>
    </tr>
    <tr>    <!-- ケースサイズ高～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(39) %></td>
        <td class="cell_field cell_border_sp" colspan=4 align="right"><% = apMeisai_InfoTbl(P_CON_CASESIZE_HEIGHT, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(42) %></td>
        <td class="cell_field cell_border_sp" colspan=4 align="right"><% = apMeisai_InfoTbl(P_CON_BARASIZE_HEIGHT, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(45) %></td>
        <td class="cell_field cell_border_sp" colspan=4 align="right"><% = apMeisai_InfoTbl(P_CON_BALLSIZE_HEIGHT, 0) %></td>
    </tr>
    <tr>    <!-- ケースサイズ重量～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(103) %></td>
        <td class="cell_field cell_border_sp" colspan=4 align="right"><% = apMeisai_InfoTbl(P_CON_CASESIZE_WEIGHT, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(104) %></td>
        <td class="cell_field cell_border_sp" colspan=4 align="right"><% = apMeisai_InfoTbl(P_CON_BARASIZE_WEIGHT, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(105) %></td>
        <td class="cell_field cell_border_sp" colspan=4 align="right"><% = apMeisai_InfoTbl(P_CON_BALLSIZE_WEIGHT, 0) %></td>
    </tr>
    <tr>    <!-- 会計単位～ -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(46) %></td>
        <td class="cell_field cell_border_sp" colspan=3><% = apMeisai_InfoTbl(P_CON_KAIKEI_TANI, 0) %></td>
        <td class="cell_header cell_border_sp" colspan=4 align="center" align="center" nowrap><% = afKomoku_Reference(47) %></td>
        <td class="cell_field cell_border_sp" colspan=5><% = apMeisai_InfoTbl(P_CON_KAIKEI_TANI_SYOHINBUMON, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=10>&nbsp;</td>
    </tr>
    <tr>    <!-- 適用開始日・新情報・旧情報 -->
        <td class="cell_header cell_border_sp" colspan=3 align="center" nowrap><% = afKomoku_Reference(48) %></td>
        <td class="cell_field cell_border_sp" colspan=2><% = apMeisai_InfoTbl(P_CON_KAKAKU_KAITEIBI, 0) %></td>
        <td class="cell_field cell_border_sp cell_field_header_sp" colspan=10 align="center" nowrap><% = afKomoku_Reference(58) %></td>
        <td class="cell_field cell_border_sp cell_field_header_sp" colspan=10 align="center" nowrap><% = afKomoku_Reference(59) %></td>
    </tr>
    <tr>    <!-- 仕入先～ -->
        <td class="cell_header cell_border_sp" colspan=5 align="center" nowrap><% = afKomoku_Reference(49) %></td>
        <td class="cell_field cell_border_sp" colspan=10><% = apMeisai_InfoTbl(P_CON_NEW_SHIIRESAKICODE, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=10><% = apMeisai_InfoTbl(P_CON_OLD_SHIIRESAKICODE, 0) %></td>
    </tr>
    <tr>    <!-- 消費税区分～ -->
        <td class="cell_header cell_border_sp" colspan=5 align="center" nowrap><% = afKomoku_Reference(50) %></td>
        <td class="cell_field cell_border_sp" colspan=10><% = apMeisai_InfoTbl(P_CON_NEW_SYOHIZEI_KBN, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=10><% = apMeisai_InfoTbl(P_CON_OLD_SYOHIZEI_KBN, 0) %></td>
    </tr>
    <tr>    <!-- 仕入単価～ -->
        <td class="cell_header cell_border_sp" colspan=5 align="center" nowrap><% = afKomoku_Reference(51) %></td>
        <td class="cell_field cell_border_sp cell_field_header_sp" colspan=2 rowspan=7 style="vertical-align: top;padding:5px;" nowrap><% = afKomoku_Reference(60) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_NEW_SHIIRETANKA_CASE, 0) %></td>
        <td class="cell_field cell_border_sp cell_field_header_sp" colspan=2 rowspan=7 style="vertical-align: top;padding:5px;" nowrap><% = afKomoku_Reference(61) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_NEW_SHIIRETANKA_BARA, 0) %></td>
        <td class="cell_field cell_border_sp cell_field_header_sp" colspan=2 rowspan=7 style="vertical-align: top;padding:5px;" nowrap><% = afKomoku_Reference(60) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_OLD_SHIIRETANKA_CASE, 0) %></td>
        <td class="cell_field cell_border_sp cell_field_header_sp" colspan=2 rowspan=7 style="vertical-align: top;padding:5px;" nowrap><% = afKomoku_Reference(61) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_OLD_SHIIRETANKA_BARA, 0) %></td>
    </tr>
    <tr>    <!-- 会員店単価～ -->
        <td class="cell_header cell_border_sp" colspan=5 align="center" nowrap><% = afKomoku_Reference(52) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_NEW_KAIINTENTANKA_CASE, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_NEW_KAIINTENTANKA_BARA, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_OLD_KAIINTENTANKA_CASE, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_OLD_KAIINTENTANKA_BARA, 0) %></td>
    </tr>
    <tr>    <!-- 大卸単価～ -->
        <td class="cell_header cell_border_sp" colspan=5 align="center" nowrap><% = afKomoku_Reference(53) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_NEW_OOROSITANKA_CASE, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_NEW_OOROSITANKA_BARA, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_OLD_OOROSITANKA_CASE, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_OLD_OOROSITANKA_BARA, 0) %></td>
    </tr>
    <tr>    <!-- 卸単価～ -->
        <td class="cell_header cell_border_sp" colspan=5 align="center" nowrap><% = afKomoku_Reference(54) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_NEW_OROSITANKA_CASE, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_NEW_OROSITANKA_BARA, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_OLD_OROSITANKA_CASE, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_OLD_OROSITANKA_BARA, 0) %></td>
    </tr>
    <tr>    <!-- 単価5～ -->
        <td class="cell_header cell_border_sp" colspan=5 align="center" nowrap><% = afKomoku_Reference(55) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_NEW_TANKA5_CASE, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_NEW_TANKA5_BARA, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_OLD_TANKA5_CASE, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_OLD_TANKA5_BARA, 0) %></td>
    </tr>
    <tr>    <!-- 単価6～ -->
        <td class="cell_header cell_border_sp" colspan=5 align="center" nowrap><% = afKomoku_Reference(56) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_NEW_TANKA6_CASE, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_NEW_TANKA6_BARA, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_OLD_TANKA6_CASE, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_OLD_TANKA6_BARA, 0) %></td>
    </tr>
    <tr>    <!-- 小売単価～ -->
        <td class="cell_header cell_border_sp" colspan=5 align="center" nowrap><% = afKomoku_Reference(57) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_NEW_KOURITANKA_CASE, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_NEW_KOURITANKA_BARA, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_OLD_KOURITANKA_CASE, 0) %></td>
        <td class="cell_field cell_border_sp" colspan=3 align="right"><% = apMeisai_InfoTbl(P_CON_OLD_KOURITANKA_BARA, 0) %></td>
    </tr>
</table>
<br />
<table class="table_default">
    <tr>    <!-- 幅調整のためのヘッダ -->
        <td style="width:12%"></td>
        <td style="width:16%"></td>
        <td style="width:16%"></td>
        <td style="width:16%"></td>
        <td style="width:20%"></td>
        <td style="width:20%"></td>
    </tr>

    <%if apMeisai_SiireWarimodosiCnt > 0 Then %>
        <% '仕入割戻のデータがある場合、テーブルを展開 %>
	    <% 
	        apPopTenkaiName = Split(apMeisai_KomokuTbl(P_CON_POP_TENKAI_NAME, 62),"$")
        %>
	    <% For xIndex2 = 0 to Ubound(apPopTenkaiName) %>
		    <!-- データをそれぞれ格納 -->
		    <%
		    'データを$区切りで展開
		    select case xIndex2
		    case 0
			    apPopTenkaiData0 = Split(apMeisai_SiireWarimodosiData(xIndex2, 0),"$")
		    case 1
			    apPopTenkaiData1 = Split(apMeisai_SiireWarimodosiData(xIndex2, 0),"$")
		    case 2
			    apPopTenkaiData2 = Split(apMeisai_SiireWarimodosiData(xIndex2, 0),"$")
		    case 3
			    apPopTenkaiData3 = Split(apMeisai_SiireWarimodosiData(xIndex2, 0),"$")
		    end select
	      Next 
	    %>

        <tr bgcolor="gold">    <!-- 仕入割戻～ -->
            <td class="cell_header cell_border_sp" style="width:100px" align="center" rowspan=<%=Ubound(apPopTenkaiData0) + 2 %> nowrap><% = afKomoku_Reference(62) %></td>
            <td class="cell_field_pop_td_Sp cell_field_pop_td2" align="center" nowrap><% = apPopTenkaiName(0) %></td>
            <td class="cell_field_pop_td_Sp cell_field_pop_td2" align="center" nowrap><% = apPopTenkaiName(1) %></td>
            <td class="cell_field_pop_td_Sp cell_field_pop_td2" align="center" nowrap><% = apPopTenkaiName(2) %></td>
            <td class="cell_field_pop_td_Sp cell_field_pop_td2" align="center" nowrap><% = apPopTenkaiName(3) %></td>
            <td class="cell_field_pop_td_Sp cell_field_pop_td2" align="center">&nbsp;</td>
        </tr>
        
	    <% For xIndex3 = 0 to Ubound(apPopTenkaiData0) %>				
	    <tr bgcolor="lightyellow">
		    <% For xIndex2 = 0 to Ubound(apPopTenkaiName) %>
		    <td class="cell_field_pop_td cell_border_sp"
		    <% If xIndex2 > 0 Then %>
		         align="right"
		    <% End If %>
		    >&nbsp;
		    <% 
		    select case xIndex2
		    case 0
			    Response.write apPopTenkaiData0(xIndex3)
		    case 1
			    if ubound(apPopTenkaiData1) >= 0 then
				    Response.write apPopTenkaiData1(xIndex3)
			    end if
		    case 2
			    if ubound(apPopTenkaiData2) >= 0 then
				    Response.write apPopTenkaiData2(xIndex3)
			    end if
		    case 3
			    if ubound(apPopTenkaiData3) >= 0 then
				    Response.write apPopTenkaiData3(xIndex3)
			    end if
		    end select
		    %>
		    </td>
		    <% Next %>
		    <td class="cell_field_pop_td cell_border_sp">&nbsp;</td>
	    </tr>
	    <% Next %>

    <%else %>
        <% '仕入割戻のデータがない場合、ヘッダのみ展開 %>
	    <% 
	        apPopTenkaiName = Split(apMeisai_KomokuTbl(P_CON_POP_TENKAI_NAME, 62),"$")
        %>
        <tr bgcolor="gold">    <!-- 仕入割戻～ -->
            <td class="cell_header cell_border_sp" style="width:100px" align="center" nowrap><% = afKomoku_Reference(62) %></td>
            <td class="cell_field_pop_td_Sp cell_field_pop_td2" align="center" nowrap><% = apPopTenkaiName(0) %></td>
            <td class="cell_field_pop_td_Sp cell_field_pop_td2" align="center" nowrap><% = apPopTenkaiName(1) %></td>
            <td class="cell_field_pop_td_Sp cell_field_pop_td2" align="center" nowrap><% = apPopTenkaiName(2) %></td>
            <td class="cell_field_pop_td_Sp cell_field_pop_td2" align="center" nowrap><% = apPopTenkaiName(3) %></td>
            <td class="cell_field_pop_td_Sp cell_field_pop_td2" align="center">&nbsp;</td>
        </tr>
    <%end if %>
</table>
<br />
</div>
<%
End Sub
%>
