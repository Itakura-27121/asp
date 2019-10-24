<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"
	
Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'*              : Rev 15.4.2   部門セレクトボックスに在庫ｺﾝﾄﾛｰﾙの棚卸実施区分値を考慮 by 佐藤
'************************************************************************
	Dim xNumY
%>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>
<%
'--------------------------------------------------
' 振替目的一覧表示部
'--------------------------------------------------
%>
<div id="idList" class="divListFrame" style="height:auto; width:1000px" >
	<table id="MeisaiTable" border="1" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="cell_header cell_center">
			振替目的CD
		</td>
		<td class="cell_header cell_center">
			振替目的
		</td>
		<td class="cell_header cell_center">
			振替先科目制御
		</td>
		<td class="cell_header cell_center">
			振替先科目
		</td>
		<td class="cell_header cell_center">
			振替先店舗部門制御
		</td>
		<td class="cell_header cell_center">
			振替先店舗
		</td>
		<td class="cell_header cell_center">
			振替先部門
		</td>
		<td class="cell_header cell_center">
			振替目的使用制御
		</td>
		<td class="cell_header cell_center">
			設定
		</td>
	</tr>
	
	<% For xNumY = 0 To apintMeisai_HurikaeListCnt-1 %>
		<tr>
		
			<% '振替目的CD %>
			<td class="cell_field cell_right">
				<span id="idCd<%=xNumY%>" value="<%=aparrMeisai_HurikaeList(P_CON_COL_LAYER_MOKUTEKI_CD,xNumY)%>"><%=aparrMeisai_HurikaeList(P_CON_COL_LAYER_MOKUTEKI_CD,xNumY)%></span>
			</td>
			
			<% '振替目的 %>
			<td class="cell_field cell_left">
				<span id="idName<%=xNumY%>" value="<%=aparrMeisai_HurikaeList(P_CON_COL_LAYER_MOKUTEKI_NAME,xNumY)%>"><%=aparrMeisai_HurikaeList(P_CON_COL_LAYER_MOKUTEKI_NAME,xNumY)%></span>
			</td>
			
			<% '振替先科目制御 %>
			<td class="cell_field cell_center">
    				<% Select Case CInt(aparrMeisai_HurikaeList(P_CON_COL_LAYER_KAMOKU_SEIGYO,xNumY)) %>
	    			<% Case P_CON_RDO_KAMOKU_ARI %> <span id="idRdoKamoku<%=xNumY%>" value="科目変更有り">科目変更有り</span>
	    			<% Case P_CON_RDO_KAMOKU_NASHI %> <span id="idRdoKamoku<%=xNumY%>" value="科目変更無し">科目変更無し</span>
	    			<% End Select %>
	    		</span>
			</td>
			
			<% '振替先科目 %>
			<td class="cell_field cell_center">
				<span id="idKamoku<%=xNumY%>" value="<%=aparrMeisai_HurikaeList(P_CON_COL_LAYER_KAMOKU_CD,xNumY)%>">
					<%=aparrMeisai_HurikaeList(P_CON_COL_LAYER_KAMOKU_CD,xNumY)%></span>
			</td>
			
			<% '振替先店舗部門制御 %>
			<td class="cell_field cell_center">
				<% Select Case CInt(aparrMeisai_HurikaeList(P_CON_COL_LAYER_TENPOBUMON_SEIGYO,xNumY)) %>
				<% Case P_CON_RDO_TENPOBUMON_ARI %><span id="idRdoTenpoBumon<%=xNumY%>" value="入力有り">入力有り</span>
				<% Case P_CON_RDO_TENPOBUMON_KOTEI %><span id="idRdoTenpoBumon<%=xNumY%>" value="入力有り（固定）">入力有り（固定）</span>
				<% Case P_CON_RDO_TENPOBUMON_NASHI %><span id="idRdoTenpoBumon<%=xNumY%>" value="入力無し（自店舗自部門）">入力無し（自店舗自部門）</span>
				<% End Select %>
			</td>
			
			<% '振替先店舗 %>
			<td class="cell_field cell_center">
				<%= aparrMeisai_HurikaeList(P_CON_COL_LAYER_TENPO_CD,xNumY) %>
			</td>
			
			<% '振替先部門 %>
			<td class="cell_field cell_center">
				<%= aparrMeisai_HurikaeList(P_CON_COL_LAYER_BUMON_CD,xNumY) %>
			</td>
			
			<% '振替目的使用制御 %>
			<td class="cell_field cell_center">
				<% Select Case CInt(aparrMeisai_HurikaeList(P_CON_COL_LAYER_SHIYOU_SEIGYO,xNumY)) %>
				<% Case P_CON_RDO_SHIYOU_HONBUTENPO %><span id="idRdoShiyou<%=xNumY%>" value="本部、店舗で使用">本部、店舗で使用</span>
				<% Case P_CON_RDO_SHIYOU_HONBU %><span id="idRdoShiyou<%=xNumY%>" value="本部のみ使用">本部のみ使用</span>
				<% Case P_CON_RDO_SHIYOU_TENPO %><span id="idRdoShiyou<%=xNumY%>" value="店舗のみ使用">店舗のみ使用</span>
				<% End Select %>
			</td>
			
			<% '設定%>
			<td class="cell_field cell_center">
				<img src="<% = IMG_SETTING %>" id="imgSetting<%=xNumY%>" name="imgSetting" alt="設定" class="img_button" 
				    onclick="asjSetCd('<%=aparrMeisai_HurikaeList(P_CON_COL_LAYER_MOKUTEKI_CD,xNumY)%>');
				             asjLayerShow('<%=P_CON_LAYER_MODE_UPDATE%>');">
				    
				    <input type="hidden" name="hidKeyCd">
			</td>
		</tr>
	<% Next %>
</table>
</div>

<% '追加ボタン'%>
<img src="<% = IMG_ADD %>" id="imgAdd" name="imgAdd" alt="追加" class="img_button" style="margin-top:5px; visibility:hidden;"
    onclick="asjLayerShow('<%=P_CON_LAYER_MODE_INSERT%>');">

<% '追加ボタンの位置設定 %>
<script>
    var xele = document.getElementById("MeisaiTable");
    var xbounds = xele.getBoundingClientRect();
    document.getElementById("imgAdd").style.marginLeft = (xbounds.right - 74);
    document.getElementById("imgAdd").style.visibility = "visible";
</script>
    
<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idInsertLayer" class="PopupWrapper" style="width: 745px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser" style="float:right;">
	<div class="divTitleBox1 divTitleBox1Red">
	    <div class="divTitleBox2 divTitleBox2Red">
			<div class="divTitleBox3"><% = P_CON_TITLE_LAYER %></div>
		</div>
	</div><br>

	<div id="idInsertLayerMeisai">
	</div>
	
</div>


<%
End Sub
%>