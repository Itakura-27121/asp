<!-- guidance_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_Guidance()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Guidance()
'*  機能概要    : ガイダンス表示部のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
<select id="selGuidanceSelection_Default" class="nodisp">
	<option value="<% = P_CON_GUIDANCE_FIRST %>">--業務選択--</option>
	<option value="<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TANI %>">発注分類設定単位</option>
	<option value="<% = P_CON_GUIDANCE_SUPPORT_TANI %>">支援単位</option>
	<option value="<% = P_CON_GUIDANCE_GYOTAI %>">業態</option>
	<option value="<% = P_CON_GUIDANCE_TENPO %>">店舗</option>
	<option value="<% = P_CON_GUIDANCE_HACCHU_BUNRUI %>">発注分類</option>
	<option value="<% = P_CON_GUIDANCE_SUPPORT_PATTERN %>">支援パターン</option>
	<option value="<% = P_CON_GUIDANCE_REGIST_METHOD %>">登録方法</option>
	<option value="<% = P_CON_GUIDANCE_DELETE_JYOKEN %>">削除条件</option>
	<option value="<% = P_CON_GUIDANCE_MEISAI_DISPLAY_TANI %>">明細表示単位</option>
	<option value="<% = P_CON_GUIDANCE_DISPLAY_COUNT %>">表示件数</option>
	<option value="<% = P_CON_GUIDANCE_MENU_GROUP %>">メニューグループ</option>
	<option value="<% = P_CON_GUIDANCE_MENU_BUMON %>">メニュー部門</option>
	<option value="<% = P_CON_GUIDANCE_MENU_BUNRUI_1 %>">メニュー分類１</option>
	<option value="<% = P_CON_GUIDANCE_MENU_BUNRUI_2 %>">メニュー分類２</option>
	<option value="<% = P_CON_GUIDANCE_MENU_CODE %>">メニューコード</option>
	<option value="<% = P_CON_GUIDANCE_MENU_NAME %>">メニュー名称</option>
	<option value="<% = P_CON_GUIDANCE_RECIPE_UPDATE_DATE %>">レシピ更新日</option>
	<option value="<% = P_CON_GUIDANCE_MENU_KIKAN %>">利用可能メニュー</option>
	<option value="<% = P_CON_GUIDANCE_TAISHO_KIKAN %>">実績データ対象期間</option>
	<option value="<% = P_CON_GUIDANCE_BUMON %>">部門</option>
	<option value="<% = P_CON_GUIDANCE_SHIIRESAKI %>">仕入先</option>
	<option value="<% = P_CON_GUIDANCE_DAI_BUNRUI %>">食材大分類</option>
	<option value="<% = P_CON_GUIDANCE_CHU_BUNRUI %>">食材中分類</option>
</select>
<select id="selGuidanceSelection_CmdJyokenRegist" class="nodisp">
	<option value="<% = P_CON_GUIDANCE_FIRST %>">--業務選択--</option>
	<option value="<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TANI %>">発注分類設定単位</option>
	<option value="<% = P_CON_GUIDANCE_SUPPORT_TANI %>">支援単位</option>
	<option value="<% = P_CON_GUIDANCE_GYOTAI %>">業態</option>
	<option value="<% = P_CON_GUIDANCE_TENPO %>">店舗</option>
	<option value="<% = P_CON_GUIDANCE_HACCHU_BUNRUI %>">発注分類</option>
	<option value="<% = P_CON_GUIDANCE_SUPPORT_PATTERN %>">支援パターン</option>
	<option value="<% = P_CON_GUIDANCE_REGIST_METHOD %>">登録方法</option>
	<option value="<% = P_CON_GUIDANCE_DELETE_JYOKEN %>">削除条件</option>
	<option value="<% = P_CON_GUIDANCE_MEISAI_DISPLAY_TANI %>">明細表示単位</option>
	<option value="<% = P_CON_GUIDANCE_DISPLAY_COUNT %>">表示件数</option>
	<option value="<% = P_CON_GUIDANCE_MENU_GROUP %>">メニューグループ</option>
	<option value="<% = P_CON_GUIDANCE_MENU_BUMON %>">メニュー部門</option>
	<option value="<% = P_CON_GUIDANCE_MENU_BUNRUI_1 %>">メニュー分類１</option>
	<option value="<% = P_CON_GUIDANCE_MENU_BUNRUI_2 %>">メニュー分類２</option>
	<option value="<% = P_CON_GUIDANCE_MENU_CODE %>">メニューコード</option>
	<option value="<% = P_CON_GUIDANCE_MENU_NAME %>">メニュー名称</option>
	<option value="<% = P_CON_GUIDANCE_RECIPE_UPDATE_DATE %>">レシピ更新日</option>
	<option value="<% = P_CON_GUIDANCE_MENU_KIKAN %>">利用可能メニュー</option>
	<option value="<% = P_CON_GUIDANCE_TAISHO_KIKAN %>">実績データ対象期間</option>
	<option value="<% = P_CON_GUIDANCE_BUMON %>">部門</option>
	<option value="<% = P_CON_GUIDANCE_SHIIRESAKI %>">仕入先</option>
	<option value="<% = P_CON_GUIDANCE_DAI_BUNRUI %>">食材大分類</option>
	<option value="<% = P_CON_GUIDANCE_CHU_BUNRUI %>">食材中分類</option>
	<option value="<% = P_CON_GUIDANCE_FINISH_JYOKEN_REGIST %>">条件指定登録</option>
</select>
<select id="selGuidanceSelection_CmdPatternRegist" class="nodisp">
	<option value="<% = P_CON_GUIDANCE_FIRST %>">--業務選択--</option>
	<option value="<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TANI %>">発注分類設定単位</option>
	<option value="<% = P_CON_GUIDANCE_SUPPORT_TANI %>">支援単位</option>
	<option value="<% = P_CON_GUIDANCE_GYOTAI %>">業態</option>
	<option value="<% = P_CON_GUIDANCE_TENPO %>">店舗</option>
	<option value="<% = P_CON_GUIDANCE_HACCHU_BUNRUI %>">発注分類</option>
	<option value="<% = P_CON_GUIDANCE_SUPPORT_PATTERN %>">支援パターン</option>
	<option value="<% = P_CON_GUIDANCE_REGIST_METHOD %>">登録方法</option>
	<option value="<% = P_CON_GUIDANCE_DELETE_JYOKEN %>">削除条件</option>
	<option value="<% = P_CON_GUIDANCE_MEISAI_DISPLAY_TANI %>">明細表示単位</option>
	<option value="<% = P_CON_GUIDANCE_DISPLAY_COUNT %>">表示件数</option>
	<option value="<% = P_CON_GUIDANCE_FINISH_PATTERN_REGIST %>">パターン利用登録</option>
</select>
<select id="selGuidanceSelection_CmdObPattern" class="nodisp">
	<option value="<% = P_CON_GUIDANCE_FIRST %>">--業務選択--</option>
	<option value="<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TANI %>">発注分類設定単位</option>
	<option value="<% = P_CON_GUIDANCE_SUPPORT_TANI %>">支援単位</option>
	<option value="<% = P_CON_GUIDANCE_GYOTAI %>">業態</option>
	<option value="<% = P_CON_GUIDANCE_TENPO %>">店舗</option>
	<option value="<% = P_CON_GUIDANCE_HACCHU_BUNRUI %>">発注分類</option>
	<option value="<% = P_CON_GUIDANCE_SUPPORT_PATTERN %>">支援パターン</option>
	<option value="<% = P_CON_GUIDANCE_REGIST_METHOD %>">登録方法</option>
	<option value="<% = P_CON_GUIDANCE_DELETE_JYOKEN %>">削除条件</option>
	<option value="<% = P_CON_GUIDANCE_MEISAI_DISPLAY_TANI %>">明細表示単位</option>
	<option value="<% = P_CON_GUIDANCE_DISPLAY_COUNT %>">表示件数</option>
	<option value="<% = P_CON_GUIDANCE_FINISH_OB_PATTERN %>">OB登録パターン設定</option>
</select>
<select id="selGuidanceSelection_CmdHistory" class="nodisp">
	<option value="<% = P_CON_GUIDANCE_FIRST %>">--業務選択--</option>
	<option value="<% = P_CON_GUIDANCE_FINISH_HISTORY %>">作成支援実行履歴</option>
</select>
<div class="clearfix">
	<div class="right">
		<select id="selGuidanceSelection" onchange="asOnChangeGuidanceSelect(this.value);" style="width:200px;">
		</select>
		の説明へジャンプ
	</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_FIRST %> divGuidanceTitle">オーダーブック作成支援について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TANI %> divGuidanceTitle">『発注分類設定単位』項目について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_SUPPORT_TANI_GYOTAI %> divGuidanceTitle">『支援単位』項目について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_SUPPORT_TANI_TENPO %> divGuidanceTitle">『支援単位』項目について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_GYOTAI %> divGuidanceTitle">『業態』項目について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_TENPO %> divGuidanceTitle">『店舗』項目について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_HACCHU_BUNRUI %> divGuidanceTitle">『発注分類』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_SUPPORT_PATTERN %> divGuidanceTitle">『支援パターン』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_REGIST_METHOD %> divGuidanceTitle">『登録方法』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_DELETE_JYOKEN %> divGuidanceTitle">『削除条件』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MEISAI_DISPLAY_TANI %> divGuidanceTitle">『明細表示単位』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_DISPLAY_COUNT %> divGuidanceTitle">『表示件数』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MENU_GROUP %> divGuidanceTitle">『メニューグループ』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MENU_BUMON %> divGuidanceTitle">『メニュー部門』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MENU_BUNRUI_1 %> divGuidanceTitle">『メニュー分類１』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MENU_BUNRUI_2 %> divGuidanceTitle">『メニュー分類２』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MENU_CODE %> divGuidanceTitle">『メニューコード』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MENU_NAME %> divGuidanceTitle">『メニュー名称』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_RECIPE_UPDATE_DATE %> divGuidanceTitle">『レシピ更新日』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MENU_KIKAN %> divGuidanceTitle">『利用可能メニュー』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_TAISHO_KIKAN %> divGuidanceTitle">『実績データ対象期間』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_BUMON %> divGuidanceTitle">『部門』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_SHIIRESAKI %> divGuidanceTitle">『仕入先』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_DAI_BUNRUI %> divGuidanceTitle">『食材大分類』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_CHU_BUNRUI %> divGuidanceTitle">『食材中分類』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_FINISH_JYOKEN_REGIST %> divGuidanceTitle">『条件指定登録』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_FINISH_PATTERN_REGIST %> divGuidanceTitle">『パターン利用登録』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_FINISH_OB_PATTERN %> divGuidanceTitle">『OB登録パターン設定』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_FINISH_HISTORY %> divGuidanceTitle">『作成支援実行履歴』について</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_FIRST %> divGuidanceMain">
	<div class="divGuidanceExplain">以下の中から実施したい業務を選んでください。</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_FIRST %>, true, 'CmdJyokenRegist')">画面で条件を指定し、食材をオーダーブックに登録する。</div>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_FIRST %>, true, 'CmdPatternRegist')">あらかじめ登録したパターンを元に、食材をオーダーブックに登録する。</div>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_FIRST %>, true, 'CmdObPattern')">パターン利用登録で使用する、パターンを登録する。</div>
		<div>過去に実施した作成支援処理の履歴を閲覧する。　⇒　右上の作成支援実行履歴ボタンを押下してください。<img alt="作成支援実行履歴" style="vertical-align: middle;" src="<%= P_CON_IMG_GUIDANCE_HISTORY %>"></div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TANI %> divGuidanceMain">
	<div class="divGuidanceExplain">どの単位で設定された発注分類を更新対象とするかを指定します。</div>
	<div class="divGuidanceDetail">
		<table>
		<tr>
			<td>業態単位で設定された発注分類が更新対象の場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_HacchuBunruiTani_<%=P_CON_HACCHU_BUNRUI_TANI_GYOTAI%>">
					<input type="radio" id="rdoGuidance_HacchuBunruiTani_<%=P_CON_HACCHU_BUNRUI_TANI_GYOTAI%>"
					 value="<%=P_CON_HACCHU_BUNRUI_TANI_GYOTAI%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TANI %>, true, '<%=P_CON_HACCHU_BUNRUI_TANI_GYOTAI%>')"
					 <% = cfIIf(apblnSearch_ExistGyotai, "", "disabled") %> />業態発注分類
				</label>
			</td>
		</tr>
		<tr>
			<td>店舗単位で設定された発注分類が更新対象の場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_HacchuBunruiTani_<%=P_CON_HACCHU_BUNRUI_TANI_TENPO%>">
					<input type="radio" id="rdoGuidance_HacchuBunruiTani_<%=P_CON_HACCHU_BUNRUI_TANI_TENPO%>"
					 value="<%=P_CON_HACCHU_BUNRUI_TANI_TENPO%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TANI %>, true, '<%=P_CON_HACCHU_BUNRUI_TANI_TENPO%>')"
					 <% = cfIIf(apblnSearch_ExistTenpo, "", "disabled") %> />店舗発注分類
				</label>
			</td>
		</tr>
		</table>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_SUPPORT_TANI_GYOTAI %> divGuidanceMain">
	<div class="divGuidanceDetail">
		<table>
		<tr>
			<td>業態ごとの発注分類に対して設定する場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_SupportTani_Gyotai_<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>">
					<input type="radio" id="rdoGuidance_SupportTani_Gyotai_<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>"
					 value="<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_SUPPORT_TANI %>, true, '<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>')" />業態個別
				</label>
			</td>
		</tr>
		<tr>
			<td>業態共通の発注分類に対して設定する場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_SupportTani_Gyotai_<%=P_CON_SUPPORT_TANI_COMMON%>">
					<input type="radio" id="rdoGuidance_SupportTani_Gyotai_<%=P_CON_SUPPORT_TANI_COMMON%>"
					 value="<%=P_CON_SUPPORT_TANI_COMMON%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_SUPPORT_TANI %>, true, '<%=P_CON_SUPPORT_TANI_COMMON%>')" />業態共通
				</label>
			</td>
		</tr>
		</table>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_SUPPORT_TANI_TENPO %> divGuidanceMain">
	<div class="divGuidanceDetail">
		<table>
		<tr>
			<td>店舗ごとの発注分類に対して設定する場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_SupportTani_Tenpo_<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>">
					<input type="radio" id="rdoGuidance_SupportTani_Tenpo_<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>"
					 value="<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_SUPPORT_TANI %>, true, '<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>')" />店舗個別
				</label>
			</td>
		</tr>
		<tr>
			<td>店舗共通の発注分類に対して設定する場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_SupportTani_Tenpo_<%=P_CON_SUPPORT_TANI_COMMON%>">
					<input type="radio" id="rdoGuidance_SupportTani_Tenpo_<%=P_CON_SUPPORT_TANI_COMMON%>"
					 value="<%=P_CON_SUPPORT_TANI_COMMON%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_SUPPORT_TANI %>, true, '<%=P_CON_SUPPORT_TANI_COMMON%>')" />店舗共通
				</label>
			</td>
		</tr>
		</table>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_GYOTAI %> divGuidanceMain">
	<div class="divGuidanceExplain">表示・更新対象の業態を絞り込む場合に指定します。</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_GYOTAI %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_TENPO %> divGuidanceMain">
	<div class="divGuidanceExplain">表示・更新対象の店舗を絞り込む場合に指定します。</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_TENPO %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_HACCHU_BUNRUI %> divGuidanceMain">
	<div class="divGuidanceExplain">表示・更新対象の発注分類を絞り込む場合に指定します。</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HACCHU_BUNRUI %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_SUPPORT_PATTERN %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブック作成支援を行う元となる支援方法を選択します。</div>
	<div class="divGuidanceDetail">
		<table>
		<tr>
			<td>入荷や移動入出庫、棚卸実績データをもとにオーダーブック作成支援を行う場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_SupportPattern_<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO%>">
					<input type="radio" id="rdoGuidance_SupportPattern_<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO%>"
					 value="<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_SUPPORT_PATTERN %>, true, '<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO%>')" />入出庫棚卸実績
				</label>
			</td>
		</tr>
		<tr>
			<td>入荷や移動入出庫、棚卸実績(但し理論在庫>0)データをもとにオーダーブック作成支援を行う場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_SupportPattern_<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO_PLUS%>">
					<input type="radio" id="rdoGuidance_SupportPattern_<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO_PLUS%>"
					 value="<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO_PLUS%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_SUPPORT_PATTERN %>, true, '<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO_PLUS%>')" />入出庫棚卸実績（理論在庫＞0）
				</label>
			</td>
		</tr>
		<% If apblnSearch_DisplayRecipe Then %>
		<tr>
			<td>レシピ登録した食材データをもとにオーダーブック作成支援を行う場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_SupportPattern_<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>">
					<input type="radio" id="rdoGuidance_SupportPattern_<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>"
					 value="<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_SUPPORT_PATTERN %>, true, '<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>')" />レシピ登録食材
				</label>
			</td>
		</tr>
		<% End If %>
		</table>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_REGIST_METHOD %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブック作成支援を行う食材の登録方法を選択します。</div>
	<div class="divGuidanceDetail">
		<table>
		<tr>
			<td>オーダーブックに登録条件に合致した食材データを追加したい場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_RegistMethod_<%=P_CON_REGIST_METHOD_ADD%>">
					<input type="radio" id="rdoGuidance_RegistMethod_<%=P_CON_REGIST_METHOD_ADD%>"
					 value="<%=P_CON_REGIST_METHOD_ADD%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_REGIST_METHOD %>, true, '<%=P_CON_REGIST_METHOD_ADD%>')" />追加
				</label>
			</td>
		</tr>
		<tr>
			<td>オーダーブックから削除条件に合致した食材データを削除したい場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_RegistMethod_<%=P_CON_REGIST_METHOD_DELETE%>">
					<input type="radio" id="rdoGuidance_RegistMethod_<%=P_CON_REGIST_METHOD_DELETE%>"
					 value="<%=P_CON_REGIST_METHOD_DELETE%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_REGIST_METHOD %>, true, '<%=P_CON_REGIST_METHOD_DELETE%>')" />削除
				</label>
			</td>
		</tr>
		<tr>
			<td>オーダブックに登録条件に合致した食材データの登録、および削除条件に合致した食材データの削除を行いたい場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_RegistMethod_<%=P_CON_REGIST_METHOD_ADD_DEL%>">
					<input type="radio" id="rdoGuidance_RegistMethod_<%=P_CON_REGIST_METHOD_ADD_DEL%>"
					 value="<%=P_CON_REGIST_METHOD_ADD_DEL%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_REGIST_METHOD %>, true, '<%=P_CON_REGIST_METHOD_ADD_DEL%>')" />追加＋削除
				</label>
			</td>
		</tr>
		</table>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_DELETE_JYOKEN %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブックから削除する食材の条件を指定します。</div>
	<div class="divGuidanceDetail">
		「２ヶ月」と指定した場合、オーダーブック登録から２ヶ月以上経過し、且つ、その間入出庫棚卸実績が無い食材がオーダーブックからの削除対象となります。<br>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_DELETE_JYOKEN %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_MEISAI_DISPLAY_TANI %> divGuidanceMain">
	<div class="divGuidanceExplain">明細に表示するデータ内容を選択します。</div>
	<div class="divGuidanceDetail">
		<table>
		<tr>
			<td>メニューデータを介さずに、発注分類ごとにオーダーブック登録する/しないを選択したい場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_MeisaiDisplayTani_<%=P_CON_MEISAI_DISPLAY_TANI_HACCHU_BUNRUI%>">
					<input type="radio" id="rdoGuidance_MeisaiDisplayTani_<%=P_CON_MEISAI_DISPLAY_TANI_HACCHU_BUNRUI%>"
					 value="<%=P_CON_MEISAI_DISPLAY_TANI_HACCHU_BUNRUI%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MEISAI_DISPLAY_TANI %>, true, '<%=P_CON_MEISAI_DISPLAY_TANI_HACCHU_BUNRUI%>')" />発注分類
				</label>
			</td>
		</tr>
		<tr>
			<td>メニューデータからオーダーブック登録する/しないを選択したい場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_MeisaiDisplayTani_<%=P_CON_MEISAI_DISPLAY_TANI_MENU%>">
					<input type="radio" id="rdoGuidance_MeisaiDisplayTani_<%=P_CON_MEISAI_DISPLAY_TANI_MENU%>"
					 value="<%=P_CON_MEISAI_DISPLAY_TANI_MENU%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MEISAI_DISPLAY_TANI %>, true, '<%=P_CON_MEISAI_DISPLAY_TANI_MENU%>')" />メニュー
				</label>
			</td>
		</tr>
		</table>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_DISPLAY_COUNT %> divGuidanceMain">
	<div class="divGuidanceExplain">明細に表示する表示件数を選択します。</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_DISPLAY_COUNT %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_MENU_GROUP %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブックへの追加/削除対象となるメニューを絞り込む場合に指定します。</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENU_GROUP %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_MENU_BUMON %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブックへの追加/削除対象となるメニューを絞り込む場合に指定します。</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENU_BUMON %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_MENU_BUNRUI_1 %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブックへの追加/削除対象となるメニューを絞り込む場合に指定します。</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENU_BUNRUI_1 %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_MENU_BUNRUI_2 %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブックへの追加/削除対象となるメニューを絞り込む場合に指定します。</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENU_BUNRUI_2 %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_MENU_CODE %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブックへの追加/削除対象となるメニューを絞り込む場合に指定します。（メニューコードは、「値指定」「複数指定」「前方一致」「範囲指定」での入力が可能です）</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENU_CODE %>, true, '')">次へ進む</div><br>
		※値指定：メニューコードを１つに絞り込む際に指定します。<br>
		　複数指定：複数のメニューコードを入力する際に指定します。（１つのメニュー コードごとに改行して入力してください）<br>
		　前方一致："メニューコードの頭が「6」で始まるメニュー"などで絞り込む場合に指定します。<br>
		　範囲指定："1000000～1999999" など範囲を指定してメニューを絞り込む場合に指定します。
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_MENU_NAME %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブックへの追加/削除対象となるメニューを絞り込む場合に指定します。</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENU_NAME %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_RECIPE_UPDATE_DATE %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブックへの追加/削除対象となるメニューを絞り込む場合に指定します。（指定レシピ更新日以降に更新されたレシピ）</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_RECIPE_UPDATE_DATE %>, true, '    /  /  ')">指定しない</div>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_RECIPE_UPDATE_DATE %>, true, '<% = apstrSystemDate %>')">システム日付を設定する</div>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_RECIPE_UPDATE_DATE %>, true, '<% = apstrRecipeUpdateDateDetault %>')">前回作成支援実行日を設定する</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_MENU_KIKAN %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブックへの追加/削除対象となるメニューを絞り込む場合に指定します。（指定利用可能メニュー内に利用可能なメニュー）</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENU_KIKAN %>, true, '    /  /  ')">指定しない</div>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENU_KIKAN %>, true, '<% = apstrSystemDate %>')">システム日付以降を設定する</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_TAISHO_KIKAN %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブックへの追加/削除対象となる食材を絞り込む場合に指定します。（指定期間内に入出庫棚卸実績がある食材）</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_TAISHO_KIKAN %>, true, '<% = apstr1MonthBefore %>')">過去１ヶ月間を指定する</div>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_TAISHO_KIKAN %>, true, '<% = apstr2MonthBefore %>')">過去２ヶ月間を指定する</div>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_TAISHO_KIKAN %>, true, '<% = apstr3MonthBefore %>')">過去３ヶ月間を指定する</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_BUMON %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブックへの追加/削除対象となる食材を絞り込む場合に指定します。（指定部門で実績のある食材）</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_BUMON %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_SHIIRESAKI %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブックへの追加/削除対象となる食材を絞り込む場合に指定します。（指定仕入先で取引のある食材）</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_SHIIRESAKI %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_DAI_BUNRUI %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブックへの追加/削除対象となる食材を絞り込む場合に指定します。（指定大分類で設定されている食材）</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_DAI_BUNRUI %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_CHU_BUNRUI %> divGuidanceMain">
	<div class="divGuidanceExplain">オーダーブックへの追加/削除対象となる食材を絞り込む場合に指定します。（指定中分類で設定されている食材）</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_CHU_BUNRUI %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_FINISH_JYOKEN_REGIST %> divGuidanceMain">
	<div class="divGuidanceExplain">条件指定登録を行います。</div>
	<div class="divGuidanceDetail">
		<div>左上の条件指定登録ボタンを押下してください。　⇒　<img alt="条件指定登録" style="vertical-align: middle;" src="<%= P_CON_IMG_GUIDANCE_JYOKEN_REGIST %>"></div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_FINISH_PATTERN_REGIST %> divGuidanceMain">
	<div class="divGuidanceExplain">パターン利用登録を行います。</div>
	<div class="divGuidanceDetail">
		<div>左上のパターン利用登録ボタンを押下してください。　⇒　<img alt="ﾊﾟﾀｰﾝ利用登録" style="vertical-align: middle;" src="<%= P_CON_IMG_GUIDANCE_PATTERN_REGIST %>"></div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_FINISH_OB_PATTERN %> divGuidanceMain">
	<div class="divGuidanceExplain">OB登録パターン設定を行います。</div>
	<div class="divGuidanceDetail">
		<div>左上のOB登録パターン設定ボタンを押下してください。　⇒　<img alt="OB登録ﾊﾟﾀｰﾝ設定" style="vertical-align: middle;" src="<%= P_CON_IMG_GUIDANCE_OB_PATTERN %>"></div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_FINISH_HISTORY %> divGuidanceMain">
	<div class="divGuidanceExplain">作成支援実行履歴を行います。</div>
	<div class="divGuidanceDetail">
		<div>右上の作成支援実行履歴ボタンを押下してください。　⇒　<img alt="作成支援実行履歴" style="vertical-align: middle;" src="<%= P_CON_IMG_GUIDANCE_HISTORY %>"></div>
	</div>
</div>

<%
End Sub
%>
