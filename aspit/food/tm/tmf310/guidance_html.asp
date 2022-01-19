<!-- guidance_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_MenuGuidance()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MenuGuidance() 
'*  機能概要    : メニューレシピのガイダンス
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>

<div class="clearfix">
	<div class="right">
		<select id="selGuidanceSelection" onchange="asOnChangeGuidanceSelect(this.value);" style="min-width:200px;">
			<option value="<% = P_CON_GUIDANCE_FIRST %>">メニューレシピマスタの機能について</option>
			<option value="<% = P_CON_GUIDANCE_MEISAITANI %>">『明細表示単位』について</option>
			<option value="<% = P_CON_GUIDANCE_GYOTAI %>">『業態名』について</option>
			<option value="<% = P_CON_GUIDANCE_TENPO %>">『店舗名』について</option>
			<option value="<% = P_CON_GUIDANCE_MENUTYUSYUTUJOKEN %>">メニューの検索について</option>
			<option value="<% = P_CON_GUIDANCE_MENUGROUP %>">『メニューグループ』について</option>
			<option value="<% = P_CON_GUIDANCE_MENUBUMON %>">『メニュー部門』について</option>
			<option value="<% = P_CON_GUIDANCE_MENUBUNRUI1 %>">『メニュー分類1』について</option>
			<option value="<% = P_CON_GUIDANCE_MENUBUNRUI2 %>">『メニュー分類2』について</option>
			<option value="<% = P_CON_GUIDANCE_MENUCODE %>">『メニューコード』について</option>
			<option value="<% = P_CON_GUIDANCE_MENUMEISYO %>">『メニュー名称』について</option>
			<option value="<% = P_CON_GUIDANCE_TAISYOBI %>">『対象日』について</option>
			<option value="<% = P_CON_GUIDANCE_SYOKUZAISITEI %>">『食材指定』について</option>
			<option value="<% = P_CON_GUIDANCE_SYOKUZAICODE %>">『食材コード』について</option>
			<option value="<% = P_CON_GUIDANCE_SYOKUZAIMEISYO %>">『食材名称』について</option>
		</select>
		の説明へジャンプ
	</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_FIRST %> divGuidanceTitle">メニューレシピマスタの機能について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MEISAITANI %> divGuidanceTitle">『明細表示単位』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_GYOTAI %> divGuidanceTitle">『業態名』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_TENPO %> divGuidanceTitle">『店舗名』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MENUTYUSYUTUJOKEN %> divGuidanceTitle">メニューの検索について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MENUGROUP %> divGuidanceTitle">『メニューグループ』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MENUBUMON %> divGuidanceTitle">『メニュー部門』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MENUBUNRUI1 %> divGuidanceTitle">『メニュー分類1』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MENUBUNRUI2 %> divGuidanceTitle">『メニュー分類2』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MENUCODE %> divGuidanceTitle">『メニューコード』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_MENUMEISYO %> divGuidanceTitle">『メニュー名称』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_TAISYOBI %> divGuidanceTitle">『対象日』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_SYOKUZAISITEI %> divGuidanceTitle">『食材指定』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_SYOKUZAICODE %> divGuidanceTitle">『食材コード』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_SYOKUZAIMEISYO %> divGuidanceTitle">『食材名称』について</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_FIRST %> divGuidanceMain">
	<div class="divGuidanceExplain">利用したい機能に応じて画面の遷移、表示を行います</div>
	<div class="divGuidanceDetail">

		<table>
		<tr>
			<td>レシピデータのアップロードを行いたい場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				『アップロード』ボタン押下
			</td>
		</tr>
		<tr>
			<td>過去に行ったレシピデータアップロードの履歴、処理結果、エラー内容の確認を行いたい場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				『アップロード履歴』ボタン押下
			</td>
		</tr>
		<tr>
			<td>半製品レシピ操作を行いたい場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				『半製品レシピ』ボタン押下
			</td>
		</tr>
		<tr>
			<td>メニューレシピの設定確認、レシピ修正、原価更新等を行いたい場合</td>
			<td>　⇒　</td>
			<td>
				<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_FIRST %>, true, '')">検索条件設定</div>
			</td>
		</tr>
		</table>
	</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_MEISAITANI %> divGuidanceMain">
	<div class="divGuidanceExplain">検索結果の表示をどの単位で行うかを選択します</div>
	<div class="divGuidanceDetail">
		<table>
		<tr>
			<td>業態、店舗毎の業態メニュー、店舗メニューの設定状況を確認したい場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_MeisaiTani_<%=P_CON_MENUTANI_GYOTAITENPO%>">
					<input type="radio" id="rdoGuidance_MeisaiTani_<%=P_CON_MENUTANI_GYOTAITENPO%>"
					 value="<%=P_CON_MENUTANI_GYOTAITENPO%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MEISAITANI %>, true, '<%=P_CON_MENUTANI_GYOTAITENPO%>')">
					 業態/店舗
				</label>
			</td>
		</tr>
		<tr>
			<td>メニュー単位ではなく業態、店舗単位でまとめて処理を行いたい場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_HacchuBunruiTani2_<%=P_CON_MENUTANI_GYOTAITENPO%>">
					<input type="radio" id="rdoGuidance_HacchuBunruiTani2_<%=P_CON_MENUTANI_GYOTAITENPO%>"
					 value="<%=P_CON_MENUTANI_GYOTAITENPO%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MEISAITANI %>, true, '<%=P_CON_MENUTANI_GYOTAITENPO%>')">
					 業態/店舗
				</label>
			</td>
		</tr>
		<tr>
			<td>業態メニューに対してメニュー単位での処理を行いたい場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_HacchuBunruiTani2_<%=P_CON_MENUTANI_GYOTAI%>">
					<input type="radio" id="rdoGuidance_HacchuBunruiTani2_<%=P_CON_MENUTANI_GYOTAI%>"
					 value="<%=P_CON_MENUTANI_GYOTAI%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MEISAITANI %>, true, '<%=P_CON_MENUTANI_GYOTAI%>')">
					 業態メニュー
				</label>
			</td>
		</tr>
		<tr>
			<td>店舗メニューに対してメニュー単位での処理を行いたい場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_HacchuBunruiTani2_<%=P_CON_MENUTANI_TENPO%>">
					<input type="radio" id="rdoGuidance_HacchuBunruiTani2_<%=P_CON_MENUTANI_TENPO%>"
					 value="<%=P_CON_MENUTANI_TENPO%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MEISAITANI %>, true, '<%=P_CON_MENUTANI_TENPO%>')">
					 店舗メニュー
				</label>
			</td>
		</tr>
		<tr>
			<td colspan="3">※”業態/店舗”の画面から業態メニュー、店舗メニューの画面へ遷移可能</td>
		</tr>
		<tr>
			<td colspan="3">※”業態/店舗”の業態名、店舗名による絞込みは、合致した条件のみ表示されます(AND条件)</td>
		</tr>
		</table>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_GYOTAI %> divGuidanceMain">
	<div class="divGuidanceExplain">指定業態を検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>複数業態を選択、選択解除する場合はCtrlキーを押下しながら対象の業態をクリックして下さい
				</td>
			</tr>
			<tr>
				<td>”選択無し”が選択されている場合は業態の絞込みは行われません
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_GYOTAI %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_TENPO %> divGuidanceMain">
	<div class="divGuidanceExplain">指定店舗を検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>複数店舗を選択、選択解除する場合はCtrlキーを押下しながら対象の店舗をクリックして下さい
				</td>
			</tr>
			<tr>
				<td>”選択無し”が選択されている場合は店舗の絞込みは行われません
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_TENPO %>, true, '')">次へ進む</div>
	</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_MENUTYUSYUTUJOKEN %> divGuidanceMain">
	<div class="divGuidanceExplain">入力した条件に一致するメニューを検索対象とします</div>
	<div class="divGuidanceDetail">

		<table>
		<tr>
			<td>メニュー情報を指定する事により検索対象となるメニューの絞込みを行う場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENUTYUSYUTUJOKEN %>, true, '')">『メニュー抽出条件』</div>
			</td>
		</tr>
		<tr>
			<td>レシピ食材により検索対象となるメニューの絞込みを行う場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_TAISYOBI %>, true, '')">『レシピ食材情報』</div>
			</td>
		</tr>
		<tr>
			<td>条件の絞込みを終了し、検索を実行する場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				『検索実行』ボタン押下
			</td>
		</tr>
		</table>
	</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_MENUGROUP %> divGuidanceMain">
	<div class="divGuidanceExplain">指定メニューグループに属するメニューを検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>複数メニューグループを選択、選択解除する場合はCtrlキーを押下しながら
				</td>
			</tr>
			<tr>
				<td>対象のメニューグループをクリックして下さい
				</td>
			</tr>
			<tr>
				<td>”選択無し”が選択されている場合はメニューグループによるメニューの絞込みは行われません
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENUGROUP %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_MENUBUMON %> divGuidanceMain">
	<div class="divGuidanceExplain">指定メニュー部門に属するメニューを検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>複数メニュー部門を選択、選択解除する場合はCtrlキーを押下しながら
				</td>
			</tr>
			<tr>
				<td>対象のメニュー部門をクリックして下さい
				</td>
			</tr>
			<tr>
				<td>”選択無し”が選択されている場合はメニュー部門によるメニューの絞込みは行われません
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENUBUMON %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_MENUBUNRUI1 %> divGuidanceMain">
	<div class="divGuidanceExplain">指定メニュー分類に属するメニューを検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>複数メニュー分類1を選択、選択解除する場合はCtrlキーを押下しながら
				</td>
			</tr>
			<tr>
				<td>対象のメニュー分類1をクリックして下さい
				</td>
			</tr>
			<tr>
				<td>”選択無し”が選択されている場合はメニュー分類1によるメニューの絞込みは行われません
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENUBUNRUI1 %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_MENUBUNRUI2 %> divGuidanceMain">
	<div class="divGuidanceExplain">指定メニュー分類に属するメニューを検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>複数メニュー分類2を選択、選択解除する場合はCtrlキーを押下しながら
				</td>
			</tr>
			<tr>
				<td>対象のメニュー分類2をクリックして下さい
				</td>
			</tr>
			<tr>
				<td>”選択無し”が選択されている場合はメニュー分類2によるメニューの絞込みは行われません
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENUBUNRUI2 %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_MENUCODE %> divGuidanceMain">
	<div class="divGuidanceExplain">入力メニューコードが一致するメニューを検索対象とします（メニューコードは、「値指定」「複数指定」「前方一致」「範囲指定」での入力が可能です）</div>
	<div class="divGuidanceDetail">
		※値指定：メニューコードを１つに絞り込む際に指定します。<br>
		　 複数指定：複数のメニューコードを入力する際に指定します。（１つのメニュー コードごとに改行して入力してください）<br>
		　 前方一致："メニューコードの頭が「6」で始まるメニュー"などで絞り込む場合に指定します。<br>
		　 範囲指定："1000000～1999999" など範囲を指定してメニューを絞り込む場合に指定します。<br>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENUCODE %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_MENUMEISYO %> divGuidanceMain">
	<div class="divGuidanceExplain">入力文字列とメニュー名称が部分一致するメニューを検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>検索したいメニューの名称が分かっている場合にこの条件を入力して下さい
				</td>
			</tr>
			<tr>
				<td>入力文字列を名称の一部分に含む全てのメニューが検索対象となります
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_MENUMEISYO %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_TAISYOBI %> divGuidanceMain">
	<div class="divGuidanceExplain">指定日付の時点で利用可能なメニューを検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>指定日付時点のレシピを元に明細の表示、原価更新、食材指定変更を行います
				</td>
			</tr>
			<tr>
				<td>&nbsp;
				</td>
			</tr>
			<tr>
				<td>レシピ食材によって検索対象となるメニューの絞込みを行う場合</td>
				<td>　⇒　</td>
				<td style="margin-top: 7px">
					<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_TAISYOBI %>, true, '')">『レシピ食材情報』</div>
				</td>
			</tr>
			<tr>
				<td>条件の絞込みを終了し、検索を実行する場合</td>
				<td>　⇒　</td>
				<td style="margin-top: 7px">
					『検索実行』ボタン押下
				</td>
			</tr>
		</table>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_SYOKUZAISITEI %> divGuidanceMain">
	<div class="divGuidanceExplain">指定食材をレシピに含むメニューのみを検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>ピンポイントで食材指定する場合にこの条件を入力して下さい</td>
				<td>　⇒　</td>
				<td style="margin-top: 7px">
					”食材指定”横の虫眼鏡をクリックし、指定食材を選択
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_SYOKUZAISITEI %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_SYOKUZAICODE %> divGuidanceMain">
	<div class="divGuidanceExplain">検索したいレシピ食材のＣＤが分かっている場合にこの条件を入力して下さい（食材コードは、「値指定」「複数指定」「前方一致」「範囲指定」での入力が可能です）</div>
	<div class="divGuidanceDetail">
		※値指定   ：食材コードを１つに絞り込む際に指定します。<br>
		　 複数指定：複数の食材コードを入力する際に指定します。（１つの食材コードごとに改行して入力してください）<br>
		　 前方一致："食材コードの頭が「6」で始まる食材"などで絞り込む場合に指定します。<br>
		　 範囲指定："1000000～1999999" など範囲を指定して食材を絞り込む場合に指定します。<br>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_SYOKUZAICODE %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_SYOKUZAIMEISYO %> divGuidanceMain">
	<div class="divGuidanceExplain">入力文字列とレシピ食材名称が部分一致するレシピ食材を検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>検索したいレシピ食材の名称が分かっている場合にこの条件を入力して下さい
				</td>
			</tr>
			<tr>
				<td>入力文字列を名称の一部分に含む全てのレシピ食材が検索対象となります
				</td>
			</tr>
		</table>
		<br>
		<table>
		<tr>
			<td>条件の絞込みを終了し、検索を実行する場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				『検索実行』ボタン押下
			</td>
		</tr>
		</table>
	</div>
</div>

<%
end sub

Sub asCreateHtml_HanseihinGuidance()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HanseihinGuidance() 
'*  機能概要    : 半製品レシピのガイダンス
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<div class="clearfix">
	<div class="right">
		<select id="selGuidanceSelection" onchange="asOnChangeGuidanceSelect(this.value);" style="min-width:200px;">
			<option value="<% = P_CON_GUIDANCE_HANSEIHIN_FIRST %>">半製品レシピマスタの機能について</option>
			<%if cint(apintHanseihinKanriKbn) = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO then%>
			<option value="<% = P_CON_GUIDANCE_HANSEIHIN_RECIPETANI %>">『レシピ設定単位』について</option>
			<option value="<% = P_CON_GUIDANCE_HANSEIHIN_TENPO %>">『店舗名』について</option>
			<%end if%>
			<option value="<% = P_CON_GUIDANCE_HANSEIHIN_TYUSYUTUJOKEN %>">半製品検索について</option>
			<option value="<% = P_CON_GUIDANCE_HANSEIHIN_CODE %>">『コード』について</option>
			<option value="<% = P_CON_GUIDANCE_HANSEIHIN_MEISYO %>">『名称』について</option>
			<option value="<% = P_CON_GUIDANCE_HANSEIHIN_TAISYOBI %>">『対象日』について</option>
			<option value="<% = P_CON_GUIDANCE_HANSEIHIN_DAIBUNRUI %>">『大分類』について</option>
			<option value="<% = P_CON_GUIDANCE_HANSEIHIN_CHUBUNRUI %>">『中分類』について</option>
			<option value="<% = P_CON_GUIDANCE_HANSEIHIN_HAISOBUMON %>">『配送部門』について</option>
			<option value="<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAISITEI %>">『食材指定』について</option>
			<option value="<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAICODE %>">『食材コード』について</option>
			<option value="<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAIMEISYO %>">『食材名称』について</option>
		</select>
		の説明へジャンプ
	</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_FIRST %> divGuidanceTitle">半製品レシピマスタの機能について</div>
	<%if cint(apintHanseihinKanriKbn) = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO then%>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_RECIPETANI %> divGuidanceTitle">『レシピ設定単位』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_TENPO %> divGuidanceTitle">『店舗名』について</div>
	<%end if%>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_TYUSYUTUJOKEN %> divGuidanceTitle">半製品検索について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_CODE %> divGuidanceTitle">『コード』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_MEISYO %> divGuidanceTitle">『名称』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_TAISYOBI %> divGuidanceTitle">『対象日』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_DAIBUNRUI %> divGuidanceTitle">『大分類』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_CHUBUNRUI %> divGuidanceTitle">『中分類』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_HAISOBUMON %> divGuidanceTitle">『配送部門』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAISITEI %> divGuidanceTitle">『食材指定』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAICODE %> divGuidanceTitle">『食材コード』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAIMEISYO %> divGuidanceTitle">『食材名称』について</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_FIRST %> divGuidanceMain">
	<div class="divGuidanceExplain">利用したい機能に応じて画面の遷移、表示を行います</div>
	<div class="divGuidanceDetail">

		<table>
		<tr>
			<td>レシピデータのアップロードを行いたい場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				『アップロード』ボタン押下
			</td>
		</tr>
		<tr>
			<td>過去に行ったレシピデータアップロードの履歴、処理結果、エラー内容の確認を行いたい場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				『アップロード履歴』ボタン押下
			</td>
		</tr>
		<tr>
			<td>メニューレシピ操作を行いたい場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				『メニューレシピ』ボタン押下
			</td>
		</tr>
		<tr>
			<td>半製品レシピの設定確認、レシピ修正、原価更新等を行いたい場合</td>
			<td>　⇒　</td>
			<td>
				<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_FIRST %>, true, '')">検索条件設定</div>
			</td>
		</tr>
		</table>
	</div>
</div>
<%if cint(apintHanseihinKanriKbn) = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO then%>
<div class="divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_RECIPETANI %> divGuidanceMain">
	<div class="divGuidanceExplain">検索結果の表示をどの単位で行うかを選択します</div>
	<div class="divGuidanceDetail">
		<table>
		<tr>
			<td>企業設定単位に対して半製品単位での処理を行いたい場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_RecipeTani_<%=P_CON_HANSEIHIN_RECIPETANI_KIGYO%>">
					<input type="radio" id="rdoGuidance_RecipeTani_<%=P_CON_HANSEIHIN_RECIPETANI_KIGYO%>"
					 value="<%=P_CON_HANSEIHIN_RECIPETANI_KIGYO%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_RECIPETANI %>, true, '<%=P_CON_HANSEIHIN_RECIPETANI_KIGYO%>')">
					 企業
				</label>
			</td>
		</tr>
		<tr>
			<td>店舗単位に対して半製品単位での処理を行いたい場合</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_RecipeTani_<%=P_CON_HANSEIHIN_RECIPETANI_TENPO%>">
					<input type="radio" id="rdoGuidance_RecipeTani_<%=P_CON_HANSEIHIN_RECIPETANI_TENPO%>"
					 value="<%=P_CON_HANSEIHIN_RECIPETANI_TENPO%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_RECIPETANI %>, true, '<%=P_CON_HANSEIHIN_RECIPETANI_TENPO%>')">
					 店舗
				</label>
			</td>
		</tr>
		</table>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_TENPO %> divGuidanceMain">
	<div class="divGuidanceExplain">指定店舗を検索対象とします</div>
	<div class="divGuidanceDetail">
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_TENPO %>, true, '')">次へ進む</div>
	</div>
</div>
<%end if%>
<div class="divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_TYUSYUTUJOKEN %> divGuidanceMain">
	<div class="divGuidanceExplain">入力した条件に一致する半製品を検索対象とします</div>
	<div class="divGuidanceDetail">

		<table>
		<tr>
			<td>半製品情報を指定する事によって検索対象となる半製品の絞込みを行う場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_TYUSYUTUJOKEN %>, true, '')">『半製品抽出条件』</div>
			</td>
		</tr>
		<tr>
			<td>レシピ食材情報を指定する事によって検索対象となる半製品の絞込みを行う場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_HAISOBUMON %>, true, '')">『レシピ食材情報』</div>
			</td>
		</tr>
		<tr>
			<td>条件の絞込みを終了し、検索を実行する場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				『検索実行』ボタン押下
			</td>
		</tr>
		</table>
	</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_CODE %> divGuidanceMain">
	<div class="divGuidanceExplain">入力半製品コードが一致する半製品を検索対象とします（半製品コードは、「値指定」「複数指定」「前方一致」「範囲指定」での入力が可能です）</div>
	<div class="divGuidanceDetail">
		※値指定：半製品コードを１つに絞り込む際に指定します。<br>
		　 複数指定：複数の半製品コードを入力する際に指定します。（１つの半製品コードごとに改行して入力してください）<br>
		　 前方一致："メニューコードの頭が「6」で始まる半製品"などで絞り込む場合に指定します。<br>
		　 範囲指定："1000000～1999999" など範囲を指定して半製品を絞り込む場合に指定します。<br>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_CODE %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_MEISYO %> divGuidanceMain">
	<div class="divGuidanceExplain">入力文字列と半製品名称が部分一致する半製品を検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>検索したい半製品の名称が分かっている場合にこの条件を入力して下さい
				</td>
			</tr>
			<tr>
				<td>入力文字列を名称の一部分に含む全ての半製品が検索対象となります
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_MEISYO %>, true, '')">次へ進む</div>
	</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_TAISYOBI %> divGuidanceMain">
	<div class="divGuidanceExplain">指定日付の時点で有効な半製品を検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>指定日付時点のレシピを元に明細の表示、原価更新、食材指定変更を行います
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_TAISYOBI %>, true, '')">次へ進む</div>
	</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_DAIBUNRUI %> divGuidanceMain">
	<div class="divGuidanceExplain">指定大分類に属する半製品を検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>複数大分類を選択、選択解除する場合はCtrlキーを押下しながら
				</td>
			</tr>
			<tr>
				<td>対象の大分類をクリックして下さい
				</td>
			</tr>
			<tr>
				<td>”選択無し”が選択されている場合は大分類による半製品の絞込みは行われません
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_DAIBUNRUI %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_CHUBUNRUI %> divGuidanceMain">
	<div class="divGuidanceExplain">指定中分類に属する半製品を検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>複数中分類を選択、選択解除する場合はCtrlキーを押下しながら
				</td>
			</tr>
			<tr>
				<td>対象の中分類をクリックして下さい
				</td>
			</tr>
			<tr>
				<td>”選択無し”が選択されている場合は中分類による半製品の絞込みは行われません
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_CHUBUNRUI %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_HAISOBUMON %> divGuidanceMain">
	<div class="divGuidanceExplain">選択した条件の半製品を検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>配送部門が設定されている半製品を検索対象とする場合</td>
				<td>　⇒　</td>
				<td style="margin-top: 7px">
					<label for="rdoGuidance_Haisobumon_1">
						<input type="radio" id="rdoGuidance_Haisobumon_1"
						 value="1"
						 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_HAISOBUMON %>, true, 1)">
						 ”選択有り”を選択
					</label>
				</td>
			</tr>
			<tr>
				<td>配送部門が設定されていない半製品を検索対象とする場合</td>
				<td>　⇒　</td>
				<td style="margin-top: 7px">
					<label for="rdoGuidance_Haisobumon_2">
						<input type="radio" id="rdoGuidance_Haisobumon_2"
						 value="2"
						 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_HAISOBUMON %>, true, 2)">
						 ”選択無し”を選択
					</label>
				</td>
			</tr>
			<tr>
				<td>配送部門を検索条件にしない場合</td>
				<td>　⇒　</td>
				<td style="margin-top: 7px">
					<label for="rdoGuidance_Haisobumon_3">
						<input type="radio" id="rdoGuidance_Haisobumon_3"
						 value="3"
						 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_HAISOBUMON %>, true, 3)">
						 ”全て”を選択
					</label>
				</td>
			</tr>
			<tr>
				<td>&nbsp;
				</td>
			</tr>
			<tr>
				<td>レシピ食材によって検索対象となる半製品の絞込みを行う場合</td>
				<td>　⇒　</td>
				<td style="margin-top: 7px">
					<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_HAISOBUMON %>, true, '')">『レシピ食材情報』</div>
				</td>
			</tr>
			<tr>
				<td>条件の絞込みを終了し、検索を実行する場合</td>
				<td>　⇒　</td>
				<td style="margin-top: 7px">
					『検索実行』ボタン押下
				</td>
			</tr>
		</table>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAISITEI %> divGuidanceMain">
	<div class="divGuidanceExplain">指定食材をレシピに含む半製品のみを検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>ピンポイントで食材指定する場合にこの条件を入力して下さい</td>
				<td>　⇒　</td>
				<td style="margin-top: 7px">
					”食材指定”横の虫眼鏡を選択し、指定食材を選択
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAISITEI %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAICODE %> divGuidanceMain">
	<div class="divGuidanceExplain">検索したいレシピ食材のＣＤが分かっている場合にこの条件を入力して下さい（食材コードは、「値指定」「複数指定」「前方一致」「範囲指定」での入力が可能です）</div>
	<div class="divGuidanceDetail">
		※値指定：食材コードを１つに絞り込む際に指定します。<br>
		　 複数指定：複数の食材コードを入力する際に指定します。（１つの食材コードごとに改行して入力してください）<br>
		　 前方一致："食材コードの頭が「6」で始まる食材"などで絞り込む場合に指定します。<br>
		　 範囲指定："1000000～1999999" など範囲を指定して食材を絞り込む場合に指定します。<br>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAICODE %>, true, '')">次へ進む</div>
	</div>
</div>
<div class="divGuidance_<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAIMEISYO %> divGuidanceMain">
	<div class="divGuidanceExplain">入力文字列とレシピ食材名称が部分一致するレシピ食材を検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>検索したいレシピ食材の名称が分かっている場合にこの条件を入力して下さい
				</td>
			</tr>
			<tr>
				<td>入力文字列を名称の一部分に含む全てのレシピ食材が検索対象となります
				</td>
			</tr>
		</table>
			<br>
		<table>
			<tr>
				<td>条件の絞込みを終了し、検索を実行する場合</td>
				<td>　⇒　</td>
				<td style="margin-top: 7px">
					『検索実行』ボタン押下
				</td>
			</tr>
		</table>
	</div>
</div>

<%
end sub
%>