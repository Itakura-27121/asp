<!-- guidance_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Guidance()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Guidance() 
'*  機能概要    : 入力ガイダンス
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 14.04.18 食材却下対応 by樋野
'*              : Rev 15.11.12 No.15_061 食材承認画面の検索項目追加 by 末永
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
    Dim xSyoriKbn
    If apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN Then
        xSyoriKbn = "承認"
    Else
        xSyoriKbn = "確認"
    End If

%>

<div class="clearfix">
	<div class="right">
		<select id="selGuidanceSelection" onchange="asOnChangeGuidanceSelect(this.value);" style="width:200px;">
			<option value="<% = P_CON_GUIDANCE_FIRST %>">食材承認一覧の機能について</option>
			<option value="<% = P_CON_GUIDANCE_STATUS %>">『ステータス』について</option>
			<option value="<% = P_CON_GUIDANCE_SHIIRESAKI %>">『仕入先名』について</option>
			<option value="<% = P_CON_GUIDANCE_TAISYOKIKAN %>">『対象期間』について</option>
			<option value="<% = P_CON_GUIDANCE_SYOKUZAICODE %>">『企業食材コード』について</option>
			<option value="<% = P_CON_GUIDANCE_SYOKUZAIMEISYO %>">『企業食材名称』について</option>
			<option value="<% = P_CON_GUIDANCE_DAIBUNRUI %>">『大分類名』について</option>
			<option value="<% = P_CON_GUIDANCE_CHUBUNRUI %>">『中分類名』について</option>
			<option value="<% = P_CON_GUIDANCE_SORT %>">『表示順』について</option>
		</select>
		の説明へジャンプ
	</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_FIRST %> divGuidanceTitle">食材承認一覧の機能について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_STATUS %> divGuidanceTitle">『ステータス』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_SHIIRESAKI %> divGuidanceTitle">『仕入先名』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_TAISYOKIKAN %> divGuidanceTitle">『対象期間』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_SYOKUZAICODE %> divGuidanceTitle">『企業食材コード』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_SYOKUZAIMEISYO %> divGuidanceTitle">『企業食材名称』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_DAIBUNRUI %> divGuidanceTitle">『大分類名』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_CHUBUNRUI %> divGuidanceTitle">『中分類名』について</div>
	<div class="left divGuidance_<% = P_CON_GUIDANCE_SORT %> divGuidanceTitle">『表示順』について</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_FIRST %> divGuidanceMain">
	<div class="divGuidanceExplain">利用したい機能に応じて画面の遷移、表示を行います</div>
	<div class="divGuidanceDetail">

		<table>
		<tr>
			<td>食材承認一覧のダウンロードを行いたい場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				『ダウンロード』ボタン押下
			</td>
		</tr>
		<tr>
			<td>過去に行った承認の履歴確認を行いたい場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				『承認履歴』ボタン押下
			</td>
		</tr>
		<tr>
			<td>食材の<%=xSyoriKbn %>処理を行いたい場合</td>
			<td>　⇒　</td>
			<td>
				<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_FIRST %>, true, '')">検索条件設定へ</div>
			</td>
		</tr>
		</table>
	</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_STATUS %> divGuidanceMain">
	<div class="divGuidanceExplain">食材の承認状況を選択します</div>
	<div class="divGuidanceDetail">
		<table>
		<tr>
			<td>全ての食材</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_Status_<%=P_CON_STATUS_ALL%>">
					<input type="radio" id="rdoGuidance_Status_<%=P_CON_STATUS_ALL%>"
					 value="<%=P_CON_STATUS_ALL%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_STATUS %>, true, '<%=P_CON_STATUS_ALL%>');asChangeStatus(this.value)">
					 全件
				</label>
			</td>
		</tr>
		<tr>
			<td>業者様による新規登録後、未承認の食材</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_Status_<%=P_CON_STATUS_UNAPPROVED_SHINKI_ONLY%>">
					<input type="radio" id="rdoGuidance_Status_<%=P_CON_STATUS_UNAPPROVED_SHINKI_ONLY%>"
					 value="<%=P_CON_STATUS_UNAPPROVED_SHINKI_ONLY%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_STATUS %>, true, '<%=P_CON_STATUS_UNAPPROVED_SHINKI_ONLY%>');asChangeStatus(this.value)">
					 未承認（新規のみ）
				</label>
			</td>
		</tr>
		<tr>
			<td>業者様による変更後、未承認の食材</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_Status_<%=P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY%>">
					<input type="radio" id="rdoGuidance_Status_<%=P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY%>"
					 value="<%=P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_STATUS %>, true, '<%=P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY%>');asChangeStatus(this.value)">
					 未承認（更新のみ）
				</label>
			</td>
		</tr>
		<tr>
			<td>未承認の食材全て</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_Status_<%=P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN%>">
					<input type="radio" id="rdoGuidance_Status_<%=P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN%>"
					 value="<%=P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_STATUS %>, true, '<%=P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN%>');asChangeStatus(this.value)">
					 未承認（新規／更新）
				</label>
			</td>
		</tr>
		<tr>
			<td>承認後、未確認の食材</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_Status_<%=P_CON_STATUS_UNCHECKED%>">
					<input type="radio" id="rdoGuidance_Status_<%=P_CON_STATUS_UNCHECKED%>"
					 value="<%=P_CON_STATUS_UNCHECKED%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_STATUS %>, true, '<%=P_CON_STATUS_UNCHECKED%>');asChangeStatus(this.value)">
					 未確認
				</label>
			</td>
		</tr>
		<tr>
			<td>承認後、確認済の食材</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_Status_<%=P_CON_STATUS_CHECKED%>">
					<input type="radio" id="rdoGuidance_Status_<%=P_CON_STATUS_CHECKED%>"
					 value="<%=P_CON_STATUS_CHECKED%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_STATUS %>, true, '<%=P_CON_STATUS_CHECKED%>');asChangeStatus(this.value)">
					 確認済
				</label>
			</td>
		</tr>
		<tr>
			<td>業者様による登録修正後、却下の食材</td>
			<td>　⇒　</td>
			<td>
				<label for="rdoGuidance_Status_<%=P_CON_STATUS_REJECT%>">
					<input type="radio" id="rdoGuidance_Status_<%=P_CON_STATUS_REJECT%>"
					 value="<%=P_CON_STATUS_REJECT%>"
					 onclick="asGuidanceAction(<% = P_CON_GUIDANCE_STATUS %>, true, '<%=P_CON_STATUS_REJECT%>');asChangeStatus(this.value)">
					 却下
				</label>
			</td>
		</tr>		
		</table>
	</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_SHIIRESAKI %> divGuidanceMain">
	<div class="divGuidanceExplain">指定仕入先を検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>複数仕入先を選択、選択解除する場合はCtrlキーを押下しながら対象の仕入先名をクリックして下さい
				</td>
			</tr>
			<tr>
				<td>”選択無し”が選択されている場合は仕入先名の絞込みは行われません
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_SHIIRESAKI %>, true, '')">次へ進む</div>
	</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_TAISYOKIKAN %> divGuidanceMain">
	<div class="divGuidanceExplain">指定期間で更新が行われた食材を検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
		<tr>
			<td>特定の期間で更新が行われた食材を参照する場合に選択してください
			</td>
		</tr>
		</table>
		<br>
		<table>
		<tr>
			<td>特定の日付以前の食材全てを参照する場合は、終了日付のみ選択してください
			</td>
		</tr>
		<tr>
			<td>特定の日付以降の食材全てを参照する場合は、開始日付のみ選択してください
			</td>
		</tr>
		</table>
		<br>
		<table>
		<tr>
			<td>企業食材情報の入力によって検索対象となる食材の絞込みを行う場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_TAISYOKIKAN %>, true, '<%=P_CON_GUIDANCE_SYOKUZAICODE%>')">『企業食材情報』</div>
			</td>
		</tr>
		<tr>
			<td>大分類・中分類の選択によって検索対象となる食材の絞込みを行う場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_TAISYOKIKAN %>, true, '<%=P_CON_GUIDANCE_DAIBUNRUI%>')">『大分類・中分類の選択』</div>
			</td>
		</tr>
		<tr>
			<td>条件の絞込みを終了する場合</td>
			<td>　⇒　</td>
			<td style="margin-top: 7px">
				<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_TAISYOKIKAN %>, true, '<%=P_CON_GUIDANCE_SORT%>')">『表示順の指定』</div>
			</td>
		</tr>
		</table>
	</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_SYOKUZAICODE %> divGuidanceMain">
	<div class="divGuidanceExplain">検索したい企業食材のCDが分かっている場合にこの条件を入力してください（企業食材コードは、「値指定」「複数指定」「前方一致」「範囲指定」での入力が可能です）</div>
	<div class="divGuidanceDetail">
		※値指定：企業食材コードを１つに絞り込む際に指定します。<br>
		　 複数指定：複数の企業食材コードを入力する際に指定します。（１つの企業食材コードごとに改行して入力してください）<br>
		　 前方一致："企業食材コードの頭が「6」で始まる食材"などで絞り込む場合に指定します。<br>
		　 範囲指定："1000000～1999999" など範囲を指定して食材を絞り込む場合に指定します。<br>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_SYOKUZAICODE %>, true, '')">次へ進む</div>
	</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_SYOKUZAIMEISYO %> divGuidanceMain">
	<div class="divGuidanceExplain">入力文字列と企業食材名称が部分一致する食材を検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>検索したい食材の名称が分かっている場合にこの条件を入力して下さい
				</td>
			</tr>
			<tr>
				<td>入力文字列を名称の一部分に含む全ての企業食材が検索対象となります
				</td>
			</tr>
		</table>
		<br>
		<table>
			<tr>
				<td>大分類・中分類の選択によって検索対象となる食材の絞込みを行う場合</td>
				<td>　⇒　</td>
				<td style="margin-top: 7px">
					<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_SYOKUZAIMEISYO %>, true, '<%=P_CON_GUIDANCE_DAIBUNRUI%>')">『大分類・中分類の選択』</div>
				</td>
			</tr>
			<tr>
				<td>条件の絞込みを終了する場合</td>
				<td>　⇒　</td>
				<td style="margin-top: 7px">
					<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_SYOKUZAIMEISYO %>, true, '<%=P_CON_GUIDANCE_SORT%>')">『表示順の指定』</div>
				</td>
			</tr>
		</table>
	</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_DAIBUNRUI %> divGuidanceMain">
	<div class="divGuidanceExplain">大分類を検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>”選択無し”が選択されている場合は大分類名の絞込みは行われません
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_DAIBUNRUI %>, true, '')">次へ進む</div>
	</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_CHUBUNRUI %> divGuidanceMain">
	<div class="divGuidanceExplain">指定中分類を検索対象とします</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>”選択無し”が選択されている場合は中分類名の絞込みは行われません
				</td>
			</tr>
		</table>
		<div class="guidanceLinkText" onclick="asGuidanceAction(<% = P_CON_GUIDANCE_CHUBUNRUI %>, true, '')">次へ進む</div>
	</div>
</div>

<div class="divGuidance_<% = P_CON_GUIDANCE_SORT %> divGuidanceMain">
	<div class="divGuidanceExplain">検索結果の表示をどの順序で行うかを選択します</div>
	<div class="divGuidanceDetail">
		<table>
			<tr>
				<td>※
				</td>
				<td>企業食材コード
				</td>
				<td>：</td>
				<td>企業食材コード順に表示します
				</td>
			</tr>
			<tr>
				<td>
				</td>
				<td>大分類
				</td>
				<td>：</td>
				<td>大分類コード順に表示します
				</td>
			</tr>
			<tr>
				<td>
				</td>
				<td>大分類／中分類
				</td>
				<td>：</td>
				<td>大分類コード順、中分類コード順に表示します
				</td>
			</tr>
			<tr>
				<td>
				</td>
				<td>仕入先
				</td>
				<td>：</td>
				<td>仕入先コード順に表示します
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