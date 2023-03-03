<!-- kihon_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Kihon()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kihon()
'*  機能概要    : 発注基本設定画面のHTMLを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'*              : Rev 14.7.18 発注入力制限機能を非表示にする by 福岡
'*              : Rev 15.01.15 発注支援 新受発注対応 by 藤本
'*              : Rev 15.05.08 No.15_001 カクヤス対応 by 安田
'*              : Rev 15.06.08 No.15_014 全部門発注タブレット対応 by 安田
'*              : Rev 16.05.12 No.16_007 ホンダ開発対応 by 佐藤
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 21.8.27  No.261 発注支援機能の強化（s-1122）By 川上
'*              : Rev 23.3.2   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'************************************************************************
	Dim xIdx
	Dim xintHacchuULJidoRenkeiFlag         '自動連携フラグ
	Dim xstrHacchuULJidoRenkeiFolder       '自動連携フォルダ
	Dim xintHacchuULMailSendSetting        'メール送信設定
	Dim xintHacchuULResultFileCreateRecord '更新結果ファイル作成設定
    Dim xintMikenpinJidouKensakuFlag       '未検品自動検索フラグ
	Dim xintSoftMeritFlg                    'ｿﾌﾒﾘ使用ﾌﾗｸﾞ

	Dim apstrYear

	Dim apstrDefYear
	Dim apstrDefMonth
	Dim apstrDefDay
	Dim apintStr1
	Dim apintStr2

	Dim apstrStartUpDateTime

	Dim asstrDbStartDate

	apstrStartUpDateTime = cfSetDatetime()
	apstrYear	    = Year(apstrStartUpDateTime)
	If aparrHatyuControlListCnt <> 0 Then

		asstrDbStartDate = aparrHatyuControlList( P_CON_START_DATE,0)

		if asstrDbStartDate = "9999/99/99" or asstrDbStartDate = "0000/00/00" then
			apstrDefYear   = ""
			apstrDefMonth  = "00"
			apstrDefDay    = "00"
		else
			apstrDefYear   = mid(asstrDbStartDate,1,4)
			apstrDefMonth  = mid(asstrDbStartDate,6,2)
			apstrDefDay    = mid(asstrDbStartDate,9,2)
		end if
	else
		apstrDefYear   = ""
		apstrDefMonth  = "00"
		apstrDefDay    = "00"
	end if

	If aparrHatyuControlListCnt = 0 Then
	'新規作成(デフォルト)
		xintHacchuULJidoRenkeiFlag         = P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_NONE
		xstrHacchuULJidoRenkeiFolder       = ""
		xintHacchuULMailSendSetting        = P_CON_HACCHU_UL_MAIL_SEND_SETTING_ALL
		xintHacchuULResultFileCreateRecord = P_CON_HACCHU_UL_RESULT_FILE_CREATE_RECORD_ALL
		xintSoftMeritFlg                   = P_CON_SOFTMERIT_USE_NONE
		xintMikenpinJidouKensakuFlag       = P_CON_MIKENPIN_JIDOU_KENSAKU_FLAG_NONE
	Else
		xintHacchuULJidoRenkeiFlag         = Cint(aparrHatyuControlList( P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG,P_CON_FIRST_DATA))
		xstrHacchuULJidoRenkeiFolder       = Cstr(aparrHatyuControlList( P_CON_HACCHU_UL_JIDOU_RENKEI_FOLDER,P_CON_FIRST_DATA))
		xintHacchuULMailSendSetting        = Cint(aparrHatyuControlList( P_CON_HACCHU_UL_MAIL_SEND_SETTING,P_CON_FIRST_DATA))
    	xintHacchuULResultFileCreateRecord = Cint(aparrHatyuControlList( P_CON_HACCHU_UL_RESULT_FILE_CREATE_RECORD,P_CON_FIRST_DATA))
		xintSoftMeritFlg                   = Cint(aparrHatyuControlList( P_CON_SOFTMERIT_USE_FLG,P_CON_FIRST_DATA))
        xintMikenpinJidouKensakuFlag       = Cint(aparrHatyuControlList( P_CON_MIKENPIN_JIDOU_KENSAKU_FLAG,P_CON_FIRST_DATA))
	End If

%>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>

<div id="divMeisai" style="height:auto; width:750px">
<form name="frmMeisai" id="idFrmMeisai" >
	<table width="100%">
	<tr><td>
	    <% If Trim(Session("ComType")) = CON_ASPIT Then %>
			<table width="100%" class="tbl_radius tbl_shadow tbl_border">
			<colgroup>
				<col width="210px">
				<col width="*">
			</colgroup>
			<tr>
				<td class="cell_header2">
					使用開始日
				</td>
				<td class="cell_field">
		    		<input type="text" id="idRecordYear" name="txtRecordYear" class="txtNum4" style="vertical-align:middle;" value="<%=apstrDefYear%>" 
                        maxlength="4" onchange="afGetYoubi_R();"> 年

				    <!--月-->
				    <select id="idRecordMonth" name="selRecordMonth" class="selNum2" onchange="afGetYoubi_R();">
				        <option value="0"></option>
				        <% Call csMakeNumberListStep(1, 12, 1, 2, apstrDefMonth, Null, false) %>
				    </select> 月
		    		
				    <!--日-->
				    <select id="idRecordDay" name="selRecordDay" class="selNum2" onchange="afGetYoubi_R();">
				        <option value="0"></option>
				        <% Call csMakeNumberListStep(1, 31, 1, 2,apstrDefDay, Null, false) %>
				    </select> 日

					<!--曜日-->
				    <span id="idRecordYoubi"  ></span>&nbsp;
		    		
				    <!-- カレンダー -->
			        <img id="idCalenderRecord" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						    onclick="csSetCalender('idRecordYear', 'idRecordMonth', 'idRecordDay', '基準日', '', afGetYoubi_R, '<%= P_MIN_YEAR%>', '<%= P_MAX_YEAR%>', 200, 100);"><br>
					※新発注入力画面の使用開始日を指定してください。
				</td>
			</tr>
			</table>
			<br>
		<% Else %>
				<input type="hidden" id="idRecordYear"        name="txtRecordYear"      value="<%= apstrDefYear %>">
				<input type="hidden" id="idRecordMonth"       name="selRecordMonth"     value="<%= apstrDefMonth %>">
				<input type="hidden" id="idRecordDay"         name="selRecordDay"       value="<%= apstrDefDay %>">
		<% End If %>

		<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="210px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="common_search_cell_header cell_center" colspan="2">
				発注入力画面での表示制御
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_SyokuzaiChuBunrui')">
					食材中分類
				</span>
			</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoSyokuzaiTyubunrui" id="rdoSyokuzaiTyubunrui_1" 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_SYOKUZAI_TYUBUNRUI_SELECT,P_CON_FIRST_DATA), 1) %><%End If%>>
				<label for="rdoSyokuzaiTyubunrui_1">発注・週間発注入力の検索条件に表示する</label>&emsp;
				<input type="radio" value="0" name="rdoSyokuzaiTyubunrui" id="rdoSyokuzaiTyubunrui_0"
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_SYOKUZAI_TYUBUNRUI_SELECT,P_CON_FIRST_DATA), 0) %>
					<%Else%> checked<%End If%>>
				<label for="rdoSyokuzaiTyubunrui_0">表示しない</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_HacchuBunruiContent')">
					発注分類表示内容
				</span>
			</td>
			<td class="cell_field">
				<input type="checkbox" id="chkHatyuBunruiHyoji_Sentekunashi" value="1"
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_HATYUBUNRUI_SENTAKUNASHI,P_CON_FIRST_DATA), 1) %>
					<%Else%>checked<%End If%>/>
				<label for="chkHatyuBunruiHyoji_Sentekunashi">発注分類リストに「選択なし」を表示する</label><br>
				<input type="checkbox" id="chkHatyuBunruiHyoji_Mitouroku" value="1"
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_HATYUBUNRUI_ORDERBOOK_NO,P_CON_FIRST_DATA), 1) %>
					<%Else%>checked<%End If%>/>
				<label for="chkHatyuBunruiHyoji_Mitouroku">発注分類リストに「オーダーブック未登録食材」を表示する</label><br>
				<input type="checkbox" id="chkHatyuBunruiHyoji_Zensyokuzai" value="1"
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_HATYUBUNRUI_ORDERBOOK_ALL,P_CON_FIRST_DATA), 1) %>
					<%Else%>checked<%End If%>/>
				<label for="chkHatyuBunruiHyoji_Zensyokuzai">発注分類リストに「オーダーブック登録済み全食材」を表示する</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_OrderBookSettei')">
					ｵｰﾀﾞｰﾌﾞｯｸ設定有無
				</span>
			</td>
			<td class="cell_field" style="padding: 3px;">
				<input type="radio" value="1" name="rdoOrderBook" id="rdoOrderBook_1" 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_ORDERBOOK,P_CON_FIRST_DATA), 1) %><%End If%>>
				<label for="rdoOrderBook_1">簡易オーダーブック機能を利用する</label><br>
				<input type="radio" value="2" name="rdoOrderBook" id="rdoOrderBook_2"
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_ORDERBOOK,P_CON_FIRST_DATA), 2) %><%End If%>>
				<label for="rdoOrderBook_2">オーダーブック（食材指定）画面をポップアップで表示する</label><br>
				<input type="radio" value="0" name="rdoOrderBook" id="rdoOrderBook_0"
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_ORDERBOOK,P_CON_FIRST_DATA), 0) %>
					<%Else%> checked <%End If%>>
				<label for="rdoOrderBook_0">発注・週間発注入力画面からのオーダーブック設定は行わない</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_TotalMoneyHyouji')">
					合計金額表示内容
				</span>
			</td>
			<td class="cell_field" style="padding: 3px;">
				<input type="checkbox" id="chkGoukeiKingaku_Gousan" value="1"
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_GOUKEIKINGAKU_GOUSAN,P_CON_FIRST_DATA), 1) %>
					<%Else%>checked<%End If%>/>
				<label for="chkGoukeiKingaku_Gousan">更新対象金額（発注締前）と発注締済金額の合算金額を表示する</label><br>
				<input type="checkbox" id="chkGoukeiKingaku_Shimezumi" value="1"
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_GOUKEIKINGAKU_SHIMEZUMI,P_CON_FIRST_DATA), 1) %><%End If%>/>
				<label for="chkGoukeiKingaku_Shimezumi">発注締済金額を表示する</label><br>
				<input type="checkbox" id="chkGoukeiKingaku_Mishime" value="1"
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_GOUKEIKINGAKU_KOUSHIN,P_CON_FIRST_DATA), 1) %><%End If%>/>
				<label for="chkGoukeiKingaku_Mishime">更新対象金額（発注締前）を表示する</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_HacchuBunrui_Shiiresaki')">
					仕入先ごとの発注分類表示
				</span>
			</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoShiiresakiHatyuBunrui" id="rdoShiiresakiHatyuBunrui_1" 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_SHIIRESAKI_HATYUBUNRUI,P_CON_FIRST_DATA), 1) %><%End If%>>
				<label for="rdoShiiresakiHatyuBunrui_1">使用する</label>&emsp;
				<input type="radio" value="0" name="rdoShiiresakiHatyuBunrui" id="rdoShiiresakiHatyuBunrui_0"
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_SHIIRESAKI_HATYUBUNRUI,P_CON_FIRST_DATA), 0) %>
					<%Else%>checked<%End If%>>
				<label for="rdoShiiresakiHatyuBunrui_0">使用しない</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_HacchuBunrui_Bumon')">
					部門ごとの発注分類表示
				</span>
			</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoBumonHatyuBunrui" id="rdoBumonHatyuBunrui_1" 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList(P_CON_BUMON_HATYUBUNRUI,P_CON_FIRST_DATA), 1) %><%End If%>>
				<label for="rdoBumonHatyuBunrui_1">使用する</label>&emsp;
				<input type="radio" value="0" name="rdoBumonHatyuBunrui" id="rdoBumonHatyuBunrui_0"
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList(P_CON_BUMON_HATYUBUNRUI,P_CON_FIRST_DATA), 0) %>
					<%Else%>checked<%End If%>>
				<label for="rdoBumonHatyuBunrui_0">使用しない</label>
			</td>
		</tr>
		</table>
		
		<table style="margin-top:10px;width:100%;" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="210px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="common_search_cell_header cell_center" colspan="2">
				発注入力画面での機能制御
			</td>
		</tr>
		<%'非表示 Rev 14.7.18 ↓%>
		<tr style="display:none">
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_HacchuInputSeigen')">
					発注入力制限機能
				</span>
			</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoHatyuNyuryokuSeigen" id="rdoHatyuNyuryokuSeigyo_1" 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_HATYUNYURYOKU_SEIGYO,P_CON_FIRST_DATA), 1) %><%End If%>>
				<label for="rdoHatyuNyuryokuSeigyo_1">発注数量の条件設定機能を使用する</label>&emsp;
				<input type="radio" value="0" name="rdoHatyuNyuryokuSeigen" id="rdoHatyuNyuryokuSeigyo_0"
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_HATYUNYURYOKU_SEIGYO,P_CON_FIRST_DATA), 0) %>
					<%Else%>checked<%End If%>>
				<label for="rdoHatyuNyuryokuSeigyo_0">使用しない</label>
			</td>
		</tr>
		<%'非表示 Rev 14.7.18↑%>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_HacchuInputDataShime')">
					発注入力ﾃﾞｰﾀの締ﾀｲﾐﾝｸﾞ
				</span>
			</td>
			<td class="cell_field">
				<table>
				<tr><td colspan="2">
						先付発注の入力データについては</td></tr>
				<tr><td>
						<input type="radio" value="0" name="rdoHatyuNyuryokuDateShime" id="rdoHatyuNyuryokuDateShime_0" 
							<%If apstrComType <> 1 Then %>disabled="disabled"<%End If%>
							<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_HATYUNYURYOKU_DATASHIME,P_CON_FIRST_DATA), 0) %><%End If%>></td>
					<td>
						<label for="rdoHatyuNyuryokuDateShime_0">設定されたリードタイムに合わせて発注データを流す（すぐに流さないイメージ）</label><br></td></tr>
				<tr><td>
						<input type="radio" value="1" name="rdoHatyuNyuryokuDateShime" id="rdoHatyuNyuryokuDateShime_1" 
							<%If apstrComType <> 1 Then %>disabled="disabled"<%End If%>
							<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_HATYUNYURYOKU_DATASHIME,P_CON_FIRST_DATA), 1) %>
							<%Else%>checked<%End If%>></td>
					<td>
						<label for="rdoHatyuNyuryokuDateShime_1">直近の締時刻で発注データを流す（すぐに流すイメージ）</label><br></td></tr>
				<tr><td>&emsp;</td>
					<td>
						<span style="color:red;">※お客様の運用が大きく変わる場合など、当項目の設定変更の要望がございましたら<br>
												&emsp;アスピット担当営業までご相談下さい。</span></td></tr>
				</table>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_KamokuShitei')">
				 	科目指定
				 </span>
			</td>
			<td class="cell_field" style="padding: 3px;">
				<input type="radio" value="1" name="rdoKamokuShitei" id="rdoKamokuShitei_1" 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_KAMOKU_SHITEI,P_CON_FIRST_DATA), 1) %><%End If%>>
				<label for="rdoKamokuShitei_1">発注時に科目指定を許可する</label>&emsp;
				<input type="radio" value="0" name="rdoKamokuShitei" id="rdoKamokuShitei_0" 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_KAMOKU_SHITEI,P_CON_FIRST_DATA), 0) %>
					<%Else%>checked<%End If%>>
				<label for="rdoKamokuShitei_0">許可しない</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_HukusuuBumon')">
				 	複数部門発注機能
				 </span>
			</td>
			<td class="cell_field" style="padding: 3px;">
				<input type="radio" value="1" name="rdoHukusuBumonHatyu" id="rdoHukusuBumonHatyu_1" 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_HUKUSUBUMON_HATYU,P_CON_FIRST_DATA), 1) %><%End If%>>
				<label for="rdoHukusuBumonHatyu_1">複数部門での同時発注入力を許可する(最大10部門まで)</label>&emsp;
				<input type="radio" value="0" name="rdoHukusuBumonHatyu" id="rdoHukusuBumonHatyu_0" 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_HUKUSUBUMON_HATYU,P_CON_FIRST_DATA), 0) %>
					<%Else%>checked<%End If%>>
				<label for="rdoHukusuBumonHatyu_0">許可しない</label><br>
                <div style="margin-left:25px;">※タブレット利用時の複数部門発注は、最大5部門までとなります。</div>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_HacchuShienShiyoKahi')">
					発注支援使用可否
				</span>
			</td>
			<td class="cell_field" style="padding: 3px;">
				<input type="radio" value="1" name="rdoHacchuShienKbn" id="rdoHacchuShienKbn_1" value="1" 
					<%If apstrComType <> 1 Then %>disabled="disabled"<%End If%> 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_HACCHU_SHIEN_KBN,P_CON_FIRST_DATA), 1) %><%End If%>
				  onClick="asrdoHacchuShienKbnChange();">
				<label for="rdoHacchuShienKbn_1">使用する</label>&emsp;
				<input type="radio" value="0" name="rdoHacchuShienKbn" id="rdoHacchuShienKbn_0" value="0" 
					<%If apstrComType <> 1 Then %>disabled="disabled"<%End If%> 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_HACCHU_SHIEN_KBN,P_CON_FIRST_DATA), 0) %>
					<%Else%>checked<%End If%>
				   onClick="asrdoHacchuShienKbnChange();">
				<label for="rdoHacchuShienKbn_0">使用しない</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_HacchuShienKubun')">
					発注支援区分
				</span>
			</td>
			<td class="cell_field" style="padding: 3px;">
				<input type="checkbox" value="1" id="chkHacchutenHacchu" 
					<%If apstrComType <> 1 Then %>disabled="disabled"<%End If%> 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_HACCHUTEN_HACCHU,P_CON_FIRST_DATA), 1) %><%End If%>
                    onClick="asrdoHacchuShienKbnChange();">
				<label for="chkHacchutenHacchu">発注点発注方式</label>&emsp;
                (<input type="checkbox" value="1" id="chkShosuIkaKiriage" 
					<%If apstrComType <> 1 Then %>disabled="disabled"<%End If%> 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_SHOSUIKA_KIRIAGE,P_CON_FIRST_DATA), 1) %><%Else%>checked<%End If%>>
				<label for="chkShosuIkaKiriage">小数以下切上げ )</label>&emsp;
				<input type="checkbox" value="1" id="chkShukanHituyouHacchu" 
					<%If apstrComType <> 1 Then %>disabled="disabled"<%End If%> 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_SHUKAN_HITUYOU_HACCHU,P_CON_FIRST_DATA), 1) %><%End If%>>
				<label for="chkShukanHituyouHacchu">週間必要数量発注方式</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_HacchuShienUriageShukkoMishoriKamiKubun')">
					発注支援売上出庫未処理加味区分
				</span>
			</td>
			<td class="cell_field" style="padding: <%= cfIIf(apstrComType = CON_ASPIT, 3, 5) %>px;">
				<%
				Dim xintHacchuShienUriageShukkoMishoriKamiKubun
				If aparrHatyuControlListCnt > 0 Then
				    xintHacchuShienUriageShukkoMishoriKamiKubun = cfIIf(aparrHatyuControlList(P_CON_HACCHU_SHIEN_URIAGE_SHUKKO_MISHORI_KAMI_KUBUN,P_CON_FIRST_DATA), 1, 0)
				Else
				    xintHacchuShienUriageShukkoMishoriKamiKubun = 0
				End If
				%>
				<% If apstrComType = CON_ASPIT Then %>
				<input type="radio" value="0" name="intHacchuShienUriageShukkoMishoriKamiKubun" id="intHacchuShienUriageShukkoMishoriKamiKubun_0" 
					<% = cfCompareToChecked(xintHacchuShienUriageShukkoMishoriKamiKubun, 0) %>>
				<label for="intHacchuShienUriageShukkoMishoriKamiKubun_0">加味しない</label>
				&nbsp;
				<input type="radio" value="1" name="intHacchuShienUriageShukkoMishoriKamiKubun" id="intHacchuShienUriageShukkoMishoriKamiKubun_1" 
					<% = cfCompareToChecked(xintHacchuShienUriageShukkoMishoriKamiKubun, 1) %>>
				<label for="intHacchuShienUriageShukkoMishoriKamiKubun_1">加味する</label>
				<% Else %>
				<input type="hidden" name="intHacchuShienUriageShukkoMishoriKamiKubun" value="<%= xintHacchuShienUriageShukkoMishoriKamiKubun %>">
				<%= cfIIf(CStr(xintHacchuShienUriageShukkoMishoriKamiKubun) = "1", "加味する", "加味しない") %>
				<% End If %>
			</td>
		</tr>
		</table>
		
		<table style="margin-top:15px;width:100%;" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="210px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="common_search_cell_header cell_center" colspan="2">
				発注条件設定画面での表示制御
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_TenpoSetteiKyoka')">
					店舗設定許可
				</span>
			</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoTenpoSeteiKyoka" id="rdoTenpoSeteiKyoka_1" 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_TENPO_SETEI_KYOKA,P_CON_FIRST_DATA), 1) %>
					<%Else%>checked<%End If%>>
				<label for="rdoTenpoSeteiKyoka_1">発注条件設定画面での以下項目の設定変更を許可する</label>&emsp;
				<input type="radio" value="0" name="rdoTenpoSeteiKyoka" id="rdoTenpoSeteiKyoka_0" 
					<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_TENPO_SETEI_KYOKA,P_CON_FIRST_DATA), 0) %><%End If%>>
				<label for="rdoTenpoSeteiKyoka_0">許可しない</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuChangeWeek')">
					週間発注での切替曜日
				</span>
			</td>
			<td class="cell_field">
				<select id="sel_Hatyu_Kirikae" name="sel_Hatyu_Kirikae" class="selNum6">
				<% For xIdx = 0 To 6 %>
					<option value="<% = xIdx + 1 %>" 
						<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToSelected(aparrHatyuControlList( P_CON_HATYU_KIRIKAE,P_CON_FIRST_DATA), xIdx + 1) %><%End If%>>
						<% = aparrYoubi(xIdx) %></option>
				<% Next %>
				</select>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuPointWeek')">
					週間発注での基点曜日
				</span>
			</td>
			<td class="cell_field">
				<select id="sel_Hatyu_Kiten" name="sel_Hatyu_Kiten" class="selNum6">
				<% For xIdx = 0 To 6 %>
					<option value="<% = xIdx + 1 %>" 
						<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToSelected(aparrHatyuControlList( P_CON_HATYU_KITEN,P_CON_FIRST_DATA), xIdx + 1) %><%End If%>>
						<% = aparrYoubi(xIdx) %></option>
				<% Next %>
				<% For xIdx = 7 To 10 %>
					<option value="<% = xIdx + 3 %>" 
						<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToSelected(aparrHatyuControlList( P_CON_HATYU_KITEN,P_CON_FIRST_DATA), xIdx + 3) %><%End If%>>
						<% = aparrYoubi(xIdx) %></option>
				<% Next %>
				</select>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuJidoDisplay')">
					明細自動表示
				</span>
			</td>
			<td class="cell_field">
				<table>
				<tr><td>
						<input type="checkbox" id="chkMeisaiJidoHyoji" value="1" 
							<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_MEISAI_JIDO_HYOJI,P_CON_FIRST_DATA), 1) %><%End If%>/></td>
					<td>
						<label for="chkMeisaiJidoHyoji">発注・週間発注入力画面で、検索ボタンを押さずに食材一覧を自動表示する</label><br></td></tr>
				<tr><td>&emsp;</td>
					<td>
						<span style="color:red;">※発注条件設定で初期表示設定をする。もしくは発注分類マスタで設定を行ってください。<br></td>
				</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuSameWeekResult')">
					前週同曜日実績
				</span>
			</td>
			<td class="cell_field">
				<table>
				<tr><td>
						<input type="checkbox" id="chkZensyuJiseki" value="1" 
							<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_ZENSYU_JISEKI,P_CON_FIRST_DATA), 1) %><%End If%>/></td>
					<td>
						<label for="chkZensyuJiseki">前週発注実績を発注数量入力テキストに自動表示する</label><br></td></tr>
				<tr><td>&emsp;</td>
					<td>
						<span style="color:red;">※既に発注入力済み(締済み含む)の欄には、前週同曜日発注実績は表示しません。</span></td></tr>
				</table>
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuKensakuItem')">
					表示検索項目
				</span>
			</td>
			<td class="cell_field">
				<table width="400px">
				<tr><td>
					<input type="checkbox" id="chkKensaku_HatyuBunrui" value="1" 
						<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_HATYUBUNRUI,P_CON_FIRST_DATA), 1) %>
						<%Else%>checked<%End If%>/>
					<label for="chkKensaku_HatyuBunrui">発注分類</label>
				</td><td>
					<input type="checkbox" id="chkKensaku_Shiiresaki" value="1" 
						<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_SHIIRESAKI,P_CON_FIRST_DATA), 1) %>
						<%Else%>checked<%End If%>/>
					<label for="chkKensaku_Shiiresaki">仕入先</label>
				</td><td colspan="2">
					<input type="checkbox" id="chkKensaku_HaisouPattern" value="1" 
						<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_HAISOU_PATTTERN,P_CON_FIRST_DATA), 1) %><%End If%>/>
					<label for="chkKensaku_HaisouPattern">配送パターン</label><br>
				</td></tr>
				<tr><td>
					<input type="checkbox" id="chkKensaku_SyokuzaiDaiBunrui" value="1" 
						<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_SYOKUZAI_DAIBUNRUI,P_CON_FIRST_DATA), 1) %>
						<%Else%>checked<%End If%>/>
					<label for="chkKensaku_SyokuzaiDaiBunrui">食材大分類</label>
				</td><td>
					<input type="checkbox" id="chkKensaku_SyokuzaiTyuBunrui" value="1" 
						<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_SYOKUZAI_TYUBUNRUI,P_CON_FIRST_DATA), 1) %><%End If%>/>
					<label for="chkKensaku_SyokuzaiTyuBunrui">食材中分類</label>
				</td><td>
					<input type="checkbox" id="chkKensaku_SyokuzaiCd" value="1" 
						<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_SYOKUZAI_CD,P_CON_FIRST_DATA), 1) %><%End If%>/>
					<label for="chkKensaku_SyokuzaiCd">食材コード</label>
				</td><td>
					<input type="checkbox" id="chkKensaku_SyokuzaiName" value="1" 
						<%If aparrHatyuControlListCnt <> 0 Then %><% = cfCompareToChecked(aparrHatyuControlList( P_CON_SYOKUZAI_NAME,P_CON_FIRST_DATA), 1) %>
						<%Else%>checked<%End If%>/>
					<label for="chkKensaku_SyokuzaiName">食材名称</label>
				</td></tr>
				</table>
			</td>
		</tr>
		</table>

		<table style="margin-top:15px;width:100%;" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="210px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="common_search_cell_header cell_center" colspan="2">
				未検品一覧画面での機能制御
			</td>
		</tr>
			<tr>
				<td class="cell_header2">
					<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'Mikenpin_JidouKensakuSetting')">
						本部ユーザ画面表示の自動検索
					</span>
				</td>
				<td class="cell_field">
					<label for="intMikenpinJidouKensakuFlag_<%= P_CON_MIKENPIN_JIDOU_KENSAKU_FLAG_NONE%>" style="width:150px;">
						<input type="radio" value="<%= P_CON_MIKENPIN_JIDOU_KENSAKU_FLAG_NONE%>" name="intMikenpinJidouKensakuFlag" id="intMikenpinJidouKensakuFlag_<%= P_CON_MIKENPIN_JIDOU_KENSAKU_FLAG_NONE%>" 
						<% = cfCompareToChecked(xintMikenpinJidouKensakuFlag, P_CON_MIKENPIN_JIDOU_KENSAKU_FLAG_NONE) %>
						/>行わない
					</label>&emsp;
					<label for="intMikenpinJidouKensakuFlag_<%= P_CON_MIKENPIN_JIDOU_KENSAKU_FLAG_EXEC%>" style="width:150px;">
						<input type="radio" value="<%= P_CON_MIKENPIN_JIDOU_KENSAKU_FLAG_EXEC%>" name="intMikenpinJidouKensakuFlag" id="intMikenpinJidouKensakuFlag_<%= P_CON_MIKENPIN_JIDOU_KENSAKU_FLAG_EXEC%>" 
						<% = cfCompareToChecked(xintMikenpinJidouKensakuFlag, P_CON_MIKENPIN_JIDOU_KENSAKU_FLAG_EXEC) %>
						/>行う
					</label>
				</td>
			</tr>
        </table>

		<table style="margin-top:15px;width:100%;" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
		 <col width="210px">
		 <col width="*">
		</colgroup>
		<tr>
			<td class="common_search_cell_header cell_center" colspan="2">
				発注データを連携する際の制御
			</td>
		</tr>
		<%If apstrComType = CON_ASPIT Then%>
			<tr>
				<td class="cell_header2">
					<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'Hacchu_JidoRenkeiSetting')">
						自動連携設定
					</span>
				</td>
				<td class="cell_field">
					<label for="intHacchuULJidouRenkeiFlag_<%= P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_NONE%>" style="width:150px;">
						<input type="radio" value="<%= P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_NONE%>" name="intHacchuULJidouRenkeiFlag" id="intHacchuULJidouRenkeiFlag_<%= P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_NONE%>" 
						<% = cfCompareToChecked(xintHacchuULJidoRenkeiFlag, P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_NONE) %>
						/>行わない
					</label>&emsp;
					<label for="intHacchuULJidouRenkeiFlag_<%= P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_EXEC%>" style="width:150px;">
						<input type="radio" value="<%= P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_EXEC%>" name="intHacchuULJidouRenkeiFlag" id="intHacchuULJidouRenkeiFlag_<%= P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_EXEC%>" 
						<% = cfCompareToChecked(xintHacchuULJidoRenkeiFlag, P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_EXEC) %>
						/>行う
					</label>
				</td>
			</tr>
		<%Else%>
			<input type="hidden" id="intHacchuULJidouRenkeiFlag" name="intHacchuULJidouRenkeiFlag" value="<%= xintHacchuULJidoRenkeiFlag%>">
		<%End If%>
		
		<%If apstrComType = CON_ASPIT Or xintHacchuULJidoRenkeiFlag = P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_EXEC Then%>
			<tr>
				<td class="cell_header2">
					<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'Hacchu_MailSendSetting')">
						更新結果ﾒｰﾙ送信
					</span>
				</td>
				<td class="cell_field">
					<label for="intHacchuULMailSendSetting_<%= P_CON_HACCHU_UL_MAIL_SEND_SETTING_ALL%>" style="width:150px;">
						<input type="radio" value="<%= P_CON_HACCHU_UL_MAIL_SEND_SETTING_ALL%>" name="intHacchuULMailSendSetting" id="intHacchuULMailSendSetting_<%= P_CON_HACCHU_UL_MAIL_SEND_SETTING_ALL%>" 
						<% = cfCompareToChecked(xintHacchuULMailSendSetting, P_CON_HACCHU_UL_MAIL_SEND_SETTING_ALL) %>
						/>正常・異常とも送信
					</label>&emsp;
					<label for="intHacchuULMailSendSetting_<%= P_CON_HACCHU_UL_MAIL_SEND_SETTING_ERROR_ONLY%>" style="width:150px;">
						<input type="radio" value="<%= P_CON_HACCHU_UL_MAIL_SEND_SETTING_ERROR_ONLY%>" name="intHacchuULMailSendSetting" id="intHacchuULMailSendSetting_<%= P_CON_HACCHU_UL_MAIL_SEND_SETTING_ERROR_ONLY%>" 
						<% = cfCompareToChecked(xintHacchuULMailSendSetting, P_CON_HACCHU_UL_MAIL_SEND_SETTING_ERROR_ONLY) %>
						/>異常メールのみ送信
					</label>&emsp;
					<label for="intHacchuULMailSendSetting_<%= P_CON_HACCHU_UL_MAIL_SEND_SETTING_NONE%>">
						<input type="radio" value="<%= P_CON_HACCHU_UL_MAIL_SEND_SETTING_NONE%>" name="intHacchuULMailSendSetting" id="intHacchuULMailSendSetting_<%= P_CON_HACCHU_UL_MAIL_SEND_SETTING_NONE%>" 
						<% = cfCompareToChecked(xintHacchuULMailSendSetting, P_CON_HACCHU_UL_MAIL_SEND_SETTING_NONE) %>
						/>送信無し
					</label>
				</td>
			</tr>
		<%Else%>
			<input type="hidden" id="intHacchuULMailSendSetting" name="intHacchuULMailSendSetting" value="<%= xintHacchuULMailSendSetting%>">
		<%End If%>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'Hacchu_ResultFileCreateSetting')">
					更新結果ﾌｧｲﾙ作成設定
				</span>
			</td>
			<td class="cell_field">
				<label for="intHacchuULResultFileCreateRecord_<%= P_CON_HACCHU_UL_RESULT_FILE_CREATE_RECORD_ALL%>" style="width:150px;">
					<input type="radio" value="<%= P_CON_HACCHU_UL_RESULT_FILE_CREATE_RECORD_ALL%>" name="intHacchuULResultFileCreateRecord" id="intHacchuULResultFileCreateRecord_<%= P_CON_HACCHU_UL_RESULT_FILE_CREATE_RECORD_ALL%>" 
					<% = cfCompareToChecked(xintHacchuULResultFileCreateRecord, P_CON_HACCHU_UL_RESULT_FILE_CREATE_RECORD_ALL) %>
					/>全レコード作成
				</label>&emsp;
				<label for="intHacchuULResultFileCreateRecord_<%= P_CON_HACCHU_UL_RESULT_FILE_CREATE_RECORD_ERROR_ONLY%>" style="width:150px;">
					<input type="radio" value="<%= P_CON_HACCHU_UL_RESULT_FILE_CREATE_RECORD_ERROR_ONLY%>" name="intHacchuULResultFileCreateRecord" id="intHacchuULResultFileCreateRecord_<%= P_CON_HACCHU_UL_RESULT_FILE_CREATE_RECORD_ERROR_ONLY%>" 
					<% = cfCompareToChecked(xintHacchuULResultFileCreateRecord, P_CON_HACCHU_UL_RESULT_FILE_CREATE_RECORD_ERROR_ONLY) %>
					/>エラーレコードのみ作成
				</label>
			</td>
		</tr>
            </table>
        <%If apstrComType = CON_ASPIT Then%>
		    <table style="margin-top:15px;width:100%;" class="tbl_radius tbl_shadow tbl_border">
		    <colgroup>
			    <col width="210px">
			    <col width="*">
		    </colgroup>
		    <tr>
			    <td class="common_search_cell_header cell_center" colspan="2">
				    ソフトム社のソフトメリットを使用する際の制御
			    </td>
		    </tr>
		    <tr>
			    <td class="cell_header2">
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_Sofumeri')">
					    ソフトメリット使用
				    </span>
			    </td>
			    <td class="cell_field">
				    <label for="rdoSoftMeritFlg_<%= P_CON_SOFTMERIT_USE_NONE%>" style="width:150px;">
					    <input type="radio" value="<%= P_CON_SOFTMERIT_USE_NONE%>" name="rdoSoftMeritFlg" id="rdoSoftMeritFlg_<%= P_CON_SOFTMERIT_USE_NONE%>" 
					    <% = cfCompareToChecked(xintSoftMeritFlg, P_CON_SOFTMERIT_USE_NONE) %>
					    />使用しない
				    </label>&emsp;
				    <label for="rdoSoftMeritFlg_<%= P_CON_SOFTMERIT_USE_EXIST%>" style="width:150px;">
					    <input type="radio" value="<%= P_CON_SOFTMERIT_USE_EXIST%>" name="rdoSoftMeritFlg" id="rdoSoftMeritFlg_<%= P_CON_SOFTMERIT_USE_EXIST%>" 
					    <% = cfCompareToChecked(xintSoftMeritFlg, P_CON_SOFTMERIT_USE_EXIST) %>
					    />使用する
				    </label>
			    </td>
		    </tr>
            </table>
        <%Else%>
			<input type="hidden" id="rdoSoftMeritFlg" name="rdoSoftMeritFlg" value="<%= xintSoftMeritFlg%>">
        <%End If%>
		
	</td></tr>
	<tr><td>
		<table align="right">
			<tr>
				<td>		
				<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
				     onclick="asjClearSubWin();" />
				</td>
			</tr>
		</table>
	</td>
	</tr>
	</table>
	<input type="hidden" id="idstrHatyuKihonFlug"              name="strHatyuKihonFlug"                value="<%= apstrHatyuKihonFlug %>">
	<input type="hidden" id="hidDefaultHacchuULJidoRenkeiFlag" name="hidDefaultHacchuULJidoRenkeiFlag" value="<%= xintHacchuULJidoRenkeiFlag %>">
	<input type="hidden" id="hidstrHacchuULJidoRenkeiFolder"   name="hidstrHacchuULJidoRenkeiFolder"   value="<%= xstrHacchuULJidoRenkeiFolder %>">
</form>
</div>
<%
End Sub
%>
