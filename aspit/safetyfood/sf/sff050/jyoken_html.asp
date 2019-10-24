<!-- Rev18.1.12 jyoken_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_Jyoken()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Jyoken() 
'*  機能概要    : 条件入力画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.24 版数を001とする by 鈴木
'*              : Rev 12.4.16 タブレット端末での表示に対応 by 鈴木
'*              : Rev 12.10.15 「予算グループ」の追加 by 吉村
'*              : Rev 13.8.8    国分ｸﾞﾙｰﾌﾟ外表示対応  by tamura
'*              : Rev 13.9.24 項目選択ダウンロード対応 by 成尾
'*              : Rev 13.9.26  検索条件追加、画像無し商品一覧追加 by 吉村
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'*              : Rev 16.11.16 No.16_037 国分商品検索画面改修(検索条件日付関連の修正) by 藤本
'*              : Rev 18.1.12 No.17_065 商品情報検索システム改修_2次 by 矢俣
'************************************************************************

	'-------------------------------------------------------
	' 明細表示に関わる条件入力部分のHTML出力
	'-------------------------------------------------------
	Call asCreateHtml_MeisaiJyoken
	
	
	'-------------------------------------------------------
	' メッセージ表示部のHTML出力
	'-------------------------------------------------------
	Call asCreateHtml_Common_Message()
	
	
	'-------------------------------------------------------
	' Ajax処理関連のHTML出力
	'-------------------------------------------------------
	Call asCreateHtml_Common_AjaxWait()
	
	
	'-------------------------------------------------------
	' 戻るボタンの表示(入力検索インデックが2以上の場合のみ表示)
	'-------------------------------------------------------
	If apJyoken_JyokenId >= 2 Then
	%>
    <table>
    <tr>
        <td class="cell_left" nowrap>
    	    <input type="image" src="<%= G_CON_IMG_BTN_SUB_RETURN%>" alt="戻る" class="img_button" name="imgReturn">
        </td>
        <td class="cell_left" nowrap>
            (1つ前の条件入力画面に戻る)
        </td>
    </tr>
    </table>
	<%
	End If
	
	'-------------------------------------------------------
	' 検索条件の追加入力を行う場合、現在の検索条件表示用のHTMLを出力
	'-------------------------------------------------------
	If apintJyoken_WorkJyokenCnt > 0 Then
	%>
	<div class="LargeSegmentBlock FullWidth">
		<%'ヘッダ + 表示切替ボタン%>
		<div class="LargeSegmentTitleHeader">
			<table width="100%">
			<tr>
				<td class="cell_left">
					絞込条件
				</td>
				<td class="cell_right">
					<input type="image" src="<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>" name="imgToggle_J" id="idImageToggle_J" class="img_button" alt="絞込条件の表示切替">
				</td>
			</tr>
			</table>
		</div>
		<%'++++++++++ 表示切替領域 ++++++++++%>
		<div id="idLargeSegmentToggleBlock_J">
			<div class="LargeSegmentMidashi">
				<table width="100%">
				<tr>
					<td class="cell_left" width="10px">
						<img src="<%= P_CON_IMG_ICON_GOGLE%>">
					</td>
					<td class="cell_left">
						&nbsp;入力済条件
					</td>
				</tr>
				</table>
			</div>
			<%
			'条件表示HTMLを出力(大ブロック毎)
			Call asCreateHtml_JokenDisp_LargeBlock("A", "商品情報")
			Call asCreateHtml_JokenDisp_LargeBlock("B", "キーワード")
			Call asCreateHtml_JokenDisp_LargeBlock("C", "品質情報")
			%>
		</div>
		<%'++++++++++ 表示切替領域 ++++++++++%>
	</div>
	<%
	End If

	'-------------------------------------------------------
	' 条件入力部分、レーヤーのHTMLを出力
	'-------------------------------------------------------
	'条件入力HTMLを出力(大ブロック毎)
	Call asCreateHtml_JokenInput_LargeBlock("A", "商品情報")
	Call asCreateHtml_JokenInput_LargeBlock("B", "キーワード")
	Call asCreateHtml_JokenInput_LargeBlock("C", "品質情報")
	'ダウンロードレイヤー
	Call asCreateHtml_DownloadLayer()
	Call asCreateHtml_SelectDownloadLayer()
	'原産国検索レイヤー
	Call asCreateHtml_GensanSearchLayer()
	
	
End Sub
%>


<%
Sub asCreateHtml_MeisaiJyoken()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiJyoken() 
'*  版数        : 001
'*  機能概要    : 明細条件入力HTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.24  新規作成 by 鈴木
'*              : Rev 13.8.8   国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'*              : Rev 13.9.26  検索条件追加、画像無し商品一覧追加 by 吉村
'************************************************************************
	Dim xInit_MeisaiKubun
	Dim xInit_WithImage
	Dim xInit_DispCnt
	Dim xInit_OrderTarget
	Dim xInit_OrderKubun
	Dim xInit_SearchTarget
	
	'初期選択値を取得
	If Trim(CStr(Request("hidMeisaiKubun"))) <> "" Then
		xInit_MeisaiKubun  = CInt(Trim(CStr(Request("hidMeisaiKubun"))))
		xInit_WithImage    = Trim(CStr(Request("hidWithImage")))
		xInit_DispCnt      = CInt(Trim(CStr(Request("hidDispCnt"))))
		xInit_OrderTarget  = CInt(Trim(CStr(Request("hidOrderTarget"))))
		xInit_OrderKubun   = CInt(Trim(CStr(Request("hidOrderKubun"))))
		xInit_SearchTarget = CInt(Trim(CStr(Request("hidSearchTarget"))))
	Else
		xInit_MeisaiKubun  = 1
		xInit_WithImage    = "1"
		xInit_DispCnt      = 5
        If Request("flgCodeShiteiSelect") = "1" Then
            xInit_OrderTarget  = P_CON_HYOJIJUN_SHITEI_CODE
        Else
    		xInit_OrderTarget  = P_CON_HYOJIJUN_PRODUCT_CODE
        End If
		xInit_OrderKubun   = 1
		xInit_SearchTarget = 2
		'クッキー値セット
		If Trim(CStr(Request("cookieWithImage"))) <> "" Then
			xInit_WithImage = Trim(CStr(Request("cookieWithImage")))
		End If
		If Trim(CStr(Request("cookieDispCnt"))) <> "" Then
			xInit_DispCnt = CInt(Trim(CStr(Request("cookieDispCnt"))))
		End If
	End If
	'非表示項目を初期値としないようにする
	If (SESSION("PROCID") = P_CON_PGID) And (xInit_MeisaiKubun = 3) Then
		xInit_MeisaiKubun = 1
	End If
%>
<%If apintJyoken_WorkJyokenCnt > 0 Then%>
<table class="tbl_radius tbl_shadow tbl_border" style="display:none;">
<%Else%>
<table class="tbl_radius tbl_shadow tbl_border">
<%End If%>
<colgroup>
	<col width="80px">
	<col width="400px">
	<col width="80px">
	<col width="220px">
</colgroup>
<tr>
	<td class="cell_header">
		出力内容
	</td>
	<td class="cell_field" <% = cfIIf(SESSION("PROCID") =  P_CON_PGID_SSO, "colspan=""3""", "") %>>
		<input type="radio" name="rdoMeisaiKubun" id="rdoMeisaiKubun_1" value="<%= P_CON_MEISAI_KUBUN_SHOHIN%>"       <%= cfCompareToChecked(xInit_MeisaiKubun, P_CON_MEISAI_KUBUN_SHOHIN)%>      ><label for="rdoMeisaiKubun_1">商品一覧</label>
		<input type="checkbox" name="chkWithImage" id="chkWithImage" value="1" <%= cfCompareToChecked(xInit_WithImage, "1")%>><label for="chkWithImage">画像表示有り</label>
		<input type="radio" name="rdoMeisaiKubun" id="rdoMeisaiKubun_2" value="<%= P_CON_MEISAI_KUBUN_MAKER%>"        <%= cfCompareToChecked(xInit_MeisaiKubun, P_CON_MEISAI_KUBUN_MAKER)%>       ><label for="rdoMeisaiKubun_2">JANﾒｰｶｰ一覧</label>
		<%If SESSION("PROCID") =  P_CON_PGID_SSO Then%>
		<input type="radio" name="rdoMeisaiKubun" id="rdoMeisaiKubun_3" value="<%= P_CON_MEISAI_KUBUN_MAKER_KOKUBU%>" <%= cfCompareToChecked(xInit_MeisaiKubun, P_CON_MEISAI_KUBUN_MAKER_KOKUBU)%>><label for="rdoMeisaiKubun_3">ﾒｰｶｰ一覧</label>
		<%End If%>
		<input type="radio" name="rdoMeisaiKubun" id="rdoMeisaiKubun_4" value="<%= P_CON_MEISAI_KUBUN_CATEGORY%>"     <%= cfCompareToChecked(xInit_MeisaiKubun, P_CON_MEISAI_KUBUN_CATEGORY)%>    ><label for="rdoMeisaiKubun_4">ｶﾃｺﾞﾘ一覧</label>
	</td>
	<%If SESSION("PROCID") <>  P_CON_PGID_SSO Then%>
	<td class="cell_header">
		表示件数
	</td>
	<td class="cell_field">
		<select name="selDispCnt" class="selNum3">
			<option value="5"   <%= cfCompareToSelected(xInit_DispCnt,   5)%>>5  </option>
			<option value="10"  <%= cfCompareToSelected(xInit_DispCnt,  10)%>>10 </option>
			<option value="15"  <%= cfCompareToSelected(xInit_DispCnt,  15)%>>15 </option>
			<option value="20"  <%= cfCompareToSelected(xInit_DispCnt,  20)%>>20 </option>
			<option value="25"  <%= cfCompareToSelected(xInit_DispCnt,  25)%>>25 </option>
			<option value="30"  <%= cfCompareToSelected(xInit_DispCnt,  30)%>>30 </option>
			<option value="35"  <%= cfCompareToSelected(xInit_DispCnt,  35)%>>35 </option>
			<option value="40"  <%= cfCompareToSelected(xInit_DispCnt,  40)%>>40 </option>
			<option value="45"  <%= cfCompareToSelected(xInit_DispCnt,  45)%>>45 </option>
			<option value="50"  <%= cfCompareToSelected(xInit_DispCnt,  50)%>>50 </option>
			<option value="100" <%= cfCompareToSelected(xInit_DispCnt, 100)%>>100</option>
		</select>件
	</td>
	<%End If%>
</tr>
<tr>
	<td class="cell_header">
		表示順
	</td>
	<td class="cell_field" colspan="3">
		<input type="radio" name="rdoOrderTarget" id="rdoOrderTarget_<% cwStr(P_CON_HYOJIJUN_PRODUCT_CODE) %>"      value="<% cwStr(P_CON_HYOJIJUN_PRODUCT_CODE) %>" <%= cfCompareToChecked(xInit_OrderTarget, P_CON_HYOJIJUN_PRODUCT_CODE)%>><label for="rdoOrderTarget_<% cwStr(P_CON_HYOJIJUN_PRODUCT_CODE) %>">商品ｺｰﾄﾞ</label>
		<input type="radio" name="rdoOrderTarget" id="rdoOrderTarget_<% cwStr(P_CON_HYOJIJUN_JAN_CODE) %>"          value="<% cwStr(P_CON_HYOJIJUN_JAN_CODE) %>" <%= cfCompareToChecked(xInit_OrderTarget, P_CON_HYOJIJUN_JAN_CODE)%>><label for="rdoOrderTarget_<% cwStr(P_CON_HYOJIJUN_JAN_CODE) %>">JANコード</label>
		<input type="radio" name="rdoOrderTarget" id="rdoOrderTarget_<% cwStr(P_CON_HYOJIJUN_MAKER_NAME) %>"        value="<% cwStr(P_CON_HYOJIJUN_MAKER_NAME) %>" <%= cfCompareToChecked(xInit_OrderTarget, P_CON_HYOJIJUN_MAKER_NAME)%>><label for="rdoOrderTarget_<% cwStr(P_CON_HYOJIJUN_MAKER_NAME) %>">ﾒｰｶｰ名</label>
		<input type="radio" name="rdoOrderTarget" id="rdoOrderTarget_<% cwStr(P_CON_HYOJIJUN_ACCESS_RANKING) %>"    value="<% cwStr(P_CON_HYOJIJUN_ACCESS_RANKING) %>" <%= cfCompareToChecked(xInit_OrderTarget, P_CON_HYOJIJUN_ACCESS_RANKING)%>><label for="rdoOrderTarget_<% cwStr(P_CON_HYOJIJUN_ACCESS_RANKING) %>">アクセスランキング</label>
		<input type="radio" name="rdoOrderTarget" id="rdoOrderTarget_<% cwStr(P_CON_HYOJIJUN_UPDATE_JUN) %>"        value="<% cwStr(P_CON_HYOJIJUN_UPDATE_JUN) %>" <%= cfCompareToChecked(xInit_OrderTarget, P_CON_HYOJIJUN_UPDATE_JUN)%>><label for="rdoOrderTarget_<% cwStr(P_CON_HYOJIJUN_UPDATE_JUN) %>">更新順</label>
        <input type="radio" name="rdoOrderTarget" id="rdoOrderTarget_<% cwStr(P_CON_HYOJIJUN_SHITEI_CODE) %>"       value="<% cwStr(P_CON_HYOJIJUN_SHITEI_CODE) %>" <%= cfCompareToChecked(xInit_OrderTarget, P_CON_HYOJIJUN_SHITEI_CODE)%>><label for="rdoOrderTarget_<% cwStr(P_CON_HYOJIJUN_SHITEI_CODE) %>">指定コード順(該当無し表示)</label>
		<select id="selOrderKubun" name="selOrderKubun">
			<option value="1" <%= cfCompareToSelected(xInit_OrderKubun, 1)%>>昇順</option>
			<option value="2" <%= cfCompareToSelected(xInit_OrderKubun, 2)%>>降順</option>
		</select>
	</td>
</tr>
<%If SESSION("PROCID") =  P_CON_PGID_SSO Then%>
<tr>
	<td class="cell_header">
		検索対象
	</td>
	<td class="cell_field" colspan="1">
		<select id="selSearchTarget" name="selSearchTarget" style="width:104px;">
			<option value="1" <%= cfCompareToSelected(xInit_SearchTarget, 1)%>>自会計</option>
			<option value="2" <%= cfCompareToSelected(xInit_SearchTarget, 2)%>>国分登録商品</option>
			<option value="3" <%= cfCompareToSelected(xInit_SearchTarget, 3)%>>JII(卸共通)</option>
		</select>
	</td>
	<td class="cell_header">
		表示件数
	</td>
	<td class="cell_field">
		<select name="selDispCnt" class="selNum3">
			<option value="5"   <%= cfCompareToSelected(xInit_DispCnt,   5)%>>5  </option>
			<option value="10"  <%= cfCompareToSelected(xInit_DispCnt,  10)%>>10 </option>
			<option value="15"  <%= cfCompareToSelected(xInit_DispCnt,  15)%>>15 </option>
			<option value="20"  <%= cfCompareToSelected(xInit_DispCnt,  20)%>>20 </option>
			<option value="25"  <%= cfCompareToSelected(xInit_DispCnt,  25)%>>25 </option>
			<option value="30"  <%= cfCompareToSelected(xInit_DispCnt,  30)%>>30 </option>
			<option value="35"  <%= cfCompareToSelected(xInit_DispCnt,  35)%>>35 </option>
			<option value="40"  <%= cfCompareToSelected(xInit_DispCnt,  40)%>>40 </option>
			<option value="45"  <%= cfCompareToSelected(xInit_DispCnt,  45)%>>45 </option>
			<option value="50"  <%= cfCompareToSelected(xInit_DispCnt,  50)%>>50 </option>
			<option value="100" <%= cfCompareToSelected(xInit_DispCnt, 100)%>>100</option>
		</select>件
	</td>
</tr>
<%Else%>
<input type="hidden" id="selSearchTarget" name="selSearchTarget" value="3">
<%End If%>
</table>
<%
End Sub
%>


<%
Sub asCreateHtml_JokenDisp_LargeBlock(xKubun, xKubunJp)
'************************************************************************
'*  関数名      : Sub asCreateHtml_JokenDisp_LargeBlock() 
'*  版数        : 001
'*  機能概要    : 条件表示HTMLを出力する(大ブロック毎)
'*  引数        : xKubun   : 大ブロック区分名
'*              : xKubunJp : 大ブロック区分名(日本語)
'*  備考        :
'*  更新履歴    : Rev 11.7.24  新規作成 by 鈴木
'*              : Rev 13.9.26  検索条件追加、画像無し商品一覧追加 by 吉村
'*              : Rev 18.1.12 No.17_065 商品情報検索システム改修_2次 by 矢俣
'************************************************************************
%>
<div id="divJyokenDisp_<%= xKubun%>" class="MiddleSegmentBlock" style="display:block; margin-top:3px;">
	<img src="<%= P_CON_IMG_ICON_GOGLE_MINI%>">
	<b><%= xKubunJp%></b>
	<table id="tblJyokenDisp_<%= xKubun%>">
	<%
	Select Case xKubunJp
		Case "商品情報"
			Call asCreateHtml_JyokenDisplay_AllJyoken("ＫＫ商品ｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ＪＡＮｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ＪＩｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ﾒｰｶｰ商品ｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("JANﾒｰｶｰｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("JANﾒｰｶｰ名")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ﾒｰｶｰｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ﾒｰｶｰ名")
			Call asCreateHtml_JyokenDisplay_AllJyoken("商品名称")
			Call asCreateHtml_JyokenDisplay_AllJyoken("規格")
			Call asCreateHtml_JyokenDisplay_AllJyoken("PB商品")
			Call asCreateHtml_JyokenDisplay_AllJyoken("基準日")
			Call asCreateHtml_JyokenDisplay_AllJyoken("統計部門")
			Call asCreateHtml_JyokenDisplay_AllJyoken("商品部門")
			Call asCreateHtml_JyokenDisplay_AllJyoken("統計ｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("業務用区分")
			Call asCreateHtml_JyokenDisplay_AllJyoken("カテゴリ(大)")
			Call asCreateHtml_JyokenDisplay_AllJyoken("カテゴリ(中)")
			Call asCreateHtml_JyokenDisplay_AllJyoken("カテゴリ(小)")
			Call asCreateHtml_JyokenDisplay_AllJyoken("カテゴリ商品群")
			Call asCreateHtml_JyokenDisplay_AllJyoken("予算グループ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("予算管理")
			Call asCreateHtml_JyokenDisplay_AllJyoken("期間")
			Call asCreateHtml_JyokenDisplay_AllJyoken("容量")
			Call asCreateHtml_JyokenDisplay_AllJyoken("容器形態")
			Call asCreateHtml_JyokenDisplay_AllJyoken("保存方法")
			Call asCreateHtml_JyokenDisplay_AllJyoken("入数")
			Call asCreateHtml_JyokenDisplay_AllJyoken("不定貫")
			Call asCreateHtml_JyokenDisplay_AllJyoken("デリカサイン")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ネット通販サイン")
			Call asCreateHtml_JyokenDisplay_AllJyoken("フロチルサイン")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ＳＰスペック")
			Call asCreateHtml_JyokenDisplay_AllJyoken("終売商品を含める")
			Call asCreateHtml_JyokenDisplay_AllJyoken("リニューアル商品を含める")
			Call asCreateHtml_JyokenDisplay_AllJyoken("売場部門")
			Call asCreateHtml_JyokenDisplay_AllJyoken("希望小売価格")
			Call asCreateHtml_JyokenDisplay_AllJyoken("会計単位")
			Call asCreateHtml_JyokenDisplay_AllJyoken("仕入先ｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("仕入先名")
			Call asCreateHtml_JyokenDisplay_AllJyoken("仕入単価")
			Call asCreateHtml_JyokenDisplay_AllJyoken("小売単価")
			Call asCreateHtml_JyokenDisplay_AllJyoken("酒類味")
			Call asCreateHtml_JyokenDisplay_AllJyoken("種別度数")
			Call asCreateHtml_JyokenDisplay_AllJyoken("酒類タイプⅠ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ＪＩＩ酒類分類")
			Call asCreateHtml_JyokenDisplay_AllJyoken("酒類タイプⅡ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("アルコール度数")
		Case "キーワード"
			Call asCreateHtml_JyokenDisplay_AllJyoken("ｷｰﾜｰﾄﾞ1")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ｷｰﾜｰﾄﾞ1対象")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ｷｰﾜｰﾄﾞ2")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ｷｰﾜｰﾄﾞ2対象")
		Case "品質情報"
			Call asCreateHtml_JyokenDisplay_AllJyoken("ｱﾚﾙｹﾞﾝ情報")
			Call asCreateHtml_JyokenDisplay_AllJyoken("原産国")
			Call asCreateHtml_JyokenDisplay_AllJyoken("原材料")
			Call asCreateHtml_JyokenDisplay_AllJyoken("原材料原産地")
			Call asCreateHtml_JyokenDisplay_AllJyoken("生産都道府県")
			Call asCreateHtml_JyokenDisplay_AllJyoken("米ﾄﾚｰｻﾋﾞﾘﾃｨ区分")
			Call asCreateHtml_JyokenDisplay_AllJyoken("伝達義務対象原材料名")
			Call asCreateHtml_JyokenDisplay_AllJyoken("産地情報伝達方法")
			Call asCreateHtml_JyokenDisplay_AllJyoken("米原料産地情報")
	End Select
	%>
	</table>
</div>
<%
End Sub
%>


<%
Sub asCreateHtml_JokenInput_LargeBlock(xKubun, xKubunJp)
'************************************************************************
'*  関数名      : Sub asCreateHtml_JokenInput_LargeBlock() 
'*  版数        : 001
'*  機能概要    : 条件入力HTMLを出力する(大ブロック毎)
'*  引数        : xKubun   : 大ブロック区分名
'*              : xKubunJp : 大ブロック区分名(日本語)
'*  備考        :
'*  更新履歴    : Rev11.7.24 新規作成 by 鈴木
'*              : Rev 13.9.26  検索条件追加、画像無し商品一覧追加 by 吉村
'************************************************************************
%>
<div class="LargeSegmentBlock FullWidth">
	<%'ヘッダ + 表示切替ボタン%>
	<div class="LargeSegmentTitleHeader">
		<table width="100%">
		<tr>
			<td class="cell_left">
				<%= xKubunJp%>
			</td>
			<td class="cell_right">
				<input type="image" src="<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>" name="imgToggle_<%= xKubun%>" id="idImageToggle_<%= xKubun%>" class="img_button" alt="<%= xKubunJp%>の表示切替" />
			</td>
		</tr>
		</table>
	</div>
	<%'++++++++++ 表示切替領域 ++++++++++%>
	<div id="idLargeSegmentToggleBlock_<%= xKubun%>">
		<%'見出し + クリアボタン%>
		<div class="LargeSegmentMidashi">
			<!--
			<table width="100%" height="100%">
			-->
			<table width="100%">
			<tr>
				<td class="cell_left" width="10px"><img src="<%= P_CON_IMG_ICON_GOGLE%>"></td>
				<td class="cell_left">&nbsp;<%= xKubunJp%></td>
				<td class="cell_right" style="vertical-align:bottom;"><input type="image" src="<%= G_CON_IMG_BTN_SUB_CLEAR%>" name="imgClear_<%= xKubun%>" class="img_button" alt="<%= xKubunJp%>をクリア"></td>
			</tr>
			</table>
		</div>
		<%'カテゴリ表示切替ボタン%>
		<div class="MiddleSegmentButtonBlock">
			<%Select Case xKubunJp%>
			<%Case "商品情報"%>
			<input type="image" src="<%= P_CON_IMG_MID_TOGGLE_KIHON_OFF%>"    name="imgToggle_A1" id="idImageToggle_A1" class="img_button" alt="基本情報" />
			<input type="image" src="<%= P_CON_IMG_MID_TOGGLE_BUNRUI_OFF%>"   name="imgToggle_A2" id="idImageToggle_A2" class="img_button" alt="商品分類" />
			<input type="image" src="<%= P_CON_IMG_MID_TOGGLE_SHOSAI_OFF%>"   name="imgToggle_A3" id="idImageToggle_A3" class="img_button" alt="商品詳細" />
			<%If SESSION("PROCID") =  P_CON_PGID_SSO Then%>
			<input type="image" src="<%= P_CON_IMG_MID_TOGGLE_KAIKEI_OFF%>"   name="imgToggle_A4" id="idImageToggle_A4" class="img_button" alt="会計単位情報" />
			<%End If%>
			<input type="image" src="<%= P_CON_IMG_MID_TOGGLE_SHURUI_OFF%>"   name="imgToggle_A5" id="idImageToggle_A5" class="img_button" alt="酒類情報" />
			<%Case "品質情報"%>
			<input type="image" src="<%= P_CON_IMG_MID_TOGGLE_ALLERGEN_OFF%>" name="imgToggle_C1" id="idImageToggle_C1" class="img_button" alt="アレルゲン"  />
			<input type="image" src="<%= P_CON_IMG_MID_TOGGLE_GENSAN_OFF%>"   name="imgToggle_C2" id="idImageToggle_C2" class="img_button" alt="原産地情報"  />
			<input type="image" src="<%= P_CON_IMG_MID_TOGGLE_RICE_OFF%>"     name="imgToggle_C3" id="idImageToggle_C3" class="img_button" alt="米ﾄﾚｰｻﾋﾞﾘﾃｨ" />
			<%End Select%>
		</div>
		<%'入力部%>
		<form name="frm_<%= xKubun%>">
			<input type="reset" style="display:none;">
			<%
			'中ブロック
			Select Case xKubunJp
			Case "商品情報"
				Call asCreateHtml_JokenInput_MiddleBlock("A1", False)
				Call asCreateHtml_JokenInput_MiddleBlock("A2", False)
				Call asCreateHtml_JokenInput_MiddleBlock("A3", False)
				If SESSION("PROCID") =  P_CON_PGID_SSO Then
					Call asCreateHtml_JokenInput_MiddleBlock("A4", False)
				End If
				Call asCreateHtml_JokenInput_MiddleBlock("A5", False)
			Case "キーワード"
				Call asCreateHtml_JokenInput_MiddleBlock("B1", True)
				Call asCreateHtml_JokenInput_MiddleBlock("B2", True)
			Case "品質情報"
				Call asCreateHtml_JokenInput_MiddleBlock("C1", False)
				Call asCreateHtml_JokenInput_MiddleBlock("C2", False)
				Call asCreateHtml_JokenInput_MiddleBlock("C3", False)
			End Select
			%>
		</form>
	</div>
	<%'++++++++++ 表示切替領域 ++++++++++%>
</div>
<%
End Sub
%>



<%
Sub asCreateHtml_JokenInput_MiddleBlock(xKubun, xDispFlag)
'************************************************************************
'*  関数名      : Sub asCreateHtml_JokenInput_MiddleBlock() 
'*  版数        : 001
'*  機能概要    : 条件入力HTMLを出力する(中ブロック毎)
'*  引数        : xKubun    : 中ブロック区分
'*              : xDispFlag : 初期表示フラグ
'*  備考        :
'*  更新履歴    : Rev 11.7.24  新規作成 by 鈴木
'*              : Rev 13.9.26  検索条件追加、画像無し商品一覧追加 by 吉村
'*              : Rev 18.1.12 No.17_065 商品情報検索システム改修_2次 by 矢俣
'************************************************************************
%>
<div id="idMiddleSegmentBlock_<%= xKubun%>" class="MiddleSegmentBlock" <%If xDispFlag = True Then%>style="display:block;"<%End If%>>
	<table width="100%">
	<colgroup>
		<col width="150px">
		<col width="160px">
		<col width="140px">
		<col width="*">
	</colgroup>
	<tr>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
	</tr>
	<%
	Select Case xKubun
		Case "A1"
			If SESSION("PROCID") = P_CON_PGID_SSO Then
				Call asCreateHtml_JyokenInput_Jyoken("ＫＫ商品ｺｰﾄﾞ"        , "")
			End If
			Call asCreateHtml_JyokenInput_Jyoken("ＪＡＮｺｰﾄﾞ"          , "")
			Call asCreateHtml_JyokenInput_Jyoken("ＪＩｺｰﾄﾞ"            , "")
			Call asCreateHtml_JyokenInput_Jyoken("ﾒｰｶｰ商品ｺｰﾄﾞ"        , "")
			Call asCreateHtml_JyokenInput_Jyoken("JANﾒｰｶｰｺｰﾄﾞ"         , "JANﾒｰｶｰ名")
			If SESSION("PROCID") = P_CON_PGID_SSO Then
				Call asCreateHtml_JyokenInput_Jyoken("ﾒｰｶｰｺｰﾄﾞ"            , "ﾒｰｶｰ名")
			End If
			Call asCreateHtml_JyokenInput_Jyoken("商品名称"            , "")
			Call asCreateHtml_JyokenInput_Jyoken("規格"                , "")
			Call asCreateHtml_JyokenInput_Jyoken("PB商品"              , "")
			Call asCreateHtml_JyokenInput_Jyoken("基準日"              , "")
		Case "A2"
			If SESSION("PROCID") = P_CON_PGID_SSO Then
				Call asCreateHtml_JyokenInput_Jyoken("商品部門"            , "統計部門")
			End If
			If SESSION("PROCID") = P_CON_PGID_SSO Then
				Call asCreateHtml_JyokenInput_Jyoken("統計ｺｰﾄﾞ"            , "業務用区分")
			Else
				Call asCreateHtml_JyokenInput_Jyoken("業務用区分"          , "")
			End If
			Call asCreateHtml_JyokenInput_Jyoken("カテゴリ(大)"        , "カテゴリ商品群")
			Call asCreateHtml_JyokenInput_Jyoken("カテゴリ(中)"        , "")
			Call asCreateHtml_JyokenInput_Jyoken("カテゴリ(小)"        , "")
			If SESSION("PROCID") = P_CON_PGID_SSO Then
				Call asCreateHtml_JyokenInput_Jyoken("予算グループ"        , "")
				Call asCreateHtml_JyokenInput_Jyoken("予算管理"            , "")
			End If
		Case "A3"
			Call asCreateHtml_JyokenInput_Jyoken("期間"              , "")
			Call asCreateHtml_JyokenInput_Jyoken("容量"                , "")
			Call asCreateHtml_JyokenInput_Jyoken("容器形態"            , "保存方法")
			Call asCreateHtml_JyokenInput_Jyoken("入数"                , "")
			Call asCreateHtml_JyokenInput_Jyoken("不定貫"              , "")
			If SESSION("PROCID") =  P_CON_PGID_SSO Then
				Call asCreateHtml_JyokenInput_Jyoken("ＳＰスペック"        , "")
			End If
			Call asCreateHtml_JyokenInput_Jyoken("デリカサイン"          , "")
			Call asCreateHtml_JyokenInput_Jyoken("ネット通販サイン"      , "")
			Call asCreateHtml_JyokenInput_Jyoken("フロチルサイン"        , "")
			Call asCreateHtml_JyokenInput_Jyoken("終売商品を含める"    , "")
			Call asCreateHtml_JyokenInput_Jyoken("リニューアル商品を含める" , "")
			Call asCreateHtml_JyokenInput_Jyoken("売場部門"            , "")
			Call asCreateHtml_JyokenInput_Jyoken("希望小売価格"        , "")
		Case "A4"
			If apintJyoken_WorkJyokenCnt = 0 Then
				Call asCreateHtml_JyokenInput_Jyoken("会計単位"            , "")
			End If
			Call asCreateHtml_JyokenInput_Jyoken("仕入先ｺｰﾄﾞ"          , "仕入先名")
			Call asCreateHtml_JyokenInput_Jyoken("仕入単価"            , "")
			Call asCreateHtml_JyokenInput_Jyoken("小売単価"            , "")
		Case "A5"
			Call asCreateHtml_JyokenInput_Jyoken("酒類味"              , "種別度数")
			Call asCreateHtml_JyokenInput_Jyoken("酒類タイプⅠ"        , "ＪＩＩ酒類分類")
			Call asCreateHtml_JyokenInput_Jyoken("酒類タイプⅡ"        , "アルコール度数")
		Case "B1"
			Call asCreateHtml_JyokenInput_Jyoken("ｷｰﾜｰﾄﾞ1"             , "")
			Call asCreateHtml_JyokenInput_Jyoken("ｷｰﾜｰﾄﾞ1対象"         , "")
		Case "B2"
			Call asCreateHtml_JyokenInput_Jyoken("ｷｰﾜｰﾄﾞ2"             , "")
			Call asCreateHtml_JyokenInput_Jyoken("ｷｰﾜｰﾄﾞ2対象"         , "")	
		Case "C1"
			Call asCreateHtml_JyokenInput_Jyoken("ｱﾚﾙｹﾞﾝ情報"          , "")
		Case "C2"
			Call asCreateHtml_JyokenInput_Jyoken("原産国"              , "")
			Call asCreateHtml_JyokenInput_Jyoken("原材料"              , "")
			Call asCreateHtml_JyokenInput_Jyoken("原材料原産地"        , "")
			Call asCreateHtml_JyokenInput_Jyoken("生産都道府県"        , "")
		Case "C3"
			Call asCreateHtml_JyokenInput_Jyoken("米ﾄﾚｰｻﾋﾞﾘﾃｨ区分"     , "")
			Call asCreateHtml_JyokenInput_Jyoken("伝達義務対象原材料名", "")
			Call asCreateHtml_JyokenInput_Jyoken("産地情報伝達方法"    , "")
			Call asCreateHtml_JyokenInput_Jyoken("米原料産地情報"      , "")
	End Select
	%>
	</table>
</div>
<%
End Sub
%>


<%
Sub asCreateHtml_JyokenInput_Jyoken(xJyokenName1, xJyokenName2)
'************************************************************************
'*  関数名		: Sub asCreateHtml_JyokenInput_Jyoken() 
'*  版数		: 001
'*  機能概要	: 条件入力HTMLを出力する(条件毎)
'*  引数		: xJyokenName1 : 条件名称(左)
'*				: xJyokenName2 : 条件名称(右)
'*  備考		:
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
%>
<tr>
	<td class="joken_header">
		<%
		Response.Write(xJyokenName1)
		Select Case xJyokenName1
			Case "原産国"
				Call asCreateHtml_JyokenInput_Gensankoku_Header
			Case "ｱﾚﾙｹﾞﾝ情報"
				Call asCreateHtml_JyokenInput_Allergen_Header
		End Select
		%>
	</td>
	<td class="joken_field" <%If xJyokenName2 = "" Then%>colspan="3"<%End If%>>
		<%
		'jyoken/include.aspの検索条件入力HTML生成関数を呼び出し
		Call asCreateHtml_JyokenInput_AllJyoken(xJyokenName1)
		%>
	</td>
	<%If xJyokenName2 <> "" Then%>
	<td class="joken_header">
		<%= xJyokenName2%>
	</td>
	<td class="joken_field">
		<%
		'jyoken/include.aspの検索条件入力HTML生成関数を呼び出し
		Call asCreateHtml_JyokenInput_AllJyoken(xJyokenName2)
		%>
	</td>
	<%End If%>
</tr>
<%	
End Sub
%>

