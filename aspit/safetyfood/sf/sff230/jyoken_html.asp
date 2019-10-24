<!-- Rev12.11.6 jyoken_html.asp -->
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
'*  更新履歴    : Rev 12.11.6 新規作成 by 神田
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
	<img src="<%= G_CON_IMG_BTN_SUB_RETURN%>" alt="戻る" class="img_button" name="imgReturn">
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
					<img src="<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>" name="imgToggle_J" class="img_button" alt="絞込条件の表示切替">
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
			Call asCreateHtml_JokenDisp_LargeBlock("A", "見積情報")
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
	Call asCreateHtml_JokenInput_LargeBlock("A", "見積情報")

	'アップロードレイヤー
	Call asCreateHtml_UploadLayer()
	'ダウンロードレイヤー
	Call asCreateHtml_DownloadLayer()
	'エクセルダウンロードDIV
	Call asCreateHtml_Common_ExcelDownload()
	
	'スペースDIV
	Call asCreateHtml_Common_SpaceForIPad()
	
End Sub
%>


<%
Sub asCreateHtml_MeisaiJyoken()
'************************************************************************
'*  関数名		: Sub asCreateHtml_MeisaiJyoken() 
'*  版数		: 001
'*  機能概要	: 明細条件入力HTMLを出力する
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev 12.11.6 新規作成 by 神田
'************************************************************************
	Dim xInit_MeisaiKubun
	Dim xInit_DispCnt
	Dim xInit_SearchTarget
	Dim xInit_OutputTanni
	Dim xInit_OutputOrder
	Dim xIdx

	Dim xInit_OrderTarget
	Dim xInit_OrderKubun

	
	'初期選択値を取得
	If Trim(CStr(Request("hidMeisaiKubun"))) <> "" Then
		xInit_MeisaiKubun  = CStr(Trim(CStr(Request("hidMeisaiKubun"))))
		xInit_DispCnt      = CStr(Trim(CStr(Request("hidDispCnt"))))
		xInit_SearchTarget = CStr(Trim(CStr(Request("hidSearchTarget"))))
		xInit_OutputTanni  = CStr(Trim(CStr(Request("hidOutputTanni"))))
		xInit_OutputOrder  = CStr(Trim(CStr(Request("hidOutputOrder"))))
		xInit_OrderKubun   = CStr(Trim(CStr(Request("hidOrderKubun"))))
	Else
		xInit_MeisaiKubun  = P_CON_MEISAI_KUBUN_MITUMORI
		xInit_DispCnt      = 10
		xInit_SearchTarget = apstrKaikeiTanni
		xInit_OutputTanni  = P_CON_OUTPUT_TANNI_NOTHING
		xInit_OutputOrder  = P_CON_OUTPUT_ORDER_DATE
		xInit_OrderKubun   = 1
		'クッキー値セット
		If Trim(CStr(Request("cookieMeisaiKubun"))) <> "" Then
			xInit_MeisaiKubun = CStr(Trim(CStr(Request("cookieMeisaiKubun"))))
		End If
		If Trim(CStr(Request("cookieDispCnt"))) <> "" Then
			xInit_DispCnt = CStr(Trim(CStr(Request("cookieDispCnt"))))
		End If
		If Trim(CStr(Request("cookieOutputTanni"))) <> "" Then
			xInit_OutputTanni = CStr(Trim(CStr(Request("cookieOutputTanni"))))
		End If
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
	<col width="100px">
</colgroup>
<tr>
	<td class="cell_header">
		出力区分
	</td>
	<td class="cell_field">
		<input type="radio" name="rdoMeisaiKubun" id="rdoMeisaiKubun_1" value="<%= P_CON_MEISAI_KUBUN_MITUMORI%>" <%= cfCompareToChecked(xInit_MeisaiKubun, P_CON_MEISAI_KUBUN_MITUMORI)%>><label for="rdoMeisaiKubun_1">見積一覧</label>
		<input type="radio" name="rdoMeisaiKubun" id="rdoMeisaiKubun_2" value="<%= P_CON_MEISAI_KUBUN_SHOHIN%>"   <%= cfCompareToChecked(xInit_MeisaiKubun, P_CON_MEISAI_KUBUN_SHOHIN)%>  ><label for="rdoMeisaiKubun_2">商品一覧</label>
	</td>
	<td class="cell_header">
		表示件数
	</td>
	<td class="cell_field">
		<select name="selDispCnt" class="selNum2">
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
<tr>
	<td class="cell_header">
		検索対象
	</td>
	<td class="cell_field" colspan="3">
		<select id="selSearchTarget" name="selSearchTarget" style="width:140px;">
<%		For xIdx = 0 To aplngMKaikeiTanniCount - 1%>
			<option value="<%= apstrMKaikeiTanniData(0, xIdx)%>" <%= cfCompareToSelected(xInit_SearchTarget, apstrMKaikeiTanniData(0, xIdx))%>><%= apstrMKaikeiTanniData(0, xIdx)%>：<%= apstrMKaikeiTanniData(1, xIdx)%></option>
<%		Next%>
		</select>
	</td>
</tr>
<tr>
	<td class="cell_header">
		出力単位
	</td>
	<td class="cell_field" colspan="3">
		<input type="radio" name="rdoOutputTanni" id="rdoOutputTanni_1" value="<%= P_CON_OUTPUT_TANNI_NOTHING%>"   <%= cfCompareToChecked(xInit_OutputTanni, P_CON_OUTPUT_TANNI_NOTHING)%>  ><label for="rdoOutputTanni_1">なし</label>
		<input type="radio" name="rdoOutputTanni" id="rdoOutputTanni_2" value="<%= P_CON_OUTPUT_TANNI_TANTOU%>"    <%= cfCompareToChecked(xInit_OutputTanni, P_CON_OUTPUT_TANNI_TANTOU)%>   ><label for="rdoOutputTanni_2">担当者別</label>
		<input type="radio" name="rdoOutputTanni" id="rdoOutputTanni_3" value="<%= P_CON_OUTPUT_TANNI_TOKUISAKI%>" <%= cfCompareToChecked(xInit_OutputTanni, P_CON_OUTPUT_TANNI_TOKUISAKI)%>><label for="rdoOutputTanni_3">得意先別</label>
		<input type="radio" name="rdoOutputTanni" id="rdoOutputTanni_4" value="<%= P_CON_OUTPUT_TANNI_GYOTAI%>"    <%= cfCompareToChecked(xInit_OutputTanni, P_CON_OUTPUT_TANNI_GYOTAI)%>   ><label for="rdoOutputTanni_4">業態別</label>
	</td>
</tr>
<tr>
	<td class="cell_header">
		出力順
	</td>
	<td class="cell_field" colspan="3">
		<input type="radio" name="rdoOutputOrder" id="rdoOutputOrder_1" value="<%= P_CON_OUTPUT_ORDER_DATE%>"   <%= cfCompareToChecked(xInit_OutputOrder, P_CON_OUTPUT_ORDER_DATE)%>  ><label for="rdoOutputOrder_1">提出日</label>
		<input type="radio" name="rdoOutputOrder" id="rdoOutputOrder_2" value="<%= P_CON_OUTPUT_ORDER_PRICE%>"  <%= cfCompareToChecked(xInit_OutputOrder, P_CON_OUTPUT_ORDER_PRICE)%> ><label for="rdoOutputOrder_2">納価</label>
		<input type="radio" name="rdoOutputOrder" id="rdoOutputOrder_3" value="<%= P_CON_OUTPUT_ORDER_PROFIT%>" <%= cfCompareToChecked(xInit_OutputOrder, P_CON_OUTPUT_ORDER_PROFIT)%>><label for="rdoOutputOrder_3">限界利益</label>
		<select name="selOrderKubun" id="idselOrderKubun">
			<option value="1" <%= cfCompareToSelected(xInit_OrderKubun, 1)%>>昇順</option>
			<option value="2" <%= cfCompareToSelected(xInit_OrderKubun, 2)%>>降順</option>
		</select>
	</td>
</tr>
</table>
<%
End Sub
%>


<%
Sub asCreateHtml_JokenDisp_LargeBlock(xKubun, xKubunJp)
'************************************************************************
'*  関数名		: Sub asCreateHtml_JokenDisp_LargeBlock() 
'*  機能概要	: 条件表示HTMLを出力する(大ブロック毎)
'*  引数		: xKubun   : 大ブロック区分名
'*				: xKubunJp : 大ブロック区分名(日本語)
'*  備考		:
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
%>
<div id="divJyokenDisp_<%= xKubun%>" class="MiddleSegmentBlock" style="display:block; margin-top:3px;">
	<img src="<%= P_CON_IMG_ICON_GOGLE_MINI%>">
	<b><%= xKubunJp%></b>
	<table id="tblJyokenDisp_<%= xKubun%>">
	<%
	Select Case xKubunJp
		Case "見積情報"
			Call asCreateHtml_JyokenDisplay_AllJyoken("見積書番号")
			Call asCreateHtml_JyokenDisplay_AllJyoken("見積書担当者")
			Call asCreateHtml_JyokenDisplay_AllJyoken("見積書担当者ｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("見積書担当者名")
			Call asCreateHtml_JyokenDisplay_AllJyoken("量販店ｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("量販店名")
			Call asCreateHtml_JyokenDisplay_AllJyoken("得意先ｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("得意先名")
			Call asCreateHtml_JyokenDisplay_AllJyoken("業態")
			Call asCreateHtml_JyokenDisplay_AllJyoken("提出日")
			Call asCreateHtml_JyokenDisplay_AllJyoken("Hｷｰﾜｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("発行区分")

			Call asCreateHtml_JyokenDisplay_AllJyoken("ＫＫ商品ｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ＪＡＮｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ＪＩｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("商品名称")
			Call asCreateHtml_JyokenDisplay_AllJyoken("規格")
			Call asCreateHtml_JyokenDisplay_AllJyoken("JANﾒｰｶｰｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("JANﾒｰｶｰ名")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ﾒｰｶｰｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("ﾒｰｶｰ名")
			Call asCreateHtml_JyokenDisplay_AllJyoken("仕入先ｺｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("仕入先名")
			Call asCreateHtml_JyokenDisplay_AllJyoken("Mｷｰﾜｰﾄﾞ")
			Call asCreateHtml_JyokenDisplay_AllJyoken("採用情報")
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
'*  関数名		: Sub asCreateHtml_JokenInput_LargeBlock()
'*  機能概要	: 条件入力HTMLを出力する(大ブロック毎)
'*  引数		: xKubun   : 大ブロック区分名
'*				: xKubunJp : 大ブロック区分名(日本語)
'*  備考		:
'*  更新履歴	: Rev 12.11.6 新規作成 by 神田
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
				<img src="<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>" name="imgToggle_<%= xKubun%>" class="img_button" alt="<%= xKubunJp%>の表示切替">
			</td>
		</tr>
		</table>
	</div>
	<%'++++++++++ 表示切替領域 ++++++++++%>
	<div id="idLargeSegmentToggleBlock_<%= xKubun%>">
		<%'見出し + クリアボタン%>
		<div class="LargeSegmentMidashi">
			<table width="100%">
			<tr>
				<td class="cell_left" width="10px"><img src="<%= P_CON_IMG_ICON_GOGLE%>"></td>
				<td class="cell_left">&nbsp;<%= xKubunJp%></td>
				<td class="cell_right" style="vertical-align:bottom;"><img src="<%= G_CON_IMG_BTN_SUB_CLEAR%>" name="imgClear_<%= xKubun%>" class="img_button" alt="<%= xKubunJp%>をクリア"></td>
			</tr>
			</table>
		</div>
		<%'カテゴリ表示切替ボタン%>
		<div class="MiddleSegmentButtonBlock">
			<%Select Case xKubunJp%>
			<%Case "見積情報"%>
			<img src="<%= P_CON_IMG_MID_TOGGLE_HEADER_OFF%>" name="imgToggle_A1" class="img_button" alt="ヘッダ情報">
			<img src="<%= P_CON_IMG_MID_TOGGLE_MEISAI_OFF%>" name="imgToggle_A2" class="img_button" alt="明細情報">
			<%End Select%>
		</div>
		<%'入力部%>
		<form name="frm_<%= xKubun%>">
			<input type="reset" style="display:none;">
			<%
			'中ブロック
			Select Case xKubunJp
			Case "見積情報"
				Call asCreateHtml_JokenInput_MiddleBlock("A1", False)
				Call asCreateHtml_JokenInput_MiddleBlock("A2", False)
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
'*  関数名		: Sub asCreateHtml_JokenInput_MiddleBlock()
'*  機能概要	: 条件入力HTMLを出力する(中ブロック毎)
'*  引数		: xKubun    : 中ブロック区分
'*				: xDispFlag : 初期表示フラグ
'*  備考		:
'*  更新履歴	: Rev 12.11.6 新規作成 by 神田
'************************************************************************
%>
<div id="idMiddleSegmentBlock_<%= xKubun%>" class="MiddleSegmentBlock" <%If xDispFlag = True Then%>style="display:block;"<%End If%>>
	<table width="100%">
	<colgroup>
		<col width="140px">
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
			Call asCreateHtml_JyokenInput_Jyoken("見積書番号"       , "")
			Call asCreateHtml_JyokenInput_Jyoken("見積書担当者"     , "")
			Call asCreateHtml_JyokenInput_Jyoken("見積書担当者ｺｰﾄﾞ" , "見積書担当者名")
			Call asCreateHtml_JyokenInput_Jyoken("量販店ｺｰﾄﾞ"       , "量販店名")
			Call asCreateHtml_JyokenInput_Jyoken("得意先ｺｰﾄﾞ"       , "得意先名")
			Call asCreateHtml_JyokenInput_Jyoken("業態"             , "")
			Call asCreateHtml_JyokenInput_Jyoken("提出日"           , "")
			Call asCreateHtml_JyokenInput_Jyoken("Hｷｰﾜｰﾄﾞ"          , "")
			Call asCreateHtml_JyokenInput_Jyoken("発行区分"         , "")
		Case "A2"
			Call asCreateHtml_JyokenInput_Jyoken("ＫＫ商品ｺｰﾄﾞ"     , "")
			Call asCreateHtml_JyokenInput_Jyoken("ＪＡＮｺｰﾄﾞ"       , "")
			Call asCreateHtml_JyokenInput_Jyoken("ＪＩｺｰﾄﾞ"         , "")
			Call asCreateHtml_JyokenInput_Jyoken("商品名称"         , "")
			Call asCreateHtml_JyokenInput_Jyoken("規格"             , "")
			Call asCreateHtml_JyokenInput_Jyoken("JANﾒｰｶｰｺｰﾄﾞ"      , "JANﾒｰｶｰ名")
			Call asCreateHtml_JyokenInput_Jyoken("ﾒｰｶｰｺｰﾄﾞ"         , "ﾒｰｶｰ名")
			Call asCreateHtml_JyokenInput_Jyoken("仕入先ｺｰﾄﾞ"       , "仕入先名")
			Call asCreateHtml_JyokenInput_Jyoken("Mｷｰﾜｰﾄﾞ"          , "")
			Call asCreateHtml_JyokenInput_Jyoken("採用情報"         , "")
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
'*  機能概要	: 条件入力HTMLを出力する(条件毎)
'*  引数		: xJyokenName1 : 条件名称(左)
'*				: xJyokenName2 : 条件名称(右)
'*  備考		:
'*  更新履歴	: Rev 12.11.6 新規作成 by 神田
'************************************************************************
Dim xName1
	xName1 = xJyokenName1
	If xName1 = "Hｷｰﾜｰﾄﾞ" Or xName1 = "Mｷｰﾜｰﾄﾞ" Then
		xName1 = Replace(xName1,"H","")
		xName1 = Replace(xName1,"M","")
	End If
%>
<tr>
	<td class="joken_header">
		<%
		Response.Write(xName1)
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

