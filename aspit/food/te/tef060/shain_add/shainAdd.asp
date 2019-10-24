<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Charset = "Shift_JIS"%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../common/javascript.asp"-->
<!--#INCLUDE FILE="../const.asp"-->
<!--#INCLUDE FILE="../error.asp"-->
<!--#INCLUDE FILE="shainAdd_js.asp"-->
<%
'************************************************************************
'*	ファイル名　: shainAdd.asp
'*  機能概要　　: 社員追加・入替画面
'*  備考　　　　:
'*  更新履歴　　: Rev 11.12.13 新規作成 by 神田
'*  　　　　    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　  : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
'引継項目
Dim aplngSelKigyoCd		'選択企業CD
Dim aplngShainCode		'選択社員CD
'情報取得項目
Dim apstrKanriKubunData()
Dim aplngKanriKubunCnt	'管理区分ﾃﾞｰﾀ総数


	'エラーCD初期化
	aplngErrorCd = 0

	'メイン
	Call asMain()

	'DB接続解除
	Call cfCloseDatabase()

	'画面作成HTML
	Call asMakeHtml_ShainAdd()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: 社員追加・入替画面メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************

	'セッションチェック
	If Not cfSessionCheck_t Then Exit Sub

	'DB接続
	If Not(cfConnectDatabase()) Then
		aplngErrorCd = 99
		Exit Sub
	End If

	'引継項目を取得
	aplngSelKigyoCd = Request("selKigyo")
	aplngShainCode  = Request("hidShainCode")	'選択社員CD

	'管理区分ﾏｽﾀ情報を取得
	If Not afGet_KanriKubunM() Then
		Exit Sub
	End If

End Sub
%>

<%
Function afGet_KanriKubunM()
'************************************************************************
'*  関数名　　: Function afGet_KanriKubunM()
'*  機能概要　: 検索条件の管理区分データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
Dim xSql

	afGet_KanriKubunM = False

	xSql = ""
	xSql = xSql & " SELECT 管理区分CD,管理区分名称 "
	xSql = xSql & "   FROM M_管理区分 "
	xSql = xSql & "  WHERE 企業CD = " & aplngSelKigyoCd
	xSql = xSql & "  ORDER BY 管理区分CD "
	Select Case cfMkArraySearchData(xSql,aplngKanriKubunCnt,apstrKanriKubunData,False)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afGet_KanriKubunM(shainAdd.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			aplngErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無しの場合も、処理を続行
	End Select

	afGet_KanriKubunM = True

End Function
%>

<%
Sub asMakeHtml_ShainAdd()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_ShainAdd()
'*  機能概要　: 社員追加・入替画面の作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xIdx
Dim xTitle

	If CStr(aplngShainCode) = "0" Then
		xTitle = "従業員追加"
	Else
	    If CLng(Request("hidKensaku")) = 2 Then
    		xTitle = "従業員代替"
    	Else
    		xTitle = "従業員入替"
    	End If
	End If
%>
<div class="common_search_div_title">
	<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
	<div style="float: left;"><%= xTitle %></div>
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubShainClose" alt="閉じる" class="PopupCloser img_right img_button" />
	<div style="clear:both;"></div>
</div>

<%	'ｴﾗｰ時
	If aplngErrorCd <> 0 Then
		Call asMakeHtml_Error(aplngErrorCd)
	Else
		Call asMakeHtml_ShainAddMeisai()
		
		'JavaScript作成
		Call asJavaScript_ShainAdd()
	End If%>

<%
End Sub
%>

<%
Sub asMakeHtml_ShainAddMeisai()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_ShainAddMeisai()
'*  機能概要　: 社員追加・入替画面の作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xIdx
If CStr(aplngShainCode) <> "0" and CLng(Request("hidKensaku")) = 2 Then     '複写時の従業員代替の場合のみ%>
    <div>
    <span style=" float:left;  text-align:left;color:Red;">
        代替処理では、代替元の従業員の表示データ（自店舗情報：赤）と複写元データが<br />
        代替えとして選択の従業員へ移行されます。<br />
        ※代替元の表示データと複写元データは『公休』となります。
    </span>
    </div>
<%End If %>
<div id="divShainAdd_Main">
<form name="frmShainAdd">
	<table class="tbl_border" width="100%">
		<tr>
			<td class="cell_header" colspan="2">
				<div id="divSubKensakuTitle" style="float:left;">検　索　条　件</div>
				<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" id="imgSubReturn"
				 class="img_button img_right img_nodisp">
			</td>
		</tr>
		<tr class="tr_hidden">
			<td class="cell_header" width="70px">表示件数</td>
			<td class="cell_field">
				<select id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
				</select>件
			</td>
		</tr>
		<tr class="tr_hidden">
			<td class="cell_header">年齢</td>
			<td class="cell_field">
				<input type="radio" name="rdoSubBirthDay" id="rdoSubBirthDay_1" value="1">
					<label for="rdoSubBirthDay_1">18歳未満</label>
				<input type="radio" name="rdoSubBirthDay" id="rdoSubBirthDay_2" value="2">
					<label for="rdoSubBirthDay_2">18歳以上</label>
				<input type="radio" name="rdoSubBirthDay" id="rdoSubBirthDay_3" value="3" checked>
					<label for="rdoSubBirthDay_3">全員(不明含む)</label>
			</td>
		</tr>
		<tr class="tr_hidden">
			<td class="cell_header">従業員CD</td>
			<td class="cell_field">
				<input type=text name="txtSubSyainCdFrom" class="txtShainCodeClass txt_right" maxlength=8 onblur="asToHankaku(txtSubSyainCdFrom);" onfocus="this.focus();">
				～
				<input type=text name="txtSubSyainCdTo" class="txtShainCodeClass txt_right" maxlength=8 onblur="asToHankaku(txtSubSyainCdTo);" onfocus="this.focus();">
				<input type="radio" name="rdoSubSyainCdSpanFlg" id="rdoSubSyainCdSpanFlg_1" value="1" onclick="asChangeSyainTextDisabled();" checked>
					<label for="rdoSubSyainCdSpanFlg_1">値設定</label>
				<input type="radio" name="rdoSubSyainCdSpanFlg" id="rdoSubSyainCdSpanFlg_2" value="2" onclick="asChangeSyainTextDisabled();">
					<label for="rdoSubSyainCdSpanFlg_2">範囲指定</label>
			</td>
		</tr>
		<tr class="tr_hidden">
			<td class="cell_header">氏名</td>
			<td class="cell_field">
				<input type=text name="txtSubSyainName" style="" class="txtShainNameClass" maxlength="20">
				&nbsp;
				<input type="radio" name="rdoSubSyainSearch" id="rdoSubSyainSearch_0" value="0" checked>
					<label for="rdoSubSyainSearch_0">部分一致</label>
				<input type="radio" name="rdoSubSyainSearch" id="rdoSubSyainSearch_1" value="1">
					<label for="rdoSubSyainSearch_1">完全一致</label>
				<input type="radio" name="rdoSubSyainSearch" id="rdoSubSyainSearch_2" value="2">
					<label for="rdoSubSyainSearch_2">前方一致</label>
				<input type="radio" name="rdoSubSyainSearch" id="rdoSubSyainSearch_3" value="3">
					<label for="rdoSubSyainSearch_3">後方一致</label>
			</td>
		</tr>
		<tr class="tr_hidden">
			<td class="cell_header" rowspan="3">管理区分</td>
			<td class="cell_field">
				<select name="selSubKanriKubun_1" class="sel_100per">
					<%Call csMakeList(apstrKanriKubunData,0,1,"NOSELECT",True,aplngKanriKubunCnt)%>
				</select>
			</td>
		</tr>
		<tr class="tr_hidden">
			<td class="cell_field">
				<select name="selSubKanriKubun_2" class="sel_100per">
					<%Call csMakeList(apstrKanriKubunData,0,1,"NOSELECT",True,aplngKanriKubunCnt)%>
				</select>
			</td>
		</tr>
		<tr class="tr_hidden">
			<td class="cell_field">
				<select name="selSubKanriKubun_3" class="sel_100per">
					<%Call csMakeList(apstrKanriKubunData,0,1,"NOSELECT",True,aplngKanriKubunCnt)%>
				</select>
			</td>
		</tr>
		<tr class="tr_hidden">
			<td class="cell_header">表示対象</td>
			<td class="cell_field">
				<input type="radio" name="rdoSubSyainTaisyou" id="rdoSubSyainTaisyou_1" value="1" checked>
					<label for="rdoSubSyainTaisyou_1">所属のみ</label>
				<input type="radio" name="rdoSubSyainTaisyou" id="rdoSubSyainTaisyou_2" value="2">
					<label for="rdoSubSyainTaisyou_2">応援のみ</label>
				<input type="radio" name="rdoSubSyainTaisyou" id="rdoSubSyainTaisyou_3" value="3">
					<label for="rdoSubSyainTaisyou_3">全員</label>
			</td>
		</tr>
	</table>
<%	'Wait画像
	Call asMakeHtml_WaitSecond()%>

</form>
	<%'hidden項目%>
	<input type="hidden" id="hidSearchFlg"          value="0" />
	<input type="hidden" id="hidHyoujiKensuList"    value="" />
	<input type="hidden" id="hidSubBirthDay"        value="" />
	<input type="hidden" id="hidSubSyainCdFrom"     value="" />
	<input type="hidden" id="hidSubSyainCdTo"       value="" />
	<input type="hidden" id="hidSubSyainCdSpanFlg"  value="" />
	<input type="hidden" id="hidSubSyainName"       value="" />
	<input type="hidden" id="hidSubSyainSearch"   value="" />
	<input type="hidden" id="hidSubKanriKubun_1"  value="" />
	<input type="hidden" id="hidSubKanriKubun_2"  value="" />
	<input type="hidden" id="hidSubKanriKubun_3"  value="" />
	<input type="hidden" id="hidSubSyainTaisyou"  value="" />
	<input type="hidden" id="hidShainCode"     value="<%= Request("hidShainCode") %>" />
	<input type="hidden" id="hidKensaku"       value="<%= Request("hidKensaku") %>" />
	<input type="hidden" id="selKigyo"         value="<%= Request("selKigyo") %>" />
	<input type="hidden" id="selTenpoCd"       value="<%= Request("selTenpoCd") %>" />
	<input type="hidden" id="selBusyo"         value="<%= Request("selBusyo") %>" />
	<input type="hidden" id="hidDate"          value="<%= Request("hidDate") %>" />
	<input type="hidden" id="hidDateCopyTo"    value="<%= Request("hidDateCopyTo") %>" />
	<input type="hidden" id="hidBaseDate"      value="<%= Request("hidBaseDate") %>" />
	<input type="hidden" id="hidSessionId"     value="<%= Request("hidSessionId") %>" />
	<input type="hidden" id="hidCreateDate"    value="<%= Request("hidCreateDate") %>" />
	<input type="hidden" id="hidSubcel"        value="<%= Request("hidcel") %>" />
	<input type="hidden" id="hidKaisiTime"     value="<%= Request("hidKaisiTime") %>" />
	<input type="hidden" id="hidPhase"         value="0" />
	<input type="hidden" id="hidRcdNumber"     value="0" />
	<input type="hidden" id="hidKensakuHoukou" value="0" />
	<input type="hidden" id="hidClickShainCd" />
</div>

<%'明細画面%>
<div id="divShainAdd_Meisai" style="width:100%;"></div>

<%'ボタン%>
<div style="width:100%;">
	<table width="100%">
	<tr>
		<td width="50%" align="center">
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubShainClear" alt="入力リセット" class="img_button">
		</td>
		<td width="50%" align="center">
			<img src="<%= G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSubShainSearch" alt="検索" class="img_button">
		</td>
	</tr>
</div>

<%
End Sub
%>
