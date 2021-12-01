<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ouen_detail_Ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../tbf010/common_vbs.asp"-->
<!--#INCLUDE FILE="../tbf010/ouen_Control.asp"-->

<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_special/busho_tbf010/Busho_Tbf010_Select.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_special/busho_tbf010/Busho_Tbf010_Select_js.asp"-->

<%
'************************************************************************
'*  ファイル名  : ouen_detail_Ajax.asp
'*  機能概要    : 応援入力：応援設定画面を表示
'*  備考        :
'*  更新履歴    : Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*              : Rev 14.11.20 HTTP500エラー対応(include見直し) by 江崎
'*              : Rev 15. 6. 8 応援交通費対応 by 田中
'*              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.08  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.7  №15_035 店舗ごとに部署作成・時間表記対応 部署セレクト連動対応 by 佐藤
'*              : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 20.3.19  No.113  店舗ログオン時応援先店舗に紐付く部署が表示されるようにする改修 by 力久
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No9 by 吉村
'************************************************************************
Dim apintFcMode			'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apintMode			'モード(0:新規作成,1:詳細表示)
Dim apintKigyoCd		'企業CD
Dim aplngShainCd		'社員CD
Dim apstrNengappi		'年月日
Dim apstrOuenTimeFrom	'開始時刻
Dim apstrOuenTimeTo		'終了時刻
Dim apintInputTenpo		'入力店舗
Dim apintTenpoIdx		'店舗INDEX
Dim apintShowShainKbn	'表示従業員(0:社員,1:PA,9:全て)
Dim apintShainKbn		'社員区分(0:社員,1:パート,2:アルバイト)
Dim apOuenDataTbl()		'応援データ
Dim apDateListCnt		'日付リストデータ数
Dim apDateListTbl()		'日付リストデータ
Dim apTenpoListCnt		'店舗リストデータ数
Dim apTenpoListTbl()	'店舗リストデータ
Dim apIsEditable		'編集可否
Dim apOuenNewDataTbl()	'応援データ(新規登録)
Dim apKintaiListTbl()   '勤怠基本リストデータ
Dim apKintaiListCnt     '勤怠基本リストデータ数
Dim apSyainListTbl()    '社員情報リスト
Dim apSyainListCnt      '社員情報リスト数
Dim apShainDataTbl()    '所属情報リスト
Dim apTatenOuenDataCnt  '他店応援データ件数
Dim apTatenOuenDataTbl()'他店応援データ
Dim apblnOnlyKigyoBusho '全ての店舗で部署管理単位が企業単位で管理の場合にTrue
Dim apIsEditable_Busho	'編集可否（部署セレクト）
    
Const P_CON_YEN         = "円"
Const P_CON_KOTUHIFUTAN = "交通費負担："

	'セッションチェック
	If Not cfValidateSessionConnection() Then
	  Response.End
	End If
	
	apintFcMode			= CLng(Right(Session("PROCID") ,1))
	'POSTされた値を取得
	apintMode			= CLng(Trim(CStr(Request("Mode"))))
	apintKigyoCd		= CLng(Trim(CStr(Request("KigyoCd"))))
	aplngShainCd		= CLng(Trim(CStr(Request("ShainCd"))))
	apstrNengappi		= Trim(CStr(Request("Nengappi")))
	apstrOuenTimeFrom	= Trim(CStr(Request("OuenTimeFrom")))
	apstrOuenTimeTo		= Trim(CStr(Request("OuenTimeTo")))
	apintInputTenpo		= CLng(Trim(CStr(Request("InputTenpo"))))
	apintTenpoIdx		= CLng(Trim(CStr(Request("TenpoIdx"))))
	apintShowShainKbn	= CLng(Trim(CStr(Request("ShowShainKbn"))))
	apintShainKbn		= CLng(Trim(CStr(Request("ShainKbn"))))
	apblnOnlyKigyoBusho	= Trim(CStr(Request("OnlyKigyoBusho")))

	'表示用データ取得
	Call asMainLogicOuenSub_Init()

	'HTMLを作成
	Call asCreateOuenSubHtml()
	
Sub asMainLogicOuenSub_Init()
'************************************************************************
'*	関数名			: Sub asMainLogicOuenSub_Init
'*	機能概要		: 応援設定画面用の処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.9.08  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xGetsudoYM
Dim xShimeDay
Dim xGatsudoFlg
Dim xBeginDay
Dim xEndDay
	
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogicOuenSub_Init(ouen_detail_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	If apintMode = 0 Then
		'月度取得
		Select Case Len(apstrNengappi)
		Case 7
			xGetsudoYM = apstrNengappi
		Case 10
			If Not(afGetGatsudoDay(apintKigyoCd, apstrNengappi, apintShowShainKbn, xShimeDay, xGatsudoFlg, xGetsudoYM, xBeginDay, xEndDay)) Then
				Call cfCloseDatabase
				Exit Sub
			End If
		Case Else
			apstrMessage = MSG_ERR001
			apstrDetail = "asMainLogicOuenSub_Init(ouen_detail_Ajax.asp):" & err.Description & "【年月日】" & apstrNengappi
			Call asErrorLogTxt(apstrDetail)
			Call cfCloseDatabase
			Exit Sub
		End Select
		'日付リストデータ取得
		If Not(afGetDateList(apintKigyoCd, apintInputTenpo, apintShowShainKbn, xGetsudoYM, apDateListCnt, apDateListTbl)) Then
			Call cfCloseDatabase
			Exit Sub
		End If
		If apDateListCnt = 0 Then
			apstrMessage = MSG_ERR036
			Call cfCloseDatabase
			Exit Sub
		End If

		If Not(Trim(CStr(Session("wk_ComType"))) = CON_TENPO And apintInputTenpo = 1) Then
			'店舗リストデータ取得
			If Not(afGetTenpoList(apintKigyoCd, apintShowShainKbn, xGetsudoYM, apTenpoListCnt, apTenpoListTbl)) Then
				Call cfCloseDatabase
				Exit Sub
			End If
		End If

		'社員情報取得
		If Not(afGetSyainList(apintKigyoCd, apSyainListCnt, apSyainListTbl)) Then
			Call cfCloseDatabase
			Exit Sub
		End If

		If apSyainListCnt = 0 Then
			apstrMessage = "応援可能な従業員が存在しません。"
			Call cfCloseDatabase
			Exit Sub
		End If

		'勤怠基本情報取得
		If Not(afGetKintaiList(apintKigyoCd, apKintaiListCnt, apKintaiListTbl)) Then
			Call cfCloseDatabase
			Exit Sub
		End If

		'応援データ初期化
		Erase apOuenDataTbl
		ReDim Preserve apOuenDataTbl(18, 0)
		apOuenDataTbl(0, 0) = Left(cfSetDateTime(), 7)
		apOuenDataTbl(1, 0) = ""
		apOuenDataTbl(2, 0) = 0
		apOuenDataTbl(3, 0) = "応援元店舗名"
		apOuenDataTbl(4, 0) = 0
		apOuenDataTbl(5, 0) = "従業員名"
		apOuenDataTbl(6, 0) = 0
		apOuenDataTbl(7, 0) = apKintaiListTbl(2, 0)
		apOuenDataTbl(8, 0) = 0
		apOuenDataTbl(9, 0) = 0
		apOuenDataTbl(10, 0) = "応援先店舗名"
		apOuenDataTbl(11, 0) = 0
		apOuenDataTbl(12, 0) = "応援先部署名"
		apOuenDataTbl(13, 0) = ""
		apOuenDataTbl(14, 0) = ""
		apOuenDataTbl(15, 0) = 0
		apOuenDataTbl(16, 0) = 0
		apOuenDataTbl(17, 0) = apSyainListTbl(1, 0)
		apOuenDataTbl(18, 0) = apKintaiListTbl(1, 0)


		If apintInputTenpo = 2 Then
			apOuenDataTbl(8, 0) = apintTenpoIdx
			apOuenDataTbl(9, 0) = Session("WK_BrcCd")
		End If
		If Trim(CStr(Session("wk_ComType"))) = CON_TENPO Then
			Dim xTenpoName
			If Not(afGetTenpoName(apintKigyoCd, Session("WK_BrcCd"), xTenpoName)) Then
				Call cfCloseDatabase
				Exit Sub
			End If
			apOuenDataTbl(2, 0) = Session("WK_BrcCd")
			apOuenDataTbl(3, 0) = xTenpoName
			apOuenDataTbl(10, 0) = xTenpoName
		End If


		'編集可
		apIsEditable = True
        apIsEditable_Busho = True
	Else
		'応援データ取得
		If Not(afGetOuenData(apintFcMode, apintKigyoCd, aplngShainCd, apstrNengappi, apstrOuenTimeFrom, apstrOuenTimeTo, apOuenDataTbl,apIsEditable_Busho)) Then
			Call cfCloseDatabase
			Exit Sub
		End If

		'応援データ件数取得(日付、従業員CDで他応援データ件数取得)
		Call afGetTatenOuenDataCnt(apintFcMode, apintKigyoCd, aplngShainCd, apstrNengappi, apTatenOuenDataCnt, apTatenOuenDataTbl)

        '所属情報取得
	    If Not(afGetShainData(apintKigyoCd, aplngShainCd, apstrNengappi, apShainDataTbl)) Then
		    Call cfCloseDatabase
		    Exit Sub
	    End If
		
		'編集可否取得
		apIsEditable = True
		'勤怠締チェック
		If apIsEditable Then
			If Not(afCheckKintaiShime(apintKigyoCd, apOuenDataTbl(2, 0), apintShainKbn, apstrNengappi, apIsEditable)) Then
				Call cfCloseDatabase
				Exit Sub
			End If
		End If
		'勤怠入力制御マスタチェック
		If apIsEditable Then
			If Not(afCheckKintaiControl(apintKigyoCd, apOuenDataTbl(2, 0), apintShainKbn, apstrNengappi, apIsEditable)) Then
				Call cfCloseDatabase
				Exit Sub
			End If
		End If
		
		'WEB修正区分チェック
		If apIsEditable Then
			If Not(afCheckModifyByTenpo(apintKigyoCd, apOuenDataTbl(2, 0), apintShainKbn, apIsEditable)) Then
				Call cfCloseDatabase
				Exit Sub
			End If
		End If
	End If
	
	Call cfCloseDatabase
	
End Sub

Sub asCreateOuenSubHtml()
'************************************************************************
'*  関数名      : Sub asCreateOuenSubHtml
'*  機能概要    : 応援設定画面HTMLの作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*              : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*              : Rev 15. 6. 8 応援交通費対応 by 田中
'*              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.08 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.14 №15_035 店舗ごとに部署作成・時間表記対応 部署連動対応 by 佐藤
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No9 by 吉村
'************************************************************************

%>

 
<div id="divOuenInput">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">応援設定</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup()"/>
		<div style="clear:both;"></div>
	</div>
<%
	If apstrMessage <> "" Then
		Call asMake_MessageHtml_Height(apstrMessage, "300px")
		Exit Sub
	End If
    If apIsEditable and apIsEditable_Busho Then
        Call csIncludeBushoSelectHeader_Param("selSubOuenSakiBusho", false)
    End If

%>

	<div class="clearfix" style="margin-top: 20px;">
	<table class="tbl_shadow " style="float: left;">
	<tbody>
		<tr>
			<td width="40px" class="cell_header">日付</td>
			<td width="100px" class="cell_field">
				<% If apIsEditable And apintMode = 0 Then %>
				<select id="selSubDate" name="selSubDate" onchange="asjLoadShainSelect();">
					<% Call csMakeTblList(apDateListTbl, apDateListCnt, 0, 1, apOuenDataTbl(0, 0)) %>
				</select>
				<% Else %>
					<% = apOuenDataTbl(0, 0) %> (<% = apOuenDataTbl(1, 0) %>)
				<% End If %>
			</td>
			<td id="idJitenTitle" width="70px" class="cell_header nodisp">自店交通費</td>
			<td id="idJitenKingaku" width="100px" class="cell_field nodisp">
                <% If apIsEditable Then%>
				<input type ="text" id="txtJitenKotuhi" name="txtJitenKotuhi" class="txtNum10 txtJitenKotuhi" maxlength="5" 
						value="<%=cfFormatCommaNumber(apOuenDataTbl(15, 0), 0)%>" onfocus="asjOnfocusJitenKotuhi()" onblur="asjOnblurJitenKotuhi()">
                <%Else%>
                <label><%=cfFormatCommaNumber(apOuenDataTbl(15, 0), 0)%></label>
                <%End If%>
                <label><%=P_CON_YEN%></label>

			</td>
			<td id="idJitenNote" class="nodisp" style="vertical-align:middle; border-top:hidden; border-bottom:hidden; border-right:hidden;">　※自店交通費は、その日1日に支払われる交通費です。<br>　　 応援交通費は含みません。</td>
        	<input type="hidden" name="hidJitenKotuhiMst" id="hidJitenKotuhiMst" value="<% = apOuenDataTbl(16, 0) %>">
         	<input type="hidden" name="hidJitenKotuhiMstFlg" id="hidJitenKotuhiMstFlg" value="0">
		</tr>
	</tbody>
	</table>
	</div>
	<div class="clearfix">
	<table class="tbl_shadow tbl_border" style="float: left;" width="100%">
	<tbody>
		<tr>
			<td width="318px" class="cell_header">応援元店舗名</td>
			<td class="cell_header">従業員名</td>
			<td width="330px" class="cell_header" colspan="2">応援交通費</td>
		</tr>
		<tr>
			<td width="318px" class="cell_field">
				<% If apIsEditable And apintMode = 0 And Not(Trim(CStr(Session("wk_ComType"))) = CON_TENPO And apintInputTenpo = 1) Then %>
				<!-- 応援元店舗-->
                <select id="selSubOuenMotoTenpo" name="selSubOuenMotoTenpo" onchange="asjLoadShainSelect();asjLoadKintaiKihon();" class="sel_100per">
					<% Call csMakeTblList(apTenpoListTbl, apTenpoListCnt, 0, 1, apOuenDataTbl(2, 0)) %>
				</select>
				<% Else %>
					<input type="hidden" id="selSubOuenMotoTenpo" name="selSubOuenMotoTenpo" value="<% = apOuenDataTbl(2, 0) %>" />
					<% = apOuenDataTbl(3, 0) %>
				<% End If %>
			</td>
			<td class="cell_field">
				<% If apIsEditable And apintMode = 0 Then %>
                <!-- 従業員名 -->
				<select id="selSubShain" name="selSubShain" onchange="asjLoadOuenSakiTenpo();" style="width: 100%">
					<option value=0></option>
				</select>
				<input type="hidden" id="hidInitSubShain" value="<% = apOuenDataTbl(4, 0) %>" />
				<% Else %>
					<% = apOuenDataTbl(5, 0) %>
				<% End If %>
			</td>
			<td class="cell_field" colspan="2">
				<% If apIsEditable Then %>
				<input type="text" id="txtSubTravelCost" name="txtSubTravelCost" maxlength="5" class="txtNum9"
				 value="<% = cfFormatCommaNumber(apOuenDataTbl(6, 0), 0) %>" onfocus="asjOnfocusSubTravelCost()" onblur="asjOnblurSubTravelCost()" />
                <label><%=P_CON_YEN%>　<%=P_CON_KOTUHIFUTAN%></label>
				<label for="rdoSubTravelCostKbn_0">
					<input type="radio" id="rdoSubTravelCostKbn_0" name="rdoSubTravelCostKbn" value="0" disabled
					 <% = cfCompareToChecked(apOuenDataTbl(7, 0), 0) %> />応援元
				</label>
				<label for="rdoSubTravelCostKbn_1">
					<input type="radio" id="rdoSubTravelCostKbn_1" name="rdoSubTravelCostKbn" value="1" disabled
					 <% = cfCompareToChecked(apOuenDataTbl(7, 0), 1) %> />応援先
				</label>
				<input type="hidden" id="hidSubTravelCostKbn" name="rdoSubTravelCostKbn" value="0" disabled />
				<% Else %>
					<% = FormatNumber(apOuenDataTbl(6, 0), 0, -1, 0, -1) %>
					<%
					If CLng(apOuenDataTbl(7, 0)) = 0 Then
						Response.Write "（応援元）"
					Else
						Response.Write "（応援先）"
					End If
					%>
				<% End If %>
			</td>
		</tr>
		<tr>
			<td width="318px" class="cell_header">応援先店舗名</td>
			<td class="cell_header">応援先部署名</td>
			<td width="165px" class="cell_header">開始時刻</td>
			<td width="165px" class="cell_header">終了時刻</td>
		</tr>
		<tr>
			<td width="318px" class="cell_field">
				<% If apIsEditable And apintMode = 0 And Not(Trim(CStr(Session("wk_ComType"))) = CON_TENPO And apintInputTenpo = 2) Then %>
				    <!-- 応援先店舗-->
                    <select id="selSubOuenSakiTenpoCd" name="selSubOuenSakiTenpoCd" class="sel_100per" 
                        onchange="asjLoadOuenSakiTenpoIndex(); asjOnChangeTenpo();asjLoadOuenKotuhi();">
                        <option value=0></option>
				    </select>
                <% Else %>
                	<select id="selSubOuenSakiTenpoCd" name="selSubOuenSakiTenpoCd" style="display:none">
                        <option value="<% = apOuenDataTbl(8, 0) %>"><% = apOuenDataTbl(10, 0) %></option>
				    </select>

					<% = apOuenDataTbl(10, 0) %>
				<% End If %>
			</td>
			<td class="cell_field">
				<% If apIsEditable and apIsEditable_Busho Then %>
                    <!-- 部署-->
		            <select id="selSubOuenSakiBusho" name="selSubOuenSakiBusho" class="sel_100per" ></select>
		            </select>
                    <input type="hidden" id="selSubOuenSakiBusho_InitValue"     value="<% = apOuenDataTbl(11, 0) %>">
		            <input type="hidden" id="selSubOuenSakiBusho_FlagNoSelect"  value="0">
		            <input type="hidden" id="selSubOuenSakiBusho_ValueType"     value="1">
		            <input type="hidden" id="selSubOuenSakiBusho_IdKigyoSelect" value="idKigyoSelector">
                    <input type="hidden" aspitignore="true" id="selSubOuenSakiBusho_IdTenpoSelect"  value="selSubOuenSakiTenpoCd">
                    <input type="hidden" id="selSubOuenSakiBusho_FlagManageBusho" name="selSubOuenSakiBusho_FlagManageBusho">
                    <input type="hidden" aspitignore="true" id="selSubOuenSakiBusho_ShiborikomiKbn" value="1">

				<% Else %>
					<% = apOuenDataTbl(12, 0) %>
                    <input type="hidden" id="selSubOuenSakiBusho" name="selSubOuenSakiBusho" value="<% = apOuenDataTbl(11, 0) %>" />
				<% End If %>
			</td>
			<td width="165px" class="cell_field">
				<% If apIsEditable Then %>
				<input type="text" id="txtSubOuenTimeF" name="txtSubOuenTimeF" maxlength="5" class="txt_100per" value="<% = apOuenDataTbl(13, 0) %>"
				 onblur="asjRoundTimeF('txtSubOuenTimeF', 0)" />
				<% Else %>
					<% = apOuenDataTbl(13, 0) %>
				<% End If %>
			</td>
			<td width="165px" class="cell_field">
				<% If apIsEditable Then %>
				<input type="text" id="txtSubOuenTimeT" name="txtSubOuenTimeT" maxlength="5" class="txt_100per" value="<% = apOuenDataTbl(14, 0) %>"
				 onblur="asjRoundTimeT('txtSubOuenTimeT', 1)" />
				<% Else %>
					<% = apOuenDataTbl(14, 0) %>
				<% End If %>
			</td>
		</tr>
	</tbody>
	</table>
	<% If apIsEditable Then %>
	<%'保存ボタン%>
	<img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" alt="保存" class="img_button" style="float: right;" onclick="asjSave();" />
	<% If apintMode = 1 Then %>
	<%'削除ボタン%>
	<img src="<% = G_CON_IMG_BTN_SUB_DELETE %>" alt="削除" class="img_button" style="float: right;" onclick="asjDelete();" />
	<% End If %>
	<% End If %>
	</div>
	<input type="hidden" name="hidShoriMode">
	<input type="hidden" name="hidMode" id="hidMode" value="<% = apintMode %>">
	<input type="hidden" name="hidKigyoCd" id="hidKigyoCd" value="<% = apintKigyoCd %>">
	<input type="hidden" name="hidShainCd" id="hidShainCd" value="<% = aplngShainCd %>">
	<input type="hidden" name="hidShowShainKbn" id="hidShowShainKbn" value="<% = apintShowShainKbn %>">
	<input type="hidden" name="hidShainKbn" id="hidShainKbn" value="<% = apintShainKbn %>">
	<input type="hidden" name="hidNengappi" id="hidNengappi" value="<% = apstrNengappi %>">
	<input type="hidden" name="hidOuenTimeFrom" id="hidOuenTimeFrom" value="<% = apstrOuenTimeFrom %>">
	<input type="hidden" name="hidOuenTimeTo" id="hidOuenTimeTo" value="<% = apstrOuenTimeTo %>">
	<input type="hidden" name="hidKotuhiKasanKubun" id="hidKotuhiKasanKubun" value="<% = apOuenDataTbl(18, 0) %>">
	<input type="hidden" name="hidMotoTenpoCdPast" id="hidMotoTenpoCdPast" value="0">
	<input type="hidden" name="hidShainCdPast" id="hidShainCdPast" value="0">
	<input type="hidden" name="hidSubDatePast" id="hidSubDatePast" value="">
    <%If apintMode = 0 Then %>
	<input type="hidden" name="hidSyainTenpoCd" id="hidSyainTenpoCd" value="0">
	<input type="hidden" name="hidSyainBushoCd" id="hidSyainBushoCd" value="0">
    <%Else%>
	<input type="hidden" name="hidSyainTenpoCd" id="hidSyainTenpoCd" value="<%=apShainDataTbl(1, 0) %>">
	<input type="hidden" name="hidSyainBushoCd" id="hidSyainBushoCd" value="<%=apShainDataTbl(2, 0) %>">
	<input type="hidden" name="hidTatenOuenDataCnt" id="hidTatenOuenDataCnt" value="<%=apTatenOuenDataCnt %>">
	<input type="hidden" name="hidKotuhiKubun" id="hidKotuhiKubun" value="<%=apOuenDataTbl(17, 0) %>">
    <%End If%>
	<input type="hidden" name="selDispMaxCnt" id="hidSubselDispMaxCnt">
	<input type="hidden" name="chkOnlyError" id="hidSubchkOnlyError">
	<input type="hidden" name="rdoSearchJyoken" id="hidSubrdoSearchJyoken">
	<input type="hidden" name="selYear" id="hidSubselYear">
	<input type="hidden" name="selMonth" id="hidSubselMonth">
	<input type="hidden" name="selDay" id="hidSubselDay">
	<input type="hidden" name="selKigyo" id="hidSubselKigyo">
	<input type="hidden" name="rdoInputTenpo" id="hidSubrdoInputTenpo">
	<input type="hidden" name="selTenpo" id="hidSubselTenpo">
	<input type="hidden" name="rdoShowShainKbn" id="hidSubrdoShowShainKbn">
	<input type="hidden" name="txtJyugyoin" id="hidSubtxtJyugyoin">
	<input type="hidden" name="rdoSortOrder" id="hidSubrdoSortOrder">
	<input type="hidden" name="rdoInputOuenErr" id="hidSubrdoInputOuenErr">

</div>
<div id="idSubKintaiKihon">
	<input type="hidden" id="hidRoundTimeF" value="1">
	<input type="hidden" id="hidRoundTimeT" value="1">
</div>
<div id="idOuenKotuhi">
</div>
<% If apIsEditable and (apTenpoListCnt > 0) Then %>
<!-- 応援先店舗CD-->
<div id="idHidOuenSakiTenpoCd">
    <input type="hidden" id="hidOuenSakiTenpoCd" name="hidOuenSakiTenpoCd" value="<% = apTenpoListTbl(0, 0) %>" />
</div>
<%Else%>
    <input type="hidden" id="hidOuenSakiTenpoCd" name="hidOuenSakiTenpoCd" value="<% = apOuenDataTbl(9, 0) %>" />
<%End If%>
<%
	If apIsEditable Then
%>
<script type="text/javascript" language="JavaScript">
<!--
	<% If apintMode = 0 Then %>
	//従業員：内容読込
	asjLoadShainSelect();
	<% End If %>

	//勤怠基本情報:内容読込
	asjLoadKintaiKihon();
	<% If apintMode = 0 Then %>
	$("#hidSubselDispMaxCnt").val($("#selDispMaxCnt").val());
	$("#hidSubchkOnlyError").val($("#chkOnlyError").checked() ? "1" : "0");
	$("#hidSubrdoSearchJyoken").val($("input[name=rdoSearchJyoken]:checked").val());
	$("#hidSubselYear").val($("#selYear").val());
	$("#hidSubselMonth").val($("#selMonth").val());
	$("#hidSubselDay").val($("#selDay").val());
	$("#hidSubselKigyo").val($("#selKigyo").val());
	$("#hidSubrdoInputTenpo").val($("input[name=rdoInputTenpo]:checked").val());
	$("#hidSubselTenpo").val($("#selTenpo").val());
	$("#hidSubrdoShowShainKbn").val($("input[name=rdoShowShainKbn]:checked").val());
	$("#hidSubtxtJyugyoin").val($("#txtJyugyoin").val());
	$("#hidSubrdoSortOrder").val($("input[name=rdoSortOrder]:checked").val());
	$("#hidSubrdoInputOuenErr").val($("input[name=rdoInputOuenErr]:checked").val());
	<% Else %>
	$("#hidSubselDispMaxCnt").val(frmMeisai.hidDispMaxCnt.value);
	$("#hidSubchkOnlyError").val(frmMeisai.chkOnlyError.value);
	$("#hidSubrdoSearchJyoken").val(frmMeisai.rdoSearchJyoken.value);
	$("#hidSubselYear").val(frmMeisai.selYear.value);
	$("#hidSubselMonth").val(frmMeisai.selMonth.value);
	$("#hidSubselDay").val(frmMeisai.selDay.value);
	$("#hidSubselKigyo").val(frmMeisai.selKigyo.value);
	$("#hidSubrdoInputTenpo").val(frmMeisai.rdoInputTenpo.value);
	$("#hidSubselTenpo").val(frmMeisai.selTenpo.value);
	$("#hidSubrdoShowShainKbn").val(frmMeisai.rdoShowShainKbn.value);
	$("#hidSubtxtJyugyoin").val(frmMeisai.txtJyugyoin.value);
	$("#hidSubrdoSortOrder").val(frmMeisai.rdoSortOrder.value);
	$("#hidSubrdoInputOuenErr").val(frmMeisai.rdoInputOuenErr.value);
	$("#selSubOuenSakiTenpoCd").trigger("change");
	<% End If %>
    <% If CLng(apOuenDataTbl(17, 0)) = 1 Or CLng(apOuenDataTbl(17, 0)) = 2 Then %>
	document.getElementById("idJitenTitle").removeClass("nodisp");
	document.getElementById("idJitenKingaku").removeClass("nodisp");
	document.getElementById("idJitenNote").removeClass("nodisp");
	<% End If %>



//-->
</script>
<%
	End If
End Sub
%>
