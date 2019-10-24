<%
'************************************************************************
'*	ファイル名		: meisai_html.asp
'*	版数			: 001
'*	機能概要		: 明細画面関連の表示処理
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'*	更新履歴		: 2011/09/15 Rev 11.9.15 入力項目に賞味期限ｾｯﾄﾌﾗｸﾞを追加 by 酒匂
'************************************************************************
%>

<%
Sub asMake_Header_Meisai()
'************************************************************************
'*	関数名			: Sub asMake_Header_Meisai
'*	版数			: 001
'*	機能概要		: HTMLヘッダの中身作成（明細画面用）
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = P_CON_HEADER_TITLE %></title>
<%'スタイルシート%>
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<style type="text/css">
td.list_Header {
	color:white;
	background-color:<% = MASTER_TABLE_TITLE %>;
}
</style>
<%'JavaScript%>
<%	If agstrShowMessage = "" Then %>
<script src="../../common/javascript/calender.js"></script>
<script src="../../common/javascript/jquery.js"></script>
<%	End if %>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

	var _fraCommand;
	if (parent.fraCommand != undefined) {
		_fraCommand = parent.fraCommand;
	} else {
		_fraCommand = parent;
	}

//Onload処理
<%	Call as_asjOnloadMeisai %>

<%	If agstrShowMessage = "" Then %>
//入力リセット処理
<%	Call as_asjResetMeisai %>

//編集フラグ設定処理
<%	Call as_asjSetUpdateWork %>

//在庫管理単位変更処理
<%	Call as_asjChangeZaikoKanriTani %>

//曜日設定処理（在庫期間From）
<%	Call as_asjSetWeekdayNameZakikoKikanFrom %>

//曜日設定処理（在庫期間To）
<%	Call as_asjSetWeekdayNameZakikoKikanTo %>

//カレンダー用変数
var currentRow;

//カレンダーボタン押下処理（在庫期間From）
<%	Call as_asjSetCalenderZakikoKikanFrom %>

//カレンダーボタン押下処理（在庫期間To）
<%	Call as_asjSetCalenderZakikoKikanTo %>

//ページ遷移処理（前のデータ）
<%	Call as_asjMovePrevPage %>

//ページ遷移処理（次のデータ）
<%	Call as_asjMoveNextPage %>

//ページ遷移処理（指定ページ）
<%	Call as_asjMovePage %>

//入力チェック処理
<%	Call as_asjCheckInput %>

//数値チェック処理
<%	Call csFuncIsNumeric2 %>

//日付の妥当チェック
<%	Call csFuncChkDate %>

//日付比較
<%	Call csFuncDatecompare %>
<%	End if %>
//-->
</script>
<%
End Sub
%>

<%
Sub asMake_Html_Meisai()
'************************************************************************
'*	関数名			: Sub asMake_Html_Meisai
'*	版数			: 001
'*	機能概要		: 明細画面のHTML作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'*	更新履歴		: 2011/09/15 Rev 11.9.15 入力項目に賞味期限ｾｯﾄﾌﾗｸﾞを追加 by 酒匂
'************************************************************************
Dim xblnKanritaisho				'管理対象
Dim xstrSyokuzaiCd				'食材コード
Dim xstrSyokuzaiNm				'食材名
Dim xstrKigyoCd					'企業CD
Dim xstrKigyoNm					'企業名称
Dim xstrKikaku					'規格
Dim xstrKeikokuSu				'警告数
Dim xstrHacchuTani				'発注単位
Dim xstrTankaTani				'単価単位
Dim xstrZaikoKanriTani			'在庫管理単位
Dim xstrSyomikigenNissu			'賞味期限(日)
Dim xstrSyukkaKanouNissu		'出荷可能期限(日)
Dim xstrZakikoKikanFrom			'在庫管理期間(From)
Dim xstrZakikoKikanFromYear		'在庫管理期間(From・年)
Dim xstrZakikoKikanFromMonth	'在庫管理期間(From・月)
Dim xstrZakikoKikanFromDay		'在庫管理期間(From・日)
Dim xstrZakikoKikanTo			'在庫管理期間(To)
Dim xstrZakikoKikanToYear		'在庫管理期間(To・年)
Dim xstrZakikoKikanToMonth		'在庫管理期間(To・月)
Dim xstrZakikoKikanToDay		'在庫管理期間(To・日)
Dim xstrZaikoKanriKbn1			'在庫管理区分1
Dim xstrZaikoKanriKbn2			'在庫管理区分2
Dim xstrTokubaiKbn				'特売区分
''add-str Rev 11.9.15
Dim xblnSyomikigenFlag			'賞味期限ｾｯﾄﾌﾗｸﾞ
''add-end Rev 11.9.15

Dim xControlTaniNm	'管理単位名称
Dim xPage			'現在ページ
Dim xPageMax		'総ページ数
Dim xVisibleBtnPrev	'前のデータボタン表示スタイル
Dim xVisibleBtnNext	'次のデータボタン表示スタイル
Dim xRow			'行インデックス
Dim xIdx			'インデックス

	If agstrShowMessage <> "" Then
		'明細画面に代わってメッセージ画面表示
		Call asMake_Html_Message(agstrShowMessage, "", False)
		Exit Sub
	End If
	
	' 現在ページ
	xPage = agintRcdNumber/CInt(agintHyojiKensu)+1
	' 総ページ数
	xPageMax = (apintMeisaiListCnt + CInt(agintHyojiKensu) - 1) \ CInt(agintHyojiKensu)
	If apintMeisaiResultFlg = BUTTON_NEXT Or apintMeisaiResultFlg = BUTTON_NONE Then
		xVisibleBtnPrev = "hidden"
	Else
		xVisibleBtnPrev = "visible"
	End If
	If apintMeisaiResultFlg = BUTTON_BACK Or apintMeisaiResultFlg = BUTTON_NONE Then
		xVisibleBtnNext = "hidden"
	Else
		xVisibleBtnNext = "visible"
	End If
	If agintControlTani = 1 Then
		xControlTaniNm = "管理単位：企業単位"
	Else
		xControlTaniNm = "管理単位：食材単位"
	End If

%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px;left:400px; background-color:white;">
</div>
<form name="frmMeisai" action="meisai.asp" method="post" target="_self" onsubmit="return false">
	<table width="890px" align="center" border="0" cellspacing="0" cellpadding="0" style="margin: 0px auto;">
	<tr>
		<td width="24%"><span style="color:red;font-weight:bold"><% = xControlTaniNm %></span></td>
		<td width="52%" align="center">
			<table width="100%" border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="20%" align="right">
					<input type="button" value="前のデータ" name="btnPrev"
					 onclick="asjMovePrevPage();" style="width: 75px; visibility:<% = xVisibleBtnPrev %>">
				</td>
				<td width="60%" align="center">
					<table width="100%" border="1" cellspacing="0" cellpadding="1"
					 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
					 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
					 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
					<tr>
						<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
							<font color="white">
								件数：<strong><% =apintMeisaiListCnt %></strong>件（
								<select size="1" name="selpage" onchange="asjMovePage(this.value);" style="width: 45px">
									<%	For xIdx = 1 To xPageMax %>
									<option value="<% = xIdx %>" <% If xIdx = xPage Then Response.Write "selected" %>><% = xIdx %></option>
									<%	Next %>
								</select>
								 / <% = xPageMax %>ページ）
							</font>
						</td>
					</tr>
					</table>
				</td>
				<td width="20%" align="left">
					<input type="button" value="次のデータ" name="btnNext"
					 onclick="asjMoveNextPage();" style="width: 75px; visibility:<% = xVisibleBtnNext %>">
				</td>
			</tr>
			</table>
		</td>
		<td width="24%" align="left">
			<table cellspacing="0" cellpadding="1">
			<tr>
				<td>
					<input type="button" value="入力リセット" name="btnReset" style="width: 75px"
					 onclick="asjResetMeisai();">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<table border="1" cellspacing="1" cellpadding="2" align="center"
	 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"
	 style="empty-sells: show;">
	<colgroup>
		<col width="58px" style="color:black; background-color:<% = MASTER_TABLE_FIELD %>" />
		<col width="90px" style="color:black; background-color:<% = MASTER_TABLE_FIELD %>" />
		<col style="color:black; background-color:<% = MASTER_TABLE_FIELD %>" />
		<%	If Not(afIsKigyoLogin()) Then %>
		<col style="color:black; background-color:<% = MASTER_TABLE_FIELD %>" />
		<%	End If %>
		<col style="color:black; background-color:<% = MASTER_TABLE_FIELD %>" />
		<col width="128px" style="color:black; background-color:<% = MASTER_TABLE_FIELD %>;text-align:center;" />
		<col width="85px" style="color:black; background-color:<% = MASTER_TABLE_FIELD %>;text-align:center;" />
		<col width="80px" style="color:black; background-color:<% = MASTER_TABLE_FIELD %>;text-align:right;" />
<%''add-str Rev 11.9.15%>		
		<col width="58px" style="color:black; background-color:<% = MASTER_TABLE_FIELD %>" />
<%''add-end Rev 11.9.15%>		
		<col width="105px" style="color:black; background-color:<% = MASTER_TABLE_FIELD %>;text-align:right;" />
		<col width="388px" style="color:black; background-color:<% = MASTER_TABLE_FIELD %>;text-align:center;" />
		<%	If Not(afIsKigyoLogin()) Then %>
		<col width="98px" style="color:black; background-color:<% = MASTER_TABLE_FIELD %>;text-align:center;" />
		<col width="87px" style="color:black; background-color:<% = MASTER_TABLE_FIELD %>;text-align:center;" />
		<%	End If %>
	</colgroup>
	<tr height="35px">
		<td class="list_Header" style="text-align:center;" nowrap>
			管理対象
		</td>
		<td class="list_Header" style="text-align:center;" nowrap>
			食材コード
		</td>
		<td class="list_Header" style="text-align:center;" nowrap>
			食材名
		</td>
		<%	If Not(afIsKigyoLogin()) Then %>
		<td class="list_Header" style="text-align:center;" nowrap>
			企業名
		</td>
		<%	End If %>
		<td class="list_Header" style="text-align:center;" nowrap>
			規格
		</td>
		<td class="list_Header" style="text-align:center;" nowrap>
			警告数(単位)
		</td>
		<td class="list_Header" style="text-align:center;" nowrap>
			在庫管理単位
		</td>
		<td class="list_Header" style="text-align:center;" nowrap>
			賞味期限(日)
		</td>
<%''add-str Rev 11.9.15%>
		<td class="list_Header" style="text-align:center;" nowrap>
			賞味期限<br>自動ｾｯﾄ
		</td>		
<%''add-end Rev 11.9.15%>		
		<td class="list_Header" style="text-align:center;" nowrap>
			出荷可能期限(日)
		</td>
		<td class="list_Header" style="text-align:center;" nowrap>
			在庫管理期間
		</td>
		<%	If Not(afIsKigyoLogin()) Then %>
		<td class="list_Header" style="text-align:center;" nowrap>
			在庫管理区分2
		</td>
		<td class="list_Header" style="text-align:center;" nowrap>
			特売区分
		</td>
		<%	End If %>
	</tr>
<%
	For xRow = LBound(apstrMeisaiListTbl, 2) To UBound(apstrMeisaiListTbl, 2)
		xblnKanritaisho = (apstrMeisaiListTbl(P_CON_MEISAI_COL_KANRI_TAISHO_KBN, xRow) = "1")
		If afIsKigyoLogin() Then
			xstrSyokuzaiCd = apstrMeisaiListTbl(P_CON_MEISAI_COL_KI_SYOKUZAI_CD, xRow)
			xstrSyokuzaiNm = apstrMeisaiListTbl(P_CON_MEISAI_COL_KI_SYOKUZAI_NM, xRow)
		Else
			xstrSyokuzaiCd = apstrMeisaiListTbl(P_CON_MEISAI_COL_GYO_SYOKUZAI_CD, xRow)
			xstrSyokuzaiNm = apstrMeisaiListTbl(P_CON_MEISAI_COL_GYO_SYOKUZAI_NM, xRow)
		End If
		xstrKigyoCd = CLng(apstrMeisaiListTbl(P_CON_MEISAI_COL_KIGYO_CD, xRow))
		xstrKigyoNm = apstrMeisaiListTbl(P_CON_MEISAI_COL_KIGYO_NM, xRow)
		xstrKikaku = apstrMeisaiListTbl(P_CON_MEISAI_COL_KIKAKU, xRow)
		xstrKeikokuSu = apstrMeisaiListTbl(P_CON_MEISAI_COL_KEIKOKU_SU, xRow)
		If IsNULL(xstrKeikokuSu) Then
			xstrKeikokuSu = "0"
		End If
		xstrHacchuTani = apstrMeisaiListTbl(P_CON_MEISAI_COL_HACCHU_TANI, xRow)
		xstrTankaTani = apstrMeisaiListTbl(P_CON_MEISAI_COL_TANKA_TANI, xRow)
		xstrZaikoKanriTani = CInt(apstrMeisaiListTbl(P_CON_MEISAI_COL_ZAI_KANRI_TANI, xRow))
		xstrSyomikigenNissu = apstrMeisaiListTbl(P_CON_MEISAI_COL_SYOMI_KIKAN, xRow)
		If IsNULL(xstrSyomikigenNissu) Then
			xstrSyomikigenNissu = "0"
		End If
		xstrSyukkaKanouNissu = apstrMeisaiListTbl(P_CON_MEISAI_COL_SYUKKA_KIGEN, xRow)
		If IsNULL(xstrSyukkaKanouNissu) Then
			xstrSyukkaKanouNissu = "0"
		End If
		xstrZakikoKikanFrom = apstrMeisaiListTbl(P_CON_MEISAI_COL_ZAI_KIKAN_F, xRow)
		If IsNull(xstrZakikoKikanFrom) Or xstrZakikoKikanFrom = "0000/00/00" Then
			xstrZakikoKikanFromYear = ""
			xstrZakikoKikanFromMonth = "00"
			xstrZakikoKikanFromDay = "00"
		Else
			xstrZakikoKikanFromYear = Left(xstrZakikoKikanFrom, 4)
			xstrZakikoKikanFromMonth = Mid(xstrZakikoKikanFrom, 6, 2)
			xstrZakikoKikanFromDay = Right(xstrZakikoKikanFrom, 2)
		End If
		xstrZakikoKikanTo = apstrMeisaiListTbl(P_CON_MEISAI_COL_ZAI_KIKAN_T, xRow)
		If IsNull(xstrZakikoKikanTo) Or xstrZakikoKikanTo = "9999/99/99" Then
			xstrZakikoKikanToYear = ""
			xstrZakikoKikanToMonth = "00"
			xstrZakikoKikanToDay = "00"
		Else
			xstrZakikoKikanToYear = Left(xstrZakikoKikanTo, 4)
			xstrZakikoKikanToMonth = Mid(xstrZakikoKikanTo, 6, 2)
			xstrZakikoKikanToDay = Right(xstrZakikoKikanTo, 2)
		End If
		xstrZaikoKanriKbn1 = CInt(apstrMeisaiListTbl(P_CON_MEISAI_COL_ZAI_KANRI_KBN_1, xRow))
		xstrZaikoKanriKbn2 = CInt(apstrMeisaiListTbl(P_CON_MEISAI_COL_ZAI_KANRI_KBN_2, xRow))
		xstrTokubaiKbn = CInt(apstrMeisaiListTbl(P_CON_MEISAI_COL_TOKUBAI_KBN, xRow))
		xblnSyomikigenFlag = (apstrMeisaiListTbl(P_CON_MEISAI_COL_SYOMI_KIKAN_FLAG, xRow) = "1")
%>
	<tr height="22px">
		<td nowrap align="center">
			<%	If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI And xstrKigyoCd = 0 Then %>
			　<input type="hidden" name="chkKanriTaisho_<% = xRow %>" value="1" />
			<%	Else %>
			<input type="checkbox" id="chkKanriTaisho_<% = xRow %>" name="chkKanriTaisho_<% = xRow %>" value="1"
			 style="margin-left: auto; margin-right: auto; text-align: center;"
			 onclick="asjSetUpdateWork();" <% If xblnKanritaisho Then Response.Write "checked" %>>
			<%	End If %>
		</td>
		<td nowrap>
			<%	If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI And xstrKigyoCd <> 0 Then %>
			　
			<%	Else %>
			<label id="lblSyokuzaiCd_<% = xRow %>"><% = xstrSyokuzaiCd %>&nbsp;</label>
			<%	End If %>
		</td>
		<td nowrap>
			<%	If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI And xstrKigyoCd <> 0 Then %>
			　
			<%	Else %>
			<label id="lblSyokuzaiNm_<% = xRow %>"><% = xstrSyokuzaiNm %>&nbsp;</label>
			<%	End If %>
		</td>
		<%	If Not(afIsKigyoLogin()) Then %>
		<td nowrap>
			<label id="lblKigyoNm_<% = xRow %>"><% = xstrKigyoNm %>&nbsp;</label>
		</td>
		<%	End If %>
		<td nowrap>
			<%	If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI And xstrKigyoCd <> 0 Then %>
			　
			<%	Else %>
			<label id="lblKikaku_<% = xRow %>"><% = xstrKikaku %>&nbsp;</label>
			<%	End If %>
		</td>
		<td nowrap>
			<%	If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI And xstrKigyoCd <> 0 Then %>
				<%	If xblnKanritaisho Then %>
				<% = xstrKeikokuSu %>
				<label id="lblHacchuTani_<% = xRow %>" <% If xstrZaikoKanriTani = 1 Then Response.Write "style=""display:none;"""%>><% = xstrHacchuTani %></label><label id="lblTankaTani_<% = xRow %>" <% If xstrZaikoKanriTani = 0 Then Response.Write "style=""display:none;"""%>><% = xstrTankaTani %></label>
				<%	Else %>
				　
				<%	End If %>
			<%	Else %>
			<input type="text" id="txtKeikokuSu_<% = xRow %>" name="txtKeikokuSu_<% = xRow %>" value="<% = xstrKeikokuSu %>"
			 maxlength="6" style="ime-mode: disabled; width: 64px; text-align: right;"
			 onchange="asjSetUpdateWork();"  />
			<label id="lblHacchuTani_<% = xRow %>" style="width:36px;" <% If xstrZaikoKanriTani = 1 Then Response.Write "style=""display:none;"""%>><% = xstrHacchuTani %></label><label id="lblTankaTani_<% = xRow %>" style="width:36px;" <% If xstrZaikoKanriTani = 0 Then Response.Write "style=""display:none;"""%>><% = xstrTankaTani %></label>
			<%	End If %>
		</td>
		<td nowrap>
			<%	If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI And xstrKigyoCd <> 0 Then %>
				<%	If xblnKanritaisho Then %>
					<% If xstrZaikoKanriTani = 0 Then Response.Write "発注単位" %>
					<% If xstrZaikoKanriTani = 1 Then Response.Write "単価単位" %>
				<%	Else %>
				　
				<%	End If %>
			<%	Else %>
			<select id="selZaikoKanriTani_<% = xRow %>" name="selZaikoKanriTani_<% = xRow %>" style="width: 100%;"
			 onchange="asjChangeZaikoKanriTani(<% = xRow %>, this.value);">
				<option value="0" <% If xstrZaikoKanriTani = 0 Then Response.Write "selected" %>>発注単位</option>
				<option value="1" <% If xstrZaikoKanriTani = 1 Then Response.Write "selected" %>>単価単位</option>
			</select>
			<%	End If %>
		</td>
		<td nowrap>
			<%	If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI And xstrKigyoCd <> 0 Then %>
				<%	If xblnKanritaisho Then %>
					<% = xstrSyomikigenNissu %>
				<%	Else %>
				　
				<%	End If %>
			<%	Else %>
			<input type="text" id="txtSyomikigenNissu_<% = xRow %>" name="txtSyomikigenNissu_<% = xRow %>" value="<% = xstrSyomikigenNissu %>"
			 maxlength="4" style="ime-mode: disabled; width: 100%; text-align: right;"
			 onchange="asjSetUpdateWork();" />
			<%	End If %>
		</td>
<%''add-str Rev 11.9.15%>	
		<td nowrap align="center">
			<%	If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI And xstrKigyoCd <> 0 Then %>
			　
			<%	Else %>
			<input type="checkbox" id="chkSyomikigenFlag_<% = xRow %>" name="chkSyomikigenFlag_<% = xRow %>" value="1"
			 style="margin-left: auto; margin-right: auto; text-align: center;"
			 onclick="asjSetUpdateWork();" <% If xblnSyomikigenFlag Then Response.Write "checked" %>>
			<%	End If %>
		</td>		
<%''add-end Rev 11.9.15%>		
		<td nowrap>
			<%	If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI And xstrKigyoCd <> 0 Then %>
				<%	If xblnKanritaisho Then %>
					<% = xstrSyukkaKanouNissu %>
				<%	Else %>
				　
				<%	End If %>
			<%	Else %>
			<input type="text" id="txtSyukkaKanouNissu_<% = xRow %>" name="txtSyukkaKanouNissu_<% = xRow %>" value="<% = xstrSyukkaKanouNissu %>"
			 maxlength="4" style="ime-mode: disabled; width: 100%; text-align: right;"
			 onchange="asjSetUpdateWork();" />
			<%	End If %>
		</td>
		<td nowrap>
			<%	If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI And xstrKigyoCd <> 0 Then %>
				<%	If xblnKanritaisho And (xstrZakikoKikanFromYear <> "" Or xstrZakikoKikanToYear <> "") Then %>
					<table>
					<tr>
						<td width="95px" nowrap>
							<%	If xstrZakikoKikanFromYear = "" Then %>
							　
							<%	Else %>
							<% = xstrZakikoKikanFromYear %>年<% = xstrZakikoKikanFromMonth %>月<% = xstrZakikoKikanFromDay %>日
							<%	End If %>
						</td>
						<td>～</td>
						<td width="95px" nowrap>
							<%	If xstrZakikoKikanToYear = "" Then %>
							　
							<%	Else %>
							<% = xstrZakikoKikanToYear %>年<% = xstrZakikoKikanToMonth %>月<% = xstrZakikoKikanToDay %>日
							<%	End If %>
						</td>
					</tr>
					</table>
				<%	Else %>
				　
				<%	End If %>
			<%	Else %>
			<table width="380px" cellpadding="0" cellspacing="0">
			<tr>
				<td width="165px;">
					<input type="text" id="txtZakikoKikanFromYear_<% = xRow %>" name="txtZakikoKikanFromYear_<% = xRow %>" value="<% = xstrZakikoKikanFromYear %>"
					 maxlength="4" style="ime-mode: disabled; width: 38px; text-align: right;"
					 onblur="asjSetWeekdayNameZakikoKikanFrom(<% = xRow %>);" />年
					<select id="selZakikoKikanFromMonth_<% = xRow %>" name="selZakikoKikanFromMonth_<% = xRow %>" size="1" style="height: 15px; width: 40px;"
					 onchange="asjSetWeekdayNameZakikoKikanFrom(<% = xRow %>);">
						<%	Call asMakeCalendarList(1, 12, 2, xstrZakikoKikanFromMonth, "00") %>
					</select>月
					<select id="selZakikoKikanFromDay_<% = xRow %>" name="selZakikoKikanFromDay_<% = xRow %>" size="1" style="height: 15px; width: 40px;"
					 onchange="asjSetWeekdayNameZakikoKikanFrom(<% = xRow %>);">
						<%	Call asMakeCalendarList(1, 31, 2, xstrZakikoKikanFromDay, "00") %>
					</select>日
					<span id="lblZakikoKikanFromWeekday_<% = xRow %>"></span>
				</td>
				<td>
					<img src="../images/calender.gif" style="width:15px;height:14px;" width="15" height="14"
					 onclick="asjSetCalenderZakikoKikanFrom(<% = xRow %>)">
				</td>
				<td align="center">～</td>
				<td width="165px;">
					<input type="text" id="txtZakikoKikanToYear_<% = xRow %>" name="txtZakikoKikanToYear_<% = xRow %>" value="<% = xstrZakikoKikanToYear %>"
					 maxlength="4" style="ime-mode: disabled; width: 38px; text-align: right;"
					 onblur="asjSetWeekdayNameZakikoKikanTo(<% = xRow %>);" />年
					 
					<select id="selZakikoKikanToMonth_<% = xRow %>" name="selZakikoKikanToMonth_<% = xRow %>" size="1" style="height: 15px; width: 40px;"
					 onchange="asjSetWeekdayNameZakikoKikanTo(<% = xRow %>);">
						<%	Call asMakeCalendarList(1, 12, 2, xstrZakikoKikanToMonth, "00") %>
					</select>月
					<select id="selZakikoKikanToDay_<% = xRow %>" name="selZakikoKikanToDay_<% = xRow %>" size="1" style="height: 15px; width: 40px;"
					 onchange="asjSetWeekdayNameZakikoKikanTo(<% = xRow %>);">
						<%	Call asMakeCalendarList(1, 31, 2, xstrZakikoKikanToDay, "00") %>
					</select>日
					<span id="lblZakikoKikanToWeekday_<% = xRow %>"></span>
				</td>
				<td>
					<img src="../images/calender.gif" style="width:15px;height:14px;" width="15" height="14"
					 onclick="asjSetCalenderZakikoKikanTo(<% = xRow %>)">
				</td>
			</tr>
			</table>
			<%	End If %>
		</td>
		<%	If afIsKigyoLogin() Then %>
		<input type="hidden" id="selZaikoKanriKbn1_<% = xRow %>" name="selZaikoKanriKbn1_<% = xRow %>" value="<% = xstrZaikoKanriKbn1 %>" />
		<input type="hidden" id="selZaikoKanriKbn2_<% = xRow %>" name="selZaikoKanriKbn2_<% = xRow %>" value="<% = xstrZaikoKanriKbn2 %>" />
		<input type="hidden" id="selTokubaiKbn_<% = xRow %>" name="selTokubaiKbn_<% = xRow %>" value="<% = xstrTokubaiKbn %>" />
		<%	Else %>
		<td nowrap>
			<%	If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI And xstrKigyoCd <> 0 Then %>
				<%	If xblnKanritaisho Then %>
					<% If xstrZaikoKanriKbn2 = 0 Then Response.Write "営業所単位" %>
					<% If xstrZaikoKanriKbn2 = 1 Then Response.Write "仕入先単位" %>
				<%	Else %>
				　
				<%	End If %>
			<%	Else %>
			<select id="selZaikoKanriKbn2_<% = xRow %>" name="selZaikoKanriKbn2_<% = xRow %>" style="width: 90px;"
			 onchange="asjSetUpdateWork();" />
				<option value="0" <% If xstrZaikoKanriKbn2 = 0 Then Response.Write "selected" %>>営業所単位</option>
				<option value="1" <% If xstrZaikoKanriKbn2 = 1 Then Response.Write "selected" %>>仕入先単位</option>
			</select>
			<%	End If %>
		</td>
		<td nowrap>
			<%	If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI And xstrKigyoCd <> 0 Then %>
				<%	If xblnKanritaisho And xstrTokubaiKbn = 1 Then %>
					特売商品
				<%	Else %>
				　
				<%	End If %>
			<%	Else %>
			<select id="selTokubaiKbn_<% = xRow %>" name="selTokubaiKbn_<% = xRow %>" style="width: 80px;"
			 onchange="asjSetUpdateWork();" />
				<option value="0" <% If xstrTokubaiKbn = 0 Then Response.Write "selected" %>>　</option>
				<option value="1" <% If xstrTokubaiKbn = 1 Then Response.Write "selected" %>>特売商品</option>
			</select>
			<%	End If %>
		</td>
		<%	End If %>
		<input type="hidden" name="hdnGyoshaCd_<% = xRow %>" value="<% = apstrMeisaiListTbl(P_CON_MEISAI_COL_GYOSHA_CD, xRow) %>" />
		<input type="hidden" name="hdnGyoSyokuzaiCd_<% = xRow %>" value="<% = apstrMeisaiListTbl(P_CON_MEISAI_COL_GYO_SYOKUZAI_CD, xRow) %>" />
		<input type="hidden" name="hdnKigyoCd_<% = xRow %>" value="<% = xstrKigyoCd %>" />
	</tr>
<%
	Next
%>
	</table>
	<%'行数 %>
	<input type="hidden" id="hidRowCount" name="hidRowCount" value="<% = (UBound(apstrMeisaiListTbl, 2) - LBound(apstrMeisaiListTbl, 2) + 1) %>" />
	<%'検索条件 %>
	<input type="hidden" id="selShiiresaki" name="selShiiresaki" value="<% = agstrShiiresakiCd %>" />
	<input type="hidden" id="selKigyo" name="selKigyo" value="<% = agstrKigyoCd %>" />
	<input type="hidden" id="rdoControlTani" name="rdoControlTani" value="<% = agintControlTani %>" />
	<input type="hidden" id="selDaibunrui" name="selDaibunrui" value="<% = agstrDaibunruiCd %>" />
	<input type="hidden" id="selUpdateYear" name="selUpdateYear" value="<% = agstrUpdateYear %>" />
	<input type="hidden" id="selUpdateMonth" name="selUpdateMonth" value="<% = agstrUpdateMonth %>" />
	<input type="hidden" id="selUpdateDay" name="selUpdateDay" value="<% = agstrUpdateDay %>" />
	<input type="hidden" id="txtCodeFrom" name="txtCodeFrom" value="<% = agstrSyokuzaiCodeFrom %>" />
	<input type="hidden" id="txtCodeTo" name="txtCodeTo" value="<% = agstrSyokuzaiCodeTo %>" />
	<input type="hidden" id="txtName" name="txtName" value="<% = agstrSyokuzaiName %>" />
	<input type="hidden" id="rdoZaikoKanriTaisho" name="rdoZaikoKanriTaisho" value="<% = agintZaikoKanriTaisho %>" />
	<input type="hidden" id="rdoKeikokuNum" name="rdoKeikokuNum" value="<% = agintKeikokuNum %>" />
	<%'ページ制御パラメータ %>
	<input type="hidden" id="selKensu" name="selKensu" value="<% = agintHyojiKensu %>" />
	<input type="hidden" id="hidRcdNumber" name="hidRcdNumber" value="<% = agintRcdNumber %>" />
	<input type="hidden" id="hidPageHoukou" name="hidPageHoukou" value="0" />
	<%'キー項目 %>
	<input type="hidden" id="hidSessionID" name="hidSessionID" value="<% = agstrSessionID %>" />
	<input type="hidden" id="hidCreateDate" name="hidCreateDate" value="<% = agstrCreateDate %>" />
	<%'処理制御パラメータ %>
	<input type="hidden" id="hidCreateWork" name="hidCreateWork" value="false" />
	<input type="hidden" id="hidUpdateWork" name="hidUpdateWork" value="false" />
	<input type="hidden" id="hidUpdateMeisai" name="hidUpdateMeisai" value="false" />
</form>
<%
End Sub
%>
