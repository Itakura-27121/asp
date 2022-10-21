<!-- pattern_View4.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : pattern_View4.asp
'*  機能概要    : 会計連携ダウンロード：会計連携パターン設定HTML(定期出力設定画面)
'*  備考        : 
'*  更新履歴    : Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************

Sub asCreatePatternHtml_4()
'************************************************************************
'*  関数名      : Sub asCreatePatternHtml_4
'*  機能概要    : 会計連携パターン設定(定期出力設定画面)の処理画面作成
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim xType				'[M_会計連携DLﾊﾟﾀｰﾝ].[区分]
Dim xDLPatternName		'[M_会計連携DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]
Dim xOutputType			'[M_会計連携DLﾊﾟﾀｰﾝ].[出力形式]
Dim xOutputHeader		'[M_会計連携DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]
Dim xTargetUser			'[M_会計連携DLﾊﾟﾀｰﾝ].[DL対象]
Dim xDLFileName			'[M_会計連携DLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]
Dim xViewName			'[M_会計連携DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]
Dim xExistHeaderData	'[M_会計連携DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]
Dim xArchiveType		'[M_会計連携DLﾊﾟﾀｰﾝ].[圧縮形式]
Dim xManual				'[M_会計連携DLﾊﾟﾀｰﾝ].[説明]
Dim xKeihiKbnDispFlg	'[M_会計連携DLﾊﾟﾀｰﾝ].[経費区分表示ﾌﾗｸﾞ]
Dim xShiiresakiDispFlg	'[M_会計連携DLﾊﾟﾀｰﾝ].[仕入先表示ﾌﾗｸﾞ]
Dim xFcOwnerDispFlg		'[M_会計連携DLﾊﾟﾀｰﾝ].[FC企業表示ﾌﾗｸﾞ]
Dim xTenpoDispFlg		'[M_会計連携DLﾊﾟﾀｰﾝ].[店舗表示ﾌﾗｸﾞ]
Dim xOutSummaryType
Dim xConfigOutputSpan   '[WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定].[出力間隔区分]
Dim xConfigOutputDate   '[WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定].[毎月出力日]
Dim xConfigOutputTime   '[WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定].[出力時間]
Dim xConfigOutputTarget '[WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定].[出力対象区分]
Dim xConfigOutputTargetDateFrom	'[WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定].[出力対象開始日]
Dim xConfigOutputTargetDateTo	'[WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定].[出力対象終了日]
Dim xChushutsuKbn		'[WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定].[抽出区分]
Dim xConfigAppendDateFlg'[WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定].[ファイル名日付付加フラグ]
Dim xConfigOutputKbn    '[WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定].[空ファイル作成フラグ]
Dim xConfigCreateFileKbn'[WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定].[ファイル作成区分]
Dim xDLOutput
Dim xIdx
Dim xZipFlg
Dim xTsvFlg
Dim xIvyFlg
Dim xIvyPatternCdTbl
Dim xIsDisabled

	xType				= Request("hidType")
	xDLPatternName		= Request("txtDLPatternName")
	xOutputType			= Request("rdoOutputType")
	xOutputHeader		= Request("chkOutputHeader")
	xDLFileName			= Request("txtDLFileName")
	xViewName			= Request("hidViewName")
	xOutSummaryType		 = Request("rdoOutSummaryType")
	xArchiveType		= Request("rdoArchiveType")
	xTargetUser			= Request("rdoTargetUser")
	xManual				= Request("txtManual")
	xExistHeaderData	= Request("hidExistHeaderData")
	xKeihiKbnDispFlg	= Request("hidKeihiKbnDispFlg")
	xShiiresakiDispFlg	= Request("hidShiiresakiDispFlg")
	xFcOwnerDispFlg		= Request("hidFcOwnerDispFlg")
	xTenpoDispFlg		= Request("hidTenpoDispFlg")
	xZipFlg				= Request("hidZipFlg")
	xTsvFlg				= Request("hidTsvFlg")
	xIvyFlg				= 0
	If apstrMessage <> "" Then
		Call asMake_MessageHtml(apstrMessage)
		Exit Sub
	End If
	
    If InStr(xViewName, "売上小口現金仕訳") > 0 Then
        xIsDisabled = True
    Else
        xIsDisabled = False
    End If

	If apOutputConfigListFlg <> 0 Then
		'保存データ取得
		xConfigOutputSpan			= apOutputConfigListTbl(0,0)
		xConfigOutputDate			= cfNullToDefault(apOutputConfigListTbl(1,0),"")
		xConfigOutputTime			= apOutputConfigListTbl(2,0)
		xConfigOutputTarget			= apOutputConfigListTbl(3,0)
		xConfigOutputTargetDateFrom	= cfNullToDefault(apOutputConfigListTbl(4,0),1)
		xConfigOutputTargetDateTo	= cfNullToDefault(apOutputConfigListTbl(5,0),1)
		xChushutsuKbn				= apOutputConfigListTbl(6,0)
		xConfigOutputKbn			= apOutputConfigListTbl(7,0)
		xConfigCreateFileKbn		= apOutputConfigListTbl(8,0)
		xDLOutput					= cfNullToDefault(Request("rdoDLOutput"),"1")
	Else
		'初期データ取得
		xConfigOutputSpan			= 2
		xConfigOutputDate			= 0
		xConfigOutputTime			= 1
		xConfigOutputTargetDateFrom	= 1
		xConfigOutputTargetDateTo	= 1
		If xShiiresakiDispFlg = "1" Then
			xChushutsuKbn				= 2
		Else
			xChushutsuKbn				= 1
		End If
		xConfigAppendDateFlg		= 1
		xConfigOutputKbn			= 0
		If apGaibuServerRenkeiFlg = 1 Then
			xConfigCreateFileKbn		= 2
		Else
			xConfigCreateFileKbn		= 1
		End If
		xDLOutput					= 0
	End If

	xIvyPatternCdTbl = Split(P_CON_DL_PATTERN_KBN_IVY,",")
	For xIdx = 0 To UBound(xIvyPatternCdTbl)
		If xType = xIvyPatternCdTbl(xIdx) Then
			xIvyFlg = 1
		End If
	Next
%>
<form action="default.asp" method="post" name="frmMain" onsubmit="return false">
	<div class="div_sub_title clearfix">
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP1_OFF %>" alt="ステップ１：パターン選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP2_OFF %>" alt="ステップ２：項目選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP3_OFF %>" alt="ステップ３：詳細設定" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP4_ON %>" alt="ステップ４：定期出力設定" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP5_OFF %>" alt="ステップ５：抽出条件設定" />
		</div>
	</div>
	<div id="divPatternInfo" class="clearfix"style="width: 700px; margin-bottom: 10px">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" name="imgBack" alt="戻る" class="img_button left" style="margin:5px;" onclick="asjBackToStep3();"/>
        <table class="tbl_radius tbl_shadow tbl_border left" style="margin-left: 80px;">
            <tr>
                <td width="100px" class="cell_header">
                    定期出力
                </td>
                <td width="200px" class="cell_field">
                <% If xIsDisabled Then %>
				    <label><input type="radio" name="rdoDLOutputDummy" value="0" disabled checked/>実施しない</label>
				    <label><input type="radio" name="rdoDLOutputDummy" value="1" disabled />実施する</label>
				    <input type="radio" name="rdoDLOutput" value="0" checked style="display:none;" />
                <% Else %>
				    <label><input type="radio" name="rdoDLOutput" value="0" <% =cfCompareToChecked(0,xDLOutput)%>/>実施しない</label>
				    <label><input type="radio" name="rdoDLOutput" value="1" <% =cfCompareToChecked(1,xDLOutput)%>/>実施する</label>                    
                <% End If %>
                </td>
            </tr>
        </table>
		<img src="<% = G_CON_IMG_BTN_SETTING_DOWNLOAD_CONDITION %>" name="imgChushutsu" alt="抽出条件設定" class="img_button right" style="margin:5px;" onclick="asjGoStep5();"/>
	</div>

    <div>
        <table class="tbl_radius tbl_shadow tbl_border left" style="width: 700px;">
            <tr>
				<td width="120px" class="cell_header" nowrap>
					出力間隔
				</td>
				<td width="230px" class="cell_field" nowrap>
					<label><input type="radio" id="rdoOutputSpan_Date" name="rdoOutputSpan" value="1" <% =cfCompareToChecked(1,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%> />毎月</label>
					<select id="selOutputSpan_Date" name="selOutputSpan_Date" <% =afCompareToDisabled(2,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(3,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(4,xConfigOutputSpan)%>>
						<option value="-1" ></option>
<%				    For xIdx = 1 To 27%>
						<option value="<% = xIdx %>" <% =cfCompareToSelected(xIdx,xConfigOutputDate)%>><% = xIdx%></option>
<%				    Next%>
                        <option value="99" <% =cfCompareToSelected(99,xConfigOutputDate)%>>末</option>			
					</select>日

					<br />
					<label><input type="radio" id="rdoOutputSpan_Everyday" name="rdoOutputSpan" value="2" <% =cfCompareToChecked(2,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>毎日</label>
					<br />
				</td>
				<td width="120px" class="cell_header" nowrap>
					出力時間
				</td>
				<td width="230px" class="cell_field" nowrap>
					<select id="selOutputTime_H" name="selOutputTime_H" <% =afCompareToDisabled(0,xDLOutput)%>  &nbsp; <% =afCompareToDisabled(4,xConfigOutputSpan)%>>
					    <option value="-1"></option>
<%				    For xIdx = 0 To 23%>
						<%If xIdx < 10 Then%>
							<%If xIdx <> 6 Then %>
							<option value="<% = "0" & xIdx %>" <% =cfCompareToSelected("0" & xIdx,Left(xConfigOutputTime,2))%>><% = xIdx%></option>
							<%End If %>
						<%Else %>
						<option value="<% = xIdx %>" <% =cfCompareToSelected(xIdx,Left(xConfigOutputTime,2))%>><% = xIdx%></option>
						<%End If %>
<%				    Next%>
					</select>：
					<select id="selOutputTime_M" name="selOutputTime_M" <% =afCompareToDisabled(0,xDLOutput)%>  &nbsp; <% =afCompareToDisabled(4,xConfigOutputSpan)%>>
						<option value="-1"></option>
						<option value="00" <% =cfCompareToSelected("00",Right(xConfigOutputTime,2))%>>00</option>
						<option value="30" <% =cfCompareToSelected("30",Right(xConfigOutputTime,2))%>>30</option>
					</select>
				</td>
			</tr>
			<tr>
				<td class="cell_header" nowrap>
					抽出区分
				</td>
				<td class="cell_field" colspan="5">
					<% If xShiiresakiDispFlg = "1" Then %>
					<label><input type="radio" id="rdoChushutsuKbn_2" name="rdoChushutsuKbn" value="2" <% =cfCompareToChecked(2,xChushutsuKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>買掛締済分</label>
					<% End If %>
					<label><input type="radio" id="rdoChushutsuKbn_1" name="rdoChushutsuKbn" value="1" <% =cfCompareToChecked(1,xChushutsuKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%> <%= afZenginDisabled(xViewName)%>/>在庫締済分</label>  					
					<label><input type="radio" id="rdoChushutsuKbn_3" name="rdoChushutsuKbn" value="3" <% =cfCompareToChecked(3,xChushutsuKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%> <%= afZenginDisabled(xViewName)%>/>日付指定</label>		
				</td>			
			</tr>
			<tr>
				<td class="cell_header" nowrap>
					<label>出力対象日</label>
				</td>
				<td class="cell_field" colspan="5">
			        <select id="idSelMonth_From" name="selMonth_From"  style="HEIGHT: 20px; WIDTH: 65px" onchange="asChangeTargetDate();" <% =afCompareToDisabled(0,xDLOutput)%>>
			            <option value="1" <% =cfCompareToSelected(1,xConfigOutputTarget)%>>前々月</option>
						<option value="2" <% =cfCompareToSelected(2,xConfigOutputTarget)%>>前月</option>
						<option value="3" <% =cfCompareToSelected(3,xConfigOutputTarget)%>>当月</option>
			        </select>
				    <% '--- 月 %>
				    <select id="idSelDay_From" name="selDay_From" style="HEIGHT: 20px; WIDTH: 50px" onchange="asChangeTargetDate();" <% =afCompareToDisabled(0,xDLOutput)%>>
	<%				    For xIdx = 1 To 27%>
							<option value="<% = xIdx %>" <% =cfCompareToSelected(xIdx,xConfigOutputTargetDateFrom)%>><% = xIdx%></option>
	<%				    Next%>
							<option value="99" <% =cfCompareToSelected(99,xConfigOutputTargetDateFrom)%>>末</option>			
					</select>日
					～
					<span id="idSelMonth_To"></span>
					の
				    <select id="idSelDay_To" name="selDay_To" style="HEIGHT: 20px; WIDTH: 50px" onchange="asChangeTargetDate();" <% =afCompareToDisabled(0,xDLOutput)%>>
	<%				    For xIdx = 1 To 27%>
							<option value="<% = xIdx %>" <% =cfCompareToSelected(xIdx,xConfigOutputTargetDateTo)%>><% = xIdx%></option>
	<%				    Next%>
							<option value="99" <% =cfCompareToSelected(99,xConfigOutputTargetDateTo)%>>末</option>			
					</select>日
				    <label>のデータのみ出力</label>								
				</td>                
			</tr>

			<!-- 定期出力結果送信先は非表示 -->
			<tr class="nodisp">
				<td class="cell_header" nowrap>
					定期出力結果送信先
				</td>
				<td class="cell_field" colspan="5">
					<input type="text" name="txtSoushinsaki" class="txt_100per">
				</td>
			</tr>
			<tr>
				<td class="cell_header" rowspan="4" nowrap>
					ファイル作成区分
				</td>
				<td class="cell_field" colspan="5">
					<label id="lblFileKbn_<% = P_CON_KBN_FILE_ADD %>"><input type="radio" id="rdoFileKbn_<% = P_CON_KBN_FILE_ADD %>" name="rdoFileKbn" value="1" <% =cfCompareToChecked(1,xConfigCreateFileKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>追記</label>
					<label id="lblFileKbn_<% = P_CON_KBN_FILE_UPDATE %>"><input type="radio" id="rdoFileKbn_<% = P_CON_KBN_FILE_UPDATE %>" name="rdoFileKbn" value="2" <% =cfCompareToChecked(2,xConfigCreateFileKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>上書き</label>
					<label id="lblFileKbn_<% = P_CON_KBN_FILE_CREATE %>"><input type="radio" id="rdoFileKbn_<% = P_CON_KBN_FILE_CREATE %>" name="rdoFileKbn" value="3" <% =cfCompareToChecked(3,xConfigCreateFileKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>別ファイル</label>					
				</td>				
   			
			</tr>
			<tr>
				<td class="cell_field" colspan="5">
				    出力データが無い場合に空ファイルを作成するか
				    <label>：</label>
					<label><input type="radio" name="rdoEmptyFileKbn" value="1" <% =cfCompareToChecked(1,xConfigOutputKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>作成する</label>
					<label><input type="radio" name="rdoEmptyFileKbn" value="0" <% =cfCompareToChecked(0,xConfigOutputKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>作成しない</label>  					
				</td>   
			</tr>
			<tr>
				<td class="cell_field" colspan="5">
					<label>ファイル名：</label>
					<label id="lblFileName"></label>
					<label><% = CfIIf(xIvyFlg = "0","（YYYYMMDDhhmmssはシステム日付になります）","（YYYYMMDDはシステム日付になります）") %></label>
				</td>
			</tr>
        </table>    
    
    </div>
	
	<input type="hidden" name="hidDispMode" value="1">
	<input type="hidden" name="hidStep">
	<input type="hidden" name="hidShoriMode" value="<% = Request("hidShoriMode") %>">
	<input type="hidden" name="hidSessionId" value="<% = apstrSessionId %>">
	<input type="hidden" name="hidCreateDate" value="<% = apstrCreateDate %>">
	<input type="hidden" name="hidKigyoCd" value="<% = Request("hidKigyoCd") %>">
	<input type="hidden" name="hidPatternCd" value="<% = Request("hidPatternCd") %>">
	<input type="hidden" name="hidPatternDetailListCnt" id="hidPatternDetailListCnt" value="<% = apPatternDetailListCnt %>">
	<input type="hidden" name="hidAddCount" id="hidAddCount" value="0">
	<input type="hidden" name="hidRemoveCount" id="hidRemoveCount" value="0">
	<input type="hidden" name="hidBackFlg" value="0">
	<input type="hidden" name="hidType" value="<% = xType %>">
	<input type="hidden" name="rdoOutputType" value="<% = xOutputType %>">
	<input type="hidden" name="rdoArchiveType" value="<% = xArchiveType %>">
	<input type="hidden" name="chkOutputHeader" value="<% = xOutputHeader %>">
	<input type="hidden" name="rdoTargetUser" value="<% = xTargetUser %>">
	<input type="hidden" name="txtDLPatternName" value="<% = xDLPatternName %>">	
	<input type="hidden" name="txtDLFileName" value="<% = xDLFileName %>">
	<input type="hidden" name="hidViewName" value="<% = xViewName %>">
	<input type="hidden" name="rdoOutSummaryType" value="<% = xOutSummaryType %>">
	<input type="hidden" name="txtManual" value="<% = Request("txtManual") %>">
	<input type="hidden" name="hidKeihiKbnDispFlg" value="<% = xKeihiKbnDispFlg %>">
	<input type="hidden" name="hidShiiresakiDispFlg" value="<% = xShiiresakiDispFlg %>">
	<input type="hidden" name="hidFcOwnerDispFlg" value="<% = xFcOwnerDispFlg %>"/>
	<input type="hidden" name="hidTenpoDispFlg" value="<% = xTenpoDispFlg %>"/>	
	<input type="hidden" name="hidExistHeaderData" value="<% = xExistHeaderData %>">
	<input type="hidden" name="hidGaibuServerRenkeiFlg" id="hidGaibuServerRenkeiFlg" value="<% = apGaibuServerRenkeiFlg %>" />
	<input type="hidden" name="hidZipFlg" value="<% = xZipFlg %>">
	<input type="hidden" name="hidTsvFlg" value="<% = xTsvFlg %>">
	<input type="hidden" name="hidIvyFlg" id="hidIvyFlg" value="<% = xIvyFlg %>">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub
%>