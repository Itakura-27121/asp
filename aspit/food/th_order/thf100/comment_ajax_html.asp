<!-- comment_ajax_html.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
'************************************************************************
'*  ファイル名  : comment_ajax_html.asp
'*  機能概要    : 発注コメント画面html部
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 コードチェックツール反映 by 吉村
'*              : Rev 22.2.3   No.329 発注コメント入力の不具合改修 (s-1148) by tamura
'************************************************************************

Sub asCreateHtml_Comment()
'************************************************************************
'*  関数名      : Function asCreateHtml_Comment() 
'*  機能概要    : 検索条件表示画面（発注コメント入力）
'*  引数        :
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 コードチェックツール反映 by 吉村
'*              : Rev 22.2.3   No.329 発注コメント入力の不具合改修 (s-1148) by tamura
'*  			: Rev 24.8.8   V2A9-856 iOS17・Android13対応 by 高柳
'************************************************************************
%>
<%Select Case cfGetDeviceTypeWithoutOS()%>
<%Case G_CON_DEVICE_PC%>
<%'■■■PC■■■%>
<div id="divCommentMeisai" style="height:auto;">
	<div id="divCommentKensaku" class="divKensakuFrame" style="width:auto;">
	<table width="100%" class="tbl_radius tbl_shadow">
        <tr>
            <td>
	            <table class="tbl_radius tbl_shadow">
	            <tr class="HideSearchCondition">
		            <td class="cell_header" width="105px">
			           	店舗名
		            </td>
		            <td class="cell_field" width="350px">
                        <%=apstrReqTenpoMeisho %>
		            </td>
					<td class="cell_header" width="105px">
						部門名
					</td>
		            <td class="cell_field" width="350px">
                        <%=apstrReqBumonMeisho %>
		            </td>
	            </tr>
	            <tr class="HideSearchCondition">
		            <td class="cell_header">
			           	仕入先名
		            </td>
		            <td class="cell_field">
                        <%=xstrReqShiiresakiMeisho %>
		            </td>
					<td class="cell_header">
						配送パターン
					</td>
		            <td class="cell_field">
                        <%=xstrReqHaisoPatternMeisho %>
		            </td>
	            </tr>
	            </table>
			</td>
		</tr>
	</table>
	</div>
<%Case G_CON_DEVICE_TABLET%>
<%'■■■ﾀﾌﾞﾚｯﾄ■■■%>
    <table width="100%" border="0" cellspacing="0" cellpadding="0">
    <tr>
        <td align="left">
            <table>
            <tr>
                <td>
					<input type="button" value="閉じる" class="inputCloseButton" style="width:120px;height:50px;" id="idDivCommentClose">
                </td>
			</tr>
            </table>
        </td>
        <td align="right" width="75px">
			<table width="80px" class="tblSubmitBtn" id="imgCommentKoshin" align="right">
			    <tr><td nowrap align="center">更　新</td></tr>
			</table>
        </td>
		<td width="5px">&nbsp;</td>
    </tr>
    <tr>
        <td width="5px" colspan="4">&nbsp;</td>
    </tr>
    </table>

<%Case G_CON_DEVICE_SMARTPHONE%>
<%'■■■ｽﾏﾎ■■■%>

    <table width="95%" border="0" cellspacing="0" cellpadding="0">
    <tr>
        <td width="5px">&nbsp;</td>
        <td align="left">
            <table>
            <tr>
                <td>
					<input type="button" value="閉じる" class="inputCloseButton" style="width:100px;height:40px;" id="idDivCommentClose">
                </td>
			</tr>
            </table>
        </td>
        <td align="right" width="75px">
			<table width="80px" class="tblSubmitBtn" id="imgCommentKoshin" align="right">
			    <tr><td nowrap align="center">更　新</td></tr>
			</table>
        </td>
		<td width="5px">&nbsp;</td>
    </tr>
    <tr>
        <td width="5px" colspan="4">&nbsp;</td>
    </tr>
    </table>
<%End Select%>

<%
'--------------------------------------------------
' 明細表示部 ヘッダー
'--------------------------------------------------
Dim xIdx
Dim xNouhinBi
Dim xNyuryokuFlg
Dim xRenban
Dim xIndex
Dim xNouhinbiIndex

Const CON_NOHINBI        = 0	'納品日
Const CON_NOHINBIMODE    = 1	'納品可能状態
Const CON_COMMENT        = 2	'発注コメント
Const CON_UPDATETIME     = 3	'更新日付
Const CON_USERID         = 4	'ﾕｰｻﾞID
Const CON_SHIMENITIJI    = 5	'締日時
Const CON_ID             = 6	'発注コメントID
Const CON_NYURYOKUKENSU  = 7	'入力件数

	xRenban = 0
	xIndex= 0
	xNouhinbiIndex = 0
%>
<%Select Case cfGetDeviceTypeWithoutOS()%>
<%Case G_CON_DEVICE_PC%>
<br>
	<table width="100%" class="tbl_radius tbl_shadow">
		<tr>
			<td colspan="5" align="right">
				<span style="color:red">※入力文字に、特殊文字や絵文字等は対応しておりません。</span>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width='1%'>
				&nbsp;
			</td>
			<td class="cell_header cell_center" width="*" nowrap>
				発注コメント (全角100文字以内)
			</td>

			<td class="cell_header cell_center" width="20%" nowrap>
				最終更新日時
			</td>
			<td class="cell_header cell_center" width="7%" nowrap>
				更新ﾕｰｻﾞID
			</td>
			<td class="cell_header cell_center" width="20%" nowrap>
				ｺﾒﾝﾄ締日時
			</td>
		</tr>
<%Case G_CON_DEVICE_TABLET%>

	<div id="divCommentMeisai" width="100%" class="global-main">
		<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
		<%'▼検索▼▼%>
		<tr>
			<td>
			<form action="comment_ipad.asp" method="post" target="_self" name="frmKensaku" onsubmit="return false;">
			<div id="divCommentKensaku">
				<table class="tbl_radius kensakuJyokenChange" border="0" cellspacing="0" cellpadding="0">
				<tr style="height:26px;">
					<td width="35px" align="center">
						<button class="disabledSwitchBtn" onclick="disabledHCInputSwitch();" id="btnHCInputYajirushi" name="btnHCInputYajirushi">
							<span id="fontHCInputYajirushi">▼</span>
						</button>
					</td>
					<td align="left"><span onclick="disabledHCInputSwitch();" style="padding:3px;" class="FontLarge">&nbsp;&nbsp;発注コメント入力条件</span></td>
				</tr>
				<tr>
					<td colspan="2">
					<div id="divKensakuHCInput" style="display:none;">
						<table align="center" width="95%" border="0" cellspacing="0" cellpadding="0">
						<tr>
							<td colspan="2"><hr size="1"></td>
						</tr>
						<%'検索情報%>
						<tr>
							<td align="center" colspan="2">
								<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0" style="padding:5px;">
								<tr>
									<td align="left" width="10%" nowrap>店舗名</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="36%"><%=apstrReqTenpoMeisho%></td>
									<td align="left" width="10%" nowrap>仕入先名</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="36%"><%=xstrReqShiiresakiMeisho%></td>
								</tr>
								<tr>
									<td align="left" width="10%" nowrap>部門名</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="36%"><%=apstrReqBumonMeisho%></td>
									<td align="left" width="10%" nowrap>配送パターン</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="36%"><%=xstrReqHaisoPatternMeisho%></td>
								</tr>
								</table>
							</td>
						</tr>
						</table>
					</div>
					</td>
				</tr>
				</table>
			</div>
			</form>
			
			</td>
		</tr>
		<tr>
			<td align="right">
				<span style="padding:3px;color:red" class="FontLarge">※入力文字に、特殊文字や絵文字等は対応しておりません。</span>
			</td>
		</tr>
<%Case G_CON_DEVICE_SMARTPHONE%>
    <%'ｽﾏｰﾄﾌｫﾝ端末%>
	<div id="divCommentMeisai" class="global-main">
		<table width="95%" align="center" border="0" cellspacing="0" cellpadding="0"
            <%If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then%>style="table-layout:fixed;"<%End If%>>
		<%'▼検索▼▼%>
		<tr>
			<td>
			<div id="divCommentKensaku">
				<table class="tbl_radius kensakuJyokenChange" border="0" cellspacing="0" cellpadding="0">
				<tr style="height:26px;">
					<td width="35px" align="center">
						<button class="disabledSwitchBtn" onclick="disabledHCInputSwitch();" id="btnHCInputYajirushi" name="btnHCInputYajirushi">
							<span id="fontHCInputYajirushi">▼</span>
						</button>
					</td>
					<td align="left"><span onclick="disabledHCInputSwitch();" style="padding:3px;" class="FontLarge">&nbsp;&nbsp;発注コメント入力条件</span></td>
				</tr>
				<tr>
					<td colspan="2">
					<div id="divKensakuHCInput" style="display:none;">
						<table align="center" width="95%" border="0" cellspacing="0" cellpadding="0">
						<tr>
							<td colspan="2"><hr size="1"></td>
						</tr>
						<%'検索情報%>
						<tr>
							<td align="center">
								<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0" style="padding:5px;">
								<tr>
									<td align="left" width="10%" nowrap>店舗名</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="*"><%=apstrReqTenpoMeisho%></td>
								</tr>
								<tr>
									<td align="left" width="10%" nowrap>部門名</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="*"><%=apstrReqBumonMeisho%></td>
								</tr>
								<tr>
									<td align="left" width="10%" nowrap>仕入先名</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="*"><%=xstrReqShiiresakiMeisho%></td>
								</tr>
								<tr>
									<td align="left" width="10%" nowrap>配送パターン</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="*"><%=xstrReqHaisoPatternMeisho%></td>
								</tr>
								<tr>
									<td colspan="3">&nbsp;</td>
								</tr>
								</table>
							</td>
						</tr>
						</table>
					</div>
					</td>
				</tr>
				</table>
			</div>
			</form>
			
			</td>
		</tr>
		<tr>
			<td align="right">
				<span style="color:red;white-space:nowrap;font-size:11px;" class="FontLarge">※入力文字に、特殊文字や絵文字等は対応しておりません。</span>
			</td>
		</tr>
		
<%End Select%>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
	for xIdx = 0 to Ubound(apstrHattyuCommentHyojiTbl,2)

		'◆納品日ブレイク処理
		if xNouhinBi <> apstrHattyuCommentHyojiTbl(CON_NOHINBI,xIdx) then	
		
			'■新規コメント入力行を表示
			if xIdx <> 0 and xNyuryokuFlg = P_CON_COMMENT_INPUT then
				'入力可能な新規発注コメント行
				call asHattyuComment(P_CON_COMMENT_INPUT,xRenban,"","","","",xNouhinBi,"",xIndex)
				xRenban = xRenban + 1
				xIndex = xIndex + 1
			end if
		
			xRenban = 1
			'■納品日ヘッダー
			if (apstrHattyuCommentHyojiTbl(CON_NOHINBIMODE,xIdx) = "o" or apstrHattyuCommentHyojiTbl(CON_NOHINBIMODE,xIdx) = "To" or apstrHattyuCommentHyojiTbl(CON_NOHINBIMODE,xIdx) = "Ro" or apstrHattyuCommentHyojiTbl(CON_NOHINBIMODE,xIdx) = "RTo") then
				if cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then
					call asNouhinBiHeader(apstrHattyuCommentHyojiTbl(CON_NOHINBI,xIdx),P_CON_COMMENT_INPUT,"","")
				else
					call asNouhinBiHeader(apstrHattyuCommentHyojiTbl(CON_NOHINBI,xIdx),P_CON_COMMENT_INPUT,xNouhinbiIndex,apstrHattyuCommentHyojiTbl(CON_NYURYOKUKENSU,xIdx))
				end if
			else
				if cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then
					call asNouhinBiHeader(apstrHattyuCommentHyojiTbl(CON_NOHINBI,xIdx),P_CON_COMMENT_READ,"","")
				else
					call asNouhinBiHeader(apstrHattyuCommentHyojiTbl(CON_NOHINBI,xIdx),P_CON_COMMENT_READ,xNouhinbiIndex,apstrHattyuCommentHyojiTbl(CON_NYURYOKUKENSU,xIdx))
				end if
			end if
			
			xNouhinbiIndex = xNouhinbiIndex + 1
		end if
		

	'■■発注コメント入力部
		if (apstrHattyuCommentHyojiTbl(CON_NOHINBIMODE,xIdx) = "o" or apstrHattyuCommentHyojiTbl(CON_NOHINBIMODE,xIdx) = "To" or apstrHattyuCommentHyojiTbl(CON_NOHINBIMODE,xIdx) = "Ro" or apstrHattyuCommentHyojiTbl(CON_NOHINBIMODE,xIdx) = "RTo") then
		'■入力可能な発注コメント
			if apstrHattyuCommentHyojiTbl(CON_UPDATETIME,xIdx) <> "" then
				'発注コメントデータがある場合
				if apstrHattyuCommentHyojiTbl(CON_SHIMENITIJI,xIdx) <> "" then
				'締られている場合 入力不可
					'入力可否フラグ（新規コメント入力行表示判断）
					xNyuryokuFlg = P_CON_COMMENT_INPUT
					call asHattyuComment(P_CON_COMMENT_READ,xRenban,apstrHattyuCommentHyojiTbl(CON_COMMENT,xIdx),apstrHattyuCommentHyojiTbl(CON_UPDATETIME,xIdx),apstrHattyuCommentHyojiTbl(CON_USERID,xIdx),apstrHattyuCommentHyojiTbl(CON_SHIMENITIJI,xIdx),apstrHattyuCommentHyojiTbl(CON_NOHINBI,xIdx),apstrHattyuCommentHyojiTbl(CON_ID,xIdx),xIndex)
				else
					'入力可否フラグ（新規コメント入力行表示判断）
					xNyuryokuFlg = P_CON_COMMENT_READ
					call asHattyuComment(P_CON_COMMENT_INPUT,xRenban,apstrHattyuCommentHyojiTbl(CON_COMMENT,xIdx),apstrHattyuCommentHyojiTbl(CON_UPDATETIME,xIdx),apstrHattyuCommentHyojiTbl(CON_USERID,xIdx),apstrHattyuCommentHyojiTbl(CON_SHIMENITIJI,xIdx),apstrHattyuCommentHyojiTbl(CON_NOHINBI,xIdx),apstrHattyuCommentHyojiTbl(CON_ID,xIdx),xIndex)
				end if
				
				xRenban = xRenban + 1
				xIndex = xIndex + 1
			else
				'入力可否フラグ（新規コメント入力行表示判断）
				xNyuryokuFlg = P_CON_COMMENT_INPUT
			end if			
		else
		'■入力不可の発注コメント
			if apstrHattyuCommentHyojiTbl(CON_UPDATETIME,xIdx) <> "" then
				call asHattyuComment(P_CON_COMMENT_READ,xRenban,apstrHattyuCommentHyojiTbl(CON_COMMENT,xIdx),apstrHattyuCommentHyojiTbl(CON_UPDATETIME,xIdx),apstrHattyuCommentHyojiTbl(CON_USERID,xIdx),apstrHattyuCommentHyojiTbl(CON_SHIMENITIJI,xIdx),apstrHattyuCommentHyojiTbl(CON_NOHINBI,xIdx),apstrHattyuCommentHyojiTbl(CON_ID,xIdx),xIndex)
				
				xRenban = xRenban + 1
				xIndex = xIndex + 1
			end if
			'入力可否フラグ（新規コメント入力行表示判断）
			xNyuryokuFlg = P_CON_COMMENT_READ
		end if		
		
		'ブレイク用納品日セット
		xNouhinBi = apstrHattyuCommentHyojiTbl(CON_NOHINBI,xIdx)

	next
	
	if xNyuryokuFlg = P_CON_COMMENT_INPUT then
		'入力可能な新規発注コメント行
		call asHattyuComment(P_CON_COMMENT_INPUT,xRenban,"","","","",apstrHattyuCommentHyojiTbl(0,Ubound(apstrHattyuCommentHyojiTbl,2)),"",xIndex)
		xIndex = xIndex + 1
	end if
	
	
	'レイアウト調整部
	Select Case cfGetDeviceTypeWithoutOS()
		Case G_CON_DEVICE_PC
	%>
		<tr>
			<td colspan="5" align="right">
				<img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" id="imgCommentKoshin" alt="更新" class="img_right img_button"/>
			</td>
		</tr>
		</table>
	<%Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
							
							</div>
						</td>
					</tr>
				</table>
			</td>
		</tr>
		</table>

	<%End Select%>

	<input type="hidden" id="hidCommentDataCount"         name="hidCommentDataCount"         value="<%=xIndex%>"/>
	<input type="hidden" id="hidInputCommentMeisaiModify" name="hidInputCommentMeisaiModify" value="false" />
	
	
<%
'--------------------------------------------------
' Javascript読み込み
'--------------------------------------------------
Call asCreateJavascriptHtml_Comment
%>
</div>
<%
'--------------------------------------------------
' メッセージ部
'--------------------------------------------------
%>
<div id="idCommentMessageBlock" style="display:none; margin-top:20px; margin-bottom:<%=apMessageMarginBottomWidth%>;">
	<table style="width:<%=apMessageTableWidth%>; height:<%=apMessageTableHeight%>">
	<tr>
		<td class="forMessage divMessage cell_center" style="vertical-align:middle;" id="spanJyokenCommentMessage"></td>
	</tr>
	</table>
</div>
<%
End Sub
%>
<%
Sub asNouhinBiHeader(vDate,vNyuryokuFlg, vIndex, vNyuryokuKensu)
'************************************************************************
'*  関数名      : sub asNouhinBiHeader
'*  機能概要    : 発注コメント入力明細納品日ヘッダー画面を表示
'*  引数        : vDate         : 日付
'*              : vNyuryokuFlg  : 入力フラグ 0:不可 1:可
'*              : vIndex        : 納品日インデックス
'*              : vNyuryokuKensu: 入力件数
'*  備考        :
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 コードチェックツール反映 by 吉村
'************************************************************************
Dim xClass
	'使用クラス判断
	if vNyuryokuFlg <> P_CON_COMMENT_READ then
		Select Case cfGetDeviceTypeWithoutOS()
			Case G_CON_DEVICE_PC
				xClass ="cell_comment_header_input"
			Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE
				xClass ="shiireTbl"
		End Select
	else
		Select Case cfGetDeviceTypeWithoutOS()
			Case G_CON_DEVICE_PC
				xClass ="cell_comment_header_read"
			Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE
				xClass ="commentOffTbl"			
		End Select
	end if
	
	'ヘッダーHTML
	Select Case cfGetDeviceTypeWithoutOS()
		Case G_CON_DEVICE_PC
%>		<tr>
			<td class="<%=xClass%>" colspan="5" nowrap>
				&nbsp;納品日：<%=vDate & afGetWeekDay(vDate)%>
			</td>
		</tr>
		
<%		Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE
%>
		<%if vIndex <> 0 then%>
								</div>
							</td>
						</tr>
					</table>
				</td>
			</tr>	
		<%end if%>
			<tr>
				<td>
					<table width="100%" class="tbl_radius <%=xClass%>" border="0" cellspacing="0" cellpadding="0">
						<tr>
							<td class="title">
								<table width="100%" height="100%" border="0" cellspacing="0" cellpadding="0" style="padding:0px;margin:0px;">
									<tr>
										<td align="left" valign="middle" class="FontLarge">
											<button class="disabledSwitchBtn" onclick="disabledMeisaiSwitch(<%=vIndex%>);" id="btnMeisaiYajirushi<%=vIndex%>" name="btnMeisaiYajirushi<%=vIndex%>">
												<span id="fontMeisaiYajirushi<%=vIndex%>" class="disabledSwitchFont">▼</span>
											</button>
											<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
												納品日:<%=vDate & afGetWeekDay(vDate)%>
											<%else%>
												&nbsp;納品日：<%=vDate & afGetWeekDay(vDate)%>
											<%end if%>
										</td>
										<td nowrap align="right" valign="middle" class="FontSmall">入力件数：<%=vNyuryokuKensu%>件
										</td>
									</tr>
								</table>
							</td>
						</tr>

						<tr>
							<td class="pattern">			
								<div id="divCommentMeisai<%=vIndex%>" style="display:none;">
						
<%	End Select
end sub
%>
<%
Sub asHattyuComment(vMode,vRenban,vComment,vKoushinBi,vUserId,vCommentShimeNitiji,vNouhinBi,vID,vIndex)
'************************************************************************
'*  関数名      : sub asHattyuComment
'*  機能概要    : 発注コメント入力明細発注コメント画面を表示
'*  引数        : vMode                 0:入力不可(ﾗﾍﾞﾙ表示) 1:入力可能
'*              : vRenban               納品日毎の発注コメント連番 
'*              : vComment              発注コメント
'*              : vKoushinBi            最終更新日時
'*              : vUserId               更新ﾕｰｻﾞID
'*              : vCommentShimeNitiji   ｺﾒﾝﾄ締日時
'*              : vNouhinBi             納品日
'*              : vID                   H_発注コメントF.ID
'*              : vIndex                明細毎の連番
'*  備考        :
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 コードチェックツール反映 by 吉村
'************************************************************************
Dim xClass

	if vMode <> P_CON_COMMENT_READ then
		xClass = "cell_field"
	else
		xClass = "cell_field_read"
	end if
	
	
	select case cfGetDeviceTypeWithoutOS
	case G_CON_DEVICE_PC,G_CON_DEVICE_TABLET%>
<%'■■■PC■■■%>
<%'■■■ﾀﾌﾞﾚｯﾄ■■■%>
	<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	<%'■■■ﾀﾌﾞﾚｯﾄ■■■%>
		<table width="100%" class="tbl_radius DateTbl" align="center" border="1" bordercolor="dimgray" cellspacing="0" cellpadding="0">
			<tr class="DateTitle" style="color:white;" align="center" valign="middle">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="30px" align="center" style="color:white" nowrap>
					&nbsp;
				</td>
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="*" align="center" style="color:white" nowrap>
					発注コメント (全角100文字以内)
				</td>

				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="130px" align="center" style="color:white" nowrap>
					最終更新日時
				</td>
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="80px" align="center" style="color:white" nowrap>
					更新ﾕｰｻﾞID
				</td>
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="130px" align="center" style="color:white" nowrap>
					ｺﾒﾝﾄ締日時
				</td>
			</tr>
	<%end if%>
			<tr>
				<td class="<%=xClass%> cell_center" style="color:black" nowrap>
					<%=vRenban%>
				</td>
				<td class="<%=xClass%> cell_center" nowrap>
					<%if vMode <> P_CON_COMMENT_READ then%>
						<textarea id="txtComment<%=vIndex%>" name="txtComment<%=vIndex%>" maxlength="200" cols="20" rows="4" style="width:100%;height:60px;align:left;" onchange="asCommentChangeFlag(<%=vIndex%>);"><%=vComment%></textarea>
					<%else%>
						<textarea id="txtComment<%=vIndex%>" name="txtComment<%=vIndex%>" maxlength="200" cols="20" rows="4" style="width:100%;height:60px;align:left;background-color:<% = ORDER_TABLE_FIELD %>;" readonly><%=vComment%></textarea>
					<%end if%>
				</td>
				<td class="<%=xClass%> cell_center" style="color:black" nowrap>
						<%if vKoushinBi <> "" then %>
							<%=vKoushinBi%>
						<%else%>
							&nbsp;
						<%end if%>
				</td>
				<td class="<%=xClass%> cell_center" style="color:black" nowrap>
						<%if vUserId <> "" then %>
							<%=vUserId%>
						<%else%>
							&nbsp;
						<%end if%>
				</td>
				<td class="<%=xClass%> cell_center" style="color:black" nowrap>
						<%if vCommentShimeNitiji <> "" then %>
							<%=vCommentShimeNitiji%>
						<%else%>
							&nbsp;
						<%end if%>
				</td>
			</tr>
	<%	If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	<%'■■■ﾀﾌﾞﾚｯﾄ■■■%>
		</table>
	<%	end if%>
	
<%	case G_CON_DEVICE_SMARTPHONE%>
<%'■■■ｽﾏﾎ■■■%>
		<table width="100%" class="tbl_radius DateTbl" align="center" border="1" bordercolor="dimgray" cellspacing="0" cellpadding="0">
			<tr class="DateTitle" style="color:white;" align="center" valign="middle">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="30px" align="center" style="color:white" nowrap>
					&nbsp;
				</td>
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="*" align="center" style="color:white" nowrap>
					発注コメント (全角100文字以内)
				</td>
			</tr>
			<tr height="15px">
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" width="1%" align="center" style="color:black" nowrap>
					<%=vRenban%>
				</td>
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" width="*" align="center" nowrap>
					<%if vMode <> P_CON_COMMENT_READ then%>
						<textarea id="txtComment<%=vIndex%>" name="txtComment<%=vIndex%>" maxlength="200" cols="20" rows="4" style="width:100%;height:60px;align:left;" onchange="asCommentChangeFlag(<%=vIndex%>);"><%=vComment%></textarea>
					<%else%>
						<textarea id="txtComment<%=vIndex%>" name="txtComment<%=vIndex%>" maxlength="200" cols="20" rows="4" style="width:100%;height:60px;align:left;background-color:<% = ORDER_TABLE_FIELD %>;" readonly><%=vComment%></textarea>
					<%end if%>
				</td>
			</tr>
		</table>
	<%	if vComment <> "" then	%>
		<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td align="left" width="12%" nowrap>最終更新日時</td>
				<td align="left" width="3%">：</td>
				<td align="left" width="*">
					<%if vKoushinBi <> "" then %>
						<%=vKoushinBi%>
					<%else%>
						&nbsp;
					<%end if%>
				</td>
			</tr>
			<tr>
				<td align="left" width="12%" nowrap>更新ﾕｰｻﾞID</td>
				<td align="left" width="3%">：</td>
				<td align="left" width="*">
					<%if vUserId <> "" then %>
						<%=vUserId%>
					<%else%>
						&nbsp;
					<%end if%>
				</td>
			</tr>
			<tr>
				<td align="left" width="12%" nowrap>ｺﾒﾝﾄ締日時</td>
				<td align="left" width="3%">：</td>
				<td align="left" width="*">
					<%if vCommentShimeNitiji <> "" then %>
						<%=vCommentShimeNitiji%>
					<%else%>
						&nbsp;
					<%end if%>
				</td>
			</tr>
			<tr>
				<td>&nbsp;</td>
			</tr>
		</table>
	<%	end if	%>
<%End Select%>

	<input type ="hidden" id="hidCommentNouhinBi<%=vIndex%>"   class="clsCommentNouhinBi"   value="<%=vNouhinBi%>">
	<input type ="hidden" id="hidCommentKoushinBi<%=vIndex%>"  class="clsCommentKoushinBi"  value="<%=vKoushinBi%>">
	<input type ="hidden" id="hidCommentID<%=vIndex%>"         class="clsCommentID"         value="<%=vID%>">
	<input type ="hidden" id="hidCommentChangeFlag<%=vIndex%>" class="clsCommentChangeFlag" value="0" name="hidCommentChangeFlag">
	<input type ="hidden" id="hidCloseConfirmFlag" value="1">
<%
end sub
%>
<%
function afGetWeekDay(vDate)
'************************************************************************
'*  関数名　　: sub afGetWeekDay(vDate) 
'*  版数　　　: 001
'*  機能概要　: 曜日取得
'*  引数　　　: vDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: Rev 13.12.4 新規作成 by tamura
'************************************************************************
	
	select case WeekDay(vDate)
	case 1
		afGetWeekDay = "(日)"
	case 2
		afGetWeekDay = "(月)"
	case 3
		afGetWeekDay = "(火)"
	case 4
		afGetWeekDay = "(水)"
	case 5
		afGetWeekDay = "(木)"
	case 6
		afGetWeekDay = "(金)"
	case 7
		afGetWeekDay = "(土)"
	end select		

end function

Sub asErrHtml()
'************************************************************************
'*  関数名      : Function asErrHtml() 
'*  機能概要    : エラー表示
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev13.12.4 新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 エラーメッセージ変更 by 吉村
'************************************************************************
Dim xMessage
    xMessage = MSG_ERR057
    If xintErrorCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE Then
        xMessage = MSG_ERR001
    End If
%>
<%select case cfGetDeviceTypeWithoutOS%>
<%case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
    <table style="width:100%;height:100%;" border="0" cellspacing="0" cellpadding="0" >
    <tr>
        <td align="left">
            <table>
            <tr>
                <td>
					<input type="button" value="閉じる" class="inputCloseButton" style="width:120px;height:50px;" onclick="cfClosePopup();">
                </td>
			</tr>
            </table>
        </td>
    </tr>
    </table>
<%End Select%>
    <table style="width:100%;height:<%=apMessageTableHeight%>;">
    <tr>
        <td align="left">
			<div class="forMessage divMessageClass"  style="text-align:center;vertical-align:middle;"><%=xMessage%></div>
		</td>
    </tr>
    </table>
<%
End Sub
%>
