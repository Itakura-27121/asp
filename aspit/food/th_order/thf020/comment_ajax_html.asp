<!-- comment_ajax_html.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : comment_ajax_html.asp
'*  機能概要    : 発注コメント画面html部
'*  備考        : 
'*  更新履歴    : Rev 14.11.19  新規作成 by森川
'************************************************************************

Sub asCreateHtml_Comment()
'************************************************************************
'*  関数名　　: Function asCreateHtml_Comment() 
'*  機能概要　: 検索条件表示画面（発注コメント入力）
'*  引数　　　:
'*  備考　　　: 
'*  更新履歴  : Rev 14.11.19  新規作成 by森川
'************************************************************************
    '■定数宣言
    Const X_CON_IDX_NOHINDATE   = 0     '納品日
    Const X_CON_IDX_COMMENT     = 1     '発注ｺﾒﾝﾄ
    Const X_CON_IDX_UPDATE_TIME = 2     '更新日付
    Const X_CON_IDX_USER_ID     = 3     'ﾕｰｻﾞID
    Const X_CON_IDX_SHIME_TIME  = 4     '締日時
    Const X_CON_IDX_SHIME_FLG   = 5     '締ﾌﾗｸﾞ
    Const X_CON_IDX_COMMENT_CNT = 6     '入力件数
    
    
    Dim xintDeviceType  'デバイスタイプ
    Dim xIdx
    Dim xActiveFlg      '入力可否ﾌﾗｸﾞ
    
    xintDeviceType = cfGetDeviceTypeWithoutOS()
    
%>

<%
'--------------------------------------------------
' 情報表示部
'--------------------------------------------------
%>
<%Select Case xintDeviceType%>
<%Case G_CON_DEVICE_PC%>
<%'■■■PC■■■%>
<div id="divCommentMeisai" style="height:auto;">
	<div id="divCommentInfo" class="divKensakuFrame" style="width:auto;">
	<table width="100%" class="tbl_radius tbl_shadow">
        <tr>
            <td>
	            <table class="tbl_radius tbl_shadow">
	            <colgroup>
		            <col width="105px">
		            <col width="350px">
		            <col width="105px">
		            <col width="350px">
	            </colgroup>
	            <tr class="HideSearchCondition">
		            <td class="cell_header">
			           	店舗名
		            </td>
		            <td class="cell_field">
                        <%=apstrTenpoName %>
		            </td>
					<td class="cell_header">
						部門名
					</td>
		            <td class="cell_field">
                        <%=apstrBumonName %>
		            </td>
	            </tr>
	            <tr class="HideSearchCondition">
		            <td class="cell_header">
			           	仕入先名
		            </td>
		            <td class="cell_field">
                        <%=apstrShiiresakiName %>
		            </td>
					<td class="cell_header">
						配送パターン
					</td>
		            <td class="cell_field">
                        <%=apstrHaisoPatternName %>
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
					<input type="button" value="閉じる" style="font-size:14pt;width:120px;height:50px;" id="idDivCommentClose"
					 onclick="cfClosePopup();">
                </td>
			</tr>
            </table>
        </td>
        <td align="right" width="75px">
			<table width="80px" class="tblSubmitBtn" id="imgCommentTouroku" style="cursor:pointer;" align="right">
			    <tr><td nowrap align="center">登　録</td></tr>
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
					<input type="button" value="閉じる" style="font-size:14pt;width:100px;height:40px;" id="idDivCommentClose"
					 onclick="cfClosePopup();">
                </td>
			</tr>
            </table>
        </td>
        <td align="right" width="75px">
			<table width="80px" class="tblSubmitBtn" id="imgCommentTouroku" style="cursor:pointer;" align="right">
			    <tr><td nowrap align="center">登　録</td></tr>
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
' 明細表示部　ヘッダー
'--------------------------------------------------
%>
<%Select Case xintDeviceType%>
<%Case G_CON_DEVICE_PC%>
<%'■■■PC■■■%>
<br>
	<table width="100%" class="tbl_radius tbl_shadow">
	<colgroup  width='1%'></colgroup>
	<colgroup  width='*'></colgroup>
	<colgroup  width='8%'></colgroup>
	<colgroup  width='5%'></colgroup>
	<colgroup  width='8%'></colgroup>
		<tr>
			<td colspan="5" align="right">
				<span class="Attention">※入力文字に、特殊文字や絵文字等は対応しておりません。</span>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">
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
<%Case G_CON_DEVICE_TABLET, G_CON_DEVICE_SMARTPHONE%>
<%'■■■ﾀﾌﾞﾚｯﾄ・ｽﾏﾎ■■■%>
<div id="divCommentMeisai" width="100%" class="global-main">
	<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
	<%'▼検索▼▼%>
	<tr>
		<td>
		<div id="divCommentInfo">
			<table class="tbl_radius kensakuJyokenChange" border="0" cellspacing="0" cellpadding="0">
			<tr style="height:26px;">
				<td width="35px" align="center">
					<button class="disabledSwitchBtn" id="btnCommentInfo" name="btnCommentInfo" onclick="asOnClickTriangleIcon($('#idCommentInfoTriangle'), $('#divCommentKensakuInfo'));">
						<font id="idCommentInfoTriangle">▼</font>
					</button>
				</td>
				<td align="left" class="title">
				    <span onclick="asOnClickTriangleIcon($('#idCommentInfoTriangle'), $('#divCommentKensakuInfo'));" style="padding:3px;">&nbsp;&nbsp;発注コメント入力条件</span>
				</td>
			</tr>
			<tr>
				<td colspan="2">
				<div id="divCommentKensakuInfo" style="display:none;">
					<table align="center" width="95%" border="0" cellspacing="0" cellpadding="0">
					<tr>
						<td colspan="2"><hr size="1"/></td>
					</tr>
					<%'検索情報%>
					<%Select Case xintDeviceType %>
					<%Case G_CON_DEVICE_TABLET %>
					<%'■■■ﾀﾌﾞﾚｯﾄ■■■%>
					    <tr>
						    <td align="center" colspan="2">
							    <table width="100%" align="center" border="0" cellspacing="0" cellpadding="0" style="padding:5px;">
							    <tr>
								    <td align="left" width="10%" nowrap>店舗名</td>
								    <td align="left" width="3%">：</td>
								    <td align="left" width="36%"><%=apstrTenpoName%></td>
								    <td align="left" width="10%" nowrap>仕入先名</td>
								    <td align="left" width="3%">：</td>
								    <td align="left" width="36%"><%=apstrShiiresakiName%></td>
							    </tr>
							    <tr>
								    <td align="left" width="10%" nowrap>部門名</td>
								    <td align="left" width="3%">：</td>
								    <td align="left" width="36%"><%=apstrBumonName%></td>
								    <td align="left" width="10%" nowrap>配送パターン</td>
								    <td align="left" width="3%">：</td>
								    <td align="left" width="36%"><%=apstrHaisoPatternName%></td>
							    </tr>
							    </table>
						    </td>
					    </tr>
					<%Case G_CON_DEVICE_SMARTPHONE %>
					<%'■■■ｽﾏﾎ■■■%>
					    <tr>
						    <td align="center">
							    <table width="100%" align="center" border="0" cellspacing="0" cellpadding="0" style="padding:5px;">
							    <tr>
								    <td align="left" width="10%" nowrap>店舗名</td>
								    <td align="left" width="3%">：</td>
								    <td align="left" width="*"><%=apstrTenpoName%></td>
								</tr>
								<tr>
								    <td align="left" width="10%" nowrap>部門名</td>
								    <td align="left" width="3%">：</td>
								    <td align="left" width="*"><%=apstrBumonName%></td>
								</tr>
								<tr>
								    <td align="left" width="10%" nowrap>仕入先名</td>
								    <td align="left" width="3%">：</td>
								    <td align="left" width="*"><%=apstrShiiresakiName%></td>
							    </tr>
								<tr>
								    <td align="left" width="10%" nowrap>配送パターン</td>
								    <td align="left" width="3%">：</td>
								    <td align="left" width="*"><%=apstrHaisoPatternName%></td>
							    </tr>
							    <tr>
							        <td colspan="3">&nbsp;</td>
							    </tr>
							    </table>
						    </td>
					    </tr>
					<%End Select %>
					</table>
				</div>
				</td>
			</tr>
			</table>
		</div>
		</td>
	</tr>
	<tr>
		<td align="right">
			<span style="padding:3px;" class="Attention">※入力文字に、特殊文字や絵文字等は対応しておりません。</span>
		</td>
	</tr>
<%End Select%>

<%
'--------------------------------------------------
' 明細表示部　明細
'--------------------------------------------------
Select Case xintDeviceType
Case G_CON_DEVICE_PC
'■■■PC■■■
    '--納品日ヘッダー部
%>
    <tr>
		<td class="cell_comment_header_input" colspan="5" nowrap>
			&nbsp;納品日：<%=apstrNohinDate & "(" & WeekDayName(Weekday(apstrNohinDate), True) & ")" %>
		</td>
	</tr>
<%
    '--ｺﾒﾝﾄ明細部
    For xIdx = 0 To UBound(apHatchuCommentData, 2)
        xActiveFlg = (cfTryCLng(apHatchuCommentData(X_CON_IDX_SHIME_FLG, xIdx),0) = 0)
        Call asCreateHtml_HatchuCommentMeisai(xActiveFlg _
                                                ,xIdx +1 _
                                                ,apHatchuCommentData(X_CON_IDX_COMMENT,xIdx) _
                                                ,apHatchuCommentData(X_CON_IDX_UPDATE_TIME,xIdx) _
                                                ,apHatchuCommentData(X_CON_IDX_USER_ID,xIdx) _
                                                ,apHatchuCommentData(X_CON_IDX_SHIME_TIME,xIdx) _
                                                ,xintDeviceType)
    Next
%>
    <tr>
		<td colspan="5" align="right">
			<img src="<% = G_CON_IMG_BTN_SUB_INSERT %>" id="imgCommentTouroku" alt="登録" title="登録" class="img_right img_button"/>
		</td>
	</tr>
	</table>


<%
Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE
'■■■ﾀﾌﾞﾚｯﾄ・ｽﾏﾎ■■■
%>
    <tr>
	    <td>
		    <table width="100%" class="tbl_radius CommentTbl" border="0" cellspacing="0" cellpadding="0">
			    <%'納品日ヘッダー部' %>
			    <tr>
				    <td class="title">
					    <table width="100%" height="100%" border="0" cellspacing="0" cellpadding="0" style="padding:0px;margin:0px;">
						    <tr>
							    <td align="left" valign="middle">
								    <%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
									    納品日:<%=apstrNohinDate & "(" & WeekDayName(Weekday(apstrNohinDate), True) & ")"%>
								    <%else%>
									    &nbsp;納品日：<%=apstrNohinDate & "(" & WeekDayName(Weekday(apstrNohinDate), True) & ")"%>
								    <%end if%>
							    </td>
							    <td nowrap align="right" valign="middle" >入力件数：<%=apHatchuCommentData(X_CON_IDX_COMMENT_CNT, 0)%>件
							    </td>
						    </tr>
					    </table>
				    </td>
			    </tr>
			    <%'ｺﾒﾝﾄ明細部' %>
			    <tr>
					<td class="pattern">			
						<div id="divCommentMeisai">
<%   
                        For xIdx = 0 To UBound(apHatchuCommentData, 2)
                            xActiveFlg = (cfTryCLng(apHatchuCommentData(X_CON_IDX_SHIME_FLG, xIdx),0) = 0)
                            Call asCreateHtml_HatchuCommentMeisai(xActiveFlg _
                                                                    ,xIdx +1 _
                                                                    ,apHatchuCommentData(X_CON_IDX_COMMENT,xIdx) _
                                                                    ,apHatchuCommentData(X_CON_IDX_UPDATE_TIME,xIdx) _
                                                                    ,apHatchuCommentData(X_CON_IDX_USER_ID,xIdx) _
                                                                    ,apHatchuCommentData(X_CON_IDX_SHIME_TIME,xIdx) _
                                                                    ,xintDeviceType)
                        Next
%>
						</div>
					</td>
				</tr>
		    </table>
	    </td>
	</tr>
	</table>


<%
End Select
%>
    <input type="hidden" id='hidTmpCommentCreateDateTime' value="<%=apstrCreateDateTime %>" />    <!--[WH_発注ｺﾒﾝﾄF]作成日時(仮保存用)-->
</div>
<%
End Sub


Sub asCreateHtml_HatchuCommentMeisai(ByVal vActiveFlg, ByVal vIndex, ByVal vComment, ByVal vUpdateTime, _
                                     ByVal vUserId, ByVal vCommentShimeTime, ByVal vintDeviceType)
'************************************************************************
'*  関数名　　    : sub asCreateHtml_HatchuCommentMeisai_PC
'*  機能概要　　　: 発注コメント入力明細発注コメント画面を表示
'*  引数　　    　: vActiveFlg			: False:入力不可(ﾗﾍﾞﾙ表示) True:入力可能
'*      　　　　　:	vIndex				: 納品日毎の発注コメント連番 
'*      　　　　　:	vComment			: 発注コメント
'*      　　　　　:	vUpdateTime			: 最終更新日時
'*      　　　　　:	vUserId				: 更新ﾕｰｻﾞID
'*      　　　　　:	vCommentShimeTime	: ｺﾒﾝﾄ締日時
'*      　　　　　:	vintDeviceType	    : デバイスタイプ
'*  備考　　　　　:
'*  更新履歴    : Rev 14.11.19  新規作成 by森川
'************************************************************************
    Dim xClass
    
    if vActiveFlg  then
		xClass = "cell_field"
	else
		xClass = "cell_field_read"
	end if
	
Select Case vintDeviceType
Case G_CON_DEVICE_PC,G_CON_DEVICE_TABLET
'■■■PC・ﾀﾌﾞﾚｯﾄ■■■
    If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
        '■■■ﾀﾌﾞﾚｯﾄ■■■
%>
<table width="100%" class="tbl_radius CommentMeisaiTbl" align="center" border="1" bordercolor="dimgray" cellspacing="0" cellpadding="0">
    <tr class="MeisaiTitle">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="30px" align="center" nowrap>
			<span>&nbsp;</span>
		</td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="*" align="center" nowrap>
			<span>発注コメント (全角100文字以内)</span>
		</td>

		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="130px" align="center" nowrap>
			<span>最終更新日時</span>
		</td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="80px" align="center" nowrap>
			<span>更新ﾕｰｻﾞID</span>
		</td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="130px" align="center" nowrap>
			<span>ｺﾒﾝﾄ締日時</span>
		</td>
	</tr>
<%
    End If
%>
<tr>
	<td class="<%=xClass%> cell_center" nowrap>
		<%=vIndex%>
	</td>
	<td class="<%=xClass%> cell_center" nowrap>
		<%if vActiveFlg then%>
			<textarea id="txtCommentInput" name="txtCommentInput" maxlength="200" cols="20" rows="4" style="width:100%;height:60px;align:left;" ><%=vComment%></textarea>
		<%else%>
			<textarea  maxlength="200" cols="20" rows="4" style="width:100%;height:60px;align:left;background-color:<% = ORDER_TABLE_FIELD %>;" readonly><%=vComment%></textarea>
		<%end if%>
	</td>
	<td class="<%=xClass%> cell_center" nowrap>
		<%if vUpdateTime <> "" then %>
			<%=vUpdateTime%>
		<%else%>
			&nbsp;
		<%end if%>
	</td>
	<td class="<%=xClass%> cell_center" nowrap>
		<%if vUserId <> "" then %>
			<%=vUserId%>
		<%else%>
			&nbsp;
		<%end if%>
	</td>
	<td class="<%=xClass%> cell_center" nowrap>
		<%if vCommentShimeTime <> "" then %>
			<%=vCommentShimeTime%>
		<%else%>
			&nbsp;
		<%end if%>
	</td>
</tr>
<%
    If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
        '■■■ﾀﾌﾞﾚｯﾄ■■■
%>
        </table>
<%
    End If
Case G_CON_DEVICE_SMARTPHONE
    '■■■ｽﾏﾎ■■■
%>
<table width="100%" class="tbl_radius CommentMeisaiTbl" align="center" border="1" bordercolor="dimgray" cellspacing="0" cellpadding="0">
	<tr class="MeisaiTitle">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="30px" align="center" nowrap>
			<span>&nbsp;</span>
		</td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="*" align="center" nowrap>
			<span>発注コメント (全角100文字以内)</span>
		</td>
	</tr>
	<tr height="15px">
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" width="1%" align="center" nowrap>
			<span><%=vIndex%></span>
		</td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" width="*" align="center" nowrap>
			<%if vActiveFlg  then%>
				<textarea id="txtCommentInput" name="txtCommentInput" maxlength="200" cols="20" rows="4" style="width:100%;height:60px;align:left;"><%=vComment%></textarea>
			<%else%>
				<textarea maxlength="200" cols="20" rows="4" style="width:100%;height:60px;align:left;background-color:<% = ORDER_TABLE_FIELD %>;" readonly><%=vComment%></textarea>
			<%end if%>
		</td>
	</tr>
</table>
    <%	If vComment <> "" Then %>
        <table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td align="left" width="12%" nowrap>最終更新日時</td>
				<td align="left" width="3%">：</td>
				<td align="left" width="*">
					<%if vUpdateTime <> "" then %>
						<%=vUpdateTime%>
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
					<%if vCommentShimeTime <> "" then %>
						<%=vCommentShimeTime%>
					<%else%>
						&nbsp;
					<%end if%>
				</td>
			</tr>
			<tr>
				<td>&nbsp;</td>
			</tr>
		</table>
    <%	End If %>
<%
End Select

End Sub

Sub asCreateHtml_Comment_ResultMessage(vMessageCD)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Comment_Message()
'*  機能概要    : エラー時 or 更新後のメッセージHTMLを出力する
'*  引数        : ByVal vMessageCD : メッセージCD(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.11.19  新規作成 by森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xstrMessage
    Dim xMessageMarginBottomWidth
    Dim xMessageTableWidth
    Dim xMessageTableHeight
    
    '幅調整
    select case cfGetDeviceTypeWithoutOS
    case G_CON_DEVICE_PC
	    xMessageMarginBottomWidth = "80px"
	    xMessageTableWidth        = "900px"
	    xMessageTableHeight       = "200px"
    case G_CON_DEVICE_TABLET
	    xMessageMarginBottomWidth = "140px"
	    xMessageTableWidth        = "100%"
	    xMessageTableHeight       = "200px"
    case G_CON_DEVICE_SMARTPHONE
	    xMessageMarginBottomWidth = "80px"
	    xMessageTableWidth        = "100%"
	    xMessageTableHeight       = "200px"
    end select
    
    'メッセージのセット
    Select Case vMessageCD
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '「一時保存を行いました。「閉じる」ボタン押下後の画面で「更新」すると入力完了となります。」
        xstrMessage = MSG_INF021 & "<br>「閉じる」ボタン押下後の画面で「更新」すると入力完了となります。"
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        xstrMessage = MSG_ERR001
        '作成日時のリセット
        apstrCreateDateTime = ""        
    Case Else
        xstrMessage = MSG_ERR057
        '作成日時のリセット
        apstrCreateDateTime = ""
    End Select     
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    <table width="<%=cfIIf(cfEqDeviceType(G_CON_DEVICE_TABLET), "100%", "95%") %>" border="0" cellspacing="0" cellpadding="0">
    <tr>
        <td align="left">
            <table>
            <tr>
                <td>
					<input type="button" value="閉じる" style="font-size:14pt;width:120px;height:50px;" id="idDivCommentClose"
					 onclick="cfClosePopup();">
                </td>
			</tr>
            </table>
        </td>
    </tr>
    </table>
<%End If %>
<div style="margin-top:20px; margin-bottom:<%=xMessageMarginBottomWidth%>;">
    <table style="width:<%=xMessageTableWidth%>; height:<%=xMessageTableHeight%>;">
    <tr>
        <td>
        <div class="forMessage" id="idHacchuCommentLayerMessage" style="text-align:center;"><%= xstrMessage %></div>
        </td>
    </tr>
    </table>
</div>
<input type="hidden" id='hidTmpCommentCreateDateTime' value="<%=apstrCreateDateTime %>" />    <!--[WH_発注ｺﾒﾝﾄF]作成日時(仮保存用)-->
<%  
End Sub
%>

