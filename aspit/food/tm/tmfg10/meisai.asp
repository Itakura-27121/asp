<!-- meisai.asp Rev 11.6.9 -->
<%
Response.Charset = "Shift_JIS"
%>

<%
'************************************************************************
'*	ファイル名　: meisai.asp
'*  機能概要　　: 明細画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev11.6.9 新規作成 by oisi
'************************************************************************
%>

<%
'************************************************************************
' 定数定義
'************************************************************************
Const P_MEISAI_SHIIRESAKICD = 0
Const P_MEISAI_EIGYOSHOCD = 1
Const P_MEISAI_KIGYOCD = 2
Const P_MEISAI_KIJUNBIKBN = 3
Const P_MEISAI_MAILADDRESS1 = 4
Const P_MEISAI_MAILADDRESS2 = 5
Const P_MEISAI_SENDTIME = 6
Const P_MEISAI_MEISHO = 7

'************************************************************************
' 変数定義
'************************************************************************
Dim apstrTblData()  '検索結果データ
Dim apstrSubData()  '検索結果データ
Dim apintMainData
Dim apintTotalData	'検索データ総数

'************************************************************************
'*	関数名	　　: asMakeHtml_Meisai 
'*	機能概要　　: Html作成
'*	引数　　　　: 無し
'*	戻り値　　　: 無し
'*	備考　　　　:
'*  更新履歴　　: Rev11.6.9 新規作成 by oisi
'************************************************************************
Sub asMakeHtml_Meisai()
    Dim xCounter
    Dim xHref
    Dim xIdx
    
    If not afGetData() Then
		exit sub
    end if
    
    xCounter = 0
%>
<div id="divMeisai">
    <table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth" style="width:500px">
    <%If apintMainData > 0 Then%>
		<%If apintComType = CON_SIIRE Then%>
			<tr>
				<td class="cell_header cell_center">営業所名</td>
				<td class="cell_field cell_left" colspan="3">
				<%if "0" = cstr(apstrTblData(P_MEISAI_EIGYOSHOCD,0)) then%>
					営業所選択なし
				<%else%>
					(<%=apstrTblData(P_MEISAI_EIGYOSHOCD,0)%>)<%=apstrTblData(P_MEISAI_MEISHO,0)%>
				<%end if%>
				</td>
				<input type="hidden" name="hidKigyoCd" id="hidKigyoCd" value="0"></input>
			</tr>
		<%End If%>
			<tr>
				<td class="cell_header cell_center">ﾒｰﾙ送信時間帯</td>
				<td class="cell_field cell_center">
					<select class="selNum2" name="selHour" id="selHour" size="1">
						<option value=""></option>
					<%for xIdx = 0 to 23%>
						<option
						<%if right("0" & xIdx,2) = left(apstrTblData(P_MEISAI_SENDTIME,0),2) then Response.Write "selected"%>
						value="<%=right("0" & xIdx,2)%>"><%=right("0" & xIdx,2)%></option>
					<%next%>
					</select>
					:
					<select class="selNum2" name="selMin" id="selMin" size="1">
						<option value=""></option>
						<option <%if "00" = right(apstrTblData(P_MEISAI_SENDTIME,0),2) then Response.Write "selected"%> value="00">00</option>
						<option <%if "30" = right(apstrTblData(P_MEISAI_SENDTIME,0),2) then Response.Write "selected"%> value="30">30</option>
					</select>
				</td>
				<td class="cell_header cell_center">基準日</td>
				<td class="cell_field cell_center">
		    		<input
		    		<%if "0"=cstr(apstrTblData(P_MEISAI_KIJUNBIKBN,0)) then Response.Write "checked"%>
		    		type="radio" name="rdoKijunbiKbn" id="rdoKijunbiKbn_0" value="0">
		    		<label for="rdoKijunbiKbn_0">出荷可能期限</label>
		    		<input
		    		<%if "1"=cstr(apstrTblData(P_MEISAI_KIJUNBIKBN,0)) then Response.Write "checked"%>
		    		type="radio" name="rdoKijunbiKbn" id="rdoKijunbiKbn_1" value="1">
		    		<label for="rdoKijunbiKbn_1">賞味期限</label>
		    	</td>
			</tr>
			<tr>
				<td class="cell_header cell_center">送信先ﾒｰﾙｱﾄﾞﾚｽ</td>
				<td class="cell_field cell_center" colspan="3">
					<input type="text" id="txtMailAddress1" name="txtMailAddress1" class="txt_left" style="width:100%" maxlength="50" value="<%=apstrTblData(P_MEISAI_MAILADDRESS1,0)%>">
				</td>
			</tr>
			<tr>
				<td class="cell_header cell_center">副送信先ﾒｰﾙｱﾄﾞﾚｽ</td>
				<td class="cell_field cell_center" colspan="3">
					<input type="text" id="txtMailAddress2" name="txtMailAddress2" class="txt_left" style="width:100%" maxlength="50" value="<%=apstrTblData(P_MEISAI_MAILADDRESS2,0)%>">
			    </td>
			</tr>
	<%else%>
		<%If apintComType = CON_SIIRE Then%>
			<tr>
				<td class="cell_header cell_center">営業所名</td>
				<td class="cell_field cell_left" colspan="3">
				<%if apintEigyoshoCd = "0" then%>
					営業所選択なし
				<%else%>
					(<%=apstrTblData(P_MEISAI_EIGYOSHOCD,0)%>)<%=apstrTblData(P_MEISAI_MEISHO,0)%>
				<%end if%>
				</td>
				<input type="hidden" name="hidKigyoCd" id="hidKigyoCd" value="0"></input>
			</tr>
		<%End If%>
			<tr>
				<td class="cell_header cell_center">ﾒｰﾙ送信時間帯</td>
				<td class="cell_field cell_center">
					<select class="selNum2" name="selHour" id="selHour" size="1">
						<option value=""></option>
					<%for xIdx = 0 to 23%>
						<option	value="<%=right("0" & xIdx,2)%>"><%=right("0" & xIdx,2)%></option>
					<%next%>
					</select>
					:
					<select class="selNum2" name="selMin" id="selMin" size="1">
						<option value=""></option>
						<option value="00">00</option>
						<option value="30">30</option>
					</select>
				</td>
				<td class="cell_header cell_center">基準日</td>
				<td class="cell_field cell_center">
		    		<input checked
		    		type="radio" name="rdoKijunbiKbn" id="rdoKijunbiKbn_0" value="0">
		    		<label for="rdoKijunbiKbn_0">出荷可能期限</label>
		    		<input
		    		type="radio" name="rdoKijunbiKbn" id="rdoKijunbiKbn_1" value="1">
		    		<label for="rdoKijunbiKbn_1">賞味期限</label>
		    	</td>
			</tr>
			<tr>
				<td class="cell_header cell_center">送信先ﾒｰﾙｱﾄﾞﾚｽ</td>
				<td class="cell_field cell_center" colspan="3">
					<input type="text" id="txtMailAddress1" name="txtMailAddress1" class="txt_left" style="width:100%" maxlength="50" value="">
				</td>
			</tr>
			<tr>
				<td class="cell_header cell_center">副送信先ﾒｰﾙｱﾄﾞﾚｽ</td>
				<td class="cell_field cell_center" colspan="3">
					<input type="text" id="txtMailAddress2" name="txtMailAddress2" class="txt_left" style="width:100%" maxlength="50" value="">
			    </td>
			</tr>
	<%end if%>
	<%If apintComType = CON_SIIRE And apintTotalData > 0 Then%>
		<tr>
			<td class="cell_header cell_center" colspan="4">企業別食材在庫管理</td>
		</tr>
		<%Do until xCounter >= apintTotalData%>
			<tr>
				<td class="cell_header cell_center">担当企業名</td>
				<td class="cell_field cell_left" colspan="3">
					(<%=apstrSubData(P_MEISAI_KIGYOCD,xCounter)%>)<%=apstrSubData(P_MEISAI_MEISHO,xCounter)%>
					<input type="hidden" name="hidKigyoCd" id="hidKigyoCd<%=xCounter%>" value="<%=apstrSubData(P_MEISAI_KIGYOCD,xCounter)%>"></input>
				</td>
			</tr>
			<tr>
				<td class="cell_header cell_center">ﾒｰﾙ送信時間帯</td>
				<td class="cell_field cell_center">
					<select class="selNum2" name="selHour" id="selHour<%=xCounter%>" size="1">
						<option value=""></option>
					<%for xIdx = 0 to 23%>
						<option
						<%if right("0" & xIdx,2) = left(apstrSubData(P_MEISAI_SENDTIME,xCounter),2) then Response.Write "selected"%>
						value="<%=right("0" & xIdx,2)%>"><%=right("0" & xIdx,2)%></option>
					<%next%>
					</select>
					:
					<select class="selNum2" name="selMin" id="selMin<%=xCounter%>" size="1">
						<option value=""></option>
						<option <%if "00" = right(apstrSubData(P_MEISAI_SENDTIME,xCounter),2) then Response.Write "selected"%> value="00">00</option>
						<option <%if "30" = right(apstrSubData(P_MEISAI_SENDTIME,xCounter),2) then Response.Write "selected"%> value="30">30</option>
					</select>
				</td>
				<td class="cell_header cell_center">基準日</td>
				<td class="cell_field cell_center">
					<input
					<%if "0"=cstr(apstrSubData(P_MEISAI_KIJUNBIKBN,xCounter)) then Response.Write "checked"%>
					type="radio" name="rdoKijunbiKbn<%=xCounter%>" id="rdoKijunbiKbn_0<%=xCounter%>" value="0">
					<label for="rdoKijunbiKbn_0<%=xCounter%>">出荷可能期限</label>
					<input
					<%if "1"=cstr(apstrSubData(P_MEISAI_KIJUNBIKBN,xCounter)) then Response.Write "checked"%>
					type="radio" name="rdoKijunbiKbn<%=xCounter%>" id="rdoKijunbiKbn_1<%=xCounter%>" value="1">
					<label for="rdoKijunbiKbn_1<%=xCounter%>">賞味期限</label>
				</td>
			</tr>
			<tr>
				<td class="cell_header cell_center">送信先ﾒｰﾙｱﾄﾞﾚｽ</td>
				<td class="cell_field cell_center" colspan="3">
					<input type="text" name="txtMailAddress1" id="txtMailAddress1<%=xCounter%>" class="txt_left" style="width:100%" maxlength="50" value="<%=apstrSubData(P_MEISAI_MAILADDRESS1,xCounter)%>">
				</td>
			</tr>
			<tr>
				<td class="cell_header cell_center">副送信先ﾒｰﾙｱﾄﾞﾚｽ</td>
				<td class="cell_field cell_center" colspan="3">
					<input type="text" name="txtMailAddress2" id="txtMailAddress2<%=xCounter%>" class="txt_left" style="width:100%" maxlength="50" value="<%=apstrSubData(P_MEISAI_MAILADDRESS2,xCounter)%>">
			    </td>
			</tr>
		    <%xCounter = xCounter + 1%>
		<%Loop%>
	<%End If%>
		<input type="hidden" id="hidCounter" name="hidCounter" value="<%=xCounter%>">
		<input type="hidden" id="hidExistFlg" name="hidExistFlg" value="<%=apintExistFlg%>">
	</table>
    <table class="tbl_radius tbl_shadow common_search_tbl_margin tablewidth" style="width:500px">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubReset" alt="入力リセット" class="img_right img_button">
			</td>
		</tr>
	</table>
</div>
<%
End Sub
%>

<%
Function afGetData()
'************************************************************************
'*  関数名		: Function afGetData() 
'*  機能概要	: 企業マスタの設定値を取得
'*  引数		: 
'*  備考		:
'*  更新履歴　　: Rev11.6.9 新規作成 by oisi
'************************************************************************
	Dim xSql
	Dim xIdx
	
	afGetData = False
	apintExistFlg = 1
	
	'存在チェック
	If apintComType = CON_HONBU Then
		xSql = ""
		xSql = xSql & "SELECT *"
		xSql = xSql & "  FROM M_食材在庫情報_卸"
		xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCd")
		xSql = xSql & "   AND 在庫管理区分1 <> 0"
	Else
		xSql = ""
		xSql = xSql & "SELECT *"
		xSql = xSql & "  FROM M_食材在庫情報_卸"
		xSql = xSql & " WHERE 業者CD = " & Session("wk_ComCd")
		xSql = xSql & "   AND 在庫管理区分1 <> 0"
	End If
	
	Select Case cfMkArraySearchData(xSql, apintTotalData, apstrTblData, True)
		Case SQL_DATA_NONE
			apintDefault_ErrCd = 1
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetData(common.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintDefault_ErrCd = 99
			Exit Function
	End Select
	
	'企業別設定取得
	If apintComType = CON_SIIRE Then
		If apintEigyoshoCd <> "0" Then
			xSql = ""
			xSql = xSql & "SELECT M_仕入先営業所設定.仕入先CD"
			xSql = xSql & "		, M_仕入先営業所設定.営業所CD"
			xSql = xSql & "		, M_仕入先営業所設定.企業CD"
			xSql = xSql & "		, ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.基準日区分,0)"
			xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.送信先ﾒｰﾙｱﾄﾞﾚｽ,'')"
			xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.送信先ﾒｰﾙｱﾄﾞﾚｽ2,'')"
			xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.ﾒｰﾙ送信時間,'')"
			xSql = xSql & "     , M_企業.企業略称"
			xSql = xSql & "  FROM ( SELECT *"
			xSql = xSql & "			  FROM M_取引設定"
			xSql = xSql & "			 WHERE 卸在庫管理使用区分 = 1"
			xSql = xSql & "		  ) M_取引設定"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "		  ( SELECT 仕入先CD"
			xSql = xSql & "				 , 営業所CD"
			xSql = xSql & "				 , 企業CD"
			xSql = xSql & "			  FROM M_仕入先営業所設定"
			xSql = xSql & "		  GROUP BY 仕入先CD"
			xSql = xSql & "				 , 営業所CD"
			xSql = xSql & "				 , 企業CD"
			xSql = xSql & "		  ) M_仕入先営業所設定"
			xSql = xSql & "	   ON M_取引設定.仕入先CD = M_仕入先営業所設定.仕入先CD"
			xSql = xSql & "	  AND M_取引設定.企業CD = M_仕入先営業所設定.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "		  M_卸在庫警告ﾒｰﾙ送信設定"
			xSql = xSql & "	   ON M_仕入先営業所設定.仕入先CD = M_卸在庫警告ﾒｰﾙ送信設定.仕入先CD"
			xSql = xSql & "	  AND M_仕入先営業所設定.営業所CD = M_卸在庫警告ﾒｰﾙ送信設定.営業所CD"
			xSql = xSql & "	  AND M_仕入先営業所設定.企業CD = M_卸在庫警告ﾒｰﾙ送信設定.企業CD"
		Else
			xSql = ""
			xSql = xSql & "SELECT M_取引設定.仕入先CD"
			xSql = xSql & "		, 0"
			xSql = xSql & "		, M_取引設定.企業CD"
			xSql = xSql & "		, ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.基準日区分,0)"
			xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.送信先ﾒｰﾙｱﾄﾞﾚｽ,'')"
			xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.送信先ﾒｰﾙｱﾄﾞﾚｽ2,'')"
			xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.ﾒｰﾙ送信時間,'')"
			xSql = xSql & "     , M_企業.企業略称"
			xSql = xSql & "  FROM ( SELECT *"
			xSql = xSql & "			  FROM M_取引設定"
			xSql = xSql & "			 WHERE 卸在庫管理使用区分 = 1"
			xSql = xSql & "		  ) M_取引設定"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "		  M_卸在庫警告ﾒｰﾙ送信設定"
			xSql = xSql & "	   ON M_取引設定.仕入先CD = M_卸在庫警告ﾒｰﾙ送信設定.仕入先CD"
			xSql = xSql & "	  AND M_取引設定.企業CD = M_卸在庫警告ﾒｰﾙ送信設定.企業CD"
			xSql = xSql & "	  AND M_卸在庫警告ﾒｰﾙ送信設定.営業所CD = 0"
		End If
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "		  M_企業"
		xSql = xSql & "	   ON M_取引設定.企業CD = M_企業.企業CD"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "		  ( SELECT 業者CD"
		xSql = xSql & "			  FROM M_食材在庫情報_卸"
		xSql = xSql & "			 WHERE 在庫管理区分1 = 1"
		xSql = xSql & "		  GROUP BY 業者CD"
		xSql = xSql & "		  ) M_食材在庫情報_卸"
		xSql = xSql & "	   ON M_取引設定.仕入先CD = M_食材在庫情報_卸.業者CD"
		If apintEigyoshoCd <> "0" Then
			xSql = xSql & " WHERE M_仕入先営業所設定.仕入先CD = " & Session("wk_ComCd")
			xSql = xSql & "	  AND M_仕入先営業所設定.営業所CD = " & apintEigyoshoCd
		Else
			xSql = xSql & " WHERE M_取引設定.仕入先CD = " & Session("wk_ComCd")
		End If
		Select Case cfMkArraySearchData(xSql, apintTotalData, apstrSubData, True)
			Case SQL_SUCCESS
				For xIdx = 0 To apintTotalData - 1
					If apstrSubData(P_MEISAI_MAILADDRESS1,xIdx) <> "" Then
						apintExistFlg = 0
						Exit For
					End If
				next
			Case SQL_DATA_NONE
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetData(common.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				apintDefault_ErrCd = 99
				Exit Function
		End Select
	End If
	
	'警告ﾒｰﾙ送信設定取得
	If apintComType = CON_SIIRE and apintEigyoshoCd = "0" Then
		xSql = ""
		xSql = xSql & "SELECT M_卸在庫警告ﾒｰﾙ送信設定.仕入先CD"
		xSql = xSql & "		, M_卸在庫警告ﾒｰﾙ送信設定.営業所CD"
		xSql = xSql & "		, M_卸在庫警告ﾒｰﾙ送信設定.企業CD"
		xSql = xSql & "		, ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.基準日区分,0)"
		xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.送信先ﾒｰﾙｱﾄﾞﾚｽ,'')"
		xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.送信先ﾒｰﾙｱﾄﾞﾚｽ2,'')"
		xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.ﾒｰﾙ送信時間,'')"
		xSql = xSql & "	 FROM M_卸在庫警告ﾒｰﾙ送信設定"
		xSql = xSql & " WHERE M_卸在庫警告ﾒｰﾙ送信設定.仕入先CD = " & Session("wk_ComCd")
		xSql = xSql & "	  AND M_卸在庫警告ﾒｰﾙ送信設定.営業所CD = 0"
		xSql = xSql & "	  AND M_卸在庫警告ﾒｰﾙ送信設定.企業CD = 0"
	Else
		If apintComType = CON_HONBU Then
			xSql = ""
			xSql = xSql & "SELECT M_卸在庫警告ﾒｰﾙ送信設定.仕入先CD"
			xSql = xSql & "		, M_卸在庫警告ﾒｰﾙ送信設定.営業所CD"
			xSql = xSql & "		, M_卸在庫警告ﾒｰﾙ送信設定.企業CD"
			xSql = xSql & "		, ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.基準日区分,0)"
			xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.送信先ﾒｰﾙｱﾄﾞﾚｽ,'')"
			xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.送信先ﾒｰﾙｱﾄﾞﾚｽ2,'')"
			xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.ﾒｰﾙ送信時間,'')"
			xSql = xSql & "  FROM M_卸在庫警告ﾒｰﾙ送信設定"
			xSql = xSql & " WHERE M_卸在庫警告ﾒｰﾙ送信設定.企業CD = " & Session("wk_ComCd")
			xSql = xSql & "	  AND M_卸在庫警告ﾒｰﾙ送信設定.仕入先CD = 0"
			xSql = xSql & "	  AND M_卸在庫警告ﾒｰﾙ送信設定.営業所CD = 0"
		Else
			xSql = ""
			xSql = xSql & "SELECT M_仕入先営業所.仕入先CD"
			xSql = xSql & "		, M_仕入先営業所.営業所CD"
			xSql = xSql & "		, M_卸在庫警告ﾒｰﾙ送信設定.企業CD"
			xSql = xSql & "		, ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.基準日区分,0)"
			xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.送信先ﾒｰﾙｱﾄﾞﾚｽ,'')"
			xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.送信先ﾒｰﾙｱﾄﾞﾚｽ2,'')"
			xSql = xSql & "     , ISNULL(M_卸在庫警告ﾒｰﾙ送信設定.ﾒｰﾙ送信時間,'')"
			xSql = xSql & "     , M_仕入先営業所.営業所名称"
			xSql = xSql & "	 FROM M_仕入先営業所"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "	      M_卸在庫警告ﾒｰﾙ送信設定"
			xSql = xSql & "	   ON M_仕入先営業所.仕入先CD = M_卸在庫警告ﾒｰﾙ送信設定.仕入先CD"
			xSql = xSql & "	  AND M_仕入先営業所.営業所CD = M_卸在庫警告ﾒｰﾙ送信設定.営業所CD"
			xSql = xSql & "	  AND M_卸在庫警告ﾒｰﾙ送信設定.企業CD = 0"
			xSql = xSql & " WHERE M_仕入先営業所.仕入先CD = " & Session("wk_ComCd")
			xSql = xSql & "	  AND M_仕入先営業所.営業所CD = " & apintEigyoshoCd
		End If
	End If
	
	Select Case cfMkArraySearchData(xSql, apintMainData, apstrTblData, True)
		Case SQL_SUCCESS
			If apstrTblData(P_MEISAI_MAILADDRESS1,0) <> "" Then
				apintExistFlg = 0
			End If
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetData(common.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintDefault_ErrCd = 99
			Exit Function
	End Select
	
	'正常終了
	afGetData = True
	
End Function
%>
