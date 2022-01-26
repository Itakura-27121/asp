<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴　　　  : 2011/06/02 Rev 11.6.2 新規作成  by 佐藤
'*			　		: Rev 11.8.10 画面遷移処理追加 by 田坂
'*			　　	: Rev 12.11.16 iOS6,Android4対応 by 高木
'*                  : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                  : Rev 22.1.19 No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 井上
'************************************************************************
'************************************************************************
' 変数宣言
'************************************************************************
Dim aplngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim apstrSysDate				'ｼｽﾃﾑ日付
Dim apstrKessanD				'決算日
Dim apstrKessanM				'決算月
Dim apstrBaseDate				'月度開始日

Dim apintKbn					'店舗区分（0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR）
Dim apstrGetudo					'月度
Dim apintGyitaiCd				'業態ｺｰﾄﾞ

'ﾄﾞﾘﾙﾀﾞｳﾝ用項目
Dim apstrCookieCount
Dim apstrDispCount
Dim apstrSeniMotoURL
Dim apstrBackURL                '自画面URL
Dim apintKensakuFlg				'検索実行ﾌﾗｸﾞ(0:検索しない/1:検索実行する)

Const P_CON_RDOLIST_TENPOMEISAI = "1"
Const P_CON_RDOLIST_KEI			= "2"

Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.6.16 新規作成 by 佐藤
'************************************************************************

	'検索条件を設定
	apstrBackURL = "../" & SESSION("PROCID") & "/default.asp"
	Call asSetSearchItem()

	'HTML作成
	if apintKbn = "1" then
		'本部ログイン時
		call asMakehtml_Kensaku
	else
		'店舗ログイン時
		call asMakeHTMLForTenpo
	end if

%>
	<!-- 画面遷移用隠し項目 -->
	<input type="hidden" id="hidselTaisyoY">
	<input type="hidden" id="hidselTaisyoM">
<%
	
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名      : function afGetHiduke() 
'*  機能概要    : 決算日取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: Rev 11.6.16 新規作成 by 佐藤
'*			　  : Rev 11.8.10 画面遷移処理追加 by 田坂
'************************************************************************
	Dim xstrSql				'SQL文字列
	Dim xintKensu				'件数
	Dim xstrData()				'決算ﾃﾞｰﾀ
    Dim xTemp
	
	'SVRﾕｰｻﾞは店舗ｺｰﾄﾞは「本部」
	if apintFcKbn = 3 then
		apintKbn = 1
	else
		
		'店舗ｺｰﾄﾞが本部か店舗か判断	
		xstrSql = "SELECT 店舗区分,業態CD FROM M_店舗" & _
				   " WHERE 店舗CD=" & aplngTenpoCd & " and 企業CD = " & aplngKigyoCd 
 
		select case cfMkArraySearchData(xstrSql,xintKensu,xstrData,false)
		case SQL_NG
		'ｴﾗｰ
			apintErrFlg = SQL_NG
			call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			exit function
		case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrFlg = 2
			exit function
		case SQL_SUCCESS
			apintKbn	= xstrData(0,0)
			apintGyitaiCd = xstrData(1,0)
		end select		
		
	end if
	
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrSysDate=left(cfSetDatetime(),10)
	
	xstrSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aplngKigyoCd
	select case cfMkArraySearchData(xstrSql,xintKensu,xstrData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xstrSql, "Error",apstrPGID)
		agintError = SQL_NG
		exit function
	end select

	'月度を検索
	call csGetGetudo(apstrSysDate,xstrData(0,0),xstrData(1,0),apstrGetudo)	'月度取得
	call csGetGetudoDate(apstrGetudo,xstrData(0,0),xstrData(1,0),apstrBaseDate,xTemp) '月度開始日取得

	
	afGetHiduke = true

End function
%>

<%
Sub asMakehtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asMakehtml_Kensaku() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 11.6.16 新規作成 by 佐藤
'*			  　: Rev 11.8.10 画面遷移処理追加 by 田坂
'*            　: Rev 12.5.11 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*			　　: Rev 12.11.16 iOS6,Android4対応 by 高木
'*			　　: Rev 22.1.19 No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 井上
'************************************************************************
Dim xIdx

Dim xSql
Dim xintTemp
Dim xstrTemp()
Dim xstrGatsudo

Dim xKigyoNm


	
%>
<!--HTML本文開始 -->

<div id="divKensaku" style="width:940px;">
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self">

<!--検索条件ヘッダ-->
  <div class="divKensakuFrame">

	<table width="100%">
	<tr><td>

	<!--検索条件ヘッダ -->
	<table class="tbl_radius tbl_shadow tbl_border tbl_Kensaku" id="idKensaku">
	<colgroup>
		<col width="120px" />
		<col width="440px" />
		<col width="75px" />
		<col width="350px" />
	</colgroup>
		<!-- 対象期間 -->	    
		<tr>
			<td class="common_search_cell_header">対象期間</td>
			<td class="cell_field">
			
				<% '管理者の場合はテキストボックス%>
				<% if Trim(CStr(Session("ComType"))) = 1 then %>
					<input type="text" class="txtNum4" id="selTaisyoY" name="selTaisyoY" value='<%=datepart("yyyy",apstrSysDate)%>' 
					maxlength="4">
				<%else%>
					<select size="1" id="selTaisyoY" name="selTaisyoY" class="selNum4">
					<% for xIdx = datepart("yyyy",apstrSysDate)- URIAGE_YEARRANGE_PREV to  datepart("yyyy",apstrSysDate)	%>
						<% if ( xIdx = datepart("yyyy",apstrGetudo)) then	%>
							<option value='<%=xIdx%>' selected><%=xIdx%></option>
						<%else%>
							<option value='<%=xIdx%>'><%=xIdx%></option>
						<% end if %>		
					<% next %>
					</select> 
				<% end if %>		
				 年
				 <select size='1' id="selTaisyoM" name='selTaisyoM' class="selNum2">
					<% for xIdx = 1 to 12	%>
						<% if (xIdx = datepart("m",apstrGetudo)) then %>
							<option value='<%=xIdx%>' selected><%=xIdx%></option>
						<%else%>
							<option value='<%=xIdx%>'><%=xIdx%></option>
						<% end if %>		
					<% next %>
				</select> 月 ～ 12ヶ月				
						
			</td>
					
			<td colspan="2" rowspan='9' class="cell_nomargin cell_nopadding cell_field">
			<% if (apintFcKbn = 0) or (apintFcKbn = 3) then %>
					
				<% call asMakeHTML_Kbn() %>
				<input type="hidden" name="selKigyoList" value="<% = aplngKigyoCd %>">
						
			<% else %>
					
				<% if apintFcKbn = 1 then	
					'FCｻﾞｰ
						xKigyoNm = "企業名(R)"
					elseIf apintFcKbn = 2 then	
					'FCｼﾞｰ
						xKigyoNm = "企業名(E)"
					end if
				 %>
						 		
				<table width="424px" height="28px">
					<colgroup>
						 <col width="75px" />
						 <col />
					</colgroup>
					<tr>
						<td class='common_search_cell_header'><% = xKigyoNm %></td>
						<td class='cell_field'>
						<select id="idKigyoSelector" name="selKigyoList" class="sel_100per"></select>
						</td>
					</tr>
				</table>			
					
				<% call asMakeHTML_Kbn() %>
			<% end if %>
					
			</td>
					
		</tr>
		<!-- ﾒﾆｭｰｸﾞﾙｰﾌﾟ -->	    
		<tr>
			<td class="common_search_cell_header">ﾒﾆｭｰｸﾞﾙｰﾌﾟ</td>
			<td class="cell_field">
				<select id="idMenuGroupSelector" name="selMenuGrpList" class="sel_100per">
				</select>
				<input type="hidden" id="idSelect_MenuGroup_FlagNoSelect" name="Select_MenuGroup_FlagNoSelect" value="1">
			</td>
		</tr>
		<!-- ﾒﾆｭｰ部門ｺｰﾄﾞ -->	
		<tr>
			<td class="common_search_cell_header">ﾒﾆｭｰ部門ｺｰﾄﾞ</td>
			<td class="cell_field">
		    	<input type="text" class="txtNum4 ClearTarget" id="txtMenuBmnCode_From" name="txtMenuBmnCode_From" value="" maxlength="4">&nbsp;&nbsp;～&nbsp;
		    	<input type="text" class="txtNum4 ClearTarget txtDisabled" id="txtMenuBmnCode_To" name="txtMenuBmnCode_To" value="" maxlength="4" disabled>
				<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuBmnCode" id="rdoMenuBmnCode_1" value="1" onclick='asMenuCdChange(0,"txtMenuBmnCode_To")'>
				<label for="rdoMenuBmnCode_1">値指定</label>
				<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuBmnCode" id="rdoMenuBmnCode_2" value="2" onclick='asMenuCdChange(1,"txtMenuBmnCode_To")' checked>
				<label for="rdoMenuBmnCode_2">範囲指定</label>

			</td>
		</tr>
		<!-- ﾒﾆｭｰ部門名称 -->	    
		<tr>
			<td class="common_search_cell_header">ﾒﾆｭｰ部門名称</td>
			<td class="cell_field">
		    	<input type="text" class="txt_left ClearTarget" id="txtMenuBmnName" name="txtMenuBmnName" value="" maxlength="20"><br>
				<input type="radio" name="rdoMenuBmnName" id="rdoMenuBmnName_1" value="1" checked>
				<label for="rdoMenuBmnName_1">曖昧</label>
				<input type="radio" name="rdoMenuBmnName" id="rdoMenuBmnName_2" value="2">
				<label for="rdoMenuBmnName_2">完全一致</label>
				<input type="radio" name="rdoMenuBmnName" id="rdoMenuBmnName_3" value="3">
				<label for="rdoMenuBmnName_3">前方一致</label>
				<input type="radio" name="rdoMenuBmnName" id="rdoMenuBmnName_4" value="4">
				<label for="rdoMenuBmnName_4">後方一致</label>
			</td>
		</tr>		
		<!-- ﾒﾆｭｰｺｰﾄﾞ -->	    
		<tr>
			<td class="common_search_cell_header">ﾒﾆｭｰｺｰﾄﾞ</td>
			<td class="cell_field">
		    	<input type="text" class="txt_left ClearTarget" id="txtMenuCode_From" name="txtMenuCode_From" value="" maxlength="14">&nbsp;&nbsp;～&nbsp;
		    	<input type="text" class="txt_left ClearTarget txtDisabled " id="txtMenuCode_To" name="txtMenuCode_To" value="" maxlength="14" disabled><br>
				<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuCode" id="rdoMenuCode_1" value="1" onclick='asMenuCdChange(0,"txtMenuCode_To")'>
				<label for="rdoMenuCode_1">値指定</label>
				<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuCode" id="rdoMenuCode_2" value="2" onclick='asMenuCdChange(1,"txtMenuCode_To")' checked>
				<label for="rdoMenuCode_2">範囲指定</label>

			</td>
		</tr>	    
		<!-- ﾒﾆｭｰ名称 -->	    
		<tr>
			<td class="common_search_cell_header">ﾒﾆｭｰ名称</td>
			<td class="cell_field">
		    	<input type="text" class="txt_left ClearTarget" id="txtMenuName" name="txtMenuName" value="" maxlength="20"><br>
				<input type="radio" name="rdoMenuName" id="rdoMenuName_1" value="1" checked>
				<label for="rdoMenuName_1">曖昧</label>
				<input type="radio" name="rdoMenuName" id="rdoMenuName_2" value="2">
				<label for="rdoMenuName_2">完全一致</label>
				<input type="radio" name="rdoMenuName" id="rdoMenuName_3" value="3">
				<label for="rdoMenuName_3">前方一致</label>
				<input type="radio" name="rdoMenuName" id="rdoMenuName_4" value="4">
				<label for="rdoMenuName_4">後方一致</label>
			</td>
		</tr>	    
		<!-- 出力単位 -->	    
		<tr>
			<td class="common_search_cell_header">出力単位</td>
			<td class="cell_field">
		    	<input type="checkbox" name="chkMenuGrp" id="chkMenuGrp" value="1" checked>
				<label for="chkMenuGrp">ﾒﾆｭｰｸﾞﾙｰﾌﾟ</label>
		    	<input type="checkbox" name="chkMenuBmn" id="chkMenuBmn" value="1" checked>
				<label for="chkMenuBmn">ﾒﾆｭｰ部門</label>
		    	<input type="checkbox" name="chkMenu" id="chkMenu" value="1" checked>
				<label for="chkMenu">ﾒﾆｭｰ</label>
					
			</td>
		</tr>
		<!-- 出力区分 -->	    
		<tr>
			<td class="common_search_cell_header" rowspan="2">出力区分</td>
			<td class="cell_field">
				<input type='radio' value='1' name='rdoJoken' id='rdoJoken_1' checked>
				<label for='rdoJoken_1'>金額</label>&nbsp;&nbsp;
				<input type='radio' value='2' name='rdoJoken' id='rdoJoken_2'>
				<label for='rdoJoken_2'>数量</label><br>
			</td>
		</tr>	    
	    		    
		<!-- 出力区分 -->	    
		<tr>
			<td class="cell_field">
				<input type='radio' value='1' name='rdoTenpoTani' id='rdoTenpoTani_1' onclick='asKbnChange(0)' checked>
				<label for='rdoTenpoTani_1'>地区別</label>&nbsp;
				<input type='radio' value='2' name='rdoTenpoTani' id='rdoTenpoTani_2' onclick='asKbnChange(1)'>
				<label for='rdoTenpoTani_2'>業態別</label>&nbsp;
				<input type='radio' value='3' name='rdoTenpoTani' id='rdoTenpoTani_3' onclick='asKbnChange(2)'>
				<label for='rdoTenpoTani_3'>店舗別</label>&nbsp;
				<input type='radio' value='4' name='rdoTenpoTani' id='rdoTenpoTani_4' onclick='asKbnChange(3)'>
				<label for='rdoTenpoTani_4'>総合計</label>
			</td>
		</tr>	      

	</table>

	</td></tr>
	<tr><td>

	<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<table width="100%">
		<tr>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
				     onclick="frmKensaku.reset();asjLoadCookie('<%=apintKbn%>');" />
			</td>
		</tr>
	</table>

	</td></tr>
	</table>

  </div>
		<input type="hidden" name="hidKigyoCd" value="<% = aplngKigyoCd %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = apintKbn %>">
		<input type="hidden" name="hidSentakuKbn" value="1">
		<input type="hidden" name="hidSelKigyo">
		<input type="hidden" name="hidselMeisaiTenpo" value="<%=aplngTenpoCd%>">
		<input type="hidden" name="hidBaseDate" value="<%=apstrBaseDate%>">
		
<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">

	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrBaseDate%>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd" value="<%= aplngTenpoCd%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"        value="idFrmKensaku">

<%
		'画面遷移用hidden項目
		Call csMoveDisp_hiddenHtml(apstrDispCount,apstrCookieCount,"",apstrBackURL,apstrSeniMotoURL,apintKensakuFlg) 

		'セッションチェック用hidden項目
		Call csSessionCheck_hiddenHtml()
%>
	</form>
</div>
<%
'
End Sub
%>
<%
Sub asMakeHTML_Kbn()
'************************************************************************
'*  関数名      : Sub asMakeHTML_Kbn() 
'*  機能概要    : HTML文作成
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: Rev 11.6.16 新規作成 by 佐藤
'*			　　: Rev 12.11.16 iOS6,Android4対応 by 高木
'*			　　: Rev 22.1.19 No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 井上
'************************************************************************
Dim xWidth
Dim xHeight
Dim xTdHeight
Dim xSize
Dim xTenpoSize

Dim xSampText

    xWidth = "424px"
	xHeight = "100%"
	xTdHeight = "85%"

    if (apintFcKbn = 0) or (apintFcKbn = 3) then
        xSize = "14"
        xTenpoSize = "16"
    else
        xSize = "13"
        xTenpoSize = "15"
    end if

%>
	<!-- ■ 地区別 ■ -->
	<div id="areaTiku" style="display:block;" class="areaOutputKbn">
		<table width="<%=xWidth%>" height="<%=xHeight%>">
			<colgroup>
				<col width="75px" />
				<col />
			 </colgroup>
			<!-- 地区名称 -->
			<tr height="<%=xTdHeight%>">
				<td class="common_search_cell_header cell_select_header" rowspan='2'>
					地区名<%=xSampText%>
				</td>
				<td class="cell_field cell_select_field">
					<select id="idChikuSelector" name="selChiku" class="sel_100per" size="<%=xSize%>" multiple disabled>
					</select>
					<input type="hidden" id="idSelect_Chiku_FlagNoSelect" name="Select_Chiku_FlagNoSelect" value="1">
				</td>							
									
			</tr>
			<!-- 条件 -->
			<tr>
				<td class='cell_field' nowrap>
			 		<input type='radio' value='1' name='rdoListTiku' id='rdoListTiku_1'>
			 	    <label for='rdoListTiku_1'>店舗明細</label>
			 		<input type='radio' value='2' name='rdoListTiku' id='rdoListTiku_2' checked>
			 	    <label for='rdoListTiku_2'>地区計</label>
			   </td>
			</tr>
		</table> 
	</div>	
						
	<!-- ■ 業態別 ■ -->
	<div id="areaGyotai" style="display:none" class="areaOutputKbn">
		<table width="<%=xWidth%>" height="<%=xHeight%>">
			<colgroup>
				<col width="75px" />
				<col />
			</colgroup>
			<!-- 業態名称 -->
			<tr height="<%=xTdHeight%>">
				<td class="common_search_cell_header cell_select_header" rowspan='2'>
					業態名
				</td>
				<td class="cell_field cell_select_field">
					<select id="idGyotaiSelector" name="selGyotai" class="sel_100per" size="<%=xSize%>" multiple>
					</select>
					<input type="hidden" id="idSelect_Gyotai_FlagNoSelect" name="Select_Gyotai_FlagNoSelect" value="1">
				</td>							
			</tr>
			<!-- 条件 -->
			<tr>
				<td class='cell_field' nowrap>
		 			<input type='radio' value='1' name='rdoListGyotai' id='rdoListGyotai_1' checked>
		 			<label for='rdoListGyotai_1'>店舗明細</label>
		 			<input type='radio' value='2' name='rdoListGyotai' id='rdoListGyotai_2'>
		 			<label for='rdoListGyotai_2'>業態計</label>
				</td>
	   		</tr>
		</table>  
	</div>
	
	<!-- ■ 店舗別 ■ -->
	<div id="areaTenpo" style="display:none" class="areaOutputKbn">
		<table width="<%=xWidth%>" height="<%=xHeight%>">
			<colgroup>
				<col width="75px" />
				<col />
			</colgroup>
			<tr height="<%=xTdHeight%>">
				<td class="cell_header_search cell_select_header TenpoSearchAreaOpener">
					店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
				</td>
				<td class="cell_field cell_select_field">
					<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="<%=xTenpoSize%>" multiple>
					</select>
					<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
					<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
					<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">

				</td>
			</tr>
		</table>
	</div>

<%
End Sub
%>
<%
Sub asMakeHTMLForTenpo()
'************************************************************************
'*  関数名      : Sub asMakeHTMLForTenpo() 
'*  機能概要    : HTML文作成(店舗ログイン時)
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: Rev 11.6.16 新規作成 by 佐藤
'*			  　: Rev 11.8.10 画面遷移処理追加 by 田坂
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
Dim xIdx

%>
<!--HTML本文開始-->
<div id="divKensaku" class="divKensaku" style="width:850px;">

<form name="frmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self">

<!--検索条件ヘッダ-->
  <div class="divKensakuFrame">

	<table width="100%">
	<tr><td>

	<!--検索条件ヘッダ-->
	<table class="tbl_radius tbl_shadow tbl_border tbl_Kensaku" width="100%">
	<colgroup>
		<col width="90px" />
		<col />
	</colgroup>
		<!-- 対象期間 -->	    
		<tr>
			<td class="common_search_cell_header">対象期間</td>
			<td class="cell_field">

				<% '管理者の場合はテキストボックス%>
				<% if Trim(CStr(Session("ComType"))) = 1 then %>
					<input type="text" class="txtNum4" id="selTaisyoY" name="selTaisyoY" value='<%=datepart("yyyy",apstrSysDate)%>' 
					maxlength="4">
				<%else%>
					<select size="1" id="selTaisyoY" name="selTaisyoY" class="selNum4">
					<% for xIdx = datepart("yyyy",apstrSysDate)- URIAGE_YEARRANGE_PREV to  datepart("yyyy",apstrSysDate)	%>
						<% if ( xIdx = datepart("yyyy",apstrGetudo)) then	%>
							<option value='<%=xIdx%>' selected><%=xIdx%></option>
						<%else%>
							<option value='<%=xIdx%>'><%=xIdx%></option>
						<% end if %>		
					<% next %>
					</select> 
				<% end if %>
				 年
				 <select size='1' id="selTaisyoM" name='selTaisyoM' class="selNum2">
					<% for xIdx = 1 to 12	%>
						<% if (xIdx = datepart("m",apstrGetudo)) then %>
							<option value='<%=xIdx%>' selected><%=xIdx%></option>
						<%else%>
							<option value='<%=xIdx%>'><%=xIdx%></option>
						<% end if %>		
					<% next %>
				</select> 月 ～ 12ヶ月				
							
			</td>
					
		</tr>
		<!-- ﾒﾆｭｰｸﾞﾙｰﾌﾟ -->	    
		<tr>
			<td class="common_search_cell_header">ﾒﾆｭｰｸﾞﾙｰﾌﾟ</td>
			<td class="cell_field">
				<select id="idMenuGroupSelector" name="selMenuGrpList" class="sel_100per">
				</select>
				<input type="hidden" id="idSelect_MenuGroup_FlagNoSelect" name="Select_MenuGroup_FlagNoSelect" value="1">
			</td>
		</tr>
		<!-- ﾒﾆｭｰ部門ｺｰﾄﾞ -->	
		<tr>
			<td class="common_search_cell_header">ﾒﾆｭｰ部門ｺｰﾄﾞ</td>
			<td class="cell_field">
		    	<input type="text" class="txtNum4 ClearTarget" id="txtMenuBmnCode_From" name="txtMenuBmnCode_From" value="" maxlength="4">&nbsp;&nbsp;～&nbsp;
		    	<input type="text" class="txtNum4 ClearTarget txtDisabled" id="txtMenuBmnCode_To" name="txtMenuBmnCode_To" value="" maxlength="4" disabled>
				<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuBmnCode" id="rdoMenuBmnCode_1" value="1" onclick='asMenuCdChange(0,"txtMenuBmnCode_To")'>
				<label for="rdoMenuBmnCode_1">値指定</label>
				<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuBmnCode" id="rdoMenuBmnCode_2" value="2" onclick='asMenuCdChange(1,"txtMenuBmnCode_To")' checked>
				<label for="rdoMenuBmnCode_2">範囲指定</label>

			</td>
		</tr>
		<!-- ﾒﾆｭｰ部門名称 -->	    
		<tr>
			<td class="common_search_cell_header">ﾒﾆｭｰ部門名称</td>
			<td class="cell_field">
		    	<input type="text" class="txt_left ClearTarget" id="txtMenuBmnName" name="txtMenuBmnName" value="" maxlength="20"><br>
				<input type="radio" name="rdoMenuBmnName" id="rdoMenuBmnName_1" value="1" checked>
				<label for="rdoMenuBmnName_1">曖昧</label>
				<input type="radio" name="rdoMenuBmnName" id="rdoMenuBmnName_2" value="2">
				<label for="rdoMenuBmnName_2">完全一致</label>
				<input type="radio" name="rdoMenuBmnName" id="rdoMenuBmnName_3" value="3">
				<label for="rdoMenuBmnName_3">前方一致</label>
				<input type="radio" name="rdoMenuBmnName" id="rdoMenuBmnName_4" value="4">
				<label for="rdoMenuBmnName_4">後方一致</label>
			</td>
		</tr>		
		
		<!-- ﾒﾆｭｰｺｰﾄﾞ -->	    
		<tr>
			<td class="common_search_cell_header">ﾒﾆｭｰｺｰﾄﾞ</td>
			<td class="cell_field">
		    	<input type="text" class="txtNum8 ClearTarget" id="txtMenuCode_From" name="txtMenuCode_From" value="" maxlength="14">&nbsp;&nbsp;～&nbsp;
		    	<input type="text" class="txtNum8 ClearTarget txtDisabled " id="txtMenuCode_To" name="txtMenuCode_To" value="" maxlength="14" disabled>
				<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuCode" id="rdoMenuCode_1" value="1" onclick='asMenuCdChange(0,"txtMenuCode_To")'>
				<label for="rdoMenuCode_1">値指定</label>
				<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuCode" id="rdoMenuCode_2" value="2" onclick='asMenuCdChange(1,"txtMenuCode_To")' checked>
				<label for="rdoMenuCode_2">範囲指定</label>

			</td>
		</tr>	    
		<!-- ﾒﾆｭｰ名称 -->	    
		<tr>
			<td class="common_search_cell_header">ﾒﾆｭｰ名称</td>
			<td class="cell_field">
		    	<input type="text" class="txt_left ClearTarget" id="txtMenuName" name="txtMenuName" value="" maxlength="20"><br>
				<input type="radio" name="rdoMenuName" id="rdoMenuName_1" value="1" checked>
				<label for="rdoMenuName_1">曖昧</label>
				<input type="radio" name="rdoMenuName" id="rdoMenuName_2" value="2">
				<label for="rdoMenuName_2">完全一致</label>
				<input type="radio" name="rdoMenuName" id="rdoMenuName_3" value="3">
				<label for="rdoMenuName_3">前方一致</label>
				<input type="radio" name="rdoMenuName" id="rdoMenuName_4" value="4">
				<label for="rdoMenuName_4">後方一致</label>
			</td>
		</tr>	    
		<!-- 出力単位 -->	    
		<tr>
			<td class="common_search_cell_header">出力単位</td>
			<td class="cell_field">
		    	<input type="checkbox" name="chkMenuGrp" id="chkMenuGrp" value="1" checked>
				<label for="chkMenuGrp">ﾒﾆｭｰｸﾞﾙｰﾌﾟ</label>
		    	<input type="checkbox" name="chkMenuBmn" id="chkMenuBmn" value="1" checked>
				<label for="chkMenuBmn">ﾒﾆｭｰ部門</label>
		    	<input type="checkbox" name="chkMenu" id="chkMenu" value="1" checked>
				<label for="chkMenu">ﾒﾆｭｰ</label>
					
			</td>
		</tr>
		<!-- 出力区分 -->	    
		<tr>
			<td class="common_search_cell_header" rowspan="2">出力区分</td>
			<td class="cell_field">
				<input type='radio' value='1' name='rdoJoken' id='rdoJoken_1' checked>
				<label for='rdoJoken_1'>金額</label>&nbsp;&nbsp;
				<input type='radio' value='2' name='rdoJoken' id='rdoJoken_2'>
				<label for='rdoJoken_2'>数量</label><br>
			</td>
		</tr>	    
      

	</table>

	</td></tr>
	<tr><td>

	<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<table width="100%">
		<tr>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
				     onclick="frmKensaku.reset();asjLoadCookie('<%=apintKbn%>');" />
			</td>
		</tr>
	</table>

		<input type="hidden" name="hidKigyoCd" value="<% = aplngKigyoCd %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = apintKbn %>">
		<input type="hidden" name="hidSentakuKbn" value="1">
		<input type="hidden" name="hidSelKigyo">
		<input type="hidden" name="hidselMeisaiTenpo" value="<%=aplngTenpoCd%>">
		<input type="hidden" name="selKigyoList" value="<% = aplngKigyoCd %>">
		<input type="hidden" name="selTenpo" 
		       value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">

		<input type="hidden" name="rdoTenpoTani" value="3">
		<input type="hidden" name="rdoList" value="<%=P_CON_RDOLIST_TENPOMEISAI%>">
		<input type="hidden" name="hidBaseDate" value="<%=apstrBaseDate%>">

		<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
		<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
		<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
		<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
		<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrBaseDate%>">
		<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd" value="<%= aplngTenpoCd%>">
		<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"        value="idFrmKensaku">

		<!-- PDF帳票設定用 -->
		<input type="hidden" name="hidPage">
		<input type="hidden" name="hidDate">
		<input type="hidden" name="hidTime">

<%
		'画面遷移用hidden項目
		Call csMoveDisp_hiddenHtml(apstrDispCount,apstrCookieCount,"",apstrBackURL,apstrSeniMotoURL,apintKensakuFlg) 

		'セッションチェック用hidden項目
		Call csSessionCheck_hiddenHtml()
%>

	</td></tr>
	</table>

  </div>

	</form>
 </div>
<%
End Sub

Sub asSetSearchItem()
'************************************************************************
'*  関数名      : Sub asSetSearchItem() 
'*  機能概要    : 検索条件設定(画面遷移時)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.8.10 画面遷移処理追加 by 田坂
'************************************************************************
Dim xArr
Dim xBackFlg
Dim xBackURL

	'遷移回数取得
	Call cfMoveCount(apstrCookieCount, apstrDispCount)
	
	'戻りフラグ取得
	if request("hidBackflg") <> "" then
	    xBackFlg = request("hidBackflg")
	else
	    xBackFlg = 0
	end if
	
	'戻り先URL初期化
	xBackURL = ""
	
	'遷移回数が1回以上(遷移している場合)は、検索用Cookieから設定値を取得する
	If request("hidDispCount") <> "" Then
		'cookieより値取得
		Call cfGetCookieDdown(xBackFlg,apstrCookieCount,apstrDispCount,xArr)
		
		xBackURL = xArr("hidSeniMot")		  '遷移元URL設定

		'検索実行ﾌﾗｸﾞ
		apintKensakuFlg = xArr("nextSearchExecuteFlg")
		
%>
		<script type="text/javascript">
		$(function(){

			//対象期間
			if ("<%=xArr("selFromYear_tar630")%>"==""){
				$("#selTaisyoY").val(<%=xArr("selFromYear")%>);
				$("#selTaisyoM").val(<%=xArr("selFromMonth")%>);
			}else{
				$("#selTaisyoY").val(<%=xArr("selFromYear_tar630")%>);
				$("#selTaisyoM").val(<%=xArr("selFromMonth_tar630")%>);
			}

			//メニュー部門コードFrom
			$("#txtMenuBmnCode_From").val(<%=xArr("txtMenuBmnCode_From")%>);

			//メニュー部門コードTo
			$("#txtMenuBmnCode_To").val(<%=xArr("txtMenuBmnCode_To")%>);

			//メニュー部門コード範囲選択
			$("#rdoMenuBmnCode_" + "<%=xArr("rdoMenuBmnCode")%>").attr('checked', 'checked');
			$("input[name=rdoMenuBmnCode]:checked").click();
			
			//メニュー部門名称
			$("#txtMenuBmnName").val("<%=xArr("txtMenuBmnName")%>");

			//メニュー部門名称条件選択
			$("#rdoMenuBmnName_" + "<%=xArr("rdoMenuBmnName")%>").attr('checked', 'checked');
			$("#rdoMenuBmnName_" + "<%=xArr("rdoMenuBmnName")%>").click();
			
			//メニューコードFrom
			$("#txtMenuCode_From").val(<%=xArr("txtMenuCode_From")%>);

			//メニューコードTo
			$("#txtMenuCode_To").val(<%=xArr("txtMenuCode_To")%>);

			//メニューコード範囲選択
			$("#rdoMenuCode_" + "<%=xArr("rdoMenuCode")%>").attr('checked', 'checked');
			$("input[name=rdoMenuCode]:checked").click();
			
			//メニュー名称
			$("#txtMenuName").val("<%=xArr("txtMenuName")%>");

			//メニュー名称条件選択
			$("#rdoMenuName_" + "<%=xArr("rdoMenuName")%>").attr('checked', 'checked');
			$("#rdoMenuName_" + "<%=xArr("rdoMenuName")%>").click();
			
			//出力単位
			$("#chkMenuGrp").attr('checked', '<%=xArr("chkMenuGrp")%>' == 'true');
			$("#chkMenuBmn").attr('checked', '<%=xArr("chkMenuBmn")%>' == 'true');
			$("#chkMenu").attr('checked', '<%=xArr("chkMenu")%>' == 'true');

			//出力区分
			$("#rdoJoken_" + "<%=xArr("rdoJoken")%>").attr('checked', 'checked');
			$("#rdoJoken_" + "<%=xArr("rdoJoken")%>").click();
			$("#rdoTenpoTani_" + "<%=xArr("rdoTenpoTani")%>").attr('checked', 'checked');
			$("input[name=rdoTenpoTani]:checked").click();
			
			//地区帳票設定
			$("#rdoListChiku_" + "<%=xArr("rdoListChiku")%>").attr('checked', 'checked');
			$("#rdoListChiku_" + "<%=xArr("rdoListChiku")%>").click();

			//業態帳票設定
			$("#rdoListGyotai_" + "<%=xArr("rdoListGyotai")%>").attr('checked', 'checked');
			$("#rdoListGyotai_" + "<%=xArr("rdoListGyotai")%>").click();

		})
		</script>
		
		<!-- メニューグループセレクトボックス -->
<%		if xArr("idMenuGroupSelector") = "" Then%>
			<input type="hidden" id="idSelect_MenuGroup_InitValue"    name="Select_MenuGroup_InitValue"    value="0">
<%		else%>
			<input type="hidden" id="idSelect_MenuGroup_InitValue"    name="Select_MenuGroup_InitValue"    value="<%=xArr("idMenuGroupSelector")%>">
<%		end if%>
		<!-- 企業セレクトボックス -->
		<input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="<%=xArr("KigyoCd")%>">
		<!-- 地区セレクトボックス -->
<%		if xArr("selChikuList") = "" Then%>
			<input type="hidden" id="idSelect_Chiku_InitValue"    name="Select_Chiku_InitValue"    value="0">
<%		else%>
			<input type="hidden" id="idSelect_Chiku_InitValue"    name="Select_Chiku_InitValue"    value="<%=xArr("selChikuList")%>">
<%		end if%>
		<!-- 業態セレクトボックス -->
<%		if xArr("selChikuList") = "" Then%>
			<input type="hidden" id="idSelect_Gyotai_InitValue"    name="Select_Gyotai_InitValue"    value="0">
<%		else%>
			<input type="hidden" id="idSelect_Gyotai_InitValue"    name="Select_Gyotai_InitValue"    value="<%=xArr("selGyotaiList")%>">
<%		end if%>
		<!-- 店舗セレクトボックス -->
		<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%=xArr("TenpoCd")%>">
		<!-- 明細部店舗セレクトボックス -->
		<input type="hidden" id="hidselTenpo_meisai" value="<%=right("0000000" & xArr("MeisaiselKigyo"),8)%><%=right("000" & xArr("MeisaiselTenpo"),4)%>">

<%
	End If

	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotoURL)
	
End Sub
%>
