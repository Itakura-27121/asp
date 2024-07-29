<!-- meisai_iphone_view.asp -->
<!--#INCLUDE FILE="meisai_common_js.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : meisai_iphone_view.asp
'*  機能概要    : 明細画面のHTML
'*  備考        : 
'*  更新履歴    : Rev 12.10.22  新規作成 by tamura
'*              : Rev 14.2.14   棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*              : Rev 14.7.2   前回実行時刻の取得を追加 by 吉村
'*              : Rev 14.9.24  No.14_030 アメイズ発注量制限対応 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'*              : Rev 17.1.26  No.16_055 iOS10対応(ソフトウェアキーボード導入) by 藤本
'*              : Rev 24.7.22  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
'************************************************************************

Sub asHTMLMeisai_iphone
'************************************************************************
'*  関数名      : Sub asMeisaiHtml_iphone
'*  版数        : 005
'*  機能概要    : 明細表示(iphone)
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 12.10.22  新規作成 by tamura
'*              : Rev 14.7.2   前回実行時刻の取得を追加 by 吉村
'*              : Rev 14.9.24  No.14_030 アメイズ発注量制限対応 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'*              : Rev 17.1.26  No.16_055 iOS10対応(ソフトウェアキーボード導入) by 藤本
'************************************************************************
Dim xRow
Dim xMeisaiCss		'明細部のスタイルシート (発注方法により変わる)

Dim xBackShiireCd	'ブレイク用仕入先CD (仕入先ヘッダ出力用)
Dim xBackHaisoPtnCd 'ブレイク用配送パターンCD (仕入先ヘッダ出力用)
Dim xDispShiireHead	'仕入先ヘッダ表示内容
Dim xHaisoPatternNm
Dim xMsg

	xBackShiireCd = 0
	
	
	Call asMeisaiJavaScript_iPadiPhone
%>
<style type="text/css" media="all">
<!--
table.TblFntSize_10 tr td{
	font-size:10pt;
}
-->
</style>

<%if cint(apintUriageJissekiDataNoneDayExsistFlag) = 1 or cint(apintUriageYosanDataNoneDayExsistFlag) = 1 then%>
<table>
<tr>
	<td align="left" style="height:auto;">
		<span class="forMessage">
		<%
		xMsg = "・"
		if cint(apintUriageJissekiDataNoneDayExsistFlag) = 1 then
			xMsg = xMsg & "売上実績が未入力の日が存在します。（売上実績参照期間：" & apstrSansyoUriageYosanFromDate & "～" & apstrSansyoUriageYosanToDate & "）"
		end if
		if cint(apintUriageYosanDataNoneDayExsistFlag) = 1 then
			if cint(apintUriageJissekiDataNoneDayExsistFlag) = 1 then
				xMsg = xMsg & "<br>・"
			end if
			xMsg = xMsg & "売上予算が未入力の日が存在します。（売上予算参照期間：" & apstrYosokuUriageYosanFromDate & "～" & apstrYosokuUriageYosanToDate & "）"
		end if
		%>
		<%=xMsg%>
		</span>
	</td>
</tr>
<% If apstrLastUpdateDate <> "" Then %>
<tr>
	<td align="left" style="height:auto;">
		・前回実行時刻 ：<span style="margin-left: 8px"><% = apstrLastUpdateDate %></span>
	</td>
</tr>
<% End If %>
</table>
<%end if%>
<div id="divUpdate" style="width:97%;" style="display:none;"></div>
<div id="divFoodMeisai" class="foodMeisaiBody">
<%if aplngRecCnt > 0 then%>
	<%For xRow = 0 To UBound(apstrHyojiTbl,2)%>
		<%
		'表示食材名設定
		Dim xFoodName
		xFoodName = cfSetSpace(apstrHyojiTbl(G_CON_KIGYOSYOKUZAINM, xRow))
		'　規格が有る場合表示
		If Not ((apstrHyojiTbl(G_CON_KIKAKUNM, xRow) = "") Or Isnull(apstrHyojiTbl(G_CON_KIKAKUNM, xRow))) Then
			xFoodName = xFoodName & "【" & apstrHyojiTbl(G_CON_KIKAKUNM, xRow) & "】"
		End If
		'インデックス
		Dim index
		Dim index2
		index  = Right("000" & CStr(xRow), 3)
		index2 = Right("000" & CStr(xRow+1), 3)
		'計算数量(予測量)
		Dim xMathAmount
		xMathAmount = CStr(apstrHyojiTbl(G_CON_YOSOKUHYOTEISU,xRow))
		'If xMathAmount = "0" Then
		'		xMathAmount = ""
		'End If
		'発注数量
		Dim xAmount
		xAmount = CStr(apstrHyojiTbl(G_CON_HSU,xRow))
		If xAmount = "0" Then
				xAmount = ""
		End If
	%>
	<a id="anchor_<%= index2%>"></a>
	<div id="divFoodMeisai_<%=index%>" class="foodMeisai">
	
	<%'仕入先ヘッダ (発注分類が選択なしの場合のみ)%>
	<%If apintSelBunrui = "0" then%>
		<%if xBackShiireCd <> clng(apstrHyojiTbl(G_CON_SHIIRECD, xRow)) or xBackHaisoPtnCd <> clng(apstrHyojiTbl(G_CON_HAISOCD, xRow)) then%>
			<%xDispShiireHead = "&nbsp;&nbsp;仕入先名：" & cfSetSpace(apstrHyojiTbl(G_CON_SHIIRENM, xRow))
			  if cint(apstrHyojiTbl(G_CON_HAISOCD, xRow)) = 0 then
				xDispShiireHead = xDispShiireHead & "&nbsp;(基本配送)"
			  else
				xDispShiireHead = xDispShiireHead & "&nbsp;(" & cfSetSpace(apstrHyojiTbl(G_CON_HAISONM, xRow)) & ")"
			  end if		
			%>
			<table class="tbl_radius tbl_shadow tbl_foodmeisai" style="width:97%;">
			<tr class="shiireaski_head_iphone">
				<td colspan="3" align="left" width="*"><span class="FontLarge"><%=xDispShiireHead%></span></td>
			</tr>
			</table>
		<%end if%>
	<%end if%>
		<%'発注方法によりスタイルシートを変更%>
		<%
		Select Case cint(apstrHyojiTbl(G_CON_H_KEISAMHOUHOU, xRow))
		Case 1 '定量（売上連動）
			xMeisaiCss = "tbl_radius tbl_shadow cell_field_teiryohacchu_iphone"
		Case 5 '定量（固定）
			xMeisaiCss = "tbl_radius tbl_shadow cell_field_teiryofixed_iphone"
		Case Else
			xMeisaiCss = "tbl_radius tbl_shadow cell_fieldmeisai_iphone"
		End Select
		%>
		<table class="<%=xMeisaiCss%>" style="width:97%;">
		<tr style="height:26px;">
		    <td width="35px" align="center">
		        <button class="disabledSwitchBtn" onclick="afFoodDetailToggle('<%=index%>');">
		            <span id="fontDispSwitch_<%=index%>" class="spanDispSwitch">▼</span>
		        </button>
		    </td>
		    <td align="left">
		        <span style="font-size:10pt; font-weight:bolder;">
					<%= xFoodName%>
					<%'　入り数が1以外の場合表示%>
					<%If (cfSetSpace(apstrHyojiTbl(G_CON_H_IRISU, xRow)) <> "1") Then%>
					<span style="color:blue;">(入数:<%= cfSetSpace(apstrHyojiTbl(G_CON_H_IRISU, xRow))%>)</span>
					<%End If%>
				</span>
		    </td>
		    <td width="50px" align="left">
		        &nbsp;
		    </td>
		</tr>
		<tr>
		    <td colspan="3">
		        <div id="divFoodDetail_<%=index%>" style="display:none;">
		            <table align="center" style="width:90%; margin-bottom:5px;" class="TblFntSize_10">
		            <tr>
		                <td colspan="3"><hr size="1"></td>
		            </tr>
		            <tr>
		                <td width="60px">食材CD</td>
		                <td width="10px">：</td>
		                <td width="*"><%= cfSetSpace(apstrHyojiTbl(G_CON_KIGYOSYOKUZAICD, xRow))%></td>
		            </tr>
		            <!--
		            <tr>
		                <td>仕入先名</td>
		                <td>：</td>
		                <td><%= cfSetSpace(apstrHyojiTbl(G_CON_SHIIRENM, xRow))%></td>
		            </tr>
		            <%If CStr(apstrHyojiTbl(G_CON_HAISOCD,xRow)) <> "0" Then%>
						<%if cint(apstrHyojiTbl(G_CON_HAISOCD, xRow)) = 0 then
							xHaisoPatternNm = "(基本配送)"
						else
							xHaisoPatternNm = cfSetSpace(apstrHyojiTbl(G_CON_HAISONM, xRow))
						end if%>
			        <tr>
		                <td>配送パターン</td>
		                <td>：</td>
		                <td><%= xHaisoPatternNm%></td>
			        </tr>
			        <%End If%>
			        -->
		            <tr>
		                <td>単価</td>
		                <td>：</td>
		                <td><%= cfSetSpace(apstrHyojiTbl(G_CON_TENPOBAIKA, xRow))%></td>
		            </tr>
		            <tr>
		                <td>前回棚卸数</td>
		                <td>：</td>
		                <td>
						<%if apstrHyojiTbl(G_CON_TEMPWK_ZENTANAMIJISSI,xRow) <> "1" then %>
							<%= cfCommaEditing(cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_ZENTANASU,xRow) / apstrHyojiTbl(G_CON_H_IRISU, xRow),1),1)%>
							<%if cint(apintTankaTaniHyojiFlag) = 1 then%>
								<%if cint(apstrHyojiTbl(G_CON_H_IRISU, xRow)) <> 1 then%>
									&nbsp;(<%= cfCommaEditing(apstrHyojiTbl(G_CON_TEMPWK_ZENTANASU,xRow),1)%>)
								<%end if%>
							<%end if%>
						<%else%>
							&nbsp;
						<%end if%>
		                </td>
		            </tr>
		            <tr>
		                <td>入荷済数</td>
		                <td>：</td>
		                <td>
						<%if cint(apstrHyojiTbl(G_CON_TEMPWK_SANSYOKIKANSIIRESU,xRow)) > 0 then %>
							<%= cfCommaEditing(cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_SANSYOKIKANSIIRESU,xRow) / apstrHyojiTbl(G_CON_H_IRISU, xRow),1),1)%>
							<%if cint(apintTankaTaniHyojiFlag) = 1 then%>
								<%if cint(apstrHyojiTbl(G_CON_H_IRISU, xRow)) <> 1 then%>
									&nbsp;(<%= cfCommaEditing(apstrHyojiTbl(G_CON_TEMPWK_SANSYOKIKANSIIRESU,xRow),1)%>)
								<%end if%>
							<%end if%>
							<%'未検品数%>
							<%if cint(apstrHyojiTbl(G_CON_TEMPWK_SANSYOKIKANMIKENPINSU,xRow)) > 0 then%>
								&nbsp;[<%= cfCommaEditing(cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_SANSYOKIKANMIKENPINSU,xRow) / apstrHyojiTbl(G_CON_H_IRISU, xRow),1),1)%>]
							<%end if%>
						<%else%>
							<%if cint(apstrHyojiTbl(G_CON_TEMPWK_SANSYOKIKANMIKENPINSU,xRow)) > 0 then%>
								[<%= cfCommaEditing(cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_SANSYOKIKANMIKENPINSU,xRow) / apstrHyojiTbl(G_CON_H_IRISU, xRow),1),1)%>]
							<%else%>
								&nbsp;
							<%end if%>
						<%end if%>
		                </td>
		            </tr>
		            <tr>
		                <td>今回棚卸数</td>
		                <td>：</td>
		                <td>
						<%if apstrHyojiTbl(G_CON_TEMPWK_KONTANAMIJISSI,xRow) <> "1" then %>
							<%= cfCommaEditing(cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_KONTANASU,xRow) / apstrHyojiTbl(G_CON_H_IRISU, xRow),1),1)%>
							<%if cint(apintTankaTaniHyojiFlag) = 1 then%>
								<%if cint(apstrHyojiTbl(G_CON_H_IRISU, xRow)) <> 1 then%>
									&nbsp;(<%= cfCommaEditing(cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_KONTANASU,xRow) / apstrHyojiTbl(G_CON_H_IRISU, xRow),1),1)%>)
								<%end if%>
							<%end if%>
						<%else%>
							&nbsp;
						<%end if%>
		                </td>
		            </tr>
		            <tr>
		                <td>入荷予定数</td>
		                <td>：</td>
		                <td>
						<%if cint(apstrHyojiTbl(G_CON_TEMPWK_YOSOKUKIKANNYUKASU,xRow)) > 0 then %>
							<%= cfCommaEditing(cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_YOSOKUKIKANNYUKASU,xRow) / apstrHyojiTbl(G_CON_H_IRISU, xRow),1),1)%>
							<%if cint(apintTankaTaniHyojiFlag) = 1 then%>
								<%if cint(apstrHyojiTbl(G_CON_H_IRISU, xRow)) <> 1 then%>
									&nbsp;(<%= cfCommaEditing(apstrHyojiTbl(G_CON_TEMPWK_YOSOKUKIKANNYUKASU,xRow),1)%>)
								<%end if%>
							<%end if%>
						<%else%>
							&nbsp;
						<%end if%>
		                </td>
		            </tr>
		            </table>
		        </div>
		    </td>
		</tr>
		</table>
		<table align="center" style="width:97%;">
		<tr>
		    <td width="*" align="center">
		        <%If xRow = 0 Then%>
		        &nbsp;
		        <%Else%>
		        <input type="text" onfocus="this.blur();" style="width:30px; position:relative; left:-300px;"><%'← "次へ"、"前へ"で移動させないためのテキストボックス%>
				<%End If%>
		    </td>
		    <td width="55px" align="left">
		        <table align="center" style="width:100%;">
		        <tr><td align="center"><span style="font-size:10px;color:#0000cd">予測数</span></td></tr>
		        <tr><td align="center"><span style="font-size:12px;color:#0000cd">
		        		<%= xMathAmount%>
		        		<%'　入り数が1以外、かつ予測数が0以外の場合表示%>
						<%If cfSetSpace(apstrHyojiTbl(G_CON_H_IRISU, xRow)) <> "1" And apstrHyojiTbl(G_CON_YOSOKUHYOTEISU,xRow) <> "0" Then%>
						(<%= apstrHyojiTbl(G_CON_H_IRISU, xRow) * apstrHyojiTbl(G_CON_YOSOKUHYOTEISU,xRow) %>)
						<%End If%>
				</span></td></tr>
		        </table>
		    </td>
		    <td width=105px" align="center">
                <div id="lblFoodAmount_<%=index%>" class="numberArea" style="float:right; width:100px"><%= xAmount%></div>
		        <input type="hidden" class="txtAmount number" maxlength="9" id="inputFoodAmount_<%=index%>" name="txtHacchuryo<%=xRow%>" value="<%= xAmount%>"
		               onblur="return false;myScroll.scrollToElement(document.getElementById('anchor_' + '<%=index%>'), '0'); " /><%'← onblur時の移動無効化%>
				<input type="hidden" id="hidAmountLimit_<%=index%>" value="<%=apstrHyojiTbl(G_CON_TEMPWK_AMOUNT_LIMIT, xRow)%>">
		    </td>
		    <td width="35px" align="left">
		        <span style="font-size:14px;"><%= cfSetSpace(apstrHyojiTbl(G_CON_H_TANI, xRow))%></span>
		    </td>
		    <td width="50px">
		        <input type="button" id="inputFoodAmountAdd_<%=index%>" class="btnAmountAdd"   value="＋" />
		    </td>
		    <td width="50px">
		        <input type="button" id="inputFoodAmountMinus_<%=index%>" class="btnAmountMinus" value="－" />
		    </td>
		</tr>
		</table>
		<%'ワーク更新時に利用するデータ%>
		<input type="hidden" id="hidSyokuzaiCd<%=index%>" name="hidSyokuzaiCd<%=xRow%>" value="<%= cfSetSpace(apstrHyojiTbl(G_CON_KIGYOSYOKUZAICD, xRow))%>" />
	</div>
	
		<%'金額チェックに利用するデータ（javascriptで使用）%>
		<input type="hidden" id="hidIrisu<%=index%>" name="hidIrisu<%=index%>" value="<%= cfSetSpace(apstrHyojiTbl(G_CON_H_IRISU, xRow))%>" />
		<input type="hidden" id="hidTenpoBaika<%=index%>" name="hidTenpoBaika<%=index%>" value="<%= cfSetSpace(apstrHyojiTbl(G_CON_TENPOBAIKA, xRow))%>" />
		
		<%'仕入先ヘッダ用処理 (発注分類が選択なしの場合のみ)%>
		<%If apintSelBunrui = "0" then%>
			<%'比較仕入先CDをストック%>
			<%xBackShiireCd = clng(apstrHyojiTbl(G_CON_SHIIRECD, xRow))%>
			<%'比較配送パターンCDをストック%>
			<%xBackHaisoPtnCd = clng(apstrHyojiTbl(G_CON_HAISOCD, xRow))%>
		<%end if%>
	<%Next%>
<%else%>
<span class="forMessage">検索データはありませんでした</span>
<%end if%>
	<input type="hidden" id="hidKensu" name="hidKensu" value="<%= xRow%>">
	<input type="hidden" id="hidAllSyokuzaiCds" name="hidAllSyokuzaiCds">
	<input type="hidden" id="hidAllHattyuryos" name="hidAllHattyuryos">
	<%'余白%>
	<table align="center" style="height:10px;">
	<tr><td>&nbsp;</td></tr>
	</table>
	<table style="width:97%;">
		<tr>
			<td class="cell_right">
				※( ) 内は、単価単位の数量です。 <br>&nbsp;&nbsp;&nbsp;&nbsp;発注単位の数量換算は、 <br>&nbsp;&nbsp;&nbsp;&nbsp;小数第二を四捨五入しております。<br>&nbsp;&nbsp;&nbsp;&nbsp;ただし、発注数(予測数)を除く。 
			</td>
		</tr>
	</table>
	<%'余白%>
	<table align="center" style="height:150px;">
	<tr><td>&nbsp;</td></tr>
	</table>
</div>
<%
end sub
%>
<%
Sub asMakeMeisaiHTML_iPhone()
'************************************************************************
'*  関数名      : Sub asMakeMeisaiHTML_iphone() 
'*  版数        : 001
'*  機能概要    : 表示配列のHTML文作成(iphone向け)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、発注数不正チェック機能追加 by tamura
'*              : Rev 14.7.2   前回実行時刻の取得を追加 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'*              : Rev 24.7.22  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
'************************************************************************
	Dim xButtonNext
	Dim xButtonBack
	Dim xIdx
	
	'改ページボタン表示判別
	Select Case apstrHyojiResult
		Case BUTTON_NONE	'ボタン無し
			xButtonBack="&nbsp;"
			xButtonNext="&nbsp;"
		Case BUTTON_NEXT	'次へボタン
			xButtonBack="&nbsp;"
			xButtonNext="<input type='button' id='btnSearchCopyDestNext' class='btnPageChange btnPageChangeColor' value='次のデータ' name='btnNext' onclick='NextPage(1);'>"
		Case BUTTON_BACK	'前へボタン
			xButtonBack="<input type='button' id='btnSearchCopyDestPrev' class='btnPageChange btnPageChangeColor' value='前のデータ' name='btnBack' onclick='NextPage(2);'>"
			xButtonNext="&nbsp;"
		Case BUTTON_BOTH	'両ボタン
			xButtonBack="<input type='button' id='btnSearchCopyDestPrev' class='btnPageChange btnPageChangeColor' value='前のデータ' name='btnBack' onclick='NextPage(2);'>"
			xButtonNext="<input type='button' id='btnSearchCopyDestNext' class='btnPageChange btnPageChangeColor' value='次のデータ' name='btnNext' onclick='NextPage(1);'>"
	End Select
%>
<html>
<head>
<%
call csIncludeCommonJavaScriptHtml()
' ヘッダ出力
Call asHTMLHeaderMeisai_Webkit()
' スクリプト読込み
Call asJavascriptMeisai_Webkit
call csRoundNumber
'--- 検索待機中画像
Call csCommonAjaxWaitHtml()
%>
</head>
<body>

	<div id="divMeisai">
	<%'ヘッダ部%>
	<div id="header">
		<!--#INCLUDE FILE="arrowbtn/arrowbtn_meisai_iphone.asp"-->
	</div>
	<%
	'戻るフォームの作成
	Call asHTMLReturnForm_Webkit()
	%>
	<%'明細部%>
	<div id="wrapper">
	    <div id="scroller">
			<form action="javascript:void(0);" method="post" name="frmKoushin" target="_self">
				<input type="hidden" id="hidPageHoukou" name="hidPageHoukou" value="0">
				<input type="hidden" id="hidRecNum" name="hidRecNum" value="<%= aplngRecNum%>">
				<input type="hidden" id="hidSelPage" name="hidSelPage" value="<%= aplngSelPage%>">
				<input type="hidden" name="chkBtnDisp" value="<%= Request("chkBtnDisp")%>">
				<input type="hidden" name="hidPhase">
				<input type="hidden" name="hidID" value="<%= apstrID%>">
				<input type="hidden" name="hidDateTime" value="<%= apstrSysDate%>">
				<input type="hidden" name="selTenpo" value="<%= aplngTenpoCd%>">
				<input type="hidden" name="selBumon" value="<%= aplngBumonCd%>">
				<input type="hidden" name="selYearReferenceFrom" value="<%= apintYearReferenceFrom%>">
				<input type="hidden" name="selMonthReferenceFrom" value="<%= apintMonthReferenceFrom%>">
				<input type="hidden" name="selDayReferenceFrom" value="<%= apintDayReferenceFrom%>">
				<input type="hidden" name="selYearReferenceTo" value="<%= apintYearReferenceTo%>">
				<input type="hidden" name="selMonthReferenceTo" value="<%= apintMonthReferenceTo%>">
				<input type="hidden" name="selDayReferenceTo" value="<%= apintDayReferenceTo%>">
				<input type="hidden" name="selYearCalculationFrom" value="<%= apintYearCalculationFrom%>">
				<input type="hidden" name="selMonthCalculationFrom" value="<%= apintMonthCalculationFrom%>">
				<input type="hidden" name="selDayCalculationFrom" value="<%= apintDayCalculationFrom%>">
				<input type="hidden" name="selYearCalculationTo" value="<%= apintYearCalculationTo%>">
				<input type="hidden" name="selMonthCalculationTo" value="<%= apintMonthCalculationTo%>">
				<input type="hidden" name="selDayCalculationTo" value="<%= apintDayCalculationTo%>">
				<input type="hidden" name="selBunrui" value="<%= apintSelBunrui%>">
				<input type="hidden" name="selShiire" value="<%= apintSelShiire%>">
				<input type="hidden" name="selKensu" value="<%= apintHyojiKensu%>">
				<input type="hidden" name="syokiSelBumon" value="<%= apintSyokiSelBumon%>">
				<input type="hidden" name="syokiSelBunrui" value="<%= apintSyokiSelBunrui%>">
				<input type="hidden" name="syokiSelShiire" value="<%= apintSyokiSelShire%>">
				<input type="hidden" name="hidChkTime" value="<%= agstrChkTime%>">				
				<input type="hidden" name="hidDispNoHeaderFlg" value="<%= apintDispNoHeaderFlg%>">		
				<input type="hidden" id="hidMeisaiSearchKbn"   name="hidMeisaiSearchKbn"   value="<%=apintMeisaiSearchKbn%>">
				<input type="hidden" id="hidMeisaiTankaTaniHyojiFlag" name="hidMeisaiTankaTaniHyojiFlag" value="<%=apintTankaTaniHyojiFlag%>">
				<input type="hidden" name="hidUriageJissekiDataNoneDayExsistFlag" id="hidUriageJissekiDataNoneDayExsistFlag" value="<%= apintUriageJissekiDataNoneDayExsistFlag%>">
				<input type="hidden" name="hidSansyoUriageYosanFromDate"          id="hidSansyoUriageYosanFromDate"          value="<%= apstrSansyoUriageYosanFromDate%>">
				<input type="hidden" name="hidSansyoUriageYosanToDate"            id="hidSansyoUriageYosanToDate"            value="<%= apstrSansyoUriageYosanToDate%>">
				<input type="hidden" name="hidUriageYosanDataNoneDayExsistFlag"   id="hidUriageYosanDataNoneDayExsistFlag"   value="<%= apintUriageYosanDataNoneDayExsistFlag%>">
				<input type="hidden" name="hidYosokuUriageYosanFromDate"          id="hidYosokuUriageYosanFromDate"          value="<%= apstrYosokuUriageYosanFromDate%>">
				<input type="hidden" name="hidYosokuUriageYosanToDate"            id="hidYosokuUriageYosanToDate"            value="<%= apstrYosokuUriageYosanToDate%>">
				<% If aplngRecCnt > 0 Then %>
				<input type="hidden" name="hidActionPhase" id="hidActionPhase" value="<% = apintActionPhase %>">
				<% End If %>
				<%Call asHTMLMeisai_iphone()%>
			</form>
	    </div>
	</div>
	<%'フッタ部%>
	<div id="footer" style="padding-bottom:10px;">
	    <table height="100%" width="97%">
	    <tr>

			<td align="center" colspan="5">
			    <table id="commandHead">
			        <tr>
						<td nowrap class="cell_field_teiryofixed_iphone command_description_Math_iphone">&nbsp;</td>
						<td nowrap align="center"><span style="color:white; font-size:8pt">定量<br>固定</span></td>
						<td nowrap width="*">
							&nbsp;
						</td>
						<td nowrap class="cell_field_teiryohacchu_iphone command_description_Math_iphone">&nbsp;</td>
						<td nowrap align="center"><span style="color:white; font-size:8pt">定量<br>連動</span></td>
						<td nowrap width="3px">
							&nbsp;
						</td>
						<td nowrap class="cell_fieldmeisai_iphone command_description_Math_iphone">&nbsp;</td>
						<td nowrap align="center"><span style="color:white; font-size:8pt">使用<br>予測</span></td>
						<td nowrap width="3px">
							&nbsp;
						</td>
						<td nowrap>
							<input type="button" name="warning" style="font-size:8pt;width:35px;height:30px;color:blue;background-color:#b3b3b3;vertical-align:middle;"
							 onclick="afChangeMeisaiSearch(<%=P_CON_MEISAI_SEARCH_KBN_TANAOROSIMI%>);" value="W">
						</td>
						<td nowrap>
							&nbsp;
						</td>
						<td nowrap>
							<input name="siyosumainasu" type="button" style="font-size:8pt;width:35px;height:30px;color:red;background-color:#b3b3b3;vertical-align:middle;"
							 onclick="afChangeMeisaiSearch(<%=P_CON_MEISAI_SEARCH_KBN_MIKENPIN_SIYOSUMAINASU%>);" value="E">
						</td>
						<td nowrap>
							&nbsp;
						</td>
						<td nowrap>
							<input name="zenken" type="button" style="font-size:6pt;width:35px;height:30px;color:black;background-color:#b3b3b3;vertical-align:middle;"
							 onclick="afChangeMeisaiSearch(<%=P_CON_MEISAI_SEARCH_KBN_HACHUTEISEI%>);" value="訂正&#13;&#10;表示">
						</td>
						<td nowrap>
							&nbsp;
						</td>
						<td nowrap>
							<input name="zenken" type="button" style="font-size:6pt;width:35px;height:30px;color:black;background-color:#b3b3b3;vertical-align:middle;" onclick="afChangeMeisaiSearch(<%=P_CON_MEISAI_SEARCH_KBN_ALL%>);" value="全件">
						</td>
						<td nowrap>
							&nbsp;
						</td>
					</tr>
			    </table>
			</td>
	    </tr>
	    <tr>
	        <td width="5px">
	        </td>
	        <td width="100px" align="left">
	            <%=xButtonBack%>
	        </td>
	        <td width="*" align="center">
				<%if aplngRecCnt > 0 then%>
	            	<span size="4pt" style="color:white"><%=aplngSelPage%> / <%= (clng(aplngRecCnt)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu)%></span>
	            <%else%>
	            	<span size="4pt" style="color:white">1 / 1</span>
	            <%end if%>
	        </td>
	        <td width="100px" align="right">
	            <%=xButtonNext%>
	        </td>
	        <td width="5px">
	        </td>
	    </tr>
	    </table>
	</div>
	</div>
	<%
	'***** common_t用背景div *****
	Call csCommonDivHtml()
	%>
<script Language="JavaScript">
<!--
	$("#divMeisai").show();	
	// Wait画像非表示
	$("#Ajax_divWait").hide();	
	
	
    // 加減算ボタン押下時処理 (iOs4 で反応がなくなったため、meisai_common_js から移行)
    $(".btnAmountAdd, .btnAmountMinus").click(function(){
        var oldAmount
        var newAmount
        if ($(this).val() == "＋") {
            // 加算処理
            oldAmount = $("#" + $(this).attr("id").replace("Add", "")).val();
            if (oldAmount == "") {
                newAmount = 1;
            } else {
                newAmount = parseFloat(oldAmount) + 1;
            }
            $("#" + $(this).attr("id").replace("Add", "")).val(newAmount);
            $("#" + $(this).attr("id").replace("Add", "").replace("input","lbl")).html(newAmount);
            $("#" + $(this).attr("id").replace("Add", "")).change();
        } else {
             // 減算処理
            var oldAmount = $("#" + $(this).attr("id").replace("Minus", "")).val();
            if (oldAmount == "") {
                newAmount = "";
            } else {
                newAmount = parseFloat(oldAmount) - 1;
                if (newAmount < 0) {
                    newAmount = 0;
                }
            }
            $("#" + $(this).attr("id").replace("Minus", "")).val(newAmount);
            $("#" + $(this).attr("id").replace("Minus", "").replace("input","lbl")).html(newAmount);
            $("#" + $(this).attr("id").replace("Minus", "")).change();
        }
    });
//-->
</script>
</body>
</html>
<%
End Sub
%>
<%
Sub asKoushinHTML(apintErr,apstrShime)
'************************************************************************
'*  関数名		: Sub asKoushinHTML() 
'*  版数		: 001
'*  機能概要	: 更新/更新不可HTML文作成
'*  引数		: apintErr HTML選択コード, apstrShime 締時刻
'*  戻り値		: 無し
'*  備考		:
'*	更新履歴    : Rev 12.10.22  新規作成 by tamura
'*	            : Rev 14.2.14   棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*              : Rev 15.1.5    No.14_040 新受発注対応 by 安田
'************************************************************************
	Dim xMsg
	Dim xOnLoad
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F
	Call csClsPGSTATUS
'☆☆☆　Satus表示　☆☆☆☆
	
	Select Case apintErr
		Case 0
			xMsg = "締時間をまたいでの発注入力はできません"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 1
			xMsg = "発注データの更新に失敗しました"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 2
			xMsg = "発注データを確かに更新しました"
			xOnLoad = "CommandRedrawNone();KoushinBox();DelWkTime();"
		Case 4
			xMsg = "他ユーザからの更新がありました<br>検索からやり直してください"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 5
			xMsg = "更新するデータがありませんでした"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 6
			xMsg = "締時間を過ぎています。発注状況一覧よりやり直してください。"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 7
			xMsg = "配送情報が変更されています。発注状況一覧よりやり直してください"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 8
			xMsg = "一部の食材はすでに締められています<br>検索からやり直してください"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 13
			xMsg = "未検品の伝票があります。<br>検品処理を行ってください。"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 97
			xMsg = "処理がタイムアウトになりました<br>時間を置いて再度実行してください"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 99
			xMsg = "検索データはありませんでした"
			xOnLoad = "CommandRedrawKoushinOK();DelWkTime();idStatus.innerText='';"
	End Select
		
	'HTML作成
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Call asHTMLMeisaiError_iphone(xMsg,apintErr)
		Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Call asHTMLMeisaiError_iPhone(xMsg,apintErr)
		Exit Sub
	End If
	'PC
%>
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraKensaku.document.frmKensaku.hidChkTime.value = "<% = agstrChkTime %>";
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidDispPhase=<% = Request("hidDispPhase") %>";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraKensaku.document.frmKensaku.hidChkTime.value = "<% = agstrChkTime %>";
	parent.fraCommand.location.href="command.asp?hidDispPhase=<% = Request("hidDispPhase") %>"
}
//更新前チェック(ダミー)
function ChkKoushin()
{	
	return true;
}
//更新成功したらボックス表示
function KoushinBox(){
	alert("更新されました");
}
function DelWkTime(){
	parent.fraKensaku.document.frmKensaku.hidWkTime.value=''
}
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
<body OnLoad>
<%If apintErr = 99 Then%>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="90%" width="100%">
<%Else%>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<%End If%>
<tr align="center">
	<td NOWRAP align="center">
			<span class="forMessage"><%= xMsg%><br></span>
	</td>
</tr>
</table>
<%If apintErr = 99 Then%>
<form action="javascript:void(0);" method="post" name="frmKoushin" target="fraMeisai">
	<input type="hidden" name="hidPhase">
</form>
<%End If%>
<script Language="JavaScript">
<!--
	$("#divMeisai").show();	
	// Wait画像非表示
	$("#Ajax_divWait").hide();	
//-->
</script>
</body>
</html>
<%
End Sub
%>
<%
Sub asHTMLMeisaiError_iPhone(vErrMsg,vIntErr)
'************************************************************************
'*  関数名　　: Sub asHTMLMeisaiError_iPhone() 
'*  版数　　　: 001
'*  機能概要　: 明細画面のエラーHTML文作成(iPhone向け)
'*  引数　　　: vErrMsg : エラーメッセージ、vIntErr：エラーフラグ
'*  備考　　　:
'*  更新履歴　: Rev 12.10.22 新規作成 by tamura
'*	          : Rev 14.2.14   棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*            : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
%>
<html>
<head>
<%
'ヘッダ読込み
Call asHTMLHeaderMeisai_Webkit()
%>
</head>
<body OnLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<%if apintDispNoHeaderFlg = 0 then%>
<header class="global-header">
    <!--#INCLUDE FILE="arrowbtn/arrowbtn_meisai_noupdate_iphone.asp"-->
</header>
<%
'戻るフォームの作成
Call asHTMLReturnForm_Webkit()
%>
<%end if%>

<div id="global-main">
	<table width="97%" height="200px">
	<tr>
		<td align="center" valign="center">
			<span class="forMessage"><%= vErrMsg%></span>
			<%If vIntErr = 13 Then%>
				<br><br>
				<span style="color:blue;text-decoration:underline;" onclick="frmMikenpin.submit();">
					未検品一覧へ遷移
				</span>
				<form name="frmMikenpin" action="../../gs/gsf030/default.asp" method="POST" onsubmit="return false">
				</form>
			<%End If%>
		</td>
	</tr>
	</table>
</div>

<script Language="JavaScript">
<!--
function afConfirmChangePage(){
	return true;
}
	//$("#header").hide();
	$("#divFoodMeisai").hide();
	$("#footer").hide();
	
	$("#divMeisai").show();	
	$("#divUpdate").show();	
	// Wait画像非表示
	$("#Ajax_divWait").hide();	
//-->
</script>
</body>
</html>
<%
End Sub
%>
<%
Sub asTimeoutHTML_iPhone()
'************************************************************************
'*  関数名　　: Sub asTimeoutHTML_iPhone() 
'*  版数　　　: 001
'*  機能概要　: 仕入先に締時刻が過ぎているものがあった時のHTML文作成
'*  引数　　　: apintWhich 0=読み込み時のエラー, 1=更新時のエラー
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.10.22 新規作成 by tamura
'*            : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
	Dim xIdx
	Dim xHaisoPtn
	
	'ヘッダ読込み
	Call asHTMLHeaderMeisai_Webkit()
%>

</head>
<body>
<%if request("hidPhase") <> 3 then%>
<header class="global-header">
    <!--#INCLUDE FILE="arrowbtn/arrowbtn_meisai_noupdate_iphone.asp"-->
</header>

<%
'戻るフォームの作成
Call asHTMLReturnForm_Webkit()
%>
<%end if%>
<div align="center">
<table style="width:97%;">
<tr>
	<td style="width:97%;" align="center" valign="top">
		<span class="forMessage">
			<br>更新が終了しました。<br><br>締時間が過ぎています。<br>以下の発注データは<br>更新できませんでした。
		</span><br>
		<table class="tbl_radius tbl_shadow tbl_foodmeisai" style="width:97%;">
	<%For xIdx = 0 To ubound(apstrHyojiTbl,2)%>
		<tr class="cell_header">
			<td class="cell_header" align="left" nowrap height="20px">
				<span style="color:white;"><% = cfSetSpace(apstrHyojiTbl(0, xIdx)) & " (" & cfSetSpace(apstrHyojiTbl(2, xIdx)) & ")"%></span>
			</td>
		</tr>
		<tr>
			<td class="cell_field2_1" align="left" height="20px" NOWRAP>
				納品日：<% = cfSetSpace(apstrHyojiTbl(1, xIdx)) %><br>
				締時間：<% = cfSetSpace(apstrHyojiTbl(3, xIdx)) %>
			</td>
		</tr>
	<%Next%>
		</table>
		<p>	
	</td>
</tr>
</table>
</div>
<script Language="JavaScript">
<!--
function afConfirmChangePage(){
	return true;
}
	//$("#header").hide();
	$("#divFoodMeisai").hide();
	$("#footer").hide();
	
	$("#divMeisai").show();	
	$("#divUpdate").show();	
	// Wait画像非表示
	$("#Ajax_divWait").hide();	
//-->
</script>
</body>
<%
End Sub
%>

<%
Sub asErrorChkHTML_iPhone()
'************************************************************************
'*  関数名　　: Sub asErrorChkHTML_iPhone() 
'*  版数　　　: 001
'*  機能概要　: 明細画面のエラーHTML文作成(iPhone向け)
'*  引数　　　: vErrMsg : エラーメッセージ
'*  備考　　　:
'*	更新履歴  : Rev 12.10.22  新規作成 by tamura
'*            : Rev 15.1.5    No.14_040 新受発注対応 by 安田
'************************************************************************
Dim xIdx
Dim xMsg

%>
<div>
	<table width="97%">
	<tr>
		<td align="left" valign="top">
			<span class="forMessage">
			<%For xIdx = 0 To ubound(apstrErrorTbl,2)%>
				<%
				if apstrErrorTbl(0,xIdx) = 1 then
					xMsg = "発注数量がマイナスです。"
				else
					xMsg = "金額桁数が8桁以上です。"
				end if
				%>
			<br>・<%=apstrErrorTbl(2,xIdx)%>&nbsp;[食材CD：<%=apstrErrorTbl(1,xIdx)%>]の<%=xMsg%>
			<%next%>
			</span>
		</td>
	</tr>
	</table>
</div>
<script Language="JavaScript">
<!--
function afConfirmChangePage(){
	return true;
}
	$("#header").show();
	$("#imgUpdate").show()
	$("#btnSearchCopyDestPrev").show();
	$("#btnSearchCopyDestNext").show();	
	$("#divMeisai").show();	
	$("#divUpdate").show();	
	// Wait画像非表示
	$("#Ajax_divWait").hide();	
//-->
</script>
</body>
</html>
<%
End Sub
%>
