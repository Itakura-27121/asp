<!-- recipe_ajax_search_html.asp -->
<%
Response.Charset = "Shift_JIS"

Const P_CON_RECIPE_INFO_WIDTH_FOODCD       = 110
Const P_CON_RECIPE_INFO_WIDTH_FOODNM       = 200
Const P_CON_RECIPE_INFO_WIDTH_AMOUNT       = 75
Const P_CON_RECIPE_INFO_WIDTH_COOK_TANNI   = 40
Const P_CON_RECIPE_INFO_WIDTH_TANKA        = 60
Const P_CON_RECIPE_INFO_WIDTH_MONEY        = 70
Const P_CON_RECIPE_INFO_WIDTH_CALORIE      = 70
Const P_CON_RECIPE_INFO_WIDTH_HACCHU       = 30
Const P_CON_RECIPE_INFO_WIDTH_DELETE       = 70

Const P_CON_RECIPE_INFO_WIDTH_REGISTAMOUNT = 75
Const P_CON_RECIPE_INFO_WIDTH_ZAIKO_TANNI  = 60
Const P_CON_RECIPE_INFO_WIDTH_GENKA        = 70

'編集可否ﾌﾗｸﾞ
Dim apRecipeHtml_IsEditable


Sub asMeisaiMenuRecipeHtml
'************************************************************************
'*	ファイル名	: Sub asMeisaiMenuRecipeHtml
'*	版数		: 001
'*	機能概要	: レシピ設定画面表示
'*  備考		: ★★★「Rev 17.1.11」よりレシピマスタでは『tmf310RecipeLayer_ajax_html.asp』を使用していますが★★★
'*      		: ★★★このﾌｧｲﾙは半製品生産入力(tgf410)で使用されています★★★
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*          　　: Rev 14.10.17 共通ﾚｼﾋﾟを複写する場合、削除済み食材は省く by 西野
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
    Dim xIdx
    Dim xNewStartDate                   '新開始日
    Dim xCommonRecipeTorokuryo          '共通レシピ登録量
    Dim xNewRecipeTorokuryo             '新レシピ登録量
    Dim xMenuKubunName
    Dim xWidth
    Dim xNewRecipeDisp                  '新レシピ表示(半製品レシピで店舗単位の場合新レシピ非表示)
    Dim xYoyakubiEndDay
    Dim xYoyakubiEndDayChkDate
    Dim xChkMenuGenkaKoshinFlgSyokiDisp '更新ボタン横チェックボックス表示するかの判断 (業態ﾒﾆｭｰで、業態/店舗が初期表示の時非表示となる)
	
On Error Resume Next

    '編集可否判断
    apRecipeHtml_IsEditable = True
    If apReferenceFlg = 1 Then
        apRecipeHtml_IsEditable = False
    End If
    
    if apintRecipePhase = P_CON_SHORI_MODE_MENU then
    '■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
        If xMenuTbl(P_CON_MENU_NEW_YOYAKUBI,0) <> "9999/99/99" Then
            xNewStartDate = xMenuTbl(P_CON_MENU_NEW_YOYAKUBI,0)
        Else
            xNewStartDate = apstrSysDate
        End If
    else
    '■■■半製品ﾚｼﾋﾟ■■■
        If xMenuTbl(P_CON_HANSEIHIN_NEW_KAISIBI,0) <> "9999/99/99" Then
            xNewStartDate = xMenuTbl(P_CON_HANSEIHIN_NEW_KAISIBI,0)
        Else
            xNewStartDate = apstrSysDate
        End If
        if apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO Then
            xNewRecipeDisp = "display:none;"
        end if
    end if

    If apintRecipePhase = P_CON_SHORI_MODE_MENU Then
        xMenuKubunName = "メニュー情報"
        xWidth = 950
        if apMenuSiyoFlg = P_CON_GYOTAIMENU and apintDefaultRecipeSetteiTani = P_CON_RECIPEKBN_GYOTAITENPO and apintDefaultRecipeSetteiTani = P_CON_RECIPEKBN_GYOTAI then
            xChkMenuGenkaKoshinFlgSyokiDisp = "display:none;"
        end if
    Else
        if apRecipeHtml_IsEditable then
            xWidth = 1100
        else
            xWidth = 1000
        end if
        xMenuKubunName = "半製品情報"
        If xCommonRecipeCnt > 0 Then
            xCommonRecipeTorokuryo = xCommonRecipeTbl(P_CON_RECIPE_TOROKURYO,0)
        Else
            xCommonRecipeTorokuryo = 1
        End If
        If xNewRecipeCnt > 0 Then
            xNewRecipeTorokuryo = xNewRecipeTbl(P_CON_RECIPE_TOROKURYO,0)
        Else
            xNewRecipeTorokuryo = 1
        End If
    End If
	
    xYoyakubiEndDay = DateAdd("d",180,left(cfSetDatetime(),10))
    xYoyakubiEndDayChkDate = replace(xYoyakubiEndDay,"/","")
		
	
%>
<form name="frmRecipeSettei">

<%'***** メッセージ表示部 *****%>
<div id="divRacipeSetteiLayer_Message" style="display:none; width:<%=xWidth%>px;">
    <table width="100%" height="100%">
    <tr>
        <td class="forMessage divMessage cell_center" style="vertical-align:middle;" id="cellRacipeSetteiLayer_Message">
        </td>
    </tr>
    </table>
</div>

<div id="divMenuRecipeMeisai" style="width:<%=xWidth%>px;">
		
    <%'***** ヘッダ部 *****%>
    <table width="100%" class="tbl_radius tbl_shadow cell_noborder">
        <tr>
            <td class="cell_left" width="50%">
                <%
                If apintRecipePhase = P_CON_SHORI_MODE_MENU Then
                    If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
                        Response.Write("業態名：" & apstrSelGyotaiTenpoNm)
                    Else
                        Response.Write("店舗名：" & apstrSelGyotaiTenpoNm)
                    End If
                Else
                    If apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO Then
                        Response.Write("&nbsp;")
                    Else
                        Response.Write("店舗名：" & apstrSelGyotaiTenpoNm)
                    End If
                End If
                %>
            </td>
            <td class="cell_right" width="50%">
                <%If apintRecipePhase = P_CON_SHORI_MODE_MENU Then%>
                <table class="cell_right">
                    <tr>
                        <td class="cell_right" style="padding-left:290px;">
                            レシピ設定単位&nbsp;
                        </td>
                        <td>
                            <select id="selRecipeSetteiTani" name="selRecipeSetteiTani" onchange="asRecipeDispChangeSetteiTani();">
                                <%If apMenuSiyoFlg = P_CON_GYOTAIMENU Then%>
                                <option value="<%=P_CON_RECIPEKBN_GYOTAI%>" <%if cint(apintDefaultRecipeSetteiTani) = P_CON_RECIPEKBN_GYOTAI then%>selected<%end if%>>業態</option>
                                <option value="<%=P_CON_RECIPEKBN_GYOTAITENPO%>" <%if cint(apintDefaultRecipeSetteiTani) = P_CON_RECIPEKBN_GYOTAITENPO then%>selected<%end if%>>業態/店舗</option>
                                <%Else%>
                                <option value="<%=P_CON_RECIPEKBN_GYOTAITENPO%>" <%if cint(apintDefaultRecipeSetteiTani) = P_CON_RECIPEKBN_GYOTAITENPO then%>selected<%end if%>>業態/店舗</option>
                                <option value="<%=P_CON_RECIPEKBN_TENPO%>" <%if cint(apintDefaultRecipeSetteiTani) = P_CON_RECIPEKBN_TENPO then%>selected<%end if%>>店舗</option>
                                <%End If%>
                            </select>
                        </td>
                    </tr>
                </table>
                <%Else%>
                &nbsp;
                <%End If%>
                <%
                If apintZeiHyojiKbn = G_CON_TAX_HYOJI_KUBUN_INCLUDE Then
                    Response.Write("※単価・金額は税込で表示されています。")
                Else
                    Response.Write("※単価・金額は税抜で表示されています。")
                End If 
                %>
            </td>
        </tr>
    </table>

    <%'***** メニュー情報部 *****%>
    <div class="LargeSegmentBlock" style="width:100%">
        <div class="LargeSegmentTitleHeader" style="width:100%">
            <table width="100%">
            <tbody>
            <tr>
                <td class="cell_left">
                    <%=xMenuKubunName%>
                </td>
                <td class="cell_right">
                    <img src="<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>" id="idMenuHeader" class="img_button img_right" width="20px" height="20px" alt="<%=xMenuKubunName%>の表示切替">
                </td>
            </tr>
            </tbody>
            </table>
        </div>
        <div class="LargeSegmentMeisai" style="width:100%" id="divMenuInfo">
            <%If apintRecipePhase = P_CON_SHORI_MODE_MENU Then%>
            <table width="650px">
            <tr>
                <td style="width:18%" class="common_search_cell_header">メニューコード</td>
                <td style="width:33%" class="cell_field_odd">
                    <%=apstrMenuCd%>
                </td>
                <td style="width:18%" class="common_search_cell_header">新メニュー開始日</td>
                <td style="width:33%" class="cell_field_odd">
                    <%if xMenuTbl(P_CON_MENU_NEW_YOYAKUBI,0) <> "9999/99/99" then%>
                        <%=xMenuTbl(P_CON_MENU_NEW_YOYAKUBI,0)%>
                    <%else%>
                        &nbsp;
                    <%end if%>
                </td>
            </tr>
            <tr>
                <td class="common_search_cell_header">メニュー名称</td>
                <td class="cell_field_odd">
                    <%=xMenuTbl(P_CON_MENU_MEISYO,0)%>
                </td>
                <td class="common_search_cell_header">新メニュー名称</td>
                <td class="cell_field_odd">
                    <%=xMenuTbl(P_CON_MENU_NEW_MEISYO,0)%>
                </td>
            </tr>	    
            <tr>
                <td class="common_search_cell_header">売価</td>
                <td class="cell_field_odd">
                    <%=afCommaEdit(xMenuTbl(P_CON_MENU_BAIKA,0))%>
                </td>
                <td class="common_search_cell_header">新売価</td>
                <td class="cell_field_odd">
                    <%=afCommaEdit(xMenuTbl(P_CON_MENU_NEW_BAIKA,0))%>
                </td>
            </tr>	    
            <tr>
                <td class="common_search_cell_header">原価</td>
                <td class="cell_field_odd">
                    <%=afCommaEdit(cfRoundFormatNumber(xMenuTbl(P_CON_MENU_GENKA,0), 2))%>
                </td>
                <td class="common_search_cell_header">新原価</td>
                <td class="cell_field_odd">
                    <%=afCommaEdit(cfRoundFormatNumber(xMenuTbl(P_CON_MENU_NEW_GENKA,0), 2))%>
                </td>
            </tr>	    
            <tr>
                <td class="common_search_cell_header">原価率</td>
                <td class="cell_field_odd">
                    <%=afCommaEdit(cfRoundFormatNumber(xMenuTbl(P_CON_MENU_GENKARITU,0),2))%>
                </td>
                <td class="common_search_cell_header">新原価率</td>
                <td class="cell_field_odd">
                    <%=afCommaEdit(cfRoundFormatNumber(xMenuTbl(P_CON_MENU_NEW_GENKARITU,0),2))%>
                </td>
            </tr>	
            </table>
            <%Else%>
            <table width="650px">
            <tr>
                <td style="width:18%" class="common_search_cell_header">食材コード</td>
                <td style="width:33%" class="cell_field_odd">
                    <%=apstrMenuCd%>
                </td>
                <td style="width:18%" class="common_search_cell_header">新開始日</td>
                <td style="width:33%" class="cell_field_odd">
                    <%if xMenuTbl(P_CON_HANSEIHIN_NEW_KAISIBI,0) <> "9999/99/99" then%>
                        <%=xMenuTbl(P_CON_HANSEIHIN_NEW_KAISIBI,0)%>
                    <%else%>
                        &nbsp;
                    <%end if%>
                </td>
            </tr>
            <tr>
                <td class="common_search_cell_header" rowspan="2">食材名称</td>
                <td class="cell_field_odd" rowspan="2">
                    <%=xMenuTbl(P_CON_HANSEIHIN_MEISYO,0)%>
                </td>		
                <td class="common_search_cell_header">原価</td>
                <td class="cell_field_odd">
                    <%=afCommaEdit(cfRoundFormatNumber(xMenuTbl(P_CON_HANSEIHIN_GENKA,0),2))%>
                </td>
            </tr>
            <tr>
                <td class="common_search_cell_header">新原価</td>
                <td class="cell_field_odd">
                    <%=afCommaEdit(cfRoundFormatNumber(xMenuTbl(P_CON_HANSEIHIN_NEW_GENKA,0),2))%>
                </td>
            </tr>
            </table>
            <%End If%>
        </div>
    </div>


    <%'***** 共通レシピ情報部 *****%>
    <div class="LargeSegmentBlock" style="width:100%">
        <div class="LargeSegmentTitleHeader" style="width:100%">
            <table width="100%">
            <tbody>
            <tr>
                <td class="cell_left">
                    共通レシピ情報
                </td>
                <td class="cell_right">
                    <img src="<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>" id="idCommonRecipeHeader" class="img_button img_right" width="20px" height="20px" alt="共通レシピ情報の表示切替">
                </td>
            </tr>
            </tbody>
            </table>
        </div>

        <div class="LargeSegmentMeisai" style="width:100%" id="divCommonRecipe">

            <table>
            <tr>
                <td>
                    <table align="center" class="cell_noborder">
                    <tr>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_FOODCD)%>" class="common_search_cell_header cell_center">食材コード</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_FOODNM)%>" class="common_search_cell_header cell_center">食材名称【規格】</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_AMOUNT)%>" class="common_search_cell_header cell_center">使用数量</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_COOK_TANNI)%>" class="common_search_cell_header cell_center">調理<br>単位</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_TANKA)%>" class="common_search_cell_header cell_center">単価</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_MONEY)%>" class="common_search_cell_header cell_center">金額</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_CALORIE)%>" class="common_search_cell_header cell_center">ｶﾛﾘｰ</td>
                        <%If apRecipeHtml_IsEditable then%>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_HACCHU)%>" class="common_search_cell_header cell_center">発注<br>制御</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_DELETE)%>" class="common_search_cell_header cell_center">
                            <img src="<%=P_CON_IMG_BTN_ALLDELETE%>" id="imgCommonRecipeSyokuzaiAllDelete" 
                                 class="img_button img_right referenceClass" height="100%">
                        </td>
                        <%End If%>
                    </tr>
                    </table>
                    <div id="divCommonRecipeDetail">
                        <%Call asRecipeDetailHtml(xCommonRecipeTbl,P_CON_RECIPE_COMMON,xCommonRecipeCnt)%>
                    </div>
                </td>
                <td width="5px">
                    &nbsp;
                </td>
                <td style="vertical-align:bottom;">
                    <%If apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN Then%>
                    <table class="RecipeMeisai">
                    <tr>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_REGISTAMOUNT)%>" class="common_search_cell_header cell_center">レシピ<br>登録量</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_ZAIKO_TANNI)%>" class="common_search_cell_header cell_center">在庫<br>管理単位</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_GENKA)%>" class="common_search_cell_header cell_center">原価</td>
                    </tr>
                    <tr>
                        <td class="cell_field_odd cell_center">
                            <%If apRecipeHtml_IsEditable then%>
                                <input type="text" id="hidCommonRecipeTorokuryo" name="hidCommonRecipeTorokuryo" value="<%=cfRoundFormatNumber(xCommonRecipeTorokuryo,3)%>" onBlur="asMathTotalKingaku(0,1)" style="width:100%; text-align:right;ime-mode:disabled;" maxlength="10" onchange="$('#hidInputMeisaiModify').val('true');">
                            <%else%>
                                <%=cfRoundFormatNumber(xCommonRecipeTorokuryo,3)%>
                                <input type="hidden" id="hidCommonRecipeTorokuryo" name="hidCommonRecipeTorokuryo" value="<%=cfRoundFormatNumber(xCommonRecipeTorokuryo,3)%>">
                            <%end if%>
                        </td>
                        <td class="cell_field_odd cell_center">
                            <%=xMenuTbl(P_CON_HANSEIHIN_ZAIKOKANRITANI,0)%>
                        </td>
                        <td class="cell_field_odd cell_right" style="word-break:break-all;">
                            <span id="spanCommonRecipeTorokuryoGenka">&nbsp;</span>
                        </td>
                    </tr>
                    </table>
                    <%Else%>
                    &nbsp;
                    <%End If%>
                </td>
            </tr>
            </table>
        </div>
    </div>


    <%'***** 新レシピ情報部 *****%>
    <div class="LargeSegmentBlock" style="width:100%;<%=xNewRecipeDisp%>">
        <div class="LargeSegmentTitleHeader" style="width:100%">
            <table width="100%">
            <tbody>
            <tr>
                <td class="cell_left">
                    新レシピ情報
                </td>
                <td class="cell_right">
                    <img src="<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>" id="idNewRecipeHeader" class="img_button img_right" width="20px" height="20px" alt="新レシピ情報の表示切替">
                </td>
            </tr>
            </tbody>
            </table>
        </div>

        <div class="LargeSegmentMeisai" style="width:100%" id="divNewRecipe">
            <%If apRecipeHtml_IsEditable Then%>
            <table>
            <tr>
                <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_FOODCD)%>" class="cell_left">
                    <div id="divCommonRecipeCopy"><span class="divLinkClass referenceClass" id="spanCommonRecipeCopy" style="width:120px;"> 共通レシピを複写</span></div>
                </td>
                <td class="cell_left">&nbsp;</td>
                <td class="cell_left">&nbsp;</td>
            </tr>
            <tr>
                <td class="common_search_cell_header cell_center">
                    新開始日
                </td>
                <td class="cell_field_odd cell_left">
                    <input type="text" id="selNewStartYear" class="txtNum4" maxlength="4" onchange="afGetYoubiRecipeSetteiDisp();$('#hidInputMeisaiModify').val('true');" value="<%=Cint(Left(xNewStartDate,4))%>">
                    年&nbsp;
                    <select name="selNewStartMonth" id="selNewStartMonth" size="1" class="selNum2" onchange="afGetYoubiRecipeSetteiDisp();$('#hidInputMeisaiModify').val('true');" value="<%=Cint(Left(apstrKiten,4))%>">
                        <%For xIdx = 1 To 12%>
                        <option value='<% = cfZeroFmt(xIdx,2) %>' <%If xIdx = Cint(Mid(xNewStartDate,6,2)) Then Response.Write("selected") End If%>><%=xIdx%></option>
                        <%Next%>		
                    </select>&nbsp;月&nbsp;
                    <select name="selNewStartDay" id="selNewStartDay" size="1" class="selNum2" onchange="afGetYoubiRecipeSetteiDisp();$('#hidInputMeisaiModify').val('true');" value="<%=Cint(Left(apstrKiten,4))%>">
                        <%For xIdx = 1 To 31%>
                        <option value='<% = cfZeroFmt(xIdx,2) %>' <%If xIdx = Cint(Right(xNewStartDate,2)) Then Response.Write("selected") End If%>><%=xIdx%></option>
                        <%Next%>
                    </select>&nbsp;日&nbsp;
                    <font id='YoubiRecipeSettei'></font>&nbsp;&nbsp;
                    <img id="idNewStartCalender" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('selNewStartYear','selNewStartMonth','selNewStartDay','新開始日','',afGetYoubiRecipeSetteiDisp,'<%= Cint(Left(xNewStartDate,4)) - URIAGE_YEARRANGE_INPUT %>','<%=xYoyakubiEndDay%>',document.body.scrollTop+this.getBoundingClientRect().top,document.body.scrollLeft+this.getBoundingClientRect().left);csSetPopupSizeSecond();">
                </td>
                <td class="cell_left">
                    <font color="red">&nbsp;※新開始日は<%If apintRecipePhase = P_CON_SHORI_MODE_MENU Then%>メニューマスタの新開始日<%Else%>企業食材マスタの新半製品開始日<%End If%>と連動しています</font>
                </td>
            </tr>
            </table>
            <%End If%>
                	
                
            <table>
            <tr>
                <td>
                    <table align="center" class="cell_noborder">
                    <tr>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_FOODCD)%>" class="common_search_cell_header cell_center">食材コード</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_FOODNM)%>" class="common_search_cell_header cell_center">食材名称【規格】</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_AMOUNT)%>" class="common_search_cell_header cell_center">使用数量</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_COOK_TANNI)%>" class="common_search_cell_header cell_center">調理<br>単位</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_TANKA)%>" class="common_search_cell_header cell_center">単価</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_MONEY)%>" class="common_search_cell_header cell_center">金額</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_CALORIE)%>" class="common_search_cell_header cell_center">ｶﾛﾘｰ</td>
                        <%If apRecipeHtml_IsEditable then%>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_HACCHU)%>" class="common_search_cell_header cell_center">発注<br>制御</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_DELETE)%>" class="common_search_cell_header cell_center">
                            <img src="<%=P_CON_IMG_BTN_ALLDELETE%>" id="imgNewRecipeSyokuzaiAllDelete" 
                                 class="img_button img_right referenceClass" height="100%">
                        </td>
                        <%End If%>
                    </tr>
                    </table>
                        
                    <div id="divNewRecipeDetail">
                        <%Call asRecipeDetailHtml(xNewRecipeTbl,P_CON_RECIPE_NEW,xNewRecipeCnt)%>
                    </div>

                </td>
                <td width="5px">
                    &nbsp;
                </td>
                <td style="vertical-align:bottom;">
                    <%If apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN Then%>
                    <table class="RecipeMeisai">
                    <tr>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_REGISTAMOUNT)%>" class="common_search_cell_header cell_center">レシピ<br>登録量</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_ZAIKO_TANNI)%>" class="common_search_cell_header cell_center">在庫<br>管理単位</td>
                        <td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_GENKA)%>" class="common_search_cell_header cell_center">原価</td>
                    </tr>
                    <tr>
                        <td class="cell_field_odd cell_center">
                            <%If apRecipeHtml_IsEditable then%>
                                <input type="text" id="hidNewRecipeTorokuryo" name="hidNewRecipeTorokuryo" style="width:100%; text-align:right;ime-mode:disabled;" maxlength="10" value="<%=cfRoundFormatNumber(xNewRecipeTorokuryo,3)%>" onBlur="asMathTotalKingaku(2,1)" onchange="$('#hidInputMeisaiModify').val('true');">
                            <%else%>
                                <%=cfRoundFormatNumber(xNewRecipeTorokuryo,3)%>
                                <input type="hidden" id="hidNewRecipeTorokuryo" name="hidNewRecipeTorokuryo" value="<%=cfRoundFormatNumber(xNewRecipeTorokuryo,3)%>">
                            <%end if%>
                        </td>
                        <td class="cell_field_odd cell_center">
                            <%=xMenuTbl(P_CON_HANSEIHIN_ZAIKOKANRITANI,0)%>
                        </td>
                        <td class="cell_field_odd cell_right" style="word-break:break-all;">
                            <span id="spanNewRecipeTorokuryoGenka">&nbsp;</span>
                        </td>
                    </tr>
                    </table>
                    <%Else%>
                    &nbsp;
                    <%End If%>
                </td>
            </tr>
            </table>
        </div>
    </div>
	
    <input type="hidden" id="hidMenuPhase"                 name="hidMenuPhase"                 value="<%=apintRecipePhase%>">
    <input type="hidden" id="hidSelMenuCd"                 name="hidSelMenuCd"                 value="<%=apstrMenuCd%>">
    <input type="hidden" id="hidDefRecipeTani"             name="hidDefRecipeTani"             value="<%=apintDefaultRecipeSetteiTani%>">
    <input type="hidden" id="hidMenuSiyoFlg"               name="hidMenuSiyoFlg"               value="<%=apMenuSiyoFlg%>">
    <input type="hidden" id="hidActiveRecipeTani"          name="hidActiveRecipeTani"          value="<%=apintDefaultRecipeSetteiTani%>">
    <input type="hidden" id="hidActiveFirstSecondKbn"      name="hidActiveFirstSecondKbn"      value="1">
    <input type="hidden" id="hidHanseihinRecipeTani"       name="hidHanseihinRecipeTani"       value="<%=apintHanseihinRecipeTani%>">
    <input type="hidden" id="hidEditSearchSyokuzaiCtrlFlg" name="hidEditSearchSyokuzaiCtrlFlg" value="0">
    <input type="hidden" id="hidKaisibi"                   name="hidKaisibi"                   value="<%=apstrKaisibi%>">
    <input type="hidden" id="hidSyuryobi"                  name="hidSyuryobi"                  value="<%=apstrSyoryobi%>">
    <input type="hidden" id="hidYoyakubiEndDay"            name="hidYoyakubiEndDay"            value="<%=xYoyakubiEndDayChkDate%>">
    <input type="hidden" id="hidInputMeisaiModify"         name="hidInputMeisaiModify"         value="false" />
    <div id="divTanituSyokuzaiSearch" style="display:none;"></div>
	
	
    <%'***** フッタ部 *****%>	
    <div id="divUpdControl" style="width:100%;" class="referenceClass">
        <%If apRecipeHtml_IsEditable then%>
            <table width="100%" class="tbl_radius tbl_shadow cell_noborder">
            <tr>
                <td width="*" class="cell_right">
                    <div id="divChkMenuGenkaKoshinFlg" style="<%=xChkMenuGenkaKoshinFlgSyokiDisp%>">
                    <%If (apintRecipePhase = P_CON_SHORI_MODE_MENU) or (apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO) Then%>
                        <label for="chkMenuGenkaKoshinFlg">
                            <input type="checkbox" class="Search_Condition_rdo_Code" name="chkMenuGenkaKoshinFlg" id="chkMenuGenkaKoshinFlg" onclick="$('#hidInputMeisaiModify').val('true');">
                            レシピ設定によりメニュー原価を更新</label>
                    <%else%>
                        &nbsp;
                    <%end if%>
                    </div>
                </td>
                <td width="90px">
                    <img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" id="imgRecipeSyokuzaiKoshin" alt="更新" class="img_right img_button">
                </td>
             </tr>
            </table>
        <%end if%>
    </div>
		
</div>

</form>
<%
	
end sub

Sub asRecipeDetailHtml(byval xTbl,byval xNewOldKbn,byval xRecipeCnt)
'************************************************************************
'*	ファイル名	: Sub asRecipeDetailHtml
'*	版数		: 001
'*	機能概要	: レシピ情報表示詳細
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'************************************************************************
	Dim xIdx
	Dim xActiveRecipeCnt
	Dim xNewOldDisp
	Dim xParamDisp

	Dim xFirstRecipeCnt
	Dim xSecondRecipeCnt
	Dim xActiveFirstSecondKbn	'1:第一レシピ 2:第二レシピ
	Dim xSecondRecipeDataFlg
	Dim xMeisaiTuikabuMongon

	Dim xkeyBreakRecipeKbn
	Dim xMeisaiClass			'明細行のクラス
	
	if xNewOldKbn = P_CON_RECIPE_COMMON then
		xNewOldDisp = "Common"
	else
		xNewOldDisp = "New"
	end if
	
	xParamDisp = xNewOldDisp & "First"
		
	xActiveRecipeCnt = 0
	xFirstRecipeCnt = 0
	xSecondRecipeCnt = 0
	xSecondRecipeDataFlg = false
	xActiveFirstSecondKbn = 1
	
	
	'合計行の横幅をセット
	Dim xTotalWidth1
	Dim xTotalWidth2
	Dim xTotalWidth3
	Dim xTotalWidth4
	
	xTotalWidth1 = P_CON_RECIPE_INFO_WIDTH_FOODCD+P_CON_RECIPE_INFO_WIDTH_FOODNM+P_CON_RECIPE_INFO_WIDTH_AMOUNT+P_CON_RECIPE_INFO_WIDTH_COOK_TANNI+P_CON_RECIPE_INFO_WIDTH_TANKA+36
	If apRecipeHtml_IsEditable = false Then
		xTotalWidth1 = xTotalWidth1 + 4
	end if
	xTotalWidth2 = P_CON_RECIPE_INFO_WIDTH_MONEY
	xTotalWidth3 = P_CON_RECIPE_INFO_WIDTH_CALORIE
	xTotalWidth4 = P_CON_RECIPE_INFO_WIDTH_HACCHU+P_CON_RECIPE_INFO_WIDTH_DELETE+8
	
	
	xMeisaiTuikabuMongon = "※Enterキー押下で、食材が検索されます。"
	
	xkeyBreakRecipeKbn = apintDefaultRecipeSetteiTani
%>
	<%if xRecipeCnt > 0 then%>
		<%for xIdx=0 to ubound(xTbl,2)%>
			<%if cint(xTbl(P_CON_RECIPE_RECIPEKBN,xIdx)) <> cint(xkeyBreakRecipeKbn) then%>
			<%'■■■レシピ区分判断 第二レシピ■■■%>
				<%if xSecondRecipeCnt = 0 then%>
				<%'■■■第二レシピ 初め■■■
					xFirstRecipeCnt = xActiveRecipeCnt
					xParamDisp = xNewOldDisp & "Second"
					xActiveRecipeCnt = 0
					xSecondRecipeDataFlg = true
					xActiveFirstSecondKbn = 2
					xkeyBreakRecipeKbn = xTbl(P_CON_RECIPE_RECIPEKBN,xIdx)
					
					if xFirstRecipeCnt = 0 then
					'●●●●●第一レシピなし 追加用枠組みだけ作成●●●●●%>
						<div id="div<%=xNewOldDisp%>FirstRecipe">
							<div id="div<%=xNewOldDisp%>FirstRecipeMeisai">
					<%end if
					'●●●●●第一レシピ合計行（始）●●●●●%>
							</div><%'明細（追加部終了）%>
						<%If apRecipeHtml_IsEditable Then%>
							<div id="div<%=xNewOldDisp%>FirstSummary" class="referenceClass">
							<br>
							<table width="100%" align="center">
							<tr>
								<td class="cell_field_odd" width="<%=P_CON_RECIPE_INFO_WIDTH_FOODCD%>px">
							    	<input type="text" value="" style="width:100%; text-align:right;" id="hid<%=xNewOldDisp%>FirstSearchSyokuzaiCd" style="ime-mode:disabled;" maxlength="13" onkeypress="asEditSyokuzaiKeyPress(event.keyCode,<%=xNewOldKbn%>,1);">
								</td>
								<td class="cell_field_odd" width="*">
					    			<font color="red"><%=xMeisaiTuikabuMongon%></font>
								</td>
								<td class="cell_field_odd cell_center" width="<%=P_CON_RECIPE_INFO_WIDTH_DELETE%>px">
							    	<input type="button" style="width:100%;" value="検索" name="searchButtun" onclick="asOpenSyokuzaiSubWin(<%=xNewOldKbn%>,1);">
								</td>
							</tr>
							</table>
							</div>	<%'summary div 終了%>
						<%End If%>
						<table width="100%" class="cell_noborder">
						<tr>
							<td class="common_search_cell_header cell_right" width="<%=xTotalWidth1%>px">
						    	合計
							</td>
							<td class="cell_field_odd cell_right" width="<%=xTotalWidth2%>px" style="word-break:break-all;">
						    	<span id="span<%=xNewOldDisp%>FirstRecipeTotalKingaku">&nbsp;</span>
						    	<input type="hidden" id="id<%=xNewOldDisp%>FirstRecipeTotalKingaku" value="0">
							</td>
							<td class="cell_field_odd cell_right" width="<%=xTotalWidth3%>px" style="word-break:break-all;">
						    	<span id="span<%=xNewOldDisp%>FirstRecipeTotalCalory">&nbsp;</span>
						    	<input type="hidden" id="id<%=xNewOldDisp%>FirstRecipeTotalCalory" value="0">
							</td>
							<%If apRecipeHtml_IsEditable Then%>
							<td class="common_search_cell_header" width="<%=xTotalWidth4%>px">
						    	&nbsp;
							</td>
							<%end if%>
						</tr>
						</table>
					</div><%'First終了div%>
					<%'●●●●●第一レシピ合計行（終）●●●●●%>
				<%end if%>		
			<%end if%>			
			<%if xActiveRecipeCnt = 0 then%>
				<div id="div<%=xParamDisp%>Recipe" <%if cint(xTbl(P_CON_RECIPE_RECIPEKBN,xIdx)) <> cint(apintDefaultRecipeSetteiTani) then%>style="display:none;"<%end if%>>
					<div id="div<%=xParamDisp%>RecipeMeisai">
			<%end if%>						
			<%
				if cint(xTbl(P_CON_RECIPE_TENPOMISYOKUZAIFLG,xIdx)) = 1 then
					xMeisaiClass = "cell_TenpoMisetteiSyokuzai"
				else
					xMeisaiClass = "cell_field_odd"
				end if
			%>
					<div id="div<%=xParamDisp%>RecipeData<%=xActiveRecipeCnt%>">
					<table width="100%" class="cell_noborder">
					<tr>
						<%'食材ｺｰﾄﾞ%>
						<td class="<%=xMeisaiClass%> cell_right" width="<%=P_CON_RECIPE_INFO_WIDTH_FOODCD%>px" style="word-break:break-all;">
					    	<%=cstr(xTbl(P_CON_RECIPE_SYOKUZAICD,xIdx))%>
						</td>
						<%'食材名称%>
						<td class="<%=xMeisaiClass%>" width="<%=P_CON_RECIPE_INFO_WIDTH_FOODNM%>px" style="word-break:break-all;">
							<%if cstr(xTbl(P_CON_RECIPE_KIKAKU,xIdx)) = "" then%>
								<%=cstr(xTbl(P_CON_RECIPE_SYOKUZAINM,xIdx))%>
							<%else%>
					    		<%=cstr(xTbl(P_CON_RECIPE_SYOKUZAINM,xIdx)) & " 【" & cstr(xTbl(P_CON_RECIPE_KIKAKU,xIdx)) & "】"%>
					    	<%end if%>
						</td>
						<%'使用数量%>
						<td class="<%=xMeisaiClass%> cell_right" width="<%=P_CON_RECIPE_INFO_WIDTH_AMOUNT%>px">
							<%If apRecipeHtml_IsEditable Then%>
					    	<input type="text" id="txt<%=xParamDisp%>RecipeSuryo<%=xActiveRecipeCnt%>" name="txt<%=xParamDisp%>RecipeSuryo<%=xActiveRecipeCnt%>" value="<%=ccur(xTbl(P_CON_RECIPE_SIYOSURYO,xIdx))%>" style="width:100%;text-align:right;ime-mode:disabled;" maxlength="10" onBlur="asMathKingaku(<%=xActiveRecipeCnt%>,<%=xNewOldKbn%>,<%=xActiveFirstSecondKbn%>)" onchange="$('#hidInputMeisaiModify').val('true');">
					    	<%Else%>
					    	<%=CCur(xTbl(P_CON_RECIPE_SIYOSURYO,xIdx))%>
					    	<%End If%>
						</td>
						<%'単位%>
						<td class="<%=xMeisaiClass%> cell_center" width="<%=P_CON_RECIPE_INFO_WIDTH_COOK_TANNI%>px" style="word-break:break-all;">
					    	<%=CStr(xTbl(P_CON_RECIPE_TANINM,xIdx))%>
						</td>
						<%'単価%>
						<td class="<%=xMeisaiClass%> cell_right" width="<%=P_CON_RECIPE_INFO_WIDTH_TANKA%>px" style="word-break:break-all;">
					    	<%=afCommaEdit(cfRoundFormatNumber(CCur(xTbl(P_CON_RECIPE_TANKA,xIdx)),2))%>
						</td>
						<%'金額%>
						<td class="<%=xMeisaiClass%> cell_right" width="<%=P_CON_RECIPE_INFO_WIDTH_MONEY%>px" style="word-break:break-all;">
					    	<span id="span<%=xParamDisp%>RecipeKingaku<%=xActiveRecipeCnt%>">
					    		<%=afCommaEdit(cfRoundFormatNumber(CCur(xTbl(P_CON_RECIPE_SIYOSURYO,xIdx)) * ccur(xTbl(P_CON_RECIPE_TANKA,xIdx)),2))%>
					    	</span>
						</td>
						<%'ｶﾛﾘｰ%>
						<td class="<%=xMeisaiClass%> cell_right" width="<%=P_CON_RECIPE_INFO_WIDTH_CALORIE%>px" style="word-break:break-all;">
					    	<span id="span<%=xParamDisp%>RecipeSumCalory<%=xActiveRecipeCnt%>">
					    		<%=afCommaEdit(cfRoundFormatNumber(CCur(xTbl(P_CON_RECIPE_SIYOSURYO,xIdx)) * ccur(xTbl(P_CON_RECIPE_CALORIE,xIdx)),2))%>
					    	</span>
						</td>
						<%'発注制御%>
						<%If apRecipeHtml_IsEditable Then%>
						<td class="<%=xMeisaiClass%> cell_center" width="<%=P_CON_RECIPE_INFO_WIDTH_HACCHU%>px">
					    	<input type="checkbox" id="chk<%=xParamDisp%>RecipeHattyuCtrl<%=xActiveRecipeCnt%>" name="chk<%=xParamDisp%>RecipeHattyuCtrl<%=xActiveRecipeCnt%>" value="<%=xParamDisp%>" onclick="$('#hidInputMeisaiModify').val('true');" <%if cint(xTbl(P_CON_RECIPE_HATTYUCNTLKBN,xIdx)) = 1 then%>checked="checked"<%End If%> <%If Not apRecipeHtml_IsEditable Then%>disabled<%End If%>>
						</td>							
						<td class="<%=xMeisaiClass%> cell_center" width="<%=P_CON_RECIPE_INFO_WIDTH_DELETE%>px">
							<%If apRecipeHtml_IsEditable Then%>
							<div style="margin-left:6px;"><img src="<% = G_CON_IMG_BTN_SUB_DELETE2 %>" id="imgSubSearch" alt="削除" class="img_center img_button referenceClass"
								 onclick="asDelSyokuzai(<%=xActiveRecipeCnt%>,<%=xNewOldKbn%>,<%=xActiveFirstSecondKbn%>);" /></div>
							<%Else%>
							&nbsp;
							<%End If%>
						</td>
						<%End If%>
					</tr>
					</table>
					<div id="div<%=xParamDisp%>RecipeDataHidden<%=xActiveRecipeCnt%>">
						<input type="hidden" id="hid<%=xParamDisp%>RecipeSyokuzaiCd<%=xActiveRecipeCnt%>" name="hid<%=xParamDisp%>RecipeSyokuzaiCd" value="<%=cstr(xTbl(P_CON_RECIPE_SYOKUZAICD,xIdx))%>">
						<input type="hidden" id="hid<%=xParamDisp%>RecipeSyokuzaiNm<%=xActiveRecipeCnt%>" name="hid<%=xParamDisp%>RecipeSyokuzaiNm" value="<%=cstr(xTbl(P_CON_RECIPE_SYOKUZAINM,xIdx))%>">
						<input type="hidden" id="hid<%=xParamDisp%>RecipeKikaku<%=xActiveRecipeCnt%>"     name="hid<%=xParamDisp%>RecipeKikaku"     value="<%=cstr(xTbl(P_CON_RECIPE_KIKAKU,xIdx))%>">
						<input type="hidden" id="hid<%=xParamDisp%>RecipeTyoritani<%=xActiveRecipeCnt%>"  name="hid<%=xParamDisp%>RecipeTyoritani"  value="<%=cstr(xTbl(P_CON_RECIPE_TANINM,xIdx))%>">
						<input type="hidden" id="hid<%=xParamDisp%>RecipeTanka<%=xActiveRecipeCnt%>"      name="hid<%=xParamDisp%>RecipeTanka"      value="<%=ccur(xTbl(P_CON_RECIPE_TANKA,xIdx))%>">
						<input type="hidden" id="hid<%=xParamDisp%>RecipeKingaku<%=xActiveRecipeCnt%>"    name="hid<%=xParamDisp%>RecipeKingaku"    value="<%=ccur(xTbl(P_CON_RECIPE_SIYOSURYO,xIdx)) * ccur(xTbl(P_CON_RECIPE_TANKA,xIdx))%>">
						<input type="hidden" id="hid<%=xParamDisp%>RecipeCalory<%=xActiveRecipeCnt%>"     name="hid<%=xParamDisp%>RecipeCalory"     value="<%=ccur(xTbl(P_CON_RECIPE_CALORIE,xIdx))%>">
						<input type="hidden" id="hid<%=xParamDisp%>RecipeSumCalory<%=xActiveRecipeCnt%>"  name="hid<%=xParamDisp%>RecipeSumCalory"  value="<%=ccur(xTbl(P_CON_RECIPE_SIYOSURYO,xIdx)) * ccur(xTbl(P_CON_RECIPE_CALORIE,xIdx))%>">
						<input type="hidden" id="hid<%=xParamDisp%>RecipeHattyuKbn<%=xActiveRecipeCnt%>"  name="hid<%=xParamDisp%>RecipeHattyuKbn"  value="<%=cint(xTbl(P_CON_RECIPE_HATTYUCNTLKBN,xIdx))%>">
						<input type="hidden" id="hid<%=xParamDisp%>RecipeSyokuzaiDelFlg<%=xActiveRecipeCnt%>"  name="hid<%=xParamDisp%>RecipeSyokuzaiDelFlg"  value="<%=cint(xTbl(P_CON_RECIPE_SYOKUZAIDELFLG,xIdx))%>">
					</div>
				</div>
				<input type="hidden" id="hid<%=xParamDisp%>RecipeDelFlg<%=xActiveRecipeCnt%>" name="hid<%=xParamDisp%>RecipeDelFlg" value="0">
			<%xActiveRecipeCnt = xActiveRecipeCnt + 1%>
		<%next%>
		<%if cint(xTbl(P_CON_RECIPE_RECIPEKBN,ubound(xTbl,2))) <> cint(xkeyBreakRecipeKbn) then%>
		<%'■■■レシピ区分判断 第二レシピの場合第一レシピ合計行記載■■■%>
			<%if xFirstRecipeCnt <> 0 and xActiveRecipeCnt = 0 then%>
			<%'●●●●●第一レシピ合計行（始）●●●●●%>
				</div><%'明細（追加部終了）%>
					<table width="100%" class="cell_noborder">
					<tr>
						<td class="common_search_cell_header cell_right" width="<%=xTotalWidth1%>px">
					    	合計
						</td>
						<td class="cell_field_odd cell_right" width="<%=xTotalWidth2%>px" style="word-break:break-all;">
					    	<span id="span<%=xParamDisp%>RecipeTotalKingaku">&nbsp;</span>
					    	<input type="hidden" id="id<%=xParamDisp%>RecipeTotalKingaku" value="0">
						</td>
						<td class="cell_field_odd cell_right" width="<%=xTotalWidth3%>px" style="word-break:break-all;">
					    	<span id="span<%=xParamDisp%>RecipeTotalCalory">&nbsp;</span>
					    	<input type="hidden" id="id<%=xParamDisp%>RecipeTotalCalory" value="0">
						</td>
						<%If apRecipeHtml_IsEditable Then%>
						<td class="common_search_cell_header" width="<%=xTotalWidth4%>px">
					    	&nbsp;
						</td>
						<%end if%>
					</tr>
					</table>
				</div><%'First終了div%>
			<%'●●●●●第一レシピ合計行（終）●●●●●%>
			<%end if%>
		<%end if%>

		<%if xActiveRecipeCnt <> 0 then%>
				</div><%'明細（追加部終了）%>
				<%If apRecipeHtml_IsEditable Then%>
				<div id="div<%=xNewOldDisp%><%if xActiveFirstSecondKbn = 1 then%>First<%else%>Second<%end if%>Summary" class="referenceClass">
					<br>
					<table width="100%" align="center">
					<tr>
						<td class="cell_field_odd" width="<%=P_CON_RECIPE_INFO_WIDTH_FOODCD%>px">
					    	<input type="text" value="" style="width:100%; text-align:right;" id="hid<%=xNewOldDisp%><%if xActiveFirstSecondKbn = 1 then%>First<%else%>Second<%end if%>SearchSyokuzaiCd" style="ime-mode:disabled;" maxlength="13" onkeypress="asEditSyokuzaiKeyPress(event.keyCode,<%=xNewOldKbn%>,<%=xActiveFirstSecondKbn%>);">
						</td>
						<td class="cell_field_odd cell_left" width="*">
					    	<font color="red"><%=xMeisaiTuikabuMongon%></font>
						</td>	
						<td class="cell_field_odd cell_center referenceClass" width="<%=P_CON_RECIPE_INFO_WIDTH_DELETE%>px">
					    	<input type="button" style="width:100%;" value="検索" name="searchButtun" onclick="asOpenSyokuzaiSubWin(<%=xNewOldKbn%>,<%=xActiveFirstSecondKbn%>);">
						</td>
					</tr>
					</table>
				</div>	<%'summary div 終了%>
				<%End If%>
				<table width="100%" class="cell_noborder">
				<tr>
					<td class="common_search_cell_header cell_right" width="<%=xTotalWidth1%>px">
						合計<!--TODO 新レシピ情報の合計と原価が表示されない原因を調査中-->
					</td>
					<td class="cell_field_odd cell_right" width="<%=xTotalWidth2%>px" style="word-break:break-all;">
						<span id="span<%=xParamDisp%>RecipeTotalKingaku">&nbsp;</span>
						<input type="hidden" id="idCommon<%=xParamDisp%>RecipeTotalKingaku" value="0">
					</td>
					<td class="cell_field_odd cell_right" width="<%=xTotalWidth3%>px" style="word-break:break-all;">
				    	<span id="span<%=xParamDisp%>RecipeTotalCalory">&nbsp;</span>
				    	<input type="hidden" id="id<%=xParamDisp%>RecipeTotalCalory" value="0">
					</td>
					<%If apRecipeHtml_IsEditable Then%>
					<td class="common_search_cell_header" width="<%=xTotalWidth4%>px">
						&nbsp;
					</td>
					<%end if%>
				</tr>
				</table>
			</div><%'終了div%>
		<%end if%>
		
		<%
		if xSecondRecipeDataFlg then
			xSecondRecipeCnt = xActiveRecipeCnt
		else
			xFirstRecipeCnt = xActiveRecipeCnt
		end if
		
		if xSecondRecipeCnt = 0 then%>
		<%'第二レシピが存在しない場合は、枠組みのみ作成%>
			<div id="div<%=xNewOldDisp%>SecondRecipe" style="display:none;">
				<div id="div<%=xNewOldDisp%>SecondRecipeMeisai">
				</div><%'明細（追加部終了）%>
			<%if apRecipeHtml_IsEditable then%>
				<div id="div<%=xNewOldDisp%>SecondSummary" class="referenceClass">
				<br>
				<table width="100%" align="center">
				<tr>
					<td class="cell_field_odd" width="<%=P_CON_RECIPE_INFO_WIDTH_FOODCD%>px">
				    	<input type="text" value="" style="width:100%; text-align:right;" id="hid<%=xNewOldDisp%>SecondSearchSyokuzaiCd" style="ime-mode:disabled;" maxlength="13"onkeypress="asEditSyokuzaiKeyPress(event.keyCode,<%=xNewOldKbn%>,2);">
					</td>
					<td class="cell_field_odd" width="*">
					   	<font color="red"><%=xMeisaiTuikabuMongon%></font>
					</td>
					<td class="cell_field_odd cell_center" width="<%=P_CON_RECIPE_INFO_WIDTH_DELETE%>px">
				    	<input type="button" style="width:100%;" value="検索" name="searchButtun" onclick="asOpenSyokuzaiSubWin(<%=xNewOldKbn%>,2);">
					</td>
				</tr>
				</table>
				</div>	<%'summary div 終了%>
			<%end if%>
			<table width="100%" class="cell_noborder">
			<tr>
				<td class="common_search_cell_header cell_right" width="<%=xTotalWidth1%>px">
			    	合計
				</td>
				<td class="cell_field_odd cell_right" width="<%=xTotalWidth2%>px" style="word-break:break-all;">
			    	<span id="span<%=xNewOldDisp%>SecondRecipeTotalKingaku">&nbsp;</span>
			    	<input type="hidden" id="id<%=xNewOldDisp%>SecondRecipeTotalKingaku" value="0">
				</td>
				<td class="cell_field_odd cell_right" width="<%=xTotalWidth3%>px" style="word-break:break-all;">
			    	<span id="span<%=xNewOldDisp%>SecondRecipeTotalCalory">&nbsp;</span>
			    	<input type="hidden" id="id<%=xNewOldDisp%>SecondRecipeTotalCalory" value="0">
				</td>
				<%If apRecipeHtml_IsEditable Then%>
				<td class="common_search_cell_header" width="<%=xTotalWidth4%>px">
			    	&nbsp;
				</td>
				<%end if%>
			</tr>
			</table>
		</div><%'Second終了div%>
		<%end if
	else
	'レシピデータ全くなし
%>
		<div id="div<%=xNewOldDisp%>FirstRecipe">
				<div id="div<%=xNewOldDisp%>FirstRecipeMeisai">
				</div><%'明細（追加部終了）%>
				<%if apRecipeHtml_IsEditable then%>
				<div id="div<%=xNewOldDisp%>FirstSummary" class="referenceClass">
					<br>
					<table width="100%" align="center">
						<tr>
							<td class="cell_field_odd" width="<%=P_CON_RECIPE_INFO_WIDTH_FOODCD%>px">
						    	<input type="text" value="" style="width:100%; text-align:right;" id="hid<%=xNewOldDisp%>FirstSearchSyokuzaiCd" style="ime-mode:disabled;" maxlength="13" onkeypress="asEditSyokuzaiKeyPress(event.keyCode,<%=xNewOldKbn%>,1);">
							</td>
							<td class="cell_field_odd" width="*">
					    		<font color="red"><%=xMeisaiTuikabuMongon%></font>
							</td>			
							<td class="cell_field_odd cell_center" width="<%=P_CON_RECIPE_INFO_WIDTH_DELETE%>px">
						    	<input type="button" style="width:100%;" value="検索" name="searchButtun" onclick="asOpenSyokuzaiSubWin(<%=xNewOldKbn%>,1);">
							</td>
						</tr>
					</table>
				</div>
				<%end if%>
				<table width="100%" class="cell_noborder">
				<tr>
					<td class="common_search_cell_header cell_right" width="<%=xTotalWidth1%>px">
				    	合計<!--TODO 新レシピ情報の合計と原価が表示されない原因を調査中-->
					</td>
					<td class="cell_field_odd cell_right" width="<%=xTotalWidth2%>px" style="word-break:break-all;">
				    	<span id="span<%=xNewOldDisp%>FirstRecipeTotalKingaku">&nbsp;</span>
				    	<input type="hidden" id="id<%=xNewOldDisp%>FirstRecipeTotalKingaku" value="0">
					</td>
					<td class="cell_field_odd cell_right" width="<%=xTotalWidth3%>px" style="word-break:break-all;">
				    	<span id="span<%=xNewOldDisp%>FirstRecipeTotalCalory">&nbsp;</span>
				    	<input type="hidden" id="id<%=xNewOldDisp%>FirstRecipeTotalCalory" value="0">
					</td>
					<%If apRecipeHtml_IsEditable Then%>
					<td class="common_search_cell_header" width="<%=xTotalWidth4%>px">
				    	&nbsp;
					</td>
					<%end if%>
				</tr>
				</table>
		</div>
		<div id="div<%=xNewOldDisp%>SecondRecipe" style="display:none;">
			<div id="div<%=xNewOldDisp%>SecondRecipeMeisai">
			</div><%'明細（追加部終了）%>
			<%if apRecipeHtml_IsEditable then%>
			<div id="div<%=xNewOldDisp%>SecondSummary" class="referenceClass">
			<br>
			<table width="100%" align="center">
				<tr>
					<td class="cell_field_odd" width="<%=P_CON_RECIPE_INFO_WIDTH_FOODCD%>px">
				    	<input type="text" value="" style="width:100%; text-align:right;" id="hid<%=xNewOldDisp%>SecondSearchSyokuzaiCd" style="ime-mode:disabled;" maxlength="13" onkeypress="asEditSyokuzaiKeyPress(event.keyCode,<%=xNewOldKbn%>,2);">
					</td>
					<td class="cell_field_odd" width="*">
					   	<font color="red"><%=xMeisaiTuikabuMongon%></font>
					</td>
					<td class="cell_field_odd cell_center" width="<%=P_CON_RECIPE_INFO_WIDTH_DELETE%>px">
				    	<input type="button" style="width:100%;" value="検索" name="searchButtun" onclick="asOpenSyokuzaiSubWin(<%=xNewOldKbn%>,2);">
					</td>
				</tr>
			</table>
			</div>
		<%end if%>
		<table width="100%" class="cell_noborder">
		<tr>
			<td class="common_search_cell_header cell_right" width="<%=xTotalWidth1%>px" style="word-break:break-all;">
		    	合計
			</td>
			<td class="cell_field_odd cell_right" width="<%=xTotalWidth2%>px" style="word-break:break-all;">
		    	<span id="span<%=xNewOldDisp%>SecondRecipeTotalKingaku">&nbsp;</span>
		    	<input type="hidden" id="id<%=xNewOldDisp%>SecondRecipeTotalKingaku" value="0">
			</td>
		    <td class="cell_field_odd cell_right" width="<%=xTotalWidth3%>px">
		    	<span id="span<%=xNewOldDisp%>SecondRecipeTotalCalory">&nbsp;</span>
		    	<input type="hidden" id="id<%=xNewOldDisp%>SecondRecipeTotalCalory" value="0">
			</td>
			<%If apRecipeHtml_IsEditable Then%>
			<td class="common_search_cell_header" width="<%=xTotalWidth4%>px">
		    	&nbsp;
			</td>
			<%end if%>
		</tr>
		</table>
	</div><%'Second終了div%>
	<%end if
	
	'現在の記載されている行数を保持
	
	Dim xFirstAddRow
	Dim xSecondAddRow
	
	if xFirstRecipeCnt = 0 then
		xFirstAddRow = 1
	else
		xFirstAddRow = xFirstRecipeCnt
	end if
	if xSecondRecipeCnt = 0 then
		xSecondAddRow = 1
	else
		xSecondAddRow = xSecondRecipeCnt
	end if
	%>
	<%'現在の記載されている行数を保持%>
	<input type="hidden" id="hid<%=xNewOldDisp%>FirstRecipeAddKaisu" name="hid<%=xNewOldDisp%>FirstAddKaisu" value="<%=xFirstRecipeCnt%>">	
	<input type="hidden" id="hid<%=xNewOldDisp%>SecondRecipeAddKaisu" name="hid<%=xNewOldDisp%>SecondAddKaisu" value="<%=xSecondRecipeCnt%>">
	<%
end sub



Sub asAddSyokuzaiDetailHtml
'************************************************************************
'*	ファイル名	: Sub asAddSyokuzaiDetailHtml
'*	版数		: 001
'*	機能概要	: レシピ情報食材追加
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'************************************************************************

%>

<table width="100%" align="center" class="cell_noborder">
	<tr>
		<td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_FOODCD)%>" class="cell_field_odd" style="word-break:break-all;">
	    	<%=apStrSyokuzaiCd%>
		</td>
		<td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_FOODNM)%>" class="cell_field_odd" style="word-break:break-all;">
	    	<%=apStrSyokuzaiNm%>
		</td>
		<td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_AMOUNT)%>" class="cell_field_odd">
	    	<input type="text" value="" style="width:100%;text-align:right;">
		</td>
		<td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_COOK_TANNI)%>" class="cell_field_odd cell_center">
	    	<%=apStrTyoritani%>
		</td>
		<td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_TANKA)%>" class="cell_field_odd cell_right">
	    	<%=apStrTanka%>
		</td>
		<td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_MONEY)%>" class="cell_field_odd cell_right">
	    	&nbsp;
		</td>
		<td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_CALORIE)%>" class="cell_field_odd cell_right">
	    	<%=apStrCalory%>
		</td>
		<td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_HACCHU)%>" class="cell_field_odd cell_center">
	    	<input type="checkbox">
		</td>							
		<td style="width:<%cwStr(P_CON_RECIPE_INFO_WIDTH_DELETE)%>" class="cell_field_odd cell_center">				    	
			<img src="<% = G_CON_IMG_BTN_SUB_DELETE2 %>" id="imgSubSearch" alt="削除" class="img_center img_button"
			 onclick="asDelCommonSyokuzai(<%=cint(apIntAddKaisu)%>);" />	
		</td>
	</tr>
</table>
<div id="divCommonRecipeData<%=cint(apIntAddKaisu) +1%>"></div>
<%
End Sub
%>
