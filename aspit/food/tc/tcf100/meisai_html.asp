<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 変更履歴明細画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'*              : Rev 23.4.27  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件部（履歴データ表示切替用情報をhiddenにセット）
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
    <%'履歴データ表示切替用hidden項目%>
    <input type="hidden" id="strChouriKouteihyoId"            value="<%cwStr(apstrChouriKouteihyoId)%>" />
    <input type="hidden" id="strWorkCreateDate"               value="<%cwStr(apstrWorkCreateDate)%>" />
    <input type="hidden" id="strRirekiKoukaiDatetime_0"       value="<%cwStr(apstrRirekiKoukaiDatetime_0)%>" />
    <input type="hidden" id="strRirekiKoukaiDatetime_1"       value="<%cwStr(apstrRirekiKoukaiDatetime_1)%>" />
    <input type="hidden" id="strRirekiKoukaiDatetime_2"       value="<%cwStr(apstrRirekiKoukaiDatetime_2)%>" />
    <input type="hidden" id="lngRirekiGenerationCnt"          value="<%cwStr(apRirekiInfoDBResult.RecordCnt)%>" />

    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'Ajax処理用hidden項目 %>
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />

</form>


<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
If apRirekiInfoDBResult.RecordCnt = 3 Then
    '履歴データが3世代取得できた場合は、比較データ切替用のボタンを表示
    Call asCreateHtml_MeisaiChangeButton()
End If
%>
<div id="divMeisai" style="height:auto; margin-top: 10px; margin-bottom:10px;">
<%
        Call asCreateHtml_KouteihyoMeisai()
%>
</div>

<%
If apRirekiInfoDBResult.RecordCnt = 3 Then
    '履歴データが3世代取得できた場合は、比較データ切替用のボタンを表示
    Call asCreateHtml_MeisaiChangeButton()
End If

'--------------------------------------------------
' 画像表示ポップアップ用
'--------------------------------------------------

Call csCreateHtml_FormShowImage("frmShowImage", agstrLogName)

End Sub

Sub asCreateHtml_MeisaiChangeButton()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiChangeButton()
'*  機能概要    : 比較データ切替用のHTMLを作成する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
    Dim xstrButtonLabel_1   '1世代前のデータ選択ボタンのラベル
    Dim xstrButtonLabel_2   '2世代前のデータ選択ボタンのラベル

    xstrButtonLabel_1 = Left(apRirekiInfoDBResult.RecordTbl(P_CON_IDX_RIREKI_KOUKAI_DATETIME, 1), 16) & "公開データ"
    xstrButtonLabel_2 = Left(apRirekiInfoDBResult.RecordTbl(P_CON_IDX_RIREKI_KOUKAI_DATETIME, 2), 16) & "公開データ"
%>
<div class="divMeisaiChangeButton " style="height:auto;">
    <table style="width:800px">
        <tr>
            <td style="width:400px"></td>
            <td ><input type="button" class="BtnGeneration_1" value="<% cwStr(xstrButtonLabel_1) %>" onclick="asReDisplay_MeisaiSearch(1)" /></td> 
            <td ><input type="button" class="BtnGeneration_2" value="<% cwStr(xstrButtonLabel_2) %>" onclick="asReDisplay_MeisaiSearch(2)"/></td> 
        </tr>
    </table>
</div>
<%
End Sub

Sub asCreateHtml_KouteihyoMeisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KouteihyoMeisai()
'*  機能概要    : 調理工程表変更履歴のHTMLを作成する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'*              : Rev 23.4.27  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 25.1.22  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） by 吉村
'************************************************************************
    Dim xIdx
    Dim xTempCategoryNumber 'カテゴリ番号
    Dim xPrevCategoryNumber 'カテゴリ番号（前データ）
    Dim xTempBranchNumber   '枝番
    Dim xPrevBranchNumber   '枝番（前データ）
    Dim xblnDelFlg          '削除ﾌﾗｸﾞ（最新データで削除されたか否か）
    Dim xstrSubHeaderLabel  'サブヘッダ表示内容
    Dim xTempContentsId     '表示内容ID
    Dim xblnDispMeisaiFiledFlg   '明細出力判断用
    Dim xlngKihonCategoryDifferenceFlg      '基本情報カテゴリの"(差異有)"判断用
    Dim xlngShokuzaiCategoryDifferenceFlg   '食材情報カテゴリの"(差異有)"判断用
    Dim xlngKouteiCategoryDifferenceFlg     '調理工程カテゴリの"(差異有)"判断用
    Dim xlngAllergenCategoryDifferenceFlg   '調理工程カテゴリの"(差異有)"判断用
    Dim xTmpFlg

    'ヘッダ出力判断用に初期値をセット
    xPrevCategoryNumber = 0
    xPrevBranchNumber   = 0

    '差異有判断用変数の初期化
    xlngKihonCategoryDifferenceFlg = 0
    xlngShokuzaiCategoryDifferenceFlg = 0
    xlngKouteiCategoryDifferenceFlg = 0
    xlngAllergenCategoryDifferenceFlg = 0
    
%>
<table width="800px" class="tbl_radius tbl_shadow tbl_border">
<%

    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        xTempCategoryNumber = cfTryCLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_CATEGORY_NUMBER, xIdx),0)
        xTempBranchNumber   = cfTryCLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_BRANCH_NUMBER, xIdx),0)
        xTempContentsId     = cfTryCStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_CONTENTS_ID, xIdx))
        xblnDelFlg          = (cfTryCLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_DEL_FLG, xIdx),0) = 1)
        xstrSubHeaderLabel  = ""
        xblnDispMeisaiFiledFlg   = True

        'カテゴリヘッダ出力判断
        If xTempCategoryNumber <> xPrevCategoryNumber Then
            'カテゴリブレイク時→カテゴリヘッダを出力
            Call asCreateHtml_Kouteihyo_CategoryHeader(xTempCategoryNumber, xIdx)
            xPrevCategoryNumber = xTempCategoryNumber
        End If
        
        'サブヘッダ出力判断
        If xTempBranchNumber <> xPrevBranchNumber Then
            '枝番ブレイク時→サブヘッダを出力
            Select Case xTempCategoryNumber
            Case P_CON_CATEGORY_NUMBER_USE_SHOKUZAI
                '[使用食材情報カテゴリ]
                If xblnDelFlg Then
                    xstrSubHeaderLabel = "削除された食材"
                Else
                    xstrSubHeaderLabel = apMeisaiDBResult.RecordTbl(P_CON_IDX_LATEST_DATA, xIdx)
                End If
                Call asCreateHtml_Kouteihyo_SubHeader(xTempCategoryNumber, xstrSubHeaderLabel)
            Case P_CON_CATEGORY_NUMBER_CHOURI_KOUTEI
                '[調理工程情報カテゴリ]
                If xTempBranchNumber <> 0 Then
                    If xblnDelFlg Then
                        xstrSubHeaderLabel = "削除された工程"
                    Else
                        xstrSubHeaderLabel = "調理工程" & xTempBranchNumber
                    End If
                    Call asCreateHtml_Kouteihyo_SubHeader(xTempCategoryNumber, xstrSubHeaderLabel)
                End If
            End Select
            
            xPrevBranchNumber = xTempBranchNumber
        End If
        If xTempCategoryNumber = P_CON_CATEGORY_NUMBER_ALLERGEN Then
            '[アレルゲン情報カテゴリ]⇒特定の表示内容IDの時にカテゴリヘッダを出力
            Select Case xTempContentsId
            Case "R11_A001"
                xstrSubHeaderLabel = "アレルゲン" & P_CON_ALLERGEN_REQUIRED_COUNT & "品目（○：含む、×：含まない、－：未入力、＊：後日登録）"
            Case "R11_A002"
                xstrSubHeaderLabel = "アレルゲン" & P_CON_TOTAL_ALLERGEN_CATEGORY & "品目（○：含む、×：含まない、－：未入力、＊：後日登録）"
            Case "R11_N001"
                xstrSubHeaderLabel = "栄養成分表示"
            End Select
            If xstrSubHeaderLabel <> "" Then
                Call asCreateHtml_Kouteihyo_SubHeader(xTempCategoryNumber, xstrSubHeaderLabel)
                '明細は非表示
                xblnDispMeisaiFiledFlg = False
            End If
        End If
       
        If xblnDispMeisaiFiledFlg Then
            '明細フィールドを出力
            Call asCreateHtml_Kouteihyo_Field(xIdx,xTmpFlg)

            If xTmpFlg Then
                'フィールドに差異があった場合カテゴリヘッダに"(差異有)"表示
                Select Case xTempCategoryNumber
                Case P_CON_CATEGORY_NUMBER_KIHON
                    '基本情報カテゴリ
                    xlngKihonCategoryDifferenceFlg = 1
                Case P_CON_CATEGORY_NUMBER_USE_SHOKUZAI
                    '使用食材情報カテゴリ
                    xlngShokuzaiCategoryDifferenceFlg = 1
                Case P_CON_CATEGORY_NUMBER_CHOURI_KOUTEI
                    '調理工程カテゴリ
                    xlngKouteiCategoryDifferenceFlg = 1
                Case P_CON_CATEGORY_NUMBER_ALLERGEN
                    'アレルゲン情報カテゴリ
                    xlngAllergenCategoryDifferenceFlg = 1
                End Select
            
            End If
        End If
        
        
    Next
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="hidCompareGeneration" value="<%cwStr(aplngCompareGeneration)%>" />
<input type="hidden" id="hidKihonCategoryDifference" value="<%cwStr(xlngKihonCategoryDifferenceFlg)%>" />
<input type="hidden" id="hidShokuzaiCategoryDifference" value="<%cwStr(xlngShokuzaiCategoryDifferenceFlg)%>" />
<input type="hidden" id="hidKouteiCategoryDifference" value="<%cwStr(xlngKouteiCategoryDifferenceFlg)%>" />
<input type="hidden" id="hidAllergenCategoryDifference" value="<%cwStr(xlngAllergenCategoryDifferenceFlg)%>" />
<%
End Sub


Sub asCreateHtml_Kouteihyo_CategoryHeader(ByVal vCategoryNumber, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kouteihyo_CategoryHeader()
'*  機能概要    : 調理工程表のカテゴリーヘッダのHTMLを作成する
'*  引数        : カテゴリ番号：vCategoryNumber（IN）
'*              : インデックス：vIdx（IN）
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
    Dim xblnDefaultOpen '初期表示時に開いた状態にするかどうか（基本情報カテゴリのみ開く）
    
    xblnDefaultOpen = False

    If vCategoryNumber = P_CON_CATEGORY_NUMBER_KIHON Then
        xblnDefaultOpen = True
    End If
%>
    <tr>
        <td class="cell_category_header" colspan="3">
            <div class="divCellBlockButton" onclick="$('.category_<%cwStr(vCategoryNumber)%>').toggle();">
                <table>
                <tr>
                    <td width="790px">
                        <span style="color:white; vertical-align:middle">■<% cwStr(afGetCategoryName(vCategoryNumber)) %></span>
                        <span id="category_<% cwStr(vCategoryNumber)%>_ExistDifferenceLabel" class="nodisp" style="color:white; vertical-align:middle">(差異有)</span>
                    </td>
                    <td width="10px">
                        <img src="<%cwStr(G_CON_IMG_ICON_TREE_CLOSE)%>" class="img_tree_icon category_<%cwStr(vCategoryNumber)%> img_button  <%cwStr(cfIIf(xblnDefaultOpen," img_nodisp","")) %>"
                         /><img src="<%cwStr(G_CON_IMG_ICON_TREE_OPEN)%>" class="img_tree_icon category_<%cwStr(vCategoryNumber)%> img_button  <%cwStr(cfIIf(xblnDefaultOpen,""," img_nodisp")) %>" />
                    </td>
                </tr>
                </table>
            </div>
        </td>
    </tr>

<%
End Sub

Sub asCreateHtml_Kouteihyo_SubHeader(ByVal vCategoryNumber, ByVal vStrLabel)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kouteihyo_SubHeader()
'*  機能概要    : 調理工程表のサブヘッダのHTMLを作成する
'*  引数        : カテゴリ番号：vCategoryNumber（IN）
'*              : ラベル表示内容：vStrLabel（IN）
'*  備考        : 初期表示は非表示(サブヘッダが出力されるのは基本情報カテゴリ以外のカテゴリとなるので)
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
%>
    <tr>
        <td class="cell_header2 category_<% cwStr(vCategoryNumber)%> nodisp" colspan="3">
            <span style="vertical-align:middle">&nbsp;>>&nbsp;<% cwStr(vStrLabel) %></span>
        </td>
    </tr>
<%
End Sub

Sub asCreateHtml_Kouteihyo_Field(ByVal vIdx, ByRef rblnDifferenceFlg)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kouteihyo_Field()
'*  機能概要    : 調理工程表のテーブル明細のHTMLを作成する
'*  引数        : インデックス：vIdx（IN）
'*              : 差異ﾌﾗｸﾞ：rblnDifferenceFlg（OUT）
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'*              : Rev 16.1.16 食材使用量は0の場合空文字に変換する by 吉村
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'************************************************************************
    Dim xTempColumnId           '帳票項目ID
    Dim xTempColumnLabel        '帳票項目名
    Dim xTempLatestData         '最新データ
    Dim xTempCompareData        '比較データ
    Dim xTempCategoryNumber     'カテゴリ番号
    Dim xTempContentsId         '表示内容ID
    Dim xHeaderClass            'ヘッダ用クラス
    Dim xLatestFiledClass       '最新データのフィールド用クラス
    Dim xblnDefaultOpen         '初期表示時に表示するかどうか（公開日時、基本情報カテゴリのみ表示）
    Dim xlngRoundingMethod      '端数処理区分
    Dim xlngRoundingDigit       '端数処理有効桁数
    Dim xlngOutputFormat        '出力書式
    Dim xTemp
    

    rblnDifferenceFlg = False

    xTempColumnId       = cfTryCStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_COLUMN_ID, vIdx))
    xTempColumnLabel    = apMeisaiDBResult.RecordTbl(P_CON_IDX_COLUMN_LABEL, vIdx)
    xTempLatestData     = cfTryCStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_LATEST_DATA, vIdx))
    xTempCompareData    = cfTryCStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_COMPARE_DATA, vIdx))
    xTempCategoryNumber = cfTryCLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_CATEGORY_NUMBER, vIdx),0)
    xTempContentsId     = cfTryCStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_CONTENTS_ID, vIdx))
    xlngRoundingMethod  = cfTryCLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_ROUNDING_METHOD, vIdx),G_CON_HASU_SHORI_METHOD_NONE)
    xlngRoundingDigit   = cfTryCLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_ROUNDING_DIGIT, vIdx),0)
    xlngOutputFormat    = cfTryCLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_OUTPUT_FORMAT, vIdx),P_CON_OUTPUT_FORMAT_NONE)

    '入力値のフォーマット
    If xlngRoundingMethod <> G_CON_HASU_SHORI_METHOD_NONE Then
        '端数処理を行う（未入力データの場合は空白のまま表示する）
        If xTempLatestData <> "" Then
            xTempLatestData = cfTryCCur(xTempLatestData,0)
            xTempLatestData = cfCalculateHasuByDigit(xTempLatestData, xlngRoundingDigit, xlngRoundingMethod)
        End If
        If xTempCompareData <> "" Then
            xTempCompareData = cfTryCCur(xTempCompareData,0)
            xTempCompareData = cfCalculateHasuByDigit(xTempCompareData, xlngRoundingDigit, xlngRoundingMethod)
        End If
    End If
    
    If xlngOutputFormat <> P_CON_OUTPUT_FORMAT_NONE Then
        '出力書式のフォーマットを行う
        Select Case xlngOutputFormat
        Case P_CON_OUTPUT_FORMAT_YMD
            If IsDate(xTempLatestData) Then
                xTempLatestData = cfFormatDateYMD(xTempLatestData)
            End If
            If IsDate(xTempCompareData) Then
                xTempCompareData = cfFormatDateYMD(xTempCompareData)
            End If
        Case P_CON_OUTPUT_FORMAT_NENGAPPI
            If IsDate(xTempLatestData) Then
                xTempLatestData = cfFormatDateNengappi(xTempLatestData)
            End If
            If IsDate(xTempCompareData) Then
                xTempCompareData = cfFormatDateNengappi(xTempCompareData)
            End If
        Case P_CON_OUTPUT_FORMAT_YMDHM
            If IsDate(xTempLatestData) Then
                xTempLatestData = cfFormatDateTimeYMDHM(xTempLatestData)
            End If
            If IsDate(xTempCompareData) Then
                xTempCompareData = cfFormatDateTimeYMDHM(xTempCompareData)
            End If
        Case P_CON_OUTPUT_FORMAT_NENGAPPI_HM
            If IsDate(xTempLatestData) Then
                xTempLatestData = cfFormatDateTimeNengappiHM(xTempLatestData)
            End If
            If IsDate(xTempCompareData) Then
                xTempCompareData = cfFormatDateTimeNengappiHM(xTempCompareData)
            End If
        End Select
        
    End If
    '開始日と終了日の表示フォーマットを行う
    If xTempContentsId = "R02_029" or xTempContentsId = "R02_02a" Then
        xTempLatestData = afFormatDate_StartEndDate(xTempLatestData) 
        xTempCompareData = afFormatDate_StartEndDate(xTempCompareData) 
    End If

    If xTempCategoryNumber = P_CON_CATEGORY_NUMBER_ALLERGEN And Left(xTempColumnId, 5) = "R11_A" Then
        'アレルゲン情報の登録内容をラベル変換する
        If Trim(xTempLatestData) = "" Then
            xTemp = P_CON_ALLERGEN_KUBUN_NOT_INPUTTED
        Else
            xTemp = xTempLatestData
        End If
        xTempLatestData = afGetAllergenKubunLabel(xTemp)

        If Trim(xTempCompareData) = "" Then
            xTemp = P_CON_ALLERGEN_KUBUN_NOT_INPUTTED
        Else
            xTemp = xTempCompareData
        End If       
        xTempCompareData = afGetAllergenKubunLabel(xTemp)
        
    End If

    'カテゴリの初期表示有無の判断
    xblnDefaultOpen = False
    Select Case xTempCategoryNumber
    Case P_CON_CATEGORY_NUMBER_KOUKAI_DATETIME,P_CON_CATEGORY_NUMBER_KIHON
        xblnDefaultOpen = True
    End Select

    'ヘッダの色判断
    If xTempCategoryNumber = P_CON_CATEGORY_NUMBER_KOUKAI_DATETIME Then
        xHeaderClass = "cell_category_header"
    Else
        xHeaderClass = "cell_header"
    End If

    'ヘッダのクラス設定
    xHeaderClass = xHeaderClass & " category_" & xTempCategoryNumber
    If Not xblnDefaultOpen Then
        xHeaderClass = xHeaderClass & " nodisp"
    End If

    '最新データのフィールドのクラス設定（比較データと内容が異なる場合は赤文字）
    xLatestFiledClass = "cell_field"
    xLatestFiledClass = xLatestFiledClass & " category_" & xTempCategoryNumber
    If Not xblnDefaultOpen Then
        '初期表示設定
        xLatestFiledClass = xLatestFiledClass & " nodisp"
    End If
    If xTempLatestData <> xTempCompareData Then
        xLatestFiledClass = xLatestFiledClass & " cell_different"
        '差異ﾌﾗｸﾞをセット
        rblnDifferenceFlg = True
    End If

    Select Case xTempColumnId
    Case "R02_01", "R09_01"
        '画像表示項目
%>
<tr>
    <td class="<%cwStr(xHeaderClass) %>" width="160px">
        <% cwStr(xTempColumnLabel) %>
    </td>
    <td class="<% cwStr(xLatestFiledClass)%>" style="padding: 3px;" width="320px">
        <img src="<% cwStr(G_CON_IMG_BTN_CHECK_IMAGE) %>" name="imgShowUploadImage" class="img_button <%cwStr(cfIIf(xTempLatestData=""," img_nodisp","")) %>" alt="画像確認" title="画像確認" onclick="cfShowUploadedImageById('frmShowImage', '<%cwStr(apstrWorkCreateDate)%>', '<%cwStr(xTempLatestData)%>')"/>
    </td>
    <td class="cell_field category_<% cwStr(xTempCategoryNumber)%> <%cwStr(cfIIf(xblnDefaultOpen,""," nodisp")) %>" style="padding: 3px;" width="320px">
        <img src="<% cwStr(G_CON_IMG_BTN_CHECK_IMAGE) %>" name="imgShowUploadImage" class="img_button <%cwStr(cfIIf(xTempCompareData=""," img_nodisp","")) %>" alt="画像確認" title="画像確認" onclick="cfShowUploadedImageById('frmShowImage', '<%cwStr(apstrWorkCreateDate)%>', '<%cwStr(xTempCompareData)%>')" />
    </td>
</tr>
<%
    Case "R02_09","R08_01","R10_01","R09_02"
        '改行入力項目
        '（商品説明、全体の注意点、工程備考、工程内容）
        xTempLatestData = afConvertTextForHtml(xTempLatestData)
        xTempCompareData = afConvertTextForHtml(xTempCompareData)
%>
<tr>
    <td class="<%cwStr(xHeaderClass) %>" width="160px">
        <% cwStr(xTempColumnLabel) %>
    </td>
    <td class="<% cwStr(xLatestFiledClass)%>" style="padding: 3px;" width="320px">
        <div class="div_kouteihyo_field">
        <% '<br>タグ有効化のため。元テキストはcfHtmlEncode済。
        Response.Write xTempLatestData
        %>
        </div>
    </td>
    <td class="cell_field category_<% cwStr(xTempCategoryNumber)%> <%cwStr(cfIIf(xblnDefaultOpen,""," nodisp")) %>" style="padding: 3px;" width="320px">
        <div class="div_kouteihyo_field">
        <% '<br>タグ有効化のため。元テキストはcfHtmlEncode済。
        Response.Write xTempCompareData
        %>
        </div>
    </td>
</tr>
<%
    Case Else
        'その他の項目
        If xTempContentsId = "R06_040" Then
            '食材使用量は0の場合空文字に変換
            If xTempLatestData = "0" Then
                xTempLatestData = ""
            End If
            If xTempCompareData = "0" Then
                xTempCompareData = ""
            End If
        End If
%>
<tr>
    <td class="<%cwStr(xHeaderClass) %>" width="160px">
        <% cwStr(xTempColumnLabel) %>
    </td>
    <td class="<% cwStr(xLatestFiledClass)%>" style="padding: 3px;" width="320px">
        <% cwStr(xTempLatestData) %>
    </td>
    <td class="cell_field category_<% cwStr(xTempCategoryNumber)%> <%cwStr(cfIIf(xblnDefaultOpen,""," nodisp")) %>" style="padding: 3px;" width="320px">
        <% cwStr(xTempCompareData) %>
    </td>
</tr>
<%
    End Select

End Sub
%>