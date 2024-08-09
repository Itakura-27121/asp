
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'               : Rev 19.8.29 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*              : Rev 24.7.25 V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
    Const IDX_JUNI                   = 0
    Const IDX_MENYU_CD               = 1
    Const IDX_MENYU_MEISHOU          = 2
    Const IDX_GENKARITU              = 3
    Const IDX_SUURYOU                = 4
    Const IDX_BAIKA                  = 5
    Const IDX_BAIKA_KINGAKU          = 6
    Const IDX_GENKA                  = 7
    Const IDX_GENKA_KINGAKU          = 8
    Const IDX_ARARI                  = 9
    Const IDX_KOUSEIHI               = 10
    Const IDX_RUIKEIHI               = 11
    Const IDX_RANKU                  = 12
    Const IDX_TENPO_MEISHOU          = 13
    Const IDX_SOKUHOU_DATA_SAKUSEIBI = 14
    Const IDX_RANKA                  = 15
    Const IDX_RANKB                  = 16
    Const IDX_TENKOU                 = 17
    Const IDX_KIGYO_MEISHOU          = 18
    Const IDX_GOUKEI_SUURYOU         = 0
    Const IDX_GOUKEI_URIAGE_KINGAKU  = 1
    Const IDX_GOUKEI_GENKA_KINGAKU   = 2
    Const IDX_GOUKEI_ARARI           = 3
    Const IDX_GOUKEI_GENKARITU       = 4

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap       = New RequestDataMap
    aplngLogonKigyoCD_tar160   = cfRequestToCLng("hidLogonKigyoCD", 0)
    aplngKigyoCD_tar160        = cfRequestToCLng("hidKigyoCD", 0)
    aplngTenpoCD_tar160        = cfRequestToCLng("hidTenpoCD", 0)
    apstrUriagebi_tar160       = cfRequestToCStr("hidUriagebi")
    aplngFcMode_tar160         = cfRequestToCLng("hidFcMode", 0)
    apstrWorkCreateDate_tar160 = cfRequestToCStr("hidWorkCreateDate")
    apstrWorkCreateDate        = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
       
    '出力順
    If cfRequestToCLng("hidShuturyokujun", 0) = 0 Then
        apstrShuturyokujun_tar160 = "金額順"
    ElseIf cfRequestToCLng("hidShuturyokujun", 0) = 1 Then
        apstrShuturyokujun_tar160 = "数量順"
    ElseIf cfRequestToCLng("hidShuturyokujun", 0) = 2 Then
        apstrShuturyokujun_tar160 = "粗利順"
    End If
    
    Call csCollectOperationLog("画面表示 売上速報(ABC分析)")

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
        
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Call asCreateHtml_MeisaiSearch()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If aplngTenpoCD_tar160 = 99999 Then
            '総合計の明細を登録
            If Not afInsertWork_MeisaiSearch_Sougoukei_Meisai() Then
                Exit Sub
            End If
        Else
            '明細を登録    
            If Not afInsertWork_MeisaiSearch() Then
                Exit Sub
            End If
        End If
        
        '合計を登録
        If Not afInsertWork_MeisaiSearch_Goukei() Then
            Exit Sub
        End If
        
        '構成比などUPDATE
        If Not afWkUpdate() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If

    If Not afGetWorkDataList_Goukei() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'               : Rev 19.8.29 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************

    Dim xTitleStyle
    Dim xKensakuStyle
    Dim xMeisaiStyle
    Dim xTenpKensaku

	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'SmartPhone
		xTitleStyle   = ""
		xKensakuStyle = ""
		xMeisaiStyle  = "width:96%;padding-top:5px;padding-left:2%"
		xTenpKensaku = ""
	Else
		'PC・ﾀﾌﾞﾚｯﾄ
		xTitleStyle   = "width:810px;"
		xKensakuStyle = "width:810px;"
		xMeisaiStyle  = "width:810px;"
		xTenpKensaku  = "50"
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
<!-- SmartPhone -->
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<%End If%>
<link rel="StyleSheet" type="text/css" href="../../../../food/common_t/ss_ta.css?Rev=14.4.14">
<link rel="StyleSheet" type="text/css" href="../tar160/tar160.css">
<%
'*** 共通JavaScript/CSS の読込 ***
Call asIncludeCommonCssHtmlHeader()
%>
<title>売上速報（ABC分析）</title>
</head>
<body style="margin:0px; padding:0px;">
<div id="idDivMain"> 
<div class="divHeader">
	<div class="divTitle" style="<%=xTitleStyle%>">
		<%'タイトル用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="title.asp"-->
	</div>
</div>
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
<br>
<%End If%>
<%If aplngResultCode_tar160 = G_CON_RESULT_CODE_SUCCESSFUL Then%>
    <div class="divMain">
<%
        Dim xTenpoMeishou
        If aplngFcMode_tar160 = G_CON_FC_MODE_SVR And aplngLogonKigyoCD_tar160 <> aplngKigyoCD_tar160 Then
            xTenpoMeishou = apMeisaiDBResult.RecordTbl(IDX_TENPO_MEISHOU, 0) & "(" & apMeisaiDBResult.RecordTbl(IDX_KIGYO_MEISHOU,0) & ")"
        Else
            xTenpoMeishou = apMeisaiDBResult.RecordTbl(IDX_TENPO_MEISHOU, 0)
        End If
%>
	    <div style="<%=xKensakuStyle%>height:auto;">
	    <div id="divKensaku" class="divKensakuFrame" style="height:auto;width:700px">
<%
        Dim xstrTenkou
        If apMeisaiDBResult.RecordTbl(IDX_TENKOU,0) = "0" Then
            xstrTenkou = "未入力"
        ElseIf apMeisaiDBResult.RecordTbl(IDX_TENKOU,0) = "1" Then
            xstrTenkou = "晴"
        ElseIf apMeisaiDBResult.RecordTbl(IDX_TENKOU,0) = "2" Then
            xstrTenkou = "曇"
        ElseIf apMeisaiDBResult.RecordTbl(IDX_TENKOU,0) = "3" Then
            xstrTenkou = "雨"
        ElseIf apMeisaiDBResult.RecordTbl(IDX_TENKOU,0) = "4" Then
            xstrTenkou = "雪"
        Else
            xstrTenkou = "その他"
        End If
%>    
            <table>
                <tr>
                    <td>売上日</td>
                    <td>：</td>
                    <td style="width:280px;"><%cwStr(afFormatShiteiKikan(apstrUriagebi_tar160))%>
                    <%If aplngTenpoCD_tar160 <> 99999 Then%>    
                         天候：<%cwStr(xstrTenkou)%>
                    <%End If%>
                    </td>
                    <td >出力順</td>
                    <td>：</td>
                    <td><%cwStr(apstrShuturyokujun_tar160)%></td>
                </tr>
                <%If aplngFcMode_tar160 = G_CON_FC_MODE_SEE Or aplngFcMode_tar160 = G_CON_FC_MODE_SER Then%>
                    <tr>
                        <%If aplngFcMode_tar160 = G_CON_FC_MODE_SEE Then%>                    
                            <td>企業名(R)</td>               
                        <%ElseIf aplngFcMode_tar160 = G_CON_FC_MODE_SER Then%>
                            <td>企業名(E)</td>                    
                        <%End If%>
                        <td>：</td>
                        <td>
                            <%If aplngTenpoCD_tar160 <> 99999 Then%>
                                <%cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_MEISHOU,0))%>
                            <%End If%>
                        </td>
                        <td colspan="3"></td>
                    </tr>
                <%End If%>
                <tr>
                    <%If aplngTenpoCD_tar160 = 99999 Then%>
                        <td>総合計</td>
                        <td colspan="5"></td>
                    <%Else%>
                        <td>店舗名</td>
                        <td>：</td>
                        <td style="width:280px;"><%cwStr(xTenpoMeishou)%></td>
                        <td >速報ﾃﾞｰﾀ作成日時</td>
                        <td>：</td>
                        <td><%cwStr(apMeisaiDBResult.RecordTbl(IDX_SOKUHOU_DATA_SAKUSEIBI,0)) %></td>
                    <%End If%>
                </tr>
            </table>
	    </div>
	    </div>
	    <%'検索待機中画像
	    Call csCommonAjaxWaitHtml()%>
    </div>
    <%'HTML文作成%>
    <% Call asMakeHtml_Kensaku()%>
<%Else%>
    <div style="width:900px; margin-top:150px; margin-bottom:150px;">
        <div class="forMessage" style="text-align:center;"><% Response.Write afGetMessage(aplngResultCode_tar160) %></div>
    </div>
<%End If%>
</div>
</body>
</html>



<%
End Sub

Sub asIncludeCommonCssHtmlHeader()
'************************************************************************
'*  関数名      : Sub asIncludeCommonCssHtmlHeader()
'*  機能概要    : 共通CSSインクルードを行うHTMLヘッダ文を作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 24.7.25 V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
%>
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<meta name="format-detection" content="telephone=no">
<link rel="StyleSheet" type="text/css" href="../../../../food/common_t/ss_common.css?Rev=<%= COMMON_T_CSS_REVISION %>">

<%  If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Or cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
<link rel="StyleSheet" type="text/css" href="../<% = INPUT_NUMBER_CSS %>">
<link rel="StyleSheet" type="text/css" href="../<% = COMMON_CSS %>">
<%  End If
End Sub

Sub asMakeHtml_Kensaku()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Kensaku()
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xIdx
    Dim xClass
    Dim xstrTotalTitle
    Dim xlngRuikeihi
    xlngRuikeihi = 0
    Dim xstrRank
%>
<%' ランク表示 %>
	<table style="margin-left:10px;margin-top:10px">
	<tr>
		<td>Ａランク ： 0%～<%cwStr(apMeisaiDBResult.RecordTbl(IDX_RANKA,0))%>%</td>
		<td style="width:20px;">&nbsp;</td>
		<td>Ｂランク ： <%cwStr(apMeisaiDBResult.RecordTbl(IDX_RANKA,0))+0.1%>%～<%cwStr(apMeisaiDBResult.RecordTbl(IDX_RANKB,0)) %>%</td>
		<td style="width:20px;">&nbsp;</td>
		<td>Ｃランク ： <%cwStr(apMeisaiDBResult.RecordTbl(IDX_RANKB,0))+0.1%>%～100%</td>
	</tr>
	</table>
	<div id="divMeisaiTable" style="width:98%;padding-bottom:10px;">
	<table class="tbl_radius tbl_shadow tbl_center" style="margin-left:10px">

	<tr>
		<td style="white-space:nowrap;width:45px;"  class="cell_header cell_center">順位</td>
		<td style="white-space:nowrap;width:120px;" class="cell_header cell_center">メニューコード</td>
		<td style="white-space:nowrap;width:160px;" class="cell_header cell_center">メニュー名</td>
		<td style="white-space:nowrap;width:50px;"  class="cell_header cell_center">原価率</td>
		<td style="white-space:nowrap;width:50px;"  class="cell_header cell_center">数量</td>
		<td style="white-space:nowrap;width:50px;"  class="cell_header cell_center">売価</td>
		<td style="white-space:nowrap;width:80px;"  class="cell_header cell_center">売上金額</td>
		<td style="white-space:nowrap;width:80px;"  class="cell_header cell_center">原価</td>
		<td style="white-space:nowrap;width:80px;"  class="cell_header cell_center">原価金額</td>
		<td style="white-space:nowrap;width:80px;"  class="cell_header cell_center">粗利</td>
		<td style="white-space:nowrap;width:55px;"  class="cell_header cell_center">構成比</td>
		<td style="white-space:nowrap;width:55px;"  class="cell_header cell_center">累計比</td>
		<td style="white-space:nowrap;width:60px;"  class="cell_header cell_center">ランク</td>
	</tr>
<%
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        
        If xIdx mod 2 = 0 Then
            xClass = "cell_field_odd"
        Else
            xClass = "cell_field_even"
        End If
    
        xlngRuikeihi = xlngRuikeihi + CDbl(apMeisaiDBResult.RecordTbl(IDX_KOUSEIHI,xIdx))

        If xlngRuikeihi >= 0 And xlngRuikeihi <= CDbl(apMeisaiDBResult.RecordTbl(IDX_RANKA,xIdx)) Then
            xstrRank = "A"
        ElseIf xlngRuikeihi >= CDbl(apMeisaiDBResult.RecordTbl(IDX_RANKA,xIdx)) + 0.1 And xlngRuikeihi <= CDbl(apMeisaiDBResult.RecordTbl(IDX_RANKB,xIdx)) Then
            xstrRank = "B"
        ElseIf xlngRuikeihi >= CDbl(apMeisaiDBResult.RecordTbl(IDX_RANKB,xIdx)) + 0.1 And xlngRuikeihi <= 100 Then
            xstrRank = "C"
        End If
%>
	<tr>
		<%'順位%>
		<td class="<%cwStr(xClass)%> cell_right"><%cwStr(xIdx)+1%></td>
		<%'ﾒﾆｭｰCD%>
		<td class="<%cwStr(xClass)%> cell_right"><%cwStr(apMeisaiDBResult.RecordTbl(IDX_MENYU_CD,xIdx)) %></td>
		<%'ﾒﾆｭｰ名称%>
		<td class="<%cwStr(xClass)%> cell_left" style="white-space:nowrap;"><%cwStr(apMeisaiDBResult.RecordTbl(IDX_MENYU_MEISHOU,xIdx)) %></td>
		<%'原価率%>
		<td class="<%cwStr(xClass)%> cell_right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_GENKARITU,xIdx),2)) %>%</td>
		<%'数量%>
		<td class="<%cwStr(xClass)%> cell_right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_SUURYOU,xIdx),0)) %></td>
		<%'売価%>
		<td class="<%cwStr(xClass)%> cell_right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_BAIKA,xIdx),0)) %></td>
		<%'売上金額%>
		<td class="<%cwStr(xClass)%> cell_right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_BAIKA_KINGAKU,xIdx),0)) %></td>
		<%'原価%>
		<td class="<%cwStr(xClass)%> cell_right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_GENKA,xIdx),0)) %></td>
		<%'原価金額%>
		<td class="<%cwStr(xClass)%> cell_right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_GENKA_KINGAKU,xIdx),0)) %></td>
		<%'粗利%>
		<td class="<%cwStr(xClass)%> cell_right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_ARARI,xIdx),0)) %></td>
		<%'構成比%>
		<td class="<%cwStr(xClass)%> cell_right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KOUSEIHI,xIdx),1)) %>%</td>
		<%'累計比%>
		<td class="<%cwStr(xClass)%> cell_right"><%cwStr(FormatNumber(xlngRuikeihi,1))%>%</td>
		<%'ランク%>
		<td class="<%cwStr(xClass)%> cell_center"><%cwStr(xstrRank) %></td>
	</tr>
<%
    Next

    If aplngTenpoCD_tar160 = 99999 Then
        xstrTotalTitle = "総　合　計"
    Else
        xstrTotalTitle = "店　舗　合　計"
    End If    
%>
	<tr>
		<td class="cell_header cell_center" colspan="3"><%cwStr(xstrTotalTitle)%></td>
		<td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_goukei.RecordTbl(IDX_GOUKEI_GENKARITU,0),2)) %>%</td>
		<td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_goukei.RecordTbl(IDX_GOUKEI_SUURYOU,0),0)) %></td>
		<td class="sub_cell_field">&nbsp;</td>
		<td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_goukei.RecordTbl(IDX_GOUKEI_URIAGE_KINGAKU,0),0)) %></td>
		<td class="sub_cell_field">&nbsp;</td>
		<td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_goukei.RecordTbl(IDX_GOUKEI_GENKA_KINGAKU,0),0)) %></td>
		<td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_goukei.RecordTbl(IDX_GOUKEI_ARARI,0),0)) %></td>
		<td class="sub_cell_field cell_right">&nbsp;</td>
		<td class="sub_cell_field cell_right">&nbsp;</td>
		<td class="sub_cell_field">&nbsp;</td>
	</tr>
	</table>
	</div>
<%
End Sub
%>

