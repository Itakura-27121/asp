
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
    Const IDX_JIKAN_MEISHOU          = 0
    Const IDX_KUMISUU                = 1
    Const IDX_HEIKIN_KUMISUU         = 2
    Const IDX_KYAKUSUU               = 3
    Const IDX_HEIKIN_KYAKUSUU        = 4
    Const IDX_KOUSEIHI_KYAKUSUU      = 5
    Const IDX_KUMI_TANKA             = 6
    Const IDX_KYAKU_TANKA            = 7
    Const IDX_KINGAKU                = 8
    Const IDX_KOUSEIHI_URIAGE        = 9
    Const IDX_TENPO_MEISHOU          = 10
    Const IDX_SOKUHOU_DATA_SAKUSEIBI = 11
    Const IDX_KIGYO_CD               = 12
    Const IDX_TAISHOUBI              = 14
    Const IDX_KIGYO_MEISHOU          = 15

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
    aplngLogonKigyoCD_tar030   = cfRequestToCLng("hidLogonKigyoCD", 0)
    aplngKigyoCD_tar030        = cfRequestToCLng("hidKigyoCD", 0)
    aplngTenpoCD_tar030        = cfRequestToCLng("hidTenpoCD", 0)
    apstrUriagebi_tar030       = cfRequestToCStr("hidUriagebi")
    aplngFcMode_tar030         = cfRequestToCLng("hidFcMode", 0)
    apstrWorkCreateDate_tar030 = cfRequestToCStr("hidWorkCreateDate")
    apstrWorkCreateDate        = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
       
    '対象条件
    If cfRequestToCLng("hidTaishoujouken", 0) = 0 Then
        apstrTaishoujouken_tar030 = "来店時間"
    ElseIf cfRequestToCLng("hidTaishoujouken", 0) = 1 Then
        apstrTaishoujouken_tar030 = "精算時間"
    End If

    '出力順
    If cfRequestToCLng("hidShuturyokujun", 0) = 0 Then
        apstrShuturyokujun_tar030 = "客数順"
    ElseIf cfRequestToCLng("hidShuturyokujun", 0) = 1 Then
        apstrShuturyokujun_tar030 = "金額順"
    ElseIf cfRequestToCLng("hidShuturyokujun", 0) = 2 Then
        apstrShuturyokujun_tar030 = "時間順"
    End If
    
    Call csCollectOperationLog("画面表示 売上速報(時間別売上)")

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
        If aplngTenpoCD_tar030 = 99999 Then
            '合計を登録
            If Not afInsertWork_MeisaiSearch_Goukei() Then
                Exit Sub
            End If    
        Else
            '明細を登録    
            If Not afInsertWork_MeisaiSearch() Then
                Exit Sub
            End If
        End If
    End If
     
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList(apMeisaiDBResult_jikanbetu,P_CON_JIKANTAI_FLG_JIKAN) Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If

    If apblnMeishoubetuFlg Then
        If Not afGetWorkDataList(apMeisaiDBResult_meishoubetu,P_CON_JIKANTAI_FLG_MEISHOU) Then
            Exit Sub
        End If
        If apstrSourceId = "" And aplngDataCount = 0 Then
            aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        End If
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
<link rel="StyleSheet" type="text/css" href="../tar030/tar030.css">
<%
'*** 共通JavaScript/CSS の読込 ***
Call asIncludeCommonCssHtmlHeader()
%>
<title>売上速報（時間別売上）</title>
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
<%If aplngResultCode_tar030 = G_CON_RESULT_CODE_SUCCESSFUL Then%>
    <div class="divMain">
<%
    Dim xTenpoMeishou
    If aplngFcMode_tar030 = G_CON_FC_MODE_SVR And aplngLogonKigyoCD_tar030 <> aplngKigyoCD_tar030 Then
        xTenpoMeishou = apMeisaiDBResult_jikanbetu.RecordTbl(IDX_TENPO_MEISHOU, 0) & "(" & apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KIGYO_MEISHOU,0) & ")"
    Else
        xTenpoMeishou = apMeisaiDBResult_jikanbetu.RecordTbl(IDX_TENPO_MEISHOU, 0)
    End If
%>
	    <div style="<%=xKensakuStyle%>height:auto;">
	    <div id="divKensaku" class="divKensakuFrame" style="height:auto;width:700px">
	        <table>
                <tr>
                    <td>売上日</td>
                    <td>：</td>
                    <td style="width:280px;"><%cwStr(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_TAISHOUBI,0))%></td>
                    <td >表示条件</td>
                    <td>：</td>
                    <td><%cwStr(apstrTaishoujouken_tar030)%>・<%cwStr(apstrShuturyokujun_tar030)%></td>
                </tr>
                <%If aplngFcMode_tar030 = G_CON_FC_MODE_SEE Or aplngFcMode_tar030 = G_CON_FC_MODE_SER Then%>
                    <tr>
                        <%If aplngFcMode_tar030 = G_CON_FC_MODE_SEE Then%>                    
                            <td>企業名(R)</td>               
                        <%ElseIf aplngFcMode_tar030 = G_CON_FC_MODE_SER Then%>
                            <td>企業名(E)</td>                    
                        <%End If%>
                        <td>：</td>
                        <td>
                            <%If aplngTenpoCD_tar030 <> 99999 Then%>
                                <%cwStr(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KIGYO_MEISHOU,0))%>
                            <%End If%>
                        </td>
                        <td colspan="3"></td>
                    </tr>
                <%End If%>
                <tr>
                    <%If aplngTenpoCD_tar030 = 99999 Then%>
                        <td>総合計</td>
                        <td colspan="5"></td>
                    <%Else%>
                        <td>店舗名</td>
                        <td>：</td>
                        <td style="width:280px;"><%cwStr(xTenpoMeishou)%></td>
                        <td >速報ﾃﾞｰﾀ作成日時</td>
                        <td>：</td>                    
                        <td><%cwStr(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_SOKUHOU_DATA_SAKUSEIBI,0))%></td>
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
        <div class="forMessage" style="text-align:center;"><% Response.Write afGetMessage(aplngResultCode_tar030) %></div>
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
%>
<div style="padding-bottom:10px;">
	<table class="tbl_radius tbl_shadow tbl_center tableMeisai" style="margin-left:10px;margin-top:5px;">
        <col style="width:169px;">
        <col style="width:50px;">
        <col style="width:61px;">
        <col style="width:63px;">
        <col style="width:63px;">
        <col style="width:54px;">
        <col style="width:53px;">
        <col style="width:53px;">
        <col style="width:96px;">
        <col style="width:54px;">
        <col style="width:87px;">
        <thead>
	        <tr>
	            <td class="cell_header cell_center">時間</td>
	            <td class="cell_header cell_center">組数</td>
	            <td class="cell_header cell_center">平均組数</td>
	            <td class="cell_header cell_center">客数</td>
	            <td class="cell_header cell_center">平均客数</td>
	            <td class="cell_header cell_center">構成比</td>
	            <td class="cell_header cell_center">組単価</td>
	            <td class="cell_header cell_center">客単価</td>
	            <td class="cell_header cell_center">金額</td>
	            <td class="cell_header cell_center">構成比</td>
	        </tr>
        </thead>
        <tbody>
<%
    For xIdx = 0 To apMeisaiDBResult_jikanbetu.RecordCnt - 1
        If xIdx mod 2 = 0 Then
            xClass = "cell_field_odd"
        Else
            xClass = "cell_field_even"
        End If    
        If apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KIGYO_CD,xIdx) = "999999999" Then   
%>
		</tbody>
            <tfoot>
			    <tr>
				    <td class="cell_header cell_center">合計</td>
				    <td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KUMISUU,xIdx),0))%></td>
				    <td class="sub_cell_field cell_right"></td>
				    <td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KYAKUSUU,xIdx),0))%></td>
				    <td class="sub_cell_field cell_right"></td>
				    <td class="sub_cell_field cell_right"></td>
				    <td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KUMI_TANKA,xIdx),0))%></td>
				    <td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KYAKU_TANKA,xIdx),0))%></td>
				    <td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KINGAKU,xIdx),0))%></td>
				    <td class="sub_cell_field cell_right"></td>
			    </tr>
		    </tfoot>
<%
        Else
%>
		    <tr>
			    <td class="cell_center <%cwStr(xClass)%>"><%cwStr(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_JIKAN_MEISHOU,xIdx))%></td>
			    <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KUMISUU,xIdx),0))%></td>
			    <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_HEIKIN_KUMISUU,xIdx),1))%></td>
			    <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KYAKUSUU,xIdx),0))%></td>
			    <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_HEIKIN_KYAKUSUU,xIdx),1))%></td>
			    <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KOUSEIHI_KYAKUSUU,xIdx),1))%>%</td>
			    <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KUMI_TANKA,xIdx),0))%></td>
			    <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KYAKU_TANKA,xIdx),0))%></td>
			    <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KINGAKU,xIdx),0))%></td>
			    <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_jikanbetu.RecordTbl(IDX_KOUSEIHI_URIAGE,xIdx),1))%>%</td>
		    </tr>
<%
        End If
    Next
%>
    </table>
</div>
<%
    If apblnMeishoubetuFlg Then
%>

<div style="padding-bottom:10px;">
	    <table class="tbl_radius tbl_shadow tbl_center tableMeisai" style="margin-left:10px;margin-top:5px;">
            <col style="width:169px;">
            <col style="width:50px;">
            <col style="width:61px;">
            <col style="width:63px;">
            <col style="width:63px;">
            <col style="width:54px;">
            <col style="width:53px;">
            <col style="width:53px;">
            <col style="width:96px;">
            <col style="width:54px;">
            <col style="width:87px;">
            <thead>
	            <tr>
	                <td class="cell_header cell_center">名称</td>
	                <td class="cell_header cell_center">組数</td>
	                <td class="cell_header cell_center">平均組数</td>
	                <td class="cell_header cell_center">客数</td>
	                <td class="cell_header cell_center">平均客数</td>
	                <td class="cell_header cell_center">構成比</td>
	                <td class="cell_header cell_center">組単価</td>
	                <td class="cell_header cell_center">客単価</td>
	                <td class="cell_header cell_center">金額</td>
	                <td class="cell_header cell_center">構成比</td>
	            </tr>
            </thead>
            <tbody>
<%
        For xIdx = 0 To apMeisaiDBResult_meishoubetu.RecordCnt - 1
            If xIdx mod 2 = 0 Then
                xClass = "cell_field_odd"
            Else
                xClass = "cell_field_even"
            End If
            If apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KIGYO_CD,xIdx) = "999999999" Then     
%>
		    </tbody>
		        <tfoot>
			        <tr>
				        <td class="cell_header cell_center">合計</td>
				        <td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KUMISUU,xIdx),0))%></td>
				        <td class="sub_cell_field cell_right"></td>
				        <td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KYAKUSUU,xIdx),0))%></td>
				        <td class="sub_cell_field cell_right"></td>
				        <td class="sub_cell_field cell_right"></td>
				        <td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KUMI_TANKA,xIdx),0))%></td>
				        <td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KYAKU_TANKA,xIdx),0))%></td>
				        <td class="sub_cell_field cell_right"><%cwStr(FormatNumber(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KINGAKU,xIdx),0))%></td>
				        <td class="sub_cell_field cell_right"></td>
			        </tr>
		        </tfoot>
<%
            Else
%>
                <%If apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KUMISUU,xIdx) <> "0" Or apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KYAKUSUU,xIdx) <> "0" Or apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KINGAKU,xIdx) <> "0" Then%>
		            <tr>
			            <td class="cell_center <%cwStr(xClass)%>"><%cwStr(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_JIKAN_MEISHOU,xIdx))%></td>
			            <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KUMISUU,xIdx),0))%></td>
			            <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_HEIKIN_KUMISUU,xIdx),1))%></td>
			            <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KYAKUSUU,xIdx),0))%></td>
			            <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_HEIKIN_KYAKUSUU,xIdx),1))%></td>
			            <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KOUSEIHI_KYAKUSUU,xIdx),1))%>%</td>
			            <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KUMI_TANKA,xIdx),0))%></td>
			            <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KYAKU_TANKA,xIdx),0))%></td>
			            <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KINGAKU,xIdx),0))%></td>
			            <td class="cell_right <%cwStr(xClass)%>"><%cwStr(FormatNumber(apMeisaiDBResult_meishoubetu.RecordTbl(IDX_KOUSEIHI_URIAGE,xIdx),1))%>%</td>
		            </tr>
                <%End If%>
<%
            End If
        Next
%>
        </table>
    </div>
<%
    End If

End Sub
%>
