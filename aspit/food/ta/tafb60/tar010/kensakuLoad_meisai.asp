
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
'*              : Rev 24.7.25  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
    Const IDX_SOU_URIAGE              = 0
    Const IDX_WARIBIKI_KENSUU         = 1
    Const IDX_WARIBIKI_KINGAKU        = 2
    Const IDX_NEBIKI_KENSUU           = 3
    Const IDX_NEBIKI_KINGAKU          = 4
    Const IDX_HANSOKUKEN_KENSUU       = 5
    Const IDX_HANSOKUKEN_KINGAKU      = 6
    Const IDX_NEBIKIGO_URIAGE         = 7
    Const IDX_SABISU_RYOU             = 8
    Const IDX_JUN_URIAGE              = 9
    Const IDX_SOTOZEI_TAISHOU         = 10
    Const IDX_UTIZEI_TAISHOU          = 11
    Const IDX_HIKAZEI_TAISHOU         = 12
    Const IDX_SHOUHIZEI               = 13
    Const IDX_UTIZEI_SHOUHIZEI        = 14
    Const IDX_NEWARIBIKI_ZEI          = 15
    Const IDX_GOUKEI                  = 16
    Const IDX_KUMISUU                 = 17
    Const IDX_KUMI_TANKA              = 18
    Const IDX_KYAKUSUU                = 19
    Const IDX_KYAKU_TANKA             = 20
    Const IDX_SEKI_KAITENRITU         = 21
    Const IDX_SEKI_TANKA              = 22
    Const IDX_TUBO_KAITENRITU         = 23
    Const IDX_TUBO_TANKA              = 24
    Const IDX_URIAGE_YOSANHI          = 25
    Const IDX_URIAGE_YOSAN            = 26
    Const IDX_KYAKUSUU_YOSANHI        = 27
    Const IDX_KYAKUSUU_YOSAN          = 28
    Const IDX_GENKIN_URIAGE_KENSUU    = 29
    Const IDX_GENKIN_URIAGE_KINGAKU   = 30
    Const IDX_KUREGITTO_KENSUU        = 31
    Const IDX_KUREJITTO_KINGAKU       = 32
    Const IDX_KINKEN_KENSUU           = 33
    Const IDX_KINKEN_KINGAKU          = 34
    Const IDX_KUUPON_TURIARI_KENSUU   = 35
    Const IDX_KUUPON_TURIARI_KINGAKU  = 36
    Const IDX_KUUPON_TURINASI_KENSUU  = 37
    Const IDX_KUUPON_TURINASI_KINGAKU = 38
    Const IDX_KAKEURI_KENSUU          = 39
    Const IDX_KAKEURI_KINGAKU         = 40
    Const IDX_SONOTA_KAISUU           = 41
    Const IDX_SONOTA_KINGAKU          = 42
    Const IDX_HASUU_KENSUU            = 43
    Const IDX_HASUU_KINGAKU           = 44
    Const IDX_KUUPON_SAGAKU           = 45
    Const IDX_HANDHI_KENSUU           = 46
    Const IDX_HANDHI_KINGAKU          = 47
    Const IDX_TEISEI_KENSUU           = 48
    Const IDX_TEISEI_KINGAKU          = 49
    Const IDX_KAIKEIMAE_KENSUU        = 50
    Const IDX_KAIKEIMAE_KINGAKU       = 51
    Const IDX_MODOSI_KENSUU           = 52
    Const IDX_MODOSI_KINGKAU          = 53
    Const IDX_TENPO_MEISHOU           = 54
    Const IDX_MIKAIKEI_KENSUU         = 55
    Const IDX_MIKAIKEI_KINGAKU        = 56
    Const IDX_TAISHOU_KIKAN           = 57
    Const IDX_KIGYO_MEISHOU           = 58
    Const IDX_SOTOZEI_TAISHOU_HYOJUN  = 59
    Const IDX_SOTOZEI_TAISHOU_KEIGEN  = 60
    Const IDX_UTIZEI_TAISHOU_HYOJUN   = 61
    Const IDX_UTIZEI_TAISHOU_KEIGEN   = 62
    Const IDX_SHOUHIZEI_HYOJUN        = 63
    Const IDX_SHOUHIZEI_KEIGEN        = 64
    Const IDX_UTIZEI_SHOUHIZEI_HYOJUN = 65
    Const IDX_UTIZEI_SHOUHIZEI_KEIGEN = 66
    Const IDX_SOKUHOU_DATA_SAKUSEIBI  = 67
        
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
    aplngLogonKigyoCD_tar010   = cfRequestToCLng("hidLogonKigyoCD", 0)
    aplngKigyoCD_tar010        = cfRequestToCLng("hidKigyoCD", 0)
    aplngTenpoCD_tar010        = cfRequestToCLng("hidTenpoCD", 0)
    apstrUriagebi_tar010       = cfRequestToCStr("hidUriagebi")
    aplngFcMode_tar010         = cfRequestToCLng("hidFcMode", 0)
    apstrWorkCreateDate_tar010 = cfRequestToCStr("hidWorkCreateDate")
    apstrWorkCreateDate        = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    
    '画面表示金額
    If cfRequestToCLng("hidHyojijouken", 0) = 0 Then
        apstrHyojijouken_tar010 = "純売上(税込)"
    ElseIf cfRequestToCLng("hidHyojijouken", 0) = 1 Then
        apstrHyojijouken_tar010 = "純売上(税抜)"
    ElseIf cfRequestToCLng("hidHyojijouken", 0) = 2 Then
        apstrHyojijouken_tar010 = "総売上(税込)"
    ElseIf cfRequestToCLng("hidHyojijouken", 0) = 3 Then
        apstrHyojijouken_tar010 = "総売上(税抜)"
    End If
    
    Call csCollectOperationLog("画面表示 売上速報(売上日報)")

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
'               : Rev 19.8.29 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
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
        If aplngTenpoCD_tar010 = 99999 Then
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
    ' 軽減税率開始日を取得
    '--------------------------------------------------------
    If Not afGetReducedTaxRateStartDate() Then
        Exit Sub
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
<link rel="StyleSheet" type="text/css" href="../tar010/tar010.css">
<%
'*** 共通JavaScript/CSS の読込 ***
Call asIncludeCommonCssHtmlHeader()
%>
<title>売上速報（売上日報）</title>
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
<%If aplngResultCode_tar010 = G_CON_RESULT_CODE_SUCCESSFUL Then%>
    <div class="divMain">
<%
    Dim xTenpoMeishou
    If aplngFcMode_tar010 = G_CON_FC_MODE_SVR And aplngLogonKigyoCD_tar010 <> aplngKigyoCD_tar010 Then
        xTenpoMeishou = apMeisaiDBResult.RecordTbl(IDX_TENPO_MEISHOU, 0) & "(" & apMeisaiDBResult.RecordTbl(IDX_KIGYO_MEISHOU,0) & ")"
    Else
        xTenpoMeishou = apMeisaiDBResult.RecordTbl(IDX_TENPO_MEISHOU, 0)
    End If
%>
	    <div style="<%=xKensakuStyle%>height:auto;">
	    <div id="divKensaku" class="divKensakuFrame" style="height:auto;width:680px">
	        <table>
                <tr>
                    <td>売上日</td>
                    <td>：</td>
                    <td style="width:280px;"><%cwStr(apMeisaiDBResult.RecordTbl(IDX_TAISHOU_KIKAN,0))%></td>
                    <%If aplngTenpoCD_tar010 = 99999 Then%>
                        <td colspan="3"></td>
                    <%Else%>
                        <td >速報ﾃﾞｰﾀ作成日時</td>
                        <td>：</td>
                        <td><%cwStr(apMeisaiDBResult.RecordTbl(IDX_SOKUHOU_DATA_SAKUSEIBI,0)) %></td>
                    <%End If%>
                </tr>
                <%If aplngFcMode_tar010 = G_CON_FC_MODE_SEE Or aplngFcMode_tar010 = G_CON_FC_MODE_SER Then%>
                    <tr>
                        <%If aplngFcMode_tar010 = G_CON_FC_MODE_SEE Then%>                    
                            <td>企業名(R)</td>               
                        <%ElseIf aplngFcMode_tar010 = G_CON_FC_MODE_SER Then%>
                            <td>企業名(E)</td>                    
                        <%End If%>
                        <td>：</td>
                        <td>
                            <%If aplngTenpoCD_tar010 <> 99999 Then%>
                                <%cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_MEISHOU,0))%>
                            <%End If%>
                        </td>
                        <td colspan="3"></td>
                    </tr>
                <%End If%>
                <tr>
                    <%If aplngTenpoCD_tar010 = 99999 Then%>
                        <td>総合計</td>
                        <td colspan="5"></td>
                    <%Else%>
                        <td>店舗名</td>
                        <td>：</td>
                        <td style="width:280px;"><%cwStr(xTenpoMeishou)%></td>
                        <td colspan="3"></td>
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
        <div class="forMessage" style="text-align:center;"><% Response.Write afGetMessage(aplngResultCode_tar010) %></div>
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
'*              : Rev 24.7.25  V2A9-856 iOS17・Android13対応（s-1248） by 堺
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
'             : Rev 19.8.29 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
%>
<div id="divMeisaiHtml" style="margin-left:10px;padding-bottom:10px;">	
    <table  style="width:700px;margin-top:10px;">
		<tr>
		    <td style="width:700px;">※印は<%cwStr(apstrHyojijouken_tar010)%>、未会計による計算値です</td>
		</tr>
	</table>			
	<table style="width:700px;" class="tbl_radius tbl_shadow tbl_border">
		<tr>
			<td class="cell_header" colspan="2">&nbsp;総　売　上</td>
			<td class="cell_field " align="right"></td>
			<td class="cell_field " align="center"></td>
			<td class="cell_field " align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_SOU_URIAGE,0),0)) %></td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2" style="width:25%">&nbsp;&nbsp;&nbsp;割　引</td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_WARIBIKI_KENSUU,0),0)) %></td>
			<td class="cell_field" align="center">組</td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_WARIBIKI_KINGAKU,0),0)) %></td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2" style="width:25%">&nbsp;&nbsp;&nbsp;値　引</td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_NEBIKI_KENSUU,0),0)) %></td>
			<td class="cell_field" align="center">組</td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_NEBIKI_KINGAKU,0),0)) %></td>
		</tr>
		<tr>						
			<td class="cell_header" colspan="2" style="width:25%">&nbsp;&nbsp;&nbsp;販促券</td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_HANSOKUKEN_KENSUU,0),0)) %></td>
			<td class="cell_field" align="center">枚</td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_HANSOKUKEN_KINGAKU,0),0)) %></td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">&nbsp;値引後売上</td>
			<td class="cell_field"></td>
			<td class="cell_field"></td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_NEBIKIGO_URIAGE,0),0)) %></td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">&nbsp;サービス料</td>
			<td class="cell_field"></td>
			<td class="cell_field"></td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_SABISU_RYOU,0),0)) %></td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">&nbsp;純　売　上</td>
			<td class="cell_field"></td>
			<td class="cell_field"></td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JUN_URIAGE,0),0)) %></td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;外税対象売上</td>
			<td class="cell_field"></td>
			<td class="cell_field"></td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_SOTOZEI_TAISHOU,0),0)) %></td>
		</tr>
        <% If apstrUriagebi_tar010 >= apstrReducedTaxRateStartDate_tar010 Then %>
		    <tr>
			    <td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
			    <td class="cell_field"></td>
			    <td class="cell_field"></td>
			    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_SOTOZEI_TAISHOU_HYOJUN,0),0)) %></td>
		    </tr>
		    <tr>
			    <td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
			    <td class="cell_field"></td>
			    <td class="cell_field"></td>
			    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_SOTOZEI_TAISHOU_KEIGEN,0),0)) %></td>
		    </tr>
        <% End If %>
		<tr>
			<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;内税対象売上</td>
			<td class="cell_field"></td>
			<td class="cell_field"></td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_UTIZEI_TAISHOU,0),0)) %></td>
		</tr>
        <% If apstrUriagebi_tar010 >= apstrReducedTaxRateStartDate_tar010 Then %>
		    <tr>
			    <td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
			    <td class="cell_field"></td>
			    <td class="cell_field"></td>
			    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_UTIZEI_TAISHOU_HYOJUN,0),0)) %></td>
		    </tr>
		    <tr>
			    <td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
			    <td class="cell_field"></td>
			    <td class="cell_field"></td>
			    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_UTIZEI_TAISHOU_KEIGEN,0),0)) %></td>
		    </tr>
        <% End If %>
		<tr>
			<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;非課税対象売上</td>
			<td class="cell_field"></td>
			<td class="cell_field"></td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_HIKAZEI_TAISHOU,0),0)) %></td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">&nbsp;消　費　税</td>
			<td class="cell_field"></td>
			<td class="cell_field"></td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_SHOUHIZEI,0),0)) %></td>
		</tr>
        <% If apstrUriagebi_tar010 >= apstrReducedTaxRateStartDate_tar010 Then %>
		    <tr>
			    <td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;標準税率分</td>
			    <td class="cell_field"></td>
			    <td class="cell_field"></td>
			    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_SHOUHIZEI_HYOJUN,0),0)) %></td>
		    </tr>
		    <tr>
			    <td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;軽減税率分</td>
			    <td class="cell_field"></td>
			    <td class="cell_field"></td>
			    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_SHOUHIZEI_KEIGEN,0),0)) %></td>
		    </tr>
        <% End If %>
		<tr>
			<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;(内税消費税)</td>
			<td class="cell_field"></td>
			<td class="cell_field"></td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_UTIZEI_SHOUHIZEI,0),0)) %></td>
		</tr>
        <% If apstrUriagebi_tar010 >= apstrReducedTaxRateStartDate_tar010 Then %>
		    <tr>
			    <td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
			    <td class="cell_field"></td>
			    <td class="cell_field"></td>
			    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_UTIZEI_SHOUHIZEI_HYOJUN,0),0)) %></td>
		    </tr>
		    <tr>
			    <td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
			    <td class="cell_field"></td>
			    <td class="cell_field"></td>
			    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_UTIZEI_SHOUHIZEI_KEIGEN,0),0)) %></td>
		    </tr>
        <% End If %>
		<tr>
			<td class="cell_header" colspan="2">&nbsp;値割引税</td>
			<td class="cell_field"></td>
			<td class="cell_field"></td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_NEWARIBIKI_ZEI,0),0)) %></td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">&nbsp;未　会　計</td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_MIKAIKEI_KENSUU,0),0)) %></td>
			<td class="cell_field" align="center">件</td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_MIKAIKEI_KINGAKU,0),0)) %></td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">&nbsp;合　計</td>
			<td class="cell_field"></td>
			<td class="cell_field"></td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_GOUKEI,0),0)) %></td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">&nbsp;組数／組単価 ※</td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KUMISUU,0),0)) %></td>
			<td class="cell_field" align="center">組</td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KUMI_TANKA,0),0)) %></td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">&nbsp;客数／客単価 ※</td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KYAKUSUU,0),0)) %></td>
			<td class="cell_field" align="center">名</td>
			<td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KYAKU_TANKA,0),0)) %></td>
		</tr>
		<tr>
			<td class="cell_header" colspan="2">&nbsp;席回転率／席単価 ※</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_SEKI_KAITENRITU,0),2)) %></td>
		    <td class="cell_field"></td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_SEKI_TANKA,0),0)) %></td>
		</tr>
		<tr>
		    <td class="cell_header" colspan="2">&nbsp;坪回転率／坪単価 ※</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_TUBO_KAITENRITU,0),2)) %></td>
		    <td class="cell_field"></td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_TUBO_TANKA,0),0)) %></td>
		</tr>
		<tr>
		    <td class="cell_header" colspan="2"><p>&nbsp;予算比／売上予算 ※</p></td>                            		    			
		    <td class="cell_field" align="right">
            <% If cfNullToDefault(apMeisaiDBResult.RecordTbl(IDX_URIAGE_YOSAN, 0),"") <> "" Then %>
                <%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_URIAGE_YOSANHI,0),2)) %>
            <% End If %>
		    </td>                            
		    <td class="cell_field" align="center">％</td>                            
		    <td class="cell_field" align="right">
            <% If cfNullToDefault(apMeisaiDBResult.RecordTbl(IDX_URIAGE_YOSAN, 0),"") <> "" Then %>
                <%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_URIAGE_YOSAN,0),0)) %>
            <% End If %>
		    </td>                            
		</tr>
		<tr>				
		    <td class="cell_header" colspan="2"><p>&nbsp;予算比／客数予算</p></td>		    	
		    <td class="cell_field" align="right">
            <% If cfNullToDefault(apMeisaiDBResult.RecordTbl(IDX_KYAKUSUU_YOSAN, 0),"") <> "" Then %>
                <%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KYAKUSUU_YOSANHI,0),2)) %>
            <% End If %>
		    </td>
		    <td class="cell_field" align="center">％</td>
		    <td class="cell_field" align="right">
            <% If cfNullToDefault(apMeisaiDBResult.RecordTbl(IDX_KYAKUSUU_YOSAN, 0),"") <> "" Then %>
                <%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KYAKUSUU_YOSAN,0),0)) %>
            <% End If %>
		    </td>
		</tr>
		<tr>						
		    <td class="cell_header" rowspan="11" style="width:3%">支払内訳</td>				
		    <td class="cell_header">&nbsp;現金</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_GENKIN_URIAGE_KENSUU,0),0)) %></td>
		    <td class="cell_field" align="center">件</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_GENKIN_URIAGE_KINGAKU,0),0)) %></td>
		</tr>
		<tr>
		    <td class="cell_header">&nbsp;クレジット</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KUREGITTO_KENSUU,0),0)) %></td>
		    <td class="cell_field" align="center">件</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KUREJITTO_KINGAKU,0),0)) %></td>
		</tr>
		<tr>
		    <td class="cell_header">&nbsp;金券</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KINKEN_KENSUU,0),0)) %></td>
		    <td class="cell_field" align="center">件</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KINKEN_KINGAKU,0),0)) %></td>
		</tr>
		<tr>
		    <td class="cell_header">&nbsp;クーポン（釣銭あり）</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KUUPON_TURIARI_KENSUU,0),0)) %></td>
		    <td class="cell_field" align="center">件</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KUUPON_TURIARI_KINGAKU,0),0)) %></td>
		</tr>
		<tr>
		    <td class="cell_header">&nbsp;クーポン（釣銭なし）</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KUUPON_TURINASI_KENSUU,0),0)) %></td>
		    <td class="cell_field" align="center">件</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KUUPON_TURINASI_KINGAKU,0),0)) %></td>
		</tr>
		<tr>
		    <td class="cell_header">&nbsp;掛売</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KAKEURI_KENSUU,0),0)) %></td>
		    <td class="cell_field" align="center">件</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KAKEURI_KINGAKU,0),0)) %></td>
		</tr>
		<tr>
		    <td class="cell_header">&nbsp;</td>
		    <td class="cell_field" align="right"></td>
		    <td class="cell_field" align="center"></td>
		    <td class="cell_field" align="right"></td>
		</tr>
		<tr>
		    <td class="cell_header">&nbsp;</td>
		    <td class="cell_field" align="right"></td>
		    <td class="cell_field" align="center"></td>
		    <td class="cell_field" align="right"></td>		    					
		</tr>
		<tr>
		    <td class="cell_header">&nbsp;その他</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_SONOTA_KAISUU,0),0)) %></td>
		    <td class="cell_field" align="center">件</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_SONOTA_KINGAKU,0),0)) %></td>
		</tr>
		<tr>
		    <td class="cell_header">&nbsp;端数値引</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_HASUU_KENSUU,0),0)) %></td>
		    <td class="cell_field" align="center">件</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_HASUU_KINGAKU,0),0)) %></td>
		</tr>
		<tr>
		    <td class="cell_header">&nbsp;差額</td>
		    <td class="cell_field"></td>
		    <td class="cell_field"></td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KUUPON_SAGAKU,0),0)) %></td>
		</tr>
        <tr>                      
		    <td class="cell_header" rowspan="4" style="width:3%">取消</td>                     
		    <td class="cell_header" colspan="1">&nbsp;ﾊﾝﾃﾞｨﾒﾆｭｰ取消</td>			
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_HANDHI_KENSUU,0),0)) %></td>
		    <td class="cell_field" align="center">件</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_HANDHI_KINGAKU,0),0)) %></td>
		</tr>
		<tr>                           
            <td class="cell_header" colspan="1">&nbsp;POSﾒﾆｭｰ取消</td>				
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_TEISEI_KENSUU,0),0)) %></td>
		    <td class="cell_field" align="center">件</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_TEISEI_KINGAKU,0),0)) %></td>
		</tr>
		<tr>                       
            <td class="cell_header" colspan="1">&nbsp;会計前一括取消</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KAIKEIMAE_KENSUU,0),0)) %></td>
		    <td class="cell_field" align="center">件</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KAIKEIMAE_KINGAKU,0),0)) %></td>
		</tr>
		<tr>                           
            <td class="cell_header" colspan="1">&nbsp;会計後一括取消</td>			
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_MODOSI_KENSUU,0),0)) %></td>
		    <td class="cell_field" align="center">件</td>
		    <td class="cell_field" align="right"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_MODOSI_KINGKAU,0),0)) %></td>
		</tr>
    </table>
</div>
<%
End Sub
%>
