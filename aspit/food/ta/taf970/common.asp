<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<!--#INCLUDE FILE="meisai.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名　　: common.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "日別売上予測入力"  'プログラム名
Const P_CON_COL_WIDTH = "730"           '幅設定用
Const P_CON_SEARCH = "search"           'フェーズ判定用(検索)
Const P_CON_UPDATE = "update"           'フェーズ判定用(更新)
Const UPDATE_SUCCESS = 9                '更新成功(メッセージ表示判定用)

Dim aplngKigyoCd      'ﾛｸﾞｲﾝ企業ｺｰﾄﾞ
Dim aplngTenpoCd      'ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
Dim apstrLogonId      'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim apintErrorCd      'ｴﾗｰｺｰﾄﾞ
Dim apstrPGID         'プログラムID
Dim apintFcKbn        'FC区分
Dim apstrKiten        '基点日
Dim apintKbn          '本部 or 店舗
Dim apstrPhase        '処理フェーズ(search/update)

Dim apstrSysDate			'ｼｽﾃﾑ日付
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
Dim apstrKessanD			'決算日
%>

<%
Sub asMainInit()
'************************************************************************
'*  関数名        : Sub asMainInit()
'*  機能概要    : 初期処理
'*  引数        : 
'*  備考        :
'*  更新履歴　　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************

    '変数の初期化
    apintErrorCd = 0
    aplngKigyoCd = Session("wk_ComCD")
    aplngTenpoCd = Session("wk_BrcCD")
    apstrPGID = SESSION("PROCID")
    apintFcKbn = CInt(Right(Session("PROCID"),1))
    apstrLogonId = Session("LOGONID")
    apstrPhase = ""
    
    '処理フェーズ取得
    apstrPhase = CStr(Request("hidPhase"))
    
    '本部・店舗区分設定
    If Session("wk_ComType") = "3" or Session("wk_ComType") = "5" Then
        '本部
        apintKbn = 1
    Else
        '店舗
        apintKbn = 0
    End If 
    
    'DB接続
    If Not cfConnectDatabase() Then
        apintErrorCd = SQL_NG
        Exit Sub
    End If
    
    '検索条件の日付ﾃﾞｰﾀ取得
    If (afGetHiduke=False) Then
        Exit Sub
    End if
    
    Dim xTo
    
    '閉店の基点日を取得
    Call csGetGetudoDate(apstrDefMonth,apstrKessanD,apintGetudoFlg,apstrKiten,xTo)
    
    '店舗一覧をワークに登録
    If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
        apintErrorCd = SQL_NG
        Exit sub
    End If
    
    If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, False) Then
        '店舗リストが存在しません
        apintErrorCd = 3
        Exit Sub
    End If
    
    'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
    If Not cfIsExsistKigyoList(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, False) Then
        '企業リストが存在しません
        apintErrorCd = 2
        Exit Sub
    End If
    
    
    '閉店店舗ログインチェック(店舗ログイン時のみ)
    If apintKbn = 0 Then
        Dim xResult
        Dim xTenpoIndex
    
        '(1)店舗リストIndex取得
        xTenpoIndex = cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, False)
    
        '(2)閉店店舗チェック
        xResult = cfJudgeHeitenTenpo(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, aplngKigyoCd, xTenpoIndex, False)
    
        Select Case xResult
            case SQL_NG
                'DBエラー
                apintErrorCd = SQL_NG
                Exit Sub
            case SQL_DATA_NONE
                '閉店店舗でデータの入力はできません
                apintErrorCd = 4
                Exit Sub
        End Select
    End If
    
    '処理フェーズが検索・更新の場合に明細関連の処理を実行する
    If apstrPhase = P_CON_SEARCH or apstrPhase = P_CON_UPDATE Then
        Call asMeisaiInit()
    End If
    
End Sub
%>

<%
Sub asCreateHTML()
'************************************************************************
'*  関数名      : Sub asCreateHTML()
'*  機能概要    : HTML画面表示
'*  備考        :
'*  更新履歴　　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
%>
<!-- HTML作成 -->
<html>
  <title><%= P_CON_TITLE %></title>
  <head>
    <meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
    <meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
    <link rel="StyleSheet" type="text/css" href="<% = TA_CSS %>">
    <% '共通CSS、JavaScriptファイルInclude
       Call csIncludeCommonCssHtmlHeader()
       Call csIncludeCommonJavascriptHtmlHeader()
       '個別JavaScript関数呼出
       Call asCreateJavascriptForSearch()
       Call asCreateJavascriptForMeisai()
       '*** 日付ｾﾚｸﾄ用ﾌﾟﾛｼｰｼﾞｬ ***
       Call csIncludeCommonJavascript_Ta()
       '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
       Call csIncludeTenpoSelectHeader()
       Call csIncludeTenpoSearchHeader()
       Call csIncludeKigyoSelectHeader()
    %>
  </head>
  
<% '画面初期表示時のｴﾗｰ発生時、全ｺﾏﾝﾄﾞﾎﾞﾀﾝを非表示に設定する %>
  <body onload="asjInitDisplay('<%=apintErrorCd%>')">
    <div id="idDivMain">
    <div class="divHeader">
      <div class="divCommand">
        <%'コマンド用のASPファイルをインクルード%>
        <!--#INCLUDE FILE="command.asp"-->
      </div>
      <div class="divTitle" style="width:<%=P_CON_COL_WIDTH%>;">
        <%'タイトル用のASPファイルをインクルード%>
          <!--#INCLUDE FILE="title.asp"-->
      </div>
    </div>
    
    <div class="divMain">
<%      If apintErrorCd = 0 Then
            '検索部作成 %>
            <div id="divKensaku" style="width:<%=P_CON_COL_WIDTH%>;">
              <div id="divKensakuFrame" class="divKensakuFrame">
<%                Call asMakeSearchHTML() %>
              </div>
            </div>
<%      Else
            'ﾒｯｾｰｼﾞ表示
            Call asEditError(apintErrorCd)
        End If %> 
        
<%      '明細部%>
        <div id="divMeisai" style="width:100%;">
<%      If apstrPhase = P_CON_SEARCH or apstrPhase = P_CON_UPDATE Then
            Call asMakeMeisaiHTML() 
        End If %>
        </div>
    </div>
          
    <%'ポップアップ時背景 & カレンダー%>
    <%Call csCommonDivHtml()%>
    
    <%'【POPUP】店舗検索画面%>
    <input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="50">
    <input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="50">
    <%Call csCreateTenpoSearchHtml()%>
  </div>
  </body>
</html>
<% End Sub %>