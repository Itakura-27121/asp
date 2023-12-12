<!-- kensaku.asp Rev 23.11.17 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./kensaku_js.asp"-->
<%
'************************************************************************
'*  ファイル名　: kensaku.asp
'*  機能概要　　: 検索条件を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 11.6.10 新規作成 by 橋本
'*              : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************

'変数宣言
Dim apStrSysDate        'システム日付
Dim apLngKigyoCd        '所属企業コード
Dim apStrKessanD        '決算日
Dim apStrKessanM        '決算月
Dim apIntIndex          'カウンタ
DIm apIntNendoFlg       '年度フラグ
Dim apIntGetudoFlg      '月度フラグ
Dim apStrNendo          '年度
Dim apStrGetudo         '月度
Dim apStrKitenDay       '基点日
Dim apIntDefault_ErrCd  'エラーコード
Dim apStrDetail         'エラー内容
Dim apArrTenpoTbl()     '店舗保存配列
Dim apArrTenpoWk        '店舗保存配列(一時用)
Dim apStrTenpoCnt       '店舗保存配列・件数
Dim apIntTenpoCd        '店舗コード
Dim apIntYear           '遷移先画面の年

Dim apStrSelNendo       '検索条件(年度)
Dim apStrRdoJyoken      '検索条件(ラジオボタン)
Dim apIntSelTenpCd      '検索条件(店舗コード)
Dim apStrRdoTanni       '検索条件(検索単位：ラジオボタン)
Dim apStrRdoJyokenName  '検索条件表示名
Dim apStrSelGyotai      '検索条件(業態)
Dim apStrSelGyotaiName  '検索条件(業態名)
Dim apStrSelTenpo       '検索条件(店舗)
Dim apStrSelTenpoIdx    '検索条件（店舗インデックス）
Dim apStrSelTenpoName   '検索条件(店舗名)

Dim apStrCookieCount    'クッキーカウント
Dim apStrDispCount      '表示カウント
Dim apStrBackFlg        '戻るボタン押下フラグ
Dim apStrSeniMotoURL    '遷移元URL
Dim apStrKensakuOn      '検索/更新フラグ
Dim apStrBackUrl        '自画面URL

Dim apIntResetGyotaiCd  '業態選択値(リセット用)
Dim apStrResetRdoJyoken '検索条件選択値(リセット用)
Dim apStrResetRdoTanni  '検索単位選択値(リセット用)
Dim apStrResetSelNendo  '年度選択値(リセット用)

Function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.10 新規作成 by 橋本
'************************************************************************
  Dim xStrSql         'SQL文字列
  Dim xIntKensu       '件数
  Dim xStrData()      '決算データ
  
  
  afGetHiduke = False
  
  'システム日付取得(yyyy/mm/dd)
  apStrSysDate = Left(cfSetDatetime(),10)
  
  '決算月・決算日を抽出
  xStrSql = "SELECT"
  xStrSql = xStrSql & " 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
  xStrSql = xStrSql & " FROM M_企業"
  xStrSql = xStrSql & " WHERE 企業CD=" & apLngKigyoCd

  Select Case cfMkArraySearchData(xStrSql,xIntKensu,xStrData,False)
  Case SQL_NG
    apIntDefault_ErrCd = SQL_NG
    apstrDetail = "afGetHiduke(kensaku.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
    Call csOutputLogTxt(ERR.NUMBER, apstrDetail, "Error", P_CON_LOG_NAME)
    Exit Function
  Case SQL_DATA_NONE
    apIntDefault_ErrCd = 1
    Exit function
  Case Else
  End Select

  '年度フラグ,月度フラグ
  apIntNendoFlg = xStrData(2,0)
  apIntGetudoFlg = xStrData(3,0)
  
  '月・日の累計期間を算出するときに比較する
  apStrKessanM = right("00" & Clng(xStrData(0,0)),2)
  apStrKessanD = right("00" & Clng(xStrData(1,0)),2)
  
  '月度を検索
  apStrGetudo = cfChangeNengetudo(apStrSysDate, apStrKessanM, apStrKessanD, apIntNendoFlg, apIntGetudoFlg)

  '年度を検索
  apStrNendo = Left(apStrGetudo,4)
  
  afGetHiduke = True

End Function

Function afGetTenpo()
'************************************************************************
'*  関数名　　: Function afGetTenpo() 
'*  機能概要　: 店舗データ取得(画面遷移用)
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.6.10 新規作成 by 橋本
'************************************************************************
  Dim xStrSql     'SQL文
  Dim xTo
  
  afGetTenpo = False
  
  '---*---*---店舗取得(開始)---*---*---*---*---*---       
  xStrSQL = "SELECT"
  xStrSQL = xStrSQL & " 表示順, 表示店舗CD,M_店舗.店舗名称,M_店舗.業態CD"
  xStrSQL = xStrSQL & " FROM " & cfGetTargetMasterTableName(0)
  xStrSQL = xStrSQL & " INNER JOIN M_店舗"
  xStrSQL = xStrSQL & " ON MT_店舗選択表示.表示店舗CD = M_店舗.店舗CD"
  xStrSQL = xStrSQL & " AND MT_店舗選択表示.ログオン企業CD = M_店舗.企業CD"
  xStrSQL = xStrSQL & " INNER JOIN M_業態"
  xStrSQL = xStrSQL & " ON M_店舗.業態CD = M_業態.業態CD"
  xStrSQL = xStrSQL & " AND M_店舗.企業CD = M_業態.企業CD"
  xStrSQL = xStrSQL & " WHERE 表示企業CD = " & apLngKigyoCd
  xStrSQL = xStrSQL & " AND 表示切替日 >= '" & apStrKitenDay & "'"
  xStrSQL = xStrSQL & " AND 表示店舗区分 = 0"
  xStrSQL = xStrSQL & " ORDER BY M_業態.業態CD, 表示順"
  
  Select Case cfMkArraySearchData(xStrSQL,apStrTenpoCnt,apArrTenpoTbl,False)
  Case SQL_NG
    'エラー
    Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME) 
    apIntDefault_ErrCd = SQL_NG
    Exit Function
  Case SQL_DATA_NONE
    '検索データ無し
    apIntDefault_ErrCd = 2
    Exit Function
  Case SQL_SUCCESS
    apArrTenpoWk = apArrTenpoTbl
  End Select
  '---*---*---店舗取得(終了)---*---*---*---*---*---   
  
  afGetTenpo = True

End Function

Sub asSetSearchCondition()
'************************************************************************
'*  関数名      : Sub asSetSearchCondition() 
'*  機能概要    : 検索条件設定(画面遷移時)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　　: Rev 11.6.29 新規作成 by 橋本
'*              : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xArr

  '遷移回数
  Call cfMoveCount(apStrCookieCount, apStrDispCount)
  
  '戻りフラグ
  If Request("hidBackflg") <> "" Then
    apStrBackFlg = Request("hidBackflg")
  Else
    apStrBackFlg = 0
  End If
    
  '検索/更新フラグ取得
  If Request("hidKensakuOn") <> "" then
    apStrKensakuOn = Request("hidKensakuOn")
  Else
    apStrKensakuOn = 0
  End If
  
  apStrNextSearchExecuteFlg = 0

  'Cookieより値取得
  Call cfGetCookieDdown(apStrBackFlg, apStrCookieCount, apStrDispCount, xArr)
  
  If Request("hidDispCount") <> "" Then
    If apStrPhase <> P_CON_SEARCH And apStrPhase <> P_CON_UPDATE Then
      If apStrBackFlg = 0 Then
        '遷移リンク押下で当画面に遷移した場合
        apStrSelNendo  = Request("selNendo")
        apStrRdoJyoken = Request("rdoJyoKen")
        apStrRdoJyokenName = Request("hidRdoJyoKen")
        apStrRdoTanni = Request("rdoTanni")
        apStrSelGyotai = Request("hidSelGyotaiCd")
        apStrSelGyotaiName = Request("hidSelGyotaiName")
        apStrSelTenpo = Request("selTenpoList")
        apStrSelTenpoIdx = Request("hidSelTenpoIdx")
      Else
        '戻るボタン押下で当画面に遷移した場合
        apStrSelNendo  = xArr("selNendo")
        apStrRdoJyoken = xArr("rdoJyoken")
        apStrRdoJyokenName = xArr("rdoJyokenName")
        apStrRdoTanni = xArr("rdoTanni")
        apStrSelGyotai = xArr("selGyotaiList")
        apStrSelGyotaiName = xArr("selGyotaiName")
        apStrSelTenpo = xArr("selTenpo")
        apStrSelTenpoIdx = xArr("selTenpo")
      End If
      apStrNextSearchExecuteFlg = xArr("nextSearchExecuteFlg")
    Else
      apStrSelNendo = Request("selNendo")
      If apStrPhase = "" Then
        apStrRdoJyoken = "1"
        apStrRdoTanni = "1"
      Else
        apStrRdoJyoken = Request("rdoJyoken")
        apStrRdoTanni = Request("rdoTanni")
      End If
      apStrRdoJyokenName = Request("hidRdoJyoKen")
      apStrSelGyotai = Request("hidSelGyotaiCd")
      apStrSelGyotaiName = Request("hidSelGyotaiName")
      apStrSelTenpo = Request("hidSelTenpoIdx")
    End If
  Else
    apStrSelNendo = Request("selNendo")
    If apStrPhase = "" Then
      apStrRdoJyoken = "1"
      apStrRdoTanni = "1"
    Else
      apStrRdoJyoken = Request("rdoJyoken")
      apStrRdoTanni = Request("rdoTanni")
    End If
    apStrRdoJyokenName = Request("hidRdoJyoKen")
    apStrSelGyotai = Request("hidSelGyotaiCd")
    apStrSelGyotaiName = Request("hidSelGyotaiName")
    apStrSelTenpo = Request("hidSelTenpoIdx")
  End If
  
  '前画面からの遷移時
  If Cstr(apstrNextSearchExecuteFlg) = "1" Then
    '管理者ログイン時以外
    If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then
      '年度範囲チェック
      If Cint(apStrSelNendo) <> Cint(apStrNendo) And Cint(apStrSelNendo) <> Cint(apStrNendo) + 1 Then
        apIntDefault_ErrCd = 4
      End If
    End If
  End If
  
  '戻り遷移先URL設定
  Call csSetBackURL(apStrKensakuOn, apStrBackFlg, xArr("hidSeniMot"), apStrBackURL ,apStrSeniMotoURL)
    
End Sub

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.10 新規作成 by 橋本
'*            : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  '検索画面用Javascript作成
  Call asCreateKensakuJavascript  
  
  Dim xIntIdx     'カウンタ
%>
<br>
<div id="divKensaku" class="divKensakuFrame" style="width:450px;height:auto;<% If apStrSearchFlg = "1" Then Response.Write "display:none" Else Response.Write "display:block" %>">
  <form id="frmSearch" name="frmSearch" method="post" action="">
    <table class="tbl_radius">
      <colgroup>
        <col width="100px">
        <col width="340px">
      </colgroup>
      <tr>
        <td nowrap class="common_search_cell_header">
          対象年度
        </td>
        <td class="cell_field tbl_border">
        <% '管理者ログイン時 %>
        <% If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
          <input type="text" id="idFromYear" name="selNendo" class="txtNum5" maxlength="4" onblur="afjChkNendo()" onfocus="this.focus()" value="<% If apStrSelNendo = "" Then Response.Write Left(apStrSysDate,4) Else Response.Write(apStrSelNendo) End If %>">
          <input type="text" name="dummy" style="display:none">
        <% Else %> 
          <select id="idFromYear" name="selNendo" class="selNum5">
          <% If apStrNendo <> "" Then
               If apStrSelNendo = "" Then
                 apStrSelNendo = apStrNendo
               End If
               For xIntIdx = Cint(apStrNendo) To Cint(apStrNendo) + 1
                 If Cint(apStrSelNendo) = xIntIdx Then %>
             <option value='<%= xIntIdx %>' selected>
              <% Else %>
             <option value='<%= xIntIdx %>'>
              <% End If %>
             <%= xIntIdx %></option>
              <% Next
               End If %>
          </select>
          <% End If %>&nbsp;年度
        </td>
      </tr>
      <tr>
        <td class="common_search_cell_header">
          検索条件
        </td>
        <td class="cell_field tbl_border">
          <input type="radio" id="rdoJyoKen1" name="rdoJyoken" value="1" <% If apStrRdoJyoken = "1" Then Response.Write "checked" End If %>>
          <label for="rdoJyoKen1">売上金額</label>
          <input type="radio" id="rdoJyoKen2" name="rdoJyoken" value="2" <% If apStrRdoJyoken = "2" Then Response.Write "checked" End If %>>
          <label for="rdoJyoKen2">客数</label>
        </td>
      </tr>
      <tr>
        <td class="common_search_cell_header">
          検索単位
        </td>
        <td class="cell_field tbl_border">
          <input type="radio" id="rdoTanni1" name="rdoTanni" value="1" onclick="asOnClickRdoTanni(1);" <% If apStrRdoTanni = "1" Then Response.Write "checked" End If %>>
          <label for="rdoTanni1">業態</label>
          <input type="radio" id="rdoTanni2" name="rdoTanni" value="2" onclick="asOnClickRdoTanni(2);" <% If apStrRdoTanni = "2" Then Response.Write "checked" End If %>>
          <label for="rdoTanni2">店舗</label>
        </td>
      </tr>
      <tr id="idSelTanniGyotai">
        <td class="common_search_cell_header">
          業態名
        </td>
        <td class="cell_field tbl_border">
          <select name="selGyotaiList" id="idGyotaiSelector" class="sel_100per">
          </select>
        </td>
      </tr>
      <tr id="idSelTanniTenpo">
        <td class="cell_header_search TenpoSearchAreaOpener">
          店舗名
            <img src="<%= G_CON_IMG_ICON_SEARCH_GLASS %>" id="imgTenpoSearch" 
               class="img_button" width="20px" height="20px">
        </td>
        <td class="cell_field tbl_border">
          <select name="selTenpoList" id="idTenpoSelector" class="sel_100per">
          </select>
        </td>
      </tr>
      <tr>
        <td>
        </td>
        <td class="cell_right">
        <%'リセットボタン%>                     
          <img src="<%= G_CON_IMG_BTN_SUB_RESET %>" class="img_button" onclick="asjSearchReset();" alt="入力リセット" style="margin-top:5px;"/>
        </td>
      </tr>
    </table>
    <input type="hidden" id="hidSearchDispFlg" name="hidSearchDispFlg" value="<%= apStrSearchFlg %>">
    <input type="hidden" name="hidPhase" value="<%= SESSION("PROCID") %>">
    <input type="hidden" name="hidKessanM" value="<%= apStrKessanM %>">
    <input type="hidden" name="hidKessanD" value="<%= apStrKessanD %>">
    <input type="hidden" name="hidNendoFlg" value="<%= apIntNendoFlg %>">
    <input type="hidden" name="hidGetudoFlg" value="<%= apIntGetudoFlg %>">
    <input type="hidden" id="hidSelGyotaiCd" name="hidSelGyotaiCd" value="<%= apStrSelGyotai %>">
    <input type="hidden" id="hidSelGyotaiName" name="hidSelGyotaiName" value="<%= apStrSelGyotaiName %>">
    <input type="hidden" id="hidSelTenpoIdx" name="hidSelTenpoIdx" value="<%= apStrSelTenpo %>">
    <input type="hidden" id="hidRdoJyoKen" name="hidRdoJyoKen" value="<%= Request("hidRdoJyoKen") %>">
    <input type="hidden" id="hidRdoTanni"     name="hidRdoTanni" value="<%= Request("hidRdoTanni") %>">
    <input type="hidden" id="hidTenpoCd"       name="hidTenpoCd" value="<%= apIntTenpoCd %>">
    <input type="hidden" name="hidTenpoCnt" value="<%= apStrTenpoCnt %>">
    <input type="hidden" id="selMonth" name="selMonth" value="<%= Right(apStrGetudo,2) %>">
    <input type="hidden" name="hidIntYear" value="<%= apIntYear %>">
    <input type="hidden" name="hidInputChk" value="0">
    <% 'リセット用hidden項目 %>
    <input type="hidden" id="hidResetGyotaiCd" name="hidResetGyotaiCd" value="<%= apIntResetGyotaiCd %>">
    <input type="hidden" id="hidResetRdoJyoken" name="hidResetRdoJyoken"   value="<%= apStrResetRdoJyoken %>">
    <input type="hidden" id="hidResetRdoTanni" name="hidResetRdoTanni"   value="<%= apStrResetRdoTanni %>">
    <input type="hidden" id="hidResetNendo" name="hidResetNendo"     value="<%= apStrResetSelNendo %>">
    <% '画面遷移用店舗コードリスト %>
    <% For xIntIdx=0 To apStrTenpoCnt-1
         Response.Write("<input type='hidden' id='hidTenpoTbl' name='hidTenpoTbl' value=" & apArrTenpoTbl(0,xIntIdx) & ":" & apArrTenpoTbl(1,xIntIdx) & ">")
       Next %>
    <% '画面遷移用店舗コード取得用リスト %>
    <% For xIntIdx=0 To apStrTenpoCnt-1
         Response.Write("<input type='hidden' id='hidTenpoWk'' name='hidTenpoWk' value=" & apArrTenpoWk(0,xIntIdx) & ":" & apArrTenpoWk(1,xIntIdx) & ":" & apArrTenpoWk(2,xIntIdx) & ":" & apArrTenpoWk(3,xIntIdx) & ">")
       Next %>
    <% '共通セレクト用hidden項目%>
    <input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= CInt(Right(Session("PROCID"),1))%>">
    <input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= apLngKigyoCd%>">
    <input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LOGONID") %>">
    <input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
    <input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apStrKitenDay%>">
    <input type="hidden" id="idSelect_Gyotai_InitValue"    name="Select_Gyotai_InitValue"    value="<%= Request("hidSelGyotaiCd") %>">
    <input type="hidden" id="idSelect_Gyotai_FlagNoSelect" name="Select_Gyotai_FlagNoSelect" value="0">
    <input type="hidden" id="idSelect_Tenpo_InitValue"     name="Select_Tenpo_InitValue"     value="<%= apStrSelTenpo %>">
    <input type="hidden" id="idSelect_Tenpo_FlagNoSelect"  name="Select_Tenpo_FlagNoSelect"  value="0">
    <input type="hidden" id="idSelect_Common_FormId" name="Select_Common_FormId" value="frmSearch">
    <% 'ドリルダウン用hidden項目 %>
    <% Call csMoveDisp_hiddenHtml(apStrDispCount, apStrCookieCount, "0", P_CON_URL, apStrSeniMotoURL, apStrNextSearchExecuteFlg) %>
    <% 'セッションチェック用hidden項目 %>
    <% Call csSessionCheck_hiddenHtml() %>
  </form>
</div>
<br/>
<%
End Sub
%>
