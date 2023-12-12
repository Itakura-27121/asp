<!-- meisai.asp Rev 23.11.17 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 明細を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.6.6 新規作成 by 橋本
'*                : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
Dim apArrDataTbl()        'データ保存配列
Dim apArrMeisaiTbl()      'データ保存配列(明細)
Dim apIntDataCnt              '検索結果データ件数
Dim apStrDateN_F                  '対象期間FROM
Dim apStrDateN_T                  '対象期間TO
Dim apIntGyotaiCd                 '業態ｺｰﾄﾞ
Dim apIntTaisyoNendo            '対象年度
'Function afGetTenpoInfo()で取得
Dim aplngTenpoCd          '店舗CD
Dim apstrTenpoName        '店舗名称

Dim apstrTukibetuLinkFlg	'月別予算入力へのリンク表示有無判断


Function afGetTenpoInfo()
'************************************************************************
'*  関数名      : Function afGetTenpoInfo() 
'*  機能概要    : 店舗CD、店舗名称の取得()
'*  引数        : 無し
'*  戻り値      : True:成功,False:失敗
'*  備考        :
'*  更新履歴    : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xSql
  Dim xTmpTbl()
  Dim xTmpCnt

  If apStrSelTenpoIdx = "" Then
    If apStrSelTenpo = "" Then
      apStrSelTenpoIdx = Request("hidSelTenpoIdx")
    Else
      apStrSelTenpoIdx = apStrSelTenpo
    End If
  End If

  afGetTenpoInfo = False

  xSql = ""
  xSql = xSql & "SELECT"
  xSql = xSql & " [M_店舗].[店舗CD]"
  xSql = xSql & " , [M_店舗].[店舗名称]"
  xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
  xSql = xSql & " WHERE EXISTS "
  xSql = xSql & "(SELECT * FROM "
  xSql = xSql & "("
  xSql = xSql & cfGetSelectedTenpoSubQuery(G_CON_FC_MODE_NORMAL, apLngKigyoCd, Session("LOGONID"), G_CON_TENPO_KBN_TENPO, apStrKitenDay, apLngKigyoCd, apStrSelTenpoIdx)
  xSql = xSql & ") AS WK_店舗"
  xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
  xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
  xSql = xSql & ")"
    
  Select Case cfMkArraySearchData(xSql, xTmpCnt, xTmpTbl, False)
  Case SQL_SUCCESS
    aplngTenpoCd   = CLng(xTmpTbl(0, 0))
    apstrTenpoName = CStr(xTmpTbl(1, 0))
  Case SQL_DATA_NONE
    'データ無しをエラーとする
    Call csOutputLogTxt(err.number, "afGetTenpoInfo(meisai.asp):SQL_DATA_NONE【SQL】" & xSql, "Error", Session("PROCID"))
    Exit Function
  Case Else
    'SQL_NG
    Call csOutputLogTxt(err.number, "afGetTenpoInfo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
    Exit Function
  End Select

  afGetTenpoInfo = True
    
End Function

Sub asGetInitData()
'************************************************************************
'*  関数名　　: asGetInitData() 
'*  機能概要　: 初期処理
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.6.6 新規作成 by 橋本
'************************************************************************   
  Dim xStrMM        '月
  Dim xIntIdx       '添字
  
  '業態コード(セレクトボックス値は企業CD+業態CD)
  apIntGyotaiCd = Right(apStrSelGyotai,4)
  '対象年度
  apIntTaisyoNendo = Cint(apStrSelNendo)
  
  '---*---*---明細テーブル作成---*---*---
  Erase apArrMeisaiTbl
  Redim apArrMeisaiTbl(4,12)
  
  Call csChangeNendo(apIntTaisyoNendo,right("00" & Request("hidKessanM"),2),right("00" & Request("hidKessanD"),2),Request("hidNendoflg"),Request("hidGetudoFlg"),apStrDateN_F,apStrDateN_T)
  
  xStrMM = left(apStrDateN_F,7)
  xIntIdx = 0
  Do
    If xIntIdx = 12 Then
      Exit Do
    End If
    '当年月度
    apArrMeisaiTbl(0,xIntIdx) = xStrMM
    '前年平均売上
    apArrMeisaiTbl(1,xIntIdx) = "0"
    '前年構成比
    apArrMeisaiTbl(2,xIntIdx) = "0.00"
    '当年平均売上
    apArrMeisaiTbl(3,xIntIdx) = "0"
    '当年構成比
    apArrMeisaiTbl(4,xIntIdx) = "0.00"
    
    xStrMM = left(DateAdd("m",1,xStrMM & "/01") ,7)
    
    xIntIdx = xIntIdx + 1
  Loop
  
  '---*---*---合計エリアのクリア---*---*---
  '月
  apArrMeisaiTbl(0,12) = "合計"
  '前年平均売上
  apArrMeisaiTbl(1,12) = "0"
  '前年構成比
  apArrMeisaiTbl(2,12) = "　"
  '当年平均売上
  apArrMeisaiTbl(3,12) = "0"
  '当年構成比
  apArrMeisaiTbl(4,12) = "　"
End Sub

Function afGetM_Data()
'************************************************************************
'*  関数名　　: afGetM_Data() 
'*  機能概要　: 明細データの取得（M_月別売上比率）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: Rev 11.6.6 新規作成 by 橋本
'*            : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xIntIdx             '添字
  Dim xIntIdy             '添字
  Dim xSql             'SQL文
  Dim xStrRadioValue  '検索条件（金額or客数）
  
  '--*---*---ファイル検索--*---*---
  'SQL文作成
  If apStrRdoJyoken = "1" Then  
    xStrRadioValue = P_CON_KINGAKU
  Else
    xStrRadioValue = P_CON_KYAKUSU
  End If
  
  'エラー時も次のステップへ進む
  On Error Resume Next
  xSql = "SELECT 年度" 
  For xIntIdx = 1 To 12 Step 1
    xSql = xSql & ",月" & xStrRadioValue & xIntIdx & _
                        ",月" & xStrRadioValue & "比率" & xIntIdx
  Next

  Select Case apStrRdoTanni
    Case "1" 
      xSql = xSql & " FROM M_月別売上比率" & _
                          " WHERE 企業CD = " & apLngKigyoCd & _
                          " AND 業態CD = " & apIntGyotaiCd & _
                          " AND (年度 = '" & apIntTaisyoNendo & "'" & _
                          " OR 年度 = '" & apIntTaisyoNendo-1 & "')"
    Case "2" 
      xSql = xSql & " FROM M_月別売上比率_店舗単位" & _
                          " WHERE 企業CD = " & apLngKigyoCd & _
                          " AND 店舗CD = " & aplngTenpoCd & _
                          " AND (年度 = '" & apIntTaisyoNendo & "'" & _
                          " OR 年度 = '" & apIntTaisyoNendo-1 & "')"
  End Select
  
  'データ取得
  afGetM_Data = cfMkArraySearchData(xSql,apIntDataCnt,apArrDataTbl,False)
  
  '--*---*---WK領域へデータ格納--*---*---
  Select Case afGetM_Data
  Case SQL_SUCCESS
    For xIntIdx = 0 To apIntDataCnt - 1 Step 1
      '前年データの場合
      If Clng(apArrDataTbl(0,xIntIdx)) = apIntTaisyoNendo-1 Then
        If apStrRdoJyoken = "1" Then  
          For xIntIdy = 0 To 11 Step 1    '金額
            '前年売上
            apArrMeisaiTbl(1,xIntIdy) = formatnumber(Ccur(apArrDataTbl(1+2*xIntIdy,xIntIdx)),0,-1,0,-1)
            '前年売上構成比
            apArrMeisaiTbl(2,xIntIdy) = apArrDataTbl(2+2*xIntIdy,xIntIdx)
            '前年売上合計
            apArrMeisaiTbl(1,12) = Ccur(apArrMeisaiTbl(1,12)) + formatnumber(Ccur(apArrDataTbl(1+2*xIntIdy,xIntIdx)),0,-1,0,-1)
          Next
        Else
          For xIntIdy = 0 To 11 Step 1    '客数
            '前年売上
            apArrMeisaiTbl(1,xIntIdy) = apArrDataTbl(1+2*xIntIdy,xIntIdx)
            '前年売上構成比
            apArrMeisaiTbl(2,xIntIdy) = apArrDataTbl(2+2*xIntIdy,xIntIdx)
            '前年売上合計
            apArrMeisaiTbl(1,12) = Ccur(apArrMeisaiTbl(1,12)) + Ccur(apArrDataTbl(1+2*xIntIdy,xIntIdx))
          Next
        End If
      '当年データの場合
      Else
        If apStrRdoJyoken = "1" Then  
          For xIntIdy = 0 To 11 Step 1    '金額
            '当年売上
            apArrMeisaiTbl(3,xIntIdy) = formatnumber(Ccur(apArrDataTbl(1+2*xIntIdy,xIntIdx)),0,-1,0,-1)
            '当年売上構成比
            apArrMeisaiTbl(4,xIntIdy) = apArrDataTbl(2+2*xIntIdy,xIntIdx)
            '当年売上合計
            apArrMeisaiTbl(3,12) = Ccur(apArrMeisaiTbl(3,12)) + formatnumber(Ccur(apArrDataTbl(1+2*xIntIdy,xIntIdx)),0,-1,0,-1)
          Next
        Else
          For xIntIdy = 0 To 11 Step 1    '客数
            '当年売上
            apArrMeisaiTbl(3,xIntIdy) = Ccur(apArrDataTbl(1+2*xIntIdy,xIntIdx))
            '当年売上構成比
            apArrMeisaiTbl(4,xIntIdy) = apArrDataTbl(2+2*xIntIdy,xIntIdx)
            '当年売上合計
            apArrMeisaiTbl(3,12) = Ccur(apArrMeisaiTbl(3,12)) + Ccur(apArrDataTbl(1+2*xIntIdy,xIntIdx))
          Next
        End If
      End If
    Next
  Case SQL_NG
    apIntDefault_ErrCd = SQL_NG
    apStrDetail = "afGetM_Data(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
    Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
  End Select


	'使用ユーザ判断チェック（2011/09/03 add by doi）
	If Not cfCheckUseFunction_t("TAF240", False) Then		'月別予算入力
		apstrTukibetuLinkFlg = "1"
	Else
		apstrTukibetuLinkFlg = "2"
	End if
	If Not cfCheckUseFunction_t("TAF244", False) Then		'月別予算入力(値引)
		apstrTukibetuLinkFlg = "1"
	Else
		apstrTukibetuLinkFlg = "3"
	End if

End Function

Function afExistM_TsukibetsuUriageHiritsuTenpoTanni()
'************************************************************************
'*  関数名　　: afExistM_TsukibetsuUriageHiritsuTenpoTanni() 
'*  機能概要　: [M_月別売上比率_店舗単位]のレコード存在チェック
'*  引数　　　: 無し
'*  戻り値    : True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xSql                'SQL文
  
  '--*---*---ファイル検索--*---*---
  'SQL文作成
  xSql = "SELECT 1 FROM M_月別売上比率_店舗単位" & _
                      " WHERE 企業CD = " & apLngKigyoCd & _
                      " AND 店舗CD = " & aplngTenpoCd & _
                      " AND (年度 = '" & Cint(apStrSelNendo) & "'" & _
                      " OR 年度 = '" & Cint(apStrSelNendo)-1 & "')"

  'データ取得
  afExistM_TsukibetsuUriageHiritsuTenpoTanni = cfGetSearchData(xSql,apIntDataCnt,False)

  Select Case afExistM_TsukibetsuUriageHiritsuTenpoTanni
  Case SQL_SUCCESS
    apStrRdoTanni = "2"
    afExistM_TsukibetsuUriageHiritsuTenpoTanni = True
  Case SQL_NG
    apIntDefault_ErrCd = SQL_NG
    apStrDetail = "afExistM_TsukibetsuUriageHiritsuTenpoTanni(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
    Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
    afExistM_TsukibetsuUriageHiritsuTenpoTanni = False
  Case SQL_DATA_NONE
    apStrRdoTanni = "1"
    afExistM_TsukibetsuUriageHiritsuTenpoTanni = True
  End Select

End Function

Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML()
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.6 新規作成 by 橋本
'*            : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  'JavaScript文作成
  Call asCreateMeisaiJavascript

  If apStrRdoTanni = "2" Then
    apStrSelTenpoName = apstrTenpoName
  End If

  Dim xIntIdx       '添字
%>
<div style="width:700px">
  <div class="divKensakuJyoken">
    <table>
      <tr>
        <td class="cell_left" width="220px">
           対象年度　： <%= apStrSelNendo %>年度
        </td>
        <% if apStrRdoTanni = "1" then %>
            <td class="cell_left" id="idGyotaiName" width="260px">
                業態名　： <%= apStrSelGyotaiName %>
            </td>
        <% else %>
            <td class="cell_left" id="idTenpoName" width="260px">
                店舗名　： <%= apStrSelTenpoName %>
            </td>
		<% end if %>
        <td class="cell_left" width="220px">
           検索条件　： <%= apStrRdoJyokenName %>
        </td>
      </tr>
    </table>
  </div>
  <br>
  <table width="700px">
    <tr>
      <td class="cell_left">
        <% if apstrTukibetuLinkFlg = "1" then %>
        <% else %>
        <a href="javascript:asjLinkClick(<%=apstrTukibetuLinkFlg%>)"><%= P_CON_LINK %></a>
		<% end if %>
      </td>
      <td class="cell_right">
        <img src="<% = G_CON_IMG_BTN_ZENNENCOPY %>" id="imgCopy" name="btnCopy" alt="前年情報を複写" class="img_button" onclick="afjCopy_LastData();">
      </td>
    </tr>
  </table>
  <form id="frmMeisai" name="frmMeisai" action="default.asp" method="post">
    <table id="tblMain" class="tbl_radius tbl_shadow tbl_border" width="700px">
      <colgroup>
        <col width="100px">
        <col width="170px">
        <col width="130px">
        <col width="170px">
        <col width="130px">
      </colgroup>
      <tr>
        <td class="cell_header cell_center">
          月
        </td>
        <% If apStrRdoJyoken = "1" Then %>
        <td class="cell_header cell_center">
          前年平均売上金額
        </td>
        <td class="cell_header cell_center">
          構成比
        </td>
        <td class="cell_header cell_center">
          当年平均売上金額
        </td>
        <td class="cell_header cell_center">
          構成比
        </td>
        <% Else %>
        <td class="cell_header cell_center">
          前年平均客数
        </td>
        <td class="cell_header cell_center">
          構成比
        </td>
        <td class="cell_header cell_center">
          当年平均客数
        </td>
        <td class="cell_header cell_center">
          構成比
        </td>
        <% End If %>
      </tr>
      <tr>
        <td class="cell_header cell_center">合計</td>       
        <td class="cell_field cell_right">
          <label id="idSumUriage_Last">
          <%= formatnumber(apArrMeisaiTbl(1,12),0,-1,0,-1) %>
          </label>
        </td>
        <td class="cell_field cell_right" id="idSumKoseihi_Last"><%= Request("idSumKoseihi_Last") %></td>
        <td class="cell_field cell_right">
          <label id="idSumUriage_This">
          <%= formatnumber(apArrMeisaiTbl(3,12),0,-1,0,-1) %>
          </label>
        </td>
        <td class="cell_field cell_right" id="idSumKoseihi_This"><%= Request("idSumKoseihi_This") %></td>
      </tr>
      <% For xIntIdx = 0 To 11 Step 1 %>
      <tr>
        <td class="cell_field cell_center">
        <%= formatnumber(Right(apArrMeisaiTbl(0,xIntIdx),2),0,-1,0,-1) %>月
        </td>
        <td class="cell_field cell_right">
          <label id="idUriage_Last" name="idUriage_Last">
          <%= formatnumber(apArrMeisaiTbl(1,xIntIdx),0,-1,0,-1) %>
          </label>
          <input type="hidden" name="hidUriage_Last" value="<%= formatnumber(apArrMeisaiTbl(1,xIntIdx),0,-1,0,-1) %>">
        </td>
        <td class="cell_field cell_right">
          <label id="idKoseihi_Last" name="idKoseihi_Last">
          <%= formatnumber(apArrMeisaiTbl(2,xIntIdx),2,-1,0,0) %>%
          </label>
          <input type="hidden" id="hidKoseihi_Last" name="hidKoseihi_Last" value="<%= formatnumber(apArrMeisaiTbl(2,xIntIdx),2,-1,0,0) %>">
        </td>
        <td class="cell_field cell_center">
          <input type="text" class="txt_100per txt_right" id="txtUriage_This<%= xIntIdx %>" name="txtUriage_This" maxlength=11 value="<%=formatnumber(apArrMeisaiTbl(3,xIntIdx),0,-1,0,-1)%>" onBlur="afjUriage_ThisProc(<%=xIntIdx%>);" onfocus="this.focus();">
        </td>
        <td class="cell_field cell_right">
          <label id="idKoseihi_This" name="idKoseihi_This">
          <%= formatnumber(apArrMeisaiTbl(4,xIntIdx),2,-1,0,0) %>%
          </label>
          <input type="hidden" id="hidKoseihi_This" name="hidKoseihi_This" value="<%=formatnumber(apArrMeisaiTbl(4,xIntIdx),2,-1,0,0)%>">
        </td>
      <% Next %>
      </tr>
      <input type="hidden" name="selNendo" value="<%= Request("selNendo") %>">
      <input type="hidden" name="rdoJyoken" value="<%= apStrRdoJyoken %>">
      <input type="hidden" name="hidKessanM" value="<%= apStrKessanM %>">
      <input type="hidden" name="hidKessanD" value="<%= apStrKessanD %>">
      <input type="hidden" name="hidNendoFlg" value="<%= apIntNendoFlg %>">
      <input type="hidden" name="hidGetudoFlg" value="<%= apIntGetudoFlg %>">
      <input type="hidden" name="hidSelGyotaiCd" value="<%= apStrSelGyotai %>">
      <input type="hidden" name="hidSelGyotaiName" value="<%= apStrSelGyotaiName %>">        
      <input type="hidden" id="hidSelTenpoIdx" name="hidSelTenpoIdx" value="<%= apStrSelTenpo %>">
      <input type="hidden" id="selTenpoList"     name="selTenpoList" value="<%= Request("selTenpoList") %>">
      <input type="hidden" name="hidSearchDispFlg" value="1">
      <input type="hidden" name="hidPhase" value="<%= P_CON_UPDATE %>">
      <input type="hidden" name="hidInputChk" value="0">
      <% 'リセット用hidden項目 %>
      <input type="hidden" name="hidResetGyotaiCd" value="<%= apIntResetGyotaiCd %>">
      <input type="hidden" name="hidResetRdoJyoken"   value="<%= apStrResetRdoJyoken %>">
      <input type="hidden" name="hidResetNendo"     value="<%= apStrResetSelNendo %>">
      <% 'ドリルダウン用hidden項目 %>
      <input type="hidden" id="hidDispCount"   name="hidDispCount"   value="<%= apStrDispCount %>">
      <input type="hidden" id="hidCookieCount" name="hidCookieCount" value="<%= apStrCookieCount %>">
      <input type="hidden" id="hidBackflg"     name="hidBackflg">
      <input type="hidden" id="hidKensakuOn"   name="hidKensakuOn"   value="1">
      <input type="hidden" id="hidBackUrl"     name="hidBackUrl"     value="<%= apStrBackURL %>">
      <input type="hidden" id="hidSeniMot"     name="hidSeniMot"     value="<%= apStrSeniMotoURL %>">
      <% 'セッションチェック用hidden項目%>
      <% Call csSessionCheck_hiddenHtml() %>
      </table>
    </form>
  </div>
</div>
<%
End Sub

Function afDataTouroku()
'************************************************************************
'*  関数名　　: afDataTouroku() 
'*  機能概要　: 明細データの登録/更新
'*  引数　　　: 無し
'*  戻り値　　: 成功:true,失敗:false
'*  備考　　　:
'*  更新履歴　: Rev 11.6.6 新規作成 by 橋本
'*            : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xIntCnt       'データ件数
  Dim xCurUriage    '当月売上格納領域
  Dim xIntIdx       '添字
  Dim xSql       'SQL文
  Dim xStrJoken       '取得項目（金額or客数）         
  Dim xStrNOTJoken  '取得項目ではない項目（金額or客数）           
  Dim xCurKoseihi   '当月売上構成比
  
  afDataTouroku = False
  
  '--*---*---データ取得---*---*---
  xCurUriage = split(Request("txtUriage_This")," ")       '売上
  xCurKoseihi = split(Request("hidKoseihi_This"),",") '構成比
  
  '業態コード
  apIntGyotaiCd = Right(Request("hidSelGyotaiCd"),4)
  '対象年度
  apIntTaisyoNendo = Cint(Request("selNendo"))
  
  If Request("rdoJyoken") = "1" Then
    xStrJoken = P_CON_KINGAKU
    xStrNOTJoken = P_CON_KYAKUSU
  Else
    xStrJoken = P_CON_KYAKUSU
    xStrNOTJoken = P_CON_KINGAKU
  End If
  
  'DB接続
  If cfConnectDatabase = False Then
    apIntDefault_ErrCd = SQL_NG
    Exit Function
  End If
  
  'エラー時も次のステップへ進む
  On Error Resume Next
  
  'トランザクション
  objConn.BeginTrans
  
  '---------------------------------------------M_月別売上比率またはM_月別売上比率_店舗単位への登録更新処理
  '--*---*---データ検索---*---*---
  'SQL文作成
  Select Case apStrRdoTanni
    Case "1" 
      xSql = "SELECT 企業CD FROM M_月別売上比率 "
      xSql = xSql & "WHERE 企業CD = " & apLngKigyoCd
      xSql = xSql & " AND 業態CD = " & apIntGyotaiCd
      xSql = xSql & " AND 年度 = " & apIntTaisyoNendo
  Case "2" 
      xSql = "SELECT 企業CD FROM M_月別売上比率_店舗単位 "
      xSql = xSql & "WHERE 企業CD = " & apLngKigyoCd
      xSql = xSql & " AND 店舗CD = " & aplngTenpoCd
      xSql = xSql & " AND 年度 = " & apIntTaisyoNendo
  End Select

  objRS.Open xSql,objConn
  
  If err<>0 Then
    'ロールバック
    objConn.RollbackTrans   
    apIntDefault_ErrCd = SQL_NG
    apstrDetail = "afDataTouroku(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
    Call csOutputLogTxt(ERR.NUMBER, apstrDetail, "Error", P_CON_LOG_NAME)
    Exit Function
  End If
  
  If objRS.eof Then
    '--*---*---登録処理---*---*---
    If apStrRdoTanni = "1" Then
      xSql = "INSERT INTO M_月別売上比率 ("
    Else
      xSql = "INSERT INTO M_月別売上比率_店舗単位 ("
    End If
    xSql = xSql & "企業CD"
    If apStrRdoTanni = "1" Then
      xSql = xSql & ",業態CD"
    Else
      xSql = xSql & ",店舗CD"
    End If
    xSql = xSql & ",年度"
    For xIntIdx = 1 To 12 Step 1 
      xSql = xSql & ",月" & xStrJoken & Cstr(xIntIdx) & ",月" & xStrJoken & "比率" & Cstr(xIntIdx)
      xSql = xSql & ",月" & xStrNOTJoken & Cstr(xIntIdx) & ",月" & xStrNOTJoken & "比率" & Cstr(xIntIdx)
    Next
    xSql = xSql & ",ﾕｰｻﾞID,更新日付"
    xSql = xSql & ") VALUES ("
    xSql = xSql & Session("wk_ComCD") & ","
    If apStrRdoTanni = "1" Then
      xSql = xSql & apIntGyotaiCd & ","
    Else
      xSql = xSql & aplngTenpoCd & ","
    End If
    xSql = xSql & apIntTaisyoNendo
    For xIntIdx = 0 To 11 Step 1
      xSql = xSql & "," & Ccur(trim(xCurUriage(xIntIdx)))
      xSql = xSql & "," & Ccur(trim(xCurKoseihi(xIntIdx))) 
      xSql = xSql & ",0,0"
    Next
    xSql = xSql & ",'" & Session("LogonID") & "'"
    xSql = xSql & ",'" & cfSetDateTime() & "')"
    
    objConn.EXECUTE xSql,xIntCnt
    
    If err<>0 Then
      'ロールバック
      objConn.RollbackTrans   
      apIntDefault_ErrCd = 99
      apstrDetail = "afDataTouroku(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
      Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,False)
      Call csOutputLogTxt(ERR.NUMBER, apstrDetail, "Error", P_CON_LOG_NAME)
      Exit Function
    Else
      Call csInsLog(1,xSql,xIntCnt,ERR.NUMBER,ERR.DESCRIPTION,False)
    End If
  Else
    '--*---*---更新処理---*---*---
    If apStrRdoTanni = "1" Then
      xSql = "UPDATE M_月別売上比率 SET "
    Else
      xSql = "UPDATE M_月別売上比率_店舗単位 SET "
    End If
    If Request("rdoJyoken") = "1" Then
      For xIntIdx = 1 To 12 Step 1    '金額 
        xSql = xSql & "月金額" & Cstr(xIntIdx) & "=" & Ccur(trim(xCurUriage(xIntIdx-1)))
        xSql = xSql & ",月金額比率" & Cstr(xIntIdx) & "=" & Ccur(trim(xCurKoseihi(xIntIdx-1))) & ","
      Next
    Else
      For xIntIdx = 1 To 12 Step 1    '客数 
        xSql = xSql & "月客数" & Cstr(xIntIdx) & "=" & Ccur(trim(xCurUriage(xIntIdx-1))) 
        xSql = xSql & ",月客数比率" & Cstr(xIntIdx) & "=" & Ccur(trim(xCurKoseihi(xIntIdx-1))) & ","
      Next
    End If
    xSql = xSql & "ﾕｰｻﾞID = '" & Session("LogonID") & "',"
    xSql = xSql & "更新日付 = '" & cfSetDateTime() & "' "
    xSql = xSql & "WHERE 企業CD = " & apLngKigyoCd
    If apStrRdoTanni = "1" Then
      xSql = xSql & " AND 業態CD = " & apIntGyotaiCd
    Else
      xSql = xSql & " AND 店舗CD = " & aplngTenpoCd
    End If
    xSql = xSql & " AND 年度 = " & apIntTaisyoNendo 
    
    objConn.EXECUTE xSql,xIntCnt
    
    If err<>0 Then
      'ロールバック
      objConn.RollbackTrans   
      apIntDefault_ErrCd = SQL_NG
      apstrDetail = "afDataTouroku(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
      Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,False)
      Call csOutputLogTxt(ERR.NUMBER, apstrDetail, "Error", P_CON_LOG_NAME)
      Exit Function
    Else
      Call csInsLog(1,xSql,xIntCnt,ERR.NUMBER,ERR.DESCRIPTION,False)
    End If
  End If
    
  'クローズ
  objRS.close
  
  'コミット
  objConn.CommitTrans 

  afDataTouroku = True

End Function
%>