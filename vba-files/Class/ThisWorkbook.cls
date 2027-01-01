VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

'============================================================
' Workbookイベント（ブック全体で発生するイベント）
'============================================================

'============================================================
' 【ブックを開いた時の初期設定】 Workbook_Open
'============================================================
' 機能:
'   Excelファイルを開いた時に自動で実行され、必要な初期設定を行います
'
' 処理内容:
'   1. 未完了作業を探して記録
'   2. シート移動の追跡用変数を初期化
'============================================================
Private Sub Workbook_Open()
    '未完了作業を探して記録
    Call UpdateLockInfo
    
    'シート移動追跡用の変数を初期化
    g_LastActiveSheet = ""
    g_LastIchiranCell = ""
    g_LastSheetCell = ""
    g_MessageAlreadyShown = False
    g_MessageBranching = False
End Sub

'============================================================
' 【シート非アクティブ時の記録】 Workbook_SheetDeactivate
'============================================================
' 機能:
'   シートが非アクティブになる直前に、そのシート名と選択中のセルを記録する
'
' トリガー:
'   あるシートから別のシートへ移動する直前（元のシートが非アクティブになる時）
'
' 引数:
'   Sh - 非アクティブになるシートオブジェクト
'
' 処理の流れ:
'   1. 非アクティブになるシート名をg_LastActiveSheetに保存
'   2. シート名が一覧シート以外の場合:
'      - 現在選択中のセルアドレスをg_LastSheetCellに保存
'   (一覧シートの場合はWorksheet_SelectionChangeで既に記録済み)
'
' 保存される情報:
'   g_LastActiveSheet - 非アクティブになるシート名
'   g_LastSheetCell   - そのシートで選択中だったセルアドレス
'
' 用途:
'   - シート移動がブロックされた際に、元のシート・セルに戻るため
'   - 移動元のシートを特定して移動制限ルールを適用するため
'
' 注意:
'   - 一覧シートのセル位置はWorksheet_SelectionChangeで記録される
'   - エラーが発生しても処理を続行（On Error Resume Next）
'============================================================
Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    On Error Resume Next
    
    '非アクティブになるシート名をグローバル変数に保存
    g_LastActiveSheet = Sh.Name
    
    '一覧シート以外の場合は選択セルを記録
    '（一覧シートはWorksheet_SelectionChangeで記録済み）
    If Sh.Name <> "一覧" Then
        g_LastSheetCell = Selection.Address  '現在選択中のセルアドレスを保存
    End If
End Sub

'============================================================
' 【シート移動時のチェック】 Workbook_SheetActivate
'============================================================
' 機能:
'   シートを開いた時に移動制限ルールをチェックし、
'   必要に応じて移動をブロックします
'
' 主な制限:
'   1. 未完了作業がある場合、作業対象シート以外への移動を制限
'   2. 担当者未入力シートへの移動を制限または誘導
'   3. 他の担当者のシートへの移動を制限
'============================================================
Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    Dim currentSheet As String
    
    On Error GoTo ErrorHandler
    
    '現在アクティブになったシート名を取得
    currentSheet = Sh.Name
    
    '一覧シートに移動した場合は未完了作業情報を更新
    If currentSheet = "一覧" Then
        Call UpdateLockInfo
        Exit Sub  '一覧シートへの移動は制限なし
    End If
    
    'ユーザー名を取得（未取得の場合のみ）
    If g_UserName = "" Then
        g_UserName = GetUserNameFromRegistry()
    End If
    
    '各種移動制限チェックを実行（ブロックされた場合はFalseが返る）
    If Not CheckAndBlockNavigation(currentSheet) Then
        'メッセージ分岐用グローバル変数を初期化
        g_MessageAlreadyShown = False
        g_MessageBranching = False
        Exit Sub  '移動がブロックされたので終了
    End If
    
    'メッセージ分岐用グローバル変数を初期化
    g_MessageAlreadyShown = False
    g_MessageBranching = False
    Exit Sub
    
ErrorHandler:
    'エラー発生時もメッセージ分岐用グローバル変数を初期化
    g_MessageAlreadyShown = False
    g_MessageBranching = False
    'エラー発生時はイベントを再有効化して終了
    Application.EnableEvents = True
End Sub

'============================================================
' 【移動制限チェックの統合処理】 CheckAndBlockNavigation
'============================================================
' 機能:
'   各種の移動制限ルールを優先順位に従ってチェックし、必要に応じてブロック
'
' 引数:
'   currentSheet - 移動先のシート名
'
' 戻り値:
'   True  - 移動を許可
'   False - 移動をブロック済み（元のシート・セルに戻している）
'
' チェック優先順位:
'   1. 未完了作業がある場合の担当者未入力シートへの移動ブロック
'   2. 未完了作業がない場合の担当者未入力シート誘導
'   3. 一覧シートから他の担当者のシートへの移動ブロック
'   4. 自分のシートから他の担当者のシートへの移動ブロック
'   5. 未完了作業がある場合の作業対象シート以外への移動ブロック
'
' 用途:
'   Workbook_SheetActivateイベントから呼び出され、シート間移動の制御を一元管理
'============================================================
Private Function CheckAndBlockNavigation(ByVal currentSheet As String) As Boolean
    '優先処理: 未完了作業がある場合、担当者未入力シートへの移動をブロック
    If Not HandleUninputSheetNavigation(currentSheet) Then
        CheckAndBlockNavigation = False  'ブロックしたのでFalseを返す
        Exit Function
    End If
    
    '未完了作業がない場合の担当者未入力シート誘導
    If Not HandleUninputSheetGuidance(currentSheet) Then
        CheckAndBlockNavigation = False
        Exit Function
    End If
    
    '一覧シートから他の担当者のシートへの移動をブロック
    If Not HandleNavigationFromIchiran(currentSheet) Then
        CheckAndBlockNavigation = False
        Exit Function
    End If
    
    '自分のシートから他の担当者のシートへの移動をブロック
    If Not HandleNavigationBetweenPersonalSheets(currentSheet) Then
        CheckAndBlockNavigation = False
        Exit Function
    End If
    
    '既存機能: 未完了作業がある場合の制限
    If Not HandleLockRowRestriction(currentSheet) Then
        CheckAndBlockNavigation = False
        Exit Function
    End If
    
    '全てのチェックをパスしたので移動を許可
    CheckAndBlockNavigation = True
End Function

'============================================================
' 【担当者未入力シートへの移動処理（未完了作業あり）】 HandleUninputSheetNavigation
'============================================================
' 機能:
'   未完了作業がある場合に担当者未入力シートへの移動をブロックし、
'   終了日入力を促すメッセージを表示して一覧シートの終了日欄へ戻す
'
' 引数:
'   currentSheet - 移動先のシート名
'
' 戻り値:
'   True  - 移動を許可（未完了作業なし、または作業対象シートへの移動）
'   False - 移動をブロック済み
'
' ブロック条件:
'   - 未完了作業あり（g_LockRow > 0）
'   - 移動先が作業対象シート以外
'   - 移動先のD1セルに「担当者名が未入力です」が含まれる
'
' 動作:
'   条件を満たす場合、警告メッセージ表示後、一覧シートのE列（終了日）へ戻す
'============================================================
Private Function HandleUninputSheetNavigation(ByVal currentSheet As String) As Boolean
    Dim targetD1 As String
    
    'デフォルトはTrue（移動許可）
    HandleUninputSheetNavigation = True

    If g_MessageAlreadyShown = False Then
        g_MessageBranching = True 'メッセージ分岐用グローバル変数を設定
    End If
    
    '未完了作業がない、または作業対象シートへの移動の場合はスキップ
    If g_LockRow = 0 Or currentSheet = g_LockRowBValue Then
        Exit Function  '制限なしで終了
    End If
    
    '移動先シートのD1セル値を取得
    targetD1 = GetCleanedD1Value(currentSheet)
    
    '担当者未入力シートの場合
    If IsTantoushaUninput(targetD1) Then
         'ユーザーに終了日入力を促すメッセージを表示
        If g_MessageBranching Then
            MsgBox "「一覧」シートの作業の終了日を入力してください。" & vbCrLf & _
                   "対象行: " & g_LockRow & " (担当者: " & g_UserName & ")" & vbCrLf & vbCrLf & _
                   "この作業の終了日を入力するまで、" & vbCrLf & _
                   "他の担当者のシートには移動できません。", _
                   vbExclamation, "「一覧」シート終了日時記入漏れ防止"
        End If

        '一覧シートの作業行のE列（終了日）に戻す
        Call NavigateToLockRowEndDate
        HandleUninputSheetNavigation = False  'ブロックしたFalseを返す
    End If
End Function

'============================================================
' 【担当者未入力シートへの移動処理（未完了作業なし）】 HandleUninputSheetGuidance
'============================================================
' 機能:
'   未完了作業がない場合に担当者未入力シートへ移動したら担当者入力を促し、
'   一覧シートの該当行のC列（担当者列）へカーソルを移動
'
' 引数:
'   currentSheet - 移動先のシート名
'
' 戻り値:
'   True  - 移動を許可（担当者未入力シートではない）
'   False - 担当者入力を促して一覧シートのC列へ戻した
'
' 動作条件:
'   - 未完了作業なし（g_LockRow = 0）
'   - 移動先のD1セルに「担当者名が未入力です」が含まれる
'
' 動作:
'   条件を満たす場合、担当者入力を促すメッセージ表示後、
'   一覧シートで該当シート名の行を探してC列へ移動
'============================================================
Private Function HandleUninputSheetGuidance(ByVal currentSheet As String) As Boolean
    Dim targetD1 As String
    Dim foundRow As Long
    
    'デフォルトはTrue（移動許可）
    HandleUninputSheetGuidance = True
    
    '未完了作業がある場合はスキップ（別のハンドラーで処理）
    If g_LockRow > 0 Then Exit Function
    
    '移動先シートのD1セル値を取得
    targetD1 = GetCleanedD1Value(currentSheet)
    
    '担当者未入力シートの場合
    If IsTantoushaUninput(targetD1) Then
        'ユーザーに担当者入力を促すメッセージを表示
        MsgBox "一覧シートの担当者列に名前を入力して下さい。", _
               vbExclamation, "担当者未入力"
        
        '一覧シートで該当するシート名（B列）を探してC列（担当者）に移動
        foundRow = FindSheetRowInIchiran(currentSheet)
        If foundRow > 0 Then
            '見つかった行のC列に移動
            Call NavigateToIchiranCell(foundRow, "C")
        Else
            '見つからなかった場合はデータ開始行のC列に移動
            Call NavigateToIchiranCell(0, "C")
        End If
        
        HandleUninputSheetGuidance = False  'ブロックしたFalseを返す
    End If
End Function

'============================================================
' 【一覧シートからの移動処理】 HandleNavigationFromIchiran
'============================================================
' 機能:
'   一覧シートから他の担当者のシートへの移動をブロックし、
'   一覧シートの元のセルに戻す
'
' 引数:
'   currentSheet - 移動先のシート名
'
' 戻り値:
'   True  - 移動を許可
'   False - 移動をブロック済み
'
' ブロック条件:
'   - 直前のシートが一覧シート
'   - 移動先のD1セルに担当者情報あり
'   - 移動先の担当者が自分ではない
'
' 動作:
'   ブロック時は警告メッセージを表示し、一覧シートの元のセル（g_LastIchiranCell）へ戻す。
'   未完了作業がある場合は追加のメッセージも表示
'============================================================
Private Function HandleNavigationFromIchiran(ByVal currentSheet As String) As Boolean
    Dim targetD1 As String
    Dim otherTantousha As String

    If g_MessageAlreadyShown = False Then
        g_MessageBranching = True 'メッセージ分岐用グローバル変数を設定
    End If
    
    'デフォルトはTrue（移動許可）
    HandleNavigationFromIchiran = True
    
    '直前のシートが一覧シートでない場合はスキップ
    If g_LastActiveSheet <> "一覧" Then Exit Function
    
    '移動先シートのD1セル値を取得
    targetD1 = GetCleanedD1Value(currentSheet)
    
    '担当者情報がある場合
    If HasTantoushaInfo(targetD1) Then
        '自分の名前が含まれていない場合（他の担当者のシート）
        If Not ContainsUserName(targetD1, g_UserName) Then
            '他の担当者名を抽出
            otherTantousha = ExtractTantoushaName(targetD1)
            
            'ユーザーに警告メッセージを表示
            MsgBox "既に別の方が担当しています。" & vbCrLf & _
                   "担当者：" & otherTantousha, _
                   vbExclamation, "担当者確認"
            
            '未完了作業がある場合は追加のメッセージを表示
            If g_LockRow > 0 Then
                If g_MessageBranching Then
                MsgBox "「一覧」シートの作業の終了日を入力してください。" & vbCrLf & _
                       "対象行: " & g_LockRow & " (担当者: " & g_UserName & ")" & vbCrLf & vbCrLf & _
                       "この作業の終了日を入力するまで、" & vbCrLf & _
                       "他の担当者のシートには移動できません。", _
                       vbExclamation, "「一覧」シート終了日時記入漏れ防止"
                End If
            End If

            
            'もし未完了行が無い場合は、一覧シートの選択した元のセルに戻す
            If Not g_LockRow > 0 Then
                Call NavigateToSheetCell("一覧", g_LastIchiranCell)
            End If
            
            HandleNavigationFromIchiran = False  'ブロックしたFalseを返す
        End If
    End If
End Function

'============================================================
' 【個人シート間の移動処理】 HandleNavigationBetweenPersonalSheets
'============================================================
' 機能:
'   自分のシートから他の担当者のシートへの移動をブロックし、
'   前のシートの元のセルに戻す
'
' 引数:
'   currentSheet - 移動先のシート名
'
' 戻り値:
'   True  - 移動を許可
'   False - 移動をブロック済み
'
' ブロック条件:
'   - 直前のシートが自分の担当シート
'   - 移動先が担当者未入力シートまたは他の担当者のシート
'
' 動作:
'   担当者未入力シートへの移動時は担当者入力を促して一覧シートのC列へ移動。
'   他担当者シートへの移動時は警告メッセージ表示後、前のシートの元のセル（g_LastSheetCell）へ戻す
'============================================================
Private Function HandleNavigationBetweenPersonalSheets(ByVal currentSheet As String) As Boolean
    Dim previousD1 As String
    Dim targetD1 As String
    Dim otherTantousha As String
    Dim foundRow As Long
    
    'デフォルトはTrue（移動許可）
    HandleNavigationBetweenPersonalSheets = True
    
    '直前のシートが一覧シートまたは空の場合はスキップ
    If g_LastActiveSheet = "" Or g_LastActiveSheet = "一覧" Then Exit Function
    
    '前のシートのD1セル値を取得
    previousD1 = GetCleanedD1Value(g_LastActiveSheet)
    
    '前のシートが自分の担当シートの場合
    If ContainsUserName(previousD1, "担当者：" & g_UserName) Or _
       ContainsUserName(previousD1, "担当者:" & g_UserName) Then
        
        '移動先シートのD1セル値を取得
        targetD1 = GetCleanedD1Value(currentSheet)
        
        '移動先が担当者未入力シートの場合
        If IsTantoushaUninput(targetD1) Then
            'ユーザーに担当者入力を促すメッセージを表示
            MsgBox "一覧シートの担当者列に名前を入力して下さい。", _
                   vbExclamation, "担当者未入力"
            
            '一覧シートで該当するシート名を探してC列（担当者）に移動
            foundRow = FindSheetRowInIchiran(currentSheet)
            Call NavigateToIchiranCell(foundRow, "C")
            HandleNavigationBetweenPersonalSheets = False  'ブロックしたFalseを返す
            Exit Function
        End If
        
        '移動先が他の担当者のシートの場合
        If HasTantoushaInfo(targetD1) And Not ContainsUserName(targetD1, g_UserName) Then
            '他の担当者名を抽出
            otherTantousha = ExtractTantoushaName(targetD1)
            
            'ユーザーに警告メッセージを表示
            MsgBox "既に別の方が担当しています。" & vbCrLf & _
                   "担当者：" & otherTantousha, _
                   vbExclamation, "担当者確認"
            
            '未完了作業がある場合は追加のメッセージを表示
            If g_LockRow > 0 Then
                MsgBox "「一覧」シートの作業の終了日を入力してください。" & vbCrLf & _
                       "対象行: " & g_LockRow & " (担当者: " & g_UserName & ")" & vbCrLf & vbCrLf & _
                       "この作業の終了日を入力するまで、" & vbCrLf & _
                       "他の担当者のシートには移動できません。", _
                       vbExclamation, "「一覧」シート終了日時記入漏れ防止"
            End If
            
            '前のシートの元のセルに戻す
            Call NavigateToSheetCell(g_LastActiveSheet, g_LastSheetCell)
            HandleNavigationBetweenPersonalSheets = False  'ブロックしたFalseを返す
        End If
    End If
End Function

'============================================================
' 【未完了作業による移動制限処理】 HandleLockRowRestriction
'============================================================
' 機能:
'   未完了作業がある場合、作業対象シートまたは一覧シートから
'   他のシートへの移動を制限し、一覧シートの終了日欄へ戻す
'
' 引数:
'   currentSheet - 移動先のシート名
'
' 戻り値:
'   True  - 移動を許可
'   False - 移動をブロック済み
'
' ブロック条件（パターン1: 作業対象シートから移動）:
'   - 直前のシートが作業対象シート（g_LockRowBValue）
'   - 移動先が担当者未入力シートまたは他の担当者のシート
'
' ブロック条件（パターン2: 一覧シートから移動）:
'   - 直前のシートが一覧シート
'   - 移動先が担当者未入力シートまたは担当者情報があるシート
'
' 動作:
'   条件を満たす場合、警告メッセージ表示後、一覧シートのE列（終了日）へ戻す
'============================================================
Private Function HandleLockRowRestriction(ByVal currentSheet As String) As Boolean
    Dim shouldBlock As Boolean
    Dim targetD1 As String
    
    'デフォルトはTrue（移動許可）
    HandleLockRowRestriction = True
    
    '未完了作業がない場合はスキップ
    If g_LockRow = 0 Then Exit Function
    
    '作業対象シートに移動した場合は制限なし
    If currentSheet = g_LockRowBValue Then Exit Function
    
    '作業対象シートから移動してきた場合のみブロック
    If g_LastActiveSheet = g_LockRowBValue Then
        '移動先シートのD1セル値を取得
        targetD1 = GetCleanedD1Value(currentSheet)
        shouldBlock = False  'ブロックフラグの初期化
        
        '担当者名が未入力の場合はブロック
        If IsTantoushaUninput(targetD1) Then
            shouldBlock = True
        '担当者情報があり、自分の名前が含まれていない場合もブロック
        ElseIf HasTantoushaInfo(targetD1) And Not ContainsUserName(targetD1, g_UserName) Then
            shouldBlock = True
        End If
        
        'ブロックが必要な場合の処理
        If shouldBlock Then
            'ユーザーに終了日入力を促すメッセージを表示
            MsgBox "「一覧」シートの作業の終了日を入力してください。" & vbCrLf & _
                   "対象行: " & g_LockRow & " (担当者: " & g_UserName & ")" & vbCrLf & vbCrLf & _
                   "この作業の終了日を入力するまで、" & vbCrLf & _
                   "他の担当者のシートには移動できません。", _
                   vbExclamation, "「一覧」シート終了日時記入漏れ防止"
            
            '一覧シートの未完了作業行の終了日欄に戻す
            Call NavigateToLockRowEndDate
            HandleLockRowRestriction = False  'ブロックしたFalseを返す
        End If
    '一覧シートから移動してきた場合もチェック
    ElseIf g_LastActiveSheet = "一覧" Then
        '移動先シートのD1セル値を取得
        targetD1 = GetCleanedD1Value(currentSheet)
        shouldBlock = False  'ブロックフラグの初期化
        
        '担当者名が未入力の場合はブロック
        If IsTantoushaUninput(targetD1) Then
            shouldBlock = True
        '担当者情報がある場合（自分の名前が含まれていても含まれていなくてもブロック）
        ElseIf HasTantoushaInfo(targetD1) Then
            shouldBlock = True
        End If
        
        'ブロックが必要な場合は一覧シートの終了日欄に戻す
        If shouldBlock Then
            Call NavigateToLockRowEndDate
            HandleLockRowRestriction = False  'ブロックしたFalseを返す
        End If
    End If
End Function







