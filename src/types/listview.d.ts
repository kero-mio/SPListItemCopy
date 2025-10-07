// src/types/listview.d.ts
export {};

declare global {
  /** リストビューの選択行（ID だけ使う想定） */
  interface SelectedRow {
    ID?: number; // 旧APIや一部実装で大文字
    id?: number; // 実装によってはこちら
  }

  interface Window {
    /** モダンUIの一部で提供される選択取得ヘルパ（存在しない環境もある） */
    ListView?: {
      getSelectedRows?: () => ReadonlyArray<SelectedRow>;
    };
    /** 旧来の選択取得（存在しない環境もある） */
    SP?: {
      ListCommand?: {
        getSelectedItems?: () => ReadonlyArray<SelectedRow>;
      };
    };
  }
}
// src/extensions/itemCopy/ItemCopyCommandSet.ts
import { override } from "@microsoft/decorators";
import { Log } from "@microsoft/sp-core-library";

// © 2024 PlatcConsulting Inc. ---------------------------------------------------------------
// Licensed under the MIT License.
// Author: 実央 吉田 (https://www.platic.jp)
// ------------------------------------------------------------------------------------------
// 1. 1つのアイテムを選択するとコマンドが表示される
// 2. コマンドをクリックすると選択中のアイテムをコピーして新規作成する
// 3. コピー完了後に新しいアイテムIDを表示する
// ------------------------------------------------------------------------------------------