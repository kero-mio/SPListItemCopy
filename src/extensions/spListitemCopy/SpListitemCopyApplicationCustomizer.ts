import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';
import { Dialog } from '@microsoft/sp-dialog';
import { SPFx, spfi, SPFI } from '@pnp/sp';

// PnPjs サブモジュールを型定義ごとロード
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

export interface ISpListitemCopyApplicationCustomizerProperties {
  message: string;
}

export default class SpListitemCopyApplicationCustomizer
  extends BaseApplicationCustomizer<ISpListitemCopyApplicationCustomizerProperties> {

  private _sp: SPFI | undefined;
  private _context: any;

  public async onInit(): Promise<void> {
    console.log('✅ ApplicationCustomizer initialized');
    this._context = this.context; // ← contextを安全にキャッシュ
    this._sp = spfi().using(SPFx(this._context));
    this._observeCommandBar();
    return Promise.resolve();
  }

  private _observeCommandBar(): void {
    const tryInsertButton = (): void => {
      const commandBar =
        document.querySelector("div[role='menubar']") ||
        document.querySelector("div[data-automationid='CommandBar']") ||
        document.querySelector("div[class*='CommandBar']");

      if (commandBar && !document.querySelector('#itemCopyBtn')) {
        const button = document.createElement('button');
        button.id = 'itemCopyBtn';
        button.textContent = 'アイテムをコピー';
        button.className = 'ms-Button ms-Button--primary';
        button.style.marginLeft = '8px';
        button.onclick = () => this._copySelectedItem();
        commandBar.appendChild(button);
        console.log('✅ アイテムをコピー ボタンを追加しました');
      }
    };

    // MutationObserver + タイマーの併用（Teams対策）
    const observer = new MutationObserver(tryInsertButton);
    observer.observe(document.body, { childList: true, subtree: true });

    // Teams埋め込みでは observer のみでは遅すぎる場合がある
    setTimeout(tryInsertButton, 2000);
    setTimeout(tryInsertButton, 5000);
  }

  private _copySelectedItem = async (): Promise<void> => {
    try {
      if (!this._context || !this._sp) {
        await Dialog.alert('SPFxコンテキストが初期化されていません。');
        return;
      }

      // ✅ 選択行からID抽出
      const row = document.querySelector('div[data-automationid^="row-"][aria-selected="true"]') as HTMLElement | null;
      if (!row) {
        await Dialog.alert('選択されたアイテムがありません。');
        return;
      }

      const match = row.getAttribute('data-automationid')?.match(/row-(\d+)/i);
      const itemId = match ? parseInt(match[1], 10) : undefined;
      if (!itemId) {
        await Dialog.alert('アイテムIDを取得できませんでした。');
        return;
      }

      // ✅ Teamsサイトでも取得できる安全なリスト情報
      const listCtx = this._context.pageContext?.list;
      const listTitle = listCtx?.title ?? listCtx?.id;
      if (!listTitle) {
        await Dialog.alert('リスト情報を取得できませんでした。');
        return;
      }

      // ✅ PnPjsでリストとアイテム取得
      const list = this._sp.web.lists.getByTitle(listTitle as string);
      const sourceItem: Record<string, any> = await list.items.getById(itemId)();

      if (!sourceItem) {
        await Dialog.alert('コピー元アイテムが見つかりません。');
        return;
      }

      // ✅ 除外フィールド定義
      const exclude = new Set([
        'ID', 'GUID', 'Created', 'Modified', 'AuthorId', 'EditorId',
        'File', 'FileSystemObjectType', 'Attachments', 'AttachmentFiles',
        'FieldValuesAsText', 'FieldValuesForEdit', 'odata.editLink', 'odata.type'
      ]);

      // ✅ 新アイテム用オブジェクト生成
      const newItem: Record<string, any> = {};
      for (const [key, value] of Object.entries(sourceItem)) {
        if (!exclude.has(key) && !key.startsWith('_') && !key.startsWith('odata.')) {
          newItem[key] = value;
        }
      }

      // SharePointが書き込みを拒否するフィールドを除外
      delete newItem.Id;
      delete newItem.ID;
      delete newItem.AuthorId;
      delete newItem.EditorId;
      delete newItem.Created;
      delete newItem.Modified;
      delete newItem.Attachments;

      // ✅ コピー実行
      const added = await list.items.add(newItem);
      await Dialog.alert(`アイテムをコピーしました。\n新しいID: ${added.data.ID}`);

    } catch (error: any) {
      console.error('copySelectedItem error:', error);
      await Dialog.alert(`コピー中にエラーが発生しました。\n${error?.message ?? error}`);
    }
  };
}

// PlatcConsulting Inc. ---------------------------------------------------------------
// Licensed under the MIT License.