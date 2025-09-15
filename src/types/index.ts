// 現在の型定義ファイルはsrc/types.tsに移行されています
// このファイルはダミーのモジュールとして使用

// 何かをインポートすることで確実にモジュールとして認識させる
import { ReactNode } from 'react';

// 空のインターフェースをエクスポート
export interface ITypeIndexPlaceholder {}

// メインの型定義ファイルから型を再エクスポート
export * from '../types';
