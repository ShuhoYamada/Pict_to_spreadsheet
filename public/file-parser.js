// ファイル名解析クラス - 新仕様対応
class FileNameParser {
    constructor() {
        // 仕様: 番号_部品名_重量_単位_素材ID_加工ID_実施者ID_写真区分_特記事項.拡張子
        // 例: 001_ねじ_10.1_g_st01_pr01_N01_P_0.jpg
        // 番号は無視して処理、残りの8項目を使用
        // 特記事項は必須項目
        // P区分はデータ書き込み、M区分はハイパーリンク設定の対象
    }

    convertWeight(weight, unit) {
        switch (unit) {
            case 'g':
                return { weightInGrams: weight, weightInKilograms: weight / 1000 };
            case 'kg':
                return { weightInGrams: weight * 1000, weightInKilograms: weight };
            case 'oz':
                return {
                    weightInGrams: weight * 28.349523125,
                    weightInKilograms: weight * 0.028349523125
                };
            case 'ozt':
                return {
                    weightInGrams: weight * 31.1034768,
                    weightInKilograms: weight * 0.0311034768
                };
            default:
                throw new Error(`サポートされていない単位です: ${unit}`);
        }
    }

    // ファイル名を解析
    parseFileName(fileName) {
        try {
            // 拡張子を除去
            const nameWithoutExt = fileName.substring(0, fileName.lastIndexOf('.'));
            
            // アンダーバーで分割
            const parts = nameWithoutExt.split('_');
            
            // 必須項目: 番号、部品名、重量、単位、素材ID、加工ID、実施者ID、写真区分、特記事項（9項目）
            // 番号は無視するが、形式チェックのため9項目必要
            if (parts.length < 9) {
                return {
                    isValid: false,
                    error: `必要な項目が不足しています（9項目必要、現在${parts.length}項目）`,
                    fileName: fileName,
                    parts: parts,
                    requiredFormat: '番号_部品名_重量_単位_素材ID_加工ID_実施者ID_写真区分_特記事項.拡張子'
                };
            }

            // 各部分を解析（番号[0]は無視、[1]以降を使用）
            const number = parts[0];      // 番号（処理では無視）
            const partName = parts[1];    // 部品名
            const weight = parts[2];      // 重量
            const unit = parts[3];        // 単位
            const materialId = parts[4];  // 素材ID
            const processId = parts[5];   // 加工ID
            const implementerId = parts[6]; // 実施者ID
            const photoType = parts[7];   // 写真区分
            const notes = parts[8];       // 特記事項

            // 写真区分の妥当性チェック
            if (!photoType || (photoType.toLowerCase() !== 'p' && photoType.toLowerCase() !== 'm')) {
                return {
                    isValid: false,
                    error: '写真区分は「P」または「M」である必要があります',
                    fileName: fileName,
                    parts: parts,
                    photoType: photoType
                };
            }

            const normalizedUnit = unit.toLowerCase();
            const validUnits = ['g', 'kg', 'oz', 'ozt'];
            if (!validUnits.includes(normalizedUnit)) {
                return {
                    isValid: false,
                    error: `単位は「g」「kg」「oz」「ozt」のいずれかである必要があります（現在: ${unit}）`,
                    fileName: fileName,
                    parts: parts
                };
            }

            // 写真区分がMの場合の処理を変更：ハイパーリンク設定のため処理対象とする
            if (photoType.toLowerCase() === 'm') {
                const weightNum = parseFloat(weight) || 0;
                return {
                    isValid: true,
                    shouldSkip: false, // ハイパーリンク設定のため処理対象に含める
                    isPhotoTypeM: true, // M区分であることを示すフラグ
                    skipReason: 'M区分：ハイパーリンク設定対象',
                    fileName: fileName,
                    number: parseInt(number) || 0,  // 番号を数値として保存
                    numberString: number,           // 元の文字列も保持
                    partName: partName,
                    weight: weightNum,
                    weightString: weight,
                    unit: normalizedUnit,
                    materialId: materialId,
                    processId: processId,
                    implementerId: implementerId,
                    photoType: photoType.toLowerCase(),
                    notes: notes,
                    parts: parts,
                    parsedAt: new Date(),
                    ...this.convertWeight(weightNum, normalizedUnit),
                    // 特記事項の変換（M区分でも設定）
                    notesText: notes === '0' ? '-' : 'あり'
                };
            }

            // 特記事項のチェック（必須項目）
            if (notes === undefined || notes === '') {
                return {
                    isValid: false,
                    error: '特記事項は必須項目です',
                    fileName: fileName,
                    parts: parts
                };
            }

            // 重量の妥当性チェック
            const weightNum = parseFloat(weight);
            if (isNaN(weightNum) || weightNum < 0) {
                return {
                    isValid: false,
                    error: '重量が数値として認識できません',
                    fileName: fileName,
                    parts: parts
                };
            }

            // 特記事項の値をチェック（0または1）
            if (notes !== '0' && notes !== '1') {
                return {
                    isValid: false,
                    error: '特記事項は「0」または「1」である必要があります',
                    fileName: fileName,
                    parts: parts,
                    notes: notes
                };
            }

            const weightConversions = this.convertWeight(weightNum, normalizedUnit);

            return {
                isValid: true,
                shouldSkip: false,
                fileName: fileName,
                number: parseInt(number) || 0,  // 番号を数値として保存
                numberString: number,           // 元の文字列も保持
                partName: partName,
                weight: weightNum,
                weightString: weight, // 元の文字列も保持
                unit: normalizedUnit,
                materialId: materialId,
                processId: processId,
                implementerId: implementerId,
                photoType: photoType.toLowerCase(),
                notes: notes,
                parts: parts,
                parsedAt: new Date(),
                ...weightConversions,
                // 特記事項の変換
                notesText: notes === '0' ? '-' : 'あり'
            };

        } catch (error) {
            console.error('ファイル名解析エラー:', error);
            return {
                isValid: false,
                error: 'ファイル名の解析中にエラーが発生しました: ' + error.message,
                fileName: fileName
            };
        }
    }

    // 複数のファイルを一括解析
    parseMultipleFiles(files) {
        const results = {
            valid: [],
            invalid: [],
            summary: {
                total: files.length,
                validCount: 0,
                invalidCount: 0
            }
        };

        files.forEach(file => {
            const parsed = this.parseFileName(file.name);
            parsed.fileInfo = file; // 元のファイル情報も保持
            
            if (parsed.isValid) {
                results.valid.push(parsed);
                results.summary.validCount++;
            } else {
                results.invalid.push(parsed);
                results.summary.invalidCount++;
            }
        });

        return results;
    }

    // 解析結果を検証
    validateParsedData(parsedData) {
        const errors = [];
        const warnings = [];

        // 部品名の検証
        if (!parsedData.partName || parsedData.partName.trim().length === 0) {
            errors.push('部品名が空です');
        }

        // 重量の検証
        if (parsedData.weight <= 0) {
            errors.push('重量は正の数値である必要があります');
        }

        // ID形式の検証（英数字とハイフンのみ許可）
        const idPattern = /^[a-zA-Z0-9\-]+$/;
        if (!idPattern.test(parsedData.materialId)) {
            warnings.push(`素材ID "${parsedData.materialId}" に特殊文字が含まれています`);
        }
        if (!idPattern.test(parsedData.processId)) {
            warnings.push(`加工ID "${parsedData.processId}" に特殊文字が含まれています`);
        }

        return {
            isValid: errors.length === 0,
            errors: errors,
            warnings: warnings
        };
    }

    // スプレッドシート用のデータ形式に変換
    formatForSpreadsheet(parsedDataArray) {
        return parsedDataArray.map(data => {
            if (!data.isValid) return null;
            
            return [
                data.partName,           // A列: 部品名
                data.weightString,       // B列: 重量（元の文字列形式）
                data.unit,              // C列: 単位
                data.materialId,        // D列: 素材ID
                data.processId,         // E列: 加工ID
                data.photoType,         // F列: 写真区分
                data.notes || ''        // G列: 特記事項
            ];
        }).filter(row => row !== null);
    }

    // 解析統計を生成
    generateStatistics(parseResults) {
        const stats = {
            totalFiles: parseResults.summary.total,
            validFiles: parseResults.summary.validCount,
            invalidFiles: parseResults.summary.invalidCount,
            successRate: parseResults.summary.total > 0 ? 
                ((parseResults.summary.validCount / parseResults.summary.total) * 100).toFixed(1) : 0,
            partNames: new Set(),
            units: new Set(),
            materialIds: new Set(),
            processIds: new Set(),
            photoTypes: new Set(),
            errors: []
        };

        // 有効なファイルから統計を収集
        parseResults.valid.forEach(data => {
            stats.partNames.add(data.partName);
            stats.units.add(data.unit);
            stats.materialIds.add(data.materialId);
            stats.processIds.add(data.processId);
            stats.photoTypes.add(data.photoType);
        });

        // 無効なファイルのエラーを収集
        parseResults.invalid.forEach(data => {
            stats.errors.push({
                fileName: data.fileName,
                error: data.error
            });
        });

        // SetをArrayに変換
        stats.partNames = Array.from(stats.partNames);
        stats.units = Array.from(stats.units);
        stats.materialIds = Array.from(stats.materialIds);
        stats.processIds = Array.from(stats.processIds);
        stats.photoTypes = Array.from(stats.photoTypes);

        return stats;
    }

    // サンプルファイル名を生成（テスト用）
    generateSampleFileName() {
        const samples = [
            'ねじ_10.1_g_ol01_pr01_重量.jpg',
            'ワッシャー_5.2_g_st02_nc01_外観.png',
            'ナット_15.0_g_al03_mc02_断面_耐食性.jpeg',
            'ボルト_25.8_g_ti04_la03_全体.heic'
        ];
        return samples[Math.floor(Math.random() * samples.length)];
    }
}

// ファイル名パーサーのインスタンス化
const fileParser = new FileNameParser();