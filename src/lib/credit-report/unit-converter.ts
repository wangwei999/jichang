/**
 * 数据单位检测和换算模块
 * 用于识别表格中的数据单位，并统一换算为指定单位
 * 
 * 单位检测优先级：
 * 1. 单位声明（最高优先级）：如"单位:万元"、"单位 万元"、"数据单位=亿元"等
 * 2. 表头中的单位：如"营业收入（万元）"
 * 3. 数据行中的单位标注
 * 
 * 支持的单位声明格式：
 * - "单位:万元"、"单位 万元"、"单位=万元"
 * - "数据单位：亿元"
 * - "计量单位=万元"
 * - "数据计量单位：万元"
 */

export type UnitType = '元' | '万元' | '亿元' | '千元' | '万美元' | '万亿美元' | '亿日元' | '万日元' | '未知'

/**
 * 单位换算比例（相对于"元"）
 */
export const UNIT_CONVERSION_RATES: Record<string, number> = {
  '元': 1,
  '千元': 1000,
  '万元': 10000,
  '亿元': 100000000,
  '万美元': 10000 * 7.0, // 假设汇率7.0
  '万亿美元': 100000000 * 7.0,
  '亿日元': 100000000 * 0.065, // 假设汇率0.065
  '万日元': 10000 * 0.065,
  '未知': 1
}

/**
 * 单位正则表达式模式
 */
export const UNIT_PATTERNS: Array<{ pattern: RegExp; unit: UnitType }> = [
  { pattern: /(?:^|\s)(?:亿元|billion)\s*$/i, unit: '亿元' },
  { pattern: /(?:^|\s)(?:万元|万元人民币|w元)\s*$/i, unit: '万元' },
  { pattern: /(?:^|\s)(?:千元|k元)\s*$/i, unit: '千元' },
  { pattern: /(?:^|\s)(?:美元|usd|\$)\s*$/i, unit: '元' }, // 简化处理
  { pattern: /(?:^|\s)(?:万美元|k美元|k-usd)\s*$/i, unit: '万美元' },
  { pattern: /(?:^|\s)(?:万亿美元|billion dollars)\s*$/i, unit: '万亿美元' },
  { pattern: /(?:^|\s)(?:日元|jpy|¥)\s*$/i, unit: '元' }, // 简化处理
  { pattern: /(?:^|\s)(?:万日元|k日元)\s*$/i, unit: '万日元' },
  { pattern: /(?:^|\s)(?:亿日元|billion yen)\s*$/i, unit: '亿日元' },
  { pattern: /(?:^|\s)(?:元|rmb|cny|￥)\s*$/i, unit: '元' },
]

/**
 * 从文本中检测数据单位
 * @param text 文本内容
 * @returns 检测到的单位类型
 */
export function detectUnit(text: string): UnitType {
  if (!text) return '未知'
  
  const trimmed = text.trim()
  
  // 优先匹配更大的单位
  for (const { pattern, unit } of UNIT_PATTERNS) {
    if (pattern.test(trimmed)) {
      return unit
    }
  }
  
  return '未知'
}

/**
 * 从表格中检测数据单位
 * 检查标题行、表头、第一行数据等位置
 * @param headers 表头数组
 * @param firstRow 第一行数据
 * @param tableTitle 表格标题（如果有）
 * @returns 检测到的单位类型
 */
export function detectTableUnit(
  headers: string[],
  firstRow: any[],
  tableTitle: string = ''
): UnitType {
  // 1. 检查表格标题
  if (tableTitle) {
    const titleUnit = detectUnit(tableTitle)
    if (titleUnit) return titleUnit
  }
  
  // 2. 检查表头中的单位
  for (const header of headers) {
    const headerUnit = detectUnit(String(header))
    if (headerUnit) return headerUnit
  }
  
  // 3. 检查第一行数据中的非数值单元格（可能是单位标注）
  for (const cell of firstRow) {
    if (cell !== null && cell !== undefined && !isNumeric(cell)) {
      const cellUnit = detectUnit(String(cell))
      if (cellUnit && cellUnit !== '未知') return cellUnit
    }
  }
  
  return '未知'
}

/**
 * 检查值是否为数值
 */
function isNumeric(value: any): boolean {
  if (value === null || value === undefined || value === '') return false
  const num = Number(value)
  return !isNaN(num) && isFinite(num)
}

/**
 * 将数值从源单位转换为目标单位
 * @param value 数值
 * @param fromUnit 源单位
 * @param toUnit 目标单位
 * @returns 转换后的数值
 */
export function convertUnit(
  value: number,
  fromUnit: string,
  toUnit: string
): number {
  if (!isFinite(value)) return value
  
  const fromRate = UNIT_CONVERSION_RATES[fromUnit] || 1
  const toRate = UNIT_CONVERSION_RATES[toUnit] || 1
  
  // 先转换为"元"，再转换为目标单位
  const valueInBase = value * fromRate
  return valueInBase / toRate
}

/**
 * 将数值统一转换为"亿元"
 * @param value 数值
 * @param fromUnit 源单位
 * @returns 转换后的数值（单位：亿元）
 */
export function convertToBillionYuan(value: number, fromUnit: string): number {
  return convertUnit(value, fromUnit, '亿元')
}

/**
 * 格式化数值显示
 * @param value 数值
 * @param decimals 小数位数
 * @returns 格式化后的字符串
 */
export function formatNumber(value: number, decimals: number = 2): string {
  if (!isFinite(value)) return String(value)
  
  // 【修复】统一保留指定位数的小数，不管是否为整数
  return value.toFixed(decimals)
}

/**
 * 解析数值字符串
 * @param str 数值字符串
 * @returns 解析后的数值
 */
export function parseNumber(str: string | number | null | undefined): number {
  if (str === null || str === undefined || str === '') return 0

  // 如果是数字，直接返回
  if (typeof str === 'number') {
    return isNaN(str) ? 0 : str
  }

  // 如果不是字符串，先转换为字符串
  const strValue = String(str)

  const trimmed = strValue.trim()

  // 移除千分位分隔符
  const cleaned = trimmed.replace(/,/g, '').replace(/，/g, '')

  const parsed = parseFloat(cleaned)
  return isNaN(parsed) ? 0 : parsed
}

/**
 * 智能检测并提取单位信息
 * @param fileData 文件数据
 * @param fullText 完整的文本内容（用于 Word 文件等非 Excel 格式，可选）
 * @returns 包含单位信息的对象
 */
export function extractUnitInfo(fileData: any[], fullText?: string): {
  unit: string
  confidence: number
  source: string
  skipConversion: boolean // 是否跳过单位转换（源文件已是亿元单位）
} {
  console.log('=== extractUnitInfo 开始 ===')
  console.log('数据行数:', fileData.length)
  if (fullText) {
    console.log('完整文本长度:', fullText.length)
    console.log('完整文本片段（前200字符）:', fullText.substring(0, 200))
  }
  
  if (!fileData || fileData.length < 2) {
    console.log('数据不足，返回未知单位')
    return { unit: '未知', confidence: 0, source: '', skipConversion: false }
  }
  
  const headers = fileData[0]
  const firstRow = fileData[1]
  
  console.log('表头:', headers)
  console.log('第一行数据:', firstRow)
  
  let detectedUnit: string = '未知'
  let bestSource = ''
  let bestConfidence = 0
  
  // 优先级 0：如果提供了完整文本（Word 文件），先从完整文本中查找单位声明
  if (fullText) {
    console.log('\n--- 从完整文本中搜索单位声明 ---')
    const unitDeclarationPattern = /(?:单位|数据单位|计量单位|数据计量单位)[：:\s=]*([万亿千]*元)/g
    let match
    while ((match = unitDeclarationPattern.exec(fullText)) !== null) {
      const unitText = match[1]
      console.log(`  找到单位声明: "${match[0]}" -> unitText="${unitText}"`)
      // 尝试匹配单位
      const unit = detectUnit(unitText)
      console.log(`  detectUnit("${unitText}") -> ${unit}`)
      if (unit && unit !== '未知') {
        const confidence = 0.98  // 完整文本中的单位声明，置信度最高
        if (confidence > bestConfidence) {
          detectedUnit = unit
          bestSource = `完整文本单位声明: ${match[0]}`
          bestConfidence = confidence
          console.log(`✅ 从完整文本检测到单位声明: "${match[0]}" -> ${unit} (confidence=${confidence})`)
        }
      }
    }
    
    // 如果在完整文本中找到了高置信度的单位声明，直接返回
    if (bestConfidence >= 0.95) {
      console.log(`--- 从完整文本找到高置信度单位声明，返回 ---`)
      console.log('  单位:', detectedUnit)
      console.log('  来源:', bestSource)
      console.log('  置信度:', bestConfidence)
      const skipConversion = detectedUnit === '亿元'
      console.log('  skipConversion:', skipConversion, '(源文件已是亿元单位)')
      return {
        unit: detectedUnit,
        confidence: bestConfidence,
        source: bestSource,
        skipConversion
      }
    }
  }
  
  // 优先级 1：检查表格数据中的单位声明（如"单位:万元"、"单位 万元"等）
  console.log('\n--- 检查表格数据中的单位声明 ---')
  for (let i = 0; i < fileData.length; i++) {
    const row = fileData[i]
    if (!row) continue
    
    for (let j = 0; j < row.length; j++) {
      const cell = String(row[j] || '').trim()
      
      // 匹配"单位:万元"、"单位 万元"等格式
      const unitDeclarationMatch = cell.match(/(?:单位|数据单位|计量单位|数据计量单位)[：:\s=]*([万亿千]*元)/)
      if (unitDeclarationMatch) {
        const unitText = unitDeclarationMatch[1]
        console.log(`  找到单位声明格式: "${cell}" -> unitText="${unitText}"`)
        // 尝试匹配单位
        const unit = detectUnit(unitText)
        console.log(`  detectUnit("${unitText}") -> ${unit}`)
        if (unit && unit !== '未知') {
          const confidence = 0.95  // 明确的单位声明，置信度最高
          if (confidence > bestConfidence) {
            detectedUnit = unit
            bestSource = `单位声明: ${cell}`
            bestConfidence = confidence
            console.log(`✅ 检测到单位声明: "${cell}" -> ${unit} (confidence=${confidence})`)
          }
        }
      }
    }
  }
  
  // 如果已经找到高置信度的单位声明，直接返回
  if (bestConfidence >= 0.9) {
    console.log(`--- 找到高置信度单位声明，返回 ---`)
    console.log('  单位:', detectedUnit)
    console.log('  来源:', bestSource)
    console.log('  置信度:', bestConfidence)
    const skipConversion = detectedUnit === '亿元'
    console.log('  skipConversion:', skipConversion, '(源文件已是亿元单位)')
    return {
      unit: detectedUnit,
      confidence: bestConfidence,
      source: bestSource,
      skipConversion
    }
  }
  
  console.log(`--- 未找到单位声明，检查表头 ---`)
  
  // 优先级 2：检查表头
  for (const header of headers) {
    const unit = detectUnit(String(header))
    console.log(`  表头 "${header}" -> ${unit}`)
    if (unit && unit !== '未知') {
      const confidence = 0.8
      if (confidence > bestConfidence) {
        detectedUnit = unit
        bestSource = `表头: ${header}`
        bestConfidence = confidence
        console.log(`✅ 从表头检测到单位: ${unit}`)
      }
    }
  }
  
  // 优先级 3：检查第一行中的非数值单元格
  console.log(`--- 检查数据行 ---`)
  for (const cell of firstRow) {
    if (cell !== null && cell !== undefined && !isNumeric(cell)) {
      const unit = detectUnit(String(cell))
      console.log(`  数据行单元格 "${cell}" (非数值) -> ${unit}`)
      if (unit && unit !== '未知') {
        const confidence = 0.6
        if (confidence > bestConfidence) {
          detectedUnit = unit
          bestSource = `数据行: ${cell}`
          bestConfidence = confidence
          console.log(`✅ 从数据行检测到单位: ${unit}`)
        }
      }
    }
  }
  
  console.log(`=== extractUnitInfo 结束 ===`)
  console.log('  最终单位:', detectedUnit)
  console.log('  最终来源:', bestSource)
  console.log('  最终置信度:', bestConfidence)
  
  const skipConversion = detectedUnit === '亿元'
  console.log('  skipConversion:', skipConversion, '(源文件已是亿元单位)')
  
  return {
    unit: detectedUnit,
    confidence: bestConfidence,
    source: bestSource,
    skipConversion
  }
}

/**
 * 获取单位的显示名称
 * @param unit 单位类型
 * @returns 显示名称
 */
export function getUnitDisplayName(unit: string): string {
  if (!unit || unit === '未知') return '未知'
  return unit
}

/**
 * 检查是否需要进行单位转换
 * @param sourceUnit 源文件单位
 * @param targetUnit 目标文件单位
 * @returns 是否需要转换
 */
export function needsConversion(sourceUnit: string, targetUnit: string): boolean {
  if (!sourceUnit || !targetUnit) return false
  return sourceUnit !== targetUnit
}
