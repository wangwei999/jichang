import * as XLSX from 'xlsx'
import mammoth from 'mammoth'
import PizZip from 'pizzip'
import { getCanonicalFieldName, isSameField, calculateFieldSimilarity } from './economic-synonyms'
import {
  detectTableUnit,
  convertToBillionYuan,
  parseNumber,
  formatNumber,
  needsConversion,
  type UnitType,
  extractUnitInfo
} from './unit-converter'
import {
  TableFormat,
  detectTableFormat,
  detectOrganizationColumn,
  fuzzyMatchOrganization,
  calculateOrganizationSimilarity,
  isOrganizationName
} from './table-format-detector'

export interface ExcelData {
  format: TableFormat // 表格格式：date-field 或 organization-field
  headers: string[] // 数据名称（横轴）
  headersCanonical: string[] // 标准化的数据名称
  rows: Array<{ 
    key: string // 主键（日期或机构名称）
    normalizedKey: string // 标准化后的主键
    date?: string // 日期（仅date-field格式）
    normalizedDate?: string // 标准化日期（仅date-field格式）
    organization?: string // 机构名称（仅organization-field格式）
    data: Record<string, any> // 数据
  }> // 每一行的数据
  keyColumnIndex: number // 主键列的索引（日期列或机构列）
  transposed: boolean // 是否进行了转置
  unit: string // 数据单位
  unitSource: string // 单位检测来源
  skipConversion: boolean // 是否跳过单位转换（源文件已是亿元单位）
  html?: string // 原始 HTML（仅用于 Word 文件，用于文本替换）
}

export interface MatchResult {
  sourceData: ExcelData
  targetData: ExcelData
  filledData: any[][] // 填充后的数据
  html?: string // 填充后的 HTML（仅用于 Word 文本替换模式）
  matchedFields: Array<{ source: string; target: string }> // 匹配到的字段（源字段→目标字段）
  matchedFieldNames: string[] // 匹配到的字段名称列表（用于显示）
  matchedDates: string[] // 匹配到的日期（仅date-field格式）
  matchedOrganizations: string[] // 匹配到的机构名称（仅organization-field格式）
  unitConversion: {
    enabled: boolean // 是否进行了单位换算
    sourceUnit: string // 源文件单位
    targetUnit: string // 目标文件单位
    outputUnit: string // 输出单位（统一为"亿元"）
  }
  stats: {
    totalFields: number
    matchedFields: number
    totalDates: number
    matchedDates: number
    filledCells: number
  }
}

/**
 * 匹配 date-field 格式到 field-date 格式
 * 源文件：date-field（日期-字段）
 * 目标文件：field-date（字段-日期）
 */
function matchDateFieldToFieldDate(
  sourceData: ExcelData,
  targetData: ExcelData
): MatchResult {
  const matchInfo: Array<{ field: string; date: string; value: any }> = []
  
  // 记录已匹配的目标字段索引，避免重复匹配
  const matchedTargetFieldIndices = new Set<number>()

  // 获取源文件的日期（如果有）
  let sourceDateCanonical: string | null = null
  let sourceDateDisplay: string | null = null
  
  // 优先从表头提取日期（使用 normalizeDate 统一处理）
  console.log('=== 提取源文件日期 ===')
  for (const header of sourceData.headers) {
    console.log(`检查表头: "${header}"`)
    const normalizedDate = normalizeDate(header)
    console.log(`标准化结果: "${normalizedDate}"`)
    if (normalizedDate && normalizedDate !== 'invalid' && normalizedDate !== '') {
      sourceDateCanonical = normalizedDate
      sourceDateDisplay = header
      console.log(`✅ 找到日期: "${header}" -> "${normalizedDate}"`)
      break
    }
  }
  
  // 如果表头没有日期，使用目标文件的第一个日期
  if (!sourceDateCanonical && targetData.headersCanonical.length > 0) {
    sourceDateCanonical = targetData.headersCanonical[0]
    sourceDateDisplay = targetData.headers[0]
  }

  console.log('=== 跨格式匹配开始 ===')
  console.log('源日期', sourceDateCanonical, sourceDateDisplay)
  console.log('源文件字段数:', sourceData.rows.length)
  console.log('目标文件字段数:', targetData.rows.length)
  console.log('目标文件日期数:', targetData.headers.length)
  console.log('目标文件原始日期:', targetData.headers)
  console.log('目标文件标准化日期:', targetData.headersCanonical)
  console.log('目标文件日期映射:')
  targetData.headers.forEach((h, i) => {
    console.log(`  "${h}" -> "${targetData.headersCanonical[i]}"`)
  })

  // 核心匹配逻辑：匹配源文件的字段（rows）到目标文件的字段（rows）
  sourceData.rows.forEach((sourceRow) => {
    const sourceFieldName = sourceRow.key
    const sourceCanonicalName = sourceRow.normalizedKey || getCanonicalFieldName(sourceFieldName)
    
    console.log('处理源字段:', sourceFieldName, '标准化:', sourceCanonicalName, '值:', sourceRow.data)
    
    // 获取源文件的值（从 data 对象中）
    // 源文件可能有多个日期列，我们取第一个有值的
    let sourceValue: any = null
    for (const [dateKey, value] of Object.entries(sourceRow.data || {})) {
      if (value !== undefined && value !== null && value !== '') {
        sourceValue = value
        break
      }
    }
    
    if (sourceValue === null) return
    
    // 在目标文件中找到匹配的字段
    let bestMatchIndex = -1
    let bestScore = 0.1  // 降低阈值到0.1，让更多字段能匹配
    
    console.log(`  开始字段匹配: 源字段="${sourceFieldName}" (标准化="${sourceCanonicalName}")`)
    
    targetData.rows.forEach((targetRow, targetIndex) => {
      if (matchedTargetFieldIndices.has(targetIndex)) {
        console.log(`    [跳过] 目标字段 "${targetRow.key}" 已匹配过`)
        return
      }
      
      const targetKey = targetRow.key || ''
      const targetCanonical = targetRow.normalizedKey || ''
      
      console.log(`    [检查] 目标字段 "${targetKey}" (标准化="${targetCanonical}")`)
      
      // 【优先】使用标准化字段名精确匹配
      if (targetCanonical === sourceCanonicalName) {
        bestMatchIndex = targetIndex
        bestScore = 1.0
        console.log(`      ✅ 标准名称精确匹配！`)
        return
      }
      
      // 使用原始字段名精确匹配
      if (targetKey === sourceFieldName) {
        bestMatchIndex = targetIndex
        bestScore = 0.95
        console.log(`      ✅ 原始名称精确匹配！`)
        return
      }
      
      // 使用相似度匹配
      const similarity = calculateFieldSimilarity(sourceFieldName, targetKey)
      console.log(`      相似度: ${similarity.toFixed(3)}`)
      if (similarity > bestScore) {
        bestScore = similarity
        bestMatchIndex = targetIndex
        console.log(`      更新最佳匹配，相似度: ${similarity.toFixed(3)}`)
      }
    })
    
    if (bestMatchIndex >= 0) {
      const targetRow = targetData.rows[bestMatchIndex]
      matchedTargetFieldIndices.add(bestMatchIndex)
      console.log(`  ✅ 字段匹配成功: "${sourceFieldName}" -> "${targetRow.key}" (相似度: ${bestScore.toFixed(3)})`)
      
      // 在目标文件中找到匹配的日期列
      if (sourceDateCanonical) {
        console.log(`  开始日期匹配: 源日期="${sourceDateCanonical}"`)
        let foundDateMatch = false
        
        // 提取源日期的年份（格式：YYYY-MM-DD）
        const sourceYear = sourceDateCanonical.split('-')[0]
        
        console.log(`  目标文件有 ${targetData.headersCanonical.length} 个日期列`)
        
        for (let i = 0; i < targetData.headersCanonical.length; i++) {
          const targetDateCanonical = targetData.headersCanonical[i]
          const targetDateDisplay = targetData.headers[i]
          
          // 检查目标日期是否为空
          if (!targetDateCanonical) {
            console.log(`    [跳过] 目标日期列[${i}] 为空（原始值: "${targetDateDisplay}"）`)
            continue
          }
          
          // 提取目标日期的年份
          const targetYear = targetDateCanonical.split('-')[0]
          
          console.log(`    比较: 源年份="${sourceYear}" vs 目标年份="${targetYear}" (完整: "${targetDateCanonical}", 原始: "${targetDateDisplay}")`)
          
          // 只要年份相同就认为匹配成功
          if (targetYear === sourceYear) {
            matchInfo.push({
              field: targetRow.key,
              date: targetDateDisplay,
              value: sourceValue
            })
            console.log(`    ✅ 匹配成功: ${sourceFieldName} -> ${targetRow.key}, 值: ${sourceValue}, 日期: ${targetDateDisplay}`)
            foundDateMatch = true
            break
          }
        }
        if (!foundDateMatch) {
          console.log(`    ❌ 未找到匹配的日期列`)
        }
      }
    } else {
      console.log(`未匹配: ${sourceFieldName}`)
    }
  })

  // 创建填充后的数据
  const filledData: any[][] = []
  
  // 第一行：标题行
  const firstRow = ['字段', ...targetData.headers]
  filledData.push(firstRow)

  // 填充数据行（目标文件的每一行是一个字段）
  targetData.rows.forEach((targetRow) => {
    const rowData: any[] = [targetRow.key || '']

    targetData.headers.forEach((targetHeader, headerIndex) => {
      const targetDateCanonical = targetData.headersCanonical[headerIndex]
      
      // 查找匹配的填充信息
      const match = matchInfo.find(m => m.field === targetRow.key && m.date === targetHeader)
      
      if (match) {
        // 从源文件获取的值
        let value = match.value
        const valueStr = String(value)
        
        // 检查是否是百分比
        if (valueStr.includes('%')) {
          console.log(`  检测到百分比数值: "${valueStr}"，直接使用原值`)
          rowData.push(value)
        } else {
          // 尝试解析为数值
          const numericValue = parseNumber(valueStr)
          
          if (!isNaN(numericValue)) {
            // 检查是否需要单位转换
            let convertedValue: number
            if (sourceData.skipConversion) {
              console.log(`  跳过单位转换（源文件已是亿元单位）`)
              convertedValue = numericValue
            } else {
              // 转换为"亿元"
              convertedValue = convertToBillionYuan(numericValue, sourceData.unit)
            }
            // 格式化为2位小数
            rowData.push(formatNumber(convertedValue, 2))
          } else {
            rowData.push(value)
          }
        }
      } else {
        // 没有匹配的数据，保持目标文件的原有数据
        // 注意：在 field-date 格式中，targetRow.data 的 key 是日期名（原始或标准）
        // 优先使用原始日期名，如果不存在则使用标准日期名
        const originalValue = targetRow.data[targetHeader] !== undefined ? targetRow.data[targetHeader] : targetRow.data[targetDateCanonical]
        rowData.push(originalValue !== undefined ? originalValue : '')
      }
    })

    filledData.push(rowData)
  })

  // 统计
  const matchedFieldNames = matchInfo.map(m => `源文件(${sourceData.rows.find(r => {
    // 找到源字段名
    let found = false
    for (const [dateKey, val] of Object.entries(r.data || {})) {
      if (val === m.value) {
        found = true
        break
      }
    }
    return found
  })?.key || '未知'}) → ${m.field}`)

  // 统计填充的单元格数量
  const filledCells = matchInfo.length

  // 匹配的日期列表（从目标文件的表头中提取）
  const matchedDates = targetData.headers.filter(header => {
    // 检查是否有数据填充到该日期列
    return matchInfo.some(m => m.date === header)
  })

  return {
    sourceData,
    targetData,
    filledData,
    matchedFields: matchInfo.map(m => ({ source: m.field, target: m.field })),
    matchedFieldNames,
    matchedDates,
    matchedOrganizations: [],
    unitConversion: {
      enabled: needsConversion(sourceData.unit, targetData.unit) || sourceData.unit !== '亿元',
      sourceUnit: sourceData.unit,
      targetUnit: targetData.unit,
      outputUnit: '亿元'
    },
    stats: {
      totalFields: targetData.rows.length,
      matchedFields: matchedFieldNames.length,
      totalDates: targetData.headers.length,
      matchedDates: matchedDates.length,
      filledCells
    }
  }
}

/**
 * 解析字段-日期格式的表格
 * 第一列是字段名，第一行（除第一列外）是日期
 */
function parseFieldDateTable(jsonData: any[][], transposed: boolean = false, fullText?: string): ExcelData {
  // 第一列是字段名列
  const fieldColIndex = 0
  
  // 第一行中，除第一列外都是日期列
  const headers: string[] = [] // 存储日期
  const headersCanonical: string[] = [] // 存储标准化后的日期
  
  console.log('\n=== 解析 field-date 格式表格 ===')
  console.log('数据来源:', fullText ? 'Word/WPS 文件' : 'Excel 文件')
  
  // 从第二列开始提取日期
  console.log('=== 提取字段-日期格式日期列 ===')
  console.log(`第一行数据:`, jsonData[0])
  console.log(`第一行长度: ${jsonData[0].length}`)
  
  for (let j = 1; j < jsonData[0].length; j++) {
    const date = String(jsonData[0][j] || '').trim()
    const normalizedDate = normalizeDate(date)
    headers.push(date)
    headersCanonical.push(normalizedDate)
    console.log(`  日期列[${j}]: 原始="${date}" (长度:${date.length}), 标准化="${normalizedDate}"`)
  }
  
  // 解析数据行（从第二行开始）
  const rows: Array<{
    key: string
    normalizedKey: string
    date: string
    normalizedDate: string
    data: Record<string, any>
  }> = []
  
  console.log('=== 解析字段-日期格式数据行 ===')
  
  for (let i = 1; i < jsonData.length; i++) {
    const row = jsonData[i]
    if (!row || row.length === 0) continue
    
    const fieldName = String(row[fieldColIndex] || '').trim()
    if (!fieldName) continue
    
    const normalizedFieldName = getCanonicalFieldName(fieldName)
    
    console.log(`  字段名[${i}]: 原始="${fieldName}" (长度:${fieldName.length}), 标准="${normalizedFieldName}"`)
    
    const rowData: Record<string, any> = {}
    
    // 【修复】使用 headers 的长度作为循环上限，确保所有日期列都能被正确存储
    let dateIndex = 0
    for (let j = 1; j < jsonData[0].length; j++) {
      if (dateIndex < headers.length) {
        const date = headers[dateIndex] || `Date_${dateIndex + 1}`
        // 【修复】只有当 row[j] 存在时才使用，否则设为空字符串
        const value = (j < row.length && row[j] !== undefined && row[j] !== null) ? row[j] : ''
        rowData[date] = value
        dateIndex++
      }
    }
    
    rows.push({
      key: fieldName,
      normalizedKey: normalizedFieldName,
      date: fieldName, // 在 field-date 格式中，date 就是字段名
      normalizedDate: normalizedFieldName,
      data: rowData
    })
  }
  
  // 检测数据单位
  const unitInfo = extractUnitInfo(jsonData, fullText)
  
  return {
    format: 'field-date',
    headers,
    headersCanonical,
    rows,
    keyColumnIndex: fieldColIndex,
    transposed: transposed,
    unit: unitInfo.unit,
    unitSource: unitInfo.source,
    skipConversion: unitInfo.skipConversion
  }
}

/**
 * 支持的日期格式列表
 */
const DATE_FORMATS = [
  // 标准格式
  /^\d{4}-\d{1,2}-\d{1,2}$/, // 2025-09-15
  /^\d{4}\/\d{1,2}\/\d{1,2}$/, // 2025/09/15
  /^\d{4}\.\d{1,2}\.\d{1,2}$/, // 2025.09.15
  /^\d{1,2}\/\d{1,2}\/\d{4}$/, // 09/15/2025
  /^\d{1,2}\.\d{1,2}\.\d{4}$/, // 09.15.2025
  /^\d{1,2}-\d{1,2}-\d{4}$/, // 09-15-2025
  // 简化格式
  /^\d{4}-\d{1,2}$/, // 2025-09
  /^\d{4}\/\d{1,2}$/, // 2025/09
  /^\d{4}\.\d{1,2}$/, // 2025.09
  /^\d{4}年\d{1,2}月$/, // 2025年9月
  /^\d{4}年\d{1,2}月\d{1,2}日$/, // 2025年9月15日
  /^\d{1,2}月\d{1,2}日$/, // 9月15日
]

/**
 * 检查字符串是否是日期格式
 */
export function isDate(value: any): boolean {
  if (!value) return false
  const str = String(value).trim()
  
  // 检查是否匹配任何日期格式
  for (const format of DATE_FORMATS) {
    if (format.test(str)) {
      return true
    }
  }
  
  // 尝试解析
  const parsed = new Date(str)
  return !isNaN(parsed.getTime())
}

/**
 * 解析并标准化日期
 * 支持多种格式：2025.9、2025/9、2025-09-15、2025年9月、9月15日等
 */
export function normalizeDate(date: string): string {
  if (!date) {
    console.log(`normalizeDate - 输入为空`)
    return ''
  }
  
  const trimmed = date.trim()
  
  console.log(`normalizeDate - 输入: "${date}" (长度:${date.length}), trim后: "${trimmed}" (长度:${trimmed.length})`)
  console.log(`  字符编码: ${Array.from(trimmed).map(c => c.charCodeAt(0)).join(' ')}`)
  
  // 如果已经是标准格式，直接返回
  if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) {
    console.log(`normalizeDate - 已是标准格式: "${trimmed}"`)
    return trimmed
  }

  // 优先处理中文格式，避免被Date.parse错误解析
  // 处理 "2025年9月15日" 格式
  const cnYearMonthDayMatch = trimmed.match(/^(\d{4})年(\d{1,2})月(\d{1,2})日$/)
  if (cnYearMonthDayMatch) {
    const year = cnYearMonthDayMatch[1]
    const month = String(cnYearMonthDayMatch[2]).padStart(2, '0')
    const day = String(cnYearMonthDayMatch[3]).padStart(2, '0')
    return `${year}-${month}-${day}`
  }

  // 处理 "2025年9月" 格式
  const cnYearMonthMatch = trimmed.match(/^(\d{4})年(\d{1,2})月$/)
  if (cnYearMonthMatch) {
    const year = cnYearMonthMatch[1]
    const month = String(cnYearMonthMatch[2]).padStart(2, '0')
    const day = '01'
    console.log(`normalizeDate - 中文月份格式: "${trimmed}" -> "${year}-${month}-${day}"`)
    return `${year}-${month}-${day}`
  }

  // 处理 "2025年" 或 "2024年" 格式（只有年份）
  const cnYearMatch = trimmed.match(/^(\d{4})年$/)
  if (cnYearMatch) {
    const year = cnYearMatch[1]
    const month = '01'
    const day = '01'
    console.log(`normalizeDate - 中文年份格式: "${trimmed}" -> "${year}-${month}-${day}"`)
    return `${year}-${month}-${day}`
  }

  // 处理中文季度格式："2025三季"、"2025年三季"、"2025年第三季度"、"2025年第三季度"
  // 注意：必须在 "2025-9" 格式之前处理，避免被误匹配
  const quarterMatch = trimmed.match(/^(\d{4})[^0-9]*(第?)([一二三四1234]+)[季期](度?)$/)
  if (quarterMatch) {
    const year = quarterMatch[1]
    const prefix = quarterMatch[2] // "第" 或空
    const quarter = quarterMatch[3] // "一"、"二"、"三"、"四" 或 "1"、"2"、"3"、"4"
    const suffix = quarterMatch[4] // "度" 或空
    
    const quarterMap: Record<string, number> = {
      '一': 1, '二': 2, '三': 3, '四': 4,
      '1': 1, '2': 2, '3': 3, '4': 4,
      '第1': 1, '第2': 2, '第3': 3, '第4': 4,
      '第一': 1, '第二': 2, '第三': 3, '第四': 4
    }
    
    // 如果有前缀 "第"，需要拼接
    const fullQuarter = prefix ? prefix + quarter : quarter
    const quarterNum = quarterMap[quarter] || quarterMap[fullQuarter] || 1
    
    const month = quarterNum * 3
    const result = `${year}-${month.toString().padStart(2, '0')}-01`
    console.log(`normalizeDate - 季度格式: "${trimmed}" -> "${result}" (quarter="${quarter}", prefix="${prefix}", quarterNum=${quarterNum}, month=${month})`)
    return result
  }

  // 处理 "9月15日" 格式
  const cnMonthDayMatch = trimmed.match(/^(\d{1,2})月(\d{1,2})日$/)
  if (cnMonthDayMatch) {
    const currentYear = new Date().getFullYear()
    const month = String(cnMonthDayMatch[1]).padStart(2, '0')
    const day = String(cnMonthDayMatch[2]).padStart(2, '0')
    console.log(`normalizeDate - 中文月日格式: "${trimmed}" -> "${currentYear}-${month}-${day}"`)
    return `${currentYear}-${month}-${day}`
  }

  // 尝试自定义格式解析
  // 处理 "2025.9" 或 "2025.09" 格式
  const dotMatch = trimmed.match(/^(\d{4})\.(\d{1,2})(?:\.(\d{1,2}))?$/)
  if (dotMatch) {
    const year = dotMatch[1]
    const month = String(dotMatch[2]).padStart(2, '0')
    const day = dotMatch[3] ? String(dotMatch[3]).padStart(2, '0') : '01'
    console.log(`normalizeDate - 点格式: "${trimmed}" -> "${year}-${month}-${day}"`)
    return `${year}-${month}-${day}`
  }

  // 处理 "2025/9" 或 "2025/09" 格式
  const slashMatch = trimmed.match(/^(\d{4})\/(\d{1,2})(?:\/(\d{1,2}))?$/)
  if (slashMatch) {
    const year = slashMatch[1]
    const month = String(slashMatch[2]).padStart(2, '0')
    const day = slashMatch[3] ? String(slashMatch[3]).padStart(2, '0') : '01'
    console.log(`normalizeDate - 斜杠格式: "${trimmed}" -> "${year}-${month}-${day}"`)
    return `${year}-${month}-${day}`
  }

  // 处理 "2025-9" 或 "2025-09" 格式
  const dashMatch = trimmed.match(/^(\d{4})-(\d{1,2})(?:-(\d{1,2}))?$/)
  if (dashMatch) {
    const year = dashMatch[1]
    const month = String(dashMatch[2]).padStart(2, '0')
    const day = dashMatch[3] ? String(dashMatch[3]).padStart(2, '0') : '01'
    console.log(`normalizeDate - 连字符格式: "${trimmed}" -> "${year}-${month}-${day}"`)
    return `${year}-${month}-${day}`
  }

  // 尝试使用Date.parse（支持ISO格式）
  const parsed = new Date(trimmed)
  if (!isNaN(parsed.getTime())) {
    const year = parsed.getFullYear()
    const month = String(parsed.getMonth() + 1).padStart(2, '0')
    const day = String(parsed.getDate()).padStart(2, '0')
    return `${year}-${month}-${day}`
  }

  // 如果所有格式都不匹配，返回原始值
  return trimmed
}

/**
 * 智能识别日期列的索引
 * 通过检测哪一列包含最多的日期格式值
 */
function detectDateColumn(data: any[][]): number {
  if (!data || data.length === 0) return 0
  
  const rowCount = data.length
  const colCount = data[0].length
  
  // 统计每列中日期值的数量
  const dateCount = new Array(colCount).fill(0)
  
  for (let i = 1; i < rowCount; i++) { // 跳过标题行
    const row = data[i]
    for (let j = 0; j < row.length; j++) {
      if (isDate(row[j])) {
        dateCount[j]++
      }
    }
  }
  
  // 找到日期值最多的列
  let maxCount = 0
  let dateCol = 0
  
  for (let i = 0; i < dateCount.length; i++) {
    if (dateCount[i] > maxCount) {
      maxCount = dateCount[i]
      dateCol = i
    }
  }
  
  return dateCol
}

/**
 * 转置二维数组
 */
function transposeArray(data: any[][]): any[][] {
  if (!data || data.length === 0) return []
  
  const rowCount = data.length
  const colCount = data[0].length
  const result: any[][] = []
  
  for (let j = 0; j < colCount; j++) {
    const newRow: any[] = []
    for (let i = 0; i < rowCount; i++) {
      newRow.push(data[i][j])
    }
    result.push(newRow)
  }
  
  return result
}

/**
 * 解析表格数据（统一处理函数）
 * 支持四种格式：date-field、organization-field、field-date 和 custom-field
 * @param jsonData 表格数据
 * @param transposed 是否已转置
 * @param fullText 完整的文本内容（用于 Word 文件等非 Excel 格式，可选）
 * @param sourceType 源文件类型（'wind' 或 'custom'），用于强制指定格式
 */
function parseTableData(jsonData: any[][], transposed: boolean = false, fullText?: string, sourceType?: 'wind' | 'custom'): ExcelData {
  if (!jsonData || jsonData.length === 0) {
    throw new Error('数据为空')
  }
  
  console.log('\n=== parseTableData 开始 ===')
  console.log('数据行数:', jsonData.length)
  console.log('数据列数:', jsonData[0] ? jsonData[0].length : 0)
  console.log('数据来源:', fullText ? 'Word/WPS 文件' : 'Excel 文件')
  console.log('源文件类型:', sourceType || '自动检测')
  
  // 如果指定了自建格式，直接使用自建格式解析
  if (sourceType === 'custom') {
    console.log('强制使用自建格式解析')
    return parseCustomFieldTable(jsonData, transposed, fullText)
  }
  
  // 获取第一列数据用于格式检测
  const firstColumnData = jsonData.map(row => row[0])
  console.log('第一列数据（前10行）:', firstColumnData.slice(0, 10))
  
  // 获取第一行数据（不包括第一列）用于格式检测
  const firstRowData = jsonData.length > 0 ? jsonData[0].slice(1) : []
  console.log('第一行数据（除第一列外）:', firstRowData)
  
  // 检测表格格式（传递完整数据以便更精确地检测机构列）
  const format = detectTableFormat(firstColumnData, firstRowData, jsonData)
  console.log('检测到的表格格式:', format)
  
  // 打印前几行数据，便于调试
  console.log('前5行数据:')
  jsonData.slice(0, 5).forEach((row, index) => {
    console.log(`  行 ${index}:`, row)
  })
  
  // 根据格式选择不同的处理逻辑
  if (format === 'custom-field') {
    return parseCustomFieldTable(jsonData, transposed, fullText)
  } else if (format === 'organization-field') {
    return parseOrganizationFieldTable(jsonData, transposed, fullText)
  } else if (format === 'field-date') {
    return parseFieldDateTable(jsonData, transposed, fullText)
  } else {
    return parseDateFieldTable(jsonData, transposed, fullText)
  }
}

/**
 * 解析日期-字段格式的表格
 */
function parseDateFieldTable(jsonData: any[][], transposed: boolean = false, fullText?: string): ExcelData {
  // 检查表头是否包含日期信息（如 [报告期] 2025三季）
  let headerDateInfo: string | null = null
  let headerDateCanonical: string | null = null
  
  if (jsonData.length > 0) {
    for (const header of jsonData[0]) {
      const headerStr = String(header || '').trim()
      // 匹配 [报告期] 2025三季 格式
      const dateMatch = headerStr.match(/(\d{4})[^0-9]*([一二三四]+)季/)
      if (dateMatch) {
        headerDateInfo = headerStr
        const year = dateMatch[1]
        const quarter = dateMatch[2]
        const quarterMap: Record<string, number> = {
          '一': 1,
          '二': 2,
          '三': 3,
          '四': 4
        }
        const quarterNum = quarterMap[quarter] || 1
        const month = quarterNum * 3
        headerDateCanonical = `${year}-${month.toString().padStart(2, '0')}`
        break
      }
    }
  }
  
  // 如果表头包含日期信息，且没有明显的日期列，则使用表头日期
  if (headerDateCanonical && headerDateInfo) {
    // 提取字段名（排除包含日期信息的表头）
    const headers: string[] = []
    const headersCanonical: string[] = []
    
    for (let j = 0; j < jsonData[0].length; j++) {
      const header = String(jsonData[0][j] || '').trim()
      // 跳过包含日期信息的表头
      if (!header.includes('[报告期]')) {
        headers.push(header)
        headersCanonical.push(getCanonicalFieldName(header))
      }
    }
    
    // 解析数据行（跳过第一行表头）
    const rows: Array<{
      key: string
      normalizedKey: string
      date: string
      normalizedDate: string
      data: Record<string, any>
    }> = []
    
    for (let i = 1; i < jsonData.length; i++) {
      const row = jsonData[i]
      if (!row || row.length === 0) continue
      
      // 第一列是字段名
      const fieldName = String(row[0] || '').trim()
      if (!fieldName) continue
      
      const normalizedFieldName = getCanonicalFieldName(fieldName)
      const rowData: Record<string, any> = {}
      
      // 【修复】使用 headersCanonical 的长度作为循环上限，确保所有字段都能被正确存储
      let headerIndex = 0
      for (let j = 1; j < jsonData[0].length; j++) {
        if (headerIndex < headersCanonical.length) {
          // 使用标准字段名作为key
          const canonicalFieldName = headersCanonical[headerIndex] || headers[headerIndex]
          // 【修复】只有当 row[j] 存在时才使用，否则设为空字符串
          rowData[canonicalFieldName] = (j < row.length && row[j] !== undefined && row[j] !== null) ? row[j] : ''
          headerIndex++
        }
      }
      
      rows.push({
        key: fieldName,
        normalizedKey: normalizedFieldName,
        date: headerDateInfo,
        normalizedDate: headerDateCanonical,
        data: rowData
      })
    }
    
    // 检测数据单位
    const unitInfo = extractUnitInfo(jsonData, fullText)
    
    return {
      format: 'date-field',
      headers,
      headersCanonical,
      rows,
      keyColumnIndex: 0,
      transposed: false,
      unit: unitInfo.unit,
      unitSource: unitInfo.source,
      skipConversion: unitInfo.skipConversion
    }
  }
  
  // 原有的逻辑：检测日期列
  let firstRowDateCount = 0
  if (jsonData.length > 0) {
    for (let j = 0; j < jsonData[0].length; j++) {
      if (isDate(jsonData[0][j])) {
        firstRowDateCount++
      }
    }
  }
  
  // 如果第一行有多个日期，说明是"横轴字段、纵轴日期"的反转格式，需要转置
  let finalTransposed = transposed
  if (firstRowDateCount > 1 && !transposed) {
    finalTransposed = true
    jsonData = transposeArray(jsonData)
  } else {
    // 智能识别日期列
    const dateColumnIndex = detectDateColumn(jsonData)
    
    // 如果日期列不是第一列，说明可能需要转置
    // 检查日期列是否在最后一列
    const lastColIndex = jsonData[0].length - 1
    
    // 如果日期列在最后一列，且第一列包含文本（可能是字段名），则需要转置
    if (dateColumnIndex === lastColIndex) {
      // 检查第一列是否包含非日期文本
      let hasTextInFirstCol = false
      for (let i = 1; i < Math.min(jsonData.length, 5); i++) {
        if (!isDate(jsonData[i][0])) {
          hasTextInFirstCol = true
          break
        }
      }
      
      if (hasTextInFirstCol) {
        finalTransposed = true
        jsonData = transposeArray(jsonData)
      }
    }
  }
  
  // 重新识别日期列（转置后）
  const finalDateColIndex = detectDateColumn(jsonData)
  
  // 提取表头（第一行中除了日期列的其他列）
  const headers: string[] = []
  const headersCanonical: string[] = []
  
  console.log('=== 提取日期-字段格式表头 ===')
  
  for (let j = 0; j < jsonData[0].length; j++) {
    if (j !== finalDateColIndex) {
      const header = String(jsonData[0][j] || '').trim()
      const headerCanonical = getCanonicalFieldName(header)
      
      console.log(`  原始表头[${j}]: "${header}"`)
      console.log(`  标准表头[${j}]: "${headerCanonical}"`)
      
      headers.push(header)
      headersCanonical.push(headerCanonical)
    }
  }
  
  // 解析数据行
  const rows: Array<{ 
    key: string
    normalizedKey: string
    date: string
    normalizedDate: string
    data: Record<string, any>
  }> = []
  
  for (let i = 1; i < jsonData.length; i++) {
    const row = jsonData[i]
    if (!row || row.length === 0) continue
    
    const date = String(row[finalDateColIndex] || '').trim()
    if (!date) continue
    
    const normalizedDate = normalizeDate(date)
    const rowData: Record<string, any> = {}
    
    // 【修复】使用 headersCanonical 的长度作为循环上限，确保所有字段都能被正确存储
    let headerIndex = 0
    for (let j = 0; j < jsonData[0].length; j++) {
      if (j !== finalDateColIndex) {
        // 使用标准字段名作为key，确保匹配时能正确对应
        const canonicalFieldName = headersCanonical[headerIndex] || headers[headerIndex] || `Field_${headerIndex + 1}`
        // 【修复】只有当 row[j] 存在时才使用，否则设为空字符串
        rowData[canonicalFieldName] = (j < row.length && row[j] !== undefined && row[j] !== null) ? row[j] : ''
        headerIndex++
      }
    }
    
    rows.push({
      key: date,
      normalizedKey: normalizedDate,
      date,
      normalizedDate,
      data: rowData
    })
  }
  
  // 检测数据单位
  const unitInfo = extractUnitInfo(jsonData, fullText)
  
  return {
    format: 'date-field',
    headers,
    headersCanonical,
    rows,
    keyColumnIndex: finalDateColIndex,
    transposed: finalTransposed,
    unit: unitInfo.unit,
    unitSource: unitInfo.source,
    skipConversion: unitInfo.skipConversion
  }
}

/**
 * 解析机构-字段格式的表格
 */
function parseOrganizationFieldTable(jsonData: any[][], transposed: boolean = false, fullText?: string): ExcelData {
  // 检测机构列
  const orgColumnIndex = detectOrganizationColumn(jsonData, 'organization-field')
  
  // 提取表头（第一行中除了机构列的其他列）
  const headers: string[] = []
  const headersCanonical: string[] = []
  
  console.log('=== 提取机构-字段格式表头 ===')
  
  for (let j = 0; j < jsonData[0].length; j++) {
    if (j !== orgColumnIndex) {
      const header = String(jsonData[0][j] || '').trim()
      
      console.log(`  === 处理表头列 ${j} ===`)
      console.log(`  原始表头[${j}]内容长度: ${header.length}`)
      console.log(`  原始表头[${j}]字符编码: ${Array.from(header).map(c => c.charCodeAt(0)).join(' ')}`)
      console.log(`  原始表头[${j}]内容: "${header}"`)
      
      // 检测换行符
      const hasNewLine = header.includes('\n')
      const hasCarriageReturn = header.includes('\r')
      const hasLineFeed = header.includes('\u000A')
      const hasFormFeed = header.includes('\u000C')
      const hasNextLine = header.includes('\u0085')
      const hasLineSeparator = header.includes('\u2028')
      const hasParagraphSeparator = header.includes('\u2029')
      
      console.log(`  换行符检测: \\n=${hasNewLine}, \\r=${hasCarriageReturn}, LF=${hasLineFeed}, FF=${hasFormFeed}, NEL=${hasNextLine}, LS=${hasLineSeparator}, PS=${hasParagraphSeparator}`)
      
      const headerCanonical = getCanonicalFieldName(header)
      
      console.log(`  标准表头[${j}]: "${headerCanonical}"`)
      
      headers.push(header)
      headersCanonical.push(headerCanonical)
    }
  }
  
  // 解析数据行
  const rows: Array<{ 
    key: string
    normalizedKey: string
    organization: string
    data: Record<string, any>
  }> = []
  
  console.log(`  解析数据行 (总共 ${jsonData.length} 行)`)
  console.log(`  机构列索引: ${orgColumnIndex}`)
  console.log(`  【调试】表头映射:`)
  headers.forEach((h, i) => {
    console.log(`    列${i !== orgColumnIndex ? headersCanonical[i < orgColumnIndex ? i : i-1] || h : '(机构列)'}: 原始="${h}"`)
  })
  console.log(`  【调试】headersCanonical:`, headersCanonical)
  
  for (let i = 1; i < jsonData.length; i++) {
    const row = jsonData[i]
    if (!row || row.length === 0) continue
    
    const organization = String(row[orgColumnIndex] || '').trim()
    
    console.log(`  行 ${i} 原始数据:`, JSON.stringify(row))
    console.log(`  行 ${i} 机构列值: "${organization}"`)
    console.log(`  行 ${i} 列数: ${row.length}, 表头列数: ${jsonData[0].length}`)
    
    if (!organization) {
      console.log(`    跳过：机构名称为空`)
      continue
    }
    
    const normalizedOrg = organization.trim().toLowerCase()
    const rowData: Record<string, any> = {}
    
    // 【修复】使用 headersCanonical 的长度作为循环上限，确保所有字段都能被正确存储
    // 即使 row.length 小于 headersCanonical.length，也能正确映射
    let headerIndex = 0
    for (let j = 0; j < jsonData[0].length; j++) {
      if (j !== orgColumnIndex) {
        // 使用标准字段名作为key，确保匹配时能正确对应
        const canonicalFieldName = headersCanonical[headerIndex] || headers[headerIndex] || `Field_${headerIndex + 1}`
        // 【修复】只有当 row[j] 存在时才使用，否则设为空字符串
        rowData[canonicalFieldName] = (j < row.length && row[j] !== undefined && row[j] !== null) ? row[j] : ''
        headerIndex++
      }
    }
    
    console.log(`    添加机构: "${organization}"`)
    console.log(`    【调试】数据行内容:`, JSON.stringify(rowData))
    
    rows.push({
      key: organization,
      normalizedKey: normalizedOrg,
      organization,
      data: rowData
    })
  }
  
  // 检测数据单位
  const unitInfo = extractUnitInfo(jsonData, fullText)
  
  return {
    format: 'organization-field',
    headers,
    headersCanonical,
    rows,
    keyColumnIndex: orgColumnIndex,
    transposed: transposed,
    unit: unitInfo.unit,
    unitSource: unitInfo.source,
    skipConversion: unitInfo.skipConversion
  }
}

/**
 * 解析自建格式的表格
 * 自建格式特点：
 * - B列（索引1）第4行起（索引3开始）是机构名称
 * - 第3行（索引2）C列起（索引2开始）是字段名称
 */
function parseCustomFieldTable(jsonData: any[][], transposed: boolean = false, fullText?: string): ExcelData {
  console.log('\n=== parseCustomFieldTable 开始 ===')
  console.log('数据行数:', jsonData.length)
  
  if (jsonData.length < 4) {
    throw new Error('自建格式数据不足，至少需要4行数据')
  }
  
  // 提取字段名称：第3行（索引2）C列起（索引2开始）
  const fieldRow = jsonData[2]
  const headers: string[] = []
  const headersCanonical: string[] = []
  
  console.log('=== 提取自建格式字段名称 ===')
  console.log('第3行数据:', fieldRow)
  
  for (let col = 2; col < fieldRow.length; col++) {
    const fieldName = String(fieldRow[col] || '').trim()
    if (fieldName) {
      const canonicalName = getCanonicalFieldName(fieldName)
      headers.push(fieldName)
      headersCanonical.push(canonicalName)
      console.log(`  字段[${col - 2}]: "${fieldName}" -> "${canonicalName}"`)
    }
  }
  
  console.log(`共提取 ${headers.length} 个字段`)
  
  // 解析数据行：B列第4行起（索引3开始）
  const rows: Array<{ 
    key: string
    normalizedKey: string
    organization: string
    data: Record<string, any>
  }> = []
  
  console.log('=== 解析自建格式数据行 ===')
  
  for (let row = 3; row < jsonData.length; row++) {
    const rowData = jsonData[row]
    if (!rowData || rowData.length < 3) continue
    
    // B列是机构名称
    const organization = String(rowData[1] || '').trim()
    
    if (!organization) {
      console.log(`  行 ${row}: 跳过（机构名称为空）`)
      continue
    }
    
    const normalizedOrg = organization.trim().toLowerCase()
    const data: Record<string, any> = {}
    
    // 从C列开始读取数据
    for (let col = 2; col < rowData.length && col - 2 < headers.length; col++) {
      const canonicalFieldName = headersCanonical[col - 2]
      const value = rowData[col]
      data[canonicalFieldName] = (value !== undefined && value !== null) ? value : ''
    }
    
    console.log(`  行 ${row}: 机构="${organization}", 数据项=${Object.keys(data).length}`)
    
    rows.push({
      key: organization,
      normalizedKey: normalizedOrg,
      organization,
      data
    })
  }
  
  console.log(`共解析 ${rows.length} 个机构`)
  
  // 自建格式不做单位转换，数据直接使用
  const unitInfo = { unit: '亿元', source: '自建格式', skipConversion: true }
  
  return {
    format: 'custom-field',
    headers,
    headersCanonical,
    rows,
    keyColumnIndex: 1, // B列
    transposed: transposed,
    unit: unitInfo.unit,
    unitSource: unitInfo.source,
    skipConversion: unitInfo.skipConversion
  }
}

/**
 * 读取Excel文件
 * @param file 文件对象
 * @param sheetName 工作表名称（可选）
 * @param sourceType 源文件类型（'wind' 或 'custom'），用于强制指定格式
 */
export async function readExcelFile(file: File, sheetName?: string, sourceType?: 'wind' | 'custom'): Promise<ExcelData> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()

    reader.onload = (e) => {
      try {
        const data = e.target?.result
        const workbook = XLSX.read(data, { type: 'binary' })
        
        // 获取工作表名称（优先使用指定的sheetName，否则使用第一个）
        let targetSheetName = sheetName
        if (targetSheetName && !workbook.SheetNames.includes(targetSheetName)) {
          console.warn(`指定的工作表 "${targetSheetName}" 不存在，使用第一个工作表`)
          targetSheetName = undefined
        }
        const actualSheetName = targetSheetName || workbook.SheetNames[0]
        
        console.log(`读取工作表: ${actualSheetName}`)
        console.log(`可用工作表: ${workbook.SheetNames.join(', ')}`)
        
        const worksheet = workbook.Sheets[actualSheetName]
        
        // 转换为JSON数据（包含第一行和第一列）
        // 使用 raw: false 来获取格式化后的值（显示值），例如百分比会读取为 "35%" 而不是 0.35
        const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, raw: false }) as any[][]
        
        console.log('=== Excel 文件解析结果 ===')
        console.log('数据行数:', jsonData.length)
        console.log('数据内容（前10行）:')
        jsonData.slice(0, 10).forEach((row, index) => {
          console.log(`  行 ${index}:`, row)
        })
        
        const excelData = parseTableData(jsonData, false, undefined, sourceType)
        resolve(excelData)
      } catch (error) {
        reject(error)
      }
    }

    reader.onerror = (error) => {
      reject(error)
    }

    reader.readAsBinaryString(file)
  })
}

/**
 * 解析WPS文件（.wps）
 * 使用PizZip解压文件，然后提取表格数据
 */
async function parseWPSFile(arrayBuffer: ArrayBuffer, fileName: string): Promise<ExcelData> {
  try {
    console.log('=== 使用 PizZip 解析 WPS 文件 ===')
    
    // 检查文件是否是有效的ZIP格式
    // ZIP文件以"PK\x03\x04"或"PK\x05\x06"开头
    const header = new Uint8Array(arrayBuffer.slice(0, 4))
    const isValidZip = (header[0] === 0x50 && header[1] === 0x4B) && 
                       (header[2] === 0x03 || header[2] === 0x05) && 
                       (header[3] === 0x04 || header[3] === 0x06)
    
    console.log('文件头检查:', Array.from(header).map(b => b.toString(16).padStart(2, '0')).join(' '))
    console.log('是否为有效的ZIP格式:', isValidZip)
    
    if (!isValidZip) {
      throw new Error('这不是一个有效的ZIP格式的WPS文件。可能是旧版本的二进制WPS格式。请尝试将文件转换为.docx格式后重新上传。')
    }
    
    // 使用 PizZip 解压文件
    let zip: PizZip
    try {
      zip = new PizZip(arrayBuffer)
      console.log('ZIP 文件解压成功')
    } catch (zipError) {
      console.log('PizZip 解析失败，开始处理错误...')
      const errorMsg = zipError instanceof Error ? zipError.message : '未知错误'
      
      // 检查常见的 ZIP 解析错误
      if (errorMsg.includes('end of central directory') || errorMsg.includes('central directory')) {
        throw new Error(`WPS 文件格式不正确或文件已损坏。\n\n错误详情: ${errorMsg}\n\n建议:\n1. 检查文件是否完整，确保文件大小正常\n2. 使用 WPS Office 打开文件，检查是否能正常打开\n3. 选择"文件" > "另存为" > "Word文档 (*.docx)"格式后重新上传`)
      } else if (errorMsg.includes('invalid') || errorMsg.includes('not a zip')) {
        throw new Error(`这不是有效的 WPS 文件格式。\n\n错误详情: ${errorMsg}\n\n建议: 请使用 WPS Office 打开文件，然后选择"文件" > "另存为" > "Word文档 (*.docx)"格式后重新上传。`)
      } else {
        throw new Error(`解析 WPS 文件失败: ${errorMsg}\n\n建议: 请使用 WPS Office 打开文件，然后选择"文件" > "另存为" > "Word文档 (*.docx)"格式后重新上传。`)
      }
    }
    
    console.log('ZIP 文件中的文件列表:', Object.keys(zip.files).join(', '))
    
    // 尝试查找 document.xml 文件（Word/WPS 的主要文档文件）
    let documentXmlContent = ''
    
    // WPS 文件可能使用不同的路径
    const possiblePaths = [
      'word/document.xml',
      'document.xml',
      'content.xml',
      'officeDocument/content.xml',
      'docProps/app.xml'
    ]
    
    for (const path of possiblePaths) {
      if (zip.files[path]) {
        console.log(`找到文件: ${path}`)
        documentXmlContent = zip.files[path].asText()
        break
      }
    }
    
    if (!documentXmlContent) {
      console.error('未找到 document.xml 文件')
      // 列出所有可用的文件
      const allFiles = Object.keys(zip.files).filter(name => !name.endsWith('/'))
      console.log('所有可用文件:', allFiles)
      throw new Error('WPS 文件中未找到有效的文档内容')
    }
    
    console.log('document.xml 内容长度:', documentXmlContent.length)
    
    // 简单的 XML 解析，提取表格数据
    // 注意：这是一个简化的实现，可能不适用于所有 WPS 文件
    const parser = new DOMParser()
    const xmlDoc = parser.parseFromString(documentXmlContent, 'text/xml')
    
    // 查找表格元素（WPS 可能使用不同的命名空间）
    const tables = xmlDoc.getElementsByTagName('w:tbl')
    
    console.log('找到表格数量:', tables.length)
    
    if (tables.length === 0) {
      throw new Error('WPS 文件中未找到表格数据')
    }
    
    // 转换表格为 JSON 格式
    const jsonData: any[][] = []
    
    for (let i = 0; i < tables.length; i++) {
      const table = tables[i]
      const rows = table.getElementsByTagName('w:tr')
      
      console.log(`表格 ${i + 1} 有 ${rows.length} 行`)
      
      for (let j = 0; j < rows.length; j++) {
        const row = rows[j]
        const cells = row.getElementsByTagName('w:tc')
        const rowData: any[] = []
        
        for (let k = 0; k < cells.length; k++) {
          const cell = cells[k]
          // 提取单元格文本
          const textElements = cell.getElementsByTagName('w:t')
          let cellText = ''
          for (let t = 0; t < textElements.length; t++) {
            cellText += textElements[t].textContent || ''
          }
          rowData.push(cellText.trim())
        }
        
        jsonData.push(rowData)
      }
    }
    
    console.log('解析后的 JSON 数据行数:', jsonData.length)
    
    // 使用 parseTableData 函数解析数据
    const excelData = parseTableData(jsonData)
    
    return excelData
  } catch (error) {
    console.error('解析 WPS 文件失败:', error)
    throw new Error(`解析 WPS 文件失败: ${error instanceof Error ? error.message : '未知错误'}`)
  }
}

/**
 * 读取Word文件（.docx）
 * 将Word表格转换为Excel数据格式
 * @param file 文件对象
 * @param sourceType 源文件类型（'wind' 或 'custom'），用于强制指定格式
 */
export async function readWordFile(file: File, sourceType?: 'wind' | 'custom'): Promise<ExcelData> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()

    reader.onload = async (e) => {
      try {
        console.log('=== 开始解析 Word/WPS 文件 ===')
        console.log('文件名:', file.name)
        
        const fileName = file.name.toLowerCase()
        const isWPSFile = fileName.endsWith('.wps')
        
        if (isWPSFile) {
          console.log('检测到 WPS 文件，使用 PizZip 解析')
          try {
            const result = await parseWPSFile(e.target?.result as ArrayBuffer, file.name)
            resolve(result)
            return
          } catch (wpsError) {
            console.log('WPS 文件解析失败，尝试使用 mammoth 库...')
            const errorMsg = wpsError instanceof Error ? wpsError.message : '未知错误'
            
            // 检查是否是旧格式的WPS文件
            if (errorMsg.includes('不是') || errorMsg.includes('二进制') || errorMsg.includes('ZIP格式')) {
              throw new Error(`不支持的WPS文件格式：${errorMsg}\n\n建议：请使用WPS Office打开文件，然后选择"文件" > "另存为" > "Word文档 (*.docx)"格式后重新上传。`)
            }
            
            // 如果 WPS 解析失败，继续使用 mammoth 库尝试
          }
        }
        
        const arrayBuffer = e.target?.result as ArrayBuffer
        console.log('ArrayBuffer 大小:', arrayBuffer.byteLength)
        
        // 检查文件大小是否合理（至少需要几千字节）
        if (arrayBuffer.byteLength < 1000) {
          throw new Error(`文件大小异常（${arrayBuffer.byteLength} 字节），这可能是一个空文件或损坏的文件。请检查文件是否完整。`)
        }
        
        // 使用mammoth将Word转换为HTML
        let result: any
        try {
          result = await mammoth.convertToHtml({ arrayBuffer })
        } catch (mammothError) {
          console.log('mammoth 解析失败，开始处理错误...')
          const errorMsg = mammothError instanceof Error ? mammothError.message : '未知错误'
          
          // 检查常见的 ZIP/DOCX 解析错误
          if (errorMsg.includes('end of central directory') || errorMsg.includes('central directory')) {
            throw new Error(`Word 文件格式不正确或文件已损坏。\n\n错误详情: ${errorMsg}\n\n建议:\n1. 检查文件是否完整，确保文件大小正常\n2. 使用 Word 或 WPS Office 打开文件，检查是否能正常打开\n3. 选择"文件" > "另存为" > "Word文档 (*.docx)"格式后重新上传`)
          } else if (errorMsg.includes('invalid') || errorMsg.includes('not a zip') || errorMsg.includes('is this a zip file')) {
            throw new Error(`这不是有效的 Word 文件格式（.docx）。\n\n错误详情: ${errorMsg}\n\n建议: 请使用 Word 或 WPS Office 打开文件，然后选择"文件" > "另存为" > "Word文档 (*.docx)"格式后重新上传。`)
          } else {
            throw new Error(`解析 Word 文件失败: ${errorMsg}\n\n建议: 请使用 Word 或 WPS Office 打开文件，确认文件格式正确后重新上传。`)
          }
        }
        
        const html = result.value

        console.log('HTML 内容长度:', html.length)
        console.log('HTML 片段（前500字符）:', html.substring(0, 500))

        // 解析HTML
        const parser = new DOMParser()
        const doc = parser.parseFromString(html, 'text/html')
        
        // 获取完整的文本内容（用于单位声明检测）
        const fullText = doc.body.textContent || ''
        console.log('完整文本长度:', fullText.length)
        
        // 优先级 1：从整个 HTML 内容中查找单位声明（包括表格之外的内容）
        console.log('\n--- 搜索整个 HTML 中的单位声明 ---')
        let foundUnitDeclaration: string | null = null
        const unitDeclarationPattern = /(?:单位|数据单位|计量单位|数据计量单位)[：:\s=]*([万亿千]*元)/g
        let match
        while ((match = unitDeclarationPattern.exec(fullText)) !== null) {
          const unitText = match[1]
          console.log(`  找到单位声明: "${match[0]}" -> unitText="${unitText}"`)
          if (!foundUnitDeclaration) {
            foundUnitDeclaration = unitText
            console.log(`  ✅ 记录第一个单位声明: ${unitText}`)
          }
        }
        
        if (foundUnitDeclaration) {
          console.log(`\n✅ 从整个 HTML 中找到单位声明: ${foundUnitDeclaration}`)
        } else {
          console.log(`\n❌ 在整个 HTML 中未找到单位声明`)
        }

        // 解析HTML表格
        const tables = doc.querySelectorAll('table')

        console.log('找到表格数量:', tables.length)

        // 如果没有表格，使用文本解析模式
        if (tables.length === 0) {
          console.log('未找到表格，使用文本解析模式')
          console.log('完整文本内容:', fullText)
          console.log('完整文本JSON:', JSON.stringify(fullText))
          const textData = await parseWordTextContent(html, fullText)
          resolve(textData)
          return
        }

        // 自动查找包含日期的表格
        let bestTableIndex = 0
        let maxDateCount = 0
        
        console.log('\n=== 检查所有表格，查找包含日期的表格 ===')
        for (let i = 0; i < tables.length; i++) {
          const table = tables[i]
          const rows = Array.from(table.querySelectorAll('tr'))
          let dateCount = 0
          
          // 检查第一行是否包含日期
          if (rows.length > 0) {
            const cells = Array.from(rows[0].querySelectorAll('th, td'))
            for (const cell of cells) {
              const text = cell.textContent?.trim() || ''
              if (isDate(text)) {
                dateCount++
                console.log(`  表格${i} 第一行包含日期: "${text}"`)
              }
            }
          }
          
          // 检查所有单元格中的日期
          for (const row of rows) {
            const cells = Array.from(row.querySelectorAll('th, td'))
            for (const cell of cells) {
              const text = cell.textContent?.trim() || ''
              if (isDate(text)) {
                dateCount++
              }
            }
          }
          
          console.log(`  表格${i}: ${rows.length}行, ${dateCount}个日期`)
          
          if (dateCount > maxDateCount) {
            maxDateCount = dateCount
            bestTableIndex = i
          }
        }
        
        console.log(`\n✅ 选择表格${bestTableIndex}（包含${maxDateCount}个日期）`)

        // 获取最佳表格
        const table = tables[bestTableIndex]
        const rows = Array.from(table.querySelectorAll('tr'))

        console.log('表格行数:', rows.length)

        if (rows.length === 0) {
          throw new Error('表格为空')
        }

        // 解析为二维数组
        const jsonData: any[][] = []
        
        for (const row of rows) {
          const cells = Array.from(row.querySelectorAll('th, td'))
          const rowData = cells.map(cell => {
            const text = cell.textContent?.trim() || ''
            // 打印每个单元格的内容（仅第一行）
            if (jsonData.length === 0) {
              console.log(`  单元格: "${text}" (长度:${text.length}), 编码: ${Array.from(text).map(c => c.charCodeAt(0)).join(' ')}`)
            }
            return text
          })
          if (rowData.length > 0) {
            jsonData.push(rowData)
          }
        }

        console.log('=== Word 文件解析结果 ===')
        console.log('数据行数:', jsonData.length)
        console.log('数据内容（前5行）:')
        jsonData.slice(0, 5).forEach((row, index) => {
          console.log(`  行 ${index}:`, row)
        })

        const excelData = parseTableData(jsonData, false, fullText, sourceType)
        
        // 添加原始 HTML（用于文本替换模式）
        excelData.html = html
        
        console.log('=== Word 文件最终解析结果 ===')
        console.log('格式:', excelData.format)
        console.log('单位:', excelData.unit, '(来源:', excelData.unitSource, ')')
        console.log('表头:', excelData.headers)
        console.log('数据行数:', excelData.rows.length)
        
        resolve(excelData)
      } catch (error) {
        console.error('解析 Word 文件失败:', error)
        reject(error)
      }
    }

    reader.onerror = (error) => {
      console.error('读取 Word 文件失败:', error)
      reject(error)
    }

    reader.readAsArrayBuffer(file)
  })
}

/**
 * 从 Word 文本中提取字段和机构信息（不依赖表格）
 * 用于文本替换模式：目标文件是纯文本格式，只包含机构和字段名称
 */
async function parseWordTextContent(
  html: string,
  fullText: string
): Promise<ExcelData> {
  console.log('=== 解析 Word 文本内容（无表格） ===')
  console.log('HTML 长度:', html.length)
  console.log('文本长度:', fullText.length)
  console.log('完整文本:', JSON.stringify(fullText))
  console.log('HTML 完整内容:', html)
  
  // 导入工具
  const { isOrganizationName } = await import('./table-format-detector')
  const { getCanonicalFieldName } = await import('./economic-synonyms')
  
  // 测试机构名称识别
  console.log('\n=== 测试机构名称识别 ===')
  const testOrg = '浙江萧山农村商业银行股份有限公司'
  console.log(`测试: "${testOrg}"`)
  console.log(`结果:`, isOrganizationName(testOrg))
  
  // 测试字段名称识别
  console.log('\n=== 测试字段名称识别 ===')
  const testField1 = '资产总额'
  console.log(`测试: "${testField1}"`)
  console.log(`结果:`, getCanonicalFieldName(testField1))
  const testField2 = '总负债'
  console.log(`测试: "${testField2}"`)
  console.log(`结果:`, getCanonicalFieldName(testField2))
  
  // 方法1: 使用 DOMParser 解析
  const parser = new DOMParser()
  const doc = parser.parseFromString(html, 'text/html')
  
  // 提取段落文本（Word文档通常使用p标签分隔段落）
  const paragraphs = Array.from(doc.querySelectorAll('p'))
  const lines: string[] = []
  
  console.log('\n=== 方法1: DOMParser 解析 ===')
  console.log('提取段落数:', paragraphs.length)
  
  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i]
    const rawText = p.textContent
    const trimmedText = rawText?.trim()
    
    console.log(`  段落 ${i}:`)
    console.log(`    原始文本: "${rawText}" (长度: ${rawText?.length || 0})`)
    console.log(`    去空格后: "${trimmedText}" (长度: ${trimmedText?.length || 0})`)
    console.log(`    HTML: ${p.outerHTML.substring(0, 100)}`)
    
    if (trimmedText && trimmedText.length > 0) {
      lines.push(trimmedText)
    }
  }
  
  console.log('方法1提取的行数:', lines.length)
  
  // 方法2: 如果DOMParser失败，使用正则表达式
  if (lines.length === 0) {
    console.log('\n=== 方法2: 正则表达式提取 <p> 标签内容 ===')
    const pTagRegex = /<p[^>]*>(.*?)<\/p>/gi
    let match
    let matchCount = 0
    while ((match = pTagRegex.exec(html)) !== null) {
      matchCount++
      const innerHTML = match[1]
      const text = innerHTML.replace(/<[^>]*>/g, '').trim() // 去除内部 HTML 标签
      console.log(`  匹配 ${matchCount}:`)
      console.log(`    完整匹配: ${match[0].substring(0, 100)}`)
      console.log(`    内部HTML: "${innerHTML}"`)
      console.log(`    提取的文本: "${text}" (长度: ${text.length})`)
      
      if (text && text.length > 0) {
        lines.push(text)
      }
    }
    console.log(`正则表达式提取: 找到 ${matchCount} 个匹配，提取 ${lines.length} 行`)
  }
  
  // 方法3: 如果还是失败，尝试从fullText分割（按换行符）
  if (lines.length === 0) {
    console.log('\n=== 方法3: 从 fullText 分割 ===')
    console.log('fullText 内容:', JSON.stringify(fullText))
    
    // 尝试各种换行符分割
    const allBreaks = ['\n', '\r', '\r\n', '\u000A', '\u000D', '\u0085', '\u2028', '\u2029']
    let bestSplit = fullText
    
    for (const breakChar of allBreaks) {
      if (fullText.includes(breakChar)) {
        console.log(`  检测到换行符: "${breakChar}" (编码: ${breakChar.charCodeAt(0)})`)
        bestSplit = breakChar
        break
      }
    }
    
    const splitLines = fullText.split(bestSplit).map(line => line.trim()).filter(line => line.length > 0)
    console.log(`  使用换行符 "${bestSplit}" 分割，得到 ${splitLines.length} 行`)
    splitLines.forEach((line, i) => console.log(`    行 ${i}: "${line}"`))
    
    lines.push(...splitLines)
  }
  
  console.log('\n=== 最终提取的行 ===')
  console.log('总行数:', lines.length)
  console.log('所有行:', lines)
  
  // 收集机构名称和字段名称
  const organizations: string[] = []
  const organizationSet = new Set<string>()
  const economicFields: string[] = []
  const fieldSet = new Set<string>()
  
  // 首先识别机构名称
  for (const line of lines) {
    // 【修复】检查这一行是否包含机构名称（即使后面还有其他文字）
    // 情况1: 整行是机构名称（如"中国民生银行股份有限公司"）
    // 情况2: 行中包含机构名称（如"上海国际信托有限公司授信调查报告"）
    
    let orgName: string | null = null
    
    // 先检查整行是否是机构名称
    if (isOrganizationName(line)) {
      orgName = line
    } else {
      // 【新增】尝试从行中提取机构名称（查找机构后缀）
      const organizationSuffixes = ['股份有限公司', '有限公司', '有限责任公司', '银行', '证券', '信托', '资管', '保险']
      
      for (const suffix of organizationSuffixes) {
        const index = line.indexOf(suffix)
        if (index !== -1) {
          // 提取从开头到后缀结束的部分作为机构名称
          const potentialOrgName = line.substring(0, index + suffix.length).trim()
          
          // 验证提取的部分是否是有效的机构名称
          if (isOrganizationName(potentialOrgName)) {
            orgName = potentialOrgName
            console.log(`  从混合行提取机构名称: "${orgName}" (原始: "${line}")`)
            break
          }
        }
      }
    }
    
    if (orgName) {
      // 检查这一行是否包含经济术语（即混合行）
      const canonical = getCanonicalFieldName(line)
      
      // 如果这行既是机构名称又包含经济术语，需要拆分
      if (canonical && canonical !== line) {
        console.log(`  发现混合行: "${line}"`)
        
        // 【使用上面已提取的 orgName】
        if (orgName && !organizationSet.has(orgName)) {
          organizationSet.add(orgName)
          organizations.push(orgName)
          console.log(`    ✅ 添加机构名称: "${orgName}"`)
        }
        
        // 计算机构名称在行中的结束位置
        const orgNameEndIndex = line.indexOf(orgName) + orgName.length
        
        // 剩余部分作为字段名称
        const remainingText = line.substring(orgNameEndIndex).trim()
        console.log(`    剩余文本: "${remainingText}"`)
        
        if (remainingText) {
          // 提取核心字段名（处理换行和括号内的元数据）
          const fieldCanonical = getCanonicalFieldName(remainingText)
          console.log(`    标准字段名: "${fieldCanonical}"`)
          
          // 如果能识别为字段，保存原始字段名
          if (fieldCanonical && fieldCanonical !== remainingText && fieldCanonical !== '') {
            if (!fieldSet.has(fieldCanonical)) {
              fieldSet.add(fieldCanonical)
              economicFields.push(remainingText)
              console.log(`    ✅ 提取字段名称: "${remainingText}" (标准: "${fieldCanonical}")`)
            } else {
              console.log(`    字段名称已存在，跳过: "${fieldCanonical}"`)
            }
          } else {
            // 如果剩余部分无法识别为字段，尝试进一步拆分
            console.log(`    无法直接识别，尝试拆分...`)
            const parts = remainingText.split(/(资产|负债|收入|利润|费用)/)
            let currentField = ''
            for (let i = 0; i < parts.length; i++) {
              const part = parts[i].trim()
              if (!part) continue
              if (part.match(/^(资产|负债|收入|利润|费用)$/)) {
                if (currentField) {
                  const combinedField = currentField + part
                  const fieldCanonical2 = getCanonicalFieldName(combinedField)
                  if (fieldCanonical2 && fieldCanonical2 !== '') {
                    if (!fieldSet.has(fieldCanonical2)) {
                      fieldSet.add(fieldCanonical2)
                      economicFields.push(combinedField)
                      console.log(`    ✅ 拆分提取字段名称: "${combinedField}" (标准: "${fieldCanonical2}")`)
                    }
                    currentField = ''
                  }
                } else {
                  currentField = part
                }
              } else {
                currentField += part
              }
            }
            if (currentField) {
              const fieldCanonical3 = getCanonicalFieldName(currentField)
              if (fieldCanonical3 && fieldCanonical3 !== '' && !fieldSet.has(fieldCanonical3)) {
                fieldSet.add(fieldCanonical3)
                economicFields.push(currentField)
                console.log(`    ✅ 剩余提取字段名称: "${currentField}" (标准: "${fieldCanonical3}")`)
              }
            }
          }
        }
      } else {
        // 纯机构名称（行和机构名称相同，或行就是机构名称）
        if (!organizationSet.has(orgName)) {
          organizationSet.add(orgName)
          organizations.push(orgName)
          console.log(`  ✅ 纯机构名称: "${orgName}"`)
        }
      }
    } else {
      // 【新增】检查是否是经济术语（字段名称）
      const canonical = getCanonicalFieldName(line)
      console.log(`  检查是否为字段名称: "${line}"`)
      console.log(`    标准字段名: "${canonical}"`)
      
      // 判断是否为经济术语：
      // 1. canonical 与 line 不同（说明进行了同义词匹配）
      // 2. 或者 canonical 在经济术语白名单中
      const isSynonymMatch = canonical && canonical !== line
      
      // 定义经济术语白名单（核心经济术语）
      const economicTerms = [
        '资产总额', '负债总额', '所有者权益',
        '营业收入', '营业成本', '营业利润', '净利润',
        '贷款总额', '存款总额', '成本收入比', '不良贷款率',
        // 【新增】工商信息字段（使用标准化后的名称）
        '股本', '法定代表人', '注册地址', '成立日期', '营业期限', '经营范围'
      ]
      
      const isInWhitelist = canonical && economicTerms.includes(canonical)
      const isEconomicTerm = isSynonymMatch || isInWhitelist
      
      console.log(`    是否同义词匹配: ${isSynonymMatch}`)
      console.log(`    是否在白名单中: ${isInWhitelist}`)
      console.log(`    是否经济术语: ${isEconomicTerm}`)
      
      if (isEconomicTerm) {
        if (!fieldSet.has(canonical)) {
          fieldSet.add(canonical)
          
          // 提取冒号前的内容作为字段名（同时支持中文冒号和英文冒号）
          // 如 "总负债:44" -> "总负债"，"资产总额：333" -> "资产总额"
          const colonIndex = line.indexOf(':')
          const chineseColonIndex = line.indexOf('：')
          const actualColonIndex = colonIndex !== -1 ? colonIndex : chineseColonIndex
          const fieldName = actualColonIndex !== -1 ? line.substring(0, actualColonIndex).trim() : line
          
          economicFields.push(fieldName)
          console.log(`  ✅ 字段名称: "${fieldName}" (标准: "${canonical}")`)
          if (fieldName !== line) {
            console.log(`    (原始: "${line}")`)
          }
        } else {
          console.log(`  ⏭️  字段名称已存在，跳过: "${canonical}"`)
        }
      } else {
        console.log(`  ❌ 不是经济术语，跳过`)
      }
    }
  }
  
  console.log('找到的机构名称:', organizations)
  console.log('找到的字段名称:', economicFields)
  
  // 构造模拟的表格数据
  const rows: Array<{ 
    key: string
    normalizedKey: string
    organization: string
    data: Record<string, any>
  }> = []
  
  for (const org of organizations) {
    rows.push({
      key: org,
      normalizedKey: org,
      organization: org,
      data: {} // 初始数据为空
    })
  }
  
  console.log('构造的行数:', rows.length)
  
  // 检测单位
  const unitInfo = extractUnitInfo([], fullText)
  
  const result: ExcelData = {
    format: 'organization-field-text',
    headers: economicFields,
    headersCanonical: economicFields.map(f => getCanonicalFieldName(f)),
    rows,
    keyColumnIndex: 0,
    transposed: false,
    unit: unitInfo.unit,
    unitSource: unitInfo.source,
    skipConversion: unitInfo.skipConversion,
    html: html // 保存原始 HTML 用于文本替换
  }
  
  console.log('=== Word 文本解析结果 ===')
  console.log('格式:', result.format)
  console.log('机构数:', result.rows.length)
  console.log('字段数:', result.headers.length)
  console.log('字段列表:', result.headers)
  console.log('单位:', result.unit, '(来源:', result.unitSource, ')')
  
  return result
}

/**
 * 读取文件（自动识别Excel、Word或WPS）
 * @param file 文件对象
 * @param sourceType 源文件类型（'wind' 或 'custom'），用于强制指定格式
 */
export async function readFile(file: File, sourceType?: 'wind' | 'custom'): Promise<ExcelData> {
  const fileName = file.name.toLowerCase()
  
  // 支持 Excel 和 WPS 表格格式
  if (fileName.endsWith('.xlsx') || fileName.endsWith('.xls') || fileName.endsWith('.et')) {
    return readExcelFile(file, undefined, sourceType)
  } 
  // 支持 Word 和 WPS 文档格式
  else if (fileName.endsWith('.docx') || fileName.endsWith('.wps')) {
    return readWordFile(file, sourceType)
  } else {
    throw new Error('不支持的文件格式，仅支持 .xlsx, .xls, .et, .docx, .wps')
  }
}

/**
 * 模糊匹配字段
 * 使用标准名称匹配，失败后使用相似度匹配
 */
function fuzzyMatchField(
  sourceField: string,
  sourceCanonical: string,
  targetFields: string[],
  targetCanonicals: string[],
  threshold: number = 0.6
): number | null {
  console.log(`\n  === fuzzyMatchField 开始 ===`)
  console.log(`  源字段(原始): "${sourceField}"`)
  console.log(`  源字段(标准): "${sourceCanonical}"`)
  console.log(`  目标字段列表(原始):`, targetFields)
  console.log(`  目标字段列表(标准):`, targetCanonicals)
  
  // 【核心规则】只要B文件中有与A文件相同的字段字样，就认为匹配成功
  
  // 1. 优先尝试精确匹配原始字段名称（相同字样 = 匹配成功）
  for (let i = 0; i < targetFields.length; i++) {
    const targetField = targetFields[i]
    console.log(`  [步骤1] 检查原始名称精确匹配: "${sourceField}" vs "${targetField}"`)
    if (targetField === sourceField) {
      console.log(`  ✅ 原始名称精确匹配成功！索引: ${i}`)
      return i
    }
  }
  
  // 2. 尝试标准名称精确匹配
  for (let i = 0; i < targetCanonicals.length; i++) {
    const targetCanonical = targetCanonicals[i]
    console.log(`  [步骤2] 检查标准名称匹配: "${sourceCanonical}" vs "${targetCanonical}"`)
    if (targetCanonical === sourceCanonical) {
      console.log(`  ✅ 标准名称匹配成功！索引: ${i}`)
      return i
    }
  }
  
  // 3. 子串匹配：检查源字段是否是目标字段的子串，或反之（相同字样包含关系）
  for (let i = 0; i < targetFields.length; i++) {
    const targetField = targetFields[i]
    
    // 检查源字段是否包含目标字段的核心词，或反之
    // 例如："总资产" 可以匹配 "总资产合计" 或 "流动总资产"
    // 【修复】对于资本充足率相关字段，需要更严格的匹配，避免混淆
    const isCapitalField = sourceField.includes('资本充足率') || targetField.includes('资本充足率')
    
    if (sourceField.includes(targetField) || targetField.includes(sourceField)) {
      // 如果长度差异太大，不认为是匹配
      const lengthRatio = Math.min(sourceField.length, targetField.length) / Math.max(sourceField.length, targetField.length)
      
      // 【修复】对于资本充足率字段，要求更高的长度匹配度
      const minRatio = isCapitalField ? 0.8 : 0.3
      
      if (lengthRatio > minRatio) {
        console.log(`  ✅ 子串匹配成功: "${sourceField}" 匹配 "${targetField}" (长度比: ${lengthRatio.toFixed(2)})`)
        return i
      } else if (isCapitalField) {
        console.log(`  ❌ 资本充足率字段长度比不足: ${lengthRatio.toFixed(2)} < ${minRatio}`)
      }
    }
    
    // 检查标准名称的子串匹配
    if (sourceCanonical && targetCanonicals[i]) {
      const targetCanonical = targetCanonicals[i]
      // 【修复】对于资本充足率相关字段，需要更严格的匹配
      const isCapitalFieldCanonical = sourceCanonical.includes('资本充足率') || targetCanonical.includes('资本充足率')
      
      if (sourceCanonical.includes(targetCanonical) || targetCanonical.includes(sourceCanonical)) {
        const lengthRatio = Math.min(sourceCanonical.length, targetCanonical.length) / Math.max(sourceCanonical.length, targetCanonical.length)
        // 【修复】对于资本充足率字段，要求更高的长度匹配度
        const minRatio = isCapitalFieldCanonical ? 0.8 : 0.3
        
        if (lengthRatio > minRatio) {
          console.log(`  ✅ 标准名称子串匹配: "${sourceCanonical}" 匹配 "${targetCanonical}" (长度比: ${lengthRatio.toFixed(2)})`)
          return i
        } else if (isCapitalFieldCanonical) {
          console.log(`  ❌ 资本充足率标准字段长度比不足: ${lengthRatio.toFixed(2)} < ${minRatio}`)
        }
      }
    }
  }
  
  // 4. 使用相似度匹配
  let bestMatch = -1
  let bestScore = threshold
  
  for (let i = 0; i < targetFields.length; i++) {
    const similarity = calculateFieldSimilarity(sourceField, targetFields[i])
    if (similarity > bestScore) {
      bestScore = similarity
      bestMatch = i
    }
  }
  
  return bestMatch >= 0 ? bestMatch : null
}

/**
 * 匹配源文件和目标文件的数据
 * 支持多种格式：date-field、organization-field、custom-field
 */
export function matchAndFillData(
  sourceData: ExcelData,
  targetData: ExcelData
): MatchResult {
  console.log('\n========== matchAndFillData 开始 ==========')
  console.log('源文件格式:', sourceData.format)
  console.log('目标文件格式:', targetData.format)
  console.log('源文件表头(原始):', sourceData.headers)
  console.log('源文件表头(标准):', sourceData.headersCanonical)
  console.log('目标文件表头(原始):', targetData.headers)
  console.log('目标文件表头(标准):', targetData.headersCanonical)
  console.log('源文件行数:', sourceData.rows.length)
  console.log('目标文件行数:', targetData.rows.length)
  console.log('=============================================\n')
  
  // 支持跨格式匹配：date-field 到 field-date
  if (sourceData.format === 'date-field' && targetData.format === 'field-date') {
    console.log('执行跨格式匹配: date-field -> field-date')
    return matchDateFieldToFieldDate(sourceData, targetData)
  }
  
  // 支持跨格式匹配：field-date 到 date-field（反向匹配）
  if (sourceData.format === 'field-date' && targetData.format === 'date-field') {
    console.log('执行跨格式匹配: field-date -> date-field')
    return matchDateFieldToFieldDate(sourceData, targetData)
  }
  
  // 支持跨格式匹配：organization-field 到 organization-field-text（文本替换模式）
  if (sourceData.format === 'organization-field' && targetData.format === 'organization-field-text') {
    console.log('执行跨格式匹配: organization-field -> organization-field-text')
    return matchOrganizationFieldToTextData(sourceData, targetData)
  }
  
  // 支持自建格式匹配到 organization-field 目标文件
  if (sourceData.format === 'custom-field' && (targetData.format === 'organization-field' || targetData.format === 'organization-field-text')) {
    console.log('执行跨格式匹配: custom-field -> organization-field')
    return matchCustomFieldData(sourceData, targetData)
  }
  
  // 检查源文件和目标文件的格式是否匹配
  if (sourceData.format !== targetData.format) {
    const errorMsg = `源文件和目标文件的表格格式不匹配：源文件=${sourceData.format}, 目标文件=${targetData.format}`
    console.error(errorMsg)
    throw new Error(errorMsg)
  }
  
  console.log('执行同格式匹配:', sourceData.format)
  
  // 根据格式选择匹配逻辑
  if (sourceData.format === 'organization-field') {
    return matchOrganizationFieldData(sourceData, targetData)
  } else if (sourceData.format === 'organization-field-text') {
    return matchOrganizationFieldToTextData(sourceData, targetData)
  } else if (sourceData.format === 'custom-field') {
    return matchCustomFieldData(sourceData, targetData)
  } else {
    return matchDateFieldData(sourceData, targetData)
  }
}

/**
 * 匹配日期-字段格式的数据
 */
function matchDateFieldData(
  sourceData: ExcelData,
  targetData: ExcelData
): MatchResult {
  console.log('\n========== matchDateFieldData 开始 ==========')
  console.log('源文件格式:', sourceData.format)
  console.log('目标文件格式:', targetData.format)
  console.log('源文件表头(原始):', sourceData.headers)
  console.log('源文件表头(标准):', sourceData.headersCanonical)
  console.log('目标文件表头(原始):', targetData.headers)
  console.log('目标文件表头(标准):', targetData.headersCanonical)
  console.log('=============================================\n')
  
  // 创建标准化日期到索引的映射（用于目标文件）
  const targetDateMap = new Map<string, number>()
  targetData.rows.forEach((row, index) => {
    if (row.normalizedDate) {
      targetDateMap.set(row.normalizedDate, index)
    }
  })

  // 匹配到的字段和日期
  const matchedFields: Array<{ source: string; target: string }> = []
  const matchedDates: string[] = []
  
  // 记录已匹配的目标字段索引，避免重复匹配
  const matchedTargetFieldIndices = new Set<number>()

  // 【关键】根据格式选择正确的匹配逻辑
  if (sourceData.format === 'field-date' && targetData.format === 'field-date') {
    // field-date 格式：匹配 rows（字段）而不是 headers（日期）
    console.log('\n  === 开始匹配字段（field-date 格式）===')
    sourceData.rows.forEach((sourceRow, sourceIndex) => {
      const sourceField = sourceRow.key
      const sourceCanonical = sourceRow.normalizedKey
      
      console.log(`\n  [匹配源字段 ${sourceIndex}] 原始: "${sourceField}", 标准: "${sourceCanonical}"`)
      
      // 模糊匹配
      const targetIndex = fuzzyMatchField(
        sourceField,
        sourceCanonical,
        targetData.rows.map(r => r.key),
        targetData.rows.map(r => r.normalizedKey)
      )
      
      console.log(`  [匹配结果] targetIndex: ${targetIndex}`)
      
      if (targetIndex !== null && !matchedTargetFieldIndices.has(targetIndex)) {
        matchedFields.push({
          source: sourceCanonical,
          target: targetData.rows[targetIndex].normalizedKey
        })
        matchedTargetFieldIndices.add(targetIndex)
        console.log(`  ✅ 字段匹配成功！`)
      } else if (targetIndex !== null && matchedTargetFieldIndices.has(targetIndex)) {
        console.log(`  ⚠️ 字段已匹配过，跳过`)
      } else {
        console.log(`  ❌ 字段未匹配`)
      }
    })
    
    // 匹配日期（headers）
    console.log('\n  === 开始匹配日期 ===')
    sourceData.headers.forEach((sourceDate, sourceIndex) => {
      const sourceDateCanonical = sourceData.headersCanonical[sourceIndex]
      
      console.log(`  源日期: "${sourceDate}" -> "${sourceDateCanonical}"`)
      
      // 在目标文件中查找相同的日期
      const targetIndex = targetData.headersCanonical.findIndex(
        targetDateCanonical => targetDateCanonical === sourceDateCanonical
      )
      
      if (targetIndex !== -1) {
        matchedDates.push(targetData.headers[targetIndex])
        console.log(`  ✅ 日期匹配成功: "${sourceDate}" -> "${targetData.headers[targetIndex]}"`)
      } else {
        console.log(`  ❌ 日期未匹配: "${sourceDate}"`)
      }
    })
  } else {
    // date-field 格式：匹配 headers（字段）
    console.log('\n  === 开始匹配字段（date-field 格式）===')
    sourceData.headers.forEach((sourceField, sourceIndex) => {
      const sourceCanonical = sourceData.headersCanonical[sourceIndex]
      
      console.log(`\n  [匹配源字段 ${sourceIndex}] 原始: "${sourceField}", 标准: "${sourceCanonical}"`)
      
      // 模糊匹配
      const targetIndex = fuzzyMatchField(
        sourceField,
        sourceCanonical,
        targetData.headers,
        targetData.headersCanonical
      )
      
      console.log(`  [匹配结果] targetIndex: ${targetIndex}`)
      
      if (targetIndex !== null && !matchedTargetFieldIndices.has(targetIndex)) {
        matchedFields.push({
          source: sourceCanonical, // 使用标准字段名
          target: targetData.headersCanonical[targetIndex] // 使用标准字段名
        })
        matchedTargetFieldIndices.add(targetIndex)
        console.log(`  ✅ 字段匹配成功！`)
      } else if (targetIndex !== null && matchedTargetFieldIndices.has(targetIndex)) {
        console.log(`  ⚠️ 字段已匹配过，跳过`)
      } else {
        console.log(`  ❌ 字段未匹配`)
      }
    })

    // 找出共同日期（使用标准化日期匹配）
    sourceData.rows.forEach(row => {
      if (row.normalizedDate && targetDateMap.has(row.normalizedDate)) {
        matchedDates.push(row.date || '')
      }
    })
  }

  // 创建填充后的数据
  const filledData: any[][] = []
  
  // 【关键】根据格式选择正确的填充逻辑
  if (sourceData.format === 'field-date' && targetData.format === 'field-date') {
    // field-date 格式：第一列是字段名，其他列是日期
    const firstRow = ['字段', ...targetData.headers]
    filledData.push(firstRow)

    // 填充数据行（每个字段占一行）
    targetData.rows.forEach((targetRow) => {
      const rowData: any[] = [targetRow.key || '']

      // 查找源文件中匹配的字段
      const matchedField = matchedFields.find(f => f.target === targetRow.normalizedKey)

      targetData.headers.forEach((targetDate, targetIndex) => {
        const targetDateCanonical = targetData.headersCanonical[targetIndex]
        
        if (matchedField) {
          // 查找源文件中匹配的行
          const sourceRow = sourceData.rows.find(r => r.normalizedKey === matchedField.source)
          
          // 【关键】查找源文件中匹配的日期列
          // 注意：需要使用原始日期名作为key来查找数据
          let sourceDateKey: string | null = null
          let sourceDateCanonical: string | null = null
          
          // 首先尝试精确匹配
          for (let i = 0; i < sourceData.headers.length; i++) {
            if (sourceData.headersCanonical[i] === targetDateCanonical) {
              // 【修复】使用原始日期名作为key（因为data对象中存储的是原始日期名）
              sourceDateKey = sourceData.headers[i]
              sourceDateCanonical = sourceData.headersCanonical[i]
              break
            }
          }
          
          // 如果精确匹配失败，尝试使用年份-月份前缀匹配
          // 这可以处理 "2024-10" 和 "2024-10-01" 之间的匹配
          if (!sourceDateKey && targetDateCanonical) {
            const targetYearMonth = targetDateCanonical.substring(0, 7) // 获取 "2024-10" 部分
            for (let i = 0; i < sourceData.headers.length; i++) {
              const sourceYearMonth = sourceData.headersCanonical[i]?.substring(0, 7)
              if (sourceYearMonth === targetYearMonth) {
                sourceDateKey = sourceData.headers[i]
                sourceDateCanonical = sourceData.headersCanonical[i]
                console.log(`  [填充] 使用年份-月份前缀匹配: "${targetDateCanonical}" ≈ "${sourceData.headersCanonical[i]}"`)
                break
              }
            }
          }
          
          console.log(`  [填充] 字段="${targetRow.key}", 目标日期="${targetDate}" (标准化="${targetDateCanonical}")`)
          console.log(`  [填充] 源字段="${matchedField.source}", 源日期Key="${sourceDateKey}" (标准化="${sourceDateCanonical}")`)
          
          // 尝试查找数据：先尝试使用原始日期名，如果不存在则尝试使用标准日期名
          let sourceValue: any = undefined
          if (sourceRow && sourceDateKey) {
            sourceValue = sourceRow.data[sourceDateKey]
            console.log(`  [填充] 使用原始日期名查找，结果="${sourceValue}"`)
          }
          
          // 如果使用原始日期名没找到，尝试使用标准日期名
          if (sourceRow && sourceValue === undefined && sourceDateCanonical) {
            sourceValue = sourceRow.data[sourceDateCanonical]
            console.log(`  [填充] 使用标准日期名查找，结果="${sourceValue}"`)
          }
          
          // 处理填充逻辑
          if (sourceRow && sourceValue !== undefined && sourceValue !== '') {
            // 从源文件获取原始数据
            const sourceValueStr = String(sourceValue)
            
            console.log(`  [填充] 源值="${sourceValue}"`)
            
            // 检查是否是百分比
            if (sourceValueStr.includes('%')) {
              rowData.push(sourceValue)
            } else {
              // 尝试解析为数值
              const numericValue = parseNumber(sourceValueStr)
              
              if (!isNaN(numericValue)) {
                // 检查是否需要单位转换
                let convertedValue: number
                if (sourceData.skipConversion) {
                  convertedValue = numericValue
                } else {
                  // 转换为"亿元"
                  convertedValue = convertToBillionYuan(numericValue, sourceData.unit)
                }
                // 格式化为2位小数
                sourceValue = formatNumber(convertedValue, 2)
              }
              
              rowData.push(sourceValue)
              console.log(`  [填充] 填充值="${sourceValue}"`)
            }
          } else {
            // 保持目标文件的原有数据
            rowData.push(targetRow.data[targetDate] || '')
            console.log(`  [填充] 未找到源数据，保持原值="${targetRow.data[targetDate] || ''}"`)
          }
        } else {
          // 没有匹配的字段，保持目标文件的原有数据
          rowData.push(targetRow.data[targetDate] || '')
          console.log(`  [填充] 字段未匹配，保持原值="${targetRow.data[targetDate] || ''}"`)
        }
      })

      filledData.push(rowData)
    })
  } else {
    // date-field 格式：第一列是日期，其他列是字段
    const firstRow = ['日期', ...targetData.headers]
    filledData.push(firstRow)

    // 填充数据行
    targetData.rows.forEach((targetRow) => {
      const rowData: any[] = [targetRow.date || '']

      targetData.headers.forEach((targetField, targetIndex) => {
        // 获取目标字段的标准名称
        const targetCanonical = targetData.headersCanonical[targetIndex]
        
        // 查找源文件中匹配的字段（使用标准字段名）
        const matchedField = matchedFields.find(f => f.target === targetCanonical)
        
        if (matchedField && targetRow.normalizedDate) {
          // 找到源文件中对应的行（使用标准化日期匹配）
          const sourceRow = sourceData.rows.find(r => r.normalizedDate === targetRow.normalizedDate)
          
          if (sourceRow && sourceRow.data[matchedField.source] !== undefined && sourceRow.data[matchedField.source] !== '') {
            // 从源文件获取原始数据
            let sourceValue = sourceRow.data[matchedField.source]
            const sourceValueStr = String(sourceValue)
            
            // 【修改】根据字段名判断是否包含百分号，而不是根据值
            const sourceFieldName = sourceData.headers[sourceData.headersCanonical.indexOf(matchedField.source)] || ''
            const isPercentageField = sourceFieldName.includes('%') || matchedField.source.includes('%')
            
            if (isPercentageField) {
              // 百分比字段保留两位小数，不做单位转换
              const numericValue = parseNumber(sourceValueStr)
              if (!isNaN(numericValue)) {
                sourceValue = numericValue.toFixed(2)
              }
              rowData.push(sourceValue)
              console.log(`  [填充] 百分比字段保留两位小数: ${sourceFieldName} = ${sourceValue}`)
            } else {
              // 尝试解析为数值
              const numericValue = parseNumber(sourceValueStr)
              
              if (!isNaN(numericValue)) {
                // 检查是否需要单位转换
                let convertedValue: number
                if (sourceData.skipConversion) {
                  convertedValue = numericValue
                } else {
                  // 转换为"亿元"
                  convertedValue = convertToBillionYuan(numericValue, sourceData.unit)
                }
                // 格式化为2位小数
                sourceValue = formatNumber(convertedValue, 2)
              }
              
              rowData.push(sourceValue)
            }
          } else {
            // 保持目标文件的原有数据（使用标准字段名）
            const originalValue = targetRow.data[targetCanonical] !== undefined ? targetRow.data[targetCanonical] : ''
            rowData.push(originalValue)
          }
        } else {
          // 没有匹配的字段，保持目标文件的原有数据（使用标准字段名）
          const originalValue = targetRow.data[targetCanonical] !== undefined ? targetRow.data[targetCanonical] : ''
          rowData.push(originalValue)
        }
      })

      filledData.push(rowData)
    })
  }

  // 统计填充的单元格数量
  let filledCells = 0
  if (sourceData.format === 'field-date' && targetData.format === 'field-date') {
    // field-date 格式统计
    targetData.rows.forEach(targetRow => {
      const matchedField = matchedFields.find(f => f.target === targetRow.normalizedKey)
      if (matchedField) {
        const sourceRow = sourceData.rows.find(r => r.normalizedKey === matchedField.source)
        if (sourceRow) {
          targetData.headers.forEach(targetDate => {
            // 查找源文件中匹配的日期列
            const targetDateCanonical = targetData.headersCanonical[targetData.headers.indexOf(targetDate)]
            let sourceDateKey: string | null = null
            
            // 首先尝试精确匹配
            for (let i = 0; i < sourceData.headers.length; i++) {
              if (sourceData.headersCanonical[i] === targetDateCanonical) {
                // 【修复】使用标准字段名作为key
                sourceDateKey = sourceData.headersCanonical[i]
                break
              }
            }
            
            // 如果精确匹配失败，尝试使用年份-月份前缀匹配
            if (!sourceDateKey && targetDateCanonical) {
              const targetYearMonth = targetDateCanonical.substring(0, 7)
              for (let i = 0; i < sourceData.headers.length; i++) {
                const sourceYearMonth = sourceData.headersCanonical[i]?.substring(0, 7)
                if (sourceYearMonth === targetYearMonth) {
                  sourceDateKey = sourceData.headersCanonical[i]
                  break
                }
              }
            }
            
            if (sourceDateKey && sourceRow.data[sourceDateKey] !== undefined && sourceRow.data[sourceDateKey] !== '') {
              filledCells++
            }
          })
        }
      }
    })
  } else {
    // date-field 格式统计
    targetData.rows.forEach(targetRow => {
      const sourceRow = sourceData.rows.find(r => r.normalizedDate === targetRow.normalizedDate)
      if (sourceRow) {
        matchedFields.forEach(matchedField => {
          if (sourceRow.data[matchedField.source] !== undefined && sourceRow.data[matchedField.source] !== '') {
            filledCells++
          }
        })
      }
    })
  }

  return {
    sourceData,
    targetData,
    filledData,
    matchedFields,
    matchedFieldNames: matchedFields.map(f => `${f.source} → ${f.target}`),
    matchedDates,
    matchedOrganizations: [],
    unitConversion: {
      enabled: needsConversion(sourceData.unit, targetData.unit) || sourceData.unit !== '亿元',
      sourceUnit: sourceData.unit,
      targetUnit: targetData.unit,
      outputUnit: '亿元'
    },
    stats: {
      totalFields: targetData.headers.length,
      matchedFields: matchedFields.length,
      totalDates: targetData.rows.length,
      matchedDates: matchedDates.length,
      filledCells
    }
  }
}

/**
 * 匹配机构-字段格式的数据
 */
function matchOrganizationFieldData(
  sourceData: ExcelData,
  targetData: ExcelData
): MatchResult {
  console.log('\n=== 匹配机构-字段格式的数据 ===')
  console.log('源文件:')
  console.log('  机构数:', sourceData.rows.length)
  console.log('  字段数:', sourceData.headers.length)
  console.log('  字段(原始):', sourceData.headers)
  console.log('  字段(标准):', sourceData.headersCanonical)
  console.log('目标文件:')
  console.log('  机构数:', targetData.rows.length)
  console.log('  字段数:', targetData.headers.length)
  console.log('  字段(原始):', targetData.headers)
  console.log('  字段(标准):', targetData.headersCanonical)
  
  // 创建机构名称到索引的映射（用于源文件）
  const sourceOrgMap = new Map<string, number>()
  const sourceOrgNames: string[] = []
  sourceData.rows.forEach((row, index) => {
    if (row.normalizedKey) {
      sourceOrgMap.set(row.normalizedKey, index)
      sourceOrgNames.push(row.organization || '')
    }
  })
  
  console.log('  源文件机构列表:', sourceOrgNames)
  console.log('  目标文件机构列表:', targetData.rows.map(r => r.organization))

  // 匹配到的字段和机构
  const matchedFields: Array<{ source: string; target: string }> = []
  const matchedOrganizations: string[] = []
  
  // 记录已匹配的目标字段索引，避免重复匹配
  const matchedTargetFieldIndices = new Set<number>()

  // 找出匹配的字段（使用模糊匹配）
  console.log('\n  === 开始匹配字段 ===')
  sourceData.headers.forEach((sourceField, sourceIndex) => {
    const sourceCanonical = sourceData.headersCanonical[sourceIndex]
    
    console.log(`\n  [匹配源字段 ${sourceIndex}] 原始: "${sourceField}", 标准: "${sourceCanonical}"`)
    
    // 模糊匹配
    const targetIndex = fuzzyMatchField(
      sourceField,
      sourceCanonical,
      targetData.headers,
      targetData.headersCanonical
    )
    
    console.log(`  [匹配结果] targetIndex: ${targetIndex}`)
    
    if (targetIndex !== null && !matchedTargetFieldIndices.has(targetIndex)) {
      matchedFields.push({
        source: sourceCanonical, // 使用标准字段名
        target: targetData.headersCanonical[targetIndex] // 使用标准字段名
      })
      matchedTargetFieldIndices.add(targetIndex)
      console.log(`  ✅ 字段匹配成功！`)
    } else if (targetIndex !== null && matchedTargetFieldIndices.has(targetIndex)) {
      console.log(`  ⚠️ 字段已匹配过，跳过`)
    } else {
      console.log(`  ❌ 字段未匹配`)
    }
  })

  // 创建填充后的数据
  const filledData: any[][] = []
  
  // 第一行：标题行
  const firstRow = ['机构名称', ...targetData.headers]
  filledData.push(firstRow)

  // 填充数据行
  targetData.rows.forEach((targetRow) => {
    const rowData: any[] = [targetRow.organization || '']

    targetData.headers.forEach((targetField, targetIndex) => {
      // 获取目标字段的标准名称
      const targetCanonical = targetData.headersCanonical[targetIndex]
      
      // 查找源文件中匹配的字段（使用标准字段名）
      const matchedField = matchedFields.find(f => f.target === targetCanonical)
      
      if (matchedField && targetRow.normalizedKey) {
        // 在源文件中查找匹配的机构
        const orgIndex = fuzzyMatchOrganization(targetRow.organization || '', sourceOrgNames)
        
        if (orgIndex !== null) {
          const sourceRow = sourceData.rows[orgIndex]
          
          if (sourceRow && sourceRow.data[matchedField.source] !== undefined && sourceRow.data[matchedField.source] !== '') {
            // 从源文件获取原始数据
            let sourceValue = sourceRow.data[matchedField.source]
            
            // 【新增】检查源字段是否包含百分号，如果包含则不进行数值转换
            const sourceFieldName = sourceData.headers[sourceData.headersCanonical.indexOf(matchedField.source)] || ''
            const isPercentageField = sourceFieldName.includes('%') || matchedField.source.includes('%')
            
            if (isPercentageField) {
              // 百分比字段保留两位小数，不做单位转换
              const numericValue = parseNumber(String(sourceValue))
              if (!isNaN(numericValue)) {
                sourceValue = numericValue.toFixed(2)
              }
              rowData.push(sourceValue)
              console.log(`    百分比字段保留两位小数: ${sourceFieldName} = ${sourceValue}`)
            } else {
              // 尝试解析为数值
              const numericValue = parseNumber(String(sourceValue))
              
              if (!isNaN(numericValue)) {
                // 检查是否需要单位转换
                let convertedValue: number
                if (sourceData.skipConversion) {
                  convertedValue = numericValue
                } else {
                  // 转换为"亿元"
                  convertedValue = convertToBillionYuan(numericValue, sourceData.unit)
                }
                // 格式化为2位小数
                sourceValue = formatNumber(convertedValue, 2)
              }
              
              rowData.push(sourceValue)
            }
            
            // 记录匹配的机构
            if (!matchedOrganizations.includes(targetRow.organization || '')) {
              matchedOrganizations.push(targetRow.organization || '')
            }
          } else {
            // 保持目标文件的原有数据
            rowData.push(targetRow.data[targetField] || '')
          }
        } else {
          // 没有匹配的机构，保持目标文件的原有数据
          rowData.push(targetRow.data[targetField] || '')
        }
      } else {
        // 没有匹配的字段，保持目标文件的原有数据
        rowData.push(targetRow.data[targetField] || '')
      }
    })

    filledData.push(rowData)
  })

  // 统计填充的单元格数量
  let filledCells = 0
  targetData.rows.forEach(targetRow => {
    if (targetRow.normalizedKey) {
      const orgIndex = fuzzyMatchOrganization(targetRow.organization || '', sourceOrgNames)
      if (orgIndex !== null) {
        const sourceRow = sourceData.rows[orgIndex]
        if (sourceRow) {
          matchedFields.forEach(matchedField => {
            if (sourceRow.data[matchedField.source] !== undefined && sourceRow.data[matchedField.source] !== '') {
              filledCells++
            }
          })
        }
      }
    }
  })

  return {
    sourceData,
    targetData,
    filledData,
    matchedFields,
    matchedFieldNames: matchedFields.map(f => `${f.source} → ${f.target}`),
    matchedDates: [],
    matchedOrganizations,
    unitConversion: {
      enabled: needsConversion(sourceData.unit, targetData.unit) || sourceData.unit !== '亿元',
      sourceUnit: sourceData.unit,
      targetUnit: targetData.unit,
      outputUnit: '亿元'
    },
    stats: {
      totalFields: targetData.headers.length,
      matchedFields: matchedFields.length,
      totalDates: 0,
      matchedDates: 0,
      filledCells
    }
  }
}

/**
 * 匹配自建格式的数据
 * 自建格式：B列第4行起是机构名称，第3行C列起是字段名称
 * 填充规则：
 * - 如果字段名称中没有"%"，填充数据后加"亿元"
 * - 如果字段名称中有"%"，填充数据后加"%"
 */
function matchCustomFieldData(
  sourceData: ExcelData,
  targetData: ExcelData
): MatchResult {
  console.log('\n=== 匹配自建格式的数据 ===')
  console.log('源文件:')
  console.log('  机构数:', sourceData.rows.length)
  console.log('  字段数:', sourceData.headers.length)
  console.log('  字段(原始):', sourceData.headers)
  console.log('  字段(标准):', sourceData.headersCanonical)
  console.log('目标文件:')
  console.log('  机构数:', targetData.rows.length)
  console.log('  字段数:', targetData.headers.length)
  console.log('  字段(原始):', targetData.headers)
  console.log('  字段(标准):', targetData.headersCanonical)
  console.log('  目标文件是否有 HTML:', !!targetData.html)
  
  // 创建机构名称到索引的映射（用于源文件）
  const sourceOrgNames: string[] = []
  sourceData.rows.forEach((row) => {
    sourceOrgNames.push(row.organization || '')
  })
  
  console.log('  源文件机构列表:', sourceOrgNames)
  console.log('  目标文件机构列表:', targetData.rows.map(r => r.organization))

  // 匹配到的字段和机构
  const matchedFields: Array<{ source: string; target: string }> = []
  const matchedOrganizations: string[] = []
  
  // 记录已匹配的目标字段索引，避免重复匹配
  const matchedTargetFieldIndices = new Set<number>()

  // 找出匹配的字段（使用模糊匹配）
  console.log('\n  === 开始匹配字段 ===')
  sourceData.headers.forEach((sourceField, sourceIndex) => {
    const sourceCanonical = sourceData.headersCanonical[sourceIndex]
    
    console.log(`\n  [匹配源字段 ${sourceIndex}] 原始: "${sourceField}", 标准: "${sourceCanonical}"`)
    
    // 模糊匹配
    const targetIndex = fuzzyMatchField(
      sourceField,
      sourceCanonical,
      targetData.headers,
      targetData.headersCanonical
    )
    
    if (targetIndex !== null && !matchedTargetFieldIndices.has(targetIndex)) {
      matchedFields.push({
        source: sourceCanonical, // 使用标准字段名
        target: targetData.headersCanonical[targetIndex] // 使用标准字段名
      })
      matchedTargetFieldIndices.add(targetIndex)
      console.log(`  ✅ 字段匹配成功！`)
    } else if (targetIndex !== null && matchedTargetFieldIndices.has(targetIndex)) {
      console.log(`  ⚠️ 字段已匹配过，跳过`)
    } else {
      console.log(`  ❌ 字段未匹配`)
    }
  })
  
  console.log('匹配到的字段:', matchedFields)

  // 创建填充后的数据（用于 Excel 导出）
  const filledData: any[][] = []
  
  // 第一行：标题行
  const firstRow = ['机构名称', ...targetData.headers]
  filledData.push(firstRow)

  // 填充数据行
  targetData.rows.forEach((targetRow) => {
    const rowData: any[] = [targetRow.organization || '']

    targetData.headers.forEach((targetField, targetIndex) => {
      // 获取目标字段的标准名称
      const targetCanonical = targetData.headersCanonical[targetIndex]
      
      // 查找源文件中匹配的字段（使用标准字段名）
      const matchedField = matchedFields.find(f => f.target === targetCanonical)
      
      if (matchedField && targetRow.normalizedKey) {
        // 在源文件中查找匹配的机构
        const orgIndex = fuzzyMatchOrganization(targetRow.organization || '', sourceOrgNames)
        
        if (orgIndex !== null) {
          const sourceRow = sourceData.rows[orgIndex]
          
          if (sourceRow && sourceRow.data[matchedField.source] !== undefined && sourceRow.data[matchedField.source] !== '') {
            // 从源文件获取原始数据
            let sourceValue = sourceRow.data[matchedField.source]
            
            // 获取原始字段名称，检查是否包含百分号
            const sourceFieldName = sourceData.headers[sourceData.headersCanonical.indexOf(matchedField.source)] || ''
            const isPercentageField = sourceFieldName.includes('%')
            
            // 尝试解析为数值
            const numericValue = parseNumber(String(sourceValue))
            
            if (!isNaN(numericValue)) {
              if (isPercentageField) {
                // 百分比字段：保留两位小数，加"%"
                sourceValue = numericValue.toFixed(2) + '%'
                console.log(`    百分比字段: ${sourceFieldName} = ${sourceValue}`)
              } else {
                // 非百分比字段：保留两位小数，加"亿元"
                sourceValue = numericValue.toFixed(2) + '亿元'
                console.log(`    数值字段: ${sourceFieldName} = ${sourceValue}`)
              }
            }
            
            rowData.push(sourceValue)
            
            // 记录匹配的机构
            if (!matchedOrganizations.includes(targetRow.organization || '')) {
              matchedOrganizations.push(targetRow.organization || '')
            }
          } else {
            // 保持目标文件的原有数据
            rowData.push(targetRow.data[targetField] || '')
          }
        } else {
          // 没有匹配的机构，保持目标文件的原有数据
          rowData.push(targetRow.data[targetField] || '')
        }
      } else {
        // 没有匹配的字段，保持目标文件的原有数据
        rowData.push(targetRow.data[targetField] || '')
      }
    })

    filledData.push(rowData)
  })

  // 统计填充的单元格数量
  let filledCells = 0
  targetData.rows.forEach(targetRow => {
    if (targetRow.normalizedKey) {
      const orgIndex = fuzzyMatchOrganization(targetRow.organization || '', sourceOrgNames)
      if (orgIndex !== null) {
        const sourceRow = sourceData.rows[orgIndex]
        if (sourceRow) {
          matchedFields.forEach(matchedField => {
            if (sourceRow.data[matchedField.source] !== undefined && sourceRow.data[matchedField.source] !== '') {
              filledCells++
            }
          })
        }
      }
    }
  })

  // 【关键】如果目标文件有 HTML（Word 文件），进行 HTML 文本替换
  // 完全复制 matchOrganizationFieldToTextData 的替换逻辑
  let filledHtml: string | undefined
  if (targetData.html) {
    filledHtml = targetData.html
    console.log('\n=== 自建格式：开始处理 HTML 文本替换 ===')
    console.log('源文件机构列表:', sourceOrgNames)
    console.log('目标文件机构列表:', targetData.rows.map(r => r.organization))
    console.log('目标文件字段列表:', targetData.headers)
    console.log('【调试】目标文件字段列表(标准):', targetData.headersCanonical)
    
    // 按字段名长度从长到短排序，避免短字段名匹配到长字段名中
    const sortedMatchedFields = [...matchedFields].sort((a, b) => {
      const aTargetIndex = targetData.headersCanonical.indexOf(a.target)
      const bTargetIndex = targetData.headersCanonical.indexOf(b.target)
      const aLength = targetData.headers[aTargetIndex]?.length || 0
      const bLength = targetData.headers[bTargetIndex]?.length || 0
      return bLength - aLength
    })
    
    console.log('【调试】字段排序后顺序:', sortedMatchedFields.map(f => f.target))
    
    // 对每个匹配的机构，进行 HTML 替换
    for (const targetRow of targetData.rows) {
      console.log(`\n处理目标机构: "${targetRow.organization}"`)
      
      const orgIndex = fuzzyMatchOrganization(targetRow.organization || '', sourceOrgNames)
      
      if (orgIndex !== null) {
        console.log(`  ✅ 找到匹配的源机构: "${sourceData.rows[orgIndex].organization}"`)
        const sourceRow = sourceData.rows[orgIndex]
        
        // 【调试】输出 sourceRow.data 的完整内容
        console.log(`  【调试】sourceRow.data 键列表:`, Object.keys(sourceRow.data))
        console.log(`  【调试】sourceRow.data 完整内容:`, JSON.stringify(sourceRow.data, null, 2))
        
        // 对每个匹配的字段，在 HTML 中替换
        for (const matchedField of sortedMatchedFields) {
          console.log(`  【调试】检查字段: matchedField.source="${matchedField.source}", 值="${sourceRow.data[matchedField.source]}"`)
          
          if (sourceRow.data[matchedField.source] !== undefined && sourceRow.data[matchedField.source] !== '') {
            // 从源文件获取原始数据
            let sourceValue = sourceRow.data[matchedField.source]
            
            // 获取原始字段名称
            const sourceFieldName = sourceData.headers[sourceData.headersCanonical.indexOf(matchedField.source)] || ''
            const isPercentageField = sourceFieldName.includes('%') || matchedField.source.includes('%')
            
            // 【关键】检查是否为纯文本字段（如法定代表人、注册地址等）
            const originalStr = String(sourceValue).trim()
            const numericValue = parseNumber(originalStr)
            
            // 判断是否为纯数字字符串
            const isPureNumeric = /^[\d,，.\s]+$/.test(originalStr.replace(/,/g, '').replace(/，/g, ''))
            const hasNumericContent = /\d/.test(originalStr)
            
            // 【关键】检查是否为注册资本字段（需要添加"亿元"单位）
            const isRegisteredCapital = matchedField.source === '股本' || 
                                       matchedField.target === '股本' ||
                                       sourceFieldName.includes('注册资本') ||
                                       sourceFieldName.includes('股本')
            
            if (!isPercentageField) {
              // 非百分比字段：检查是否为数值
              if (!isNaN(numericValue) && numericValue !== 0 && hasNumericContent) {
                // 数值字段：格式化为2位小数
                sourceValue = formatNumber(numericValue, 2)
                // 只有注册资本字段添加"亿元"单位
                if (isRegisteredCapital) {
                  sourceValue += '亿元'
                }
              } else if (isPureNumeric && numericValue === 0) {
                // 原值是0的情况
                sourceValue = '0'
                if (isRegisteredCapital) {
                  sourceValue += '亿元'
                }
              }
              // 否则保持原值不变（文本字段如"高迎欣"、"北京市xxx"）
            } else {
              // 百分比字段保留两位小数，不做单位转换
              if (!isNaN(numericValue)) {
                sourceValue = numericValue.toFixed(2)
              }
              console.log(`    百分比字段保留两位小数: ${sourceFieldName} = ${sourceValue}`)
            }
            
            // 获取目标字段原始名称
            const targetIndex = targetData.headersCanonical.indexOf(matchedField.target)
            const targetFieldName = targetIndex >= 0 ? targetData.headers[targetIndex] : matchedField.target
            
            // 【关键】根据字段名判断单位，在数值后添加单位
            // 字段名包含"亿元"或属于金额类字段，则添加"亿元"单位
            const amountFields = ['营业收入', '利润总额', '净利润', '存款总额', '资产总额', '负债总额', '所有者权益', '注册资本', '股本']
            const hasYiUnit = sourceFieldName.includes('亿元') || targetFieldName.includes('亿元') || 
                             amountFields.some(f => sourceFieldName.includes(f) || targetFieldName.includes(f))
            const hasPercentUnit = sourceFieldName.includes('%') || targetFieldName.includes('%')
            
            if (!isPercentageField) {
              // 非百分比字段
              if (hasYiUnit && !String(sourceValue).endsWith('亿元')) {
                sourceValue = String(sourceValue) + '亿元'
              }
            } else {
              // 百分比字段
              if (hasPercentUnit && !String(sourceValue).endsWith('%')) {
                sourceValue = String(sourceValue) + '%'
              }
            }
            
            // 文本替换模式：将字段名称替换为 "字段名:数据值"
            const textValue = targetFieldName + ':' + sourceValue
            
            console.log('\n    处理匹配字段: 源="' + matchedField.source + '" → 目标标准="' + matchedField.target + '" → 目标原始="' + targetFieldName + '"')
            console.log('      原始数据: "' + sourceRow.data[matchedField.source] + '"')
            console.log('      格式化后: "' + textValue + '"')
            
            // 在 HTML 中查找该字段名（查找所有出现的位置）
            const fieldRegex = new RegExp('(' + targetFieldName + ')', 'gi')
            const matches = targetData.html.match(fieldRegex)
            console.log('      在HTML中查找 "' + targetFieldName + '":', matches ? '找到 ' + matches.length + ' 处' : '未找到')
            if (matches && matches.length > 0) {
              console.log('        示例: "' + matches.slice(0, 3).join('", "') + '"')
            }
            
            // 【调试】显示HTML中包含该字段的片段
            const fieldPos = filledHtml.indexOf(targetFieldName)
            if (fieldPos !== -1) {
              const htmlSnippet = filledHtml.substring(
                Math.max(0, fieldPos - 50),
                Math.min(filledHtml.length, fieldPos + targetFieldName.length + 50)
              )
              console.log('      HTML片段:', htmlSnippet)
            }
            
            // 【修复】改进的正则：支持多种 HTML 结构
            // 情况1: 字段名和冒号在同一个标签内 >资产总额：537.48亿元<
            // 情况2: 字段名和冒号在不同标签内 >资产总额</span><span>：537.48亿元<
            // 情况3: 字段名后面有多个标签 >资产总额</b></span>：537.48亿元<
            // 情况4: 字段名本身被分割 >注<>册<>资<>本<...>：100万元<
            
            // 首先尝试匹配情况1（字段名和冒号在同一个标签内，允许前导空格）
            const fieldPattern1 = new RegExp('>[^<]*?' + targetFieldName + '(?:[:：][^<]*)?<', 'i')
            
            // 然后尝试匹配情况2和3（字段名和冒号在不同标签内）
            const fieldPattern2 = new RegExp(
              '>[^<]*?' + targetFieldName + '<(?:(?!<[^>]*>)[^<]*<[^>]*>)*[^<]*[:：][^<]*?',
              'i'
            )
            
            console.log('      正则表达式1（同标签）:', fieldPattern1)
            console.log('      正则表达式2（跨标签）:', fieldPattern2)
            
            // 先尝试匹配情况1
            let patternMatches = filledHtml.match(fieldPattern1)
            console.log('      正则1匹配数:', patternMatches ? patternMatches.length : 0)
            
            if (patternMatches && patternMatches.length > 0) {
              // 情况1：字段名和冒号在同一个标签内
              console.log('      使用正则1替换（同标签）')
              filledHtml = filledHtml.replace(fieldPattern1, '>' + textValue + '<')
            } else {
              // 尝试情况2和3：字段名和冒号在不同标签内
              const fieldNamePattern = new RegExp('(>' + targetFieldName + '<)', 'g')
              const fieldNameMatches: RegExpMatchArray[] = [...filledHtml.matchAll(fieldNamePattern)]
              
              console.log('      字段名匹配数:', fieldNameMatches.length)
              
              if (fieldNameMatches.length > 0) {
                console.log('      尝试跨标签替换...')
                
                // 从后向前替换，避免索引变化
                for (let i = fieldNameMatches.length - 1; i >= 0; i--) {
                  const match: RegExpMatchArray = fieldNameMatches[i]
                  const matchIndex: number = match.index!
                  
                  // 查找字段名后面的内容，直到找到冒号
                  const afterField = filledHtml.substring(matchIndex + match[0].length)
                  
                  // 查找冒号的位置（包括中文冒号和英文冒号）
                  const colonMatch = afterField.match(/([:：][^<]*)/)
                  
                  if (colonMatch) {
                    // 找到了冒号，替换整个模式
                    const colonIndex = afterField.indexOf(colonMatch[0])
                    const beforeColon = afterField.substring(0, colonIndex)
                    
                    // 检查冒号前是否只有标签（没有文本内容）
                    const textContent = beforeColon.replace(/<[^>]*>/g, '').trim()
                    
                    if (textContent === '') {
                      // 冒号前只有标签，说明是跨标签情况
                      const endOfColonMatch: number = matchIndex + match[0].length + colonIndex + colonMatch[0].length
                      filledHtml = filledHtml.substring(0, matchIndex) + '>' + textValue + '<' + filledHtml.substring(endOfColonMatch)
                      console.log('        跨标签替换成功，位置:', matchIndex)
                    }
                  }
                }
              } else {
                // 情况4：字段名本身被HTML标签分割（如 >注<>册<>资<>本<）
                console.log('      尝试处理字段名被分割的情况...')
                
                // 构建正则：允许字段名中间有HTML标签
                const splitFieldPattern = '>[^<]*?' + targetFieldName.split('').map(char => char + '(?:<[^>]*>)*').join('')
                const splitFieldRegex = new RegExp(splitFieldPattern + '(?:[:：])?', 'g')
                
                console.log('      分割字段正则:', splitFieldRegex)
                
                const splitMatches = filledHtml.match(splitFieldRegex)
                console.log('      分割字段匹配数:', splitMatches ? splitMatches.length : 0)
                
                if (splitMatches && splitMatches.length > 0) {
                  console.log('      使用分割字段正则替换')
                  filledHtml = filledHtml.replace(splitFieldRegex, '>' + textValue + '<')
                }
              }
            }
            
            console.log('      替换后 HTML 片段:', filledHtml.substring(0, 500))
          } else {
            // 【调试】记录字段检查失败的原因
            if (sourceRow.data[matchedField.source] === undefined) {
              console.log(`  【调试】字段 "${matchedField.source}" 未填充原因: 值未定义 (undefined)`)
              console.log(`    - 检查 sourceRow.data 中是否存在该键:`, matchedField.source in sourceRow.data)
            } else if (sourceRow.data[matchedField.source] === '') {
              console.log(`  【调试】字段 "${matchedField.source}" 未填充原因: 值为空字符串`)
            }
          }
        }
        
        // 记录匹配的机构
        if (!matchedOrganizations.includes(targetRow.organization || '')) {
          matchedOrganizations.push(targetRow.organization || '')
        }
      } else {
        console.log(`  ❌ 未找到匹配的源机构`)
      }
    }
    
    console.log('=== 自建格式：HTML 文本替换完成 ===')
    
    // 【新增】处理报告期替换
    // 规则：如果源文件字段包含"[报告期]"，提取其后的文字
    // 然后在HTML中查找"202X年末数据"，将"202X年"替换为提取的报告期文字
    console.log('\n=== 处理报告期替换 ===')
    
    // 从源文件表头中查找包含"[报告期]"的字段
    let reportPeriodValue: string | null = null
    
    for (let i = 0; i < sourceData.headers.length; i++) {
      const header = sourceData.headers[i]
      if (header && header.includes('[报告期]')) {
        // 提取[报告期]后面的文字（在同一行）
        // 格式可能是："成本收入比\n[报告期] 2025三季\n[报表类型]..."
        const reportPeriodMatch = header.match(/\[报告期\]\s*(.+?)(?:\n|$)/)
        if (reportPeriodMatch) {
          reportPeriodValue = reportPeriodMatch[1].trim()
          console.log(`  从字段中提取到报告期: "${reportPeriodValue}"`)
          console.log(`    原始字段: "${header.substring(0, 50)}..."`)
          break
        }
      }
    }
    
    // 如果找到报告期值，在HTML中查找"202X年末数据"并替换
    if (reportPeriodValue && filledHtml) {
      console.log(`  准备替换报告期: "${reportPeriodValue}"`)
      
      // 查找"202X年末数据"格式的文本（支持多位数字）
      // 匹配：>2023年末数据< 或 > 2023年末数据 < 等格式
      const yearPattern = />[^<]*?(\d{4})年[^<]*末数据[^<]*?</g
      const matches = filledHtml.match(yearPattern)
      
      if (matches && matches.length > 0) {
        console.log(`  找到 ${matches.length} 处年份标记:`)
        matches.forEach((match, idx) => {
          console.log(`    [${idx}] ${match}`)
        })
        
        // 替换：保留"末数据"，将年份部分替换为报告期值
        // 使用回调函数进行替换
        filledHtml = filledHtml.replace(yearPattern, (match) => {
          // 提取标签内的文本内容
          const textContent = match.replace(/^>/, '').replace(/<$/, '')
          console.log(`    处理: "${textContent}"`)
          
          // 将"202X年"替换为报告期值
          const newText = textContent.replace(/\d{4}年/, reportPeriodValue)
          console.log(`    替换为: "${newText}"`)
          
          return '>' + newText + '<'
        })
        
        console.log('  报告期替换完成')
      } else {
        console.log('  未找到"202X年末数据"格式的文本')
      }
    } else {
      console.log('  未找到包含[报告期]的字段或无需替换')
    }
  }
  
  console.log('\n=== matchCustomFieldData 结束 ===')
  console.log('匹配的机构数:', matchedOrganizations.length)
  console.log('生成的 HTML 长度:', filledHtml?.length)

  return {
    sourceData,
    targetData,
    filledData,
    matchedFields,
    matchedFieldNames: matchedFields.map(f => `${f.source} → ${f.target}`),
    matchedDates: [],
    matchedOrganizations,
    unitConversion: {
      enabled: false, // 自建格式不做单位转换
      sourceUnit: sourceData.unit,
      targetUnit: targetData.unit,
      outputUnit: '亿元'
    },
    stats: {
      totalFields: targetData.headers.length,
      matchedFields: matchedFields.length,
      totalDates: 0,
      matchedDates: 0,
      filledCells
    },
    html: filledHtml || targetData.html || '' // 返回替换后的 HTML
  }
}

/**
 * 匹配机构-字段格式的数据（文本替换模式）
 * 源文件：横轴是机构，纵轴是字段
 * 目标文件：横轴是机构，纵轴是字段
 * 填充方式：将目标文件中的字段名称替换为 "字段名:数据值"
 */
function matchOrganizationFieldToTextData(
  sourceData: ExcelData,
  targetData: ExcelData
): MatchResult {
  console.log('=== matchOrganizationFieldToTextData 开始 ===')
  console.log('源文件格式:', sourceData.format)
  console.log('目标文件格式:', targetData.format)
  console.log('目标文件是否有 HTML:', !!targetData.html)
  console.log('源文件 headers:', sourceData.headers)
  console.log('源文件 headersCanonical:', sourceData.headersCanonical)
  console.log('目标文件 headers:', targetData.headers)
  console.log('目标文件 headersCanonical:', targetData.headersCanonical)
  
  // 创建机构名称到索引的映射（用于源文件）
  const sourceOrgMap = new Map<string, number>()
  const sourceOrgNames: string[] = []
  sourceData.rows.forEach((row, index) => {
    if (row.normalizedKey) {
      sourceOrgMap.set(row.normalizedKey, index)
      sourceOrgNames.push(row.organization || '')
    }
  })
  
  console.log('源文件机构列表:', sourceOrgNames)
  console.log('目标文件机构列表:', targetData.rows.map(r => r.organization))
  console.log('目标文件字段列表:', targetData.headers)
  console.log('【调试】目标文件字段列表(标准):', targetData.headersCanonical)
  
  // 【调试】检查工商信息字段是否在目标文件中
  console.log('\n=== 【调试】检查工商信息字段是否在目标文件中 ===')
  const targetBusinessFields = ['注册地址', '法定代表人', '股本', '注册资本']
  targetBusinessFields.forEach(field => {
    const found = targetData.headersCanonical.includes(field)
    console.log(`【调试】目标文件${found ? '包含' : '不包含'}字段: "${field}"`)
  })
  console.log('=== 【调试】目标文件字段检查结束 ===\n')

  // 匹配到的字段和机构
  const matchedFields: Array<{ source: string; target: string }> = []
  const matchedOrganizations: string[] = []
  
  // 记录已匹配的目标字段索引，避免重复匹配
  const matchedTargetFieldIndices = new Set<number>()

  // 找出匹配的字段（使用模糊匹配）
  sourceData.headers.forEach((sourceField, sourceIndex) => {
    const sourceCanonical = sourceData.headersCanonical[sourceIndex]
    
    console.log(`尝试匹配源字段: "${sourceField}" (标准: "${sourceCanonical}")`)
    
    // 模糊匹配
    const targetIndex = fuzzyMatchField(
      sourceField,
      sourceCanonical,
      targetData.headers,
      targetData.headersCanonical
    )
    
    if (targetIndex !== null && !matchedTargetFieldIndices.has(targetIndex)) {
      console.log(`  ✅ 匹配成功: "${sourceField}" → "${targetData.headers[targetIndex]}"`)
      matchedFields.push({
        source: sourceCanonical, // 使用标准字段名
        target: targetData.headersCanonical[targetIndex] // 使用标准字段名
      })
      matchedTargetFieldIndices.add(targetIndex)
    } else {
      console.log(`  ❌ 匹配失败`)
    }
  })
  
  console.log('匹配到的字段:', matchedFields)
  console.log('【调试】matchedFields 详细内容:', JSON.stringify(matchedFields, null, 2))
  
  // 【调试】显示所有机构的工商信息字段数据
  console.log('\n=== 【调试】所有机构的工商信息字段数据 ===')
  const sourceBusinessFields = ['股本', '注册资本', '法定代表人', '注册地址']
  sourceData.rows.forEach((row, idx) => {
    console.log(`\n机构 ${idx + 1}: "${row.organization}"`)
    sourceBusinessFields.forEach(field => {
      const value = row.data[field]
      console.log(`  ${field}: ${value !== undefined ? `"${value}"` : 'undefined'}`)
    })
  })
  console.log('=== 【调试】工商信息字段数据结束 ===\n')

  // 如果目标文件有 HTML，进行文本替换
  let filledHtml: string | undefined
  if (targetData.html) {
    filledHtml = targetData.html
    
    // 对每个匹配的字段，在 HTML 中进行替换
    for (const targetRow of targetData.rows) {
      console.log(`\n处理目标机构: "${targetRow.organization}"`)
      
      // 在源文件中查找匹配的机构
      const orgIndex = fuzzyMatchOrganization(targetRow.organization || '', sourceOrgNames)
      
      if (orgIndex !== null) {
        console.log(`  ✅ 找到匹配的源机构: "${sourceData.rows[orgIndex].organization}"`)
        const sourceRow = sourceData.rows[orgIndex]
        
        // 【调试】输出 sourceRow.data 的完整内容
        console.log(`  【调试】sourceRow.data 键列表:`, Object.keys(sourceRow.data))
        console.log(`  【调试】sourceRow.data 完整内容:`, JSON.stringify(sourceRow.data, null, 2))
        
        // 【修复】按字段名长度从长到短排序，避免短字段名匹配到长字段名中
        // 例如：先替换"核心一级资本充足率"，再替换"一级资本充足率"，最后替换"资本充足率"
        const sortedMatchedFields = [...matchedFields].sort((a, b) => {
          // 使用目标原始字段名长度进行比较
          const aTargetIndex = targetData.headersCanonical.indexOf(a.target)
          const bTargetIndex = targetData.headersCanonical.indexOf(b.target)
          const aLength = targetData.headers[aTargetIndex]?.length || 0
          const bLength = targetData.headers[bTargetIndex]?.length || 0
          return bLength - aLength // 从长到短排序
        })
        
        console.log(`  【调试】字段排序后顺序:`, sortedMatchedFields.map(f => f.target))
        
        // 对每个匹配的字段，在 HTML 中替换
        for (const matchedField of sortedMatchedFields) {
          console.log(`  【调试】检查字段: matchedField.source="${matchedField.source}", 值="${sourceRow.data[matchedField.source]}"`)
          
          if (sourceRow.data[matchedField.source] !== undefined && sourceRow.data[matchedField.source] !== '') {
            // 从源文件获取原始数据
            let sourceValue = sourceRow.data[matchedField.source]
            
            // 【新增】检查源字段是否包含百分号
            const sourceFieldName = sourceData.headers[sourceData.headersCanonical.indexOf(matchedField.source)] || ''
            const isPercentageField = sourceFieldName.includes('%') || matchedField.source.includes('%')
            
            if (!isPercentageField) {
              // 非百分比字段尝试解析为数值并进行单位转换
              // 【修复】检查是否为真正的数值（parseNumber对非数值文本返回0）
              const originalStr = String(sourceValue).trim()
              const numericValue = parseNumber(originalStr)
              
              // 【修复】只有当原字符串是有效数值且转换后的值不为0，或者是纯数字字符串时，才进行数值转换
              // 对于文本字段（如"高迎欣"、"北京市xxx"），保持原值不变
              const isPureNumeric = /^[\d,，.\s]+$/.test(originalStr.replace(/,/g, '').replace(/，/g, ''))
              const hasNumericContent = /\d/.test(originalStr)
              
              // 【新增】检查是否为注册资本字段（需要添加"亿元"单位）
              const isRegisteredCapital = matchedField.source === '股本' || 
                                         matchedField.target === '股本' ||
                                         sourceFieldName.includes('注册资本') ||
                                         sourceFieldName.includes('股本')
              
              if (!isNaN(numericValue) && numericValue !== 0 && hasNumericContent) {
                // 检查是否需要单位转换
                let convertedValue: number
                if (sourceData.skipConversion) {
                  convertedValue = numericValue
                } else {
                  // 转换为"亿元"
                  convertedValue = convertToBillionYuan(numericValue, sourceData.unit)
                }
                // 格式化为2位小数
                sourceValue = formatNumber(convertedValue, 2)
                // 【新增】只有注册资本字段添加"亿元"单位
                if (isRegisteredCapital) {
                  sourceValue += '亿元'
                }
              } else if (isPureNumeric && numericValue === 0) {
                // 原值是0的情况
                sourceValue = '0'
                // 【新增】只有注册资本字段添加"亿元"单位
                if (isRegisteredCapital) {
                  sourceValue += '亿元'
                }
              }
              // 否则保持原值不变（文本字段如"高迎欣"、"北京市xxx"）
            } else {
              // 百分比字段保留两位小数，不做单位转换
              const numericValue = parseNumber(String(sourceValue))
              if (!isNaN(numericValue)) {
                sourceValue = numericValue.toFixed(2)
              }
              console.log(`    百分比字段保留两位小数: ${sourceFieldName} = ${sourceValue}`)
            }
            
            // 获取原始字段名（HTML中使用的字段名）
            const targetIndex = targetData.headersCanonical.indexOf(matchedField.target)
            const targetFieldName = targetIndex >= 0 ? targetData.headers[targetIndex] : matchedField.target
            
            // 【新增】根据字段名判断单位，在数值后添加单位
            // 字段名包含"亿元"或属于金额类字段，则添加"亿元"单位
            const amountFields = ['营业收入', '利润总额', '净利润', '存款总额', '资产总额', '负债总额', '所有者权益', '注册资本', '股本']
            const hasYiUnit = sourceFieldName.includes('亿元') || targetFieldName.includes('亿元') || 
                             amountFields.some(f => sourceFieldName.includes(f) || targetFieldName.includes(f))
            const hasPercentUnit = sourceFieldName.includes('%') || targetFieldName.includes('%')
            if (hasYiUnit && !String(sourceValue).endsWith('亿元')) {
              sourceValue = String(sourceValue) + '亿元'
            } else if (hasPercentUnit && !String(sourceValue).endsWith('%')) {
              sourceValue = String(sourceValue) + '%'
            }
            
            // 文本替换模式：将字段名称替换为 "字段名:数据值"
            const textValue = targetFieldName + ':' + sourceValue
            
            console.log('\n    处理匹配字段: 源="' + matchedField.source + '" → 目标标准="' + matchedField.target + '" → 目标原始="' + targetFieldName + '"')
            console.log('      原始数据: "' + sourceRow.data[matchedField.source] + '"')
            console.log('      格式化后: "' + textValue + '"')
            
            // 在 HTML 中查找该字段名（查找所有出现的位置）
            const fieldRegex = new RegExp('(' + targetFieldName + ')', 'gi')
            const matches = targetData.html.match(fieldRegex)
            console.log('      在HTML中查找 "' + targetFieldName + '":', matches ? '找到 ' + matches.length + ' 处' : '未找到')
            if (matches && matches.length > 0) {
              console.log('        示例: "' + matches.slice(0, 3).join('", "') + '"')
            }
            
            // 【调试】显示HTML中包含该字段的片段
            const htmlSnippet = targetData.html.substring(
              Math.max(0, targetData.html.indexOf(targetFieldName) - 50),
              Math.min(targetData.html.length, targetData.html.indexOf(targetFieldName) + targetFieldName.length + 50)
            )
            console.log('      HTML片段:', htmlSnippet)
            
            // 【修复】改进的正则：支持多种 HTML 结构
            // 情况1: 字段名和冒号在同一个标签内 >资产总额：537.48亿元<
            //       或者带前导空格 >      资产总额：537.48亿元<
            // 情况2: 字段名和冒号在不同标签内 >资产总额</span><span>：537.48亿元<
            // 情况3: 字段名后面有多个标签 >资产总额</b></span>：537.48亿元<
            // 情况4: 【新增】字段名本身被分割 >注<>册<>资<>本<...>：100万元<
            
            // 首先尝试匹配情况1（字段名和冒号在同一个标签内，允许前导空格）
            // 【修改】去掉全局标志 g，只替换第一个匹配，避免长字段名被短字段名覆盖
            const fieldPattern1 = new RegExp('>[^<]*?' + targetFieldName + '(?:[:：][^<]*)?<', 'i')
            
            // 然后尝试匹配情况2和3（字段名和冒号在不同标签内）
            // 匹配 >...字段名< 后面跟着任意标签 然后跟着冒号和数值
            // 【修改】去掉全局标志 g，只替换第一个匹配
            const fieldPattern2 = new RegExp(
              '>[^<]*?' + targetFieldName + '<(?:(?!<[^>]*>)[^<]*<[^>]*>)*[^<]*[:：][^<]*?',
              'i'
            )
            
            console.log('      正则表达式1（同标签）:', fieldPattern1)
            console.log('      正则表达式2（跨标签）:', fieldPattern2)
            console.log('      替换前 HTML 片段:', filledHtml.substring(0, 500))
            
            // 先尝试匹配情况1
            let patternMatches = filledHtml.match(fieldPattern1)
            console.log('      正则1匹配数:', patternMatches ? patternMatches.length : 0)
            
            if (patternMatches && patternMatches.length > 0) {
              // 情况1：字段名和冒号在同一个标签内
              console.log('      使用正则1替换（同标签）')
              filledHtml = filledHtml.replace(fieldPattern1, '>' + textValue + '<')
            } else {
              // 尝试情况2：字段名和冒号在不同标签内
              // 这种情况下，我们需要更复杂的替换逻辑
              // 先找到字段名的位置，然后找到其后最近的一个包含冒号的标签
              const fieldNamePattern = new RegExp('(>' + targetFieldName + '<)', 'g')
              const fieldNameMatches: RegExpMatchArray[] = [...filledHtml.matchAll(fieldNamePattern)]
              
              console.log('      字段名匹配数:', fieldNameMatches.length)
              
              if (fieldNameMatches.length > 0) {
                console.log('      尝试跨标签替换...')
                
                // 从后向前替换，避免索引变化
                for (let i = fieldNameMatches.length - 1; i >= 0; i--) {
                  const match: RegExpMatchArray = fieldNameMatches[i]
                  const matchIndex: number = match.index!
                  
                  // 查找字段名后面的内容，直到找到冒号
                  const afterField = filledHtml.substring(matchIndex + match[0].length)
                  
                  // 查找冒号的位置（包括中文冒号和英文冒号）
                  const colonMatch = afterField.match(/([:：][^<]*)/)
                  
                  if (colonMatch) {
                    // 找到了冒号，替换整个模式
                    const colonIndex = afterField.indexOf(colonMatch[0])
                    const beforeColon = afterField.substring(0, colonIndex)
                    
                    // 检查冒号前是否只有标签（没有文本内容）
                    const textContent = beforeColon.replace(/<[^>]*>/g, '').trim()
                    
                    if (textContent === '') {
                      // 冒号前只有标签，说明是跨标签情况
                      // 替换为：字段名:新值
                      const endOfColonMatch: number = matchIndex + match[0].length + colonIndex + colonMatch[0].length
                      filledHtml = filledHtml.substring(0, matchIndex) + '>' + textValue + '<' + filledHtml.substring(endOfColonMatch)
                      console.log('        跨标签替换成功，位置:', matchIndex)
                    }
                  }
                }
              } else {
                // 【新增】情况4：字段名本身被HTML标签分割（如 >注<>册<>资<>本<）
                console.log('      尝试处理字段名被分割的情况...')
                
                // 构建正则：允许字段名中间有HTML标签，允许前导空格
                // 例如：注册资本 -> >[^<]*注(?:<[^>]*>)*册(?:<[^>]*>)*资(?:<[^>]*>)*本<
                const splitFieldPattern = '>[^<]*?' + targetFieldName.split('').map(char => char + '(?:<[^>]*>)*').join('')
                const splitFieldRegex = new RegExp(splitFieldPattern + '(?:[:：])?', 'g')
                
                console.log('      分割字段正则:', splitFieldRegex)
                
                const splitMatches = filledHtml.match(splitFieldRegex)
                console.log('      分割字段匹配数:', splitMatches ? splitMatches.length : 0)
                
                if (splitMatches && splitMatches.length > 0) {
                  console.log('      使用分割字段正则替换')
                  filledHtml = filledHtml.replace(splitFieldRegex, '>' + textValue + '<')
                }
              }
            }
            
            console.log('      替换后 HTML 片段:', filledHtml.substring(0, 500))
          } else {
            // 【调试】记录字段检查失败的原因
            if (sourceRow.data[matchedField.source] === undefined) {
              console.log(`  【调试】字段 "${matchedField.source}" 未填充原因: 值未定义 (undefined)`)
              console.log(`    - 检查 sourceRow.data 中是否存在该键:`, matchedField.source in sourceRow.data)
            } else if (sourceRow.data[matchedField.source] === '') {
              console.log(`  【调试】字段 "${matchedField.source}" 未填充原因: 值为空字符串`)
            }
          }
        }
        
        // 记录匹配的机构
        if (!matchedOrganizations.includes(targetRow.organization || '')) {
          matchedOrganizations.push(targetRow.organization || '')
        }
      } else {
        console.log(`  ❌ 未找到匹配的源机构`)
      }
    }
    
    // 【新增】处理报告期替换
    // 规则：如果源文件字段包含"[报告期]"，提取其后的文字
    // 然后在HTML中查找"202X年末数据"，将"202X年"替换为提取的报告期文字
    console.log('\n=== 处理报告期替换 ===')
    
    // 从源文件表头中查找包含"[报告期]"的字段
    let reportPeriodValue: string | null = null
    
    for (let i = 0; i < sourceData.headers.length; i++) {
      const header = sourceData.headers[i]
      if (header && header.includes('[报告期]')) {
        // 提取[报告期]后面的文字（在同一行）
        // 格式可能是："成本收入比\n[报告期] 2025三季\n[报表类型]..."
        const reportPeriodMatch = header.match(/\[报告期\]\s*(.+?)(?:\n|$)/)
        if (reportPeriodMatch) {
          reportPeriodValue = reportPeriodMatch[1].trim()
          console.log(`  从字段中提取到报告期: "${reportPeriodValue}"`)
          console.log(`    原始字段: "${header.substring(0, 50)}..."`)
          break
        }
      }
    }
    
    // 如果找到报告期值，在HTML中查找"202X年末数据"并替换
    if (reportPeriodValue && filledHtml) {
      console.log(`  准备替换报告期: "${reportPeriodValue}"`)
      
      // 查找"202X年末数据"格式的文本（支持多位数字）
      // 匹配：>2023年末数据< 或 > 2023年末数据 < 等格式
      const yearPattern = />[^<]*?(\d{4})年[^<]*末数据[^<]*?</g
      const matches = filledHtml.match(yearPattern)
      
      if (matches && matches.length > 0) {
        console.log(`  找到 ${matches.length} 处年份标记:`)
        matches.forEach((match, idx) => {
          console.log(`    [${idx}] ${match}`)
        })
        
        // 替换：保留"末数据"，将年份部分替换为报告期值
        // 使用回调函数进行替换
        filledHtml = filledHtml.replace(yearPattern, (match) => {
          // 提取标签内的文本内容
          const textContent = match.replace(/^>/, '').replace(/<$/, '')
          console.log(`    处理: "${textContent}"`)
          
          // 将"202X年"替换为报告期值
          const newText = textContent.replace(/\d{4}年/, reportPeriodValue)
          console.log(`    替换为: "${newText}"`)
          
          return '>' + newText + '<'
        })
        
        console.log('  报告期替换完成')
      } else {
        console.log('  未找到"202X年末数据"格式的文本')
      }
    } else {
      console.log('  未找到包含[报告期]的字段或无需替换')
    }
  }
  
  console.log('\n=== matchOrganizationFieldToTextData 结束 ===')
  console.log('匹配的机构数:', matchedOrganizations.length)
  console.log('生成的 HTML 长度:', filledHtml?.length)

  // 创建填充后的数据（用于显示）
  const filledData: any[][] = []
  
  // 第一行：标题行
  const firstRow = ['机构名称', ...targetData.headers]
  filledData.push(firstRow)

  // 填充数据行
  targetData.rows.forEach((targetRow) => {
    const rowData: any[] = [targetRow.organization || '']

    targetData.headers.forEach((targetField, targetIndex) => {
      // 获取目标字段的标准名称
      const targetCanonical = targetData.headersCanonical[targetIndex]
      
      // 查找源文件中匹配的字段（使用标准字段名）
      const matchedField = matchedFields.find(f => f.target === targetCanonical)
      
      if (matchedField && targetRow.normalizedKey) {
        // 在源文件中查找匹配的机构
        const orgIndex = fuzzyMatchOrganization(targetRow.organization || '', sourceOrgNames)
        
        if (orgIndex !== null) {
          const sourceRow = sourceData.rows[orgIndex]
          
          if (sourceRow && sourceRow.data[matchedField.source] !== undefined && sourceRow.data[matchedField.source] !== '') {
            // 从源文件获取原始数据
            let sourceValue = sourceRow.data[matchedField.source]
            
            // 【新增】检查源字段是否包含百分号
            const sourceFieldName = sourceData.headers[sourceData.headersCanonical.indexOf(matchedField.source)] || ''
            const isPercentageField = sourceFieldName.includes('%') || matchedField.source.includes('%')
            
            if (!isPercentageField) {
              // 非百分比字段尝试解析为数值并进行单位转换
              const numericValue = parseNumber(String(sourceValue))
              
              if (!isNaN(numericValue)) {
                // 检查是否需要单位转换
                let convertedValue: number
                if (sourceData.skipConversion) {
                  convertedValue = numericValue
                } else {
                  // 转换为"亿元"
                  convertedValue = convertToBillionYuan(numericValue, sourceData.unit)
                }
                // 格式化为2位小数
                sourceValue = formatNumber(convertedValue, 2)
              }
            } else {
              // 百分比字段保留两位小数，不做单位转换
              const numericValue = parseNumber(String(sourceValue))
              if (!isNaN(numericValue)) {
                sourceValue = numericValue.toFixed(2)
              }
            }
            
            // 文本替换模式：将字段名称替换为 "字段名:数据值"
            const textValue = `${targetField}:${sourceValue}`
            rowData.push(textValue)
          } else {
            // 保持目标文件的原有数据
            rowData.push(targetRow.data[targetField] || '')
          }
        } else {
          // 没有匹配的机构，保持目标文件的原有数据
          rowData.push(targetRow.data[targetField] || '')
        }
      } else {
        // 没有匹配的字段，保持目标文件的原有数据
        rowData.push(targetRow.data[targetField] || '')
      }
    })

    filledData.push(rowData)
  })

  // 统计填充的单元格数量
  let filledCells = 0
  targetData.rows.forEach(targetRow => {
    if (targetRow.normalizedKey) {
      const orgIndex = fuzzyMatchOrganization(targetRow.organization || '', sourceOrgNames)
      if (orgIndex !== null) {
        const sourceRow = sourceData.rows[orgIndex]
        if (sourceRow) {
          matchedFields.forEach(matchedField => {
            if (sourceRow.data[matchedField.source] !== undefined && sourceRow.data[matchedField.source] !== '') {
              filledCells++
            }
          })
        }
      }
    }
  })

  return {
    sourceData,
    targetData,
    filledData,
    html: filledHtml,
    matchedFields,
    matchedFieldNames: matchedFields.map(f => `${f.source} → ${f.target}`),
    matchedDates: [],
    matchedOrganizations,
    unitConversion: {
      enabled: needsConversion(sourceData.unit, targetData.unit) || sourceData.unit !== '亿元',
      sourceUnit: sourceData.unit,
      targetUnit: targetData.unit,
      outputUnit: '亿元'
    },
    stats: {
      totalFields: targetData.headers.length,
      matchedFields: matchedFields.length,
      totalDates: 0,
      matchedDates: 0,
      filledCells
    }
  }
}

/**
 * 修改单元格文本，保留所有格式
 * 只修改文本节点的内容，保留所有元素和属性
 */
function replaceCellText(cell: HTMLElement, newText: string): void {
  // 递归查找所有文本节点并替换其内容
  function replaceTextNodes(node: Node, text: string): void {
    const children = Array.from(node.childNodes)
    let textNodeFound = false
    
    for (let i = 0; i < children.length; i++) {
      const child = children[i]
      
      if (child.nodeType === Node.TEXT_NODE) {
        // 如果是文本节点，直接替换内容
        const oldText = child.textContent
        child.textContent = text
        console.log(`        修改文本节点: "${oldText}" -> "${text}"`)
        textNodeFound = true
        break // 只替换第一个文本节点
      } else if (child.nodeType === Node.ELEMENT_NODE) {
        // 如果是元素节点，递归处理
        const element = child as Element
        console.log(`        递归处理元素: <${element.tagName.toLowerCase()}>`)
        replaceTextNodes(child, text)
        textNodeFound = true
        break // 找到有文本的元素就停止
      }
    }
    
    // 如果没有找到任何文本节点，创建一个新的文本节点
    if (!textNodeFound && text !== '') {
      const textNode = document.createTextNode(text)
      node.appendChild(textNode)
      console.log(`        创建新文本节点: "${text}"`)
    }
  }
  
  console.log(`    单元格子节点数: ${cell.childNodes.length}, innerHTML: ${cell.innerHTML.substring(0, 100)}`)
  
  // 检查单元格是否有子元素
  if (cell.childNodes.length === 0) {
    // 如果没有子节点，直接设置文本
    console.log(`    单元格无子节点，直接设置文本: "${cell.textContent}" -> "${newText}"`)
    cell.textContent = newText
  } else {
    // 如果有子节点，保留格式，只修改文本
    console.log(`    单元格有子节点，保留格式，只修改文本`)
    replaceTextNodes(cell, newText)
  }
}

/**
 * 导出Excel文件
 */
export function exportExcel(data: any[][], filename: string, isWPS: boolean = false): void {
  const worksheet = XLSX.utils.aoa_to_sheet(data)
  const workbook = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Sheet1')
  
  // 生成文件名
  const timestamp = new Date().toISOString().slice(0, 10)
  const extension = isWPS ? 'et' : 'xlsx'
  const exportFilename = `${filename}_filled_${timestamp}.${extension}`
  
  XLSX.writeFile(workbook, exportFilename)
}

/**
 * 导出Word文件
 */
export async function exportWord(data: any[][], filenameWithExtension: string): Promise<void> {
  console.log('exportWord 被调用，数据行数:', data.length, '文件名:', filenameWithExtension)
  
  // 使用更简单的方法：生成 HTML 表格，然后用浏览器下载
  // Word (.doc/.docx) 和 WPS (.wps) 都可以直接打开包含表格的 HTML 文件
  const createHtmlDoc = () => {
    let html = `
      <html xmlns:o='urn:schemas-microsoft-com:office:office'
            xmlns:w='urn:schemas-microsoft-com:office:word'
            xmlns='http://www.w3.org/TR/REC-html40'>
      <head>
        <meta charset="utf-8">
        <title>${filenameWithExtension}</title>
        <style>
          table { border-collapse: collapse; width: 100%; }
          td, th { border: 1px solid #000; padding: 8px; text-align: left; }
        </style>
      </head>
      <body>
        <table>
    `
    
    data.forEach((row, rowIndex) => {
      html += '<tr>'
      row.forEach(cell => {
        html += `<td>${String(cell || '').replace(/</g, '&lt;').replace(/>/g, '&gt;')}</td>`
      })
      html += '</tr>'
    })
    
    html += `
        </table>
      </body>
      </html>
    `
    
    return html
  }
  
  // 生成文件名（保留扩展名）
  const timestamp = new Date().toISOString().slice(0, 10)
  const baseName = filenameWithExtension.replace(/\.[^/.]+$/, '')
  const extension = filenameWithExtension.split('.').pop()
  const exportFilename = `${baseName}_filled_${timestamp}.${extension}`
  
  console.log('创建 HTML 内容，文件名:', exportFilename)
  
  // 创建 HTML 内容
  const htmlContent = createHtmlDoc()
  
  console.log('HTML 内容长度:', htmlContent.length)
  
  // 创建 Blob
  const blob = new Blob([htmlContent], { 
    type: 'application/msword'
  })
  
  console.log('Blob 创建成功，大小:', blob.size)
  
  // 创建下载链接
  const url = URL.createObjectURL(blob)
  const link = document.createElement('a')
  link.href = url
  link.download = exportFilename
  link.style.display = 'none'
  
  console.log('准备触发下载，URL:', url)
  
  // 添加到 DOM
  document.body.appendChild(link)
  
  // 触发下载
  link.click()
  
  console.log('下载链接已点击')
  
  // 清理
  setTimeout(() => {
    document.body.removeChild(link)
    URL.revokeObjectURL(url)
    console.log('清理完成')
  }, 100)
}

/**
 * 修改Word文件中的表格（保留完整HTML内容）
 * 用于数值替换模式：只修改表格数据，保留其他所有内容
 */
export async function modifyWordTable(
  originalHtml: string,
  filledData: any[][],
  filenameWithExtension: string
): Promise<void> {
  console.log('modifyWordTable 被调用，数据行数:', filledData.length, '文件名:', filenameWithExtension)
  console.log('filledData 内容（前5行）:')
  filledData.slice(0, 5).forEach((row, index) => {
    console.log(`  行 ${index}:`, row)
  })
  
  try {
    // 解析HTML
    const parser = new DOMParser()
    const doc = parser.parseFromString(originalHtml, 'text/html')
    
    // 查找所有表格
    const tables = doc.querySelectorAll('table')
    
    if (tables.length === 0) {
      console.warn('未找到表格，使用原始HTML导出')
      await exportHtml(originalHtml, filenameWithExtension)
      return
    }
    
    console.log(`找到 ${tables.length} 个表格，开始查找包含最多日期的表格`)
    
    // 【关键】使用与读取时相同的逻辑：选择包含最多日期的表格
    let bestTableIndex = 0
    let maxDateCount = 0
    
    for (let i = 0; i < tables.length; i++) {
      const table = tables[i]
      const rows = Array.from(table.querySelectorAll('tr'))
      let dateCount = 0
      
      // 检查所有单元格中的日期
      for (const row of rows) {
        const cells = Array.from(row.querySelectorAll('th, td'))
        for (const cell of cells) {
          const text = cell.textContent?.trim() || ''
          if (isDate(text)) {
            dateCount++
          }
        }
      }
      
      console.log(`  表格${i}: ${rows.length}行, ${dateCount}个日期`)
      
      if (dateCount > maxDateCount) {
        maxDateCount = dateCount
        bestTableIndex = i
      }
    }
    
    console.log(`✅ 选择表格${bestTableIndex}（包含${maxDateCount}个日期）`)
    
    // 获取最佳表格
    const table = tables[bestTableIndex]
    const rows = Array.from(table.querySelectorAll('tr'))
    
    console.log(`找到表格，开始修改（${rows.length}行）`)
    
    // 【关键】不是清空表格，而是在现有单元格中填充数据
    // 保持原有的表格结构和格式
    
    // 统计修改的单元格数量
    let updatedCellCount = 0
    let skippedCellCount = 0
    
    // 遍历填充数据的每一行
    for (let rowIndex = 0; rowIndex < filledData.length && rowIndex < rows.length; rowIndex++) {
      const filledRow = filledData[rowIndex]
      const tableRow = rows[rowIndex]
      const cells = Array.from(tableRow.querySelectorAll('th, td'))
      
      console.log(`  处理行 ${rowIndex}: filledData=${JSON.stringify(filledRow)}, 表格单元格数=${cells.length}`)
      
      // 遍历每一列
      for (let colIndex = 0; colIndex < filledRow.length && colIndex < cells.length; colIndex++) {
        const filledCell = filledRow[colIndex]
        const tableCell = cells[colIndex] as HTMLElement
        const originalText = tableCell.textContent?.trim() || ''
        
        console.log(`    列 ${colIndex}: 原始值="${originalText}", 新值="${filledCell}"`)
        
        // 【关键】如果新值不为空，则使用新值；否则保持原值
        // 但要注意，如果新值是空字符串但原值也有值，应该保持原值
        // 这里假设 filledData 已经正确处理了这种情况（保留了原始数据）
        
        if (filledCell !== undefined && filledCell !== null) {
          const newCellText = String(filledCell).trim()
          
          // 如果新值不为空字符串，则使用新值
          // 否则，保持原值（可能是空字符串或有值）
          if (newCellText !== '') {
            // 【关键】保留原有格式，只修改文本内容
            // 不使用 textContent（会删除所有格式），而是修改文本节点
            replaceCellText(tableCell, newCellText)
            console.log(`      ✅ 更新: "${originalText}" -> "${newCellText}"`)
            updatedCellCount++
          } else {
            console.log(`      ⏭️ 保持原值: "${originalText}" (新值为空)`)
            skippedCellCount++
          }
        } else {
          console.log(`      ⏭️ 保持原值: "${originalText}" (新值为undefined/null)`)
          skippedCellCount++
        }
      }
    }
    
    console.log(`表格修改完成：共更新 ${updatedCellCount} 个单元格，跳过 ${skippedCellCount} 个单元格`)
    
    // 生成修改后的HTML
    // 【关键】保留完整的HTML结构，包括<head>标签和样式
    const modifiedHtml = doc.documentElement.outerHTML
    
    console.log('表格修改完成，HTML长度:', modifiedHtml.length)
    
    // 导出修改后的HTML
    await exportHtml(modifiedHtml, filenameWithExtension)
  } catch (error) {
    console.error('修改表格失败，使用原始HTML:', error)
    await exportHtml(originalHtml, filenameWithExtension)
  }
}

/**
 * 处理段落格式：将前两行合并成标题，第三行顶格
 */
function processParagraphFormat(html: string): string {
  console.log('开始处理段落格式')
  
  // 使用 DOMParser 解析 HTML
  const parser = new DOMParser()
  const doc = parser.parseFromString(html, 'text/html')
  
  // 查找所有段落（排除表格中的段落）
  const paragraphs = Array.from(doc.querySelectorAll('body > p') as NodeListOf<HTMLElement>).filter(
    p => !p.closest('table')
  )
  
  console.log(`找到 ${paragraphs.length} 个段落（表格外）`)
  
  if (paragraphs.length >= 2) {
    const firstPara = paragraphs[0]
    const secondPara = paragraphs[1]
    
    const firstText = firstPara.textContent?.trim() || ''
    const secondText = secondPara.textContent?.trim() || ''
    
    console.log('第一行:', firstText)
    console.log('第二行:', secondText)
    
    // 检查是否包含冒号（中文冒号"："或英文冒号":"）
    const firstHasColon = firstText.includes('：') || firstText.includes(':')
    const secondHasColon = secondText.includes('：') || secondText.includes(':')
    
    console.log(`第一行包含冒号: ${firstHasColon}`)
    console.log(`第二行包含冒号: ${secondHasColon}`)
    
    if (firstHasColon || secondHasColon) {
      // 如果有冒号，不合并，单独处理
      console.log('检测到冒号，不合并标题，单独处理')
      
      // 第一行如果包含冒号，设置为顶格
      if (firstHasColon) {
        firstPara.style.textIndent = '0'
        firstPara.classList.add('no-indent')
        console.log('第一行设置为顶格')
      } else {
        // 第一行不包含冒号，设置为标题
        const titleElement = doc.createElement('h1')
        titleElement.textContent = firstText
        titleElement.style.textAlign = 'center'
        firstPara.replaceWith(titleElement)
        console.log('第一行设置为标题（居中）')
      }
      
      // 第二行如果包含冒号，设置为顶格
      if (secondHasColon) {
        secondPara.style.textIndent = '0'
        secondPara.classList.add('no-indent')
        console.log('第二行设置为顶格')
      } else {
        // 第二行不包含冒号，设置为标题
        const titleElement = doc.createElement('h1')
        titleElement.textContent = secondText
        titleElement.style.textAlign = 'center'
        secondPara.replaceWith(titleElement)
        console.log('第二行设置为标题（居中）')
      }
    } else {
      // 都不包含冒号，合并成标题
      const titleText = firstText + secondText
      console.log('前两行合并:', titleText)
      
      // 创建标题元素
      const titleElement = doc.createElement('h1')
      titleElement.textContent = titleText
      titleElement.style.textAlign = 'center'
      
      // 替换第一个段落为标题
      firstPara.replaceWith(titleElement)
      
      // 删除第二个段落
      secondPara.remove()
    }
    
    // 第三段落顶格（不缩进）
    if (paragraphs.length >= 3) {
      const thirdPara = paragraphs[2]
      if (thirdPara) {
        thirdPara.style.textIndent = '0'
        thirdPara.classList.add('no-indent')
        console.log('第三段落设置为顶格')
      }
    }
  }
  
  // 找到第一次出现冒号的行，该行之后的下一行空两格
  let firstColonIndex = -1
  for (let i = 0; i < paragraphs.length; i++) {
    const para = paragraphs[i]
    const text = para.textContent?.trim() || ''
    if (text.includes('：') || text.includes(':')) {
      firstColonIndex = i
      console.log(`找到第一次出现冒号的段落: 索引${i}, 文本: "${text.substring(0, 20)}${text.length > 20 ? '...' : ''}"`)
      break
    }
  }
  
  // 设置第一次出现冒号之后的那一行空两格
  if (firstColonIndex !== -1 && firstColonIndex + 1 < paragraphs.length) {
    const nextPara = paragraphs[firstColonIndex + 1]
    if (nextPara) {
      nextPara.style.textIndent = '2em'
      console.log(`设置第${firstColonIndex + 2}段（冒号后的下一段）空两格`)
    }
  }
  
  // 返回处理后的 body.innerHTML
  return doc.body.innerHTML
}

/**
 * 【新增】替换最后一行的日期为当前日期
 * 查找最后一行中的日期格式（如：2024年1月15日、2024/1/15、2024-01-15等）并替换为当前日期
 */
function replaceLastLineDate(html: string): string {
  console.log('开始替换最后一行日期')
  
  // 使用 DOMParser 解析 HTML
  const parser = new DOMParser()
  const doc = parser.parseFromString(html, 'text/html')
  
  // 查找所有段落（排除表格中的段落）
  const paragraphs = Array.from(doc.querySelectorAll('body > p') as NodeListOf<HTMLElement>).filter(
    p => !p.closest('table')
  )
  
  console.log(`找到 ${paragraphs.length} 个段落（表格外）`)
  
  if (paragraphs.length === 0) {
    console.log('没有找到段落，跳过日期替换')
    return html
  }
  
  // 获取最后一行（最后一个段落）
  const lastPara = paragraphs[paragraphs.length - 1]
  const originalText = lastPara.textContent || ''
  
  console.log('最后一行原始文本:', originalText)
  
  // 获取当前日期
  const now = new Date()
  const year = now.getFullYear()
  const month = now.getMonth() + 1
  const day = now.getDate()
  
  // 格式化为中文日期格式
  const currentDateStr = `${year}年${month}月${day}日`
  console.log('当前日期:', currentDateStr)
  
  // 定义日期匹配模式
  // 支持：2024年1月15日、2024年01月15日、2024/1/15、2024-01-15、2024.1.15等
  const datePatterns = [
    // 中文格式：2024年1月15日 或 2024年01月15日
    /(\d{4})年(\d{1,2})月(\d{1,2})日/g,
    // 斜杠格式：2024/1/15 或 2024/01/15
    /(\d{4})\/(\d{1,2})\/(\d{1,2})/g,
    // 横线格式：2024-01-15 或 2024-1-15
    /(\d{4})-(\d{1,2})-(\d{1,2})/g,
    // 点格式：2024.1.15 或 2024.01.15
    /(\d{4})\.(\d{1,2})\.(\d{1,2})/g
  ]
  
  let newText = originalText
  let replaced = false
  
  // 尝试匹配各种日期格式
  for (const pattern of datePatterns) {
    if (pattern.test(originalText)) {
      console.log(`  匹配到日期格式: ${pattern}`)
      // 重置正则表达式（因为test会改变lastIndex）
      pattern.lastIndex = 0
      
      // 替换为当前日期（保持原有格式）
      newText = originalText.replace(pattern, (match, y, m, d) => {
        console.log(`    替换: "${match}" -> "${currentDateStr}"`)
        replaced = true
        return currentDateStr
      })
      
      if (replaced) break
    }
  }
  
  if (replaced) {
    // 更新段落文本
    lastPara.textContent = newText
    console.log('最后一行日期替换完成:', newText)
  } else {
    console.log('最后一行未找到日期格式，尝试其他方式')
    
    // 如果段落中只包含年份（如"2024年"），也替换为当前年份
    const yearPattern = /(\d{4})年/g
    if (yearPattern.test(originalText)) {
      yearPattern.lastIndex = 0
      newText = originalText.replace(yearPattern, `${year}年`)
      lastPara.textContent = newText
      console.log('最后一行年份替换完成:', newText)
      replaced = true
    }
  }
  
  // 返回处理后的 HTML
  return doc.body.innerHTML
}

/**
 * 导出 HTML 为 Word 文件
 * 用于文本替换模式
 */
export async function exportHtml(html: string, filename: string): Promise<void> {
  try {
    console.log('开始导出 HTML 为 Word 文件')
    console.log('HTML 长度:', html.length)
    console.log('文件名:', filename)
    
    // 检查传入的 HTML 是否已经是完整的 HTML 文档
    // 完整的 HTML 文档应该同时包含 <html> 和 <head> 标签
    const hasHtmlTag = html.includes('<html') || html.includes('<HTML')
    const hasHeadTag = html.includes('<head>') || html.includes('<HEAD>')
    const isCompleteHtml = hasHtmlTag && hasHeadTag
    
    console.log(`HTML 检测: 包含<html>=${hasHtmlTag}, 包含<head>=${hasHeadTag}, 完整文档=${isCompleteHtml}`)
    console.log(`HTML 前200字符: ${html.substring(0, 200)}`)
    
    // 定义基础样式，确保标题居中和段落缩进
    const baseStyles = `
    /* 确保标题居中 */
    h1, h2, h3, h4, h5, h6 {
      text-align: center !important;
    }
    
    /* 确保段落首行缩进两个汉字（空两格） */
    p {
      text-indent: 2em !important;
    }
    
    /* 表格单元格不缩进（表格内容不需要段落缩进） */
    td p, th p {
      text-indent: 0 !important;
    }
    
    /* 顶格段落（第三行）不缩进 */
    .no-indent {
      text-indent: 0 !important;
    }
  `
    
    let bodyContent: string
    let existingStyles: string = ''
    
    if (isCompleteHtml) {
      // 如果是完整的 HTML 文档，提取 body 内容
      const bodyStart = html.indexOf('<body')
      const bodyEnd = html.indexOf('</body>')
      
      if (bodyStart !== -1 && bodyEnd !== -1) {
        // 提取 <body> 标签内的内容
        const bodyTagStart = html.indexOf('>', bodyStart) + 1
        bodyContent = html.substring(bodyTagStart, bodyEnd)
        console.log('从完整 HTML 中提取 body 内容')
        
        // 检查是否有现有样式
        const headEnd = html.indexOf('</head>')
        const headStart = html.indexOf('<head')
        if (headStart !== -1 && headEnd !== -1 && headStart < headEnd) {
          const styleStart = html.indexOf('<style', headStart)
          const styleEnd = html.indexOf('</style>', styleStart)
          if (styleStart !== -1 && styleEnd !== -1 && styleStart < headEnd) {
            const styleTagEnd = html.indexOf('>', styleStart) + 1
            existingStyles = html.substring(styleTagEnd, styleEnd)
            console.log('找到现有样式')
          }
        }
      } else {
        bodyContent = html
        console.log('无法提取 body，使用整个 HTML')
      }
    } else {
      // 如果不是完整的文档，直接使用
      bodyContent = html
      console.log('使用 HTML 作为 body 内容')
    }
    
    // 处理段落格式：前两行合并成标题，第三行顶格
    console.log('开始处理段落格式')
    bodyContent = processParagraphFormat(bodyContent)
    
    // 【新增】替换最后一行的日期为当前日期
    console.log('开始处理最后一行日期替换')
    bodyContent = replaceLastLineDate(bodyContent)
    
    // 组合完整的 HTML
    const htmlContent = `
<!DOCTYPE html>
<html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word'>
<head>
  <meta charset="utf-8">
  <title>${filename}</title>
  <style>
    ${existingStyles}
    ${baseStyles}
  </style>
</head>
<body>
${bodyContent}
</body>
</html>
    `
    console.log('HTML 内容已处理并包装成完整文档')
    
    // 创建 Blob（使用 .doc 扩展名，这样 Word 可以直接打开）
    const blob = new Blob([htmlContent], { type: 'application/msword' })
    
    // 创建下载链接
    const url = URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    // 直接使用传入的 filename（已包含正确扩展名）
    link.download = filename
    
    // 添加到 DOM
    document.body.appendChild(link)
    
    // 触发下载
    link.click()
    
    console.log('Word 文件导出成功:', filename)
    
    // 清理
    setTimeout(() => {
      document.body.removeChild(link)
      URL.revokeObjectURL(url)
    }, 100)
    
  } catch (error) {
    console.error('导出 Word 文件失败:', error)
    throw new Error('导出 Word 文件失败，请重试')
  }
}

/**
 * 根据文件类型导出文件
 */
export async function exportFile(data: any[][], filename: string, fileType: 'excel' | 'word' | 'wps-et' | 'wps-doc'): Promise<void> {
  try {
    if (fileType === 'word' || fileType === 'wps-doc') {
      // Word 和 WPS 文档使用相同的导出逻辑
      const extension = fileType === 'wps-doc' ? 'wps' : 'docx'
      await exportWord(data, `${filename}.${extension}`)
    } else {
      // Excel 和 WPS 表格使用相同的导出逻辑
      const extension = fileType === 'wps-et' ? 'et' : 'xlsx'
      exportExcel(data, filename, fileType === 'wps-et')
    }
  } catch (error) {
    console.error('导出文件失败:', error)
    throw new Error('导出文件失败，请重试')
  }
}

/**
 * 授信规则数据接口
 */
export interface CreditData {
  organization: string // 机构名称
  fields: Record<string, number> // 字段名及其数值
  totalCredit: number // 授信总额
  groupMembers: Array<{ // 集团成员信息
    organization: string
    fields: Record<string, number>
    totalCredit: number
  }> // 集团内的所有成员
}

/**
 * 检查文件名是否包含"授信"
 */
export function isCreditFile(fileName: string): boolean {
  return fileName.includes('授信')
}

/**
 * 处理授信规则
 * 从"单体"工作表中读取机构授信数据，并在目标HTML中替换对应文本
 * 
 * @param sourceFile 源文件（Excel）
 * @param targetHtml 目标文件的HTML内容
 * @param targetData 目标文件的解析数据
 * @returns 替换后的HTML
 */
export async function applyCreditRule(
  sourceFile: File,
  targetHtml: string,
  targetData: ExcelData
): Promise<string> {
  console.log('=== 开始应用授信规则 ===')
  console.log('源文件名:', sourceFile.name)
  
  // 读取所有工作表
  const workbook = await XLSX.read(await sourceFile.arrayBuffer(), { type: 'array' })
  console.log('所有工作表名称:', workbook.SheetNames)
  
  let creditData: CreditData[] = []
  let isGroupData = false
  
  // 先读取"单体"工作表
  let singleMatchedOrg: CreditData | null = null
  if (workbook.SheetNames.includes('单体')) {
    console.log('读取"单体"工作表...')
    const singleData = await readCreditSheetByType(sourceFile, '单体')
    if (singleData.length > 0) {
      console.log(`"单体"工作表找到 ${singleData.length} 条数据`)
      
      // 在目标文件中查找是否有匹配的机构
      singleMatchedOrg = findMatchingOrganization(singleData, targetData, targetHtml)
      if (singleMatchedOrg) {
        console.log(`在"单体"工作表中找到匹配机构: ${singleMatchedOrg.organization}`)
        creditData = singleData
      } else {
        console.log(`在"单体"工作表中未找到匹配机构`)
      }
    }
  } else {
    console.log('文件中没有"单体"工作表')
  }
  
  // 如果单体中没有匹配，再去"集团"工作表中查找
  const groupSheetName = workbook.SheetNames.find(name => name.trim() === '集团')
  if (!singleMatchedOrg && groupSheetName) {
    console.log('单体表未匹配到机构，读取"集团"工作表...')
    const groupData = await readCreditSheetByType(sourceFile, groupSheetName)
    if (groupData.length > 0) {
      console.log(`"集团"工作表找到 ${groupData.length} 条数据`)
      
      // 在目标文件中查找是否有匹配的机构
      const matchedOrg = findMatchingOrganization(groupData, targetData, targetHtml)
      if (matchedOrg) {
        console.log(`在"集团"工作表中找到匹配机构: ${matchedOrg.organization}`)
        creditData = groupData
        isGroupData = true
      } else {
        console.log(`在"集团"工作表中未找到匹配机构`)
      }
    }
  }
  
  // 检查授信文件中是否有"集团"工作表，如果有，则使用集团工作表生成同业客户文本
  const hasGroupSheet = workbook.SheetNames.some(name => name.trim() === '集团')
  console.log(`授信文件中是否有"集团"工作表: ${hasGroupSheet}`)
  
  // 始终使用集团工作表生成同业客户文本（不管机构是从单体表还是集团表匹配）
  // 授信数据从匹配到的工作表获取，同业客户文本从集团工作表获取
  const useGroupForPeerText = hasGroupSheet
  console.log(`是否使用集团工作表生成同业客户文本: ${useGroupForPeerText}`)
  
  console.log('最终使用的授信数据:', creditData)
  console.log('是否使用集团工作表生成同业客户文本:', useGroupForPeerText)
  
  if (creditData.length === 0) {
    console.log('未找到授信数据，跳过授信规则')
    return targetHtml
  }
  
  // 在目标HTML中查找并替换文本
  // 如果有集团工作表，始终传入workbook以生成同业客户文本
  const replacedHtml = replaceCreditText(targetHtml, creditData, targetData, useGroupForPeerText ? workbook : null)
  console.log('授信规则应用完成')
  
  return replacedHtml
}

/**
 * 读取指定工作表中的授信数据
 * @param sourceFile 源文件
 * @param sheetName 工作表名称（"单体"或"集团"）
 */
async function readCreditSheetByType(sourceFile: File, sheetName: string): Promise<CreditData[]> {
  console.log(`=== 读取"${sheetName}"工作表 ===`)
  
  try {
    // 获取所有行（包括表头）
    const workbook = await XLSX.read(await sourceFile.arrayBuffer(), { type: 'array' })
    
    // 列出所有工作表名称
    console.log('所有工作表名称:', workbook.SheetNames)
    
    const worksheet = workbook.Sheets[sheetName]
    if (!worksheet) {
      console.warn(`未找到"${sheetName}"工作表`)
      console.warn(`可用的工作表: ${workbook.SheetNames.join(', ')}`)
      return []
    }
    
    // 转换为二维数组
    const rawData = XLSX.utils.sheet_to_json<string[]>(worksheet, { header: 1 })
    console.log('原始数据行数:', rawData.length)
    
    if (rawData.length < 4) {
      console.warn('数据行数不足，无法解析（需要至少4行：前3行+数据）')
      return []
    }
    
    // 第3行是表头（索引2），从第4行开始是数据（索引3）
    const headers = rawData[2]
    console.log('表头（第3行）:', headers)
    
    // 列索引定义
    const PARENT_COL_INDEX = 1  // 母公司名称列（第2列，索引1）- 用于检测合并单元格
    
    // 对于集团表：机构名称在第4列（索引3），母公司在第2列（索引1）
    // 对于单体表：机构名称在第2列（索引1）
    const ORG_COL_INDEX = sheetName === '单体' ? 1 : 3  // 机构名称列
    
    // 授信总额列：单体在第4列（索引3），集团在第5列（索引4）
    const TOTAL_COL_INDEX = sheetName === '单体' ? 3 : 4
    
    // 字段开始列：单体从第5列（索引4）开始，集团从第6列（索引5）开始
    const FIELD_START_COL = sheetName === '单体' ? 4 : 5
    
    console.log(`工作表: ${sheetName}`)
    if (sheetName === '集团') {
      console.log(`母公司列: 第${PARENT_COL_INDEX + 1}列 (索引${PARENT_COL_INDEX}) - 用于检测合并单元格`)
      console.log(`机构名称列: 第${ORG_COL_INDEX + 1}列 (索引${ORG_COL_INDEX}) - 读取实际机构名称`)
    } else {
      console.log(`机构名称列: 第${ORG_COL_INDEX + 1}列 (索引${ORG_COL_INDEX})`)
    }
    console.log(`授信总额列: 第${TOTAL_COL_INDEX + 1}列 (索引${TOTAL_COL_INDEX})`)
    console.log(`字段开始列: 第${FIELD_START_COL + 1}列 (索引${FIELD_START_COL})`)
    
    // 读取合并单元格信息（集团表读取第2列的合并，单体表读取机构列的合并）
    const merges = worksheet['!merges'] || []
    console.log(`找到 ${merges.length} 个合并单元格`)
    // 限制日志输出，只显示前20个合并单元格
    if (merges.length > 0) {
      const mergeDetails = merges.slice(0, 20).map(m => `(${m.s.c},${m.s.r})到(${m.e.c},${m.e.r})`)
      if (merges.length > 20) {
        mergeDetails.push(`... 还有 ${merges.length - 20} 个合并单元格`)
      }
      console.log(`所有合并单元格详情:`, mergeDetails)
    }
    
    // 构建行号到合并单元格的映射
    // 集团表：使用第2列（母公司列）的合并单元格
    // 单体表：使用第2列（机构列）的合并单元格
    const mergeCheckColIndex = sheetName === '集团' ? PARENT_COL_INDEX : ORG_COL_INDEX
    const rowToMerge = new Map<number, { s: number; e: number }>()
    let mergeMatchCount = 0
    for (const merge of merges) {
      if (merge.s.c === mergeCheckColIndex && merge.e.c === mergeCheckColIndex) {
        mergeMatchCount++
        for (let excelRow = merge.s.r; excelRow <= merge.e.r; excelRow++) {
          rowToMerge.set(excelRow, { s: merge.s.r, e: merge.e.r })
        }
        // 只记录前5个匹配的合并单元格
        if (mergeMatchCount <= 5) {
          console.log(`  ✅ 第${mergeCheckColIndex + 1}列合并单元格: Excel第${merge.s.r + 1}行到${merge.e.r + 1}行`)
        }
      }
    }
    if (mergeMatchCount > 5) {
      console.log(`  ... 还有 ${mergeMatchCount - 5} 个匹配的合并单元格`)
    }
    console.log(`\nrowToMerge 映射表: 共 ${rowToMerge.size} 行`)
    
    // 临时存储所有机构数据（用于构建集团成员关系）
    const allOrgData: Array<{
      rowIndex: number
      organization: string
      fields: Record<string, number>
      totalCredit: number
      mergeRange: { s: number; e: number } | null
    }> = []
    
    const creditData: CreditData[] = []
    
    // 从索引3开始（Excel第4行）遍历数据（跳过前3行表头）
    let processedCount = 0
    let skippedCount = 0
    for (let i = 3; i < rawData.length; i++) {
      const row = rawData[i]
      if (!row || row.length < TOTAL_COL_INDEX + 1) {
        skippedCount++
        continue
      }
      
      const organization = row[ORG_COL_INDEX]?.trim()
      
      if (!organization) {
        skippedCount++
        continue
      }
      
      // 提取字段数据
      const fields: Record<string, number> = {}
      let totalCredit = 0
      
      // 遍历所有列，提取字段数据（从字段开始列开始）
      for (let j = FIELD_START_COL; j < row.length; j++) {
        const fieldName = headers[j]?.trim()
        
        // 如果表头为空，跳过该列
        if (!fieldName) {
          continue
        }
        
        const value = row[j]
        
        if (value === undefined || value === null || value === '') {
          continue
        }
        
        // 解析数值
        const numValue = parseNumber(String(value))
        
        if (numValue !== null && numValue !== 0) {
          fields[fieldName] = numValue
        }
      }
      
      // 读取授信总额（第4列）
      const totalCreditValue = row[TOTAL_COL_INDEX]
      if (totalCreditValue !== undefined && totalCreditValue !== null && totalCreditValue !== '') {
        const numTotalCredit = parseNumber(String(totalCreditValue))
        if (numTotalCredit !== null) {
          totalCredit = numTotalCredit
        }
      }
      
      // 只记录前10条和最后5条处理的机构
      processedCount++
      const shouldLog = processedCount <= 10 || processedCount > rawData.length - 5
      
      if (shouldLog) {
        console.log(`  处理行 ${i + 1}: 机构="${organization}", 字段数=${Object.keys(fields).length}, 授信总额=${totalCredit}`)
      } else if (processedCount === 11) {
        console.log(`  ... 还有 ${rawData.length - 15} 行数据 ...`)
      }
      
      if (Object.keys(fields).length > 0) {
        // 获取合并单元格信息（XLSX库索引从0开始，与rawData索引一致）
        const mergeRange = rowToMerge.get(i) || null
        
        allOrgData.push({
          rowIndex: i,
          organization,
          fields,
          totalCredit,
          mergeRange
        })
        
        console.log(`  ✅ 机构: ${organization}, 字段数: ${Object.keys(fields).length}, 授信总额: ${totalCredit}, 合并: ${mergeRange ? `${mergeRange.s + 1}-${mergeRange.e + 1}` : '无'}`)
      }
    }
    
    // 构建集团成员关系
    const mergeToGroups = new Map<string, Array<typeof allOrgData[0]>>()
    for (const orgData of allOrgData) {
      if (orgData.mergeRange) {
        const mergeKey = `${orgData.mergeRange.s}-${orgData.mergeRange.e}`
        if (!mergeToGroups.has(mergeKey)) {
          mergeToGroups.set(mergeKey, [])
        }
        mergeToGroups.get(mergeKey)!.push(orgData)
      }
    }
    
    // 构建 CreditData，包含集团成员信息
    for (const orgData of allOrgData) {
      const groupMembers: Array<{
        organization: string
        fields: Record<string, number>
        totalCredit: number
      }> = []
      
      if (orgData.mergeRange) {
        const mergeKey = `${orgData.mergeRange.s}-${orgData.mergeRange.e}`
        const group = mergeToGroups.get(mergeKey) || []
        
        // 添加集团内所有成员（包括自己）
        for (const member of group) {
          groupMembers.push({
            organization: member.organization,
            fields: member.fields,
            totalCredit: member.totalCredit
          })
        }
        
        console.log(`    机构 "${orgData.organization}" 属于集团，包含 ${groupMembers.length} 个成员`)
      } else {
        // 单体客户，groupMembers 为空数组
        console.log(`    机构 "${orgData.organization}" 为单体客户`)
      }
      
      creditData.push({
        organization: orgData.organization,
        fields: orgData.fields,
        totalCredit: orgData.totalCredit,
        groupMembers: groupMembers.length > 0 ? groupMembers : []
      })
    }
    
    console.log(`  共处理 ${creditData.length} 个机构数据`)
    
    return creditData
  } catch (error) {
    console.error(`读取"${sheetName}"工作表失败:`, error)
    return []
  }
}

/**
 * 生成同业客户的授信文本
 * 
 * 从集团工作表中查找集团成员：
 * 1. 从第2列（B列）从上往下查找
 * 2. 遇到不是合并单元格的直接忽略
 * 3. 遇到合并单元格，去查看第4列（D列）该合并范围内的机构
 * 4. 如果这些机构里包含当前机构，说明这些机构就是集团成员
 * 
 * @param matchedOrganization - 当前匹配到的机构数据
 * @param workbook - 工作簿对象
 * @returns 同业客户授信文本，如"与A、B、C统一授信XX亿元"
 */
function generatePeerText(matchedOrganization: CreditData, workbook: any): string {
  console.log(`=== 生成同业客户文本 ===`)
  console.log(`  当前机构: ${matchedOrganization.organization}`)
  console.log(`  授信总额: ${matchedOrganization.totalCredit}`)
  console.log(`  【调试】workbook.SheetNames:`, workbook.SheetNames)
  
  try {
    // 查找"集团"工作表（支持带空格的工作表名）
    const groupSheetName = workbook.SheetNames.find((name: string) => name.trim() === '集团')
    if (!groupSheetName) {
      console.log(`  ⚠️ 未找到"集团"工作表，返回空字符串`)
      return ''
    }
    
    // 读取"集团"工作表
    const worksheet = workbook.Sheets[groupSheetName]
    if (!worksheet) {
      console.log(`  ⚠️ 未找到"集团"工作表，返回空字符串`)
      return ''
    }
    
    // 转换为二维数组
    const rawData = XLSX.utils.sheet_to_json<string[]>(worksheet, { header: 1 })
    console.log(`  集团工作表原始数据行数: ${rawData.length}`)
    
    if (rawData.length < 4) {
      console.log(`  ⚠️ 数据行数不足，返回空字符串`)
      return ''
    }
    
    // 读取合并单元格信息（第1列，索引0，从第4行开始合并）
    const merges = worksheet['!merges'] || []
    console.log(`  找到 ${merges.length} 个合并单元格`)
    if (merges.length > 0 && merges.length <= 20) {
      console.log(`  所有合并单元格详情:`)
      for (let i = 0; i < merges.length; i++) {
        const m = merges[i]
        const colChar = String.fromCharCode(65 + m.s.c)
        const endColChar = String.fromCharCode(65 + m.e.c)
        console.log(`    合并单元格${i+1}: ${colChar}${m.s.r+1}:${endColChar}${m.e.r+1}`)
      }
    } else if (merges.length > 20) {
      console.log(`  合并单元格太多(${merges.length}个)，跳过详情输出`)
    }
    
    const PARENT_COL_INDEX = 1  // 母公司列（第2列，索引1，从第4行开始合并）
    const ORG_COL_INDEX = 3  // 机构列（第4列，索引3）
    const TOTAL_COL_INDEX = 4  // 授信总额列（第5列，索引4）
    
    console.log(`  开始查找包含 "${matchedOrganization.organization}" 的合并范围...`)
    
    // 收集所有包含当前机构的合并单元格
    const matchingMerges: Array<{merge: any, startRow: number, endRow: number, orgsInMerge: string[]}> = []
    
    // 从第2列（B列）从上往下查找包含当前机构的合并范围
    let checkedMergeCount = 0
    for (const merge of merges) {
      // 只检查第2列（B列，母公司列）的合并单元格
      if (merge.s.c === PARENT_COL_INDEX && merge.e.c === PARENT_COL_INDEX) {
        checkedMergeCount++
        const startRow = merge.s.r + 1
        const endRow = merge.e.r + 1
        
        // 检查该合并范围内的第4列是否有当前机构
        let foundCurrentOrg = false
        const orgsInMerge: string[] = []
        
        // 遍历合并单元格的Excel行号范围
        for (let excelRow = merge.s.r + 1; excelRow <= merge.e.r + 1; excelRow++) {
          // 【修复】正确的索引转换：Excel行号-1 = 数组索引
          // Excel第1行对应数组索引0，Excel第4行对应数组索引3
          const rowIndex = excelRow - 1
          if (rowIndex < 0 || rowIndex >= rawData.length) continue
          
          const row = rawData[rowIndex]
          if (!row || row.length <= ORG_COL_INDEX) continue
          
          const org = row[ORG_COL_INDEX]?.trim()
          // 提取所有D列的非空机构名称（不管B列是否为空，因为合并单元格中只有第一个单元格有B列值）
          if (org && org !== '') {
            orgsInMerge.push(org)
            if (org === matchedOrganization.organization) {
              foundCurrentOrg = true
            }
          }
        }
        
        if (foundCurrentOrg) {
          console.log(`  ✅ B列合并单元格 Excel第${startRow}行到${endRow}行 包含当前机构，机构数: ${orgsInMerge.length}`)
          matchingMerges.push({
            merge,
            startRow,
            endRow,
            orgsInMerge
          })
        }
      }
    }
    console.log(`  检查了 ${checkedMergeCount} 个B列合并单元格，找到 ${matchingMerges.length} 个包含当前机构的`)
    
    // 【新增】处理B列是公式引用的情况（如平安集团B88=D90）
    // 如果没找到合并单元格，尝试通过B列值匹配D列来识别集团
    if (matchingMerges.length === 0) {
      console.log(`  ⚠️ 未找到B列合并单元格，尝试通过B列值匹配D列识别集团...`)
      
      // 查找当前机构所在行
      let currentOrgRow = -1
      for (let r = 3; r < rawData.length; r++) {
        const row = rawData[r]
        if (!row || row.length <= ORG_COL_INDEX) continue
        
        const org = row[ORG_COL_INDEX]?.trim()
        if (org === matchedOrganization.organization) {
          currentOrgRow = r
          break
        }
      }
      
      if (currentOrgRow >= 0) {
        // 【修复】向上查找B列有值的行（因为当前行B列可能为空）
        let bColumnValue = ''
        let parentRow = -1  // 【修复】将 parentRow 定义移到外部
        for (let r = currentOrgRow; r >= 3; r--) {
          const row = rawData[r]
          if (!row) continue
          const bVal = row[PARENT_COL_INDEX]?.trim()
          if (bVal && bVal !== '') {
            bColumnValue = bVal
            console.log(`  ✅ 找到当前机构在行${currentOrgRow + 1}，向上查找到B列值: "${bColumnValue}"（行${r + 1}）`)
            break
          }
        }
        
        if (!bColumnValue) {
          console.log(`  ⚠️ 无法找到B列值，跳过`)
        } else {
          // 在D列中查找值等于B列值的行（即"母公司"行）
          for (let r = 3; r < rawData.length; r++) {
            const row = rawData[r]
            if (!row || row.length <= ORG_COL_INDEX) continue
            
            const dColumnValue = row[ORG_COL_INDEX]?.trim()
            if (dColumnValue === bColumnValue && dColumnValue !== '') {
              parentRow = r
              console.log(`  ✅ 找到母公司行: ${r + 1}，D列值: "${dColumnValue}"`)
              break
            }
          }
        }  // <-- 添加 else 块的闭合括号
        
        // 如果找到了母公司行，收集该"块"的所有机构
        if (parentRow >= 0) {
          // 【修复】正确的块范围查找逻辑：
          // 向上找到A列（序号列）有值的行为块开始
          // 向下找到下一个A列有值的行为块结束
          let blockStart = parentRow
          let blockEnd = parentRow
          
          // 向上查找块开始（A列有值的行）
          for (let r = parentRow; r >= 3; r--) {
            const row = rawData[r]
            if (!row) continue
            
            // A列有序号，说明是块的第一个机构行
            if (row[0] !== undefined && row[0] !== null && row[0] !== '') {
              blockStart = r
              console.log(`  ✅ 向上找到块开始行: ${r + 1} (A列有值: ${row[0]})`)
              break
            }
          }
          
          // 向下查找块结束（下一个A列有值的行前一行）
          for (let r = parentRow + 1; r < rawData.length; r++) {
            const row = rawData[r]
            if (!row) continue
            
            // A列有序号，说明是下一个块的开始
            if (row[0] !== undefined && row[0] !== null && row[0] !== '') {
              blockEnd = r - 1
              console.log(`  ✅ 向下找到块结束行: ${blockEnd + 1} (下一行${r + 1}的A列有值)`)
              break
            }
            // 如果D列有值，扩展块范围
            if (row[ORG_COL_INDEX] !== undefined && row[ORG_COL_INDEX] !== null && row[ORG_COL_INDEX] !== '') {
              blockEnd = r
            }
          }
          
          console.log(`  ✅ 识别到集团块范围: 行${blockStart + 1} 到 行${blockEnd + 1}`)
          
          // 收集该块内所有D列的机构
          const orgsInBlock: string[] = []
          for (let r = blockStart; r <= blockEnd; r++) {
            const row = rawData[r]
            if (!row || row.length <= ORG_COL_INDEX) continue
            
            const org = row[ORG_COL_INDEX]?.trim()
            if (org && org !== '') {
              orgsInBlock.push(org)
            }
          }
          
          console.log(`  ✅ 块内机构: [${orgsInBlock.map((o, i) => `${i+1}.${o}"`).join(', ')}]`)
          
          // 如果当前机构在该块内，使用该块作为集团成员
          if (orgsInBlock.includes(matchedOrganization.organization)) {
            console.log(`  ✅ 当前机构在识别的集团块内，使用此块生成同业客户文本`)
            matchingMerges.push({
              merge: { s: { r: blockStart, c: PARENT_COL_INDEX }, e: { r: blockEnd, c: PARENT_COL_INDEX } },
              startRow: blockStart + 1,
              endRow: blockEnd + 1,
              orgsInMerge: orgsInBlock
            })
          }
        }
      }
    }
    
    console.log(`  找到 ${matchingMerges.length} 个包含当前机构的合并单元格`)
    
    // 【修复】检查是否找到匹配的合并单元格
    if (matchingMerges.length === 0) {
      console.log(`  ⚠️ 未找到包含当前机构的合并单元格，跳过同业客户文本生成`)
      return ''
    }
    
    // 使用最后一个包含当前机构的合并单元格（通常是更具体的分组）
    const selectedMerge = matchingMerges[matchingMerges.length - 1]
    console.log(`  ✅ 使用第 ${matchingMerges.length} 个合并单元格（最后一个）`)
    console.log(`  ✅ 选中的合并单元格包含机构:`, selectedMerge.orgsInMerge)
    console.log(`  ✅ 选择的合并范围: Excel第${selectedMerge.startRow}行到第${selectedMerge.endRow}行`)
    
    const merge = selectedMerge.merge
    let orgsInMerge = selectedMerge.orgsInMerge
    const startRow = selectedMerge.startRow
    const endRow = selectedMerge.endRow
    
    // 特殊处理：如果包含上海国际信托有限公司且当前合并单元格只有1个机构，需要包含下一个合并单元格的所有机构
    if (matchedOrganization.organization === '上海国际信托有限公司' && orgsInMerge.length === 1) {
      console.log(`  ⚠️ 检测到上海国际信托有限公司且当前合并单元格只有1个机构，需要查找下一个合并单元格`)
      
      // 找到当前合并单元格在 merges 数组中的索引
      const currentMergeIndex = merges.findIndex(
        (m: any) => m.s.c === PARENT_COL_INDEX && m.e.c === PARENT_COL_INDEX && 
        m.s.r === merge.s.r && m.e.r === merge.e.r
      )
      
      if (currentMergeIndex !== -1 && currentMergeIndex + 1 < merges.length) {
        const nextMerge = merges[currentMergeIndex + 1]
        // 检查下一个合并单元格是否也是B列的
        if (nextMerge.s.c === PARENT_COL_INDEX && nextMerge.e.c === PARENT_COL_INDEX) {
          console.log(`  ✅ 找到下一个B列合并单元格: Excel第${nextMerge.s.r + 1}行到${nextMerge.e.r + 1}行`)
          
          // 提取下一个合并单元格中的所有机构
          for (let nextRow = nextMerge.s.r; nextRow <= nextMerge.e.r; nextRow++) {
            // 【修复】正确的索引转换：Excel行号-1 = 数组索引
            const rowIndex = nextRow
            if (rowIndex < 0 || rowIndex >= rawData.length) continue
            
            const row = rawData[rowIndex]
            if (!row || row.length <= ORG_COL_INDEX) continue
            
            const org = row[ORG_COL_INDEX]?.trim()
            if (org && org !== '') {
              console.log(`  ✅ 从下一个合并单元格提取机构（Excel第${nextRow}行）: ${org}`)
              orgsInMerge = [...orgsInMerge, org]
            }
          }
        }
      }
    }
    
    // 获取表头（索引2，Excel第3行）
    const headers = rawData[2] || []
    console.log(`  集团工作表表头列数: ${headers.length}`)
    console.log(`  表头前10列: ${headers.slice(0, 10).map((h, i) => `列${i+1}="${h}"`).join(', ')}`)
    
    // 业务字段从第6列开始（索引5），排除序号、集团客户母公司、集团授信额度、机构、授信总额
    const fieldStartIndex = 5  // 第6列（索引5）开始是业务字段
    const fieldHeaders = headers.slice(fieldStartIndex)
    console.log(`  业务字段数量: ${fieldHeaders.length}`)
    console.log(`  业务字段: ${fieldHeaders.slice(0, 5).map((h, i) => `${i+1}.${h}"`).join(', ')}${fieldHeaders.length > 5 ? '...' : ''}`)
    
    // 降级方案：如果从合并单元格和B列公式都没找到，从整个集团表查找同业机构
    if (matchingMerges.length === 0) {
      console.log(`  ⚠️ 未找到包含当前机构的合并范围，尝试从整个集团工作表查找同业机构`)
      
      const allOrgsInGroup = new Set<string>()
      for (let r = 1; r < rawData.length; r++) {
        const row = rawData[r]
        if (!row || row.length <= ORG_COL_INDEX) continue
        
        const org = row[ORG_COL_INDEX]?.trim()
        if (org && org !== '') {
          allOrgsInGroup.add(org)
        }
      }
      
      const peerOrgs = Array.from(allOrgsInGroup).filter(org => org !== matchedOrganization.organization)
      console.log(`  ✅ 从整个集团表找到 ${peerOrgs.length} 个同业机构`)
      console.log(`  ✅ 同业机构: [${peerOrgs.map((o, i) => `${i+1}.${o}`).join(', ')}]`)
      
      if (peerOrgs.length === 0) {
        console.log(`  ⚠️ 集团表中没有同业机构，返回空字符串`)
        return ''
      }
      
      const result = generatePeerTextFromOrgList(peerOrgs, rawData, headers, fieldStartIndex, TOTAL_COL_INDEX, ORG_COL_INDEX, matchedOrganization.organization)
      console.log(`  ✅ 生成的同业客户文本: "${result}"`)
      return result
    }
    
    // 存储每个集团的详细授信信息
    const orgDetails: Array<{orgName: string, totalCredit: number, fields: Array<{name: string, value: number}>}> = []
    let totalGroupCredit = 0
          
    for (const orgName of orgsInMerge) {
      console.log(`  [处理] 机构: "${orgName}"`)
      // 在整个 rawData 中查找该机构的授信总额和业务字段（不限于当前合并单元格）
      // 数据从索引1开始（Excel第4行），所以从索引1遍历
      for (let r = 1; r < rawData.length; r++) {
        const row = rawData[r]
        if (!row || row.length <= TOTAL_COL_INDEX) continue
        
        const org = row[ORG_COL_INDEX]?.trim()
        if (org === orgName && orgName && orgName.trim() !== '') {
          const totalCreditValue = row[TOTAL_COL_INDEX]
          console.log(`    [找到] Excel第${r+3}行: 授信总额原始值: ${totalCreditValue}`)
          
          if (totalCreditValue !== undefined && totalCreditValue !== null && totalCreditValue !== '') {
            const numTotalCredit = parseNumber(String(totalCreditValue))
            console.log(`    [解析] 授信总额: ${numTotalCredit}`)
            
            if (numTotalCredit !== null && numTotalCredit !== 0) {
              totalGroupCredit += numTotalCredit
              
              // 读取所有业务字段（从第6列开始）
              const fields: Array<{name: string, value: number}> = []
              for (let f = fieldStartIndex; f < headers.length && f < row.length; f++) {
                const fieldName = headers[f]?.trim()
                const fieldValue = row[f]
                // 【修复】跳过"授信总额"字段，避免重复显示
                if (fieldName === '授信总额') continue
                if (fieldName && fieldValue !== undefined && fieldValue !== null && fieldValue !== '') {
                  const numValue = parseNumber(String(fieldValue))
                  if (numValue !== null && numValue !== 0) {
                    fields.push({name: fieldName, value: numValue})
                    console.log(`      字段 "${fieldName}": ${numValue} 亿元`)
                  }
                }
              }
              
              // 确保机构名称不为空
              const cleanOrgName = orgName.trim()
              if (cleanOrgName) {
                orgDetails.push({
                  orgName: cleanOrgName,
                  totalCredit: numTotalCredit,
                  fields: fields
                })
                console.log(`    ✅ 添加机构 ${cleanOrgName}: 授信总额 ${numTotalCredit} 亿元, 业务字段 ${fields.length} 个`)
              } else {
                console.log(`    ⚠️ 机构名称为空，跳过`)
              }
              break // 找到后跳出循环
            } else {
              console.log(`    ⚠️ 授信总额为0或无效，跳过`)
            }
          } else {
            console.log(`    ⚠️ 授信总额值为空，跳过`)
          }
          break // 找到后跳出循环
        }
      }
    }
          
    console.log(`  集团授信总额: ${totalGroupCredit} 亿元`)
    console.log(`  集团成员数量: ${orgDetails.length}`)
    console.log(`  集团成员列表: [${orgDetails.map((d, i) => `${i+1}.${d.orgName}"`).join(', ')}]`)
    
    // 排除当前机构X（matchedOrganization.organization）
    const currentOrgName = matchedOrganization.organization.trim()
    const peerOrgs = orgDetails.filter(d => d.orgName !== currentOrgName)
    console.log(`  当前机构: "${currentOrgName}"`)
    console.log(`  同业客户数量: ${peerOrgs.length}`)
    console.log(`  同业客户列表: [${peerOrgs.map((d, i) => `${i+1}.${d.orgName}"`).join(', ')}]`)
    
    if (totalGroupCredit === 0 || peerOrgs.length === 0) {
      console.log(`  ⚠️ 集团授信总额为0或没有同业客户，返回空字符串`)
      return ''
    }
    
    // 生成详细文本：A字段1授信XX亿元，字段2授信XX亿元。。。；B字段1授信XX亿元，字段2授信XX亿元。。。统一授信XX亿元
    const orgTexts = peerOrgs.map(orgDetail => {
      if (orgDetail.fields.length === 0) {
        // 如果没有业务字段，只写机构名称
        return orgDetail.orgName
      } else {
        // 【修复】使用 toFixed(2) 保留两位小数
        const fieldTexts = orgDetail.fields.map(f => `${f.name}授信${Number(f.value).toFixed(2)}亿元`).join('，')
        return `${orgDetail.orgName}${fieldTexts}`
      }
    })
    
    // 【修复】使用 toFixed(2) 保留两位小数
    const result = `；与${orgTexts.join('；')}统一授信${Number(totalGroupCredit).toFixed(2)}亿元`
    console.log(`  ✅ 生成的同业客户文本: "${result}"`)
    return result
  } catch (error) {
    console.error(`  ❌ 生成同业客户文本失败:`, error)
    return ''
  }
}

/**
 * 在目标HTML中替换授信相关文本
 * 
 * 替换规则：
 * 查找"原有授信人民币...期限X年"
 * 替换为："原有授信人民币XX亿元，其中A XX亿元，B XX亿元，；期限X年"
 * 其中：
 *   - XX：授信总额
 *   - A、B：不为0的字段名称
 * 
 * 如果是集团工作表，还会插入同业客户授信文本："与A、B、C统一授信XX亿元"
 */
function replaceCreditText(
  html: string,
  creditData: CreditData[],
  targetData: ExcelData,
  workbook: any | null
): string {
    console.log('=== 开始替换授信文本 ===')
  console.log(`  可用机构列表: ${creditData.map(d => d.organization).join(', ')}`)
  console.log(`  是否使用集团工作表: ${!!workbook}`)
  console.log(`  HTML 长度: ${html.length}`)
  console.log(`  HTML 前500字符: ${html.substring(0, 500)}`)

  // 检查是否包含关键文本
  const hasOriginalCredit = html.includes('原有授信')
  const hasAnalysisNoComma = html.includes('经调查分析拟对')
  const hasAnalysisWithComma = html.includes('经调查分析，拟对') || html.includes('经调查分析,拟对')
  const hasAnalysis = hasAnalysisNoComma || hasAnalysisWithComma
  const hasRenminbi = html.includes('人民币')
  const hasQixian = html.includes('期限')
  console.log(`  [DEBUG] 包含"原有授信": ${hasOriginalCredit}`)
  console.log(`  [DEBUG] 包含"经调查分析拟对"（无逗号）: ${hasAnalysisNoComma}`)
  console.log(`  [DEBUG] 包含"经调查分析，拟对"（有逗号）: ${hasAnalysisWithComma}`)
  console.log(`  [DEBUG] 包含"人民币": ${hasRenminbi}`)
  console.log(`  [DEBUG] 包含"期限": ${hasQixian}`)
  
  // 【调试】搜索 HTML 中包含"调查分析"或"拟对"的文本
  if (!hasAnalysis) {
    console.log(`  [DEBUG] 未找到"经调查分析拟对"，搜索相关文本...`)
    
    // 搜索包含"调查分析"的文本
    const analysisPattern = /[^<>]{0,50}调查分析[^<>]{0,50}/g
    const analysisMatches = html.match(analysisPattern)
    if (analysisMatches && analysisMatches.length > 0) {
      console.log(`  [DEBUG] 找到包含"调查分析"的文本 (${analysisMatches.length} 处):`)
      analysisMatches.slice(0, 5).forEach((match, idx) => {
        console.log(`    [${idx}] "${match}"`)
      })
    }
    
    // 搜索包含"拟对"的文本
    const niduiPattern = /[^<>]{0,50}拟对[^<>]{0,50}/g
    const niduiMatches = html.match(niduiPattern)
    if (niduiMatches && niduiMatches.length > 0) {
      console.log(`  [DEBUG] 找到包含"拟对"的文本 (${niduiMatches.length} 处):`)
      niduiMatches.slice(0, 5).forEach((match, idx) => {
        console.log(`    [${idx}] "${match}"`)
      })
    }
  }
  
  // 第一次替换：处理"原有授信人民币...期限X年"
  // 匹配模式："原有授信" + 任意内容 + "人民币" + 任意内容 + 分号 + "期限X年"
  // 兼容中文逗号 "，"、英文逗号 "," 和分号 "；"
  const originalPattern = /(原有授信[\s\S]*?)人民币([\s\S]*?)[，,；]期限(\d+)年/g
  let originalMatchCount = 0
  
  const htmlAfterFirstReplace = html.replace(originalPattern, (match, prefix, middle, duration, offset) => {
    originalMatchCount++
    console.log(`  [第一次替换] 找到第 ${originalMatchCount} 处"原有授信"匹配`)
    console.log(`    匹配位置: ${offset}`)
    console.log(`    前缀: "${prefix}"`)
    console.log(`    中间内容: "${middle}"`)
    console.log(`    期限: "${duration}"年`)
    
    // 查找匹配的机构
    // 优先从整个目标文件中查找机构名称
    let matchedOrganization = findMatchingOrganization(creditData, targetData, html)
    
    // 如果授信文件中只有一个机构，直接使用该机构
    if (creditData.length === 1) {
      matchedOrganization = creditData[0]
      console.log(`    ✅ 授信文件中只有1个机构，直接使用: ${matchedOrganization.organization}`)
    } else if (!matchedOrganization) {
      console.log(`    ❌ 未找到匹配的机构，保持原样`)
      return match
    } else {
      console.log(`    ✅ 匹配到的机构: ${matchedOrganization.organization}`)
    }
    
    // 生成授信替换文本
    const replacementText = generateCreditText(matchedOrganization)
    console.log(`    生成替换文本: "${replacementText}"`)
    
    // 生成同业客户的授信文本（如果有集团工作表）
    console.log(`    开始生成同业客户文本，workbook存在: ${!!workbook}`)
    const peerText = workbook ? generatePeerText(matchedOrganization, workbook) : ''
    console.log(`    生成的同业客户文本: "${peerText}"`)
    
    // 组合完整的替换文本，保留原始的期限数字
    const finalReplacement = peerText
      ? `${prefix}人民币${replacementText}${peerText}；期限${duration}年`
      : `${prefix}人民币${replacementText}；期限${duration}年`
    
    console.log(`    最终替换文本: "${finalReplacement}"`)
    return finalReplacement
  })
  
  console.log(`第一次替换完成，共替换 ${originalMatchCount} 处"原有授信"`)
  
  // 第二次替换：处理"经调查分析拟对XX授信...，期限1年"
  // 从第一次替换后的HTML中提取对应的授信信息（从"人民币"到"，期限1年"之前）
  // 然后复制到第二次替换的位置
  
  // 先从第一次替换后的HTML中提取授信信息（包括同业客户文本）
  // 匹配格式：原有授信人民币XX亿元，其中A XX亿元，B XX亿元，；与C、D、E统一授信YY亿元，期限1年
  // 我们需要提取从"人民币"之后到"，期限1年"之前的所有内容（包括同业客户文本）
  // 兼容中文逗号 "，"、英文逗号 "," 和分号 "；"
  const creditInfoPattern = /原有授信人民币([\s\S]+?)[，,；]期限\d+年/
  console.log(`  [DEBUG] 查找creditInfo的正则: ${creditInfoPattern}`)
  console.log(`  [DEBUG] htmlAfterFirstReplace前1000字符: ${htmlAfterFirstReplace.substring(0, 1000)}`)
  const creditInfoMatch = creditInfoPattern.exec(htmlAfterFirstReplace)
  
  if (!creditInfoMatch) {
    console.log(`  [第二次替换] 未找到第一次替换后的授信信息，跳过第二次替换`)
    console.log(`  [DEBUG] 尝试手动查找"原有授信": ${htmlAfterFirstReplace.includes('原有授信')}`)
    console.log(`  [DEBUG] 尝试手动查找"人民币": ${htmlAfterFirstReplace.includes('人民币')}`)
    return htmlAfterFirstReplace
  }
  
  const creditInfo = creditInfoMatch[1]
  console.log(`  [第二次替换] 从第一次替换后的内容提取授信信息: "${creditInfo}"`)
  
  // 【调试】检查 HTML 中是否包含 "经调查分析"
  const hasAnalysisText = htmlAfterFirstReplace.includes('经调查分析')
  console.log(`  [DEBUG] htmlAfterFirstReplace 是否包含"经调查分析": ${hasAnalysisText}`)
  if (hasAnalysisText) {
    // 找到 "经调查分析" 的位置并显示上下文
    const analysisIndex = htmlAfterFirstReplace.indexOf('经调查分析')
    const analysisContext = htmlAfterFirstReplace.substring(
      Math.max(0, analysisIndex - 50),
      Math.min(htmlAfterFirstReplace.length, analysisIndex + 200)
    )
    console.log(`  [DEBUG] "经调查分析" 上下文: "${analysisContext}"`)
  }
  
  // 现在替换"经调查分析拟对XX授信...期限X年"
  // 匹配"经调查分析拟对【机构名称】授信"，然后替换"授信"到"期限"之间的所有内容
  // 注意：这里的正则不再要求"期限"前必须有分隔符，因为实际文本可能是"7亿元期限1年"（无分隔符）
  // 【修复】支持"经调查分析，"和"经调查分析"两种格式（逗号可选）
  const analysisPattern = /(经调查分析[，,]?[\s]*拟对[\s\S]*?授信)[\s\S]*?期限(\d+)年/g
  let analysisMatchCount = 0
  
  const finalHtml = htmlAfterFirstReplace.replace(analysisPattern, (match, prefix, duration) => {
    analysisMatchCount++
    console.log(`  [第二次替换] 找到第 ${analysisMatchCount} 处"经调查分析拟对"匹配`)
    console.log(`    前缀（到"授信"为止）: "${prefix}"`)
    console.log(`    期限: "${duration}"年`)
    console.log(`    使用第一次替换的授信信息（包括同业客户文本）: "${creditInfo}"`)

    return `${prefix}人民币${creditInfo}，期限${duration}年`
  })
  
  console.log(`第二次替换完成，共替换 ${analysisMatchCount} 处"经调查分析拟对"`)
  console.log(`授信文本替换完成`)
  
  return finalHtml
}

/**
 * 在目标数据中找到匹配的机构
 * 从整个目标文件开头开始搜索机构名称
 */
function findMatchingOrganization(
  creditData: CreditData[],
  targetData: ExcelData,
  fullHtml: string
): CreditData | null {
  console.log('=== 查找匹配的机构 ===')
  console.log(`  搜索范围: 整个目标文件（从开头开始）`)
  console.log(`  目标文件长度: ${fullHtml.length} 字符`)
  console.log(`  可用机构: ${creditData.map(d => d.organization).join(', ')}`)
  
  // 方法1：从整个HTML中直接查找机构名称
  for (const data of creditData) {
    const orgName = data.organization
    
    // 直接包含检查
    if (fullHtml.includes(orgName)) {
      console.log(`  ✅ 在整个目标文件中找到匹配机构: ${orgName}`)
      return data
    }
    
    // 去除空格后检查
    const orgNameNoSpace = orgName.replace(/\s+/g, '')
    const htmlNoSpace = fullHtml.replace(/\s+/g, '')
    if (htmlNoSpace.includes(orgNameNoSpace)) {
      console.log(`  ✅ 在整个目标文件中找到匹配机构（去空格）: ${orgName}`)
      return data
    }
    
    // 新增：移除HTML标签后检查
    const htmlTextOnly = fullHtml.replace(/<[^>]+>/g, '')
    if (htmlTextOnly.includes(orgName)) {
      console.log(`  ✅ 在整个目标文件中找到匹配机构（去HTML标签）: ${orgName}`)
      return data
    }
    
    // 新增：提取核心名称（前4个字）进行模糊匹配
    // 例如："上海国际信托有限公司"的核心是"上海国际信托"
    const coreName = orgName.replace(/有限公司|股份公司|股份有限公司|集团|公司|银行|证券|信托|基金|保险/g, '').trim()
    if (coreName.length >= 4 && htmlTextOnly.includes(coreName)) {
      console.log(`  ✅ 在整个目标文件中找到匹配机构（核心名称）: ${orgName} (核心: ${coreName})`)
      return data
    }
  }
  
  // 方法2：从整个HTML中查找是否包含"XX公司"、"XX银行"等固定后缀的词
  // 【修复】使用更安全的字符串处理方式替代复杂的正则表达式，避免回溯灾难
  const potentialOrgs: string[] = []
  const orgSuffixes = ['公司', '银行', '证券', '信托', '基金', '租赁']
  const separators = new Set(['，', '。', '！', '？', ' ', '\t', '\n', '、', '；', ':', '"', "'", ',', '.', '!', '?', ';'])
  
  // 限制处理的HTML长度，避免处理过大的文件
  const maxHtmlLength = 50000
  const htmlToProcess = fullHtml.length > maxHtmlLength ? fullHtml.substring(0, maxHtmlLength) : fullHtml
  
  // 简单的字符串扫描来查找机构名称
  let i = 0
  while (i < htmlToProcess.length) {
    // 检查每个后缀
    for (const suffix of orgSuffixes) {
      if (htmlToProcess.substring(i, i + suffix.length) === suffix) {
        // 找到后缀，向前查找名称开始位置
        let start = i - 1
        while (start >= 0 && !separators.has(htmlToProcess[start])) {
          start--
        }
        start++ // 移动到第一个非分隔符字符
        
        const orgName = htmlToProcess.substring(start, i + suffix.length).trim()
        if (orgName.length > 2 && !potentialOrgs.includes(orgName)) {
          potentialOrgs.push(orgName)
          // 限制潜在机构数量
          if (potentialOrgs.length >= 100) {
            console.log(`  达到潜在机构数量上限(100)，停止提取`)
            i = htmlToProcess.length // 跳出外层循环
            break
          }
        }
        // 跳过已匹配的后缀
        i += suffix.length - 1
        break
      }
    }
    i++
  }
  
  console.log(`  提取到的潜在机构数量: ${potentialOrgs.length}`)
  // 只显示前10个
  if (potentialOrgs.length > 0) {
    console.log(`  前10个潜在机构: [${potentialOrgs.slice(0, 10).map((o, i) => `${i+1}.${o}"`).join(', ')}${potentialOrgs.length > 10 ? '...' : ''}]`)
  }
  
  // 将提取的机构与授信数据进行模糊匹配
  let checkedCount = 0
  for (const potentialOrg of potentialOrgs) {
    for (const data of creditData) {
      checkedCount++
      // 使用模糊匹配
      const similarity = calculateOrganizationSimilarity(data.organization, potentialOrg)
      
      // 只记录相似度较高的匹配
      if (similarity > 0.2) {
        console.log(`    检查: "${data.organization}" vs "${potentialOrg}" - 相似度: ${similarity.toFixed(2)}`)
      }
      
      if (similarity > 0.7) {  // 【修复】提高阈值到0.7，避免错误匹配（如渤海银行匹配上海国际信托）
        console.log(`  ✅ 模糊匹配成功: ${data.organization} (相似度: ${similarity.toFixed(2)})`)
        return data
      }
      
      // 额外检查：简化后的机构名是否互相包含（支持"上海信托"匹配"上海国际信托"）
      const simplifiedDataOrg = data.organization.replace(/有限公司|股份公司|股份有限公司|集团|公司/g, '').trim()
      const simplifiedPotentialOrg = potentialOrg.replace(/有限公司|股份公司|股份有限公司|集团|公司/g, '').trim()
      if (simplifiedDataOrg.includes(simplifiedPotentialOrg) || simplifiedPotentialOrg.includes(simplifiedDataOrg)) {
        if (simplifiedDataOrg.length > 3 && simplifiedPotentialOrg.length > 3) {
          console.log(`  ✅ 简化名称互相包含匹配成功: "${data.organization}" vs "${potentialOrg}"`)
          return data
        }
      }
    }
  }
  console.log(`  共检查 ${checkedCount} 对机构名称，未找到匹配`)
  
  // 方法3：从目标数据的机构列表中查找（如果有的话）
  if (targetData.format === 'organization-field' && targetData.rows.length > 0) {
    console.log(`  尝试从目标数据机构列表中查找...`)
    for (const row of targetData.rows) {
      const targetOrg = row.organization || row.key
      for (const data of creditData) {
        // 使用模糊匹配
        const similarity = calculateOrganizationSimilarity(data.organization, targetOrg)
        if (similarity > 0.3) {  // 降低阈值到0.3
          console.log(`  ✅ 从目标数据找到匹配机构: ${data.organization} (相似度: ${similarity.toFixed(2)})`)
          return data
        }
        
        // 额外检查：简化后的机构名是否互相包含
        const simplifiedDataOrg = data.organization.replace(/有限公司|股份公司|股份有限公司|集团|公司/g, '').trim()
        const simplifiedTargetOrg = targetOrg.replace(/有限公司|股份公司|股份有限公司|集团|公司/g, '').trim()
        if (simplifiedDataOrg.includes(simplifiedTargetOrg) || simplifiedTargetOrg.includes(simplifiedDataOrg)) {
          if (simplifiedDataOrg.length > 3 && simplifiedTargetOrg.length > 3) {
            console.log(`  ✅ 简化名称互相包含匹配成功: "${data.organization}" vs "${targetOrg}"`)
            return data
          }
        }
      }
    }
  }
  
  console.log(`  ❌ 未找到匹配的机构`)
  console.log(`  💡 提示：请检查目标文件中的机构名称是否与源文件中的机构名称一致或相似`)
  return null
}

/**
 * 从机构列表生成同业客户授信文本
 * 
 * @param peerOrgs 同业机构列表（不包含当前机构）
 * @param rawData 集团工作表的原始数据
 * @param headers 表头
 * @param fieldStartIndex 字段开始列索引
 * @param totalColIndex 授信总额列索引
 * @param orgColIndex 机构列索引
 * @param currentOrgName 当前机构名称
 * @returns 同业客户授信文本
 */
function generatePeerTextFromOrgList(
  peerOrgs: string[],
  rawData: string[][],
  headers: string[],
  fieldStartIndex: number,
  totalColIndex: number,
  orgColIndex: number,
  currentOrgName: string
): string {
  console.log(`=== 从机构列表生成同业客户文本 ===`)
  console.log(`  同业机构数量: ${peerOrgs.length}`)
  console.log(`  同业机构: [${peerOrgs.map((o, i) => `${i+1}.${o}`).join(', ')}]`)
  console.log(`  当前机构: "${currentOrgName}"`)
  
  const orgDetails: Array<{orgName: string, totalCredit: number, fields: Array<{name: string, value: number}>}> = []
  let totalGroupCredit = 0
  
  for (const orgName of peerOrgs) {
    console.log(`  [处理] 机构: "${orgName}"`)
    
    for (let r = 1; r < rawData.length; r++) {
      const row = rawData[r]
      if (!row || row.length <= totalColIndex) continue
      
      const org = row[orgColIndex]?.trim()
      if (org === orgName && orgName && orgName.trim() !== '') {
        const totalCreditValue = row[totalColIndex]
        console.log(`    [找到] Excel第${r+3}行: 授信总额原始值: ${totalCreditValue}`)
        
        if (totalCreditValue !== undefined && totalCreditValue !== null && totalCreditValue !== '') {
          const numTotalCredit = parseNumber(String(totalCreditValue))
          console.log(`    [解析] 授信总额: ${numTotalCredit}`)
          
          if (numTotalCredit !== null && numTotalCredit !== 0) {
            totalGroupCredit += numTotalCredit
            
            const fields: Array<{name: string, value: number}> = []
            for (let f = fieldStartIndex; f < headers.length && f < row.length; f++) {
              const fieldName = headers[f]?.trim()
              const fieldValue = row[f]
              // 【修复】跳过"授信总额"字段，避免重复显示
              if (fieldName === '授信总额') continue
              if (fieldName && fieldValue !== undefined && fieldValue !== null && fieldValue !== '') {
                const numValue = parseNumber(String(fieldValue))
                if (numValue !== null && numValue !== 0) {
                  fields.push({name: fieldName, value: numValue})
                  console.log(`      字段 "${fieldName}": ${numValue} 亿元`)
                }
              }
            }
            
            const cleanOrgName = orgName.trim()
            if (cleanOrgName) {
              orgDetails.push({
                orgName: cleanOrgName,
                totalCredit: numTotalCredit,
                fields: fields
              })
              console.log(`    ✅ 添加机构 ${cleanOrgName}: 授信总额 ${numTotalCredit} 亿元, 业务字段 ${fields.length} 个`)
            }
          }
        }
        break
      }
    }
  }
  
  console.log(`  集团授信总额: ${totalGroupCredit} 亿元`)
  console.log(`  同业客户数量: ${orgDetails.length}`)
  console.log(`  同业客户列表: [${orgDetails.map((d, i) => `${i+1}.${d.orgName}"`).join(', ')}]`)
  
  if (totalGroupCredit === 0 || orgDetails.length === 0) {
    console.log(`  ⚠️ 集团授信总额为0或没有同业客户，返回空字符串`)
    return ''
  }
  
  const orgTexts = orgDetails.map(orgDetail => {
    if (orgDetail.fields.length === 0) {
      return orgDetail.orgName
    } else {
      // 【修复】使用 toFixed(2) 保留两位小数
      const fieldTexts = orgDetail.fields.map(f => `${f.name}授信${Number(f.value).toFixed(2)}亿元`).join('，')
      return `${orgDetail.orgName}${fieldTexts}`
    }
  })
  
  // 【修复】使用 toFixed(2) 保留两位小数
  const result = `；与${orgTexts.join('；')}统一授信${Number(totalGroupCredit).toFixed(2)}亿元`
  console.log(`  ✅ 生成的同业客户文本: "${result}"`)
  return result
}

/**
 * 生成授信替换文本
 * 格式: "XX亿元，其中A XX亿元，B XX亿元，。。。"
 * 
 * @param creditData 授信数据
 * @returns 生成的文本
 */
function generateCreditText(creditData: CreditData): string {
  console.log('=== 生成授信文本 ===')
  console.log(`  机构: ${creditData.organization}`)
  console.log(`  授信总额: ${creditData.totalCredit}`)
  console.log(`  字段:`, creditData.fields)
  
  const parts: string[] = []
  
  // 添加授信总额
  const totalStr = `${formatNumber(creditData.totalCredit)}亿元`
  parts.push(totalStr)
  
  // 添加不为0的字段列表
  const fieldParts: string[] = []
  for (const [fieldName, value] of Object.entries(creditData.fields)) {
    // 跳过授信总额字段本身（避免重复）
    const canonicalName = getCanonicalFieldName(fieldName)
    if (canonicalName === '授信总额') continue
    
    console.log(`  处理字段: "${fieldName}" (${canonicalName}), 值: ${value}`)
    
    const fieldStr = `${fieldName}${formatNumber(value)}亿元`
    fieldParts.push(fieldStr)
  }
  
  // 如果有字段详情，添加"其中"
  if (fieldParts.length > 0) {
    parts.push(`其中${fieldParts.join('，')}`)
  }
  
  const result = parts.join('，')
  console.log(`  生成结果: "${result}"`)
  
  return result
}
