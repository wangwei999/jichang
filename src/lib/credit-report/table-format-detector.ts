/**
 * 表格格式识别和机构匹配模块
 * 支持四种表格格式：
 * 1. 日期-字段格式：横轴是日期，纵轴是字段
 * 2. 机构-字段格式：横轴是机构，纵轴是字段
 * 3. 机构-字段-文本格式：横轴是机构，纵轴是字段，填充时采用文本替换方式（字段名:数据值）
 * 4. 自建格式：B列第4行起是机构名称，第3行C列起是字段名称
 */

export type TableFormat = 'date-field' | 'organization-field' | 'field-date' | 'organization-field-text' | 'custom-field'

/**
 * 机构名称后缀列表（必须是字符串末尾）
 * 用于严格识别机构名称
 */
export const ORGANIZATION_SUFFIXES = [
  // 公司后缀
  '股份有限公司',
  '有限公司', 
  '有限责任公司',
  '股份公司',
  '集团',
  '公司',
  // 金融后缀
  '银行',
  '证券',
  '信托',
  '资管',
  '保险',
  '基金',
  // 其他后缀
  '企业',
  '工厂',
  '厂',
  // 英文后缀
  'Co.',
  'Ltd.',
  'Inc.',
  'Corp.',
  'LLC',
  'Bank'
]

/**
 * 检查字符串是否是机构名称
 * 严格规则：必须以机构后缀结尾
 */
export function isOrganizationName(text: string): boolean {
  if (!text) return false
  const trimmed = text.trim()
  
  console.log(`    isOrganizationName 检查: "${trimmed}"`)
  
  // 必须以机构后缀结尾
  for (const suffix of ORGANIZATION_SUFFIXES) {
    if (trimmed.endsWith(suffix)) {
      console.log(`      ✅ 匹配后缀 "${suffix}"`)
      return true
    }
  }
  
  console.log(`      ❌ 不匹配任何后缀`)
  return false
}

/**
 * 检测表格格式
 * 通过分析第一列的数据特征和第一行的特征来判断
 * @param firstColumnData 第一列的数据
 * @param firstRowData 第一行的数据（不包括第一列）
 * @param jsonData 完整的表格数据（可选，用于更精确的检测）
 * @returns 表格格式
 */
export function detectTableFormat(firstColumnData: any[], firstRowData: any[] = [], jsonData?: any[][]): TableFormat {
  if (!firstColumnData || firstColumnData.length === 0) {
    return 'date-field'
  }
  
  console.log(`=== detectTableFormat ===`)
  console.log(`  第一列数据:`, firstColumnData)
  
  // 【重要】自建格式不自动检测，必须通过 sourceType='custom' 参数明确指定
  // 原因：自建格式的特征可能与万得格式重叠，导致误判
  
  // 检查所有数据（不限制行数）
  const dataToCheck = firstColumnData.slice(1) // 跳过标题行
  
  let dateCount = 0
  let orgCount = 0
  
  for (const value of dataToCheck) {
    if (!value) continue
    
    const str = String(value).trim()
    
    // 检查是否是日期
    if (isDate(str)) {
      dateCount++
      console.log(`    "${str}" 是日期`)
    } else if (isOrganizationName(str)) {
      orgCount++
      console.log(`    "${str}" 是机构名称`)
    }
  }
  
  console.log(`  第一列: ${dateCount} 个日期, ${orgCount} 个机构名称`)
  
  // 如果提供了完整数据，检查所有列以确定是否是机构-字段格式
  if (jsonData && jsonData.length > 1) {
    const rowCount = jsonData.length // 不限制行数
    const colCount = jsonData[0].length
    
    console.log(`  检查所有列（共 ${colCount} 列，${rowCount} 行）:`)
    
    for (let col = 0; col < colCount; col++) {
      let colDateCount = 0
      let colOrgCount = 0
      
      for (let row = 1; row < rowCount; row++) {
        const value = jsonData[row]?.[col]
        if (!value) continue
        
        const str = String(value).trim()
        
        if (isDate(str)) {
          colDateCount++
        } else if (isOrganizationName(str)) {
          colOrgCount++
        }
      }
      
      console.log(`    列 ${col}: ${colDateCount} 个日期, ${colOrgCount} 个机构名称`)
      
      // 如果某一列的机构数量明显多于日期数量，判定为机构-字段格式
      if (colOrgCount > colDateCount && colOrgCount >= 1) {
        console.log(`  ✅ 检测到机构-字段格式（机构列: ${col}）`)
        return 'organization-field'
      }
    }
  }
  
  // 如果第一列中机构名称占比更高，则是机构-字段格式
  if (orgCount > dateCount && orgCount > 0) {
    console.log(`  ✅ 检测到机构-字段格式（基于第一列）`)
    return 'organization-field'
  }
  
  // 检查第一行（除第一列外）是否包含日期
  // 【关键】如果第一行（除第一列外）包含多个日期（>=2个），且第一列为空，则可能是 date-field 格式
  // 因为 date-field 格式的表头包含多个日期
  if (firstRowData && firstRowData.length > 0) {
    let headerDateCount = 0
    for (const value of firstRowData) {
      if (value && isDate(String(value).trim())) {
        headerDateCount++
      }
    }
    
    console.log(`  第一行包含 ${headerDateCount} 个日期`)
    console.log(`  第一列包含 ${dateCount} 个日期, ${orgCount} 个机构名称`)
    
    // 关键判断：
    // - 如果第一行包含多个日期（>=2个），且第一列主要是日期 → date-field 格式
    // - 如果第一行包含多个日期（>=2个），且第一列主要是非日期内容 → field-date 格式
    // - 如果第一行只包含少量日期，需要看第一列的特征
    
    if (headerDateCount >= 2) {
      // 第一行包含多个日期
      if (dateCount > 0) {
        // 第一列也包含日期 → date-field 格式
        console.log(`  ✅ 检测到日期-字段格式（第一行有多个日期，第一列也有日期）`)
        return 'date-field'
      } else if (orgCount > 0) {
        // 第一列是机构名称 → organization-field 格式
        console.log(`  ✅ 检测到机构-字段格式`)
        return 'organization-field'
      } else {
        // 第一列主要是非日期内容 → field-date 格式
        console.log(`  ✅ 检测到字段-日期格式（第一行有多个日期，第一列是非日期内容）`)
        return 'field-date'
      }
    }
    
    // 如果第一行只有少量日期（<2个），使用原来的逻辑
    if (headerDateCount >= 1 && dateCount === 0 && orgCount === 0) {
      console.log(`  ✅ 检测到字段-日期格式（第一行有少量日期，第一列为空）`)
      return 'field-date'
    }
  }
  
  // 否则默认为日期-字段格式
  console.log(`  ✅ 检测到日期-字段格式`)
  return 'date-field'
}

/**
 * 检测自建格式
 * 自建格式特点：
 * - B列（索引1）第4行起（索引3开始）是机构名称
 * - 第3行（索引2）C列起（索引2开始）是字段名称
 * @param jsonData 表格数据
 * @returns 是否是自建格式
 */
function detectCustomFormat(jsonData: any[][]): boolean {
  if (!jsonData || jsonData.length < 4) {
    return false
  }
  
  console.log(`  === 检测自建格式 ===`)
  
  // 检查第3行（索引2）C列起是否有字段名称
  const headerRow = jsonData[2] // 第3行
  if (!headerRow || headerRow.length < 3) {
    console.log(`    第3行数据不足`)
    return false
  }
  
  // C列起（索引2开始）应该有字段名称
  let fieldCount = 0
  for (let col = 2; col < headerRow.length; col++) {
    const fieldValue = headerRow[col]
    if (fieldValue && String(fieldValue).trim()) {
      fieldCount++
    }
  }
  
  if (fieldCount === 0) {
    console.log(`    第3行C列起没有找到字段名称`)
    return false
  }
  
  console.log(`    第3行C列起找到 ${fieldCount} 个字段名称`)
  
  // 检查B列（索引1）第4行起（索引3开始）是否是机构名称
  let orgCount = 0
  for (let row = 3; row < Math.min(jsonData.length, 15); row++) { // 检查前15行
    const orgValue = jsonData[row]?.[1] // B列
    if (orgValue && String(orgValue).trim()) {
      const str = String(orgValue).trim()
      // 使用宽松的机构名称检测（只要是文本就可能是机构名称）
      if (!isDate(str) && str.length > 2) {
        orgCount++
      }
    }
  }
  
  if (orgCount < 2) {
    console.log(`    B列第4行起没有找到足够的机构名称 (${orgCount} 个)`)
    return false
  }
  
  console.log(`    B列第4行起找到 ${orgCount} 个机构名称`)
  console.log(`    ✅ 确认为自建格式`)
  return true
}

/**
 * 检查是否是日期格式
 */
function isDate(text: string): boolean {
  if (!text) return false
  const trimmed = text.trim()
  
  // 纯数字且不是年份格式，不算日期（避免把代码如 45901 识别为日期）
  if (/^\d+$/.test(trimmed)) {
    // 检查是否是年份格式（4位数字）
    if (/^\d{4}$/.test(trimmed)) {
      const year = parseInt(trimmed)
      // 合理的年份范围
      return year >= 1900 && year <= 2100
    }
    return false
  }
  
  // 检查日期格式
  const datePatterns = [
    /^\d{4}-\d{1,2}-\d{1,2}$/, // 2025-09-15
    /^\d{4}\/\d{1,2}\/\d{1,2}$/, // 2025/09/15
    /^\d{4}\.\d{1,2}\.\d{1,2}$/, // 2025.09.15
    /^\d{4}-\d{1,2}$/, // 2025-09
    /^\d{4}\/\d{1,2}$/, // 2025/09
    /^\d{4}\.\d{1,2}$/, // 2025.09
    /^\d{4}年\d{1,2}月$/, // 2025年9月
    /^\d{4}年\d{1,2}月\d{1,2}日$/, // 2025年9月15日
  ]
  
  for (const pattern of datePatterns) {
    if (pattern.test(trimmed)) {
      return true
    }
  }
  
  // 尝试解析日期
  const parsed = new Date(trimmed)
  return !isNaN(parsed.getTime())
}

/**
 * 检测机构列的索引
 * @param jsonData 表格数据
 * @param format 表格格式
 * @returns 机构列的索引
 */
export function detectOrganizationColumn(jsonData: any[][], format: TableFormat): number {
  if (format !== 'organization-field') {
    return -1
  }
  
  if (!jsonData || jsonData.length < 2) {
    return 0
  }
  
  const rowCount = jsonData.length // 不限制行数
  const colCount = jsonData[0].length
  
  console.log(`=== detectOrganizationColumn ===`)
  console.log(`  检查行数: ${rowCount}, 列数: ${colCount}`)
  console.log(`  表头行:`, jsonData[0])
  
  // 统计每列中机构名称的数量
  const orgCount = new Array(colCount).fill(0)
  const columnSamples: string[][] = new Array(colCount).fill([]).map(() => [])
  
  for (let i = 1; i < rowCount; i++) {
    const row = jsonData[i]
    for (let j = 0; j < row.length; j++) {
      const cellValue = String(row[j] || '')
      if (cellValue) {
        columnSamples[j].push(cellValue)
      }
      if (isOrganizationName(cellValue)) {
        orgCount[j]++
        console.log(`  列 ${j} 行 ${i}: "${cellValue}" 是机构名称`)
      }
    }
  }
  
  console.log(`  各列机构名称数量:`, orgCount)
  console.log(`  各列样本数据:`)
  for (let j = 0; j < colCount; j++) {
    console.log(`    列 ${j} 前3个样本:`, columnSamples[j].slice(0, 3))
  }
  
  // 找到机构名称最多的列
  let maxCount = 0
  let orgCol = 0
  
  for (let i = 0; i < orgCount.length; i++) {
    console.log(`  列 ${i}: ${orgCount[i]} 个机构名称${i === 0 ? ' (默认)' : ''}`)
    if (orgCount[i] > maxCount) {
      maxCount = orgCount[i]
      orgCol = i
    }
  }
  
  console.log(`  选择的机构列: ${orgCol} (包含 ${maxCount} 个机构名称)`)
  
  // 如果第一列不是机构列，发出警告
  if (orgCol !== 0) {
    console.warn(`  ⚠️ 第一列不是机构列，使用第 ${orgCol} 列作为机构列`)
  }
  
  // 如果所有列都没有机构名称，使用第一列
  if (maxCount === 0) {
    console.warn(`  ⚠️ 未检测到机构列，使用第一列 (列 0)`)
    return 0
  }
  
  return orgCol
}

/**
 * 计算两个机构名称的相似度
 * 用于模糊匹配机构名称
 */
export function calculateOrganizationSimilarity(org1: string, org2: string): number {
  if (!org1 || !org2) return 0
  
  const str1 = org1.toLowerCase().trim()
  const str2 = org2.toLowerCase().trim()
  
  console.log(`      calculateOrganizationSimilarity: "${str1}" vs "${str2}"`)
  
  // 完全匹配
  if (str1 === str2) {
    console.log(`        完全匹配: 1.0`)
    return 1.0
  }
  
  // 简化匹配：移除常见后缀
  const simplified1 = simplifyOrganizationName(str1)
  const simplified2 = simplifyOrganizationName(str2)
  
  if (simplified1 === simplified2) {
    console.log(`        简化匹配: 0.9`)
    return 0.9
  }
  
  // 编辑距离相似度
  const editDist = levenshteinDistance(str1, str2)
  const maxLen = Math.max(str1.length, str2.length)
  const similarity = 1 - editDist / maxLen
  
  console.log(`        编辑距离: ${editDist}/${maxLen} = ${similarity.toFixed(3)}`)
  
  return similarity
}

/**
 * 简化机构名称（移除常见后缀）
 */
function simplifyOrganizationName(name: string): string {
  let simplified = name.trim()
  
  // 移除常见后缀
  const suffixes = [
    '有限公司', '股份公司', '有限公司', '股份有限公司',
    '集团', '公司', '企业', '厂',
    '银行', '证券', '基金', '保险', '信托',
    '有限公司', 'Co.', 'Ltd.', 'Inc.', 'Corp.', 'LLC'
  ]
  
  for (const suffix of suffixes) {
    if (simplified.endsWith(suffix)) {
      simplified = simplified.slice(0, -suffix.length)
      break
    }
  }
  
  return simplified.trim()
}

/**
 * 计算编辑距离
 */
function levenshteinDistance(str1: string, str2: string): number {
  const len1 = str1.length
  const len2 = str2.length
  
  const dp: number[][] = Array(len1 + 1)
    .fill(null)
    .map(() => Array(len2 + 1).fill(0))
  
  for (let i = 0; i <= len1; i++) dp[i][0] = i
  for (let j = 0; j <= len2; j++) dp[0][j] = j
  
  for (let i = 1; i <= len1; i++) {
    for (let j = 1; j <= len2; j++) {
      if (str1[i - 1] === str2[j - 1]) {
        dp[i][j] = dp[i - 1][j - 1]
      } else {
        dp[i][j] = Math.min(
          dp[i - 1][j] + 1,
          dp[i][j - 1] + 1,
          dp[i - 1][j - 1] + 1
        )
      }
    }
  }
  
  return dp[len1][len2]
}

/**
 * 模糊匹配机构名称
 */
export function fuzzyMatchOrganization(
  targetOrg: string,
  sourceOrgs: string[],
  threshold: number = 0.6
): number | null {
  console.log(`\n  === fuzzyMatchOrganization 开始 ===`)
  console.log(`  目标机构: "${targetOrg}"`)
  console.log(`  源机构列表 (${sourceOrgs.length}个):`, sourceOrgs)
  
  let bestMatch = -1
  let bestScore = threshold
  
  for (let i = 0; i < sourceOrgs.length; i++) {
    const similarity = calculateOrganizationSimilarity(targetOrg, sourceOrgs[i])
    console.log(`    检查源机构[${i}]: "${sourceOrgs[i]}" - 相似度: ${similarity.toFixed(3)}`)
    if (similarity > bestScore) {
      bestScore = similarity
      bestMatch = i
      console.log(`      ✓ 新的最佳匹配 (得分: ${similarity.toFixed(3)})`)
    }
  }
  
  if (bestMatch >= 0) {
    console.log(`  ✅ 匹配成功: "${sourceOrgs[bestMatch]}" (得分: ${bestScore.toFixed(3)})`)
  } else {
    console.log(`  ❌ 未找到匹配的机构 (阈值: ${threshold})`)
  }
  
  return bestMatch >= 0 ? bestMatch : null
}
