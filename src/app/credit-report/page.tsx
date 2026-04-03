'use client'

import { useState } from 'react'
import { readFile, matchAndFillData, exportFile, exportWord, exportHtml, modifyWordTable, type MatchResult, applyCreditRule } from '@/lib/credit-report/excel-utils'
import { Button } from '@/components/ui/button'
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from '@/components/ui/card'
import { Alert, AlertDescription } from '@/components/ui/alert'
import { FileSpreadsheet, Download, CheckCircle2, AlertCircle, Loader2, ArrowLeft } from 'lucide-react'
import { Badge } from '@/components/ui/badge'
import { RadioGroup, RadioGroupItem } from '@/components/ui/radio-group'
import { Label } from '@/components/ui/label'
import { useRouter } from 'next/navigation'
import { FileUploader } from '@/components/credit-report-file-uploader'

export default function CreditReportPage() {
  const router = useRouter()
  const [sourceFileWind, setSourceFileWind] = useState<File | null>(null)
  const [sourceFileCustom, setSourceFileCustom] = useState<File | null>(null)
  const [creditFile, setCreditFile] = useState<File | null>(null)
  const [targetFiles, setTargetFiles] = useState<File[]>([])
  const [isProcessing, setIsProcessing] = useState(false)
  const [matchResults, setMatchResults] = useState<Map<string, MatchResult>>(new Map())
  const [error, setError] = useState<string | null>(null)
  const [fillMode, setFillMode] = useState<'value' | 'text'>('value')
  const [sourceType, setSourceType] = useState<'wind' | 'custom'>('wind')

  const handleProcess = async () => {
    if (targetFiles.length === 0) {
      setError('请上传至少一个目标文件')
      return
    }
    
    const sourceFile = sourceType === 'wind' ? sourceFileWind : sourceFileCustom
    if (!sourceFile && !creditFile) {
      setError(`请至少上传${sourceType === 'wind' ? '万得格式' : '自建格式'}文件或授信文件`)
      return
    }

    if (sourceFile && fillMode === 'text') {
      const sourceExt = sourceFile.name.toLowerCase()
      if (!sourceExt.endsWith('.xlsx') && !sourceExt.endsWith('.et')) {
        setError('文本替换模式下，数值匹配文件必须是 XLSX 或 ET 格式')
        return
      }
      for (const targetFile of targetFiles) {
        const targetExt = targetFile.name.toLowerCase()
        if (!targetExt.endsWith('.docx') && !targetExt.endsWith('.wps')) {
          setError(`文本替换模式下，目标文件 "${targetFile.name}" 必须是 DOCX 或 WPS 格式`)
          return
        }
      }
    }

    setIsProcessing(true)
    setError(null)
    setMatchResults(new Map())

    try {
      const newMatchResults = new Map<string, MatchResult>()
      
      for (let i = 0; i < targetFiles.length; i++) {
        const targetFile = targetFiles[i]
        console.log(`\n========== 处理第 ${i + 1}/${targetFiles.length} 个目标文件: ${targetFile.name} ==========`)
        
        let result: MatchResult | null = null
        
        const targetData = await readFile(targetFile)

        if (sourceFile) {
          const sourceData = await readFile(sourceFile, sourceType)

          let adjustedTargetData = { ...targetData }
          if (fillMode === 'text' && targetData.format === 'organization-field') {
            adjustedTargetData = { ...targetData, format: 'organization-field-text' as const }
          }

          result = matchAndFillData(sourceData, adjustedTargetData)
        } else {
          result = {
            filledData: [],
            matchedOrganizations: [],
            matchedDates: [],
            matchedFields: [],
            matchedFieldNames: [],
            unitConversion: {
              enabled: false,
              sourceUnit: '',
              targetUnit: '',
              outputUnit: '亿元'
            },
            stats: {
              totalFields: 0,
              matchedFields: 0,
              totalDates: 0,
              matchedDates: 0,
              filledCells: 0
            },
            sourceData: targetData,
            targetData: targetData,
            html: targetData.html || ''
          }
        }
        
        if (creditFile && result && result.html) {
          const needsCreditRule = (targetFile.name.toLowerCase().endsWith('.docx') || targetFile.name.toLowerCase().endsWith('.wps'))
          if (needsCreditRule) {
            result.html = await applyCreditRule(creditFile, result.html, targetData)
          }
        }
        
        newMatchResults.set(targetFile.name, result)
        setMatchResults(new Map(newMatchResults))
      }
      
      for (const [fileName, result] of newMatchResults) {
        const targetFile = targetFiles.find(f => f.name === fileName)
        if (targetFile) {
          await handleExportSingle(targetFile, result)
          await new Promise(resolve => setTimeout(resolve, 300))
        }
      }
    } catch (err) {
      let errorMessage: string
      if (err instanceof Error) {
        errorMessage = err.message
      } else if (typeof err === 'string') {
        errorMessage = err
      } else {
        errorMessage = `处理失败: ${String(err)}`
      }
      setError(errorMessage)
      setMatchResults(new Map())
    } finally {
      setIsProcessing(false)
    }
  }

  const handleExportSingle = async (targetFile: File, matchResult: MatchResult) => {
    try {
      const baseName = targetFile.name.replace(/\.[^/.]+$/, '')
      const targetFileName = targetFile.name.toLowerCase()
      let fileType: 'excel' | 'word' | 'wps-et' | 'wps-doc'
      let exportExtension: string
      
      if (targetFileName.endsWith('.docx')) {
        fileType = 'word'
        exportExtension = 'docx'
      } else if (targetFileName.endsWith('.wps')) {
        fileType = 'wps-doc'
        exportExtension = 'wps'
      } else if (targetFileName.endsWith('.et')) {
        fileType = 'wps-et'
        exportExtension = 'et'
      } else {
        fileType = 'excel'
        exportExtension = 'xlsx'
      }
      
      let exportFileName: string
      if (matchResult.matchedOrganizations && matchResult.matchedOrganizations.length > 0) {
        exportFileName = matchResult.matchedOrganizations[0]
      } else {
        exportFileName = baseName
      }
      
      if (matchResult.html) {
        const htmlFilename = `${exportFileName}.${exportExtension}`
        await exportHtml(matchResult.html, htmlFilename)
      } else if (fileType === 'word' || fileType === 'wps-doc') {
        if (matchResult.targetData.html) {
          await modifyWordTable(matchResult.targetData.html, matchResult.filledData, `${exportFileName}.${exportExtension}`)
        } else {
          await exportWord(matchResult.filledData, `${exportFileName}.${exportExtension}`)
        }
      } else {
        await exportFile(matchResult.filledData, exportFileName, fileType)
      }
    } catch (error) {
      console.error('导出失败:', error)
      const errorMessage = error instanceof Error ? error.message : '导出文件失败，请重试'
      setError(errorMessage)
    }
  }

  const handleReset = () => {
    setSourceFileWind(null)
    setSourceFileCustom(null)
    setCreditFile(null)
    setTargetFiles([])
    setMatchResults(new Map())
    setError(null)
    setFillMode('value')
    setSourceType('wind')
  }

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 via-white to-purple-50 dark:from-gray-900 dark:via-gray-800 dark:to-gray-900">
      <div className="container mx-auto px-4 py-8 max-w-7xl">
        {/* 导航栏 */}
        <div className="mb-6">
          <Button 
            variant="ghost" 
            onClick={() => router.push('/')}
            className="gap-2"
          >
            <ArrowLeft className="w-4 h-4" />
            返回首页
          </Button>
        </div>

        {/* 标题区域 */}
        <div className="text-center mb-8">
          <div className="flex items-center justify-center gap-3 mb-4">
            <FileSpreadsheet className="w-10 h-10 text-blue-600" />
            <h1 className="text-4xl font-bold text-gray-900 dark:text-white">
              授信报告自动填报
            </h1>
          </div>
          <p className="text-lg text-gray-600 dark:text-gray-300 max-w-2xl mx-auto">
            从源文件自动提取数据，智能匹配并填充到目标文件的对应位置。支持Excel、Word及WPS格式，自动识别多种日期格式和字段位置
          </p>
        </div>

        {/* 源文件类型选择 */}
        <Card className="mb-8 border-green-200 dark:border-green-800 bg-green-50/50 dark:bg-green-950/20">
          <CardHeader>
            <CardTitle className="text-green-900 dark:text-green-100">源文件类型</CardTitle>
            <CardDescription>选择源文件的格式类型，不同格式使用独立的匹配规则</CardDescription>
          </CardHeader>
          <CardContent>
            <RadioGroup value={sourceType} onValueChange={(v) => setSourceType(v as 'wind' | 'custom')} className="grid md:grid-cols-2 gap-4">
              <div className="flex items-start gap-3 p-4 border border-green-200 dark:border-green-800 rounded-lg hover:bg-green-100 dark:hover:bg-green-900/30 transition-colors cursor-pointer" onClick={() => setSourceType('wind')}>
                <RadioGroupItem value="wind" id="wind-mode" className="mt-1" />
                <div className="flex-1">
                  <Label htmlFor="wind-mode" className="font-semibold text-gray-900 dark:text-white cursor-pointer">
                    万得格式
                  </Label>
                  <p className="text-sm text-gray-600 dark:text-gray-400 mt-1">
                    适用于从万得（Wind）导出的数据文件，支持智能列识别、同义字段匹配
                  </p>
                </div>
              </div>
              
              <div className="flex items-start gap-3 p-4 border border-green-200 dark:border-green-800 rounded-lg hover:bg-green-100 dark:hover:bg-green-900/30 transition-colors cursor-pointer" onClick={() => setSourceType('custom')}>
                <RadioGroupItem value="custom" id="custom-mode" className="mt-1" />
                <div className="flex-1">
                  <Label htmlFor="custom-mode" className="font-semibold text-gray-900 dark:text-white cursor-pointer">
                    自建格式
                  </Label>
                  <p className="text-sm text-gray-600 dark:text-gray-400 mt-1">
                    适用于自行整理的数据文件，使用独立的匹配规则
                  </p>
                </div>
              </div>
            </RadioGroup>
          </CardContent>
        </Card>

        {/* 文件上传区域 */}
        <div className="grid md:grid-cols-3 gap-6 mb-8">
          {sourceType === 'wind' && (
            <FileUploader
              onFileSelect={setSourceFileWind}
              title="万得格式文件"
              description="上传从万得导出的Excel或Word文件，用于数值填充"
            />
          )}
          
          {sourceType === 'custom' && (
            <FileUploader
              onFileSelect={setSourceFileCustom}
              title="自建格式文件"
              description="上传自行整理的数据文件，使用独立的匹配规则"
            />
          )}
          
          <FileUploader
            onFileSelect={setCreditFile}
            title="授信文件 (可选)"
            description="上传名字包含'授信'的Excel文件，用于文字替换（可选）"
            optional={true}
          />
          <FileUploader
            onFileSelect={(file) => {
              if (file) {
                setTargetFiles(prev => [...prev, file].slice(0, 10))
              }
            }}
            title="目标文件 (B文件)"
            description="上传需要填充的Excel或Word文件，支持任意表格结构"
            multiple={true}
            maxFiles={10}
            selectedFiles={targetFiles}
            onRemoveFile={(index) => {
              setTargetFiles(prev => prev.filter((_, i) => i !== index))
            }}
            onClearFiles={() => {
              setTargetFiles([])
            }}
          />
        </div>

        {/* 填充模式选择 */}
        <Card className="mb-8 border-amber-200 dark:border-amber-800 bg-amber-50/50 dark:bg-amber-950/20">
          <CardHeader>
            <CardTitle className="text-amber-900 dark:text-amber-100">填充模式</CardTitle>
            <CardDescription>选择数据填充的方式</CardDescription>
          </CardHeader>
          <CardContent>
            <RadioGroup value={fillMode} onValueChange={(v) => setFillMode(v as 'value' | 'text')} className="grid md:grid-cols-2 gap-4">
              <div className="flex items-start gap-3 p-4 border border-amber-200 dark:border-amber-800 rounded-lg hover:bg-amber-100 dark:hover:bg-amber-900/30 transition-colors cursor-pointer" onClick={() => setFillMode('value')}>
                <RadioGroupItem value="value" id="value-mode" className="mt-1" />
                <div className="flex-1">
                  <Label htmlFor="value-mode" className="font-semibold text-gray-900 dark:text-white cursor-pointer">
                    数值替换
                  </Label>
                  <p className="text-sm text-gray-600 dark:text-gray-400 mt-1">
                    直接替换单元格中的数值，适用于Excel文件
                  </p>
                </div>
              </div>
              
              <div className="flex items-start gap-3 p-4 border border-amber-200 dark:border-amber-800 rounded-lg hover:bg-amber-100 dark:hover:bg-amber-900/30 transition-colors cursor-pointer" onClick={() => setFillMode('text')}>
                <RadioGroupItem value="text" id="text-mode" className="mt-1" />
                <div className="flex-1">
                  <Label htmlFor="text-mode" className="font-semibold text-gray-900 dark:text-white cursor-pointer">
                    文本替换
                  </Label>
                  <p className="text-sm text-gray-600 dark:text-gray-400 mt-1">
                    将字段名称替换为"字段名:数据值"，适用于Word文档
                  </p>
                </div>
              </div>
            </RadioGroup>
          </CardContent>
        </Card>

        {/* 错误提示 */}
        {error && (
          <Alert className="mb-6 border-red-200 bg-red-50 dark:border-red-800 dark:bg-red-950/20">
            <AlertCircle className="h-4 w-4 text-red-600" />
            <AlertDescription className="text-red-800 dark:text-red-200 whitespace-pre-wrap">
              {error}
            </AlertDescription>
          </Alert>
        )}

        {/* 操作按钮 */}
        <div className="flex gap-4 mb-8">
          <Button
            onClick={handleProcess}
            disabled={isProcessing || targetFiles.length === 0}
            className="flex-1"
            size="lg"
          >
            {isProcessing ? (
              <>
                <Loader2 className="w-5 h-5 mr-2 animate-spin" />
                处理中...
              </>
            ) : (
              <>
                <Download className="w-5 h-5 mr-2" />
                开始处理并下载
              </>
            )}
          </Button>
          
          <Button
            onClick={handleReset}
            variant="outline"
            size="lg"
          >
            重置
          </Button>
        </div>

        {/* 处理结果 */}
        {matchResults.size > 0 && (
          <Card className="border-blue-200 dark:border-blue-800 bg-blue-50/50 dark:bg-blue-950/20">
            <CardHeader>
              <CardTitle className="text-blue-900 dark:text-blue-100 flex items-center gap-2">
                <CheckCircle2 className="w-5 h-5" />
                处理完成
              </CardTitle>
              <CardDescription>
                已成功处理 {matchResults.size} 个文件，文件已自动下载
              </CardDescription>
            </CardHeader>
            <CardContent>
              <div className="space-y-3">
                {Array.from(matchResults.entries()).map(([fileName, result]) => (
                  <div key={fileName} className="flex items-center justify-between bg-white dark:bg-gray-800 rounded p-3">
                    <div className="flex items-center gap-2">
                      <CheckCircle2 className="w-4 h-4 text-green-600" />
                      <span className="font-medium">{fileName}</span>
                    </div>
                    <div className="flex gap-2">
                      <Badge variant="outline">
                        匹配 {result.stats.matchedFields}/{result.stats.totalFields} 字段
                      </Badge>
                      <Badge variant="outline">
                        填充 {result.stats.filledCells} 单元格
                      </Badge>
                    </div>
                  </div>
                ))}
              </div>
            </CardContent>
          </Card>
        )}
      </div>
    </div>
  )
}
