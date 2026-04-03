'use client'

import { useState, useRef } from 'react'
import { Upload, X, Check } from 'lucide-react'
import { Card, CardContent } from '@/components/ui/card'
import { Button } from '@/components/ui/button'

interface FileUploaderProps {
  onFileSelect: (file: File) => void
  title: string
  description: string
  acceptedFileTypes?: string
  supportedFormats?: string[]
  optional?: boolean
  multiple?: boolean
  maxFiles?: number
  selectedFiles?: File[]
  onRemoveFile?: (index: number) => void
  onClearFiles?: () => void
}

export function FileUploader({ 
  onFileSelect, 
  title, 
  description, 
  acceptedFileTypes = '.xlsx,.xls,.et,.docx,.wps', 
  supportedFormats = ['.xlsx', '.xls', '.et', '.docx', '.wps'], 
  optional = false,
  multiple = false,
  maxFiles = 10,
  selectedFiles = [],
  onRemoveFile,
  onClearFiles
}: FileUploaderProps) {
  const [selectedFile, setSelectedFile] = useState<File | null>(null)
  const [isDragging, setIsDragging] = useState(false)
  const fileInputRef = useRef<HTMLInputElement>(null)

  const handleFileSelect = (file: File) => {
    if (multiple) {
      // 多文件模式：不设置本地状态，直接调用父组件的回调
      onFileSelect(file)
    } else {
      // 单文件模式：设置本地状态
      setSelectedFile(file)
      onFileSelect(file)
    }
  }

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault()
    setIsDragging(true)
  }

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault()
    setIsDragging(false)
  }

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault()
    setIsDragging(false)
    
    const files = Array.from(e.dataTransfer.files)
    
    if (multiple) {
      // 多文件模式：添加所有支持的文件（最多 maxFiles 个）
      const supportedFiles = files.filter(f => 
        f.name.endsWith('.xlsx') || 
        f.name.endsWith('.xls') ||
        f.name.endsWith('.et') ||
        f.name.endsWith('.docx') ||
        f.name.endsWith('.wps')
      ).slice(0, maxFiles)
      
      supportedFiles.forEach(f => onFileSelect(f))
    } else {
      // 单文件模式：只选择第一个支持的文件
      const supportedFile = files.find(f => 
        f.name.endsWith('.xlsx') || 
        f.name.endsWith('.xls') ||
        f.name.endsWith('.et') ||
        f.name.endsWith('.docx') ||
        f.name.endsWith('.wps')
      )
      
      if (supportedFile) {
        handleFileSelect(supportedFile)
      }
    }
  }

  const handleInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (multiple) {
      // 多文件模式
      const files = Array.from(e.target.files || [])
      const supportedFiles = files.filter(f => 
        f.name.endsWith('.xlsx') || 
        f.name.endsWith('.xls') ||
        f.name.endsWith('.et') ||
        f.name.endsWith('.docx') ||
        f.name.endsWith('.wps')
      ).slice(0, maxFiles)
      
      supportedFiles.forEach(f => onFileSelect(f))
    } else {
      // 单文件模式
      const file = e.target.files?.[0]
      if (file) {
        handleFileSelect(file)
      }
    }
    
    // 重置 input，允许选择相同的文件
    if (fileInputRef.current) {
      fileInputRef.current.value = ''
    }
  }

  const handleRemoveFile = (index?: number) => {
    if (multiple && onRemoveFile && index !== undefined) {
      onRemoveFile(index)
    } else if (!multiple) {
      setSelectedFile(null)
    }
    if (fileInputRef.current) {
      fileInputRef.current.value = ''
    }
  }

  const formatFileSize = (bytes: number) => {
    if (bytes < 1024) return bytes + ' B'
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(2) + ' KB'
    return (bytes / (1024 * 1024)).toFixed(2) + ' MB'
  }

  // 多文件模式显示（包括初始状态）
  if (multiple) {
    return (
      <Card className="w-full">
        <CardContent className="p-6">
          <div className="mb-4">
            <h3 className="text-lg font-semibold mb-2">{title}{optional && <span className="text-sm font-normal text-muted-foreground ml-2">（可选）</span>}</h3>
            <p className="text-sm text-muted-foreground">{description}</p>
          </div>
          
          {selectedFiles.length === 0 ? (
            // 初始上传区域
            <div
              className={`border-2 border-dashed rounded-lg p-8 text-center transition-colors cursor-pointer ${
                isDragging
                  ? 'border-primary bg-primary/5'
                  : 'border-muted-foreground/25 hover:border-primary/50 hover:bg-primary/5'
              }`}
              onDragOver={handleDragOver}
              onDragLeave={handleDragLeave}
              onDrop={handleDrop}
              onClick={() => fileInputRef.current?.click()}
            >
              <input
                ref={fileInputRef}
                type="file"
                accept={acceptedFileTypes}
                onChange={handleInputChange}
                multiple={multiple}
                className="hidden"
              />
              <Upload className="w-12 h-12 mx-auto mb-4 text-muted-foreground" />
              <p className="text-sm font-medium mb-2">
                点击或拖拽文件到此处上传
              </p>
              <p className="text-xs text-muted-foreground">
                支持 {supportedFormats.join('、')} 格式，最多 {maxFiles} 个文件
              </p>
            </div>
          ) : (
            // 已选择文件的列表
            <div className="border-2 border-primary/50 rounded-lg p-4 bg-primary/5">
              <div className="flex items-center justify-between mb-3">
                <div className="text-sm font-medium">
                  已选择 {selectedFiles.length} / {maxFiles} 个文件
                </div>
                {onClearFiles && (
                  <Button
                    variant="ghost"
                    size="sm"
                    onClick={onClearFiles}
                    className="text-xs"
                  >
                    清空全部
                  </Button>
                )}
              </div>
              
              <div className="space-y-2 max-h-48 overflow-y-auto">
                {selectedFiles.map((file, index) => (
                  <div key={index} className="flex items-center justify-between bg-white dark:bg-gray-800 rounded p-2">
                    <div className="flex items-center gap-2 flex-1 min-w-0">
                      <div className="p-1 bg-primary/10 rounded flex-shrink-0">
                        <Check className="w-4 h-4 text-primary" />
                      </div>
                      <div className="min-w-0 flex-1">
                        <p className="font-medium text-sm truncate">{file.name}</p>
                        <p className="text-xs text-muted-foreground">
                          {formatFileSize(file.size)}
                        </p>
                      </div>
                    </div>
                    {onRemoveFile && (
                      <Button
                        variant="ghost"
                        size="icon"
                        onClick={() => handleRemoveFile(index)}
                        className="flex-shrink-0"
                      >
                        <X className="w-4 h-4" />
                      </Button>
                    )}
                  </div>
                ))}
              </div>
              
              {/* 添加更多文件按钮 */}
              {selectedFiles.length < maxFiles && (
                <Button
                  variant="outline"
                  size="sm"
                  className="w-full mt-3"
                  onClick={() => fileInputRef.current?.click()}
                >
                  <Upload className="w-4 h-4 mr-2" />
                  添加更多文件 ({maxFiles - selectedFiles.length} 个剩余)
                </Button>
              )}
              
              <input
                ref={fileInputRef}
                type="file"
                accept={acceptedFileTypes}
                onChange={handleInputChange}
                multiple={multiple}
                className="hidden"
              />
            </div>
          )}
        </CardContent>
      </Card>
    )
  }

  // 单文件模式显示
  return (
    <Card className="w-full">
      <CardContent className="p-6">
        <div className="mb-4">
          <h3 className="text-lg font-semibold mb-2">{title}{optional && <span className="text-sm font-normal text-muted-foreground ml-2">（可选）</span>}</h3>
          <p className="text-sm text-muted-foreground">{description}</p>
        </div>
        
        {!selectedFile ? (
          <div
            className={`border-2 border-dashed rounded-lg p-8 text-center transition-colors cursor-pointer ${
              isDragging
                ? 'border-primary bg-primary/5'
                : 'border-muted-foreground/25 hover:border-primary/50 hover:bg-primary/5'
            }`}
            onDragOver={handleDragOver}
            onDragLeave={handleDragLeave}
            onDrop={handleDrop}
            onClick={() => fileInputRef.current?.click()}
          >
            <input
              ref={fileInputRef}
              type="file"
              accept={acceptedFileTypes}
              onChange={handleInputChange}
              className="hidden"
            />
            <Upload className="w-12 h-12 mx-auto mb-4 text-muted-foreground" />
            <p className="text-sm font-medium mb-2">
              点击或拖拽文件到此处上传
            </p>
            <p className="text-xs text-muted-foreground">
              支持 {supportedFormats.join('、')} 格式
            </p>
          </div>
        ) : (
          <div className="border-2 border-primary/50 rounded-lg p-4 bg-primary/5">
            <div className="flex items-center justify-between">
              <div className="flex items-center gap-3">
                <div className="p-2 bg-primary/10 rounded-lg">
                  <Check className="w-5 h-5 text-primary" />
                </div>
                <div>
                  <p className="font-medium text-sm">{selectedFile.name}</p>
                  <p className="text-xs text-muted-foreground">
                    {formatFileSize(selectedFile.size)}
                  </p>
                </div>
              </div>
              <Button
                variant="ghost"
                size="icon"
                onClick={() => handleRemoveFile()}
              >
                <X className="w-4 h-4" />
              </Button>
            </div>
          </div>
        )}
      </CardContent>
    </Card>
  )
}
