# MSStoreTools

## 安装

Windows · PowerShell 7.2+ · 仓库根目录

```powershell
./install.ps1
```

## 使用

```powershell
Get-AppxPackage OpenAI.Codex | Get-MSStoreVersion -UpdateOnly | Get-MSStoreDownloadLink | Save-MSStorePackage | Invoke-Expression
```

## 开发

```powershell
Import-Module ./MSStoreTools/MSStoreTools.psd1 -Force  # 加载源码
./tests/smoke.ps1                                    # 离线测试
./tests/smoke.ps1 -Online                            # 含联网测试
./build.ps1                                          # 打包到 dist/
./install.ps1 -Force                                 # 重新安装
```
