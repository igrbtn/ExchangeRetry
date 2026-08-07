BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    # CLI shares its parsing/search functions with the GUI via lib/Core.ps1
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
}

Describe 'Parse-EmailHeaders' {

    Context 'Basic header parsing' {
        BeforeAll {
            $testHeaders = @"
Received: from mail-out.example.com (mail-out.example.com [203.0.113.10])
 by mx.target.com (Postfix) with ESMTPS id ABC123;
 Thu, 12 Mar 2026 10:30:15 +0000
Received: from internal.example.com (internal.example.com [10.0.0.5])
 by mail-out.example.com with ESMTP id DEF456;
 Thu, 12 Mar 2026 10:30:10 +0000
Message-ID: <test123@example.com>
From: sender@example.com
To: recipient@target.com
Subject: Test Message
Date: Thu, 12 Mar 2026 10:30:00 +0000
Authentication-Results: mx.target.com; spf=pass; dkim=pass; dmarc=pass
X-MS-Exchange-Organization-SCL: 0
X-MS-Exchange-Organization-AuthSource: mail-out.example.com
"@
            $script:parsed = Parse-EmailHeaders -RawHeaders $testHeaders
        }

        It 'Should extract Message-ID' {
            $parsed.MessageId | Should -Be '<test123@example.com>'
        }

        It 'Should extract From' {
            $parsed.From | Should -Be 'sender@example.com'
        }

        It 'Should extract To' {
            $parsed.To | Should -Be 'recipient@target.com'
        }

        It 'Should extract Subject' {
            $parsed.Subject | Should -Be 'Test Message'
        }

        It 'Should extract SPF result' {
            $parsed.SPF | Should -Be 'pass'
        }

        It 'Should extract DKIM result' {
            $parsed.DKIM | Should -Match '^pass'
        }

        It 'Should extract DMARC result' {
            $parsed.DMARC | Should -Match '^pass'
        }

        It 'Should parse Received hops in chronological order' {
            @($parsed.Hops).Count | Should -BeGreaterOrEqual 2
            $hops = @($parsed.Hops)
            $hops[0].From | Should -Match 'internal.example.com'
        }

        It 'Should detect TLS on the ESMTPS hop' {
            @($parsed.Hops | Where-Object { $_.TLS }).Count | Should -BeGreaterOrEqual 1
        }

        It 'Should compute hop delays' {
            $delays = @($parsed.Hops | Where-Object { $_.Delay -is [TimeSpan] })
            $delays.Count | Should -BeGreaterOrEqual 1
        }

        It 'Should extract X-Headers' {
            @($parsed.XHeaders.Keys) | Should -Contain 'X-MS-Exchange-Organization-SCL'
        }
    }

    Context 'Empty headers' {
        It 'Should handle empty input gracefully' {
            $result = Parse-EmailHeaders -RawHeaders ''
            @($result.Hops).Count | Should -Be 0
            $result.MessageId | Should -BeNullOrEmpty
        }
    }
}

Describe 'Search-TransportLogs' {

    Context 'Non-existent path' {
        It 'Should throw for missing path' {
            { Search-TransportLogs -LogPath '/nonexistent/path' -Pattern 'test' } |
                Should -Throw
        }
    }

    Context 'Search in temp directory with test log' {
        BeforeAll {
            $script:tempDir = Join-Path ([System.IO.Path]::GetTempPath()) "exchange-trace-test-$(Get-Random)"
            New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

            @"
2026-03-12T10:00:00 SMTP SEND user@example.com -> recipient@target.com OK
2026-03-12T10:01:00 SMTP SEND other@example.com -> someone@target.com OK
2026-03-12T10:02:00 SMTP FAIL user@example.com -> bad@target.com 550 User unknown
"@ | Set-Content -Path (Join-Path $tempDir 'test.log')
        }

        AfterAll {
            Remove-Item -Path $tempDir -Recurse -Force -ErrorAction SilentlyContinue
        }

        It 'Should find matching lines' {
            $results = @(Search-TransportLogs -LogPath $tempDir -Pattern 'user@example\.com')
            $results.Count | Should -Be 2
        }

        It 'Should return correct properties' {
            $results = @(Search-TransportLogs -LogPath $tempDir -Pattern 'FAIL')
            $results[0].File | Should -Be 'test.log'
            $results[0].LineNumber | Should -BeGreaterThan 0
            $results[0].MatchLine | Should -Match 'FAIL'
            $results[0].Context | Should -Not -BeNullOrEmpty
        }

        It 'Should return empty for non-matching pattern' {
            $results = @(Search-TransportLogs -LogPath $tempDir -Pattern 'nonexistent_pattern_xyz')
            $results.Count | Should -Be 0
        }

        It 'Should treat an invalid regex as literal text instead of failing' {
            { Search-TransportLogs -LogPath $tempDir -Pattern 'user@(example' } |
                Should -Not -Throw
        }
    }
}

Describe 'Parse-SmtpProtocolLog' {

    Context 'Protocol log with quoted fields' {
        BeforeAll {
            $script:tempDir = Join-Path ([System.IO.Path]::GetTempPath()) "smtp-log-test-$(Get-Random)"
            New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

            @"
#Software: Microsoft Exchange Server
#Version: 15.2.0.0
#Log-type: SMTP Send Protocol Log
#Fields: date-time,connector-id,session-id,sequence-number,local-endpoint,remote-endpoint,event,data,context
2026-03-12T10:00:00.000Z,Outbound,08D9,0,10.0.0.1:25,203.0.113.5:25,<,"220 mx.example.com ESMTP ready, welcome",
2026-03-12T10:00:01.000Z,Outbound,08D9,1,10.0.0.1:25,203.0.113.5:25,>,EHLO mail.contoso.com,
"@ | Set-Content -Path (Join-Path $tempDir 'SEND20260312-1.LOG')
        }

        AfterAll {
            Remove-Item -Path $tempDir -Recurse -Force -ErrorAction SilentlyContinue
        }

        It 'Should parse rows using the #Fields header' {
            $rows = @(Parse-SmtpProtocolLog -LogPath $tempDir)
            $rows.Count | Should -Be 2
            $rows[0].'connector-id' | Should -Be 'Outbound'
        }

        It 'Should keep commas inside quoted data fields' {
            $rows = @(Parse-SmtpProtocolLog -LogPath $tempDir)
            $rows[0].data | Should -Be '220 mx.example.com ESMTP ready, welcome'
            $rows[0].context | Should -Be ''
        }

        It 'Should apply the filter across fields' {
            $rows = @(Parse-SmtpProtocolLog -LogPath $tempDir -Filter 'EHLO')
            $rows.Count | Should -Be 1
        }
    }
}

Describe 'Export-ResultsToFile' {

    BeforeAll {
        $script:tempDir = Join-Path ([System.IO.Path]::GetTempPath()) "export-test-$(Get-Random)"
        New-Item -ItemType Directory -Path $tempDir -Force | Out-Null
    }

    AfterAll {
        Remove-Item -Path $tempDir -Recurse -Force -ErrorAction SilentlyContinue
    }

    It 'Should create a CSV file' {
        $file = Join-Path $tempDir 'out.csv'
        $data = @(
            [PSCustomObject]@{ Name = 'Test1'; Value = 'A' }
            [PSCustomObject]@{ Name = 'Test2'; Value = 'B' }
        )
        $r = Export-ResultsToFile -Data $data -FilePath $file -Format CSV
        Test-Path $file | Should -BeTrue
        $r.Records | Should -Be 2
    }

    It 'Should create valid JSON' {
        $file = Join-Path $tempDir 'out.json'
        $data = @([PSCustomObject]@{ Name = 'Test1'; Value = 'A' })
        Export-ResultsToFile -Data $data -FilePath $file -Format JSON | Out-Null
        { Get-Content -Path $file -Raw | ConvertFrom-Json } | Should -Not -Throw
    }
}
