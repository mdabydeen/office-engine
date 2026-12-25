# Encrypted Office files

Not written by this repository's test encryptor (`test/encrypt.ts`), so that a misreading of the specification the two
might share shows. They come from the tests of [msoffcrypto-tool](https://github.com/nolze/msoffcrypto-tool)
(`tests/inputs`, MIT License, Copyright (c) 2015 nolze). All open with the password `Password1234_` and hold nothing but
"lorem ipsum".

| File                     | There                             | Encryption                              | The document inside says it is from |
|--------------------------|-----------------------------------|-----------------------------------------|-------------------------------------|
| `agile-sha512-word.docx` | `example_password.docx`           | agile, AES-256, SHA-512, 100,000 rounds | Microsoft Office Word               |
| `agile-sha1.xlsx`        | `ecma376agile_sha1_password.xlsx` | agile, AES-128, SHA-1, 100,000 rounds   | Microsoft Macintosh Excel           |
| `standard-aes128.docx`   | `ecma376standard_password.docx`   | standard, AES-128, SHA-1                | LibreOffice 6.0                     |

The SHA-256 of what is inside, as msoffcrypto-tool decrypts it, is in `test/encrypted.test.ts`.

```
MIT License

Copyright (c) 2015 nolze

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```
