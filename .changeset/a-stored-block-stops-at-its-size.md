---
'@pptx-studio/opc': patch
---

Requires fflate `^0.8.4`. An entry whose stored data is longer than it declares is now refused with
`ERR_CRC_MISMATCH`, as one whose compressed data is longer always was, instead of `ERR_INFLATE_FAILED`.
