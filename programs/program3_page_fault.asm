; Program 3: follow one nonzero byte through RAM, swap and back.
; Select FIFO on Memory before running. Use Step for the write, eviction and reload.
; Code fits in page 0. Page 5, offset 05h, starts with 00h in swap.
        MOV   AX, 0x2B      ; prepare the value to track
        STORE [0x0A5], AX   ; P5 offset 05h: RAM = 2Bh, Dirty = 1, swap still 00h
        LOAD  BX, [0x020]   ; P1
        LOAD  BX, [0x040]   ; P2
        LOAD  BX, [0x060]   ; P3
        LOAD  BX, [0x080]   ; P4
        LOAD  BX, [0x0C0]   ; P6
        LOAD  BX, [0x0E0]   ; P7: memory pressure can evict the code page
        LOAD  BX, [0x100]   ; P8: ensure P5 is evicted and swap contains 2Bh
        LOAD  DX, [0x0A5]   ; fault on P5: reload 2Bh at offset 05h and copy it to DX
        HLT                 ; DX = 2Bh