using System;
using System.Buffers;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;

namespace SpreadSheetTasks
{
    public sealed class XlsbWriter : ExcelWriter, IDisposable
    {
        private readonly static byte[] _generalStyle = [0, 0, 0, 0]; //number of style
        private readonly static byte[] _autoFilterStartBytes = [0xA1, 0x01, 0x10];
        private readonly static byte[] _autoFilterEndBytes = [0xA2, 0x01, 0x00];
        private readonly static byte[] _sheet1Bytes =
        [
            //sheet1Bytes[0..84]
            0x81,0x01,0x00,0x93,0x01,0x17,0xCB,0x04, //0 ..7
            0x02,0x00,0x40,0x00,0x00,0x00,0x00,0x00, //8 ..15
            0x00,0xFF,0xFF,0xFF,0xFF,0xFF,0xFF,0xFF, //16 ..23
            0xFF,0x00,0x00,0x00,0x00,0x94,0x01,0x10, //24 ..31
            0x00,0x00,0x00,0x00,//start row //32 (not requied)
            0x00,0x00,0x00,0x00,//last row  //36 (not requied)
            0x00,0x00,0x00,0x00,//start col //40 (not requied)
            0x00,0x00,0x00,0x00,//last col  //44 - 47 (not requied)
            0x85,0x01,0x00,0x89,0x01,0x1E,0xDC,0x03,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x40,0x00,0x00,0x00,
            0x64,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00, 

             //sheet1Bytes[84..]
                                0x98,0x01,0x24,0x03,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x01,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x8A,0x01,0x00,0x86,0x01,
            0x00,0x25,0x06,0x01,0x00,0x02,0x0E,0x00,
            0x80,0x95,0x08,0x02,0x05,0x00,0x26,0x00,
            0xE5,0x03,0x0C,0xFF,0xFF,0xFF,0xFF,0x08,
            0x00,0x2C,0x01,0x00,0x00,0x00,0x00,0x91,
            0x01,0x00,0x25,0x06,0x01,0x00,0x02,0x0E,
            0x00,0x80,0x80,0x08,0x02,0x05,0x00,0x26,
            0x00,0x00,0x19,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x2C,0x01,0x00,0x00,0x00,
            0x01,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x07,0x0C,0x00,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x92,0x01,0x00,0x97,0x04,0x42,
            0x00,0x00,0x00,0x00,0x00,0x00,0x01,0x00,
            0x00,0x00,0x01,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x01,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x01,0x00,
            0x00,0x00,
            //autofilter goes here
            /*sheet1Bytes[290] = */
            0xDD,0x03,0x02,0x10,0x00,0xDC,0x03,0x30,
            0x66,0x66,0x66,0x66,0x66,0x66,0xE6,0x3F,
            0x66,0x66,0x66,0x66,0x66,0x66,0xE6,0x3F,
            0x00,0x00,0x00,0x00,0x00,0x00,0xE8,0x3F,
            0x00,0x00,0x00,0x00,0x00,0x00,0xE8,0x3F,
            0x33,0x33,0x33,0x33,0x33,0x33,0xD3,0x3F,
            0x33,0x33,0x33,0x33,0x33,0x33,0xD3,0x3F,
            0x25,0x06,0x01,0x00,0x00,0x10,0x00,0x80,
            0x80,0x18,0x10,0x00,0x00,0x00,0x00,0x01,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x26,0x00,0x82,0x01,0x00
        ];

        private readonly static byte[] _stickHeaderA1bytes =
        [
            0x97,0x01,0x1D,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0xF0,0x3F,0x01,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x02,0x00,0x00,0x00,0x03,
        ];

        private readonly static byte[] _stylesBin =
        [
            0x96,0x02,0x00,0xE7,0x04,0x04,0x02,
            0x00,0x00,0x00,0x2C,0x2C,0xA4,0x00,0x13,
            0x00,0x00,0x00,0x79,0x00,0x79,0x00,0x79,
            0x00,0x79,0x00,0x5C,0x00,0x2D,0x00,0x6D,
            0x00,0x6D,0x00,0x5C,0x00,0x2D,0x00,0x64,
            0x00,0x64,0x00,0x5C,0x00,0x20,0x00,0x68,
            0x00,0x68,0x00,0x3A,0x00,0x6D,0x00,0x6D,
            0x00,0x2C,0x1E,0xA6,0x00,0x0C,0x00,0x00,
            0x00,0x79,0x00,0x79,0x00,0x79,0x00,0x79,
            0x00,0x5C,0x00,0x2D,0x00,0x6D,0x00,0x6D,
            0x00,0x5C,0x00,0x2D,0x00,0x64,0x00,0x64,
            0x00,0xE8,0x04,0x00,0xE3,0x04,0x04,0x01,
            0x00,0x00,0x00,

            //standard font ?
            0x2B,0x27,0xDC,0x00,0x00,0x00,0x90,0x01,
            0x00,0x00,0x00,0x02,0x00,0x00,0x07,0x01,
            0x00,0x00,0x00,0x00,0x00,0xFF,0x02,0x07,
            0x00,0x00,0x00,0x43,0x00,0x61,0x00,0x6C,
            0x00,0x69,0x00,0x62,0x00,0x72,0x00,0x69,
            0x00,

            //bolded font?
             0x2B,0x27,0xDC,0x00,0x01,0x00,0xBC,0x02,
            0x00,0x00,0x00,0x02,0xEE,0x00,0x07,0x01,
            0x00,0x00,0x00,0x00,0x00,0xFF,0x02,0x07,
            0x00,0x00,0x00,0x43,0x00,0x61,0x00,0x6C,
            0x00,0x69,0x00,0x62,0x00,0x72,0x00,0x69,
            0x00,

            0x25,0x06,0x01,0x00,0x02,0x0E,0x00,0x80,0x81,0x08,0x00,0x26,0x00,0xE4,0x04,0x00,0xDB,0x04,0x04,0x02,0x00,0x00,0x00,
            0x2D,0x44,0x00,0x00,0x00,0x00,0x03,0x40,0x00,0x00,0x00,0x00,0x00,0xFF,0x03,0x41,0x00,0x00,0xFF,0xFF,0xFF,0xFF,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x2D,0x44,0x11,0x00,0x00,0x00,0x03,0x40,0x00,0x00,0x00,0x00,0x00,0xFF,0x03,0x41,0x00,0x00,0xFF,0xFF,0xFF,0xFF,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0xDC,0x04,0x00,0xE5,0x04,0x04,0x01,0x00,0x00,0x00,0x2E,0x33,0x00,0x00,0x00,0x01,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x01,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x01,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x01,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x01,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0xE6,0x04,0x00,0xF2,
            0x04,0x04,0x01,0x00,0x00,0x00,0x2F,0x10,0xFF,0xFF,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x10,0x10,0x00,
            0x00,0xF3,0x04,0x00,0xE9,0x04,0x04,
            
            0x04,
            0x00,0x00,0x00,
                                         //(#font)
            0x2F,0x10,0x00,0x00,0x00,0x00,    0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x10,0x10,0x00,0x00,// standard 
            0x2F,0x10,0x00,0x00,0xA4,0x00,    0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x10,0x10,0x01,0x00,// datetime
            0x2F,0x10,0x00,0x00,0xA6,0x00,    0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x10,0x10,0x01,0x00,//date
            0x2F,0x10,0x00,0x00,0x00,0x01,    0x01,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x10,0x10,0x00,0x00,//standard bolded

            0xEA,0x04,0x00,0xEB,0x04,0x04,0x01,0x00,

            0x00,0x00,0x25,0x06,0x01,0x00,0x02,0x11,0x00,0x80,0x80,0x18,0x10,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x26,0x00,0x30,0x1C,0x00,0x00,0x00,0x00,0x01,0x00,0x00,0x00,0x08,0x00,0x00,0x00,0x4E,
            0x00,0x6F,0x00,0x72,0x00,0x6D,0x00,0x61,0x00,0x6C,0x00,0x6E,0x00,0x79,0x00,0xEC,0x04,0x00,0xF9,0x03,0x04,0x00,0x00,
            0x00,0x00,0xFA,0x03,0x00,0xFC,0x03,0x50,0x00,0x00,0x00,0x00,0x11,0x00,0x00,0x00,0x54,0x00,0x61,0x00,0x62,0x00,0x6C,
            0x00,0x65,0x00,0x53,0x00,0x74,0x00,0x79,0x00,0x6C,0x00,0x65,0x00,0x4D,0x00,0x65,0x00,0x64,0x00,0x69,0x00,0x75,0x00,
            0x6D,0x00,0x32,0x00,0x11,0x00,0x00,0x00,0x50,0x00,0x69,0x00,0x76,0x00,0x6F,0x00,0x74,0x00,0x53,0x00,0x74,0x00,0x79,
            0x00,0x6C,0x00,0x65,0x00,0x4C,0x00,0x69,0x00,0x67,0x00,0x68,0x00,0x74,0x00,0x31,0x00,0x36,0x00,0xFD,0x03,0x00,0x23,
            0x04,0x02,0x0E,0x00,0x00,0xEB,0x08,0x00,0xF6,0x08,0x2A,0x00,0x00,0x00,0x00,0x11,0x00,0x00,0x00,0x53,0x00,0x6C,0x00,
            0x69,0x00,0x63,0x00,0x65,0x00,0x72,0x00,0x53,0x00,0x74,0x00,0x79,0x00,0x6C,0x00,0x65,0x00,0x4C,0x00,0x69,0x00,0x67,
            0x00,0x68,0x00,0x74,0x00,0x31,0x00,0xF7,0x08,0x00,0xEC,0x08,0x00,0x24,0x00,0x23,0x04,0x03,0x0F,0x00,0x00,0xB0,0x10,
            0x00,0xB2,0x10,0x32,0x00,0x00,0x00,0x00,0x15,0x00,0x00,0x00,0x54,0x00,0x69,0x00,0x6D,0x00,0x65,0x00,0x53,0x00,0x6C,
            0x00,0x69,0x00,0x63,0x00,0x65,0x00,0x72,0x00,0x53,0x00,0x74,0x00,0x79,0x00,0x6C,0x00,0x65,0x00,0x4C,0x00,0x69,0x00,
            0x67,0x00,0x68,0x00,0x74,0x00,0x31,0x00,0xB3,0x10,0x00,0xB1,0x10,0x00,0x24,0x00,0x97,0x02,0x00
        ];

        private readonly static byte[] _workbookBinStart =
        [
            0x83,0x01,0x00,0x80,0x01,0x32,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x02,0x00,0x00,0x00,0x78,0x00,0x6C,0x00,0x01,0x00,0x00,0x00,
            0x37,0x00,0x01,0x00,0x00,0x00,0x36,0x00,0x05,0x00,0x00,0x00,0x32,0x00,0x34,0x00,0x33,0x00,0x32,0x00,0x36,0x00,0x99,0x01,0x0C,0x20,0x00,0x01,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x25,0x06,0x01,0x00,0x03,0x0F,0x00,0x80,0x97,0x10,0x34,0x18,0x00,0x00,0x00,0x43,0x00,0x3A,0x00,0x5C,0x00,0x73,0x00,0x71,0x00,0x6C,0x00,0x73,0x00,0x5C,0x00,
            0x54,0x00,0x65,0x00,0x73,0x00,0x74,0x00,0x79,0x00,0x5A,0x00,0x61,0x00,0x70,0x00,0x69,0x00,0x73,0x00,0x75,0x00,0x58,0x00,0x6C,0x00,0x73,0x00,0x62,0x00,0x5C,0x00,0x26,0x00,
            0x25,0x06,0x01,0x00,0x00,0x10,0x00,0x80,0x81,0x18,0x82,0x01,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x2F,0x00,0x00,0x00,0x31,0x00,0x33,0x00,0x5F,0x00,0x6E,0x00,0x63,0x00,
            0x72,0x00,0x3A,0x00,0x31,0x00,0x5F,0x00,0x7B,0x00,0x31,0x00,0x36,0x00,0x35,0x00,0x30,0x00,0x38,0x00,0x44,0x00,0x36,0x00,0x39,0x00,0x2D,0x00,0x43,0x00,0x46,0x00,0x38,0x00,
            0x37,0x00,0x2D,0x00,0x34,0x00,0x37,0x00,0x36,0x00,0x39,0x00,0x2D,0x00,0x38,0x00,0x34,0x00,0x35,0x00,0x36,0x00,0x2D,0x00,0x44,0x00,0x34,0x00,0x41,0x00,0x34,0x00,0x30,0x00,
            0x31,0x00,0x31,0x00,0x33,0x00,0x31,0x00,0x35,0x00,0x36,0x00,0x37,0x00,0x7D,0x00,0x2F,0x00,0x00,0x00,0x2F,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x00,0x00,0x00,0x26,0x00,0x87,0x01,0x00,0x25,0x06,0x01,0x00,0x02,0x10,0x00,0x80,0x80,0x18,0x10,0x00,0x00,0x00,0x00,0x0D,0x00,0x00,0x00,0xFF,0xFF,0xFF,0xFF,
            0x00,0x00,0x00,0x00,0x26,0x00,0x9E,0x01,0x1D,0x00,0x00,0x00,0x00,0x9E,0x16,0x00,0x00,0xB4,0x69,0x00,0x00,0xE8,0x26,0x00,0x00,0x58,0x02,0x00,0x00,0x00,0x00,0x00,0x00,0x00,
            0x00,0x00,0x00,0x78,0x88,0x01,0x00,
            0x8F,0x01,0x00
        ];

        private readonly static byte[] _workbookBinMiddle =
        [
            0x90,0x01,0x00
        ];

        private readonly static byte[] _workbookBinEnd =
        [
            0x9D,0x01,0x1A,0x35,0xEA,0x02,0x00,0x01,0x00,0x00,0x00,0x64,0x00,0x00,0x00,0xFC,0xA9,0xF1,0xD2,0x4D,0x62,0x50,0x3F,0x01,
            0x00,0x00,0x00,0x6A,0x00,0x9B,0x01,0x01,0x00,0x23,0x04,0x03,0x0F,0x00,0x00,0xAB,0x10,0x01,0x01,0x24,0x00,0x84,0x01,0x00
        ];

        private readonly static byte[] _binaryIndexBin =
        [
            0x2A,0x18,0x00,0x00,0x00,0x00,0x20,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x95,
            0x02,0x00
        ];

        private BufferedStream _stream;

        // Cell records are assembled here and written to the ZIP stream once per row (or when the
        // buffer fills), matching the row-buffer design used by xlspy and the TypeScript port.
        private const int RowBufferSize = 1 << 17; // 128 KiB, enough for a 32 767-character inline string
        private readonly byte[] _rowBuffer = new byte[RowBufferSize];
        private int _rowBufferPosition;

        private int _columnCount;
        private uint _startCol;
        private uint _endCol;
        private byte[] _colA;
        private byte[] _colZ;
        private int _currentStartingColumn;

        private const int _rRkIntegerLowerLimit = -1 << 29;
        private const int _rRkIntegerUpperLimit = (1 << 29) - 1;

        private readonly bool _useSharedStrings;

        /// <summary>cellXfs index for general/numeric style.</summary>
        internal const int XfStyleGeneral = 0;
        /// <summary>cellXfs index for datetime style.</summary>
        internal const int XfStyleDateTime = 1;
        /// <summary>cellXfs index for date style.</summary>
        internal const int XfStyleDate = 2;
        /// <summary>cellXfs index for bold header (font 1).</summary>
        internal const int XfStyleBoldHeader = 3;

        /// <summary>ifmt id of the built-in datetime format "yyyy\-mm\-dd\ hh:mm" (BrtFmt 164).</summary>
        private const int NumFmtIdDateTime = 164;
        /// <summary>ifmt id of the built-in date format "yyyy\-mm\-dd" (BrtFmt 166).</summary>
        private const int NumFmtIdDate = 166;

        private static readonly byte[] _beginFontsMarker = [0xE3, 0x04, 0x04];       // BrtBeginFonts (0x0263)
        private static readonly byte[] _endFontsMarker = [0xE4, 0x04, 0x00];         // BrtEndFonts (0x0264)
        private static readonly byte[] _beginFillsMarker = [0xDB, 0x04, 0x04];       // BrtBeginFills (0x025B)
        private static readonly byte[] _endFillsMarker = [0xDC, 0x04, 0x00];         // BrtEndFills (0x025C)
        private static readonly byte[] _beginBordersMarker = [0xE5, 0x04, 0x04];     // BrtBeginBorders (0x0265)
        private static readonly byte[] _endBordersMarker = [0xE6, 0x04, 0x00];       // BrtEndBorders (0x0266)
        private static readonly byte[] _beginCellStyleXfsMarker = [0xF2, 0x04, 0x04]; // BrtBeginCellStyleXFs (0x0272)
        private static readonly byte[] _endCellStyleXfsMarker = [0xF3, 0x04, 0x00];  // BrtEndCellStyleXFs (0x0273)
        private static readonly byte[] _endCellXfsMarker = [0xEA, 0x04, 0x00];       // BrtEndCellXFs (0x026A)

        /// <summary>
        /// Creates a new XLSB writer that will write to a file at <paramref name="path"/>.
        /// The file is replaced atomically when the workbook is saved; a failed write
        /// leaves any existing file at <paramref name="path"/> unchanged.
        /// </summary>
        /// <param name="path">Path of the .xlsb file to create.</param>
        /// <param name="compressionLevel">
        /// Optional ZIP compression level. When omitted, a balanced zlib level 3 is used
        /// (the same default as xlspy and justybase_spreadsheet_tasks). Pass
        /// <see cref="CompressionLevel.Optimal"/> for the previous level-6 behaviour.
        /// </param>
        /// <param name="useSharedStrings">
        /// When false, strings are written inline in each cell instead of the shared-string table.
        /// This avoids the per-workbook string dictionary and the final sharedStrings pass, at the
        /// cost of a slightly larger file when text repeats. Defaults to true.
        /// </param>
        public XlsbWriter(string path, CompressionLevel? compressionLevel = null, bool useSharedStrings = true)
        {
            ArgumentNullException.ThrowIfNull(path);
            ArgumentException.ThrowIfNullOrWhiteSpace(path);

            FileStream fs = null!;
            try
            {
                // Write to a staging file next to the target and publish it atomically
                // in ExcelWriter.Save, so a failed write leaves any existing file intact.
                fs = new FileStream(ConfigureStagedOutput(path), FileMode.CreateNew);
                sheetCnt = 0;
                // XLSB reserves built-in format ids 164 and 166 for the date/date-time
                // formats above, so custom formats start at 167 (as xlspy does).
                _nextNumFmtId = 167;
                _useSharedStrings = useSharedStrings;
                _newExcelFileStream = fs;
                _excelArchiveFile = new ExcelZipWriter(_newExcelFileStream, compressionLevel, leaveOpen: false);
                _excelStreamWasProvided = false;
            }
            catch
            {
                fs?.Dispose();
                throw;
            }
        }

        /// <summary>
        /// Creates a new XLSB writer that writes to the supplied <see cref="Stream"/>.
        /// </summary>
        /// <param name="stream">Destination stream. The writer takes ownership of the stream position but does not close it unless <paramref name="leaveExcelArchiveOpen"/> is false.</param>
        /// <param name="compressionLevel">
        /// Optional ZIP compression level. When omitted, a balanced zlib level 3 is used for
        /// seekable streams. Non-seekable streams fall back to <see cref="CompressionLevel.Optimal"/>,
        /// because <see cref="ZipArchive"/> is required there.
        /// </param>
        /// <param name="leaveExcelArchiveOpen">If true, the underlying archive is left open when <see cref="Save"/> runs. Defaults to true for the stream ctor; the file-path ctor always sets it to false.</param>
        /// <param name="useSharedStrings">
        /// When false, strings are written inline in each cell instead of the shared-string table.
        /// Defaults to true.
        /// </param>
        public XlsbWriter(Stream stream, CompressionLevel? compressionLevel = null, bool leaveExcelArchiveOpen = true, bool useSharedStrings = true)
        {
            ArgumentNullException.ThrowIfNull(stream);
            _excelStreamWasProvided = true;
            sheetCnt = 0;
            _nextNumFmtId = 167;
            _useSharedStrings = useSharedStrings;
            _newExcelFileStream = BeginStreamSpool(stream, leaveExcelArchiveOpen);
            _excelArchiveFile = new ExcelZipWriter(_newExcelFileStream, compressionLevel, true);
        }

        public override void AddSheet(string sheetName, bool hidden = false)
        {
            sheetCnt++;
            _sheetList.Add((sheetName, $"xl/worksheets/sheet{sheetCnt}.bin", null, hidden, $"sheet{sheetCnt}.bin", sheetCnt,null));
        }

        internal override void EnsureSheetOptionsSupported(ResolvedSheetOptions options)
        {
            // The XLSB sheet is built from a fixed record template; sheet-view,
            // merge and tab-colour records are not emitted yet. Refuse them here,
            // before any row is written, instead of silently dropping them.
            var unsupported = options.NonDefaultOptionNames()
                .Where(name => name != nameof(SheetOptions.DataValidations)
                    && name != nameof(SheetOptions.ConditionalFormats)
                    && name != nameof(SheetOptions.Sparklines)
                    && name != nameof(SheetOptions.Shapes)
                    && name != nameof(SheetOptions.Merges)
                    && name != nameof(SheetOptions.FreezePanes)
                    && name != nameof(SheetOptions.TabColor)
                    && name != nameof(SheetOptions.Zoom)
                    && name != nameof(SheetOptions.ShowGridLines)
                    && name != nameof(SheetOptions.ShowRowColHeaders)
                    && name != nameof(SheetOptions.ShowZeroValues)
                    && name != nameof(SheetOptions.RightToLeft)
                    && name != nameof(SheetOptions.Pivots)
                    && name != nameof(SheetOptions.Slicers)
                    && name != nameof(SheetOptions.PivotSlicers)
                    && name != nameof(SheetOptions.Timelines))
                .ToList();
            if (unsupported.Count > 0)
            {
                throw new UnsupportedFeatureException(
                    $"XLSB output does not support these SheetOptions yet: {string.Join(", ", unsupported)}. " +
                    "Write XLSX for them, or omit the options.");
            }
            foreach (ConditionalFormatRule rule in options.ConditionalFormats)
            {
                if (!ConditionalFormattingValidation.IsSupportedRule(rule))
                {
                    throw new UnsupportedFeatureException(
                        $"unsupported conditional formatting rule {rule.GetType().Name}");
                }
                if (rule.DxfStyle is { } dxf)
                {
                    // Validate the differential style now, before any row is
                    // written (a dummy format registrar registers nothing).
                    _ = ConditionalFormattingBinary.BuildDxfPayload(dxf, _ => 0);
                }
            }
        }

        internal override void OnDefinedNameSet(DefinedName definition)
        {
            GetFormulaContext().SetName(definition);
        }

        internal override void OnDefinedNameRemoved(string name, string? scope)
        {
            _formulaContext?.RemoveName(name, scope);
        }

        internal record FilterData
        {
            public byte SheetIndex { get; set; }
            public int StartColumn { get; set; }
            public int EndColumn { get; set; }
            public int StartRow { get; set; }
            public int EndRow { get; set; }
        }

        private List<FilterData> _filteredDict;
        private readonly Dictionary<int, byte[]> _tablesBin = [];
        private readonly Dictionary<int, List<(int TableId, string RelId)>> _sheetTables = [];
        internal readonly MediaParts _mediaParts = new();
        private readonly Dictionary<int, List<Image>> _sheetImages = [];
        private readonly Dictionary<int, List<string>> _sheetImageMedia = [];
        private readonly Dictionary<int, List<Chart>> _sheetCharts = [];
        private readonly Dictionary<int, List<Shape>> _sheetShapes = [];
        private readonly Dictionary<int, List<(Slicer Slicer, int PartNo)>> _sheetSlicers = [];
        private readonly Dictionary<int, List<(PivotSlicer Slicer, int PartNo)>> _sheetPivotSlicers = [];
        private readonly Dictionary<int, List<(Timeline Timeline, int PartNo)>> _sheetTimelines = [];
        private readonly Dictionary<int, uint> _pivotSlicerCacheIds = [];
        private readonly List<string> _slicerCacheNames = [];
        private readonly List<int> _slicerCachePartNos = [];
        private readonly HashSet<string> _slicerNames = new(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _slicerCacheNamesSet = new(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _slicerTargets = new(StringComparer.Ordinal);
        private readonly List<string> _timelineCacheNames = [];
        private readonly List<int> _timelineCachePartNos = [];
        private readonly Dictionary<int, int> _sheetSlicerPartNos = [];
        private readonly Dictionary<int, (int? Slicer, int? Timeline)> _sheetSlicerRelIds = [];
        private int _nextSlicerPart = 1;
        private int _nextTimelinePart = 1;
        private List<PivotSlicer>? _pendingPivotSlicers;
        private List<Timeline>? _pendingTimelines;
        private int? _currentSheetSlicerRelId;
        private int? _currentSheetTimelineRelId;
        private readonly Dictionary<int, List<PivotRender>> _sheetPivots = [];
        private readonly Dictionary<string, List<PivotRender>> _pendingPivots = new(StringComparer.OrdinalIgnoreCase);
        private readonly List<PivotRender> _pivotRenders = [];
        private readonly HashSet<string> _pivotNames = new(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<int> _writtenSheets = [];
        private int _nextPivotId = 1;
        private List<PivotFeeder>? _activePivotFeeders;
        private Dictionary<(int Row, int Column), object?>? _pivotOverlay;
        private readonly Dictionary<int, ChartCellStore> _sheetChartCells = [];
        private int _nextChartId = 1;
        private readonly Dictionary<int, List<SheetComment>> _sheetComments = [];
        private readonly Dictionary<int, List<SheetThreadedComment>> _sheetThreadedComments = [];
        private readonly Dictionary<int, string> _threadedXmlBySheet = [];
        private readonly Dictionary<int, List<(int Row, int Column, Hyperlink Link, string? Rid)>> _sheetHyperlinks = [];
        private readonly Dictionary<string, int> _dxfIndex = new(StringComparer.Ordinal);
        private readonly List<byte[]> _dxfPayloads = [];
        private Dictionary<string, string> _currentLinkRids = new(StringComparer.Ordinal);
        private int _linkRidStart = 2;
        private int? _hyperlinkStyleXf;
        private string? _personsXml;
        private bool _threadedPrepared;
        private bool HasDrawings => _sheetImages.Count > 0 || _sheetCharts.Count > 0 || _sheetShapes.Count > 0
            || _sheetSlicers.Count > 0 || _sheetPivotSlicers.Count > 0 || _sheetTimelines.Count > 0;
        private List<TableWriteState>? _activeTables;
        private XlsbFormulaContext? _formulaContext;
        private readonly Dictionary<int, (string Name, string[] Columns, string SheetTitle)> _tableRegistry = [];
        private readonly record struct ArrayFormulaRange(int FirstRow, int FirstColumn, int LastRow, int LastColumn);
        private readonly List<ArrayFormulaRange> _arrayRanges = [];
        private readonly HashSet<int> _currentRowArrayFollowerColumns = [];
        private Dictionary<int, CellStyle>? _currentRowStyles;
        private string? _currentSheetTitle;
        private int _currentAbsoluteRow;

        private XlsbFormulaContext GetFormulaContext() => _formulaContext ??= new XlsbFormulaContext(
            () => _sheetList.Select(sheet => sheet.name).ToList(),
            GetFormulaTableCatalog);

        private IReadOnlyList<XlsbTableInfo> GetFormulaTableCatalog()
        {
            var catalog = new SortedDictionary<int, XlsbTableInfo>();
            foreach (var entry in _tableRegistry)
            {
                catalog[entry.Key] = new XlsbTableInfo(entry.Key, entry.Value.Name, entry.Value.Columns, entry.Value.SheetTitle);
            }
            if (_activeTables is { Count: > 0 } && _currentSheetTitle is not null)
            {
                foreach (TableWriteState state in _activeTables)
                {
                    if (state.Table.HeaderRow && state.ColumnNames is null)
                        continue;
                    string[] columns = state.ColumnNames ?? state.ResolveColumnNames();
                    catalog[state.Id] = new XlsbTableInfo(state.Id, state.Table.DisplayName, columns, _currentSheetTitle);
                }
            }
            return catalog.Values.ToList();
        }

        private SortedSet<int> DrawingSheetIds()
        {
            var ids = new SortedSet<int>();
            foreach (int sheetId in _sheetImages.Keys)
            {
                ids.Add(sheetId);
            }
            foreach (int sheetId in _sheetCharts.Keys)
            {
                ids.Add(sheetId);
            }
            foreach (int sheetId in _sheetShapes.Keys)
            {
                ids.Add(sheetId);
            }
            foreach (int sheetId in _sheetSlicers.Keys)
            {
                ids.Add(sheetId);
            }
            foreach (int sheetId in _sheetPivotSlicers.Keys)
            {
                ids.Add(sheetId);
            }
            foreach (int sheetId in _sheetTimelines.Keys)
            {
                ids.Add(sheetId);
            }
            return ids;
        }

        private bool HasSheetDrawing(int sheetId)
        {
            bool hasImages = _sheetImages.TryGetValue(sheetId, out List<Image>? images) && images.Count > 0;
            bool hasCharts = _sheetCharts.TryGetValue(sheetId, out List<Chart>? charts) && charts.Count > 0;
            bool hasShapes = _sheetShapes.TryGetValue(sheetId, out List<Shape>? shapes) && shapes.Count > 0;
            bool hasSlicers = _sheetSlicers.TryGetValue(sheetId, out var slicers) && slicers.Count > 0;
            bool hasPivotSlicers = _sheetPivotSlicers.TryGetValue(sheetId, out var pivotSlicers) && pivotSlicers.Count > 0;
            bool hasTimelines = _sheetTimelines.TryGetValue(sheetId, out var timelines) && timelines.Count > 0;
            return hasImages || hasCharts || hasShapes || hasSlicers || hasPivotSlicers || hasTimelines;
        }

        public override void WriteSheet(IDataReader dataReader, Boolean headers = true, int maxRows = -1, int startingRow = 0, int startingColumn = 0, bool doAutofilter = false)
        {
            _currentStartingColumn = startingColumn;
            if (doAutofilter)
            {
                _autofilterIsOn = true;
                _filteredDict ??= new();
            }
            this._areHeaders = headers;
            _dataColReader = new DataColReader(dataReader, headers, maxRows);

            int rowNum = 0;
            _columnCount = _dataColReader.FieldCount;

            _startCol = (uint)startingColumn;
            _endCol = (uint)(_startCol + _columnCount);

            _colWidthsArray = new double[_columnCount];
            Array.Fill<double>(_colWidthsArray, -1.0);

            typesArray = new int[_columnCount];
            _newTypes = new TypeCode[_columnCount];

            var rdr = _dataColReader._dataReader ?? throw new InvalidOperationException("No IDataReader available. This overload requires an IDataReader source.");
            Font? headerFont = _headerStyle is null ? null : StyleResolver.ResolveFont(_headerStyle);
            for (int l = 1; l <= _columnCount; l++)
            {
                double tempWidth = TextWidths.MeasureColumnWidth(
                    rdr.GetName(l - 1), bold: true,
                    italic: headerFont?.Italic == true,
                    sizePoints: headerFont?.Size ?? 11.0,
                    extraPixels: doAutofilter ? 16 : 0,
                    fontFamily: headerFont?.Name);
                if (tempWidth > _MAX_WIDTH)
                {
                    tempWidth = _MAX_WIDTH;
                }
                if (_colWidthsArray[l - 1] < tempWidth)
                {
                    _colWidthsArray[l - 1] = tempWidth;
                }
            }

            int nr = 0;
            _dataColReader.top100 = new List<object[]>();
            bool areNextRows = true;
            while (nr < 100)
            {
                areNextRows = rdr.Read();
                if (!areNextRows)
                {
                    break;
                }

                object[] arr = new object[rdr.FieldCount];
                rdr.GetValues(arr);

                for (int i = 0;i< arr.Length;i++)
                {
                    if (arr[i] is Memory<byte> mem)
                    {
                        Memory<byte> m = new byte[mem.Length];
                        mem.CopyTo(m);
                        arr[i] = m;
                    }
                }

                _dataColReader.top100.Add(arr);
                nr++;
                SetColsLength(_columnCount, arr);
            }
            areNextRows = rdr.Read();
            _dataColReader.AreNextRows = areNextRows;

            if (sheetCnt != 1)
            {
                _sheet1Bytes[54] = 0x9C; // only first is selected
            }
            int sheetId = _sheetList[sheetCnt - 1].sheetId;
            _currentSheetTitle = _sheetList[sheetCnt - 1].name;
            _arrayRanges.Clear();
            if (_activeSheetOptions?.PrintSettings is { } printSettings)
            {
                _sheetPrintSettings[sheetCnt - 1] = printSettings;
            }
            BeginSheetTables(sheetId);
            BeginSheetImages(sheetId);
            BeginSheetCharts(sheetId);
            BeginSheetShapes(sheetId);
            BeginSheetSlicers(sheetId);
            BeginSheetPivots(sheetId);
            BeginSheetComments(sheetId);
            BeginSheetThreadedComments(sheetId);
            BeginSheetLinks(sheetId);
            ChartCellStore? chartCells = null;
            _sheetChartCells.TryGetValue(sheetId, out chartCells);
            var newEntry = _excelArchiveFile.CreateEntry(_sheetList[sheetCnt - 1].pathInArchive);
            _stream = new BufferedStream(newEntry.Open(), 65_536);
            try
            {
                InitSheet(doAutofilter);
                int writtenRowNum = 0;
                while (_dataColReader.Read())
                {
                    if (rowNum == 0 || _areHeaders && rowNum <= CurrentHeaderRows)
                    {
                        if (rowNum < CurrentHeaderRows && _areHeaders)
                        {
                            for (int i = 0; i < _columnCount; i++)
                            {
                                typesArray[i] = 0;
                                _newTypes[i] = TypeCode.String;
                            }
                        }
                        else
                        {
                            ExcelWriter.SetTypes(_dataColReader, typesArray, _newTypes, _columnCount, detectBooleanType: true);
                        }
                    }

                    int absoluteRow = writtenRowNum + startingRow;
                    CaptureTableRow(absoluteRow, startingColumn, _columnCount);
                    FeedPivotRow(absoluteRow, startingColumn, _columnCount);
                    if (chartCells is not null)
                    {
                        chartCells.Capture(absoluteRow, startingColumn, _columnCount,
                            column => _dataColReader.GetValue(column));
                    }
                    GetRowHeaderOptions(absoluteRow, out bool rowHidden, out int? rowHeightTwips, out int rowOutlineLevel, out bool rowCollapsed);
                    InitRow(absoluteRow, rowHidden, rowHeightTwips, rowOutlineLevel, rowCollapsed);
                    Dictionary<int, CellStyle>? rowStyles = GetRowStyles(rowNum, startingRow, startingColumn, _columnCount);
                    _currentAbsoluteRow = absoluteRow;
                    WriteRow(writtenRowNum == 0 || (_areHeaders && writtenRowNum < CurrentHeaderRows), rowStyles);
                    writtenRowNum++;

                    if (rowNum % 10000 == 0)
                    {
                        DoOn10k(rowNum);
                    }
                    rowNum++;
                }
                _rowsCount = writtenRowNum - 1;

                int outlineStartRow = startingRow + writtenRowNum;
                if (_arrayRanges.Count > 0)
                {
                    int finalArrayRow = _arrayRanges.Max(range => range.LastRow);
                    if (finalArrayRow >= outlineStartRow)
                    {
                        WriteArrayTrailingRows(outlineStartRow, finalArrayRow, startingRow, startingColumn);
                        outlineStartRow = finalArrayRow + 1;
                    }
                }

                writtenRowNum = PlacePivots(writtenRowNum, startingRow, startingColumn, outlineStartRow);
                outlineStartRow = Math.Max(outlineStartRow, startingRow + writtenRowNum);

                if (_activeSheetOptions?.RowOutline is { } rowOutline)
                {
                    foreach (int extraRow in rowOutline.IndicesFrom(outlineStartRow))
                    {
                        GetRowHeaderOptions(extraRow, out bool extraHidden, out int? extraHeight, out int extraLevel, out bool extraCollapsed);
                        WriteTrailingRowHeader(extraRow, extraHidden, extraHeight, extraLevel, extraCollapsed);
                    }
                }

                try
                {
                    FinalizeActiveTables();
                }
                catch
                {
                    MarkAborted();
                    throw;
                }
                FlushRowBuffer();
                if (_activeSheetOptions?.SheetProtection is { } sheetProtection)
                {
                    byte[] protectionRecord = ProtectionBinary.BuildSheetProtectionRecord(sheetProtection);
                    byte[] tail = ProtectionBinary.ReplaceRecord(
                        _sheet1Bytes.AsSpan(218, 290 - 218),
                        ProtectionBinary.SheetProtectionRecordId,
                        protectionRecord);
                    _stream.Write(tail, 0, tail.Length);
                }
                else
                {
                    _stream.Write(_sheet1Bytes[218..290].AsSpan());
                }

                if (doAutofilter)
                {
                    int filterStartRow = startingRow + (_areHeaders ? CurrentHeaderRows - 1 : 0);
                    int filterEndRow = startingRow + _rowsCount;
                    int filterEndColumn = startingColumn + _columnCount - 1;
                    if (!TableRules.IsTableRange(_activeTables, startingColumn, filterStartRow, filterEndColumn, filterEndRow))
                    {
                        Span<byte> buff = stackalloc byte[8];
                        _stream.Write(_autoFilterStartBytes);
                        Int32ToSpecificBuffer(buff, filterStartRow, 0);
                        Int32ToSpecificBuffer(buff, filterEndRow, 4);
                        _stream.Write(buff);
                        Int32ToSpecificBuffer(buff, startingColumn, 0);
                        Int32ToSpecificBuffer(buff, filterEndColumn, 4);
                        _stream.Write(buff);
                        _stream.Write(_autoFilterEndBytes);

                        _filteredDict.Add(new FilterData()
                        {
                            SheetIndex = (byte)(_sheetList.Count - 1),
                            StartColumn = startingColumn,
                            EndColumn = filterEndColumn,
                            StartRow = filterStartRow,
                            EndRow = filterEndRow,
                        });
                    }
                }

                if (_activeSheetOptions is { Merges.Length: > 0 } mergeOptions)
                {
                    byte[] countPayload = new byte[4];
                    BinaryPrimitives.WriteUInt32LittleEndian(countPayload, (uint)mergeOptions.Merges.Length);
                    TableRules.WriteBrtRecord(_stream, 0xB1, countPayload);
                    foreach (string mergeRef in mergeOptions.Merges)
                    {
                        var bounds = A1Reference.ParseRangeBounds(mergeRef);
                        byte[] payload = new byte[16];
                        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(0, 4), (uint)bounds.FirstRow);
                        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(4, 4), (uint)bounds.LastRow);
                        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(8, 4), (uint)bounds.FirstColumn);
                        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(12, 4), (uint)bounds.LastColumn);
                        TableRules.WriteBrtRecord(_stream, 0xB0, payload);
                    }
                    TableRules.WriteBrtRecord(_stream, 0xB2, Array.Empty<byte>());
                }

                if (_activeSheetOptions is { ConditionalFormats.Length: > 0 } resolvedFormats)
                {
                    byte[] cfRecords = ConditionalFormattingBinary.BuildConditionalFormatsBin(
                        resolvedFormats.ConditionalFormats,
                        GetFormulaContext(),
                        ClaimConditionalFormatPriority,
                        RegisterDxf);
                    _stream.Write(cfRecords, 0, cfRecords.Length);
                }

                if (_activeSheetOptions is { DataValidations.Length: > 0 } resolvedValidations)
                {
                    byte[] validationRecords = DataValidationBinary.BuildValidationsBin(
                        resolvedValidations.DataValidations, GetFormulaContext());
                    _stream.Write(validationRecords, 0, validationRecords.Length);
                }

                if (_sheetHyperlinks.TryGetValue(sheetId, out var sheetLinks))
                {
                    foreach (var (linkRow, linkColumn, link, rid) in sheetLinks)
                    {
                        TableRules.WriteBrtRecord(_stream, 0x1EE, BuildHLinkPayload(linkRow, linkColumn, link, rid));
                    }
                }

                if (_activeSheetOptions?.PrintSettings is { } sheetPrintSettings)
                {
                    byte[] printRecords = PrintSettingsWriter.BuildXlsbPrintRecords(sheetPrintSettings);
                    _stream.Write(printRecords, 0, printRecords.Length);
                }
                else
                {
                    _stream.Write(_sheet1Bytes[290..346].AsSpan());
                }
                if (HasSheetDrawing(sheetId))
                {
                    int tableCount = _sheetTables.TryGetValue(sheetId, out var drawingTableEntries) ? drawingTableEntries.Count : 0;
                    string drawingRel = $"rId{2 + tableCount}";
                    TableRules.WriteBrtRecord(_stream, 0x226, TableRules.NullableWideString(drawingRel));
                }
                bool hasSheetComments = _sheetComments.TryGetValue(sheetId, out List<SheetComment>? sheetCommentEntries) && sheetCommentEntries.Count > 0;
                bool hasSheetThreaded = _sheetThreadedComments.TryGetValue(sheetId, out List<SheetThreadedComment>? sheetThreadedEntries) && sheetThreadedEntries.Count > 0;
                if (hasSheetComments || hasSheetThreaded)
                {
                    int tableCount = _sheetTables.TryGetValue(sheetId, out var commentTableEntries) ? commentTableEntries.Count : 0;
                    bool hasDrawing = HasSheetDrawing(sheetId);
                    string vmlRel = $"rId{3 + tableCount + (hasDrawing ? 1 : 0)}";
                    byte[] legacyDrawing = CommentParts.BuildXlsbLegacyDrawingRecord(vmlRel);
                    _stream.Write(legacyDrawing, 0, legacyDrawing.Length);
                }
                if (_sheetTables.TryGetValue(sheetId, out var sheetTables) && sheetTables.Count > 0)
                {
                    WriteListParts(_stream, sheetTables.Select(entry => entry.RelId).ToList());
                }
                if (_activeSheetOptions is { Sparklines.Length: > 0 } sparklineOptions)
                {
                    byte[] sparklineRecords = SparklineParts.BuildXlsbBin(
                        sparklineOptions.Sparklines, _currentSheetTitle, GetFormulaContext());
                    _stream.Write(sparklineRecords, 0, sparklineRecords.Length);
                }
                if (_currentSheetSlicerRelId is { } slicerRelId)
                {
                    byte[] slicerRecords = PivotBinaryXml.BuildSheetSlicersBin($"rId{slicerRelId}");
                    _stream.Write(slicerRecords, 0, slicerRecords.Length);
                }
                if (_currentSheetTimelineRelId is { } timelineRelId)
                {
                    byte[] timelineRecords = PivotBinaryXml.BuildSheetTimelinesBin($"rId{timelineRelId}");
                    _stream.Write(timelineRecords, 0, timelineRecords.Length);
                }
                _stream.Write(_sheet1Bytes[346..].AsSpan());
                _activeTables = null;

                //stream.Write(new byte[] 
                //{ 
                //    /*0x25 ,0x06, 0x01, 0x00, 0x00, 0x10, 0x00, 0x80
                //    , 0x80 , 0x18 , 0x10 , 0x00 , 0x00 , 0x00 , 0x00 , 0x01
                //    , 0x00 , 0x00 , 0x00 , 0x00 , 0x00 , 0x00 , 0x00 , 0x00
                //    , 0x00 , 0x00 , 0x00 , 0x26 , 0x00 ,*/ 0xA1 , 0x01 , 0x10
                //    , 0x00 , 0x00 , 0x00 , 0x00 , 0x14 , 0x00 , 0x00 , 0x00
                //    , 0x00 , 0x00 , 0x00 , 0x00 , 0x03 , 0x00 , 0x00 , 0x00
                //    , 0xA2 , 0x01 , 0x00
                //});


                //stream.Write(sheet1Bytes, 218, sheet1Bytes.Length - 218); // całkowity koniec
            }
            catch
            {
                MarkAborted();
                throw;
            }
            finally
            {
                _stream.Dispose();
            }
            //throw new NotImplementedException();
        }

        private void WriteRow(bool boldedStyle, Dictionary<int, CellStyle>? rowStyles)
        {
            bool wroteAnyCell = false;
            _currentRowStyles = rowStyles;
            _currentRowArrayFollowerColumns.Clear();
            int effectiveColumnCount = _columnCount;
            if (_pivotOverlay is not null)
            {
                int maxOverlayColumn = -1;
                foreach (var (overlayRow, overlayColumn) in _pivotOverlay.Keys)
                {
                    if (overlayRow == _currentAbsoluteRow && overlayColumn > maxOverlayColumn)
                        maxOverlayColumn = overlayColumn;
                }
                if (maxOverlayColumn >= 0)
                {
                    effectiveColumnCount = Math.Max(_columnCount,
                        maxOverlayColumn - _currentStartingColumn + 1);
                }
            }
            for (int column = 0; column < effectiveColumnCount; column++)
            {
                bool inData = column < _columnCount;
                int overlayAbsoluteColumn = _currentStartingColumn + column;
                object? pivotOverlayValue = null;
                bool hasPivotOverlay = _pivotOverlay is not null
                    && _pivotOverlay.TryGetValue((_currentAbsoluteRow, overlayAbsoluteColumn), out pivotOverlayValue);
                int absoluteColumn = column + _currentStartingColumn;
                if (_currentRowArrayFollowerColumns.Contains(column))
                    continue;
                ArrayFormulaRange? activeArray = FindPriorArrayRange(_currentAbsoluteRow, absoluteColumn);
                if (activeArray is ArrayFormulaRange priorArray)
                {
                    object? followerRaw = _dataColReader.GetValue(column);
                    object? followerCache = UnwrapArrayCache(followerRaw);
                    int followerStyle = rowStyles is not null && rowStyles.TryGetValue(column, out CellStyle? rangeStyle)
                        ? RegisterStyle(rangeStyle)
                        : 0;
                    WriteArrayFollowerRecord(
                        priorArray.FirstRow, priorArray.FirstColumn, absoluteColumn, followerStyle, followerCache);
                    wroteAnyCell = true;
                    continue;
                }

                CellStyle? cellStyle = null;
                rowStyles?.TryGetValue(column, out cellStyle);

                // Typed primitive columns cannot hold wrapper values (Formula,
                // StyledCell, ...): skip the boxing GetValue for them and go
                // straight to the typed getters below.
                bool plainTyped = inData && !hasPivotOverlay
                    && _newTypes[column] is not (TypeCode.Object or TypeCode.String)
                    && typesArray[column] != 5;
                object rawVal;
                if (!inData)
                {
                    rawVal = hasPivotOverlay ? pivotOverlayValue! : null!;
                }
                else if (plainTyped)
                {
                    if (_dataColReader.IsDBNull(column))
                    {
                        if (cellStyle is not null)
                        {
                            WriteBlank(column, RegisterStyle(cellStyle));
                            wroteAnyCell = true;
                        }
                        continue;
                    }
                    rawVal = DBNull.Value;
                }
                else
                {
                    rawVal = _dataColReader.GetValue(column);
                }
                if (hasPivotOverlay && inData)
                {
                    if (rawVal is not null and not DBNull)
                    {
                        throw new ArgumentException(
                            $"pivot output would overwrite the sheet cell {UpdaterXmlUtils.ColumnToLetters(overlayAbsoluteColumn)}{_currentAbsoluteRow + 1}");
                    }
                    rawVal = pivotOverlayValue!;
                }
                if (rawVal is StyledCell styledCell)
                {
                    CellStyle overlay = styledCell.Style;
                    if (boldedStyle)
                    {
                        CellStyle headerBase = cellStyle is null
                            ? new CellStyle { Bold = true }
                            : CellStyle.Merge(new CellStyle { Bold = true }, cellStyle);
                        cellStyle = CellStyle.Merge(headerBase, overlay);
                    }
                    else
                    {
                        cellStyle = cellStyle is null ? overlay : CellStyle.Merge(cellStyle, overlay);
                    }
                    rawVal = styledCell.Value;
                }
                if (!plainTyped && rawVal is null or DBNull)
                {
                    if (cellStyle is not null)
                    {
                        WriteBlank(column, RegisterStyle(cellStyle));
                        wroteAnyCell = true;
                    }
                    continue;
                }

                wroteAnyCell = true;
                if (rawVal is DataTableFormula)
                {
                    throw new UnsupportedFeatureException(
                        "an XLSB workbook cannot store a data-table formula; write it to XLSX");
                }

                if (rawVal is Formula directFormula)
                {
                    int formulaStyle = FormulaStyleXf(directFormula, cellStyle, boldedStyle);
                    WriteFormulaCell(directFormula, column, _currentAbsoluteRow, formulaStyle);
                    continue;
                }

                if (rawVal is Hyperlink hyperlink)
                {
                    WriteHyperlinkCell(hyperlink, column, HyperlinkStyleXf(cellStyle));
                    continue;
                }

                if (rawVal is FormattedCell fc)
                {
                    int fmtXfIndex = cellStyle is not null
                        ? RegisterStyle(CellStyle.Merge(cellStyle, new CellStyle { NumberFormat = fc.Format }))
                        : RegisterFormat(fc.Format);
                    WriteFormattedCellXlsb(fc.Value, fmtXfIndex, column);
                    continue;
                }

                if (hasPivotOverlay)
                {
                    WritePivotScalarCellBiff(rawVal, column);
                    wroteAnyCell = true;
                    continue;
                }

                int styleXf = cellStyle is not null ? RegisterStyle(cellStyle) : -1;

                if (rawVal is CellRichText richText)
                {
                    WriteRichString(richText, column, boldedStyle, styleXf);
                    continue;
                }

                if (_newTypes[column] == TypeCode.String) // string
                {
                    string stringValue = _dataColReader.GetString(column);
                    if (!TryWriteCoercedString(stringValue, column, styleXf >= 0 ? styleXf : 0, cellStyle))
                        WriteString(stringValue, column, boldedStyle, styleXf);
                }
                else if (typesArray[column] == 5) // Memory<byte>
                {
                    var stringValue = Encoding.UTF8.GetString(((Memory<byte>)(_dataColReader.GetValue(column))).Span);
                    WriteString(stringValue, column, boldedStyle, styleXf);
                }
                else if (_newTypes[column] == TypeCode.Object)
                {
                    // Untyped column: numbers, dates and booleans keep their own type; everything else is text.
                    if (!TryWriteObjectValue(rawVal, column, cellStyle))
                    {
                        string stringValue = rawVal.ToString()!;
                        if (!(rawVal is string rawString && TryWriteCoercedString(rawString, column, styleXf >= 0 ? styleXf : 0, cellStyle)))
                            WriteString(stringValue, column, bolded: false, styleOverride: styleXf);
                    }
                }
                else if (_newTypes[column] == TypeCode.Boolean) // bool
                {
                    WriteBool(_dataColReader.GetBoolean(column), column, styleXf >= 0 ? styleXf : 0);
                }
                else if (typesArray[column] == 1)//number
                {
                    int styleNum = styleXf >= 0 ? styleXf : 0;
                    switch (_newTypes[column])
                    {
                        case TypeCode.Byte:
                            byte byteValue = _dataColReader.GetByte(column);
                            WriteRkNumberInteger(byteValue, column, styleNum);
                            break;
                        case TypeCode.SByte:
                            sbyte sbyteValue = _dataColReader.GetSByte(column);
                            WriteRkNumberInteger(sbyteValue, column, styleNum);
                            break;
                        case TypeCode.Int16:
                            Int16 int16Value = _dataColReader.GetInt16(column);
                            WriteRkNumberInteger(Convert.ToInt32(int16Value), column, styleNum);
                            break;
                        case TypeCode.Int32:

                            Int32 int32Value = _dataColReader.GetInt32(column);
                            if (int32Value >= _rRkIntegerLowerLimit && int32Value <= _rRkIntegerUpperLimit)
                            {
                                WriteRkNumberInteger(int32Value, column, styleNum);
                            }
                            else
                            {
                                WriteDouble((double)int32Value, column, styleNum);
                            }
                            break;
                        case TypeCode.Int64:
                            Int64 int64Value = _dataColReader.GetInt64(column);
                            WriteInt64Number(int64Value, column, styleNum);
                            break;
                        case TypeCode.Single:
                            float floatVal = _dataColReader.GetFloat(column);
                            if (!double.IsFinite(floatVal))
                            {
                                ThrowIfNonFinite(floatVal);
                                WriteErrorCell(column, styleNum, NonFiniteErrorLiteral(floatVal));
                            }
                            else
                            {
                                WriteDouble(Convert.ToDouble(floatVal), column, styleNum);
                            }
                            break;
                        case TypeCode.Double:
                            double doubleVal = _dataColReader.GetDouble(column);
                            if (!double.IsFinite(doubleVal))
                            {
                                ThrowIfNonFinite(doubleVal);
                                WriteErrorCell(column, styleNum, NonFiniteErrorLiteral(doubleVal));
                            }
                            else
                            {
                                WriteDouble(doubleVal, column, styleNum);
                            }
                            break;
                        case TypeCode.Decimal:
                            decimal decimalVal = _dataColReader.GetDecimal(column);
                            WriteDouble(decimal.ToDouble(decimalVal), column, styleNum);
                            break;
                        default:
                            throw new Exception("number format Excel error");
                    }
                }
                else if (typesArray[column] == 2) //date
                {
                    DateTime dtVal = _dataColReader.GetDateTime(column);
                    int dateStyleXf = cellStyle is not null ? RegisterStyle(cellStyle, NumFmtIdDate) : XfStyleDate;
                    WriteDate(dtVal, column, dateStyleXf);
                }
                else if (typesArray[column] == 3) //dateTime
                {
                    DateTime dtVal = _dataColReader.GetDateTime(column);
                    if (SuppressYear1000Dates && dtVal.Year == 1000)//1000-xx-xx
                    {
                        continue;
                    }
                    int dateTimeStyleXf = cellStyle is not null ? RegisterStyle(cellStyle, NumFmtIdDateTime) : XfStyleDateTime;
                    WriteDateTime(dtVal, column, dateTimeStyleXf);
                 }
                
            }

            int extraArrayStart = _currentStartingColumn + _columnCount;
            int extraArrayEnd = -1;
            foreach (ArrayFormulaRange range in _arrayRanges)
            {
                if (range.FirstRow < _currentAbsoluteRow && _currentAbsoluteRow <= range.LastRow
                    && range.LastColumn >= extraArrayStart)
                {
                    extraArrayEnd = Math.Max(extraArrayEnd, range.LastColumn);
                }
            }
            for (int absoluteColumn = extraArrayStart; absoluteColumn <= extraArrayEnd; absoluteColumn++)
            {
                ArrayFormulaRange? extraArray = FindPriorArrayRange(_currentAbsoluteRow, absoluteColumn);
                if (extraArray is not ArrayFormulaRange extraRange)
                    continue;
                WriteArrayFollowerRecord(extraRange.FirstRow, extraRange.FirstColumn, absoluteColumn, 0, null);
                wroteAnyCell = true;
            }

            if (!wroteAnyCell)
            {
                WriteBlank(0, boldedStyle ? XfStyleBoldHeader : 0);
            }

            FlushRowBuffer();
        }

        /// <summary>Writes a value of an untyped column with its own type. Returns false for text values.</summary>
        private bool TryWriteObjectValue(object value, int column, CellStyle? cellStyle)
        {
            int styleNum = cellStyle is not null ? RegisterStyle(cellStyle) : 0;
            switch (value)
            {
                case bool bVal:
                    WriteBool(bVal, column, styleNum);
                    return true;
                case DateTime dtVal:
                    WriteDateTime(dtVal, column, cellStyle is not null ? RegisterStyle(cellStyle, NumFmtIdDateTime) : XfStyleDateTime);
                    return true;
                case int iVal:
                    WriteInt64Number(iVal, column, styleNum);
                    return true;
                case long lVal:
                    WriteInt64Number(lVal, column, styleNum);
                    return true;
                case short sVal:
                    WriteRkNumberInteger(sVal, column, styleNum);
                    return true;
                case byte byVal:
                    WriteRkNumberInteger(byVal, column, styleNum);
                    return true;
                case sbyte sbVal:
                    WriteRkNumberInteger(sbVal, column, styleNum);
                    return true;
                case ushort usVal:
                    WriteRkNumberInteger(usVal, column, styleNum);
                    return true;
                case uint uiVal:
                    WriteInt64Number(uiVal, column, styleNum);
                    return true;
                case ulong ulVal when ulVal <= long.MaxValue:
                    WriteInt64Number((long)ulVal, column, styleNum);
                    return true;
                case ulong ulVal:
                    WriteDouble((double)ulVal, column, styleNum);
                    return true;
                case float fVal:
                    if (!double.IsFinite(fVal))
                    {
                        ThrowIfNonFinite(fVal);
                        WriteErrorCell(column, styleNum, NonFiniteErrorLiteral(fVal));
                        return true;
                    }

                    WriteDouble(fVal, column, styleNum);
                    return true;
                case double dVal:
                    if (!double.IsFinite(dVal))
                    {
                        ThrowIfNonFinite(dVal);
                        WriteErrorCell(column, styleNum, NonFiniteErrorLiteral(dVal));
                        return true;
                    }

                    WriteDouble(dVal, column, styleNum);
                    return true;
                case decimal mVal:
                    WriteDouble(decimal.ToDouble(mVal), column, styleNum);
                    return true;
                default:
                    return false;
            }
        }

        private void WriteFormattedCellXlsb(object val, int xfIndex, int column)
        {
            if (val is DataTableFormula)
            {
                throw new UnsupportedFeatureException(
                    "an XLSB workbook cannot store a data-table formula; write it to XLSX");
            }

            if (val is Formula formattedFormula)
            {
                WriteFormulaCell(formattedFormula, column, _currentAbsoluteRow, xfIndex);
                return;
            }

            if (val is Hyperlink)
            {
                throw new ArgumentException(
                    "a hyperlink cell cannot carry a number format; style the cell instead");
            }

            if ((val is double || val is float) && !double.IsFinite(Convert.ToDouble(val)))
            {
                double dv = Convert.ToDouble(val);
                ThrowIfNonFinite(dv);
                WriteErrorCell(column, xfIndex, NonFiniteErrorLiteral(dv));
                return;
            }

            if (val is string coercedText && TryWriteCoercedString(coercedText, column, xfIndex))
            {
                return;
            }

            if (val is CellRichText richText)
            {
                WriteRichString(richText, column, bolded: false, styleOverride: xfIndex);
                return;
            }

            if (val is string s)
            {
                WriteString(s, column, bolded: false, styleOverride: xfIndex);
            }
            else if (val is bool b)
            {
                WriteBool(b, column, xfIndex);
            }
            else if (val is DateTime dt)
            {
                WriteDouble(dt.ToOADate(), column, xfIndex);
            }
            else if (val is sbyte sb) { WriteDouble(sb, column, xfIndex); }
            else if (val is byte ub) { WriteDouble(ub, column, xfIndex); }
            else if (val is short sVal) { WriteDouble(sVal, column, xfIndex); }
            else if (val is ushort usVal) { WriteDouble(usVal, column, xfIndex); }
            else if (val is int iVal)
            {
                if (iVal >= _rRkIntegerLowerLimit && iVal <= _rRkIntegerUpperLimit)
                    WriteRkNumberInteger(iVal, column, xfIndex);
                else
                    WriteDouble((double)iVal, column, xfIndex);
            }
            else if (val is uint uiVal) { WriteDouble(uiVal, column, xfIndex); }
            else if (val is long lVal) { WriteDouble(lVal, column, xfIndex); }
            else if (val is ulong ulVal) { WriteDouble(ulVal, column, xfIndex); }
            else if (val is float fVal) { WriteDouble(fVal, column, xfIndex); }
            else if (val is double dVal) { WriteDouble(dVal, column, xfIndex); }
            else if (val is decimal mVal) { WriteDouble((double)mVal, column, xfIndex); }
            else
            {
                WriteString(val?.ToString() ?? "", column, bolded: false, styleOverride: xfIndex);
            }
        }

        private int FormulaStyleXf(Formula formula, CellStyle? cellStyle, bool boldedStyle)
        {
            if (cellStyle is not null)
            {
                int numFmtOverride = formula.Value switch
                {
                    DateTime dateTime => dateTime.TimeOfDay == TimeSpan.Zero ? NumFmtIdDate : NumFmtIdDateTime,
                    DateTimeOffset dateTimeOffset => dateTimeOffset.TimeOfDay == TimeSpan.Zero ? NumFmtIdDate : NumFmtIdDateTime,
                    DateOnly => NumFmtIdDate,
                    _ => 0,
                };
                return RegisterStyle(cellStyle, numFmtOverride);
            }
            if (formula.Value is DateTime dateValue)
                return dateValue.TimeOfDay == TimeSpan.Zero ? XfStyleDate : XfStyleDateTime;
            if (formula.Value is DateTimeOffset offsetValue)
                return offsetValue.TimeOfDay == TimeSpan.Zero ? XfStyleDate : XfStyleDateTime;
            if (formula.Value is DateOnly)
                return XfStyleDate;
            // xlspy's XLSB formula hook writes style 0 without a range style
            // (the header bold xf is not applied to formula cells).
            _ = boldedStyle;
            return 0;
        }

        private static bool RangesOverlap(ArrayFormulaRange left, ArrayFormulaRange right)
            => left.FirstRow <= right.LastRow && right.FirstRow <= left.LastRow
                && left.FirstColumn <= right.LastColumn && right.FirstColumn <= left.LastColumn;

        private ArrayFormulaRange? FindPriorArrayRange(int absoluteRow, int absoluteColumn)
        {
            foreach (ArrayFormulaRange range in _arrayRanges)
            {
                if (range.FirstRow < absoluteRow && absoluteRow <= range.LastRow
                    && absoluteColumn >= range.FirstColumn && absoluteColumn <= range.LastColumn)
                {
                    return range;
                }
            }
            return null;
        }

        private static object? UnwrapArrayCache(object? raw)
        {
            object? value = TableRules.UnwrapCell(raw);
            if (value is Formula or DataTableFormula)
                throw new ArgumentException("overlapping array formulas");
            return value;
        }

        private void WriteFormulaCell(Formula formula, int column, int absoluteRow, int styleXf)
        {
            int absoluteColumn = column + _currentStartingColumn;
            XlsbFormulaContext context = GetFormulaContext();
            string normalized = FormulaTextEncoder.Encode(formula.Text);

            if (formula.ArrayRef is { } arrayRef)
            {
                var bounds = A1Reference.ParseRangeBounds(arrayRef);
                if (bounds.FirstColumn != absoluteColumn || bounds.FirstRow != absoluteRow)
                {
                    throw new ArgumentException(
                        $"Array formula '{arrayRef}' must be placed in its top-left cell " +
                        $"({UpdaterXmlUtils.ColumnToLetters(absoluteColumn)}{absoluteRow + 1}).");
                }
                var range = new ArrayFormulaRange(bounds.FirstRow, bounds.FirstColumn, bounds.LastRow, bounds.LastColumn);
                foreach (ArrayFormulaRange existing in _arrayRanges)
                {
                    if (RangesOverlap(existing, range))
                        throw new ArgumentException("overlapping array formulas");
                }

                byte[] group = XlsbFormulaCompiler.Compile(
                    normalized,
                    context,
                    sheet: _currentSheetTitle,
                    originColumn: bounds.FirstColumn,
                    originRow: bounds.FirstRow);
                byte[] anchorTokens = new byte[5];
                anchorTokens[0] = 0x01;
                BinaryPrimitives.WriteUInt32LittleEndian(anchorTokens.AsSpan(1, 4), (uint)absoluteRow);
                byte[] anchorExtra = new byte[4];
                BinaryPrimitives.WriteUInt32LittleEndian(anchorExtra, (uint)absoluteColumn);
                byte[] anchorParsed = XlsbFormulaContext.ParsedFormula(anchorTokens, anchorExtra);
                WriteFormulaRecord(absoluteColumn, styleXf, formula.Value, anchorParsed);

                using (var payload = new MemoryStream())
                {
                    Span<byte> header = stackalloc byte[16];
                    BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(0, 4), (uint)bounds.FirstRow);
                    BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(4, 4), (uint)bounds.LastRow);
                    BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(8, 4), (uint)bounds.FirstColumn);
                    BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(12, 4), (uint)bounds.LastColumn);
                    payload.Write(header);
                    payload.WriteByte(0x01);
                    payload.Write(group, 0, group.Length);
                    WriteBrtRecordToRowBuffer(0x1AA, payload.ToArray());
                }
                _arrayRanges.Add(range);

                for (int followerColumn = bounds.FirstColumn + 1; followerColumn <= bounds.LastColumn; followerColumn++)
                {
                    int relative = followerColumn - _currentStartingColumn;
                    object? cache = null;
                    int followerStyle = 0;
                    if (relative >= 0 && _currentRowStyles is not null
                        && _currentRowStyles.TryGetValue(relative, out CellStyle? rangeStyle))
                    {
                        followerStyle = RegisterStyle(rangeStyle);
                    }
                    if (relative >= 0 && relative < _columnCount)
                    {
                        cache = UnwrapArrayCache(_dataColReader.GetValue(relative));
                    }
                    WriteArrayFollowerRecord(
                        bounds.FirstRow, bounds.FirstColumn, followerColumn, followerStyle, cache);
                    if (relative >= 0)
                        _currentRowArrayFollowerColumns.Add(relative);
                }
                return;
            }

            byte[] parsed = XlsbFormulaCompiler.Compile(
                normalized,
                context,
                sheet: _currentSheetTitle,
                originColumn: absoluteColumn,
                originRow: absoluteRow);
            WriteFormulaRecord(absoluteColumn, styleXf, formula.Value, parsed);
        }

        private void WriteArrayFollowerRecord(
            int sourceRow,
            int sourceColumn,
            int targetAbsoluteColumn,
            int style,
            object? cache)
        {
            byte[] tokens = new byte[5];
            tokens[0] = 0x01;
            BinaryPrimitives.WriteUInt32LittleEndian(tokens.AsSpan(1, 4), (uint)sourceRow);
            byte[] extra = new byte[4];
            BinaryPrimitives.WriteUInt32LittleEndian(extra, (uint)sourceColumn);
            WriteFormulaRecord(
                targetAbsoluteColumn,
                style,
                cache,
                XlsbFormulaContext.ParsedFormula(tokens, extra));
        }

        private void WriteBrtRecordToRowBuffer(uint recordId, byte[] payload)
        {
            WriteVarintToRowBuffer(recordId);
            WriteVarintToRowBuffer((uint)payload.Length);
            WriteToRowBuffer(payload);
        }

        private void WriteFormulaRecord(int absoluteColumn, int style, object? rawValue, byte[] parsed)
        {
            if (rawValue is null or DBNull)
            {
                Span<byte> zero = stackalloc byte[8];
                BinaryPrimitives.WriteDoubleLittleEndian(zero, 0.0);
                WriteFormulaRecordWithCache(0x0009, absoluteColumn, style, zero, parsed);
                return;
            }
            if (rawValue is DateTime dateTime)
            {
                rawValue = dateTime.ToOADate();
            }
            else if (rawValue is DateTimeOffset dateTimeOffset)
            {
                rawValue = dateTimeOffset.DateTime.ToOADate();
            }
            else if (rawValue is DateOnly dateOnly)
            {
                rawValue = dateOnly.ToDateTime(TimeOnly.MinValue).ToOADate();
            }
            if (rawValue is string text)
            {
                ValidateCellText(text);
                byte[] wide = XlsbFormulaContext.WideString(text);
                WriteFormulaRecordWithCache(0x0008, absoluteColumn, style, wide, parsed);
                return;
            }
            if (rawValue is bool boolean)
            {
                WriteFormulaRecordWithCache(0x000A, absoluteColumn, style, new byte[] { (byte)(boolean ? 1 : 0) }, parsed);
                return;
            }
            if (rawValue is sbyte or byte or short or ushort or int or uint or long or ulong
                or float or double or decimal)
            {
                double number = Convert.ToDouble(rawValue, CultureInfo.InvariantCulture);
                if (!double.IsFinite(number))
                {
                    ThrowIfNonFinite(number);
                    byte code = number == 0 || double.IsNaN(number) ? (byte)36 : (byte)7;
                    WriteFormulaRecordWithCache(0x000B, absoluteColumn, style, new byte[] { code }, parsed);
                    return;
                }
                Span<byte> numberBytes = stackalloc byte[8];
                BinaryPrimitives.WriteDoubleLittleEndian(numberBytes, number);
                WriteFormulaRecordWithCache(0x0009, absoluteColumn, style, numberBytes, parsed);
                return;
            }
            throw new ArgumentException(
                $"unsupported XLSB formula cached value '{rawValue.GetType().Name}'");
        }

        private void WriteFormulaRecordWithCache(
            int recordId,
            int absoluteColumn,
            int style,
            ReadOnlySpan<byte> cache,
            byte[] parsed)
        {
            using var payload = new MemoryStream();
            Span<byte> header = stackalloc byte[8];
            BinaryPrimitives.WriteInt32LittleEndian(header.Slice(0, 4), absoluteColumn);
            BinaryPrimitives.WriteInt32LittleEndian(header.Slice(4, 4), style);
            payload.Write(header);
            payload.Write(cache);
            payload.WriteByte(0x01);
            payload.WriteByte(0x00);
            payload.Write(parsed, 0, parsed.Length);
            WriteBrtRecordToRowBuffer((uint)recordId, payload.ToArray());
        }

        private void WriteRowHeaderWithSpan(
            int rowNumber,
            bool hidden,
            int? heightTwips,
            int outlineLevel,
            bool collapsed,
            uint firstColumn,
            uint lastColumn)
        {
            Span<byte> buff = stackalloc byte[27];
            buff[0] = 0; // BrtRowHdr
            buff[1] = 25;
            BitConverter.TryWriteBytes(buff[2..], rowNumber);
            ushort height = (ushort)(heightTwips ?? 300);
            BitConverter.TryWriteBytes(buff[10..], height);
            buff[13] = BuildRowHeaderFlags(hidden, heightTwips.HasValue, outlineLevel, collapsed);
            buff[15] = 1; // ccolspan
            BitConverter.TryWriteBytes(buff[19..], firstColumn);
            BitConverter.TryWriteBytes(buff[23..], lastColumn);
            WriteToRowBuffer(buff);
        }

        private void WriteArrayTrailingRows(int firstExtraRow, int finalRow, int startingRow, int startingColumn)
        {
            for (int extraRow = firstExtraRow; extraRow <= finalRow; extraRow++)
            {
                var active = new List<ArrayFormulaRange>();
                foreach (ArrayFormulaRange range in _arrayRanges)
                {
                    if (range.FirstRow <= extraRow && extraRow <= range.LastRow)
                        active.Add(range);
                }
                GetRowHeaderOptions(extraRow, out bool hidden, out int? height, out int level, out bool collapsed);
                int maxColumn = active.Count > 0 ? active.Max(range => range.LastColumn) : 0;
                int minColumn = active.Count > 0 ? active.Min(range => range.FirstColumn) : 0;
                uint firstColumn = (uint)Math.Min((int)_startCol, minColumn);
                WriteRowHeaderWithSpan(
                    extraRow, hidden, height, level, collapsed,
                    firstColumn,
                    active.Count > 0 ? (uint)maxColumn : 0u);
                if (active.Count == 0)
                    continue;

                int width = Math.Max(_columnCount, maxColumn - startingColumn + 1);
                Dictionary<int, CellStyle>? styles = GetRowStyles(extraRow - startingRow, startingRow, startingColumn, width);
                var followers = new SortedDictionary<int, (int SourceRow, int SourceColumn)>();
                foreach (ArrayFormulaRange range in active)
                {
                    for (int column = range.FirstColumn; column <= range.LastColumn; column++)
                        followers[column] = (range.FirstRow, range.FirstColumn);
                }
                foreach (var follower in followers)
                {
                    int relative = follower.Key - startingColumn;
                    int style = styles is not null && styles.TryGetValue(relative, out CellStyle? cellStyle)
                        ? RegisterStyle(cellStyle)
                        : 0;
                    WriteArrayFollowerRecord(
                        follower.Value.SourceRow,
                        follower.Value.SourceColumn,
                        follower.Key,
                        style,
                        null);
                }
            }
        }

        public override void WriteSheet(string[] oneColumn)
        {
            _currentStartingColumn = 0;
            SetStyles(headerStyle: null, styles: null);
            if (sheetCnt != 1)
            {
                _sheet1Bytes[54] = 156; // only first is selected
            }
            var newEntry = _excelArchiveFile.CreateEntry(_sheetList[sheetCnt - 1].pathInArchive);
            _stream = new BufferedStream(newEntry.Open(), 65_536);
            try
            {
                InitSheet(false);
                for (int rowNum = 0; rowNum < oneColumn.Length; rowNum++)
                {
                    string txt = oneColumn[rowNum];
                    InitRow((int)rowNum);
                    WriteString(txt, 0);
                    FlushRowBuffer();
                }

                _stream.Write(_sheet1Bytes, 218, _sheet1Bytes.Length - 218); // całkowity koniec
            }
            finally
            {
                _stream.Dispose();
            }
        }

        public override void Dispose()
        {
            if (_aborted)
            {
                CleanupAbortedWriter();
                return;
            }
            DoOnCompress();
            Save();
        }

        private List<string> PivotCacheRelIds()
        {
            int first = _sheetList.Count + 5 + _slicerCacheNames.Count;
            return Enumerable.Range(0, _pivotRenders.Count).Select(index => $"rId{first + index}").ToList();
        }

        private void WritePivotParts()
        {
            if (_pendingPivots.Count > 0)
            {
                string names = string.Join(", ", _pendingPivots.Keys.OrderBy(name => name, StringComparer.Ordinal));
                throw new ArgumentException(
                    $"pivot target sheet(s) {names} were never written; write each one " +
                    "with write_sheet (an empty list is enough) after the source sheet");
            }
            foreach (PivotRender render in _pivotRenders)
            {
                var cacheEntry = _excelArchiveFile.CreateEntry(
                    $"xl/pivotCache/pivotCacheDefinition{render.CacheId}.bin");
                using (var cacheStream = cacheEntry.Open())
                {
                    byte[] cacheBytes = PivotBinaryXml.BuildCacheBin(
                        render,
                        _pivotSlicerCacheIds.TryGetValue(render.CacheId, out uint slicerCacheId) ? (int)slicerCacheId : 0);
                    cacheStream.Write(cacheBytes, 0, cacheBytes.Length);
                }
                var tableEntry = _excelArchiveFile.CreateEntry($"xl/pivotTables/pivotTable{render.PivotId}.bin");
                using (var tableStream = tableEntry.Open())
                {
                    byte[] tableBytes = PivotBinaryXml.BuildTableBin(render, render.NumFmtIds);
                    tableStream.Write(tableBytes, 0, tableBytes.Length);
                }
                var relsEntry = _excelArchiveFile.CreateEntry(
                    $"xl/pivotTables/_rels/pivotTable{render.PivotId}.bin.rels");
                using var relsStream = relsEntry.Open();
                using var relsWriter = new StreamWriter(relsStream, new UTF8Encoding(false));
                relsWriter.Write(PivotXml.BuildTableRelsXml(render.CacheId, ".bin"));
            }
        }

        private List<string> SlicerCacheRelIds()
        {
            int first = _sheetList.Count + 5;
            return Enumerable.Range(0, _slicerCacheNames.Count).Select(index => $"rId{first + index}").ToList();
        }

        private List<string> TimelineCacheRelIds()
        {
            int first = _sheetList.Count + 5 + _slicerCacheNames.Count + _pivotRenders.Count;
            return Enumerable.Range(0, _timelineCacheNames.Count).Select(index => $"rId{first + index}").ToList();
        }

        private byte[] InsertWorkbookPivotCaches(byte[] endBytes)
        {
            byte[] result = endBytes;
            if (_pivotRenders.Count > 0)
            {
                List<string> relIds = PivotCacheRelIds();
                byte[] caches = PivotBinaryXml.BuildWorkbookCachesBin(
                    _pivotRenders.Select((render, index) => (render.CacheId, relIds[index])).ToList());
                int split = -1;
                foreach (var record in XlsbFormulaContext.ReadRecords(result))
                {
                    if (record.Id == 0x9B)
                    {
                        split = record.HeaderStart;
                        break;
                    }
                }
                if (split < 0)
                    throw new InvalidDataException("XLSB workbook end template has no BrtFileRecover record.");
                byte[] combined = new byte[result.Length + caches.Length];
                Array.Copy(result, 0, combined, 0, split);
                Array.Copy(caches, 0, combined, split, caches.Length);
                Array.Copy(result, split, combined, split + caches.Length, result.Length - split);
                result = combined;
            }

            byte[] slicerCaches = PivotBinaryXml.BuildWorkbookSlicerCachesBin(SlicerCacheRelIds());
            byte[] timelineCaches = PivotBinaryXml.BuildWorkbookTimelinesBin(TimelineCacheRelIds());
            if (slicerCaches.Length > 0 || timelineCaches.Length > 0)
            {
                int insertAt = -1;
                foreach (var record in XlsbFormulaContext.ReadRecords(result))
                {
                    if (record.Id == 0x9B)
                    {
                        insertAt = record.DataEnd;
                        break;
                    }
                }
                if (insertAt < 0)
                    throw new InvalidDataException("XLSB workbook end template has no BrtFileRecover record.");
                byte[] extra = new byte[slicerCaches.Length + timelineCaches.Length];
                Array.Copy(slicerCaches, 0, extra, 0, slicerCaches.Length);
                Array.Copy(timelineCaches, 0, extra, slicerCaches.Length, timelineCaches.Length);
                byte[] combined = new byte[result.Length + extra.Length];
                Array.Copy(result, 0, combined, 0, insertAt);
                Array.Copy(extra, 0, combined, insertAt, extra.Length);
                Array.Copy(result, insertAt, combined, insertAt + extra.Length, result.Length - insertAt);
                result = combined;
            }
            return result;
        }

        private void WriteSlicerParts()
        {
            var tableInfoByName = new Dictionary<string, (int Id, string[] Names)>(StringComparer.OrdinalIgnoreCase);
            foreach (var (tableId, (tableName, names, _)) in _tableRegistry)
                tableInfoByName[tableName] = (tableId, names);

            int nextSheetSlicerPart = 1;
            foreach (var sheet in _sheetList)
            {
                int sheetId = sheet.sheetId;
                List<(Slicer Slicer, int PartNo)> tableSlicers =
                    _sheetSlicers.TryGetValue(sheetId, out var ts) ? ts : [];
                List<(PivotSlicer Slicer, int PartNo)> pivotSlicers =
                    _sheetPivotSlicers.TryGetValue(sheetId, out var ps) ? ps : [];
                if (tableSlicers.Count == 0 && pivotSlicers.Count == 0
                    && (!_sheetTimelines.TryGetValue(sheetId, out var sheetTimelines) || sheetTimelines.Count == 0))
                {
                    continue;
                }

                foreach ((Slicer slicer, int partNo) in tableSlicers)
                {
                    if (!tableInfoByName.TryGetValue(slicer.Table, out var info))
                        throw new ArgumentException($"slicer table '{slicer.Table}' is not a table written to this sheet");
                    int columnId = Array.FindIndex(info.Names,
                        name => string.Equals(name, slicer.Column, StringComparison.OrdinalIgnoreCase)) + 1;
                    if (columnId == 0)
                        throw new ArgumentException($"slicer column '{slicer.Column}' is not a column of table '{slicer.Table}'");
                    int cacheNo = _slicerCacheNames.IndexOf(slicer.CacheName) + 1;
                    var cacheEntry = _excelArchiveFile.CreateEntry($"xl/slicerCaches/slicerCache{cacheNo}.bin");
                    using (var cacheStream = cacheEntry.Open())
                    {
                        byte[] cacheBytes = PivotBinaryXml.BuildSlicerCacheBin(slicer, info.Id, columnId);
                        cacheStream.Write(cacheBytes, 0, cacheBytes.Length);
                    }
                    _ = partNo;
                }

                foreach ((PivotSlicer slicer, int partNo) in pivotSlicers)
                {
                    var info = _resolvedPivotSlicerInfo[(slicer, partNo)];
                    int cacheNo = _slicerCacheNames.IndexOf(slicer.CacheName) + 1;
                    var cacheEntry = _excelArchiveFile.CreateEntry($"xl/slicerCaches/slicerCache{cacheNo}.bin");
                    using (var cacheStream = cacheEntry.Open())
                    {
                        byte[] cacheBytes = PivotBinaryXml.BuildPivotSlicerCacheBin(
                            slicer, info.PivotName, info.TabId, info.CacheId, info.ItemCount);
                        cacheStream.Write(cacheBytes, 0, cacheBytes.Length);
                    }
                }

                if (tableSlicers.Count > 0 || pivotSlicers.Count > 0)
                {
                    int partNo = nextSheetSlicerPart++;
                    _sheetSlicerPartNos[sheetId] = partNo;
                    var payloads = new List<(string, string, string, int)>();
                    foreach ((Slicer slicer, _) in tableSlicers)
                        payloads.Add((slicer.DisplayName, slicer.CacheName, slicer.DisplayCaption, slicer.Columns));
                    foreach ((PivotSlicer slicer, _) in pivotSlicers)
                        payloads.Add((slicer.DisplayName, slicer.CacheName, slicer.DisplayCaption, slicer.Columns));
                    var partEntry = _excelArchiveFile.CreateEntry($"xl/slicers/slicer{partNo}.bin");
                    using (var partStream = partEntry.Open())
                    {
                        byte[] partBytes = PivotBinaryXml.BuildSlicersPartBin(payloads);
                        partStream.Write(partBytes, 0, partBytes.Length);
                    }
                }

                if (_sheetTimelines.TryGetValue(sheetId, out var timelines))
                {
                    foreach ((Timeline timeline, int partNo) in timelines)
                    {
                        var info = _resolvedTimelineInfo[(timeline, partNo)];
                        var partEntry = _excelArchiveFile.CreateEntry($"xl/timelines/timeline{partNo}.xml");
                        using (var partWriter = new StreamWriter(partEntry.Open(), new UTF8Encoding(false)))
                            partWriter.Write(SlicerParts.BuildTimelinePartXml(timeline, info.Start));
                        var cacheEntry = _excelArchiveFile.CreateEntry(
                            $"xl/timelineCaches/timelineCache{partNo}.xml");
                        using var cacheWriter = new StreamWriter(cacheEntry.Open(), new UTF8Encoding(false));
                        cacheWriter.Write(SlicerParts.BuildTimelineCacheXml(
                            timeline, info.PivotName, info.TabId, info.CacheId, info.Start, info.End));
                    }
                }
            }
        }

        private void WriteDrawingParts()
        {
            foreach (int sheetId in DrawingSheetIds())
            {
                List<Chart> charts = _sheetCharts.TryGetValue(sheetId, out List<Chart>? sheetCharts)
                    ? sheetCharts
                    : [];
                string sheetName = _sheetList[sheetId - 1].name;
                _sheetChartCells.TryGetValue(sheetId, out ChartCellStore? chartCells);
                var chartIds = new List<int>(charts.Count);
                foreach (Chart chart in charts)
                {
                    int chartId = _nextChartId++;
                    chartIds.Add(chartId);
                    var chartEntry = _excelArchiveFile.CreateEntry($"xl/charts/chart{chartId}.xml");
                    using var chartWriter = new StreamWriter(chartEntry.Open(), new UTF8Encoding(false));
                    chartWriter.Write(ChartParts.BuildChartXml(chart, sheetName, chartCells, xlsb: true));
                }
                List<Image> images = _sheetImages.TryGetValue(sheetId, out List<Image>? sheetImages)
                    ? sheetImages
                    : [];
                List<string> imageMedia = _sheetImageMedia.TryGetValue(sheetId, out List<string>? media)
                    ? media
                    : [];
                List<Shape> shapes = _sheetShapes.TryGetValue(sheetId, out List<Shape>? sheetShapes)
                    ? sheetShapes
                    : [];
                List<Slicer> slicers = _sheetSlicers.TryGetValue(sheetId, out var sheetSlicers)
                    ? sheetSlicers.Select(entry => entry.Slicer).ToList()
                    : [];
                List<PivotSlicer> pivotSlicers = _sheetPivotSlicers.TryGetValue(sheetId, out var sheetPivotSlicers)
                    ? sheetPivotSlicers.Select(entry => entry.Slicer).ToList()
                    : [];
                List<Timeline> timelines = _sheetTimelines.TryGetValue(sheetId, out var sheetTimelines)
                    ? sheetTimelines.Select(entry => entry.Timeline).ToList()
                    : [];
                var drawingEntry = _excelArchiveFile.CreateEntry($"xl/drawings/drawing{sheetId}.xml");
                using (var drawingWriter = new StreamWriter(drawingEntry.Open(), new UTF8Encoding(false)))
                {
                    drawingWriter.Write(DrawingParts.BuildDrawingXml(
                        charts, chartIds, images, shapes, slicers, pivotSlicers, timelines));
                }
                var drawingRelsEntry = _excelArchiveFile.CreateEntry($"xl/drawings/_rels/drawing{sheetId}.xml.rels");
                using var drawingRelsWriter = new StreamWriter(drawingRelsEntry.Open(), new UTF8Encoding(false));
                drawingRelsWriter.Write(DrawingParts.BuildDrawingRelsXml(chartIds, imageMedia));
            }
            foreach (var (mediaName, mediaData) in _mediaParts.Parts)
            {
                var mediaEntry = _excelArchiveFile.CreateEntry($"xl/media/{mediaName}");
                using var mediaStream = mediaEntry.Open();
                mediaStream.Write(mediaData, 0, mediaData.Length);
            }
        }

        private void WriteCommentParts()
        {
            foreach (int sheetId in _sheetComments.Keys.OrderBy(id => id))
            {
                byte[] commentsBin = CommentParts.BuildXlsbCommentsBin(sheetId, _sheetComments[sheetId]);
                var commentsEntry = _excelArchiveFile.CreateEntry($"xl/comments/comment{sheetId}.bin");
                using (var commentsStream = commentsEntry.Open())
                {
                    commentsStream.Write(commentsBin, 0, commentsBin.Length);
                }
                var vmlEntry = _excelArchiveFile.CreateEntry($"xl/drawings/commentsDrawing{sheetId}.vml");
                using var vmlWriter = new StreamWriter(vmlEntry.Open(), new UTF8Encoding(false));
                vmlWriter.Write(CommentParts.BuildVmlXml(_sheetComments[sheetId]));
            }
        }

        private void PrepareThreadedParts()
        {
            if (_threadedPrepared || _sheetThreadedComments.Count == 0)
            {
                return;
            }
            var people = new Dictionary<string, ThreadedPerson>(StringComparer.Ordinal);
            foreach (var pair in _sheetThreadedComments.OrderBy(entry => entry.Key))
            {
                int sheetId = pair.Key;
                string scope = $"xl/worksheets/sheet{sheetId}.bin";
                string xml = ThreadedCommentParts.BuildThreadedCommentsXml(pair.Value, scope, out Dictionary<string, ThreadedPerson> sheetPeople);
                _threadedXmlBySheet[sheetId] = xml;
                foreach (ThreadedPerson person in sheetPeople.Values)
                {
                    people[person.Id] = person;
                }
                if (!_sheetComments.TryGetValue(sheetId, out List<SheetComment>? comments))
                {
                    comments = [];
                    _sheetComments[sheetId] = comments;
                }
                foreach (SheetThreadedComment entry in pair.Value)
                {
                    bool exists = false;
                    foreach (SheetComment existing in comments)
                    {
                        if (existing.Reference == entry.Reference)
                        {
                            exists = true;
                            break;
                        }
                    }
                    if (!exists)
                    {
                        comments.Add(new SheetComment(
                            entry.Reference,
                            ThreadedCommentParts.ClassicCompanion(entry.Thread, entry.Thread.Id!)));
                    }
                }
            }
            if (people.Count > 0)
            {
                _personsXml = ThreadedCommentParts.BuildPersonsXml(people);
            }
            _threadedPrepared = true;
        }

        private void WriteThreadedParts()
        {
            foreach (var pair in _threadedXmlBySheet.OrderBy(entry => entry.Key))
            {
                var entry = _excelArchiveFile.CreateEntry($"xl/threadedComments/threadedComment{pair.Key}.xml");
                using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
                writer.Write(pair.Value);
            }
            if (_personsXml is not null)
            {
                var entry = _excelArchiveFile.CreateEntry(ThreadedCommentParts.PersonsPartPath);
                using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
                writer.Write(_personsXml);
            }
        }

        private void BeginSheetImages(int sheetId)
        {
            Image[] images = _activeSheetOptions?.Images ?? [];
            if (images.Length == 0)
            {
                return;
            }
            _sheetImages[sheetId] = new List<Image>(images);
            var names = new List<string>(images.Length);
            foreach (Image image in images)
            {
                names.Add(_mediaParts.Name(image));
            }
            _sheetImageMedia[sheetId] = names;
        }

        private void BeginSheetCharts(int sheetId)
        {
            Chart[] charts = _activeSheetOptions?.Charts ?? [];
            if (charts.Length == 0)
            {
                return;
            }
            _sheetCharts[sheetId] = new List<Chart>(charts);
            _sheetChartCells[sheetId] = new ChartCellStore(ChartParts.ChartCellSpans(charts));
        }

        private void BeginSheetShapes(int sheetId)
        {
            Shape[] shapes = _activeSheetOptions?.Shapes ?? [];
            if (shapes.Length == 0)
            {
                return;
            }
            _sheetShapes[sheetId] = new List<Shape>(shapes);
        }

        private void BeginSheetComments(int sheetId)
        {
            SheetComment[] comments = _activeSheetOptions?.Comments ?? [];
            if (comments.Length == 0)
            {
                return;
            }
            _sheetComments[sheetId] = new List<SheetComment>(comments);
        }

        private void BeginSheetThreadedComments(int sheetId)
        {
            SheetThreadedComment[] threaded = _activeSheetOptions?.ThreadedComments ?? [];
            if (threaded.Length == 0)
            {
                return;
            }
            _sheetThreadedComments[sheetId] = new List<SheetThreadedComment>(threaded);
        }

        private void BeginSheetSlicers(int sheetId)
        {
            Slicer[] slicers = _activeSheetOptions?.Slicers ?? [];
            if (slicers.Length == 0)
            {
                return;
            }
            List<Slicer> resolved = SlicerParts.Normalize(
                slicers, _activeSheetOptions!.Tables, _slicerNames, _slicerCacheNamesSet, _slicerTargets);
            var list = new List<(Slicer, int)>(resolved.Count);
            foreach (Slicer slicer in resolved)
            {
                int partNo = _nextSlicerPart++;
                list.Add((slicer, partNo));
                _slicerCacheNames.Add(slicer.CacheName);
                _slicerCachePartNos.Add(partNo);
            }
            _sheetSlicers[sheetId] = list;
        }

        private void BeginSheetLinks(int sheetId)
        {
            _currentLinkRids = new Dictionary<string, string>(StringComparer.Ordinal);
            int tableCount = _sheetTables.TryGetValue(sheetId, out var entries) ? entries.Count : 0;
            // Pivot slicers/timelines are only resolved at finalize time, so
            // their drawing presence must come from the sheet options here.
            bool hasDrawing = HasSheetDrawing(sheetId)
                || (_activeSheetOptions?.PivotSlicers.Length > 0)
                || (_activeSheetOptions?.Timelines.Length > 0);
            bool hasComments = (_sheetComments.TryGetValue(sheetId, out List<SheetComment>? comments) && comments.Count > 0)
                || (_sheetThreadedComments.TryGetValue(sheetId, out List<SheetThreadedComment>? threaded) && threaded.Count > 0);
            bool hasThreaded = _sheetThreadedComments.TryGetValue(sheetId, out List<SheetThreadedComment>? threadedAll) && threadedAll.Count > 0;
            int slicerRelBase = 2 + tableCount + (hasDrawing ? 1 : 0) + (hasComments ? 2 : 0) + (hasThreaded ? 1 : 0);
            bool hasSlicerPart = _sheetSlicers.ContainsKey(sheetId) || _pendingPivotSlicers is { Count: > 0 };
            bool hasTimelinePart = _pendingTimelines is { Count: > 0 };
            _currentSheetSlicerRelId = hasSlicerPart ? slicerRelBase : null;
            _currentSheetTimelineRelId = hasTimelinePart ? slicerRelBase + (hasSlicerPart ? 1 : 0) : null;
            _sheetSlicerRelIds[sheetId] = (_currentSheetSlicerRelId, _currentSheetTimelineRelId);
            _linkRidStart = slicerRelBase + (hasSlicerPart ? 1 : 0) + (hasTimelinePart ? 1 : 0);
        }

        private int RegisterDxf(DifferentialStyle? dxf)
        {
            if (dxf is null)
            {
                return -1;
            }
            byte[] payload = ConditionalFormattingBinary.BuildDxfPayload(dxf, RegisterNumberFormatId);
            string key = Convert.ToHexString(payload);
            if (!_dxfIndex.TryGetValue(key, out int index))
            {
                index = _dxfPayloads.Count;
                _dxfIndex[key] = index;
                _dxfPayloads.Add(payload);
            }
            return index;
        }

        private int HyperlinkStyleXf(CellStyle? cellStyle)
            => cellStyle is null
                ? (_hyperlinkStyleXf ??= RegisterStyle(new CellStyle { FontColor = "0563C1", Underline = true }))
                : RegisterStyle(CellStyle.Merge(new CellStyle { FontColor = "0563C1", Underline = true }, cellStyle));

        private string? LinkRid(Hyperlink link)
        {
            if (link.IsInternal)
            {
                return null;
            }
            if (!_currentLinkRids.TryGetValue(link.Target, out string? rid))
            {
                rid = $"rId{_linkRidStart + _currentLinkRids.Count}";
                _currentLinkRids[link.Target] = rid;
            }
            return rid;
        }

        private void WriteHyperlinkCell(Hyperlink link, int column, int styleXf)
        {
            int sheetId = _sheetList[sheetCnt - 1].sheetId;
            string? rid = LinkRid(link);
            if (!_sheetHyperlinks.TryGetValue(sheetId, out var links))
            {
                links = [];
                _sheetHyperlinks[sheetId] = links;
            }
            links.Add((_currentAbsoluteRow, column + _currentStartingColumn, link, rid));
            WriteString(link.Text, column, bolded: false, styleOverride: styleXf);
        }

        internal static byte[] BuildHLinkPayload(int row, int column, Hyperlink link, string? rid)
        {
            string relationship;
            string location;
            string display;
            if (link.IsInternal)
            {
                relationship = string.Empty;
                location = link.Location!;
                display = link.Location!;
            }
            else
            {
                relationship = rid ?? string.Empty;
                location = string.Empty;
                display = link.Target;
            }
            using var payload = new MemoryStream();
            Span<byte> header = stackalloc byte[16];
            BinaryPrimitives.WriteInt32LittleEndian(header.Slice(0, 4), row);
            BinaryPrimitives.WriteInt32LittleEndian(header.Slice(4, 4), row);
            BinaryPrimitives.WriteInt32LittleEndian(header.Slice(8, 4), column);
            BinaryPrimitives.WriteInt32LittleEndian(header.Slice(12, 4), column);
            payload.Write(header);
            foreach (string value in new[] { relationship, location, link.Tooltip ?? string.Empty, display })
            {
                byte[] wide = XlsbFormulaContext.WideString(value);
                payload.Write(wide, 0, wide.Length);
            }
            return payload.ToArray();
        }

        private void ValidateHyperlinkTargets()
        {
            if (_sheetHyperlinks.Count == 0)
            {
                return;
            }
            var sheetNames = new HashSet<string>(_sheetList.Select(sheet => sheet.name), StringComparer.OrdinalIgnoreCase);
            foreach (var links in _sheetHyperlinks.Values)
            {
                foreach (var (_, _, link, _) in links)
                {
                    if (!link.IsInternal)
                    {
                        continue;
                    }
                    string? sheetName = ParseInternalSheetName(link.Location!);
                    if (sheetName is not null && !sheetNames.Contains(sheetName))
                    {
                        throw new InvalidOperationException(
                            $"Hyperlink target '{link.Target}' refers to sheet '{sheetName}', which is not in the workbook.");
                    }
                }
            }
        }

        private static string? ParseInternalSheetName(string location)
        {
            if (location.StartsWith('\''))
            {
                var builder = new StringBuilder();
                for (int i = 1; i < location.Length; i++)
                {
                    if (location[i] == '\'')
                    {
                        if (i + 1 < location.Length && location[i + 1] == '\'')
                        {
                            builder.Append('\'');
                            i++;
                            continue;
                        }

                        return i + 1 < location.Length && location[i + 1] == '!' ? builder.ToString() : null;
                    }

                    builder.Append(location[i]);
                }

                return null;
            }

            int bang = location.IndexOf('!');
            return bang > 0 ? location[..bang] : null;
        }

        private void BeginSheetPivots(int sheetId)
        {
            _activePivotFeeders = null;
            _pivotOverlay = null;
            int sheetIndex = sheetCnt - 1;
            _writtenSheets.Add(sheetIndex);
            string currentSheetName = _currentSheetTitle ?? string.Empty;
            if (_pendingPivots.TryGetValue(currentSheetName, out List<PivotRender>? pending))
            {
                _pendingPivots.Remove(currentSheetName);
                _pivotOverlay = PivotParts.MergeCells(pending);
                _sheetPivots[sheetId] = pending.ToList();
            }
            _pendingPivotSlicers = null;
            _pendingTimelines = null;
            if (_activeSheetOptions is null)
            {
                return;
            }
            List<PivotPlan> plans = PivotParts.NormalizePlans(
                _activeSheetOptions.Pivots, _activeSheetOptions.Tables, _pivotNames, currentSheetName);
            foreach (PivotPlan plan in plans)
            {
                int targetIndex = _sheetList.FindIndex(sheet =>
                    string.Equals(sheet.name, plan.TargetSheet, StringComparison.OrdinalIgnoreCase));
                if (targetIndex >= 0 && targetIndex != sheetIndex && _writtenSheets.Contains(targetIndex))
                {
                    throw new ArgumentException(
                        $"pivot target sheet '{plan.TargetSheet}' was written before its source sheet; " +
                        "write the pivot's sheet after the source sheet");
                }
            }
            if (_activeSheetOptions.PivotSlicers.Length > 0)
            {
                _pendingPivotSlicers = SlicerParts.NormalizePivotSlicers(
                    _activeSheetOptions.PivotSlicers, plans, _slicerNames, _slicerCacheNamesSet, _slicerTargets);
            }
            if (_activeSheetOptions.Timelines.Length > 0)
            {
                _pendingTimelines = SlicerParts.NormalizeTimelines(
                    _activeSheetOptions.Timelines, plans, _activeSheetOptions.Tables,
                    _slicerNames, _slicerCacheNamesSet, _slicerTargets);
            }
            _activePivotFeeders = plans.Select(plan => new PivotFeeder(plan, trackAllFields: true)).ToList();
        }

        private void ResolvePivotSlicersAndTimelines()
        {
            bool hasSlicers = _pendingPivotSlicers is { Count: > 0 };
            bool hasTimelines = _pendingTimelines is { Count: > 0 };
            if (!hasSlicers && !hasTimelines)
                return;
            int sheetId = _sheetList[sheetCnt - 1].sheetId;
            List<PivotRender> placed = _sheetPivots.TryGetValue(sheetId, out List<PivotRender>? renders)
                ? renders
                : [];
            PivotRender RenderFor(string pivotName)
                => placed.FirstOrDefault(render =>
                    string.Equals(render.Plan.Name, pivotName, StringComparison.OrdinalIgnoreCase))
                    ?? throw new ArgumentException($"pivot slicer pivot '{pivotName}' is not placed on this sheet");
            int FieldIndexOf(PivotRender render, string field, string pivotName)
            {
                int index = render.ColumnNames.FindIndex(name =>
                    string.Equals(name, field, StringComparison.OrdinalIgnoreCase));
                if (index < 0)
                    throw new ArgumentException($"pivot field '{field}' is not a column of pivot '{pivotName}'");
                return index;
            }
            int TargetTabId(PivotRender render)
            {
                int index = _sheetList.FindIndex(sheet =>
                    string.Equals(sheet.name, render.Plan.TargetSheet, StringComparison.OrdinalIgnoreCase));
                return index >= 0 ? index + 1 : 1;
            }

            if (hasSlicers)
            {
                var resolved = new List<(PivotSlicer, int)>();
                foreach (PivotSlicer slicer in _pendingPivotSlicers!)
                {
                    PivotRender render = RenderFor(slicer.Pivot);
                    int fieldIndex = FieldIndexOf(render, slicer.Field, slicer.Pivot);
                    int partNo = _nextSlicerPart++;
                    uint cacheId = SlicerParts.PivotCacheUid(render.Plan.Name);
                    _pivotSlicerCacheIds[render.CacheId] = cacheId;
                    int itemCount = render.SharedItems.TryGetValue(fieldIndex, out List<object>? items)
                        ? items.Count
                        : 0;
                    _slicerCacheNames.Add(slicer.CacheName);
                    _slicerCachePartNos.Add(partNo);
                    resolved.Add((slicer, partNo));
                    _resolvedPivotSlicerInfo[(slicer, partNo)] = (render.Plan.Name, TargetTabId(render), cacheId, itemCount);
                }
                _sheetPivotSlicers[sheetId] = resolved;
            }

            if (hasTimelines)
            {
                var resolved = new List<(Timeline, int)>();
                foreach (Timeline timeline in _pendingTimelines!)
                {
                    PivotRender render = RenderFor(timeline.Pivot);
                    int fieldIndex = FieldIndexOf(render, timeline.Field, timeline.Pivot);
                    (DateOnly start, DateOnly end) = SlicerParts.TimelineBounds(
                        render, fieldIndex, render.Plan.Name, timeline.Field);
                    int partNo = _nextTimelinePart++;
                    uint cacheId = SlicerParts.PivotCacheUid(render.Plan.Name);
                    _pivotSlicerCacheIds[render.CacheId] = cacheId;
                    _timelineCacheNames.Add(timeline.CacheName);
                    _timelineCachePartNos.Add(partNo);
                    resolved.Add((timeline, partNo));
                    _resolvedTimelineInfo[(timeline, partNo)] =
                        (render.Plan.Name, TargetTabId(render), cacheId, start, end);
                }
                _sheetTimelines[sheetId] = resolved;
            }
        }

        private readonly Dictionary<(PivotSlicer Slicer, int PartNo), (string PivotName, int TabId, uint CacheId, int ItemCount)>
            _resolvedPivotSlicerInfo = new();
        private readonly Dictionary<(Timeline Timeline, int PartNo), (string PivotName, int TabId, uint CacheId, DateOnly Start, DateOnly End)>
            _resolvedTimelineInfo = new();

        private void FeedPivotRow(int absoluteRow, int startingColumn, int columnCount)
        {
            if (_activePivotFeeders is not { Count: > 0 })
            {
                return;
            }
            try
            {
                foreach (PivotFeeder feeder in _activePivotFeeders)
                {
                    feeder.Feed(absoluteRow, absoluteColumn =>
                    {
                        int relative = absoluteColumn - startingColumn;
                        return relative >= 0 && relative < columnCount
                            ? _dataColReader.GetValue(relative)
                            : null;
                    });
                }
            }
            catch
            {
                MarkAborted();
                throw;
            }
        }

        private int PlacePivots(int writtenRowNum, int startingRow, int startingColumn, int outlineStartRow)
        {
            int sheetId = _sheetList[sheetCnt - 1].sheetId;
            if (_pivotOverlay is not null)
            {
                var tail = new Dictionary<int, Dictionary<int, object?>>();
                foreach (var ((row, column), value) in _pivotOverlay)
                {
                    if (row >= outlineStartRow)
                    {
                        if (!tail.TryGetValue(row, out Dictionary<int, object?>? cells))
                        {
                            cells = new Dictionary<int, object?>();
                            tail[row] = cells;
                        }
                        cells[column] = value;
                    }
                }
                if (tail.Count > 0)
                    writtenRowNum = WritePivotRowsBiff(tail, writtenRowNum, startingRow, startingColumn);
                outlineStartRow = Math.Max(outlineStartRow, startingRow + writtenRowNum);
            }
            if (_activePivotFeeders is not { Count: > 0 })
            {
                return writtenRowNum;
            }

            var renders = new List<PivotRender>();
            foreach (PivotFeeder feeder in _activePivotFeeders)
            {
                PivotRender render = feeder.Result();
                render.PivotId = _nextPivotId;
                render.CacheId = _nextPivotId++;
                render.NumFmtIds = render.Pivot.Values
                    .Select(spec => spec.NumberFormat is null ? (int?)null : RegisterNumberFormatId(spec.NumberFormat))
                    .ToList();
                _pivotRenders.Add(render);
                renders.Add(render);
            }
            string currentSheetName = _currentSheetTitle ?? string.Empty;
            var sameSheet = renders
                .Where(render => string.Equals(render.Plan.TargetSheet, currentSheetName, StringComparison.OrdinalIgnoreCase))
                .ToList();
            if (sameSheet.Count > 0)
            {
                Dictionary<(int Row, int Column), object?> merged = PivotParts.MergeCells(sameSheet);
                int firstRow = merged.Keys.Min(key => key.Row);
                int firstFreeRow = Math.Max(startingRow + writtenRowNum, outlineStartRow);
                if (firstRow < firstFreeRow)
                {
                    throw new ArgumentException(
                        "a pivot table on the source sheet must start below the sheet's data " +
                        $"(first free row {firstFreeRow + 1}); got row {firstRow + 1}");
                }
                var byRow = new Dictionary<int, Dictionary<int, object?>>();
                foreach (var ((row, column), value) in merged)
                {
                    if (!byRow.TryGetValue(row, out Dictionary<int, object?>? cells))
                    {
                        cells = new Dictionary<int, object?>();
                        byRow[row] = cells;
                    }
                    cells[column] = value;
                }
                writtenRowNum = WritePivotRowsBiff(byRow, writtenRowNum, startingRow, startingColumn);
                if (!_sheetPivots.TryGetValue(sheetId, out List<PivotRender>? placed))
                {
                    placed = [];
                    _sheetPivots[sheetId] = placed;
                }
                placed.AddRange(sameSheet);
            }
            foreach (PivotRender render in renders)
            {
                if (sameSheet.Contains(render))
                    continue;
                int targetIndex = _sheetList.FindIndex(sheet =>
                    string.Equals(sheet.name, render.Plan.TargetSheet, StringComparison.OrdinalIgnoreCase));
                if (targetIndex >= 0 && targetIndex != sheetCnt - 1 && _writtenSheets.Contains(targetIndex))
                {
                    throw new ArgumentException(
                        $"pivot target sheet '{render.Plan.TargetSheet}' was written before its source sheet");
                }
                if (!_pendingPivots.TryGetValue(render.Plan.TargetSheet, out List<PivotRender>? queue))
                {
                    queue = [];
                    _pendingPivots[render.Plan.TargetSheet] = queue;
                }
                queue.Add(render);
            }
            return writtenRowNum;
        }

        private int WritePivotRowsBiff(
            Dictionary<int, Dictionary<int, object?>> rowsByRow, int writtenRowNum, int startingRow, int startingColumn)
        {
            foreach (int absoluteRow in rowsByRow.Keys.OrderBy(row => row))
            {
                Dictionary<int, object?> cells = rowsByRow[absoluteRow];
                int firstColumn = cells.Keys.Min();
                int lastColumn = cells.Keys.Max();
                InitPivotRow(absoluteRow, firstColumn, lastColumn);
                foreach ((int column, object? value) in cells.OrderBy(pair => pair.Key))
                {
                    if (value is null or DBNull)
                        continue;
                    WritePivotScalarCellBiff(value, column - startingColumn);
                }
                FlushRowBuffer();
                writtenRowNum = Math.Max(writtenRowNum, absoluteRow + 1 - startingRow);
            }
            return writtenRowNum;
        }

        private void InitPivotRow(int rowNumber, int firstColumn, int lastColumn)
        {
            Span<byte> buff = stackalloc byte[27];
            buff[0] = 0; // BrtRowHdr
            buff[1] = 25;
            BitConverter.TryWriteBytes(buff[2..], rowNumber);
            BitConverter.TryWriteBytes(buff[10..], (ushort)300);
            buff[15] = 1; // ccolspan
            BitConverter.TryWriteBytes(buff[19..], firstColumn);
            BitConverter.TryWriteBytes(buff[23..], lastColumn);
            WriteToRowBuffer(buff);
        }

        private void WritePivotScalarCellBiff(object rawVal, int column)
        {
            if (rawVal is FormattedCell formatted)
            {
                WriteFormattedCellXlsb(formatted.Value, RegisterFormat(formatted.Format), column);
                return;
            }
            switch (rawVal)
            {
                case string text:
                    WriteString(text, column, bolded: false, styleOverride: -1);
                    break;
                case bool boolean:
                    WriteBool(boolean, column, 0);
                    break;
                case DateTime dateTime:
                    WriteDateTime(dateTime, column, XfStyleDateTime);
                    break;
                case DateOnly dateOnly:
                    WriteDate(dateOnly.ToDateTime(TimeOnly.MinValue), column, XfStyleDate);
                    break;
                case DateTimeOffset dateTimeOffset:
                    WriteDateTime(dateTimeOffset.DateTime, column, XfStyleDateTime);
                    break;
                case sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal:
                    WriteFormattedCellXlsb(rawVal, 0, column);
                    break;
                default:
                {
                    object? converted = PivotParts.PivotCellValue(rawVal);
                    if (converted is not null && !ReferenceEquals(converted, rawVal))
                        WritePivotScalarCellBiff(converted, column);
                    else
                        WriteString(Convert.ToString(rawVal, CultureInfo.InvariantCulture) ?? string.Empty,
                            column, bolded: false, styleOverride: -1);
                    break;
                }
            }
        }

        private void BeginSheetTables(int sheetId)
        {
            _activeTables = null;
            ExcelTable[] tables = _activeSheetOptions?.Tables ?? [];
            if (tables.Length == 0)
            {
                return;
            }
            var states = new List<TableWriteState>(tables.Length);
            var entries = new List<(int TableId, string RelId)>(tables.Length);
            foreach (ExcelTable table in tables)
            {
                var state = new TableWriteState(table, _nextTableId++);
                _tableNames.Add(table.DisplayName);
                states.Add(state);
                entries.Add((state.Id, $"rId{1 + entries.Count + 1}"));
            }
            _activeTables = states;
            _sheetTables[sheetId] = entries;
        }

        private void CaptureTableRow(int absoluteRow, int startingColumn, int columnCount)
        {
            if (_activeTables is not { Count: > 0 })
            {
                return;
            }
            try
            {
                foreach (TableWriteState state in _activeTables)
                {
                    state.CaptureRow(absoluteRow, startingColumn, columnCount, column => _dataColReader.GetValue(column));
                }
            }
            catch
            {
                MarkAborted();
                throw;
            }
        }

        private void FinalizeActiveTables()
        {
            if (_activeTables is not { Count: > 0 })
            {
                return;
            }
            foreach (TableWriteState state in _activeTables)
            {
                string[] names = state.ResolveColumnNames();
                var totals = state.ResolveTotalsChoices();
                _tableRegistry[state.Id] = (state.Table.DisplayName, names, _currentSheetTitle ?? string.Empty);
                _tablesBin[state.Id] = BuildTableBin(state, names, totals, _currentSheetTitle);
            }
            ResolvePivotSlicersAndTimelines();
        }

        private static int TotalsIlta(string function) => function switch
        {
            "average" => 1,
            "count" => 2,
            "countNums" => 3,
            "max" => 4,
            "min" => 5,
            "sum" => 6,
            "stdDev" => 7,
            "var" => 8,
            "custom" => 9,
            _ => 0,
        };

        private byte[] BuildTableBin(
            TableWriteState state,
            string[] names,
            (string Function, string? Label, string? Formula)[] totals,
            string? sheetTitle)
        {
            ExcelTable table = state.Table;
            TableBounds bounds = state.Bounds;
            int tableId = state.Id;
            using var output = new MemoryStream();

            output.Write(TableRules.Acuid($"{tableId}:{table.DisplayName}"));

            using (var payload = new MemoryStream())
            using (var payloadWriter = new BinaryWriter(payload, Encoding.UTF8, leaveOpen: true))
            {
                payload.Write(TableRules.Rfx(bounds.FirstColumn, bounds.FirstRow, bounds.LastColumn, bounds.LastRow));
                payloadWriter.Write(0u); // lt = LTRANGE
                payloadWriter.Write((uint)tableId);
                payloadWriter.Write(table.HeaderRow ? 1u : 0u);
                payloadWriter.Write(table.TotalsRow ? 1u : 0u);
                payloadWriter.Write(table.TotalsRow ? 1u : 0u); // fShowTotals
                for (int i = 0; i < 6; i++)
                {
                    payloadWriter.Write(-1);
                }
                payloadWriter.Write(0u); // dwConnID
                payloadWriter.Write(TableRules.NullableWideString(table.DisplayName));
                payloadWriter.Write(TableRules.NullableWideString(table.DisplayName));
                payloadWriter.Write(0u); // stComment empty
                for (int i = 0; i < 3; i++)
                {
                    payloadWriter.Write(TableRules.NullableWideString(null));
                }
                TableRules.WriteBrtRecord(output, 0x157, payload.ToArray());
            }

            output.Write(TableRules.Acuid($"{tableId}:{table.DisplayName}:list"));
            if (table.HeaderRow)
            {
                int filterLastRow = table.TotalsRow ? bounds.LastRow - 1 : bounds.LastRow;
                TableRules.WriteBrtRecord(output, 0xA1,
                    TableRules.Rfx(bounds.FirstColumn, bounds.FirstRow, bounds.LastColumn, filterLastRow));
                TableRules.WriteBrtRecord(output, 0xA2, Array.Empty<byte>());
            }

            TableRules.WriteBrtRecord(output, 0x159, BitConverter.GetBytes((uint)names.Length));
            for (int i = 0; i < names.Length; i++)
            {
                int index = i + 1;
                output.Write(TableRules.Acuid($"{tableId}:{table.DisplayName}:{index}"));
                (string Function, string? Label, string? Formula) choice =
                    i < totals.Length ? totals[i] : ("none", null, null);
                int ilta = TotalsIlta(choice.Function);
                using var columnPayload = new MemoryStream();
                using (var columnWriter = new BinaryWriter(columnPayload, Encoding.UTF8, leaveOpen: true))
                {
                    columnWriter.Write((uint)index);
                    columnWriter.Write((uint)ilta);
                    for (int j = 0; j < 3; j++)
                    {
                        columnWriter.Write(-1);
                    }
                    columnWriter.Write(0u); // idqsif
                    columnWriter.Write(TableRules.NullableWideString(null));
                    columnWriter.Write(TableRules.NullableWideString(names[i]));
                    columnWriter.Write(TableRules.NullableWideString(choice.Function == "label" || choice.Function == "none" ? choice.Label : null));
                    for (int j = 0; j < 3; j++)
                    {
                        columnWriter.Write(TableRules.NullableWideString(null));
                    }
                }
                TableRules.WriteBrtRecord(output, 0x15B, columnPayload.ToArray());
                if (ilta == 9)
                {
                    if (choice.Formula is null)
                    {
                        throw new ArgumentException(
                            $"table '{table.DisplayName}': the totals formula needs a formula context");
                    }
                    string normalized = FormulaTextEncoder.Encode(choice.Formula);
                    byte[] parsed = XlsbFormulaCompiler.Compile(
                        normalized,
                        GetFormulaContext(),
                        sheet: sheetTitle,
                        originColumn: bounds.FirstColumn + i,
                        originRow: bounds.LastRow);
                    using var totalsPayload = new MemoryStream();
                    totalsPayload.WriteByte(0x00);
                    totalsPayload.Write(parsed, 0, parsed.Length);
                    TableRules.WriteBrtRecord(output, 0x160, totalsPayload.ToArray());
                }
                TableRules.WriteBrtRecord(output, 0x15C, Array.Empty<byte>());
            }
            TableRules.WriteBrtRecord(output, 0x15A, Array.Empty<byte>());

            ushort flags = 0;
            if (table.ShowFirstColumn) flags |= 0x01;
            if (table.ShowLastColumn) flags |= 0x02;
            if (table.ShowRowStripes) flags |= 0x04;
            if (table.ShowColumnStripes) flags |= 0x08;
            using (var stylePayload = new MemoryStream())
            {
                stylePayload.Write(BitConverter.GetBytes(flags));
                stylePayload.Write(TableRules.NullableWideString(table.StyleName));
                TableRules.WriteBrtRecord(output, 0x201, stylePayload.ToArray());
            }
            TableRules.WriteBrtRecord(output, 0x158, Array.Empty<byte>());
            return output.ToArray();
        }

        private static void WriteListParts(Stream stream, IReadOnlyList<string> relIds)
        {
            using var buffer = new MemoryStream();
            TableRules.WriteBrtRecord(buffer, 0x294, BitConverter.GetBytes((uint)relIds.Count));
            foreach (string relId in relIds)
            {
                TableRules.WriteBrtRecord(buffer, 0x295, TableRules.NullableWideString(relId));
            }
            TableRules.WriteBrtRecord(buffer, 0x296, Array.Empty<byte>());
            byte[] bytes = buffer.ToArray();
            stream.Write(bytes, 0, bytes.Length);
        }

        private void WriteColsWidth()
        {
            var options = _activeSheetOptions;
            var columns = new SortedSet<int>();
            for (int i = (int)_startCol; i < (int)_endCol; i++)
                columns.Add(i);
            if (options is not null)
            {
                foreach (int column in options.HiddenColumns)
                    columns.Add(column);
                if (options.ColumnOutline is not null)
                {
                    foreach (int column in options.ColumnOutline.Indices())
                        columns.Add(column);
                }
                foreach (int column in options.ColumnWidths.Keys)
                    columns.Add(column);
            }

            WriteBrtRecord(_stream, 0x0186, Array.Empty<byte>());
            foreach (int column in columns)
            {
                if (column < 0 || column >= 16_384)
                    continue;
                double width;
                bool hasFixedWidth = TryGetFixedColumnWidth(column, out double fixedWidth);
                if (hasFixedWidth)
                {
                    width = fixedWidth;
                }
                else
                {
                    int dataIndex = column - (int)_startCol;
                    width = dataIndex >= 0 && dataIndex < _columnCount && dataIndex < _colWidthsArray.Length && _colWidthsArray[dataIndex] > 0
                        ? _colWidthsArray[dataIndex]
                        : 8.0;
                }
                if (width > 255) width = 255;
                uint coldx = (uint)Math.Round(width * 256);
                ushort flags = 0x02;
                if (options is not null)
                {
                    if (options.HiddenColumns.Contains(column))
                        flags |= 0x01;
                    if (options.ColumnOutline is { } outline)
                    {
                        (int level, _) = outline.StateAt(column);
                        flags |= (ushort)(level << 8);
                        if (outline.CollapsedAt(column))
                            flags |= 0x1000;
                    }
                }
                byte[] payload = new byte[18];
                BitConverter.TryWriteBytes(payload.AsSpan(0, 4), (uint)column);
                BitConverter.TryWriteBytes(payload.AsSpan(4, 4), (uint)column);
                BitConverter.TryWriteBytes(payload.AsSpan(8, 4), coldx);
                BitConverter.TryWriteBytes(payload.AsSpan(16, 2), flags);
                WriteBrtRecord(_stream, 0x003C, payload);
            }
            WriteBrtRecord(_stream, 0x0187, Array.Empty<byte>());
        }

        private void WriteFreezeRecords(int splitColumn, int splitRow)
        {
            // BrtPane (0x97): the split as doubles, the first visible cell of
            // the bottom-right pane, the active pane (bottomLeft, as in the
            // template) and the frozen flags (0x03), mirroring xlspy.
            byte[] panePayload = new byte[29];
            BinaryPrimitives.WriteDoubleLittleEndian(panePayload.AsSpan(0, 8), splitColumn);
            BinaryPrimitives.WriteDoubleLittleEndian(panePayload.AsSpan(8, 8), splitRow);
            BinaryPrimitives.WriteUInt32LittleEndian(panePayload.AsSpan(16, 4), (uint)splitRow);
            BinaryPrimitives.WriteUInt32LittleEndian(panePayload.AsSpan(20, 4), (uint)splitColumn);
            BinaryPrimitives.WriteUInt32LittleEndian(panePayload.AsSpan(24, 4), 2);
            panePayload[28] = 0x03;
            TableRules.WriteBrtRecord(_stream, 0x97, panePayload);

            // BrtSel (0x98): the active pane follows the split shape; the
            // selection is the first unfrozen cell.
            uint activePane = (splitColumn > 0, splitRow > 0) switch
            {
                (true, true) => 0u,
                (true, false) => 1u,
                _ => 2u,
            };
            byte[] selPayload = new byte[36];
            BinaryPrimitives.WriteUInt32LittleEndian(selPayload.AsSpan(0, 4), activePane);
            BinaryPrimitives.WriteUInt32LittleEndian(selPayload.AsSpan(4, 4), (uint)splitRow);
            BinaryPrimitives.WriteUInt32LittleEndian(selPayload.AsSpan(8, 4), (uint)splitColumn);
            BinaryPrimitives.WriteUInt32LittleEndian(selPayload.AsSpan(16, 4), 1);
            BinaryPrimitives.WriteUInt32LittleEndian(selPayload.AsSpan(20, 4), (uint)splitRow);
            BinaryPrimitives.WriteUInt32LittleEndian(selPayload.AsSpan(24, 4), (uint)splitRow);
            BinaryPrimitives.WriteUInt32LittleEndian(selPayload.AsSpan(28, 4), (uint)splitColumn);
            BinaryPrimitives.WriteUInt32LittleEndian(selPayload.AsSpan(32, 4), (uint)splitColumn);
            TableRules.WriteBrtRecord(_stream, 0x98, selPayload);
        }

        private void InitSheet(bool doAutofiler)
        {
            _colA = BitConverter.GetBytes(_startCol); // start col
            _colZ = BitConverter.GetBytes(_endCol); // end col

            _colA.CopyTo(_sheet1Bytes, 40);
            _colZ.CopyTo(_sheet1Bytes, 44);

            // Patch the template head (BrtWsProp + BrtBeginWsView) for tab
            // colour, fit-to-page, view flags and zoom, mirroring xlspy.
            Span<byte> head = stackalloc byte[84];
            _sheet1Bytes.AsSpan(0, 84).CopyTo(head);
            if (_activeSheetOptions?.PrintSettings?.FitToPage == true)
                head[7] |= 0x01; // fFitToPage in BrtWsProp
            if (_activeSheetOptions?.TabColorRgb is { } tabColorRgb)
            {
                // BrtColor at template bytes 9..17: RGB type, opaque.
                byte[] argb = Convert.FromHexString(tabColorRgb);
                head[9] = 0x05;
                head[10] = 0;
                head[11] = 0;
                head[12] = 0;
                head[13] = argb[1];
                head[14] = argb[2];
                head[15] = argb[3];
                head[16] = argb[0];
            }
            if (_activeSheetOptions is { } viewOptions)
            {
                // BrtBeginWsView flag byte at template offset 54: fDspGrid
                // (0x04), fDspRwCol (0x08), fDspZeros (0x10), fRightToLeft (0x20).
                byte viewFlags = head[54];
                if (!viewOptions.Source.ShowGridLines)
                    viewFlags &= unchecked((byte)~0x04);
                if (!viewOptions.Source.ShowRowColHeaders)
                    viewFlags &= unchecked((byte)~0x08);
                if (!viewOptions.Source.ShowZeroValues)
                    viewFlags &= unchecked((byte)~0x10);
                if (viewOptions.Source.RightToLeft)
                    viewFlags |= 0x20;
                head[54] = viewFlags;
                if (viewOptions.Source.Zoom is { } zoom)
                {
                    // wScale and wScaleNormal at payload offsets 18 and 20 (template 72 and 74).
                    BinaryPrimitives.WriteUInt16LittleEndian(head.Slice(72, 2), (ushort)zoom);
                    BinaryPrimitives.WriteUInt16LittleEndian(head.Slice(74, 2), (ushort)zoom);
                }
            }
            _stream.Write(head);

            if (_activeSheetOptions?.Freeze is { } freeze)
            {
                WriteFreezeRecords(freeze.XSplit, freeze.YSplit);
                _stream.Write(_sheet1Bytes.AsSpan(123, 157 - 123));
            }
            else
            {
                if (doAutofiler)
                {
                    _stream.Write(_stickHeaderA1bytes);
                }

                // BrtWsFmtInfo ends at template offset 159; its last two payload bytes
                // hold the maximum row and column outline levels.
                _stream.Write(_sheet1Bytes.AsSpan()[84..157]);
            }
            _stream.WriteByte((byte)(_activeSheetOptions?.RowOutline?.MaxLevel ?? 0));
            _stream.WriteByte((byte)(_activeSheetOptions?.ColumnOutline?.MaxLevel ?? 0));

            WriteColsWidth();
            _stream.Write(_sheet1Bytes, 159, 175 - 159); // BrtACBegin
            _stream.WriteByte(38); // pos. 175 ?
            _stream.WriteByte(0); // pos. 176 // BrtACEnd
        }

        /// <summary>Flushes the current row buffer to the ZIP entry stream.</summary>
        private void FlushRowBuffer()
        {
            if (_rowBufferPosition > 0)
            {
                _stream.Write(_rowBuffer, 0, _rowBufferPosition);
                _rowBufferPosition = 0;
            }
        }

        private void EnsureRowBuffer(int size)
        {
            if (size > _rowBuffer.Length)
            {
                // A single record larger than the buffer: flush the pending bytes and let the
                // caller write the oversized record directly.
                FlushRowBuffer();
                return;
            }

            if (_rowBufferPosition + size > _rowBuffer.Length)
            {
                FlushRowBuffer();
            }
        }

        private void WriteToRowBuffer(ReadOnlySpan<byte> data)
        {
            if (data.Length > _rowBuffer.Length)
            {
                FlushRowBuffer();
                _stream.Write(data);
                return;
            }

            EnsureRowBuffer(data.Length);
            data.CopyTo(_rowBuffer.AsSpan(_rowBufferPosition));
            _rowBufferPosition += data.Length;
        }

        private void WriteVarintToRowBuffer(uint value)
        {
            Span<byte> buffer = stackalloc byte[5];
            int position = 0;
            while (value >= 0x80)
            {
                buffer[position++] = (byte)((value & 0x7F) | 0x80);
                value >>= 7;
            }
            buffer[position++] = (byte)value;
            WriteToRowBuffer(buffer[..position]);
        }

        //private readonly static byte[] rowNeededBytes = { 0, 0, 0, 0, 44, 1, 0, 0, 0, 1, 0, 0, 0 };
        private void InitRow(int rowNumber)
            => InitRow(rowNumber, hidden: false, heightTwips: null, outlineLevel: 0, collapsed: false);

        private void InitRow(int rowNumber, bool hidden, int? heightTwips, int outlineLevel, bool collapsed)
        {
            Span<byte> buff = stackalloc byte[27];
            buff[0] = 0; // BrtRowHdr
            buff[1] = 25;
            BitConverter.TryWriteBytes(buff[2..], rowNumber);
            // ixfe at payload offset 4 is zero
            ushort height = (ushort)(heightTwips ?? 300);
            BitConverter.TryWriteBytes(buff[10..], height);
            buff[13] = BuildRowHeaderFlags(hidden, heightTwips.HasValue, outlineLevel, collapsed);
            buff[15] = 1; // ccolspan
            BitConverter.TryWriteBytes(buff[19..], _startCol);
            BitConverter.TryWriteBytes(buff[23..], _endCol);

            WriteToRowBuffer(buff);// 6 + 13 + 4 + 4 = 27
        }

        private static byte BuildRowHeaderFlags(bool hidden, bool customHeight, int outlineLevel, bool collapsed)
            => (byte)((outlineLevel & 0x07)
                | (collapsed ? 0x08 : 0)
                | (hidden ? 0x10 : 0)
                | (customHeight ? 0x20 : 0));

        private void GetRowHeaderOptions(int absoluteRow, out bool hidden, out int? heightTwips, out int outlineLevel, out bool collapsed)
        {
            hidden = false;
            heightTwips = null;
            outlineLevel = 0;
            collapsed = false;
            var options = _activeSheetOptions;
            if (options is null)
                return;
            hidden = options.HiddenRows.Contains(absoluteRow);
            if (options.RowHeights.TryGetValue(absoluteRow, out double height))
                heightTwips = (int)Math.Round(height * 20);
            if (options.RowOutline is { } outline)
            {
                (outlineLevel, bool outlineHidden) = outline.StateAt(absoluteRow);
                hidden |= outlineHidden;
                collapsed = outline.CollapsedAt(absoluteRow);
            }
        }

        private void WriteTrailingRowHeader(int rowNumber, bool hidden, int? heightTwips, int outlineLevel, bool collapsed)
        {
            Span<byte> buff = stackalloc byte[27];
            buff[0] = 0; // BrtRowHdr
            buff[1] = 25;
            BitConverter.TryWriteBytes(buff[2..], rowNumber);
            ushort height = (ushort)(heightTwips ?? 300);
            BitConverter.TryWriteBytes(buff[10..], height);
            buff[13] = BuildRowHeaderFlags(hidden, heightTwips.HasValue, outlineLevel, collapsed);
            buff[15] = 1; // ccolspan
            WriteToRowBuffer(buff);
        }

        private void WriteDouble(double val, int colNum, int styleNum = 0)
        {
            Span<byte> buff = stackalloc byte[18];
            buff[0] = 5;
            buff[1] = 16;
            BitConverter.TryWriteBytes(buff[2..], colNum + _currentStartingColumn);
            BitConverter.TryWriteBytes(buff[6..], styleNum);
            BitConverter.TryWriteBytes(buff[10..], val);
            WriteToRowBuffer(buff);
        }

        private void WriteBool(bool val, int colNum, int styleNum = 0)
        {
            Span<byte> buff = stackalloc byte[11];
            buff[0] = 0x04;
            buff[1] = 8 + 1;
            BitConverter.TryWriteBytes(buff[2..], colNum + _currentStartingColumn);
            BitConverter.TryWriteBytes(buff[6..], styleNum);
            buff[10] = (byte)(val ? 1 : 0);
            WriteToRowBuffer(buff);
        }

        private void WriteErrorCell(int colNum, int styleNum, string errorLiteral)
        {
            // BrtCellError (0x0003): column, style, BErr byte. The codes are the
            // BIFF error codes (0=#NULL!, 7=#DIV/0!, 15=#VALUE!, 23=#REF!,
            // 29=#NAME?, 36=#NUM!, 42=#N/A, 43=#GETTING_DATA), not 0..6.
            byte errorByte = errorLiteral switch
            {
                "#DIV/0!" => 7,
                "#NUM!" => 36,
                "#NULL!" => 0,
                "#VALUE!" => 15,
                "#REF!" => 23,
                "#NAME?" => 29,
                "#N/A" => 42,
                _ => 15,
            };
            Span<byte> buff = stackalloc byte[11];
            buff[0] = 0x03;
            buff[1] = 8 + 1;
            BitConverter.TryWriteBytes(buff[2..], colNum + _currentStartingColumn);
            BitConverter.TryWriteBytes(buff[6..], styleNum);
            buff[10] = errorByte;
            WriteToRowBuffer(buff);
        }

        private bool TryWriteCoercedString(string text, int column, int styleNum, CellStyle? cellStyle = null)
        {
            if (StringsToFormulas && text.Length > 1 && text[0] == '=')
            {
                WriteFormulaCell(new Formula(text), column, _currentAbsoluteRow, styleNum);
                return true;
            }

            if (StringsToNumbers && TryParsePlainDecimal(text, out object number))
            {
                if (number is long integral)
                    WriteInt64Number(integral, column, styleNum);
                else
                    WriteDouble((double)number, column, styleNum);
                return true;
            }

            if (StringsToUrls && IsCoercibleUrl(text))
            {
                int linkStyle = cellStyle is not null
                    ? HyperlinkStyleXf(cellStyle)
                    : styleNum != 0 ? styleNum : HyperlinkStyleXf(null);
                WriteHyperlinkCell(new Hyperlink(text), column, linkStyle);
                return true;
            }

            return false;
        }

        private void WriteBlank(int colNum, int styleNum = 0)
        {
            Span<byte> buff = stackalloc byte[10];
            buff[0] = 0x01;
            buff[1] = 8;
            BitConverter.TryWriteBytes(buff[2..], colNum + _currentStartingColumn);
            BitConverter.TryWriteBytes(buff[6..], styleNum);
            WriteToRowBuffer(buff);
        }

        private void WriteRkNumberInteger(int val, int colNum, int styleNum = 0)
        {
            Span<byte> buff = stackalloc byte[14];
            buff[0] = 2;
            buff[1] = 12;
            BitConverter.TryWriteBytes(buff[2..], colNum + _currentStartingColumn);
            BitConverter.TryWriteBytes(buff[6..], styleNum);

            val <<= 2;
            val |= 0b00000010;

            BitConverter.TryWriteBytes(buff[10..], val);
            WriteToRowBuffer(buff);
        }

        /// <summary>Writes an integer as a 4-byte RK value when it fits, otherwise as an 8-byte double.</summary>
        private void WriteInt64Number(long val, int colNum, int styleNum = 0)
        {
            if (val >= int.MinValue && val <= int.MaxValue)
            {
                int intVal = (int)val;
                if (intVal >= _rRkIntegerLowerLimit && intVal <= _rRkIntegerUpperLimit)
                {
                    WriteRkNumberInteger(intVal, colNum, styleNum);
                    return;
                }
            }
            WriteDouble((double)val, colNum, styleNum);
        }

        // 
        //private void writeIntegerRkGeneralNumber(int val, int colNum/*, int offset = 0*/, byte styleNum = 0)
        //{
        //    //stream.WriteByte(2); // 2= rknumber 5 = double, pos 205, 7 shared string
        //    //stream.WriteByte(8 + 4); // int  , 4 column, 4 style, 4/8 = number
        //    //stream.Write(BitConverter.GetBytes(colNum)); // column number
        //    //stream.Write(BitConverter.GetBytes((uint)0)); // style number stylu 0 - general, 1 date time, 2 date
        //    //Int32RkNumWrite(val, 0);
        //    //stream.Write(_buffer,0, 4);

        //    _buffer[/*offset*/ +0] = 2;
        //    _buffer[/*offset*/ +1] = 12;//8+4
        //    Int32ToBuffer(colNum, /*offset*/ +2);
        //    _buffer[/*offset*/ +6] = styleNum;
        //    _buffer[/*offset*/ +7] = 0;
        //    _buffer[/*offset*/ +8] = 0;
        //    _buffer[/*offset*/ +9] = 0;
        //    RkNumberGeneralWrite((double)val, /*offset*/ +10, false);
        //    stream.Write(_buffer, /*offset*/ +0, /*offset*/ +14);
        //}


        private void WriteString(string stringValue, int colNum, bool bolded = false, int styleOverride = -1)
        {
            ValidateCellText(stringValue);
            if (!_useSharedStrings)
            {
                WriteInlineString(stringValue, colNum, bolded, styleOverride);
                return;
            }

            int index = _sharedStrings.GetOrAddPlain(stringValue);
            WriteStringFromShared(index, colNum, bolded, styleOverride);
        }

        /// <summary>
        /// Writes a rich-text cell. Rich text always goes to the shared-string table
        /// (also with <c>useSharedStrings: false</c>), as Excel does; the SST part is
        /// emitted whenever the table contains a rich item.
        /// </summary>
        private void WriteRichString(CellRichText rich, int colNum, bool bolded, int styleOverride)
        {
            var texts = new StringBuilder();
            var runs = new List<(int Start, int FontId)>();
            int position = 0;
            int currentFontId = 0;

            foreach (object part in rich)
            {
                string text;
                int fontId;
                if (part is TextBlock block)
                {
                    text = block.Text;
                    if (text.Length == 0)
                        continue;
                    fontId = RegisterRichFont(block.Font);
                }
                else
                {
                    text = (string)part;
                    if (text.Length == 0)
                        continue;
                    fontId = 0;
                }

                if (fontId != currentFontId)
                {
                    runs.Add((position, fontId));
                    if (runs.Count > 32767)
                        throw new ArgumentException("XLSB rich text supports at most 32767 formatting runs.", nameof(rich));
                    currentFontId = fontId;
                }
                texts.Append(text);
                position += text.Length;
            }

            string plainText = texts.ToString();
            if (runs.Count == 0)
            {
                WriteString(plainText, colNum, bolded, styleOverride);
                return;
            }

            ValidateCellText(plainText);
            byte[] payload = BuildRichStringPayload(plainText, runs);
            int stringIndex = _sharedStrings.GetOrAddRich(
                Convert.ToBase64String(payload),
                new SharedStringEntry { Text = plainText, RichBinPayload = payload });
            WriteStringFromShared(stringIndex, colNum, bolded, styleOverride);
        }

        private int RegisterRichFont(InlineFont font)
        {
            if (font.Name is { Length: > 31 })
                throw new ArgumentException("XLSB font names are limited to 31 characters.", nameof(font));
            if (font.Color?.Indexed is int indexed && (uint)indexed > byte.MaxValue)
                throw new ArgumentOutOfRangeException(nameof(font), indexed, "XLSB indexed colors must be 0..255.");

            var resolved = new Font(
                name: font.Name, size: font.Size, bold: font.Bold, italic: font.Italic,
                strike: font.Strike, underline: font.Underline, vertAlign: font.VertAlign,
                color: font.Color, charset: font.Charset, family: font.Family, scheme: font.Scheme,
                outline: font.Outline, shadow: font.Shadow, condense: font.Condense, extend: font.Extend);
            if (_fontRegistry.TryGetValue(resolved, out int fontId))
                return fontId;
            fontId = _nextFontId++;
            _fontRegistry[resolved] = fontId;
            return fontId;
        }

        private static byte[] BuildRichStringPayload(string text, List<(int Start, int FontId)> runs)
        {
            byte[] encoded = Encoding.Unicode.GetBytes(text);
            int payloadLength = 1 + 4 + encoded.Length + (runs.Count > 0 ? 4 + runs.Count * 4 : 0);
            byte[] payload = new byte[payloadLength];
            int offset = 0;
            payload[offset++] = 0x01; // fRichStr
            BitConverter.TryWriteBytes(payload.AsSpan(offset), (uint)text.Length);
            offset += 4;
            encoded.CopyTo(payload.AsSpan(offset));
            offset += encoded.Length;
            if (runs.Count > 0)
            {
                BitConverter.TryWriteBytes(payload.AsSpan(offset), (uint)runs.Count);
                offset += 4;
                foreach (var (start, fontId) in runs)
                {
                    BitConverter.TryWriteBytes(payload.AsSpan(offset), (ushort)start);
                    BitConverter.TryWriteBytes(payload.AsSpan(offset + 2), (ushort)fontId);
                    offset += 4;
                }
            }
            return payload;
        }

        /// <summary>
        /// Writes BrtCellSt (0x06): an inline UTF-16 string stored in the cell itself.
        /// This is the <c>useSharedStrings: false</c> path and avoids the shared-string dictionary.
        /// </summary>
        private void WriteInlineString(string stringValue, int colNum, bool bolded, int styleOverride)
        {
            int textLength = Math.Min(stringValue.Length, 32_767);
            int payloadLength = 12 + textLength * 2;
            int styleNum = styleOverride >= 0 ? styleOverride : (bolded ? XfStyleBoldHeader : XfStyleGeneral);

            WriteVarintToRowBuffer(0x06);
            WriteVarintToRowBuffer((uint)payloadLength);
            EnsureRowBuffer(payloadLength);

            Span<byte> header = stackalloc byte[12];
            BitConverter.TryWriteBytes(header, colNum + _currentStartingColumn);
            BitConverter.TryWriteBytes(header[4..], styleNum);
            BitConverter.TryWriteBytes(header[8..], textLength);
            WriteToRowBuffer(header);

            if (textLength > 0)
            {
                Span<byte> encoded = _rowBuffer.AsSpan(_rowBufferPosition, textLength * 2);
                int written = Encoding.Unicode.GetBytes(stringValue.AsSpan(0, textLength), encoded);
                _rowBufferPosition += written;
            }
        }

        private void WriteDateTime(DateTime dateTime, int colNum, int styleNum = XfStyleDateTime)
        {
            double d1 = dateTime.ToOADate();
            WriteDouble(d1, colNum, styleNum);
        }
        private void WriteDate(DateTime dateTime, int colNum, int styleNum = XfStyleDate)
        {
            double d1 = dateTime.ToOADate();
            if (d1 > 1 << 20 - 50_000 || d1 < -(1 << 20 - 50_000))
            {
                WriteDouble(d1, colNum, styleNum);
            }
            else
            {
                Span<byte> buff = stackalloc byte[14];
                buff[0] = 2;
                buff[1] = 12;
                BitConverter.TryWriteBytes(buff[2..], colNum + _currentStartingColumn);
                BitConverter.TryWriteBytes(buff[6..], styleNum);
                RkNumberGeneralWrite(buff[10..],d1);
                WriteToRowBuffer(buff);
            }
        }

        private void WriteStringFromShared(int val, int colNum, bool bolded = false, int styleOverride = -1)
        {
            Span<byte> buff = stackalloc byte[14];
            buff[0] = 7;
            buff[1] = 12;
            BitConverter.TryWriteBytes(buff[2..], colNum + _currentStartingColumn);

            int styleNum = styleOverride >= 0 ? styleOverride : (bolded ? 3 : 0);
            BitConverter.TryWriteBytes(buff[6..], styleNum);

            BitConverter.TryWriteBytes(buff[10..], (int)val);
            WriteToRowBuffer(buff);
        }

        private static void WriteVarint(Stream s, uint value)
        {
            while (value >= 0x80)
            {
                s.WriteByte((byte)((value & 0x7F) | 0x80));
                value >>= 7;
            }
            s.WriteByte((byte)value);
        }

        private static void WriteBrtRecord(Stream s, uint type, byte[] data)
        {
            WriteVarint(s, type);
            WriteVarint(s, (uint)data.Length);
            s.Write(data);
        }

        private static byte[] BuildStFmt(int ifmt, string fmtString)
        {
            int cch = fmtString.Length;
            int remaining = 2 + 4 + cch * 2;
            var data = new byte[2 + remaining];
            data[0] = 0x2C;
            data[1] = (byte)remaining;
            BitConverter.TryWriteBytes(data.AsSpan(2, 2), (ushort)ifmt);
            BitConverter.TryWriteBytes(data.AsSpan(4, 4), cch);
            Encoding.Unicode.GetBytes(fmtString, 0, cch, data, 8);
            return data;
        }

        internal static byte[] BuildXfRecord(int ifmt, int fontId, int fillId, int borderId, ushort flags,
            Alignment? alignment = null, Protection? protection = null, ushort ixfeParent = 0)
        {
            var data = new byte[18];
            data[0] = 0x2F;
            data[1] = 16;
            // payload: ixfeParent, ifmt, iFont, iFill, iBorder, rotation, indent, alignment, flags, grbit
            BitConverter.TryWriteBytes(data.AsSpan(2, 2), ixfeParent);
            BitConverter.TryWriteBytes(data.AsSpan(4, 2), (ushort)ifmt);
            BitConverter.TryWriteBytes(data.AsSpan(6, 2), (ushort)fontId);
            BitConverter.TryWriteBytes(data.AsSpan(8, 2), (ushort)fillId);
            BitConverter.TryWriteBytes(data.AsSpan(10, 2), (ushort)borderId);
            byte rotation = 0;
            byte indent = 0;
            byte alignmentByte = 0x10; // Excel's default: bottom vertical alignment
            byte flagsByte = 0x10;     // Excel's default: locked
            if (alignment is not null)
            {
                rotation = (byte)(alignment.TextRotation ?? 0);
                indent = (byte)(alignment.Indent ?? 0);
                alignmentByte = (byte)(
                    HorizontalByte(alignment.Horizontal)
                    | (VerticalByte(alignment.Vertical) << 3)
                    | (alignment.WrapText == true ? 0x40 : 0)
                    | (alignment.JustifyLastLine == true ? 0x80 : 0));
                flagsByte = (byte)(0x10 | (alignment.ShrinkToFit == true ? 0x01 : 0)
                    | ((alignment.ReadingOrder ?? 0) << 2));
            }
            if (protection is not null)
            {
                flagsByte = (byte)((flagsByte & 0xCF)
                    | (protection.Locked is not false ? 0x10 : 0)
                    | (protection.Hidden == true ? 0x20 : 0));
            }
            data[12] = rotation;
            data[13] = indent;
            data[14] = alignmentByte;
            data[15] = flagsByte;
            BitConverter.TryWriteBytes(data.AsSpan(16, 2), flags);
            return data;
        }

        private static byte HorizontalByte(string? value) => value switch
        {
            "left" => 1,
            "center" => 2,
            "right" => 3,
            "fill" => 4,
            "justify" => 5,
            "centerContinuous" => 6,
            "distributed" => 7,
            _ => 0,
        };

        private static byte VerticalByte(string? value) => value switch
        {
            "top" => 0,
            "center" => 1,
            "justify" => 3,
            "distributed" => 4,
            _ => 2,
        };

        private static int ReadBrtVarint(byte[] data, ref int offset)
        {
            int value = 0;
            int shift = 0;
            while (offset < data.Length)
            {
                byte b = data[offset++];
                value |= (b & 0x7F) << shift;
                if ((b & 0x80) == 0)
                {
                    return value;
                }
                shift += 7;
            }
            return value;
        }

        private static int FindBrtRecord(byte[] data, int start, int recordId)
        {
            int offset = start;
            while (offset < data.Length)
            {
                int header = offset;
                int id = ReadBrtVarint(data, ref offset);
                int length = ReadBrtVarint(data, ref offset);
                if (id == recordId)
                {
                    return header;
                }
                offset += length;
            }
            return -1;
        }

        private static int SkipBrtRecord(byte[] data, int headerOffset)
        {
            int offset = headerOffset;
            _ = ReadBrtVarint(data, ref offset);
            int length = ReadBrtVarint(data, ref offset);
            return offset + length;
        }

        private static int IndexOfBytes(byte[] source, byte[] pattern, int start)
        {
            int last = source.Length - pattern.Length;
            for (int i = Math.Max(start, 0); i <= last; i++)
            {
                bool match = true;
                for (int j = 0; j < pattern.Length; j++)
                {
                    if (source[i + j] != pattern[j])
                    {
                        match = false;
                        break;
                    }
                }
                if (match)
                {
                    return i;
                }
            }
            return -1;
        }

        /// <summary>
        /// Writes a BrtColor ([MS-XLSB] 2.4.337) into eight bytes. RGB colors keep the
        /// historical SST encoding (fValidRGB with xColorType 2, index byte 0xFF);
        /// indexed, theme (with tint) and automatic colors follow [MS-XLSB].
        /// </summary>
        private static void WriteXlsbColor(Span<byte> destination, Color? color)
        {
            destination.Clear();
            if (color is null)
            {
                return;
            }
            if (color.Rgb is not null)
            {
                string argb = color.Rgb;
                destination[0] = 0x05;
                destination[1] = 0xFF;
                destination[2] = 0x00;
                destination[3] = 0x00;
                destination[4] = byte.Parse(argb.AsSpan(2, 2), NumberStyles.HexNumber);
                destination[5] = byte.Parse(argb.AsSpan(4, 2), NumberStyles.HexNumber);
                destination[6] = byte.Parse(argb.AsSpan(6, 2), NumberStyles.HexNumber);
                destination[7] = byte.Parse(argb.AsSpan(0, 2), NumberStyles.HexNumber);
                return;
            }
            if (color.Indexed is int indexed)
            {
                if ((uint)indexed > byte.MaxValue)
                {
                    throw new ArgumentOutOfRangeException(nameof(color), indexed, "XLSB indexed colors must be 0..255.");
                }
                destination[0] = 0x03;
                destination[1] = (byte)indexed;
                destination[7] = 0xFF;
                return;
            }
            if (color.Theme is int theme)
            {
                destination[0] = 0x07;
                destination[1] = (byte)theme;
                short scaled = color.Tint is null
                    ? (short)0
                    : (short)Math.Clamp(Math.Round(color.Tint.Value * 32767), -32768, 32767);
                BitConverter.TryWriteBytes(destination[2..4], scaled);
                destination[7] = 0xFF;
                return;
            }
            // Automatic color: all zero bytes.
        }

        private static byte[] BuildBrtRecord(uint type, byte[] payload)
        {
            using var ms = new MemoryStream(payload.Length + 4);
            WriteBrtRecord(ms, type, payload);
            return ms.ToArray();
        }

        internal static byte[] BuildFontRecord(Font font)
        {
            var payload = new MemoryStream();
            using var bw = new BinaryWriter(payload, Encoding.UTF8, leaveOpen: true);
            ushort flags = 0;
            if (font.Bold == true) flags |= 0x01;
            if (font.Italic == true) flags |= 0x02;
            if (font.Strike == true) flags |= 0x08;
            if (font.Outline == true) flags |= 0x10;
            if (font.Shadow == true) flags |= 0x20;
            if (font.Condense == true) flags |= 0x40;
            if (font.Extend == true) flags |= 0x80;
            double heightValue = font.Size is null ? 220 : Math.Round(font.Size.Value * 20);
            ushort height = (ushort)Math.Clamp(heightValue, 0x14, 0x1FFF);
            ushort weight = (ushort)(font.Bold == true ? 700 : 400);
            ushort baseline = font.VertAlign switch
            {
                "superscript" => 1,
                "subscript" => 2,
                _ => 0,
            };
            byte underline = font.Underline switch
            {
                "single" => 0x01,
                "double" => 0x02,
                "singleAccounting" => 0x21,
                "doubleAccounting" => 0x22,
                _ => 0x00,
            };
            bw.Write(height);
            bw.Write(flags);
            bw.Write(weight);
            bw.Write(baseline);
            bw.Write(underline);
            bw.Write((byte)(font.Family ?? 2));
            bw.Write((byte)(font.Charset ?? 0));
            bw.Write((byte)0);
            var colorBytes = new byte[8];
            WriteXlsbColor(colorBytes, font.Color);
            bw.Write(colorBytes);
            byte scheme = font.Scheme switch
            {
                "major" => 1,
                "minor" => 2,
                _ => (byte)(font.Name is null ? 2 : 0),
            };
            bw.Write(scheme);
            string name = font.Name ?? "Calibri";
            byte[] nameBytes = Encoding.Unicode.GetBytes(name);
            bw.Write((uint)name.Length);
            bw.Write(nameBytes);
            bw.Flush();
            return BuildBrtRecord(0x002B, payload.ToArray());
        }

        private static readonly Dictionary<string, int> _patternFillBytes = new(StringComparer.Ordinal)
        {
            ["none"] = 0, ["solid"] = 1, ["mediumGray"] = 2, ["darkGray"] = 3, ["lightGray"] = 4,
            ["darkHorizontal"] = 5, ["darkVertical"] = 6, ["darkDown"] = 7, ["darkUp"] = 8,
            ["darkGrid"] = 9, ["darkTrellis"] = 10, ["lightHorizontal"] = 11, ["lightVertical"] = 12,
            ["lightDown"] = 13, ["lightUp"] = 14, ["lightGrid"] = 15, ["lightTrellis"] = 16,
            ["gray125"] = 17, ["gray0625"] = 18,
        };

        private static readonly Dictionary<string, byte> _borderStyleBytes = new(StringComparer.Ordinal)
        {
            ["thin"] = 0x01, ["medium"] = 0x02, ["dashed"] = 0x03, ["dotted"] = 0x04,
            ["thick"] = 0x05, ["double"] = 0x06, ["hair"] = 0x07, ["mediumDashed"] = 0x08,
            ["dashDot"] = 0x09, ["mediumDashDot"] = 0x0A, ["dashDotDot"] = 0x0B,
            ["mediumDashDotDot"] = 0x0C, ["slantDashDot"] = 0x0D,
        };

        internal static byte[] BuildFillRecord(IFill fill)
        {
            var payload = new MemoryStream();
            using var bw = new BinaryWriter(payload, Encoding.UTF8, leaveOpen: true);
            var colorBytes = new byte[8];
            if (fill is GradientFill gradient)
            {
                bw.Write((uint)0x28); // gradient fill marker
                WriteXlsbColor(colorBytes, null);
                bw.Write(colorBytes);
                bw.Write(colorBytes);
                bool linear = gradient.FillType == "linear";
                bw.Write((uint)(linear ? 0 : 1));
                double angle = linear && gradient.Degree is not null
                    ? (360 - gradient.Degree.Value) % 360
                    : 0.0;
                bw.Write(angle);
                if (linear)
                {
                    bw.Write(0.0);
                    bw.Write(0.0);
                    bw.Write(0.0);
                    bw.Write(0.0);
                }
                else
                {
                    bw.Write(gradient.Left ?? 0.0);
                    bw.Write(gradient.Right ?? 1.0);
                    bw.Write(gradient.Top ?? 0.0);
                    bw.Write(gradient.Bottom ?? 1.0);
                }
                bw.Write((uint)gradient.Stops.Count);
                foreach (Stop stopItem in gradient.Stops)
                {
                    WriteXlsbColor(colorBytes, stopItem.Color);
                    bw.Write(colorBytes);
                    bw.Write(stopItem.Position);
                }
            }
            else
            {
                PatternFill pattern = (PatternFill)fill;
                bw.Write((uint)_patternFillBytes[pattern.FillType ?? "none"]);
                WriteXlsbColor(colorBytes, pattern.StartColor);
                bw.Write(colorBytes);
                WriteXlsbColor(colorBytes, pattern.EndColor);
                bw.Write(colorBytes);
                bw.Write(new byte[48]); // unused gradient fields
            }
            bw.Flush();
            return BuildBrtRecord(0x002D, payload.ToArray());
        }

        internal static byte[] BuildBorderRecord(Border border)
        {
            var payload = new MemoryStream();
            using var bw = new BinaryWriter(payload, Encoding.UTF8, leaveOpen: true);
            byte diagonal = 0;
            if (border.EffectiveDiagonalDown) diagonal |= 0x01;
            if (border.EffectiveDiagonalUp) diagonal |= 0x02;
            bw.Write(diagonal);
            var colorBytes = new byte[8];
            foreach (Side? side in new[] { border.Top, border.Bottom, border.Left, border.Right, border.Diagonal })
            {
                byte style = side?.Style is not null ? _borderStyleBytes[side.Style] : (byte)0;
                bw.Write(style);
                bw.Write((byte)0);
                WriteXlsbColor(colorBytes, side?.Color);
                bw.Write(colorBytes);
            }
            bw.Flush();
            return BuildBrtRecord(0x002E, payload.ToArray());
        }

        internal override void ValidateStyle(CellStyle style)
        {
            Alignment? alignment = StyleResolver.ResolveAlignment(style);
            if (alignment?.RelativeIndent is not null)
            {
                throw new UnsupportedFeatureException("relative_indent is not supported for XLSB output.");
            }
            Border? border = StyleResolver.ResolveBorder(style);
            if (border is not null)
            {
                var unsupported = new List<string>();
                foreach (var (name, side) in new[]
                {
                    ("vertical", border.Vertical), ("horizontal", border.Horizontal),
                    ("start", border.Start), ("end", border.End),
                })
                {
                    if (side is not null && !side.IsEmpty)
                    {
                        unsupported.Add(name);
                    }
                }
                if (border.Outline is false)
                {
                    unsupported.Add("outline=False");
                }
                if (unsupported.Count > 0)
                {
                    throw new UnsupportedFeatureException(
                        "XLSB output does not support border " + string.Join(", ", unsupported) + ".");
                }
            }
            Font? font = StyleResolver.ResolveFont(style);
            if (font?.Name is { Length: > 31 })
            {
                throw new ArgumentException("XLSB font names are limited to 31 characters.", nameof(style));
            }
            if (style.NumberFormat is { Length: > 255 })
            {
                throw new ArgumentException("XLSB number formats are limited to 255 characters.", nameof(style));
            }
            if (StyleResolver.ResolveFill(style) is GradientFill gradient && gradient.Stops.Count > 256)
            {
                throw new ArgumentException("XLSB gradients support at most 256 stops.", nameof(style));
            }
            if (style.QuotePrefix == true || style.PivotButton == true)
            {
                throw new UnsupportedFeatureException("quotePrefix/pivotButton cell format flags are not supported for XLSB output.");
            }
            if (StyleResolver.ResolveFont(style)?.Color?.Indexed is int indexed && (uint)indexed > byte.MaxValue)
            {
                throw new ArgumentOutOfRangeException(nameof(style), indexed, "XLSB indexed colors must be 0..255.");
            }
        }

        private byte[] BuildStylesBytes()
        {
            if (!_hasCustomFormats && _dxfPayloads.Count == 0)
                return _stylesBin;

            using var ms = new MemoryStream();

            // BrtBeginStyleSheet
            ms.Write(_stylesBin, 0, 3);

            // ── BrtFmt (type 0x0267): header with count ──
            var stFmtList = new List<byte[]>();
            stFmtList.Add(BuildStFmt(164, "yyyy\\-mm\\-dd\\ hh:mm"));
            stFmtList.Add(BuildStFmt(166, "yyyy\\-mm\\-dd"));
            foreach (var kvp in _formatRegistry)
                stFmtList.Add(BuildStFmt(kvp.Value, kvp.Key));

            int fmtCount = 2 + _formatRegistry.Count;
            var fmtHeader = new byte[4];
            BitConverter.TryWriteBytes(fmtHeader, (ushort)fmtCount);
            WriteBrtRecord(ms, 0x0267, fmtHeader);

            // stFmt records as separate Brt sub-records (type=0x2C)
            foreach (var rec in stFmtList)
                ms.Write(rec);

            // BrtEndFmts (type 0x0268)
            WriteBrtRecord(ms, 0x0268, Array.Empty<byte>());

            // ── Fonts: same two fonts as the template plus deduplicated custom fonts ──
            int fontsStart = IndexOfBytes(_stylesBin, _beginFontsMarker, 0);
            if (fontsStart < 0) return _stylesBin;
            int firstFont = fontsStart + 7;
            int fontsEnd = IndexOfBytes(_stylesBin, _endFontsMarker, firstFont);
            int fillsStart = fontsEnd < 0 ? -1 : IndexOfBytes(_stylesBin, _beginFillsMarker, fontsEnd);
            if (fontsEnd < 0 || fillsStart < 0) return _stylesBin;

            ms.Write(_stylesBin, fontsStart, 3);
            var fontsCount = new byte[4];
            BitConverter.TryWriteBytes(fontsCount, 2 + _fontRegistry.Count(kvp => kvp.Value >= 2));
            ms.Write(fontsCount);
            ms.Write(_stylesBin, firstFont, fontsEnd - firstFont);
            foreach (var kvp in _fontRegistry.OrderBy(kvp => kvp.Value))
            {
                if (kvp.Value < 2)
                {
                    continue;
                }
                ms.Write(BuildFontRecord(kvp.Key));
            }
            ms.Write(_stylesBin, fontsEnd, 3);

            // ── Fills: none + gray125 plus deduplicated fills (solid, pattern, gradient) ──
            int firstFill = fillsStart + 7;
            int fillsEnd = IndexOfBytes(_stylesBin, _endFillsMarker, firstFill);
            int bordersStart = fillsEnd < 0 ? -1 : IndexOfBytes(_stylesBin, _beginBordersMarker, fillsEnd);
            if (fillsEnd < 0 || bordersStart < 0) return _stylesBin;

            ms.Write(_stylesBin, fillsStart, 3);
            var fillsCount = new byte[4];
            BitConverter.TryWriteBytes(fillsCount, 2 + _fillRegistry.Count);
            ms.Write(fillsCount);
            ms.Write(_stylesBin, firstFill, fillsEnd - firstFill);
            foreach (var kvp in _fillRegistry.OrderBy(kvp => kvp.Value))
            {
                ms.Write(BuildFillRecord(kvp.Key));
            }
            ms.Write(_stylesBin, fillsEnd, 3);

            // ── Borders: the built-in empty border plus deduplicated custom borders ──
            int firstBorder = bordersStart + 7;
            int bordersEnd = IndexOfBytes(_stylesBin, _endBordersMarker, firstBorder);
            int cellStyleXfsStart = bordersEnd < 0 ? -1 : IndexOfBytes(_stylesBin, _beginCellStyleXfsMarker, bordersEnd);
            if (bordersEnd < 0 || cellStyleXfsStart < 0) return _stylesBin;

            ms.Write(_stylesBin, bordersStart, 3);
            var bordersCount = new byte[4];
            BitConverter.TryWriteBytes(bordersCount, 1 + _borderRegistry.Count);
            ms.Write(bordersCount);
            ms.Write(_stylesBin, firstBorder, bordersEnd - firstBorder);
            foreach (var kvp in _borderRegistry.OrderBy(kvp => kvp.Value))
            {
                ms.Write(BuildBorderRecord(kvp.Key));
            }
            ms.Write(_stylesBin, bordersEnd, 3);

            // ── cellStyleXFs: template copy, or built from registered named styles ──
            var namedRegistrations = NamedStyleRegistrations;
            var normalRegistration = namedRegistrations.FirstOrDefault(entry =>
                string.Equals(entry.Style.Name, "Normal", StringComparison.OrdinalIgnoreCase));
            var otherRegistrations = namedRegistrations
                .Where(entry => !string.Equals(entry.Style.Name, "Normal", StringComparison.OrdinalIgnoreCase))
                .ToList();
            int cellXfRecStart = IndexOfBytes(_stylesBin, _endCellStyleXfsMarker, cellStyleXfsStart);
            if (cellXfRecStart < 0) return _stylesBin;
            if (namedRegistrations.Count == 0)
            {
                ms.Write(_stylesBin, cellStyleXfsStart, cellXfRecStart + 3 - cellStyleXfsStart);
            }
            else
            {
                byte[] WriteStyleXf(StyleComponent component)
                {
                    Alignment? alignment = StyleResolver.ResolveAlignment(component.Style);
                    Protection? protection = StyleResolver.ResolveProtection(component.Style);
                    ushort flags = (ushort)(
                        (component.NumFmtId != 0 ? 0x01 : 0)
                        | (component.FontId != 0 ? 0x02 : 0)
                        | (alignment is not null ? 0x04 : 0)
                        | (component.BorderId != 0 ? 0x08 : 0)
                        | (component.FillId != 0 ? 0x10 : 0)
                        | (protection is not null ? 0x20 : 0));
                    return BuildXfRecord(
                        component.NumFmtId, component.FontId, component.FillId, component.BorderId,
                        flags, alignment, protection, ixfeParent: 0xFFFF);
                }

                var styleXfCount = new byte[4];
                BitConverter.TryWriteBytes(styleXfCount, (uint)(otherRegistrations.Count + 1));
                WriteBrtRecord(ms, 0x0272, styleXfCount);
                ms.Write(normalRegistration.Style is null
                    ? BuildXfRecord(0, 0, 0, 0, 0x0000, ixfeParent: 0xFFFF)
                    : WriteStyleXf(_styleComponents[normalRegistration.XfIndex]));
                foreach (var registration in otherRegistrations)
                    ms.Write(WriteStyleXf(_styleComponents[registration.XfIndex]));
                WriteBrtRecord(ms, 0x0273, Array.Empty<byte>());
            }

            // Find the end of the cellXFs section to copy the rest of the template after it.
            int cellXfSectionEnd = IndexOfBytes(_stylesBin, _endCellXfsMarker, cellXfRecStart + 3);
            if (cellXfSectionEnd < 0) return _stylesBin;

            // ── Build custom cellXFs section ──
            int totalXf = 4 + _formatXfMap.Count + _styleComponents.Count;

            var xfHeader = new byte[4];
            BitConverter.TryWriteBytes(xfHeader, (ushort)totalXf);
            WriteBrtRecord(ms, 0x0269, xfHeader);

            ms.Write(BuildXfRecord(0, 0, 0, 0, 0x0000));
            ms.Write(BuildXfRecord(164, 0, 0, 0, 0x0001));
            ms.Write(BuildXfRecord(166, 0, 0, 0, 0x0001));
            ms.Write(BuildXfRecord(0, 1, 0, 0, 0x0000));

            // Format XFs and style XFs share one index space, so they must be emitted
            // in index order: the position in cellXfs is the value a cell references.
            var customXfs = new SortedDictionary<int, byte[]>();
            foreach (var kvp in _formatXfMap)
            {
                customXfs[kvp.Value] = BuildXfRecord(_formatRegistry[kvp.Key], 0, 0, 0, 0x0001);
            }
            foreach (var kvp in _styleComponents)
            {
                StyleComponent component = kvp.Value;
                Alignment? alignment = StyleResolver.ResolveAlignment(component.Style);
                Protection? protection = StyleResolver.ResolveProtection(component.Style);
                ushort flags = (ushort)(
                    (component.NumFmtId != 0 ? 0x01 : 0)
                    | (component.FontId != 0 ? 0x02 : 0)
                    | (alignment is not null ? 0x04 : 0)
                    | (component.BorderId != 0 ? 0x08 : 0)
                    | (component.FillId != 0 ? 0x10 : 0)
                    | (protection is not null ? 0x20 : 0));
                customXfs[kvp.Key] = BuildXfRecord(
                    component.NumFmtId, component.FontId, component.FillId, component.BorderId,
                    flags, alignment, protection);
            }
            foreach (var xf in customXfs.Values)
            {
                ms.Write(xf);
            }

            WriteBrtRecord(ms, 0x026A, Array.Empty<byte>());

            // ── Copy remaining template, splicing in named styles and registered DXFs ──
            int afterCellXf = cellXfSectionEnd + 3;
            int segmentStart = afterCellXf;
            if (namedRegistrations.Count > 0)
            {
                int cellStylesBegin = FindBrtRecord(_stylesBin, afterCellXf, 0x26B);
                int cellStylesEnd = cellStylesBegin < 0 ? -1 : FindBrtRecord(_stylesBin, cellStylesBegin + 1, 0x26C);
                if (cellStylesBegin < 0 || cellStylesEnd < 0)
                {
                    throw new InvalidOperationException("XLSB styles template has no cell styles section.");
                }
                ms.Write(_stylesBin, segmentStart, cellStylesBegin - segmentStart);
                var cellStyleCount = new byte[4];
                BitConverter.TryWriteBytes(cellStyleCount, (uint)(otherRegistrations.Count + 1));
                WriteBrtRecord(ms, 0x26B, cellStyleCount);
                void WriteCellStyleRecord(string name, uint ixf, int? builtinId, bool hidden, bool forceBuiltin)
                {
                    ushort grbit = (ushort)((forceBuiltin || builtinId is not null ? 0x01 : 0) | (hidden ? 0x02 : 0));
                    byte[] nameBytes = Encoding.Unicode.GetBytes(name);
                    byte[] payload = new byte[12 + nameBytes.Length];
                    BitConverter.TryWriteBytes(payload.AsSpan(0, 4), ixf);
                    BitConverter.TryWriteBytes(payload.AsSpan(4, 2), grbit);
                    payload[6] = (byte)(builtinId ?? 0);
                    payload[7] = 0xFF;
                    BitConverter.TryWriteBytes(payload.AsSpan(8, 4), (uint)name.Length);
                    nameBytes.CopyTo(payload.AsSpan(12));
                    WriteBrtRecord(ms, 0x30, payload);
                }
                NamedStyle? normalStyle = normalRegistration.Style;
                WriteCellStyleRecord("Normal", 0, normalStyle?.BuiltinId ?? 0, normalStyle?.Hidden ?? false, forceBuiltin: true);
                for (int i = 0; i < otherRegistrations.Count; i++)
                {
                    NamedStyle style = otherRegistrations[i].Style;
                    WriteCellStyleRecord(style.Name, (uint)(i + 1), style.BuiltinId, style.Hidden, forceBuiltin: false);
                }
                WriteBrtRecord(ms, 0x26C, Array.Empty<byte>());
                segmentStart = SkipBrtRecord(_stylesBin, cellStylesEnd);
            }
            if (_dxfPayloads.Count == 0)
            {
                ms.Write(_stylesBin, segmentStart, _stylesBin.Length - segmentStart);
            }
            else
            {
                int dxfsBegin = FindBrtRecord(_stylesBin, segmentStart, 0x1F9);
                int dxfsEnd = dxfsBegin < 0 ? -1 : FindBrtRecord(_stylesBin, dxfsBegin + 1, 0x1FA);
                if (dxfsBegin < 0 || dxfsEnd < 0)
                {
                    throw new InvalidOperationException("XLSB styles template has no DXF section.");
                }
                ms.Write(_stylesBin, segmentStart, dxfsBegin - segmentStart);
                using (var beginPayload = new MemoryStream())
                {
                    Span<byte> countBytes = stackalloc byte[4];
                    BinaryPrimitives.WriteUInt32LittleEndian(countBytes, (uint)_dxfPayloads.Count);
                    beginPayload.Write(countBytes);
                    WriteBrtRecord(ms, 0x1F9, beginPayload.ToArray());
                }
                foreach (byte[] dxfPayload in _dxfPayloads)
                {
                    WriteBrtRecord(ms, 0x1FB, dxfPayload);
                }
                WriteBrtRecord(ms, 0x1FA, Array.Empty<byte>());
                int afterDxfs = SkipBrtRecord(_stylesBin, dxfsEnd);
                ms.Write(_stylesBin, afterDxfs, _stylesBin.Length - afterDxfs);
            }

            return ms.ToArray();
        }

        internal override void FinalizeFile()
        {
            ValidateHyperlinkTargets();
            PrepareThreadedParts();
            SaveSst();
            foreach (var (tableId, tableBin) in _tablesBin.OrderBy(entry => entry.Key))
            {
                var tableEntry = _excelArchiveFile.CreateEntry($"xl/tables/table{tableId}.bin");
                using var tableStream = tableEntry.Open();
                tableStream.Write(tableBin, 0, tableBin.Length);
            }
            WriteSlicerParts();
            WritePivotParts();
            WriteDrawingParts();
            WriteCommentParts();
            WriteThreadedParts();
            var newEntry = _excelArchiveFile.CreateEntry(@"xl/styles.bin");
            using (var str = newEntry.Open())
            {
                using var sw = new BinaryWriter(str);
                sw.Write(BuildStylesBytes());
            }

            newEntry = _excelArchiveFile.CreateEntry(@"xl/workbook.bin");
            using (var str = newEntry.Open())
            {
                using var sw = new BinaryWriter(str);
                if (_workbookProtection is { } workbookProtection && workbookProtection.LockStructure)
                {
                    byte[] protectionRecord = ProtectionBinary.BuildWorkbookProtectionRecord(workbookProtection);
                    int insertOffset = ProtectionBinary.FindRecordHeader(
                        _workbookBinStart,
                        ProtectionBinary.BookViewsBeginRecordId);
                    sw.Write(_workbookBinStart, 0, insertOffset);
                    sw.Write(protectionRecord, 0, protectionRecord.Length);
                    sw.Write(_workbookBinStart, insertOffset, _workbookBinStart.Length - insertOffset);
                }
                else
                {
                    sw.Write(_workbookBinStart);
                }

                for (int i = 0; i < _sheetList.Count; i++)
                {
                    var (name, pathInArchive, pathOnDisc, isHidden, nameInArchive, sheetId, _) = _sheetList[i];

                    string rId = $"rId{sheetId}";

                    sw.Write((byte)156);
                    sw.Write((byte)1);
                    sw.Write((byte)(4 + 3 * 4 + name.Length * 2 + rId.Length * 2));

                    if (isHidden)
                        sw.Write(BitConverter.GetBytes((int)1));
                    else
                        sw.Write(BitConverter.GetBytes((int)0));


                    sw.Write(BitConverter.GetBytes(sheetId));
                    sw.Write(BitConverter.GetBytes(rId.Length));
                    foreach (var m in rId)
                    {
                        sw.Write((byte)(m));
                        sw.Write((byte)(m >> 8));
                    }
                    sw.Write(BitConverter.GetBytes(name.Length));
                    foreach (var m in name)
                    {
                        sw.Write((byte)(m));
                        sw.Write((byte)(m >> 8));
                    }
                }


                sw.Write(_workbookBinMiddle);
                WriteDefinedNames(sw);

                sw.Write(InsertWorkbookPivotCaches(
                    _formulaContext is not null ? BuildRecalculationWorkbookEnd() : _workbookBinEnd));
            }

            for (int i = 0; i < _sheetList.Count; i++)
            {
                var (_, _, _, _, _, sheetId,_) = _sheetList[i];
                newEntry = _excelArchiveFile.CreateEntry($@"xl/worksheets/binaryIndex{sheetId}.bin");
                using var str = newEntry.Open();
                using var sw = new BinaryWriter(str);
                sw.Write(_binaryIndexBin);
            }

            newEntry = _excelArchiveFile.CreateEntry(@"[Content_Types].xml");
            using (var str = newEntry.Open())
            {
                using var sw = new StreamWriter(str, Encoding.UTF8);
                sw.WriteLine(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>");
                sw.Write(@"<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">");
                sw.Write(@"<Default Extension=""bin"" ContentType=""application/vnd.ms-excel.sheet.binary.macroEnabled.main""/>");
                sw.Write(@"<Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>");
                sw.Write(@"<Default Extension=""xml"" ContentType=""application/xml""/>");
                sw.Write(_mediaParts.ContentTypeDefaults());
                if (_sheetComments.Count > 0)
                {
                    sw.Write(@"<Default Extension=""vml"" ContentType=""application/vnd.openxmlformats-officedocument.vmlDrawing""/>");
                }

                for (int i = 0; i < _sheetList.Count; i++)
                {
                    var (name, pathInArchive, pathOnDisc, isHidden, nameInArchive, sheetId,_) = _sheetList[i];

                    sw.Write($@"<Override PartName=""/{pathInArchive}"" ContentType=""application/vnd.ms-excel.worksheet""/>");
                    sw.Write($@"<Override PartName=""/xl/worksheets/binaryIndex{sheetId}.bin"" ContentType=""application/vnd.ms-excel.binIndexWs""/>");
                }

                sw.Write(@"<Override PartName=""/xl/styles.bin"" ContentType=""application/vnd.ms-excel.styles""/>");
                if (_useSharedStrings || _sharedStrings.HasRich)
                {
                    sw.Write(@"<Override PartName=""/xl/sharedStrings.bin"" ContentType=""application/vnd.ms-excel.sharedStrings""/>");
                }
                sw.Write(@"<Override PartName=""/xl/theme/theme1.xml"" ContentType=""application/vnd.openxmlformats-officedocument.theme+xml""/>");
                foreach (int tableId in _tablesBin.Keys.OrderBy(id => id))
                {
                    sw.Write($@"<Override PartName=""/xl/tables/table{tableId}.bin"" ContentType=""application/vnd.ms-excel.table""/>");
                }
                foreach (int sheetId in DrawingSheetIds())
                {
                    sw.Write($@"<Override PartName=""/xl/drawings/drawing{sheetId}.xml"" ContentType=""application/vnd.openxmlformats-officedocument.drawing+xml""/>");
                }
                for (int chartId = 1; chartId < _nextChartId; chartId++)
                {
                    sw.Write($@"<Override PartName=""/xl/charts/chart{chartId}.xml"" ContentType=""{ChartParts.ChartContentType}""/>");
                }
                foreach (int sheetId in _sheetComments.Keys.OrderBy(id => id))
                {
                    sw.Write($@"<Override PartName=""/xl/comments/comment{sheetId}.bin"" ContentType=""application/vnd.ms-excel.comments""/>");
                }
                foreach (int sheetId in _sheetThreadedComments.Keys.OrderBy(id => id))
                {
                    sw.Write($@"<Override PartName=""/xl/threadedComments/threadedComment{sheetId}.xml"" ContentType=""{ThreadedCommentParts.ThreadedCommentsContentType}""/>");
                }
                if (_sheetThreadedComments.Count > 0)
                {
                    sw.Write($@"<Override PartName=""/{ThreadedCommentParts.PersonsPartPath}"" ContentType=""{ThreadedCommentParts.PersonsContentType}""/>");
                }
                foreach (PivotRender render in _pivotRenders)
                {
                    sw.Write($@"<Override PartName=""/xl/pivotTables/pivotTable{render.PivotId}.bin"" ContentType=""application/vnd.ms-excel.pivotTable""/>");
                    sw.Write($@"<Override PartName=""/xl/pivotCache/pivotCacheDefinition{render.CacheId}.bin"" ContentType=""application/vnd.ms-excel.pivotCacheDefinition""/>");
                }
                foreach (int slicerPartNo in _sheetSlicerPartNos.Values.OrderBy(partNo => partNo))
                {
                    sw.Write($@"<Override PartName=""/xl/slicers/slicer{slicerPartNo}.bin"" ContentType=""application/vnd.ms-excel.slicer""/>");
                }
                foreach (int cachePartNo in _slicerCachePartNos)
                {
                    sw.Write($@"<Override PartName=""/xl/slicerCaches/slicerCache{cachePartNo}.bin"" ContentType=""application/vnd.ms-excel.slicerCache""/>");
                }
                foreach (int timelinePartNo in _timelineCachePartNos)
                {
                    sw.Write($@"<Override PartName=""/xl/timelines/timeline{timelinePartNo}.xml"" ContentType=""application/vnd.ms-excel.timeline+xml""/>");
                    sw.Write($@"<Override PartName=""/xl/timelineCaches/timelineCache{timelinePartNo}.xml"" ContentType=""application/vnd.ms-excel.timelineCache+xml""/>");
                }

                if (HasDocumentProperties)
                {
                    sw.Write("<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/>");
                    sw.Write("<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>");
                }
                if (HasCustomProperties)
                {
                    sw.Write("<Override PartName=\"/docProps/custom.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.custom-properties+xml\"/>");
                }
                sw.Write(@"</Types>");
            }

            newEntry = _excelArchiveFile.CreateEntry($"xl/_rels/workbook.bin.rels");
            using (var str = newEntry.Open())
            {
                using var sw = new StreamWriter(str, Encoding.UTF8);
                sw.WriteLine(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>");
                sw.Write(@"<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">");

                for (int i = 0; i < _sheetList.Count; i++)
                {
                    var (name, pathInArchive, pathOnDisc, isHidden, nameInArchive, sheetId,_) = _sheetList[i];
                    string rId = $"rId{sheetId}";
                    sw.Write($@"<Relationship Id=""{rId}"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/{nameInArchive}""/>");
                }

                sw.Write($@"<Relationship Id=""rId{_sheetList.Count + 2}"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.bin""/>");
                if (_useSharedStrings || _sharedStrings.HasRich)
                {
                    sw.Write($@"<Relationship Id=""rId{_sheetList.Count + 3}"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"" Target=""sharedStrings.bin""/>");
                }
                sw.Write($@"<Relationship Id=""rId{_sheetList.Count + 4}"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"" Target=""theme/theme1.xml""/>");
                foreach ((int cachePartNo, string relId) in _slicerCachePartNos.Zip(SlicerCacheRelIds()))
                {
                    sw.Write($@"<Relationship Id=""{relId}"" Type=""http://schemas.microsoft.com/office/2007/relationships/slicerCache"" Target=""slicerCaches/slicerCache{cachePartNo}.bin""/>");
                }
                foreach ((PivotRender render, string relId) in _pivotRenders.Zip(PivotCacheRelIds()))
                {
                    sw.Write($@"<Relationship Id=""{relId}"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition"" Target=""pivotCache/pivotCacheDefinition{render.CacheId}.bin""/>");
                }
                foreach ((int timelinePartNo, string relId) in _timelineCachePartNos.Zip(TimelineCacheRelIds()))
                {
                    sw.Write($@"<Relationship Id=""{relId}"" Type=""http://schemas.microsoft.com/office/2011/relationships/timelineCache"" Target=""timelineCaches/timelineCache{timelinePartNo}.xml""/>");
                }
                if (_sheetThreadedComments.Count > 0)
                {
                    sw.Write($@"<Relationship Id=""rId{_sheetList.Count + 5 + _slicerCacheNames.Count + _pivotRenders.Count + _timelineCacheNames.Count}"" Type=""{ThreadedCommentParts.PersonRelationshipType}"" Target=""persons/person.xml""/>");
                }
                sw.Write(@"</Relationships>");
            }

            newEntry = _excelArchiveFile.CreateEntry("xl/theme/theme1.xml");
            using (var str = newEntry.Open())
            {
                using var sw = new StreamWriter(str, Encoding.UTF8);
                sw.Write(ThemeXml.OfficeTheme);
            }

            newEntry = _excelArchiveFile.CreateEntry($"_rels/.rels");
            using (var str = newEntry.Open())
            {
                using var sw = new StreamWriter(str, Encoding.UTF8);
                sw.WriteLine(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>");
                sw.Write(@"<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">");
                if (HasDocumentProperties)
                {
                    sw.Write("<Relationship Id=\"rId2\" ");
                    sw.Write("Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" ");
                    sw.Write("Target=\"docProps/core.xml\"/>");
                    sw.Write("<Relationship Id=\"rId3\" ");
                    sw.Write("Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties\" ");
                    sw.Write("Target=\"docProps/app.xml\"/>");
                }
                if (HasCustomProperties)
                {
                    sw.Write("<Relationship Id=\"rId4\" ");
                    sw.Write("Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties\" ");
                    sw.Write("Target=\"docProps/custom.xml\"/>");
                }
                sw.Write(@"<Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""xl/workbook.bin""/>");
                sw.Write(@"</Relationships>");
            }

            if (HasDocumentProperties)
            {
                var e2 = _excelArchiveFile.CreateEntry("docProps/app.xml");
                using (var str = e2.Open())
                using (var sw = new StreamWriter(str, Encoding.UTF8))
                {
                    sw.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Properties ");
                    sw.Write("xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" ");
                    sw.Write("xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">");
                    sw.Write($"<Application>{EscapeXmlText(EffectiveApplicationName ?? string.Empty)}</Application>");
                    sw.Write(@"<DocSecurity>0</DocSecurity>");
                    sw.Write(@"<ScaleCrop>false</ScaleCrop>");
                    sw.Write(@"<HeadingPairs><vt:vector size=""2"" baseType=""variant""><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant>");
                    sw.Write($"<vt:variant><vt:i4>{_sheetList.Count}</vt:i4></vt:variant></vt:vector></HeadingPairs>");
                    sw.Write("<TitlesOfParts>");
                    sw.Write($"<vt:vector size=\"{_sheetList.Count}\" baseType=\"lpstr\">");
                    foreach (var (name, _, _, _, _, _, _) in _sheetList)
                    {
                        sw.Write($"<vt:lpstr>{name}</vt:lpstr>");
                    }
                    sw.Write($@"</vt:vector>");
                    sw.Write($@"</TitlesOfParts>");
                    if (DocumentProperties?.Manager is { } manager)
                        sw.Write($"<Manager>{EscapeXmlText(manager)}</Manager>");
                    sw.Write($"<Company>{EscapeXmlText(DocumentProperties?.Company ?? string.Empty)}</Company>");
                    sw.Write(@"<LinksUpToDate>false</LinksUpToDate>");
                    sw.Write(@"<SharedDoc>false</SharedDoc>");
                    sw.Write(@"<HyperlinksChanged>false</HyperlinksChanged>");
                    sw.Write(@"<AppVersion>16.0300</AppVersion>");
                    sw.Write(@"</Properties>");
                }

                newEntry = _excelArchiveFile.CreateEntry($"docProps/core.xml");
                using (var str = newEntry.Open())
                {
                    using var coreSw = new StreamWriter(str, Encoding.UTF8);
                    coreSw.WriteLine($@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>");
                    if (DocumentProperties is not null)
                    {
                        WriteCorePropertiesElement(coreSw);
                    }
                    else
                    {
                        // Legacy path: only the program name was set; keep the historical shape.
                        coreSw.Write($@"<cp:coreProperties xmlns:cp=""http://schemas.openxmlformats.org/package/2006/metadata/core-properties"" xmlns:dc=""http://purl.org/dc/elements/1.1/"" xmlns:dcterms=""http://purl.org/dc/terms/"" xmlns:dcmitype=""http://purl.org/dc/dcmitype/"" xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"">");
                        coreSw.Write($@"<dc:creator>{DocPropertyProgramName} - used by {Environment.UserName}</dc:creator>");
                        coreSw.Write($@"<cp:lastModifiedBy>{DocPropertyProgramName} - used by {Environment.UserName}</cp:lastModifiedBy>");
                        coreSw.Write($@"<dcterms:created xsi:type=""dcterms:W3CDTF"">2015-06-05T18:19:34Z</dcterms:created>");
                        coreSw.Write($@"<dcterms:modified xsi:type=""dcterms:W3CDTF"">2021-09-05T11:11:46Z</dcterms:modified>");
                        coreSw.Write($@"</cp:coreProperties>");
                    }
                }

                if (HasCustomProperties)
                {
                    newEntry = _excelArchiveFile.CreateEntry($"docProps/custom.xml");
                    using var str = newEntry.Open();
                    using var customSw = new StreamWriter(str, Encoding.UTF8);
                    WriteCustomPropertiesPart(customSw);
                }
            }

            foreach (var (_, _, _, _, nameInArchive, sheetId, _) in _sheetList)
            {
                newEntry = _excelArchiveFile.CreateEntry($"xl/worksheets/_rels/{nameInArchive}.rels");
                using var str = newEntry.Open();
                using var sw = new StreamWriter(str, Encoding.UTF8);
                sw.WriteLine(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>");
                sw.Write(@"<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">");
                sw.Write($@"<Relationship Id=""rId1"" Type=""http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex"" Target=""binaryIndex{sheetId}.bin""/>");
                if (_sheetTables.TryGetValue(sheetId, out var sheetTables))
                {
                    foreach (var (tableId, relId) in sheetTables)
                    {
                        sw.Write($@"<Relationship Id=""{relId}"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"" Target=""../tables/table{tableId}.bin""/>");
                    }
                }
                if (HasSheetDrawing(sheetId))
                {
                    int tableCount = _sheetTables.TryGetValue(sheetId, out var relTables) ? relTables.Count : 0;
                    sw.Write($@"<Relationship Id=""rId{2 + tableCount}"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"" Target=""../drawings/drawing{sheetId}.xml""/>");
                }
                bool hasComments = (_sheetComments.TryGetValue(sheetId, out List<SheetComment>? relComments) && relComments.Count > 0)
                    || (_sheetThreadedComments.TryGetValue(sheetId, out List<SheetThreadedComment>? relThreaded) && relThreaded.Count > 0);
                if (hasComments)
                {
                    int tableCount = _sheetTables.TryGetValue(sheetId, out var relTables) ? relTables.Count : 0;
                    bool hasDrawing = HasSheetDrawing(sheetId);
                    int index = 2 + tableCount + (hasDrawing ? 1 : 0);
                    sw.Write($@"<Relationship Id=""rId{index}"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"" Target=""../comments/comment{sheetId}.bin""/>");
                    sw.Write($@"<Relationship Id=""rId{index + 1}"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing"" Target=""../drawings/commentsDrawing{sheetId}.vml""/>");
                    if (_sheetThreadedComments.TryGetValue(sheetId, out List<SheetThreadedComment>? threadedForRel) && threadedForRel.Count > 0)
                    {
                        sw.Write($@"<Relationship Id=""rId{index + 2}"" Type=""{ThreadedCommentParts.ThreadedRelationshipType}"" Target=""../threadedComments/threadedComment{sheetId}.xml""/>");
                    }
                }
                if (_sheetSlicerRelIds.TryGetValue(sheetId, out var slicerRelPair))
                {
                    if (slicerRelPair.Slicer is { } slicerRelId
                        && _sheetSlicerPartNos.TryGetValue(sheetId, out int slicerPartNo))
                    {
                        sw.Write($@"<Relationship Id=""rId{slicerRelId}"" Type=""http://schemas.microsoft.com/office/2007/relationships/slicer"" Target=""../slicers/slicer{slicerPartNo}.bin""/>");
                    }
                    if (slicerRelPair.Timeline is { } timelineRelId
                        && _sheetTimelines.TryGetValue(sheetId, out var sheetTimelinesForRel) && sheetTimelinesForRel.Count > 0)
                    {
                        int lastTimelinePartNo = sheetTimelinesForRel[^1].PartNo;
                        sw.Write($@"<Relationship Id=""rId{timelineRelId}"" Type=""http://schemas.microsoft.com/office/2011/relationships/timeline"" Target=""../timelines/timeline{lastTimelinePartNo}.xml""/>");
                    }
                }
                if (_sheetHyperlinks.TryGetValue(sheetId, out var sheetLinkRels) && sheetLinkRels.Count > 0)
                {
                    var seenRids = new HashSet<string>(StringComparer.Ordinal);
                    foreach (var (_, _, link, rid) in sheetLinkRels)
                    {
                        if (rid is not null && seenRids.Add(rid))
                        {
                            sw.Write($@"<Relationship Id=""{rid}"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"" Target=""{XlsxWriter.EscapeXmlAttribute(link.Target)}"" TargetMode=""External""/>");
                        }
                    }
                }
                if (_sheetPivots.TryGetValue(sheetId, out var sheetPivots) && sheetPivots.Count > 0)
                {
                    int tableCount = _sheetTables.TryGetValue(sheetId, out var pivotTables) ? pivotTables.Count : 0;
                    int maxRelId = 1 + tableCount;
                    if (HasSheetDrawing(sheetId))
                        maxRelId = Math.Max(maxRelId, 2 + tableCount);
                    if (hasComments)
                    {
                        int commentsIndex = 2 + tableCount + (HasSheetDrawing(sheetId) ? 1 : 0);
                        maxRelId = Math.Max(maxRelId, commentsIndex + 1
                            + (_sheetThreadedComments.TryGetValue(sheetId, out var threadedForMax) && threadedForMax.Count > 0 ? 1 : 0));
                    }
                    if (_sheetSlicerRelIds.TryGetValue(sheetId, out var pivotSlicerRelPair))
                    {
                        if (pivotSlicerRelPair.Slicer is { } pivotSlicerRelId)
                            maxRelId = Math.Max(maxRelId, pivotSlicerRelId);
                        if (pivotSlicerRelPair.Timeline is { } pivotTimelineRelId)
                            maxRelId = Math.Max(maxRelId, pivotTimelineRelId);
                    }
                    if (_sheetHyperlinks.TryGetValue(sheetId, out var pivotLinkRels))
                    {
                        foreach (var (_, _, _, rid) in pivotLinkRels)
                        {
                            if (rid is not null && rid.StartsWith("rId", StringComparison.Ordinal)
                                && int.TryParse(rid[3..], out int ridNumber))
                            {
                                maxRelId = Math.Max(maxRelId, ridNumber);
                            }
                        }
                    }
                    foreach (PivotRender render in sheetPivots)
                    {
                        maxRelId++;
                        sw.Write($@"<Relationship Id=""rId{maxRelId}"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable"" Target=""../pivotTables/pivotTable{render.PivotId}.bin""/>");
                    }
                }
                sw.Write(@"</Relationships>");
            }

        }

        private static readonly byte[] _magicFilterExcel2016Fix0 = [0xE1, 0x02, 0x00, 0xE5, 0x02, 0x00, 0xEA, 0x02];
        private static readonly byte[] _magicFilterExcel2016Fix1 = [
            0x27,
            0x46,
            0x21,
            0x00,
            0x00,
            0x00,
            0x00,
            255,// -> (byte)sheetIndex,
            0x00,
            0x00,
            0x00,
            0x0F,
            0x00,
            0x00,
            0x00,
            0x5F,
            0x00,   // _0, // FilterDatabase (UTF16) - starts
            0x46,
            0x00,
            0x69,
            0x00,
            0x6C,
            0x00,
            0x74,
            0x00,
            0x65,
            0x00,
            0x72,
            0x00,
            0x44,
            0x00,
            0x61,
            0x00,
            0x74,
            0x00,
            0x61,
            0x00,
            0x62,
            0x00,
            0x61,
            0x00,
            0x73,
            0x00,
            0x65,
            0x00,// FilterDatabase (UTF16) - ends
            0x0F,
            0x00,
            0x00,
            0x00,
            0x3B,
            255,//->(byte)sheetNum,
            0x00
        ];
        private static readonly byte[] _magicFilterExcel2016Fix2 = [0x00, 0x00, 0x00, 0x00, 0xFF, 0xFF, 0xFF, 0xFF];
        
        private static byte[] BuildRecalculationWorkbookEnd()
        {
            byte[] end = (byte[])_workbookBinEnd.Clone();
            // BrtCalcProp is the leading record of the template (id 0x9D, length 26):
            // the 0x9D id takes two varint bytes and the length one, so its payload starts at 3.
            const int payload = 3;
            BinaryPrimitives.WriteUInt32LittleEndian(end.AsSpan(payload, 4), 0u);
            BinaryPrimitives.WriteUInt32LittleEndian(end.AsSpan(payload + 4, 4), 1u);
            ushort flags = BinaryPrimitives.ReadUInt16LittleEndian(end.AsSpan(payload + 24, 2));
            BinaryPrimitives.WriteUInt16LittleEndian(end.AsSpan(payload + 24, 2), (ushort)(flags | 0x0001 | 0x0010));
            return end;
        }

        private void RegisterFormulaContextBuiltinNames(XlsbFormulaContext context)
        {
            if (_autofilterIsOn && _filteredDict is { Count: > 0 } filters)
            {
                foreach (FilterData filter in filters)
                {
                    int sheetIndex = filter.SheetIndex;
                    if (sheetIndex < 0 || sheetIndex >= _sheetList.Count)
                        continue;
                    string title = _sheetList[sheetIndex].name;
                    string first = $"${UpdaterXmlUtils.ColumnToLetters(filter.StartColumn)}${filter.StartRow + 1}";
                    string last = $"${UpdaterXmlUtils.ColumnToLetters(filter.EndColumn)}${filter.EndRow + 1}";
                    string formula = $"{PrintSettingsWriter.QuoteSheetName(title)}!{first}:{last}";
                    context.AddBuiltinName("_FilterDatabase", title, 0x21, formula);
                }
            }
            foreach (int sheetIndex in _sheetPrintSettings.Keys.OrderBy(index => index))
            {
                if (sheetIndex < 0 || sheetIndex >= _sheetList.Count)
                    continue;
                string title = _sheetList[sheetIndex].name;
                PrintSettings settings = _sheetPrintSettings[sheetIndex];
                if (settings.PrintArea is not null)
                {
                    context.AddBuiltinName(
                        "Print_Area",
                        title,
                        0x20,
                        PrintSettingsWriter.PrintAreaName(title, settings.PrintArea));
                }
                if (settings.RepeatRows is not null || settings.RepeatColumns is not null)
                {
                    string? formula = PrintSettingsWriter.PrintTitlesName(title, settings);
                    if (formula is not null)
                        context.AddBuiltinName("Print_Titles", title, 0x20, formula);
                }
            }
        }

        private void WriteDefinedNames(BinaryWriter sw)
        {
            if (_slicerCacheNames.Count > 0 || _timelineCacheNames.Count > 0)
                _ = GetFormulaContext();
            if (_formulaContext is not null)
            {
                RegisterFormulaContextBuiltinNames(_formulaContext);
                foreach (string cacheName in _slicerCacheNames)
                    _formulaContext.AddSlicerName(cacheName);
                foreach (string cacheName in _timelineCacheNames)
                    _formulaContext.AddSlicerName(cacheName);
                List<byte[]> payloads = _formulaContext.BuildNamePayloads();
                byte[] contextExternals = _formulaContext.BuildExternalsRecords();
                if (contextExternals.Length > 0)
                    sw.Write(contextExternals);
                foreach (byte[] payload in payloads)
                {
                    using var record = new MemoryStream();
                    TableRules.WriteBrtRecord(record, 0x27, payload);
                    sw.Write(record.ToArray());
                }
                return;
            }

            var names = new List<(uint Flags, int ScopeSheet, string Name, byte[] Tokens)>();
            var xtiSheets = new List<int>();

            int GetXti(int sheetIndex)
            {
                int existing = xtiSheets.IndexOf(sheetIndex);
                if (existing >= 0)
                {
                    return existing;
                }
                xtiSheets.Add(sheetIndex);
                return xtiSheets.Count - 1;
            }

            if (_autofilterIsOn && _filteredDict is { Count: > 0 } filters)
            {
                foreach (FilterData filter in filters)
                {
                    int sheetIndex = filter.SheetIndex;
                    int xti = GetXti(sheetIndex);
                    byte[] tokens = PrintSettingsWriter.BuildArea3dTokens(
                        xti, filter.StartRow, filter.EndRow, filter.StartColumn, filter.EndColumn);
                    names.Add((0x21, sheetIndex, "_FilterDatabase", tokens));
                }
            }

            foreach (int sheetIndex in _sheetPrintSettings.Keys.OrderBy(index => index))
            {
                if (sheetIndex < 0 || sheetIndex >= _sheetList.Count)
                {
                    continue;
                }
                PrintSettings settings = _sheetPrintSettings[sheetIndex];
                if (settings.PrintArea is not null)
                {
                    int xti = GetXti(sheetIndex);
                    names.Add((0x20, sheetIndex, "Print_Area", PrintSettingsWriter.BuildPrintAreaTokens(settings.PrintArea, xti)));
                }
                if (settings.RepeatRows is not null || settings.RepeatColumns is not null)
                {
                    int xti = GetXti(sheetIndex);
                    names.Add((0x20, sheetIndex, "Print_Titles", PrintSettingsWriter.BuildPrintTitlesTokens(settings, xti)));
                }
            }

            if (names.Count == 0)
            {
                return;
            }

            byte[] externals = PrintSettingsWriter.BuildXlsbExternalsBlock(xtiSheets);
            sw.Write(externals);
            foreach (var entry in names)
            {
                sw.Write(PrintSettingsWriter.BuildXlsbNameRecord(entry.Flags, entry.ScopeSheet, entry.Name, entry.Tokens));
            }
        }

        private readonly static byte[] _startSst = [159, 1, 8];// SharedStringStart = 159
        private readonly static byte[] _endSst = [160, 1, 0]; // SharedStringEnd = 160

        private void SaveSst()
        {
            // Keep writing an empty SST when shared strings are enabled: workbook.bin and
            // [Content_Types].xml still reference the part, and readers expect it to exist.
            // Rich text also needs the part even when plain strings are written inline.
            if (!_useSharedStrings && !_sharedStrings.HasRich)
                return;

            var newSST = _excelArchiveFile.CreateEntry($"xl/sharedStrings.bin");
            int bufferLen = 1 << 17;// 2*256 * 256;
            var _buffX = ArrayPool<byte>.Shared.Rent(bufferLen);
            try
            {
                using var sstStream = newSST.Open();
                using var binaryWriter = new BinaryWriter(sstStream);
                // BrtBeginSst: total string references, then unique items.
                binaryWriter.Write(_startSst);
                binaryWriter.Write(_sharedStrings.TotalReferences);
                binaryWriter.Write(_sharedStrings.Count);

                int localPosition = 0;
                foreach (SharedStringEntry entry in _sharedStrings.Entries)
                {
                    if (entry.RichBinPayload is not null)
                    {
                        if (localPosition > 0)
                        {
                            binaryWriter.Write(_buffX, 0, localPosition);
                            localPosition = 0;
                        }
                        WriteBrtRecord(sstStream, 0x0013, entry.RichBinPayload);
                        continue;
                    }

                    string txt = entry.Text;
                    int txtLen = txt.Length;
                    if (txtLen > 32767)
                    {
                        txtLen = 32767;
                    }

                    int recLen = 5 + 2 * txtLen;
                    //localPosition = 0;
                    if (localPosition + recLen + 10 > bufferLen)
                    {
                        binaryWriter.Write(_buffX, 0, localPosition);
                        localPosition = 0;
                    }

                    _buffX[localPosition++] = 19;

                    if (recLen >= 128)
                    {
                        _buffX[localPosition++] = (byte)(128 + (recLen % 128));
                        int tmp = recLen >> 7;
                        if (tmp >= 256)
                        {
                            _buffX[localPosition++] = (byte)(128 + tmp % 128);
                        }
                        else
                        {
                            _buffX[localPosition++] = (byte)tmp;
                        }
                        _buffX[localPosition++] = (byte)(recLen >> 14);
                        if (_buffX[localPosition - 1] > 0)
                        {
                            _buffX[localPosition++] = (byte)0;
                        }
                    }
                    else
                    {
                        _buffX[localPosition++] = (byte)(recLen);
                        _buffX[localPosition++] = (byte)(recLen >> 8);
                    }


                    Int32ToSpecificBuffer(_buffX, (int)txtLen, localPosition);
                    localPosition += 4;
                    // Bulk UTF-16 encoding instead of a per-char loop (the xlspy C path does the same).
                    localPosition += Encoding.Unicode.GetBytes(
                        txt.AsSpan(0, txtLen), _buffX.AsSpan(localPosition));
                    //binaryWriter.Write(_buffX, 0, localPosition);
                }
                binaryWriter.Write(_buffX, 0, localPosition);
                binaryWriter.Write(_endSst);
            }
            finally
            {
                ArrayPool<byte>.Shared.Return(_buffX);
            }
        }

        private static void RkNumberGeneralWrite(Span<byte> buff, double d/*, int offset, bool div100 = false*/)
        {
            // dla rk number
            // bytes[214] |=  0b00000001; = /100 flag
            // bytes[214] |=  0b00000010; = integer flag

            //if (div100)
            //{
            //    Int64 revD3 = BitConverter.DoubleToInt64Bits(100 * d);
            //    Int64 revD2 = revD3 >> 32;
            //    UInt32 revD1 = (uint)revD2;
            //    _buffer[offset + 0] = (byte)((revD1 % 256) | 0b00000001);
            //    revD1 >>= 8;
            //    _buffer[offset + 1] = (byte)(revD1 % 256);
            //    revD1 >>= 8;
            //    _buffer[offset + 2] = (byte)(revD1 % 256);
            //    revD1 >>= 8;
            //    _buffer[offset + 3] = (byte)(revD1 % 256);
            //}
            //else
            //{
            Int64 revD3 = BitConverter.DoubleToInt64Bits(d);
            Int64 revD2 = revD3 >> 32;
            UInt32 revD1 = (uint)revD2;

            buff[0] = (byte)((revD1 % 256) & 0b11111100);
            revD1 >>= 8;
            buff[1] = (byte)(revD1 % 256);
            revD1 >>= 8;
            buff[2] = (byte)(revD1 % 256);
            revD1 >>= 8;
            buff[3] = (byte)(revD1 % 256);
            //}
        }

        private static void Int32ToSpecificBuffer(Span<byte> _buff, Int32 intNumber, int offset)
        {
            BitConverter.TryWriteBytes(_buff[offset..], intNumber);
        }
    }
}
