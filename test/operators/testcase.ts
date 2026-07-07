import FormulaError from '../../formulas/error';

interface TestCase {
    [key: string]: any;
}

const testCases: TestCase = {
    unaryOp: {
        '+1': 1,
        '-1': -1,
        '--1': 1,
        '---1': -1,
        '+"A"': 'A',
        '+++"A"': 'A',
        '+++{"A"}': 'A',
        '++-+"A"': FormulaError.VALUE,
        '-"A"': FormulaError.VALUE,
        '+++{1,2,3}': 1,
        '+A6': 'string',
        '-A13': 0,
        '++{#VALUE!; 2; 3}': FormulaError.VALUE,
    },

    reference: {
        'A1': 1,
        'A1+2': 3,
    },

    compareOp: {
        '1>2': false,
        '1<2': true,
        '1=1': true,
        '1=2': false,
        '1<>1': false,
        '1<>2': true,
        '1>=2': false,
        '1<=2': true,
        '"a" & "b"': 'ab',
        '1&2': '12',
        '1<>"1"': true,
        '1<TRUE': true,
        '1>TRUE': false,
        '1<=TRUE': true,
        '1>=TRUE': false,
        '"2">3': true,
        '#N/A>1': FormulaError.NA,
        'A13>0': false,
        '0>A13': false,
        '{1;2;3} > 5': false,
    },
    concatOp: {
        '1&TRUE': '1TRUE',
        '1&FALSE': '1FALSE',
        'TRUE&1': 'TRUE1',
        'FALSE&1': 'FALSE1',
        '{1,2,3}&{TRUE;FALSE}': '1TRUE',
        '1&#REF!': FormulaError.REF,
        'A13&"HELLO"': 'HELLO',
        '"HELLO"&A13': 'HELLO'
    },
    mathOp: {
        '1+A13': 1,
        'A13+1': 1
    },
    'Operator Precedence': {
        '1+2*2': 5,
        '1+4/2+1': 4,
        '1+4/2+2*3': 9,
        '(1+4/2+2*3)/3^2': 1,
        '2^3^2': 512,
        '2^3^2^1': 512,
        '2*3^2^2': 162,
        '2^3*2': 16,
        '(2^3)^2': 64,
        '-2^2': 4,
        '-(2^2)': -4,
        '8/4/2': 1,
        '10-3-2': 5,
        '"a"&"b"&"c"': 'abc',
        '"x"&1+2': 'x3',
        '1+2&"x"': '3x',
        '1+2=3': true,
        '"a"&"b"="ab"': true,
        // Chained comparisons are reduced left-to-right, not treated as mathematical ranges.
        '1<2<3': false,
        '3>2>1': true,
        '200%^2': 4,
        '200%%^2': 0.0004,
        '1+50%': 1.5,
        '50%*200': 100,
        '100%%': 0.01,
        '100% %': 0.01,
        '5%%%': 0.000005,
        '1%%%%': 0.00000001,
        '(200+300)%%': 0.05,
        '1-234/78+9/-78+45%': -1.6653846153846200
    },
    'Intersection Test': {
        'SUM(A1:C3 B2:D4)': 271004,
        'SUM(A1:C3 C3:D4)': 4,
        'SUM(A1:A1 A1:A1)': 1
    },
    Errors: {
        '#REF!': FormulaError.REF,
        '{#REF!}': FormulaError.REF
    },
    'Defined Name': {
        'hello + 1': 7001,
        '_xlnm.print_titles': 'Vegetables',
    },
};

export default testCases;