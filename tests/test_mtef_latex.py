from base64 import b64encode
import os
from pathlib import Path
import sys
import unittest


SRC = Path(os.environ.get('MATHTYPE_SRC', Path(__file__).resolve().parents[1] / 'src'))
sys.path.insert(0, str(SRC))

from convert import Match, Renderer
from mtef_latex import decode_batch, equation_to_latex, read_native
from mtef_writer import compound_object


class MathTypeToLatexTests(unittest.TestCase):
    def test_round_trip_preserves_accents_and_matrix_cells(self):
        cases = [
            r'\hat{\theta}_{k}',
            r'\mathbf{X}\in\mathbb{R}^{n\times d}',
            r'A=\left[\begin{matrix}1 & -2 \\ 0 & 3\end{matrix}\right]',
        ]
        with Renderer() as renderer:
            native = [renderer.convert(Match(0, len(latex), latex, False), 11)[0] for latex in cases]
        formulas = [equation_to_latex(item) for item in native]
        self.assertEqual([item['latex'] for item in formulas], cases)
        self.assertFalse(any(item['display'] for item in formulas))

    def test_calligraphic_capitals_round_trip(self):
        cases = [
            (r'\mathcal N_i', False, r'\mathcal{N}_{i}'),
            (r'\delta_i=s_i-\sum_{j\in\mathcal N_i}(Q^d_{ij}/c_p+F^a_{ij})/(\rho V_i)', True,
             r'\delta_{i}=s_{i}-\sum\limits_{j\in\mathcal{N}_{i}}(Q_{ij}^{d}/c_{p}+F_{ij}^{a})/(\rho V_{i})'),
            (r'N+\mathcal{B}+𝒩+\mathcal{Z}', False, r'N+\mathcal{B}+\mathcal{N}+\mathcal{Z}'),
        ]
        with Renderer() as renderer:
            for latex, display, expected in cases:
                with self.subTest(latex=latex):
                    ole, *_ = renderer.convert(Match(0, len(latex), latex, display), 11)
                    native = read_native(ole)
                    self.assertIn(b'\x11\x06Euclid Math One\x00', native)
                    self.assertIn(bytes.fromhex('02 04 7f 0d f1 4e'), native)
                    self.assertEqual(equation_to_latex(ole), {'latex': expected, 'display': display})

    def test_display_math_survives_the_wps_compound_header(self):
        mathml = '<math><mfrac><mrow><mi>a</mi><mo>+</mo><mi>b</mi></mrow><mi>c</mi></mfrac></math>'
        wps_ole = bytearray(compound_object(mathml, display=True))
        wps_ole[8:24] = bytes.fromhex('03ce020000000000c000000000000046')
        self.assertEqual(equation_to_latex(bytes(wps_ole)), {
            'latex': r'\frac{a+b}{c}', 'display': True,
        })

    def test_invalid_object_does_not_block_the_rest_of_the_batch(self):
        good = b64encode(compound_object('<math><mi>x</mi></math>', display=False)).decode('ascii')
        bad = b64encode(b'not an OLE object').decode('ascii')
        results = decode_batch([bad, good])
        self.assertIn('error', results[0])
        self.assertEqual(results[1], {'latex': 'x', 'display': False})


if __name__ == '__main__':
    unittest.main()
