import pytest
from PIL import Image
from pdf_export import generate_pdf
from data_loader import MONTHS


@pytest.fixture
def dummy_logo(tmp_path):
    img = Image.new('RGB', (200, 80), color=(255, 255, 255))
    path = str(tmp_path / 'logo.png')
    img.save(path)
    return path


def test_generate_pdf_returns_bytes(sample_kpis, sample_monthly,
                                    sample_monthly_juratoys, sample_monthly_maped,
                                    dummy_logo):
    result = generate_pdf(
        kpis=sample_kpis,
        monthly_totals=sample_monthly,
        monthly_juratoys=sample_monthly_juratoys,
        monthly_maped=sample_monthly_maped,
        logo_path=dummy_logo,
    )
    assert isinstance(result, bytes)
    assert len(result) > 1000


def test_generate_pdf_is_valid_pdf(sample_kpis, sample_monthly,
                                   sample_monthly_juratoys, sample_monthly_maped,
                                   dummy_logo):
    result = generate_pdf(
        kpis=sample_kpis,
        monthly_totals=sample_monthly,
        monthly_juratoys=sample_monthly_juratoys,
        monthly_maped=sample_monthly_maped,
        logo_path=dummy_logo,
    )
    assert result[:4] == b'%PDF'
