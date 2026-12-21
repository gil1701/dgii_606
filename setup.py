from setuptools import find_packages, setup


setup(
    name="dgii_606",
    version="0.1.0",
    description="Captura y exportación del formato DGII 606 para ERPNext",
    packages=find_packages(),
    include_package_data=True,
    install_requires=["openpyxl>=3.1,<4"],
)