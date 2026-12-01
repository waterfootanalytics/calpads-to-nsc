import logging

from . import core

__version__ = "1.1.0"
NON_AFFILIATION = (
    "Independent community project. The National Student Clearinghouse and the California Department "
    "of Education have no affiliation with this project and do not endorse or support it."
)

__all__ = ["NON_AFFILIATION", "__version__", "core"]

logging.getLogger(__name__).addHandler(logging.NullHandler())
