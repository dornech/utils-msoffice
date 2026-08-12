# prepare undetected-chromedriver for calling via VBA


"""
Download chromedriver and apply undetected-chromedriver patch to be called from other languages like VBA
return location via INI-file

Unfortunately the original undetected-chromedriver package is not maintained anymore and causes
problems with deprecated functionalities for distribution management / Setuptools used. There are
different forks available but mainly poorly maintained and/or changes to the API.

To be most flexible 'prepare_undetectedchrome' differentiates forks depending on the API
provided. Switching between forks offering the original uc API or forks having a modified
API is supported by just changing the import; access to the different API is hone via
getattr/setattr to avoid any syntax issue.
In future this might be further improved to provide switching via parameter.
"""


# ruff and mypy per file settings
#
# empty lines
# ruff: noqa: E302, E303
# naming conventions
# ruff: noqa: N802, N806, N812
# others
# ruff: noqa: B009, B010, I001, PLW1514, RUF100, RUF105, TRY002

# fmt: off



import os
import tempfile
import configparser

from tap import Tap as TypedArgParse

# from undetected_chromedriver.patcher import Patcher
from undetected.patcher import Patcher

import utils_mystuff as Utils



# TAP for parameters
class ParamsClass(TypedArgParse):
    params_inifile: str | None = None
    majorversion: str | None = None



# caller routines

# test routine for PythonIDE debugging - parameters are normally set via CLI
# hint: quotation marks surrounding parameter values are swallowed by CLI param transfer mechanism
def executeStandaloneTest() -> None:
    """
    execute standalone test
    """

    paramsparser = ParamsClass()
    params = paramsparser.parse_args()
    executeMain(params)


# VBA caller with direct CLI parameters (basically an CLI caller)
def executeVBAcallee() -> None:
    """
    callee from VBA (or other language via CLI)
    """

    Utils.log_cli_args()
    paramsparser = ParamsClass(explicit_bool=True)
    params = paramsparser.parse_args()
    Utils.log_cli_params(params)

    executeMain(params)



#  main program logic

# main caller
def executeMain(params: ParamsClass) -> None:
    """
        main routine to download/initialize CloakBrowser and return information via INI-file to caller

        Args:
            params (): parameter dataclass filled via CLI
        """

    # determine ini file for parameters calling cloakbrowser externally
    if params.params_inifile is None:
        params.params_inifile = os.path.join(tempfile.gettempdir(), "undetectedchrome.ini")
    if params.majorversion is None or params.majorversion == "":
        params.majorversion = "0"

    patcher = Patcher()
    if hasattr(patcher, "auto"):
        # "undetected-chromedriver" or direct derivative without API change
        uc_API = True
        getattr(patcher, "auto")(version_main=int(params.majorversion))
    elif hasattr(patcher, "download_and_patch"):
        # version "undetected"
        uc_API = False
        if params.majorversion != "0":
            setattr(patcher, "version_main", int(params.majorversion))
        setattr(patcher, "for_patch", True)
        getattr(patcher, "cleanup_unused_files")()
        getattr(patcher, "download_and_patch")()
    else:
        msg = "undetected-chromedriver fork with unsupported API"
        raise Exception(msg)

    # determine content of ini file
    config = configparser.ConfigParser()
    config.add_section("undetectedchrome")
    if uc_API:
        config["undetectedchrome"]["binary_path"] = getattr(patcher, "executable_path")
    else:
        config["undetectedchrome"]["binary_path"] = str(getattr(patcher, "driver_executable_path"))

    # write back ini file
    with open(params.params_inifile, 'w') as configfile:
        config.write(configfile)



# standalone call / test

if __name__ == '__main__':

    executeStandaloneTest()

    # completion message
    Utils.exitFinished("prepare_undetectedchrome")
