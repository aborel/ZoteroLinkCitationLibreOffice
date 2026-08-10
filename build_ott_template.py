#!/usr/bin/env python3
"""
Builds ZoteroCiteLinker.ott (a macro-enabled LibreOffice Writer template) from
ZoteroCiteLinker.bas: embeds the Basic module in the template and adds a
custom toolbar with one button per public ZCL_ macro (the rough equivalent of
the original Word macro's Ribbon tab).

Prerequisites:
  - LibreOffice installed, with python3-uno available to this interpreter
    (Debian/Ubuntu: `sudo apt install libreoffice-script-provider-python python3-uno`).
  - A headless LibreOffice instance listening on a UNO socket:

        soffice --headless --invisible --nologo --nofirststartwizard --norestore \\
          --accept="socket,host=localhost,port=2002;urp;"

Usage:
    python3 build_ott_template.py
    python3 build_ott_template.py --source ZoteroCiteLinker.bas --output ZoteroCiteLinker.ott
    python3 build_ott_template.py --port 2003

Re-running this script regenerates the .ott from scratch each time (it
removes any pre-existing library/toolbar of the same name first), so it's
safe to use after editing ZoteroCiteLinker.bas - just re-run it to get an
updated template.
"""
import argparse
import base64
import os
import sys
import tempfile

import uno
from com.sun.star.beans import PropertyValue

# Public ZCL_ macros to expose as toolbar buttons, in display order.
# (sub_name, button_label, icon_key) - keep this in sync with the Sub names
# in ZoteroCiteLinker.bas if you add/rename/remove a public macro. icon_key
# must match a key in ICONS_24/ICONS_16 below (or "" for a plain text
# button, no icon).
TOOLBAR_BUTTONS = [
    ("ZCL_LinkCitationAll", "Link All Citations", "link_all"),
    ("ZCL_UnlinkCitations", "Unlink Citations", "unlink"),
    ("ZCL_LinkBibliographyURLs", "Activate Bibliography URLs", "bibliography_urls"),
    ("ZCL_LinkEmails", "Activate Emails", "activate_emails"),
    ("ZCL_UnlinkURLsMail", "Unlink URLs & Emails", "unlink_urls_mail"),
    ("ZCL_ChangeColor", "Change Citation Color", "change_color"),
    ("ZCL_SetCitationStyle", "Set Citation Style", "set_style"),
    ("ZCL_Information", "Supported Styles Info", "info"),
]

LIBRARY_NAME = "ZoteroCiteLinker"
MODULE_NAME = "ZoteroCiteLinker"
TOOLBAR_RESOURCE_URL = "private:resource/toolbar/zoterociteLinkerToolbar"
TOOLBAR_DISPLAY_NAME = "Zotero Citation Linker"

# Sub bound to the document's "OnNew" event so the toolbar actually appears
# without the user having to dig through View > Toolbars first - see
# add_open_event_binding() below for why OnNew specifically, and why this
# step is needed at all.
AUTO_SHOW_SUB_NAME = "ZCL_ShowToolbarOnOpen"

# com.sun.star.ui.ItemType.DEFAULT - a plain button (not a separator/menu/etc).
ITEM_TYPE_DEFAULT = 0

# com.sun.star.ui.ItemStyle.ICON - show the button's icon only, not its
# text label, regardless of the user's global toolbar display preference.
# Without this, a button falls back to a text label whenever the toolbar's
# own icon/text setting isn't already "icons only" - which is what a user
# saw as literal text strings on every button instead of icons.
ITEM_STYLE_ICON = 1

# com.sun.star.ui.ImageType size flags (combinable with COLOR_* flags, unused
# here). SIZE_DEFAULT is the small (16px) toolbar icon set; SIZE_BIG is the
# large (24px) set. Both are registered so the buttons look right regardless
# of the user's Tools > Options > View > Icon size setting.
IMAGE_TYPE_SIZE_DEFAULT = 0
IMAGE_TYPE_SIZE_BIG = 1


# Base64-encoded PNG icon data for each toolbar button, generated once via
# gen_icons.py (not part of this delivered package - Pillow was only needed to
# create these once; running this build script itself never needs Pillow).
# Keys match TOOLBAR_BUTTONS' sub_name -> icon mapping below.
ICONS_24 = {
    "link_all": (
        "iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAYAAADgdz34AAADaElEQVR4nO1UTWhcVRT+vnvvvJkkE01SFf9AFCmYn4okUk2jM0nB"
        "n50IbxbSQqngPuDCH8zLi1BcCP5QF0JduOwLVRB3JZ0JCBK0LSlxAimIBaWQYMw0M5mXmXfvcZEYRzKV6kYX/Zbncs53zznfd4Db"
        "+K/Bv33zI5Xrv5sAcM/AmswWfAcQN4nLrdMGov7xV6NItwubtsVDOgAcPPXNU7A2R2WMU1zMxN7cxXBka/DUwtOwjRyVMk7cojSv"
        "F8uFQrUldw9sV/yxmfNPaNN1msSo7rwTVBq2UYetbawA+E2lOw/rjm4AhIursLbxI5vxm0tTRyP4kcZswe4jCAJRYUg3MDP3OE36"
        "gs5k+5LqhhWRBQBVQoaVlzkAEK5ZjwF8J0BMwWGd7blDkgS2Xj1Rnp74vLWTvVmHmMbwa5+mRHBGZ7r7klrlCo15phyMHykH488L"
        "8RNE4JJtB+3VleUr5amJ55xKH0q2bpwjCWr9yaF35x9GCAmCQO0R+FGkEYYuvu/RJ7XXMWLjauxETiy9NfYtIOwPimM63TXsku1N"
        "iF01nd29VuEYAlHL7xy5dmN99bjd3rqayvZ1WSc+QCkh/yfB6g87koPSedPVA9eILy5P5S8/FBQzAIWKz5quHghQEugzynhCMoeQ"
        "7sHJqOPnDwp1WHuOJiWAGweAeeRdGxWJByoBWWsXJ7kJyq+gIiAeAOj1mmBnHNWdndJrzVTAjlkAQOgu2fomlTYj/a9/fe+1cDzO"
        "BUUDuisurhEiebFyUpImBG4pFxTNXekhizB0oviiOAshLwFADiW118Gs7ztACFu6kNQ3f0llex9wgtPD733/6vwbIxUAXwzMFFeU"
        "SR90tnl/Uq9skemP58OxBAAGZkpvq5Q3mtQ2oKycbf30nkz9KNKzhYIdCud8ZLIRqWDj2orAfUVhBZDjNKmDEIGIWxfnPgO5CZEX"
        "tJcZVZksmpW1D8vTRydbvfAXo/3hhcGZuZNMdb6vMtle6t01uQSNypolsGW6D3TT7I5aHJLahrik+VF5Kj+56wEBIPsIdlvRmC3Y"
        "oeD8I9KRfUmazQkSKVAv0m6fJfW6M97LkjTHSaRIdTlJGl8uBxMLECF4K0fPb3+4/k3Ozc91EKgc8mq+vCbo9yWHktrR9jT2xctr"
        "0np/buP/hd8BwNqtXp4wWNYAAAAASUVORK5CYII="
    ),
    "unlink": (
        "iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAYAAADgdz34AAAD1ElEQVR4nLWVX2hbVRzHv79zzk2TNtO2sijWBx2MYdo6ZwtureOm"
        "mdourSDMm2f/QPF1iOhQuIShohRR0AdB/POaSxmWNRVHmgYKY7Ks69am04eCICiN061NtzT3nnN8SNJ1drHtpj+4L+ece773e87n"
        "e3/A/1x0p7GkBbZ7ySQAKIRC2nIcRYC+ZzVtg9WbS1rgd7PnugNtg1ECCgBND3UclIApQEJBzf62ojPxbL64Yc3OBGovnhl4/ECT"
        "4J+BqKfZx0EAip5CWcrFkqITR1JzyaQFHncgty2QtCwedxyZHmzf30A0GTR467U1Tyqtz4GwCuDpZp+4z1MaRSlfjo7nv92JEzYf"
        "dvQXw10Gaf3lLoO3Xi97lwSjw9GJfG80lX+epNy/XPZGiQgc9Hn2hSceQwLatu2697XpiDIDnQf9Bs4qrUsukz2RsYUZbVl8ammJ"
        "+rJZL2k9Enhw9f7ZVr+x9+pN963IxPxHGdMUhVBWb4u2TKzj7YVjT6p0LDwNABkTojZ3frjLAIDJo+0fXHnpgMrE2lO2DVaPuH/S"
        "Jqo2fIwIBKwCQCR06ytyOcAGGAjFyqBuTCSgEgCbHuo4tIk253baBABorS+suJIEse7TsfBD5OR/T4bDvj2BgO4ayknKQWWgj5IG"
        "ETCZ7u/c1+TD1wo41LpOG6Ftl1xMxzpOUOIWbaQBmrLCTbpIP7U0iIdXXHe0sTHwWreTu15zMRVrf8cv2ElX6nJZ6WFBeL+1QbRd"
        "rUPbsidfeTaV/yZpgW/ANGwFOU8yEFal/FkpPUbAsgYGAoL1NAqOQskdYURP7faL6J9r3iVO9Pozp+fOAkCmf9+jxPlIkyGO3XDl"
        "DWWI9sh3s79Ug2YzSiRUeqDj1UaDRoIGaxFUCbnSwLIrUfLke5rxUwGGHxX0mkuytx5tD/iNvYWS+2Zfan6EAQAlEippgR/5fu6r"
        "okJ30ZNvFErueKHk/fBXWX5Ylqq3byL/LpTqb/YJVpLqQmRsYSZjQpDjyL5s1js/3GXEnV9vSo1Rg5FWGpH1SwaAuAOZtMCfcy4v"
        "Avi4+mzAz+JUzPuIoLeiDQAxIuM2gZqIbYNFpkxWCGW1FYaemjJZIVRgcccppwfD26JNag1AXaxGYOvS1XUV2nClpcFoq0ebj7OT"
        "gCapqPvw+OXctgRqR1ShrdMKctyRNr/gPUHB8EfJ/SQ6kT+etMC3LQBsTdu1sqddpT6NpPLHa2nekUDFSSWhZwY79wS5ftGVOgqQ"
        "wYhmyso7FU0tnNMA3VOL/bf2ebetdVPZNljGNIWu/lkzpin+s813Un8DL+kUQj1qlKEAAAAASUVORK5CYII="
    ),
    "bibliography_urls": (
        "iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAYAAADgdz34AAAEv0lEQVR4nNWVSYyVRRDH/1Xd3/eWYRmWgUQUDEsIgwICsigwoAPE"
        "SNREPw4algQDMZ6MBzRqHg9jYjTRgxyMBsMWEuZ5QQIiBpgXFdlURJYAGgTZibPwePNt3V0eWDLAkBA92afudPX/19VVXQX83wf9"
        "S1v5T4AgCNSN+aVLl6hcLtvOop33AaBUKrm7Qe/Zg4ZnF9QCtejnn6uUSiV7r+fuAIwbt9jj3tFkrVlbcVocnmSmqRAZDhCBcAYi"
        "ewHZIk7alPJJqejn7zevb72ud4sn+jaYeH1auzvkthLrnHIWOpsBiJAmISAC7Wd7MfHDaRovEhaw1ohTrxHA9iAI+HbvuPOiUChw"
        "+mCvCgEHxFnHSiGOqgeTsPqBWNtBxJLGHSvj8OpmomuXtWly0YP8CQD19fV3xOEmIAgCLhaLTp8K31CeP1nEwZj0zb3b1o7es23N"
        "UgGqrDSRyPt7tq2dY4x9DoKLSnv9jciKQqHAt4t3ikGBgaKb2DhvBGl1gLVmm8bLs4o/t6xGpkn6hBC9xqyy4twaIt4oSg4htsPI"
        "0xu09rrFUbhw37drVwdBoDo/kwaAhgZwuQxHTC8rz/fTOKwACGKH5Vpp+LkM0rgDYg28bH4BgAXOGlh2x5y1HY5VDRFeLRQKa28P"
        "MgGAiND06ctUmDm5V2k1hoiJlUaahJE4uUDAHyBMI1KeiNstInlmHqS035OIkCYxQKgig4f2jFl1uqF5GZenL3NYBqEb2TPl6Rd7"
        "JUb/rpTuLc5uBONTgjrqVyt/x/1g5UruL6X9PqmJH8tHg/e57Pm6hMIhEHoeoFeU0hmpnH/8x++27OoyTU2aEkgTEcE5HFa++mHX"
        "V19UAIAImDBrvgAACyflctEAON/Q0HA5yg8cQEKLLbNUpyz5pH7m0nYSK6Q9iDPv3vhoNGlSkHU9sr8qpYcRKxiTGCb6SZw7JcBx"
        "gF5XWuWcNZ9BIMRquIiM1X6mhw0rcNpDNGURRGdArAAimI72iK6laJMqlebaibPnr9JeZn6ahCGBdSZX44MZEIc46gCcg5fNQ2kP"
        "IkBcaXGwJnQ9++eT+0dZUzdEqVx3slHlKoRi0rrP9Scq4VqwsVrELdDah7P2HZOGx0T4UWfTSSCaRsw6SaJfVFj5WtL4hB00tpup"
        "va+Y9h2c55pemsL2xJlovWh6DwYrWGcbb9aiG/k7Yea8Ddma7nPjsHpWCC/s3bp6NwBMnD3/svYyfe2VtlGnP2w6V9u8/204s5Az"
        "+VrpaE8Zso7IfXTwrRmHAGBkccce3aNuQudiR4VCgbbvP9EztV4Ts2qECJw1K4WwiYjXkU1rooGPbEqGTp2lMvmsVFtFtZ4+6QQv"
        "/fbxvN0A0FDYqctodiPUjNF+plvtLQBAMG7OkpxOorL2s+OdM9Dah7UprEkdnAHV9OZwzDPgljPInjsEtF1oUVdapqqnlh4HmlEu"
        "Fk2Xteg6QxC1egK0WRPvdNbsSKLqbmvSq6w0Kz/HCNtTf/+XRzKHv9npWs/uQCZ/1NQN6FYuzjDTAXdTqiAcNDWpe2o442ctfIA1"
        "D9UALOjCwC0rj5eAe2o6XQM6V8ZiUdBVO7xuUwBQvJvNXQF3qnEQHCEAKNXXy12hXYx/AAcLUVVgNSPsAAAAAElFTkSuQmCC"
    ),
    "activate_emails": (
        "iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAYAAADgdz34AAADF0lEQVR4nO1VTWhcVRT+zrn3vmaS2ARhFi4q7oQiLgwaLWJi/UkR"
        "oUh5K9sERdNtS1wbx4XLoqibCv6kCsIDFyLaxgrpQtvGRrvpTtwIIqIbM5l58+4957iYzJh0om0EBcFv8y7nHb7vfPeecy/wP24A"
        "GgwZ7Ri+KViP0v5+SbvE9aXSgUefvW1jRFq3pEjOh5uqRFKk9Waw4VtrWRW1ufbJ6dYmtxEA5HnuiqLQyZljJ9mFl1VSaWaOCDBA"
        "CbSjkMGIADYDiEicD0EknR1qY256+o6q0Wgo9ZSmDs+Nt9v2g3N+VDWBiGBmcD6AiGG2XYM2vacYQYT+fxcySLv98OUvPljJ89z5"
        "rTZBvlIVY+cIIJjKN1p1XhKmXxwwYuAEAEpwXiyqmZqjE0TuKWZiSVFNBUpwPd6+gPPBkAzMDBV51WB5lg3fk1CdcBqPX1p+/+JW"
        "BxMTEyGr3/U6OX9ERSAipwAcI3J1Yqe9PN5mGzB2nlTTe0FwIMXyYjZUO0g+XL13Zva5Xt59h56+P9TvvhZqo8dV5CeYPLa6vLRA"
        "RNv4tjnoH5wZmLL6l5+/e3X//nx67z57hX22kAX/1uTM0X0G+s6xf8OHob1la/3TKNXz357/8McHDz1TjyYDjTAg0LViEVjken1F"
        "L5y78MLk47PXyLnXwp6RF0277mNn49TquaUFoNuFP1caYzlINWBp0wUBDWs276SJ+flweXnpHYnpYKrKjyRWn0nVPnrp7NJCnudu"
        "amrKF0WhkuKO4/8nDjgBsLW10xFr3dDX589cAXBka1pRFP09ccPjMf7W/GsBM1MAcCZjU4fnxltNdcOjLADQaqpzLjMf2tYpHe8Z"
        "EnU+mGxOfLVRjhmMzEyJ/hjMvkCn3WKgNqYS1YjOlKUJe0JZdnPZEwwRMXmwB2LyiMkAdL+GRDCMMjNrktDfDABYXFzklRVwOfT9"
        "mz6rzZsKdn+jGogdUuysBvCTj0ze/muj0bAeC2Hzin3gidmHVAb7+UYgUmOuMXy68tXHb69v5fwnQAOLHvI8d9fHdoOiKBT/5oPz"
        "38fvbf15ZUlznJYAAAAASUVORK5CYII="
    ),
    "unlink_urls_mail": (
        "iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAYAAADgdz34AAAEEElEQVR4nNVVbWiVZRi+7vt53nN2ttPmx2ZqTUxn0eagUFBRWbCy"
        "bUpBcCwkWZqJ1A8xSqig1xeS/KchmRh9mBixkz8Ul05zSwS/ZhFJH1Qw0kqmzn151jnneZ/n7sfZl24uKvvRBc+f53m4ruu97uvl"
        "Af5v8AFuSCTUf0IuPni40K3u0T9Z0u/66NJZM5prK9YDgOTOhsH3b6k6FgZYmmsrFh5fOvvS+ScekJa68mcAQN9wMwjcnIcTRbGo"
        "x0p7MhZpF4Dp6MLv1wtVa95d7rgcWM7M2/NIvOvGXHWQPgGIcsZ9DoJA5tXUP8ekNjsXkgiYSAggO5oAi3AWRCDgaWqTeeraeI8c"
        "2iX/akfIj9U3tZ7yfZ8HMpSqx+vHpf+Q31jrfGdDUE4bSnsAAJGhOJiAlBUUSQar1M+4F91gZ+1ZlNAnVObaTMGireN2nEsiMRSR"
        "DQ0J6bSzNsasiJhhjdmTNZl3FOmIhdPkxEXYcpuL9z7FbY9Uq8v+REnBcNRr5GnqgJlsYp7nzaRrhcuTsIkE1KCA0p4gFDAznLPb"
        "xLmEF4mutCbbfvrwBy8Pj+f7ZWUr+ii6AdZIpy6MfGqm/rovLN0wk3u3a8LkNCLhYJQ3tUFYaXKOdjuhBdaa03kFhS8trKn/pqx6"
        "3YMNiYRqrqt8r0cV7LU2nNCmiyO7zIwjOzPz514+umOfABF3UzVG1FJy0y05d+TDiz2/pKoyqa6tGR2rLNW9B4tT352IK1mNMINW"
        "nkxvZ+4JGg7te5SaX2tfXLOqGKARzRu198SU9X2f1y8aL6ea9ry4wLRt2Rj9cWpcYUHIGk1S2vGWmfVkS9PeTQ0JpwRCKurMaFx6"
        "9M2sDoLAAXDNdZXPF9GFNQKFtHVXTsrEj18P5+7EkTd/WDtnrbc8OcUCBBuuoNHoRuwoAq5ItI8BfL509rv5itYQecg618rint14"
        "8Nh5wjEIgF1f7hp0rfLHGdNzfWwBhkOfI1Sgu3R37X2bWKslCLP2CqJHD6VLXtg2oe5SouZ0yUVXaKOx0AG5eivtSTaVLhIIiYgj"
        "GprFgABp6lYdMt6733VitfrpI2IVzWbT5jMpVY3u7kpPu1Pzu7+OXKCYBRmk00MUJhQIQoIgzszsQusNzrN/CUDYVFvdUq3aF+fB"
        "qk7KQ9JNxxkpRiE7AMDNFbwRAmKF0GTOeuBl1fOmdQRBICQ++NCZsngBR7bcwW4ldCTelw2/OuGK39iK2T0V9pqkKCLDP3s0EDlh"
        "jjF0eO7kgfd7B4wTALTUlG+eEo++2mMcsmHY0AVet6zxfOdYhH+B/lRyfwZ9UVd+p2ZutiL7H2r89hUA8KuqdDBpkiT+JnMymXQD"
        "5Dfg8JLyCcid0MiX6F9igHD4m3rbcdtd9+NPCqLKNkJl9NkAAAAASUVORK5CYII="
    ),
    "change_color": (
        "iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAYAAADgdz34AAADV0lEQVR4nK1VTWhcVRT+zr33vZmkTkODLVqwVNIUWhdFYtokCi3E"
        "DEjdyVuIYxWx1Z0o4vZyF+4UBFfWXWzdPNCFBkxbpYGSanQsFU3BmFAsGjFCq4mZn/fOPS46wZnMTwaab/Ue5+e73zn3nAt0gLVW"
        "bXwPPX2mdzT/4tjRiZcfbufTCtQhu4Jz/tiTzw6SyTiBDBOpA+J5DUTXiNQse/7o2+nJn6Io0nEcc9cEGwGP5QtjRpnPgzC7y3tG"
        "Uq3cJsKuTM8OeC/gtFJh5tfmpic/aEfSJM9aq+I45pF84YDRwYxAwmqltJgm5WfCIB1QQoeq1fIbaWV9XimTIVLvjeYLY3Ecc6ty"
        "bVZA1lr68ruFvoTDLxSpfczpj0x8qjh9frnecXSisMeTeoe0yguzSn15sHgp/qdmlpYKjh+32jnnEzYnjQmOsk+8UXi1OH1+eWjo"
        "TACAYK06HEXh1Yvn/tRk3gaoT5twd0g9RwBIFEUNOU39z4kT8IA1JVk6zZwuEuj92Vzp5t36nk0AAM7JPJAAIGTwuy+nqyrIZJmg"
        "m7vZqICcc57vW8gR6IjWwQBIF9HmdgAQxWVDRAoAiEhaOTU1RZtAACQiXsRz0CZ5vW9HdByS7UATAacJAQiIFJHSSafgmm/XBGKt"
        "VXptcFUg15mTRQgPIYpaNg8AeZ1NRcQDgIi0JGtQcPky1MyMS4noQ63NgEDeGlvt2R/HMW+6pgEAQQV7lTY5iEALuloV2z5oDXNQ"
        "M9CVqY9vj+QLz4kObpCi0cDr2WNPvfRmoPZ8lcjKAwpy0jOfNkF4ME2TsoKMFy/Ff1trlXPOd1IAoHHZaW0+08r0g6vgpHIHULkg"
        "zGi+G7ruOXn9mwvnzrZbdluu6+Hx5w8agynO7d5feehRIzpAuHwjMStLpQQ0UbwwOddpXbefA+fEWquW+++/5dOkrzzwhKrufYTT"
        "/n2yfmhcUaY3p7ikscWDs7kH9RAAtBM7Gfjj596/fnl8Ncym0IazK0vGV0trOtvzK5yTuK6p3SuoYT52VW+CV+jW9au5a5+a3Pef"
        "mMzClZvk+dTXU5O/WWsJHQi2nMSajwBCI/kXhn2a7ijrB+d+uPjuv//b7hnNdY7aT3jT6boFbTwmcRx7bM/J7x3/ASD1p7Ak5tYM"
        "AAAAAElFTkSuQmCC"
    ),
    "set_style": (
        "iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAYAAADgdz34AAADkklEQVR4nL1VTWgdVRT+zrl33suYGFuSgF2IXVgjKdpFQtKKNK3Q"
        "JEJBFG6oJGlFxS5sKUgXFYnjIFIKrnShuLFWS/EN2IW0tEnBKF0ksdFNeRriv6hI0dioyXtv7r3HxUtCkpf0NUL9VsNw5vs598y5"
        "wC0GrafWGMNJS4sAAOLY3xpL68TNJCAA2LGnv8mxNAeSmSlK6q4Mv38VUcTVknA19s7OSAEQR3woCMJPnZLPmfhNADD5fFWD1QoI"
        "EGzvemajkJ0kogbvnSgVkPfFh8cunh4xxqgkSdx/SmCMYYAElD6vg0yj986CUCImABwbY1S1BGsKRFHESZL4tu6+ZoCOAgATfQih"
        "QQCkdHbnD9fDviRJ3I2E1hTI57cSAGHhYyrIZJ1NC+LSwfGhU6+5NJ0kIg+SF3p6erIt5dFdtd2rCpTd97q27r5mZrUPALy3H4xd"
        "OjMFgIjluIhnrTP3/e6a9sVx7MvtXEcCAFDCr7PSNc6WUtJ0whijWluf1bi9kLNpaYpAYKLjrXufaEySnF8tRYWAMUbFcSwd3Qd2"
        "sQ66ABHx/qWx8+99mSSJm5h4Ox1NkjkFedI7Vwqy2U2qpJ4DSOZHehkqFBfGrr1r4GOtg07rrCNgHCJzACAgAYRA8AA9xKQyIn46"
        "0Om9l8+d/nOeUhb49GrkO3oGDDjY5ZyDUlorpR8EVZ6hdxbeWSgdNKapfwWgQyv/i6VfkYig7eBBrb8vXNWZ7BZbKk6J4DAxlZzz"
        "QkSLzoigygRyWAWZx7yzqVjaOnbp5FQURRzPr5DFBMYYJiLXvmf/Uxzoe0Q8CfDq+PCpoQrrS7C9q/8n79wjrILAusLLAPrzS1bI"
        "4kMURTwyAi7UfHe25rb6vXOzM1+Hd9L912Y3+/DbX6WubpOsJA/DP9SFC28U27v3nwxr7zhQmJ350TM6Pjv/7m/zJbKysdQK6KB7"
        "4Gl4+/Po8JmPbuR+AR07H9+iauuNn/7lrdHRoekF8mUJFgSbT3xVN/nitr/uHi7W1F88F3K2tsL5SqRNLTZ/5K6/H3inWLvxm5Hi"
        "J/Fuu7xFIgQi2Xbk7Ia0YcMEgxpEvAOoKnmZRQjiiTN14uzco/nB3ZdNLqeS3l63bExTDhmEzSqsZ3EWq43mmhAPztZCrhfCpa/L"
        "AvPj11SfnbkGdNp/ZgKwCLy7eQVW4qyQ9vIFACTG/D93duWqyOWqXiJrwyDphV96dv8CrIiSVIL4fLoAAAAASUVORK5CYII="
    ),
    "info": (
        "iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAYAAADgdz34AAAEhUlEQVR4nJVVTWwVVRT+zrl35r1nS4RIK39iIrqgYowhtJUEB01p"
        "KxoxwYlgbGlIJFZjiAsXxJDpS1y5ICbGhW2UFliYjpJgkPSHBbMwFBIWBCm4QajBYImLEuC9N3PnHhevD15/qPZb3dyf7zv3nHO/"
        "S1gcqGosiz0wL3zfVwAQhqGtJn3U/GJAgMwIwNuxZ6m3Y//SCvkDBAEvQDIXQRBwPp+3AND0etc2Bt61Iushsh4EgtCfzHxVkJ68"
        "U1v4YTwMY9/3VRiG6X8KVMhfatm1KqMyfaTUdu1kAAjiYgEi1rrZx5hZITUxrEkvSWq7x0YHfp1PhOYjb27d3SicPe44zurUJBCx"
        "wwL7swg2APQ0kwwCyhPILu1kctbEiU3Tj8+NHO2bLVItwIDIpu1dT3KKi9px641JJgB0nxvqP9X8RudqSemKUs6SNCm+c27k2E/N"
        "LV0viLbfKOVsERFImmwbGz56ulqEq6IHQEKJPey4mXqTxDeNSbecG+o/BQjZRC1n4iXacQGoJ3zfV2On+y9lCzdeS5N4hJWCEB3Z"
        "+Obu5WE4aCvBM1BuuXw+bxtbO19VjtOepokVK3svnD460eD7bhD00PmRwxdTm75XKt47sPbx+9+FYWg9L9BRFBmYpDOJS387bm6l"
        "it2PABLPCx52mu8PKgBobOv4/pW3u2VTa8dw9fxC8LxAA0BTW8fBLW99KI1tHVcafN+t3EADwOCgb7duDXSRrj0vIlCkjgOgycnL"
        "D2rU7Ps5mcru15lcbZoko2NDh6MgCHh8fFwAEIhOmKR0kIjXLCtkVwCYAMAMgIhIsPR6LYTWpcYARFcBSH399GEAmEJOgC/cTO5z"
        "K9IOAGfOgCsvOZuhCWvTKaWc2qQkz06nnh4UOTUJAaIAwIrY2anQjiMATcZxwZC192av52qNhZTjYX7Iyyj7CKm7TgGEm8wKgF1T"
        "TlHDrIcomkBaiKqtgQDQnX9UHVjVWGuKonATAMIwlEoXcRQNFCG4wkoJQdrxPw3M8wIGIMay57iZnLXmdraO/6hExAAwOTlZjpTo"
        "RGpiIlY7m1q6nouivNm4b59+FPnt+nEui3gaZD8lIgA0FA0MFKc7sCwQRVEqIpQt0I9JXPpda7cGyvYD4Au9vYnneTrjKAaRACKA"
        "kOd5OndtmURR3hQza7/U2t2QlAqJEjpUTs9lqdQAAKSnp4eiaKAI5i6TxFZpZ3NTe+cvm1v2roqiyDjF23cByTBrIkEaRZGZqstw"
        "U9ueQ8S8n5khIp+dHRm4WrbzshvPKGLFQ5paOz5g7fQyaxhT+ouAb1OxowyqU07GSU2xQKxXwtpPWDkvEjOSuNh3fvjIvoXMbobI"
        "praONkXcp93sUwBg4hKsTW9ARMC0wnVzWRDBJHHRij1wfmjgq2k3luoGmffDqYi8vO39elG6WyA7ATyjtVsDIpi4KER8HYRRMubr"
        "s6PHfgMCBmaSP1KgWqQyvhXXrIqLsk5rDUvmVozMxIWTvfdn710saM7/OyuIhf7jBW8wd19Avj9OABA2NAjyc9MxH/4FVk5FU3kY"
        "KlUAAAAASUVORK5CYII="
    ),
}

ICONS_16 = {
    "link_all": (
        "iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAACCklEQVR4nM2SP2hTYRTFz/m+lz/tS2nawaFCBe0QU0FHBSE6lood"
        "bArioFWcBNGh0MEag6VDcROcqw5CdCmCBaXkBezStU0QdGhRQVLa2iTNv/fedx1ilRbjqmf7wb0H7rkH+NfiQU6ksvrQ4IbE80kp"
        "DILFvMM9duCoXPqcD1D+bCdy0LCNfs9Z+5ZJOT7tDAXD3ZegrQ6//H1e0SuxszcpkJCpbi3UiyuvPj1mo2VCIQCKCEjKiZmlWSvS"
        "O+FVd76SqgbjD4CEUL5Q0NR29KhfLWf89eUbhSe3diGASmYyiqTEpt4NW3bPhFctzaxOnu53yxt3YXxAa6Dpzq5Mnhlo7myO646u"
        "MRw+dROgJB44WuFl64JgpDtp6uXPqwtvUgBMMNo3arT+AN/LMmRfAcDCvbNzpl5ZtALhywCYS5/3VTyeFACgUmFjTBO5tAcQIG2C"
        "NaEqkRJBIqVaf2IFZHgvOeXAUQDg7pZeW3b0WPzh0jgg8EubL2jckySG/Xr1GXJpLzb1NkErMGLcxjwASaSyFlvpA0euzoW64rHn"
        "gc6eUbdWWVRAE5Qh6gCM13wv4JYOBC8at7HsF9dGCna+CAAKbJVi/en1uip+vOZVtu8oKhvUfaZRv+/XKreFlqWU6pdGbbq2vXah"
        "8GjsGwAgnTZ/bWVbbls4ESKVtX41LZPR+1k0Uj/D/G/0A9dS6q2odRTkAAAAAElFTkSuQmCC"
    ),
    "unlink": (
        "iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAACiElEQVR4nI2TS0hUcRTGv3PuvePMSJoaGm5MI9FxrMgECUqszNSJ"
        "CLkRbVqlm4IWRhDEn1nUJlpmbqNNTdDTovJJYCkpRKb2oCDQEsEcbBz1vk6LyZBQ8lsdDuf8Dh98B/gjAai3uloXpThmmpqY0LBe"
        "CUBr9Pl/u7oARIDcry7YmLsh42RQpxqAfkwmF2/Ti4+vkILLWgBSClw1UJKXnWY8DOpcOW97HwDZHNQ5I267Z/d1jLaJAlMU3moA"
        "jkbhBXW6bBDtmllwD1U9Hgl/mZ0rmne9O0FNu94fCZcAwFBFhSFKsZimptQKa/cOlOQMHy2f6GssawcAaa4wACBWW1z47tiO+MtI"
        "WK12eRmiO2lsMBEz6BcAvJ41dALsJcuzXcBjEruzsbwo18enPaB4yXGHftp0qyE6MiEC4uNPx6bmLG8ojanlUaS4ZM/dgQUBsDUz"
        "cMZ2Jct1YWXrGFy03fOW427Tma9s8snA84bQTiIICUDdh0OlmT6tR4iyNMgDERSmG1rl9JJ9TQM1+YhmphNO09Xe8cmLtaFwhp96"
        "BDQ68j1tPwPAwWdjY7NJZ6+P6QaAMoMpMbVomQzuTte1LTOW1RrpHf/WZ4a4rnPsrePwpYDGFfk5cyGdABGAqGv8M4BzSIVHAEh/"
        "4/YTBLiOeEkAGF4I6AAssJsgGKQx+RippIgocMw0NQBezEzVswmnb8nz7LxAoPVUQYF/d8dw8mZlfo7GfGHBdb8m4sn3q0YYAEQp"
        "pmjU62kIt+T69fZFRz4xyRtHpNYgyog7cqTmyUjXmgCkfBAB0ldfXp/lp2bbQ6lBNDg1b7XVdY4PqnX8Cv4Z+luLWsfysnqroYtS"
        "DAAx09RiK179NxsLDIpsGTSQAAAAAElFTkSuQmCC"
    ),
    "bibliography_urls": (
        "iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAACw0lEQVR4nKWTT2hUVxTGv3P/vBdnJon/ICpUi2AMGogaqo5Ek4IO"
        "GoobfV100RgVBUHUVaVdjLMQ6k4XblyIfxZSRoRCabWCOG40rSOIJCLakjZtF6NRYyaZ9+67954uqrYWXXl2h/PxnXPg+wHvWfRm"
        "y4TiEYpGRqhWq72e9fX1+RIAlEoMgN936VsvIADIFwaWeq2z5NxCFlyA47lC0Bi8u0JCjzPh8c3vT//2Us8AIACgt7dXAmALfzDU"
        "+rbU+pKE2KW03k5S7ZNB5rIIgp9ZYMt/9PjHoFgUlUrFrS1Es5XSXdYkv6eNJJ82pnYww6ZxvceYxmfemgnhsAEAVSoV98pA9V6H"
        "qACWKLtPKr3WNOrHspnmZUmqBtg7pcLcYRL4zsaNS2GmeXBNYce3Q7v7L0bDw7IMWAKAZVEUtEzmhoQUKzx7gH0KEk/g3HwS8k9m"
        "XiBIWJJKW9MoD/14/tN/XwDQMoGch+sA87UZTfThrR/OBs7Eg1KH8H6659blM8IHqttZ8yvCbNeSYmV1Z+lqvvPozTYCgKXrtja3"
        "Ns98qHQQW5MOCSnvsndzhZSHmP2XJFSWnVsu4uc9ybyOOfGqbVYRaZfUhwkoCqDE+f7BspR6mzPJPdWUafHOLLJpCqUCIzh9kJq0"
        "1ba1L7Tt62HDzBRS8xOT+FhE0QgBYGfdSQammcS1yfEnH6Vxsl/pEAl89DQ/cPRF4VCt0fVJ4nNzLngb9xg/9QXpcJoAIIoiWS6X"
        "3erNA8cz2ZkHzHT9hiOMkql/HndsrLrFa7qbao/g/rp/8M65r04AQPfXV1sTalmiAKD8Ko2eXySNyXsAtxHTBpKhC/642+kf/3In"
        "GB/VcPYZQIiib4Ly4U0TAG6/AVP3nj0a1Sqq1apb2b/zg1yg2zA2OjaveqU2HEVyxqyNXD21N30d/2LxfzC+k5h36/4GbF06J5iQ"
        "0sEAAAAASUVORK5CYII="
    ),
    "activate_emails": (
        "iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAACEklEQVR4nK1TTUiUURQ997735ptprDEUIVq0UApsUwsFIzBKioqo"
        "wHFTENkiWhUtg5DZtg2kCKRfgpYhFpSBUBLVpo1E0CoXEpMwzjjfzPe9d28LbQyKfsizuHAv3HMO3HOB/wT9of8ddF3EW4q9vWOZ"
        "jd3zm6mJNMqVJW62SfAJAYCxGW3GNc5FnWxZzGKci+dmxmsAiFSVdo6MuE3VtkeADomEGjEVmEwk0AAADBhVTUVChdhkiM3HiOMj"
        "M5MPy5aIdNfeswXJhyHnMnmGzYc0vUts3hnVLmElBpe9T7Yx20vMBqrS15BsN4CyBYDOLS6pVYWC97eh2uVstC9J6nfePLt/HQB2"
        "DxZ78oWOBz5tvPdp+tw4e5EtklV3wFJ1WYkoy9bOLX2unwTp01xbYXrg8LmrA0dHR/OFzg8K/RKScIBUXxhjLfmgLYJVBPXaXiz2"
        "+peTt843G/EFYrrMZMbFN6+9enzz2Nvpe1/VoEN17YIMADYTKQCQQaVUKgkAvH4ycaNeqWyX5eUds1MTV9Z0ZBGAErECgAUAaVQd"
        "aINV8X39B0+fMIxsUCWA6yoq/YdO7TErW7UQZD+gJEEzLYL5JcRb23XWueywqAwTaMUarcTE/GDZWCBI+OQkXvgeJAKgg8fPtKdJ"
        "1ENMqWr4ZaSJgqpxznk7PzM1voB/i/7PfK3SGoyN/R1jqaRYh2cCAHwDfvnr/XhqHZgAAAAASUVORK5CYII="
    ),
    "unlink_urls_mail": (
        "iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAACk0lEQVR4nJ2TS2zMURTGv3Pv/f/nwUwZMpS0Xgs6no1NiRKEIlE2"
        "0yaiwsJaJKwnsxCLimChxDNGE0riEcxoxCMiKY1EIh3tYgiatoow05max//eY+FREfE6yVmdfF++nPM7wH9UWxiSIxHxqxn9qTkM"
        "+bPgr4sAMID4uqoNY6Warfrs5hGDSEQseZgc5xi/Hm0yOqNs1k6RpLK5/FNW9MKrHlvzS3c9rY0TJB/Iau5+82FoJTEzzW5osHzp"
        "UTEIXsvGfJJCjAGRZQCtAJk3VGCY4Sbx3KlTg8EOMz7XUfAvOnYr/lQRES9Ysq2MvXq9rVweRzs+w7pZStXvYh18D/ebSUjP3UKp"
        "rQutrDhXqDBXUWnnpbIAQAHA+HKrmM0YNk7plAHKXcpdq5z85juJM6kX9VOqpVSNg9IvWvOVbTGnorPCZZoDTg7dAAQAZIZyTII8"
        "RqlnAQxsZIju9+R+cHht7f608XYm1YSaluK0fXvi8U1TKdtDQiAvlcE3AwAwgLa1CSQSicL9a0e276CuV3X+4Z09NLb3UG76thPX"
        "L+3mMKEgrTLmkct8N1BgMUDuwSerpgcf1c+7vUy9C5nsx10xnhO6cfPsaQKDLkAz6w8AmEjwtx3QpFLOSqlAqYb6lnpsNDlSVR/P"
        "T7x4oTi1Kyhy62pWb7JZCENATmuzAmAymu0RkMIsdw+tedrkHax6VZI4WpxReCnKxBjFlgGBf8wMQBudspzc8vvt51+ry4tn+ibn"
        "5+71ebhquKjbzpmZBzspUKpGltPa5Xxh7yuJpJmlZbmMu/de+8kBAKQAQAOz3pZES6zfvePs4yslAhD/S7IJACKhkB1NJotfiI6I"
        "aBRA5DfSaJTxQzQCAGYQ/+NzAcBnp6oktkSEGVEAAAAASUVORK5CYII="
    ),
    "change_color": (
        "iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAACMklEQVR4nJVTTUhUURT+zrnvPUdHpIikomUlzTJpnH5Ai1LJqNWD"
        "StJEoo3apk21uD1bRbYI2hQIbWYRD8JFUDkbJSgYbOEmk4iQXJVEkKMzb967p8Xo8Gayhd/mcs8533fOuedcQi1o45Qj3VfaHUqc"
        "FglXIorez73NLsZipJ4AACQVg3T0DD20HWcsKBeZiS3LbvgdhqWXZbZHP756tgYIbYSDN9mu6zIByPQO3VeWulUuB48arWAvKfuw"
        "CYNJxfZVVSpMwHWV1vfiiQGtNQPAyb7B9mN9w8X0mYE7da0h3TNw+8T563L8VH/bBomrFczMzDAABJHcEGO+wIqeVEQ1p1zX0Voz"
        "IVwEICqZTMaFrfiFhfYTE+VfZ1fzbyoPtftHp/F833ScvewAoMgYU8OpL3W7qBEwJMsiIune/matNQGafra2staawRQAEMXM/wh0"
        "dXUZAHAUPSXmgwjViOd5Bhg3n3w/8DzPCKw2ABQVCoW4QHUcrusq3/dNpndwnJV914Thg+jXt8eOk9hlWvYNsrLGysH6ZH66NKZ1"
        "SioJ/rNI6XPXJmzim2XVsCpsJZxgLWHEPG8Ol0dyuVwhvki1CwEhgCUFcZouji4Vj7p7ItUQJeenInt+6tCHhYUlQDPgVSdh1QqQ"
        "AJqDA1lqiYJ848rXC2LZiourn2HvWBcRIiKpYWwxGQKATKZ7JznJS0zcxIU/L97NTX9H3UfaLrZKtrVx09fZqRUAzM7CxPuO4y++"
        "L9yGBgpMnQAAAABJRU5ErkJggg=="
    ),
    "set_style": (
        "iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAACQklEQVR4nKWTTUhUURTH/+fe9+aNU680NfpYVBoiUZsaQSN4RhC4"
        "k+ju+iBXLYQ29gFFOVG7WrWLIEnC7BG0aCGB4EAQkVJQDREaBBaEU349mXnz3r2nhSPoaG48y8v/f/4/zrkHWKeUUtLzPAsArafb"
        "UP2vM7W2qqSoSZ3RGltsIZ68GXqcL+vNcqGodJaRmardoySdh86mzfcio08DYM/zVumtyof29nYTBIENMr1GR7NxHAYyYfe0dJ59"
        "nn3Z/7dMwWsSKKVkJpMxctuBzkSVe8wYvi0ic9G2Uw1U5G4ArJRa4Vk+A1JKie+FgmPH9e9I0u5SUGgayw7k2zq6Pgopd4WluSOj"
        "rwcngVsEZMwKAqWU8H1f21HtOdtJHtRR6eZYdiAPAKXiwhUBqrWE07NIkaNKAloc0vnqYpJGrUSiUetoQgDMTMyAJkHNrM28juL0"
        "++H+b+VwI5bSAaCY4G7bcRrjMHwkhexjkoMkrWck5CBrfV9IcsmiTNlD5WQlAV+nT1xoSFRZE8z8aUpXtYwPPQgrN9Ta0fXCSbmn"
        "gpn88bHhpyNKKWkBvgEzcTr9x6aGy6WF+Q/jb4dWmQHA+ZG7KvbsHxVzk18BkO/7hsBMIOLmO7mdGtOHLR1aQiNpiFmWjRqAYENa"
        "UollKrbcutyXS00TYCbL6x2RWSBG6edJd8e+Ph3MAGLlh1tqJHUMe2s9otmpuwBueL0jkgAmgPjQtVc1VLd9r46MYR2veSNkmGXK"
        "FSYs/Pp8ve03mDd+pf8Ali3zI2+sL88AAAAASUVORK5CYII="
    ),
    "info": (
        "iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAACvUlEQVR4nHVTTWsUWRQ9976qrqSNSfArKjIwmoULUWOj6UScwjDB"
        "aIKiUBqMSEjUnX9AhOoC/0FwYVy4iCBaggx+hUGNQUc0fi3EL1A3blRMxNihuqvqveuiDZOQeHbvcN7h3XPfAeaCPM9TAGgm6bqu"
        "Bfg8j3725ZmH1t19C7d0HK+dpfBnm9D/vM9BEJjGxg5nSWPDMbYyB3WarIUYsmzno6RpmCTp6ce3h8antTMMfAYC0/R398oqZ8F5"
        "23a2a52OJHGpCEHWyjiTzGqvTuP3Uiruf3jn0rNpE67M/Ipyua6sY1dfYLZa4iTa99/VwTYmrrOszNoH184eKJWKWwmoUdm6i81t"
        "3Q1BEAgAZtd1VRiG2lq6pDfjVP1VjooHHl4/d6UyoArBNJjPe9aTf88/iOKp7UJYzVXVJwGI53kEQAgAWrv6HrV09t+rJO5bALCl"
        "o6e2ua27ASLk+hWutbPvTH5n72SuqysLAAyQtLcfWmC0WU+iRgChZcvAlYCsAbumfqSpvX/FaBBowGdJ07vM1sKqZNGfvwyA79+/"
        "KoIoA50CBfrxY4J+JVyvdbrKTsoMQICCCLQGEWJD9rQBjY0NF0lZbxVLMxCYd9O7NSaGIE5sx1T8SIScnDFpmdTnDwDArusqAMak"
        "JmRl78rt6N30bnigDAgZcAZAxqbYASCbXW+5stVREvpnbHh4EvCZR0dHjYjQVPHLgEn0G0fxzdyOnk0ACRjjrHhcT3yayG3bu8LO"
        "1twgITJJUqi86BUxAFMoFOjF/evfdCnqAajs2NVPW3b1D4qWD3E5uuA0/FFw6ha/JMtek5ainke3hl77vk9AqOd85c2utzxTU3vC"
        "iDkMQZ1ABEIJ2/blKIpOPb819NrzPBWGoZ5bpRlFyee96pbOvnWte45s3ODuqf9dmeaBz/48It/3GZWaz8JP4vAn5zXG++QAAAAA"
        "SUVORK5CYII="
    ),
}


def connect_full(port):
    """Connect to a LibreOffice instance already listening on the given port.
    Returns (ctx, smgr, desktop) - add_icons() needs ctx/smgr to create a
    GraphicProvider, not just the Desktop."""
    local_context = uno.getComponentContext()
    resolver = local_context.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local_context
    )
    try:
        ctx = resolver.resolve(
            "uno:socket,host=localhost,port=%d;urp;StarOffice.ComponentContext" % port
        )
    except Exception as e:
        sys.exit(
            "Could not connect to LibreOffice on port %d (%s).\n\n"
            "Start one first, e.g.:\n"
            '  soffice --headless --invisible --nologo --nofirststartwizard '
            '--norestore --accept="socket,host=localhost,port=%d;urp;"'
            % (port, e, port)
        )
    smgr = ctx.ServiceManager
    desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
    return ctx, smgr, desktop


def make_prop(name, value):
    p = PropertyValue()
    p.Name = name
    p.Value = value
    return p


def macro_url(sub_name):
    return "vnd.sun.star.script:%s.%s.%s?language=Basic&location=document" % (
        LIBRARY_NAME, MODULE_NAME, sub_name,
    )


def embed_basic_module(doc, source_path):
    with open(source_path, "r", encoding="utf-8") as f:
        src = f.read()

    # Appended rather than living in ZoteroCiteLinker.bas itself: this Sub is
    # glue specific to this .ott template (showing ITS toolbar), not part of
    # the macro's actual citation-linking functionality, and would be dead
    # code for anyone who instead pastes ZoteroCiteLinker.bas into an
    # existing document without going through this build script.
    auto_show_sub = '''

' Shows the "%s" toolbar. Bound to this document's "OnNew" event by
' add_open_event_binding() below - LibreOffice, unlike Word's Ribbon
' customization, does not automatically display a document's custom
' toolbars when it's opened, so without this the toolbar exists in the file
' but stays hidden until the user finds it manually via View > Toolbars.
'
' Requires the user to have macros enabled/trusted for this document (same
' as any other macro here, and the same one-time trust prompt Word shows
' for a .dotm's "Enable Content") - LibreOffice's default macro security
' setting silently skips ALL document-event-bound macros, this one
' included, for a document it doesn't yet trust. That's expected, standard
' behavior for macro-enabled documents in any office suite, not a bug in
' this template.
Sub %s(oEvent As Variant)
    On Error Resume Next
    Dim oFrame As Object, oLayoutMgr As Object
    oFrame = ThisComponent.getCurrentController().getFrame()
    oLayoutMgr = oFrame.LayoutManager
    oLayoutMgr.createElement("%s")
    oLayoutMgr.showElement("%s")
End Sub
''' % (TOOLBAR_DISPLAY_NAME, AUTO_SHOW_SUB_NAME, TOOLBAR_RESOURCE_URL, TOOLBAR_RESOURCE_URL)
    src = src + auto_show_sub

    libs = doc.BasicLibraries
    if libs.hasByName(LIBRARY_NAME):
        libs.removeLibrary(LIBRARY_NAME)
    libs.createLibrary(LIBRARY_NAME)
    lib = libs.getByName(LIBRARY_NAME)
    lib.insertByName(MODULE_NAME, src)


def add_open_event_binding(doc):
    """Binds AUTO_SHOW_SUB_NAME to run when a document is created from this
    template, so the toolbar actually appears.

    Why "OnNew" specifically: opening a .ott via loadComponentFromURL (and,
    per LibreOffice's own semantics, opening a template normally at all)
    creates a new, untitled document *from* the template rather than
    "loading" the template file itself for editing - confirmed by checking
    the resulting document's URL, which comes back empty. Document events
    are split accordingly: "OnLoad" is for opening an existing, already-
    saved document and never fires here; "OnNew" is what actually fires for
    template-based creation. ("OnViewCreated", "OnLayoutFinished", and
    "OnFocus" also fire and were considered, but "OnNew" is the earliest and
    most semantically direct match for "a document was just created from
    this template".)

    This was extensively verified against a REAL (non-headless) LibreOffice
    session on a virtual display (Xvfb) rather than trusted from a headless
    check alone, because headless mode's own isElementVisible() always
    reports False regardless of what's actually happening - there's no real
    window for a toolbar to render in. Getting a real answer required:
      1. A genuinely fresh user profile - reusing a profile across test
         runs was initially, misleadingly hiding this exact problem, since
         LibreOffice caches a toolbar's last shown/hidden state per-profile,
         independent of the document. A profile that had ever shown this
         toolbar before kept showing it for ANY document using the same
         toolbar resource ID, which is not the same thing as the document
         itself causing that to happen.
      2. Confirming that ODF has no in-document way to persist toolbar
         visibility at all - unzipping a built .ott and inspecting
         Configurations2/toolbar/*.xml (toolbar contents only) and
         settings.xml (nothing toolbar-related) rules out a simpler,
         event-free fix.
      3. Discovering that document-event-bound macros are silently skipped
         under LibreOffice's default (Medium) macro security setting for a
         document that isn't yet trusted - which is *why* none of the
         plausible events appeared to fire in initial testing. Lowering
         MacroSecurityLevel via
         /org.openoffice.Office.Common/Security/Scripting in the test
         profile is what let "OnNew" through and confirmed the mechanism
         genuinely works, not just that it fires unconditionally.
    """
    events = doc.getEvents()
    binding_tuple = (
        make_prop("EventType", "Script"),
        make_prop("Script", macro_url(AUTO_SHOW_SUB_NAME)),
    )
    binding = uno.Any("[]com.sun.star.beans.PropertyValue", binding_tuple)
    uno.invoke(events, "replaceByName", ("OnNew", binding))


def add_toolbar(doc):
    ui_cfg_mgr = doc.getUIConfigurationManager()

    if ui_cfg_mgr.hasSettings(TOOLBAR_RESOURCE_URL):
        ui_cfg_mgr.removeSettings(TOOLBAR_RESOURCE_URL)

    settings = ui_cfg_mgr.createSettings()
    settings.setPropertyValue("UIName", TOOLBAR_DISPLAY_NAME)

    # Each toolbar item is itself a PropertyValue sequence. python-uno needs an
    # explicit Any() with the fully-qualified sequence type here, and (for
    # reasons not fully clear - direct method-call syntax raised "uno.Any
    # instance not accepted") the call has to go through uno.invoke() rather
    # than calling insertByIndex() directly.
    for sub_name, label, icon_key in TOOLBAR_BUTTONS:
        item_tuple = (
            make_prop("CommandURL", macro_url(sub_name)),
            make_prop("Label", label),
            make_prop("Type", ITEM_TYPE_DEFAULT),
            make_prop("Style", ITEM_STYLE_ICON if icon_key else 0),
        )
        item = uno.Any("[]com.sun.star.beans.PropertyValue", item_tuple)
        uno.invoke(settings, "insertByIndex", (settings.Count, item))

    ui_cfg_mgr.insertSettings(TOOLBAR_RESOURCE_URL, settings)
    # Without this, the toolbar exists for the current in-memory document but
    # is silently dropped when the document is saved and reopened.
    ui_cfg_mgr.store()


def add_icons(doc, smgr, ctx):
    """Registers a custom icon for each toolbar button's command URL, at
    both the small (16px) and large (24px) sizes, so the toolbar shows icons
    instead of falling back to text labels for these (non-built-in) macro
    commands. Icons are embedded as base64 PNGs (ICONS_24/ICONS_16 above)
    rather than shipped as separate image files, so this script has no
    extra files to keep track of alongside it - decoded to a temp file only
    because GraphicProvider needs a URL to load from, not raw bytes.
    """
    graphic_provider = smgr.createInstanceWithContext("com.sun.star.graphic.GraphicProvider", ctx)
    ui_cfg_mgr = doc.getUIConfigurationManager()
    img_mgr = ui_cfg_mgr.getImageManager()

    def load_graphics(icon_map):
        cmd_urls, graphics = [], []
        for sub_name, label, icon_key in TOOLBAR_BUTTONS:
            if not icon_key:
                continue
            png_bytes = base64.b64decode(icon_map[icon_key])
            with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tf:
                tf.write(png_bytes)
                tmp_path = tf.name
            try:
                graphic = graphic_provider.queryGraphic(
                    (make_prop("URL", "file://" + tmp_path),)
                )
            finally:
                os.remove(tmp_path)
            cmd_urls.append(macro_url(sub_name))
            graphics.append(graphic)
        return cmd_urls, graphics

    for image_type, icon_map in ((IMAGE_TYPE_SIZE_BIG, ICONS_24), (IMAGE_TYPE_SIZE_DEFAULT, ICONS_16)):
        cmd_urls, graphics = load_graphics(icon_map)
        cmd_urls_any = uno.Any("[]string", tuple(cmd_urls))
        graphics_any = uno.Any("[]com.sun.star.graphic.XGraphic", tuple(graphics))
        uno.invoke(img_mgr, "insertImages", (image_type, cmd_urls_any, graphics_any))

    img_mgr.store()


def save_as_template(doc, output_path):
    out_url = "file://" + os.path.abspath(output_path)
    save_props = (
        make_prop("FilterName", "writer8_template"),
        make_prop("Overwrite", True),
    )
    doc.storeToURL(out_url, save_props)


def build(source_path, output_path, port):
    if not os.path.isfile(source_path):
        sys.exit("Source file not found: %s" % source_path)

    ctx, smgr, desktop = connect_full(port)
    doc = desktop.loadComponentFromURL(
        "private:factory/swriter", "_blank", 0, (make_prop("Hidden", True),)
    )
    try:
        embed_basic_module(doc, source_path)
        add_toolbar(doc)
        add_icons(doc, smgr, ctx)
        add_open_event_binding(doc)
        save_as_template(doc, output_path)
    finally:
        doc.close(False)

    print("Wrote %s (module: %s, %d toolbar buttons)" % (
        output_path, os.path.basename(source_path), len(TOOLBAR_BUTTONS)
    ))


def main():
    here = os.path.dirname(os.path.abspath(__file__))
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument(
        "--source", default=os.path.join(here, "ZoteroCiteLinker.bas"),
        help="Path to the Basic source file to embed (default: ZoteroCiteLinker.bas next to this script)",
    )
    parser.add_argument(
        "--output", default=os.path.join(here, "ZoteroCiteLinker.ott"),
        help="Path to write the .ott template to (default: ZoteroCiteLinker.ott next to this script)",
    )
    parser.add_argument("--port", type=int, default=2002, help="UNO socket port (default: 2002)")
    args = parser.parse_args()

    build(args.source, args.output, args.port)


if __name__ == "__main__":
    main()
