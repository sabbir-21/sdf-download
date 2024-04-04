import httpclient
import json
import os
import strutils  # Importing strutils module for splitStr function

proc getLatestReleaseUrl(repoOwner: string, repoName: string): string =
    let apiUrl = "https://api.github.com/repos/" & repoOwner & "/" & repoName & "/releases/latest"
    let client = newHttpClient()
    let response = client.get(apiUrl)
    if code(response) == Http200:
        let jsonData = parseJson(response.body)
        let assets = jsonData["assets"]
        if assets.len > 0:
            let asset = assets[0]
            return asset["browser_download_url"].getStr()
        else:
            raise newException(Exception, "No assets found in the latest release.")
    else:
        raise newException(Exception, "Failed to fetch latest release information. HTTP status code: " & $code(response))

let repoOwner = "sabbir-21"
let repoName = "SDF-Protein-CADD"

let folderName = "update"
if not os.dirExists(folderName):
    os.createDir(folderName)
var currdir = os.getCurrentDir()

let latestReleaseUrl = getLatestReleaseUrl(repoOwner, repoName)

# Using splitStr from strutils module to split the URL
let filename = "CADD_Helper_latest.exe"
let destination = currdir / folderName / filename

try:
    let client = newHttpClient()
    downloadFile(client, latestReleaseUrl, destination)
    echo "File downloaded successfully."
except IOError as e:
    echo "Error downloading file: ", e.msg

discard execShellCmd(destination)
