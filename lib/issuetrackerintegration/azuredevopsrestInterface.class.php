<?php
/**
 * TestLink Open Source Project - http://testlink.sourceforge.net/
 *
 * @filesource  azuredevopsrestInterface.class.php
 *
 * Azure DevOps Work Item Tracking integration via REST API.
 *
 * Configuration XML fields:
 *   <organization>  Azure DevOps organization name
 *   <project>       Azure DevOps project name
 *   <pat>           Personal Access Token
 *   <uribase>       Optional. Defaults to https://dev.azure.com
 *                   Override for Azure DevOps Server (on-premise).
 *
 * Optional resolved-status override (comma-separated state names):
 *   <resolvedstatus>Resolved,Closed,Done</resolvedstatus>
 *
 * Work item ID format: plain integer (e.g. 12345)
 **/
class azuredevopsrestInterface extends issueTrackerInterface
{
  const DEFAULT_URI_BASE      = 'https://dev.azure.com';
  const API_VERSION           = '7.1';

  private $uriBase;
  private $organization;
  private $project;
  private $pat;

  var $defaultResolvedStatus;

  /**
   * Construct and connect to Azure DevOps.
   *
   * @param string $type   system type string (from tlIssueTracker registry)
   * @param string $config XML configuration string
   * @param string $name   issue tracker instance name
   **/
  function __construct($type, $config, $name)
  {
    $this->name = $name;
    $this->interfaceViaDB = false;
    $this->methodOpt['buildViewBugLink'] = array('addSummary' => true,
                                                 'colorByStatus' => true);

    $this->defaultResolvedStatus = array(
      array('code' => 'Resolved', 'verbose' => 'Resolved'),
      array('code' => 'Closed',   'verbose' => 'Closed'),
      array('code' => 'Done',     'verbose' => 'Done'),
    );

    if (!$this->setCfg($config)) {
      return false;
    }

    $this->completeCfg();
    $this->setResolvedStatusCfg();
    $this->connect();
  }


  /**
   * Populate derived config properties with defaults where needed.
   **/
  function completeCfg()
  {
    $this->organization = (string)trim($this->cfg->organization);
    $this->project      = rawurlencode((string)trim($this->cfg->project));
    $this->pat          = (string)trim($this->cfg->pat);
    $this->uriBase      = isset($this->cfg->uribase)
                          ? rtrim((string)trim($this->cfg->uribase), '/')
                          : self::DEFAULT_URI_BASE;
  }


  /**
   * Verify that curl is available.
   **/
  public static function checkEnv()
  {
    return function_exists('curl_init');
  }


  /**
   * Make an authenticated GET request to the Azure DevOps REST API.
   *
   * @param  string      $url  Full URL to request
   * @return object|null Decoded JSON response body, or null on failure
   **/
  private function httpGet($url)
  {
    $ch = curl_init($url);
    curl_setopt_array($ch, array(
      CURLOPT_RETURNTRANSFER => true,
      CURLOPT_FOLLOWLOCATION => true,
      CURLOPT_TIMEOUT        => 15,
      CURLOPT_HTTPHEADER     => array('Content-Type: application/json'),
      CURLOPT_USERPWD        => ':' . $this->pat,
      CURLOPT_HTTPAUTH       => CURLAUTH_BASIC,
    ));

    $pxy = config_get('proxy');
    if (!empty($pxy->host)) {
      curl_setopt($ch, CURLOPT_PROXY, $pxy->host . ':' . $pxy->port);
      if (!empty($pxy->login)) {
        curl_setopt($ch, CURLOPT_PROXYUSERPWD, $pxy->login . ':' . $pxy->password);
      }
    }

    $body = curl_exec($ch);
    $code = curl_getinfo($ch, CURLINFO_HTTP_CODE);
    $err  = curl_error($ch);
    curl_close($ch);

    if ($err) {
      tLog(__METHOD__ . " curl error: $err", 'ERROR');
      return null;
    }

    if ($code < 200 || $code >= 300) {
      tLog(__METHOD__ . " HTTP $code for $url", 'WARNING');
      return null;
    }

    $decoded = json_decode($body);
    if (json_last_error() !== JSON_ERROR_NONE) {
      tLog(__METHOD__ . ' JSON decode error: ' . json_last_error_msg(), 'ERROR');
      return null;
    }

    return $decoded;
  }


  /**
   * Build the API endpoint URL for a work item.
   **/
  private function workItemApiUrl($issueID)
  {
    return sprintf(
      '%s/%s/%s/_apis/wit/workitems/%d?api-version=%s',
      $this->uriBase,
      $this->organization,
      $this->project,
      intval($issueID),
      self::API_VERSION
    );
  }


  /**
   * Establish connection by fetching project info.
   **/
  function connect()
  {
    try {
      $url    = sprintf('%s/%s/_apis/projects/%s?api-version=%s',
                        $this->uriBase, $this->organization,
                        $this->project, self::API_VERSION);
      $result = $this->httpGet($url);
      $this->connected = !is_null($result) && isset($result->id);
    } catch (Exception $e) {
      $this->connected = false;
      tLog(__METHOD__ . ' ' . $e->getMessage(), 'ERROR');
    }
  }


  /**
   **/
  function isConnected()
  {
    return $this->connected;
  }


  /**
   * Azure DevOps work item IDs are plain integers.
   **/
  function checkBugIDSyntax($issueID)
  {
    return $this->checkBugIDSyntaxNumeric($issueID);
  }


  /**
   * Return true if the work item exists.
   **/
  function checkBugIDExistence($issueID)
  {
    if (!$this->checkBugIDSyntax($issueID)) {
      return false;
    }
    $issue = $this->getIssue($issueID);
    return is_object($issue) && !is_null($issue);
  }


  /**
   * Return the web URL to view a work item in the browser.
   **/
  function buildViewBugURL($issueID)
  {
    return sprintf('%s/%s/%s/_workitems/edit/%d',
                   $this->uriBase,
                   $this->organization,
                   rawurldecode($this->project),
                   intval($issueID));
  }


  /**
   * Fetch a work item from Azure DevOps and return a normalised issue object.
   *
   * @param  string|int  $issueID  Work item ID
   * @return stdClass|null
   **/
  public function getIssue($issueID)
  {
    if (!$this->isConnected()) {
      tLog(__METHOD__ . ' / Not connected', 'ERROR');
      return false;
    }

    $issue = null;
    try {
      $raw = $this->httpGet($this->workItemApiUrl($issueID));

      if (!is_null($raw) && isset($raw->fields)) {
        $fields = $raw->fields;
        $state  = isset($fields->{'System.State'}) ? (string)$fields->{'System.State'} : '';
        $title  = isset($fields->{'System.Title'}) ? (string)$fields->{'System.Title'} : '';
        $type   = isset($fields->{'System.WorkItemType'}) ? (string)$fields->{'System.WorkItemType'} : '';

        $issue = new stdClass();
        $issue->id              = $issueID;
        $issue->IDHTMLString    = "<b>$issueID: </b>";
        $issue->statusCode      = $state;
        $issue->statusVerbose   = $state;
        $issue->statusHTMLString= "[$state] ";
        $issue->summary         = "$type: $title";
        $issue->summaryHTMLString = "<b>$type</b>: $title";
        $issue->isResolved      = $this->isResolved($state);
      }
    } catch (Exception $e) {
      tLog(__METHOD__ . ' ' . $e->getMessage(), 'ERROR');
      $issue = null;
    }

    return $issue;
  }


  /**
   * Check whether a given state string counts as resolved.
   **/
  private function isResolved($state)
  {
    foreach ($this->resolvedStatus as $rs) {
      if (strcasecmp($rs['code'], $state) === 0) {
        return true;
      }
    }
    return false;
  }


  /**
   * Return XML configuration template shown in the TestLink UI.
   **/
  public static function getCfgTemplate()
  {
    return "<!-- Template " . __CLASS__ . " -->\n" .
           "<issuetracker>\n" .
           "  <organization>your-organization</organization>\n" .
           "  <project>your-project-name</project>\n" .
           "  <pat>your-personal-access-token</pat>\n" .
           "  <!-- Optional: override for Azure DevOps Server (on-premise) -->\n" .
           "  <!-- <uribase>https://dev.azure.com</uribase> -->\n" .
           "  <!-- Optional: comma-separated states treated as resolved -->\n" .
           "  <!-- <resolvedstatus>Resolved,Closed,Done</resolvedstatus> -->\n" .
           "</issuetracker>\n";
  }


  /**
   * Issue creation via API is not supported in this integration.
   **/
  function canCreateViaAPI()
  {
    return false;
  }
}
