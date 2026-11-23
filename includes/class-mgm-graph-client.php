<?php
/**
 * Microsoft Graph client using the OAuth 2.0 client credentials flow.
 *
 * @package m365-graph-mailer
 */

if ( ! defined( 'ABSPATH' ) ) {
	exit;
}

/**
 * Talks to Entra ID for a token and to Graph to send mail.
 */
class MGM_Graph_Client {

	const TOKEN_TRANSIENT = 'mgm_access_token';
	const GRAPH_BASE      = 'https://graph.microsoft.com/v1.0';

	/**
	 * Fetch an application-only access token, cached until shortly before it expires.
	 *
	 * @param bool $force Bypass the cache.
	 * @return string|WP_Error
	 */
	public function get_token( $force = false ) {
		if ( ! $force ) {
			$cached = get_transient( self::TOKEN_TRANSIENT );
			if ( is_string( $cached ) && '' !== $cached ) {
				return $cached;
			}
		}

		$tenant = mgm_get_credential( 'tenant_id' );
		$client = mgm_get_credential( 'client_id' );
		$secret = mgm_get_credential( 'client_secret' );

		if ( '' === $tenant || '' === $client || '' === $secret ) {
			return new WP_Error( 'mgm_not_configured', __( 'Tenant, client ID or client secret is missing.', 'm365-graph-mailer' ) );
		}

		$url = sprintf( 'https://login.microsoftonline.com/%s/oauth2/v2.0/token', rawurlencode( $tenant ) );

		$response = wp_remote_post(
			$url,
			array(
				'timeout' => 20,
				'headers' => array( 'Content-Type' => 'application/x-www-form-urlencoded' ),
				'body'    => array(
					'client_id'     => $client,
					'client_secret' => $secret,
					// .default asks for whatever application permissions were consented.
					'scope'         => 'https://graph.microsoft.com/.default',
					'grant_type'    => 'client_credentials',
				),
			)
		);

		if ( is_wp_error( $response ) ) {
			return $response;
		}

		$code = wp_remote_retrieve_response_code( $response );
		$body = json_decode( wp_remote_retrieve_body( $response ), true );

		if ( 200 !== $code || empty( $body['access_token'] ) ) {
			$detail = isset( $body['error_description'] ) ? $body['error_description'] : wp_remote_retrieve_body( $response );

			return new WP_Error(
				'mgm_token_failed',
				sprintf(
					/* translators: 1: HTTP status, 2: error detail from Entra ID */
					__( 'Token request failed (HTTP %1$d): %2$s', 'm365-graph-mailer' ),
					$code,
					$this->truncate( $detail )
				)
			);
		}

		// Renew a minute early so a request never starts with an almost-dead token.
		$ttl = isset( $body['expires_in'] ) ? max( 60, (int) $body['expires_in'] - 60 ) : 3000;
		set_transient( self::TOKEN_TRANSIENT, $body['access_token'], $ttl );

		return $body['access_token'];
	}

	/**
	 * Send a message as the configured mailbox.
	 *
	 * Uses /users/{mailbox}/sendMail rather than /me/sendMail: there is no signed-in
	 * user in the client credentials flow, so /me has nothing to resolve to.
	 *
	 * @param array $message Graph message resource.
	 * @param bool  $save_to_sent Whether to copy into the mailbox's Sent Items.
	 * @return true|WP_Error
	 */
	public function send_mail( array $message, $save_to_sent = false ) {
		$token = $this->get_token();
		if ( is_wp_error( $token ) ) {
			return $token;
		}

		$mailbox = mgm_get_credential( 'from_address' );
		$url     = sprintf( '%s/users/%s/sendMail', self::GRAPH_BASE, rawurlencode( $mailbox ) );

		$response = wp_remote_post(
			$url,
			array(
				'timeout' => 30,
				'headers' => array(
					'Authorization' => 'Bearer ' . $token,
					'Content-Type'  => 'application/json',
				),
				'body'    => wp_json_encode(
					array(
						'message'         => $message,
						'saveToSentItems' => (bool) $save_to_sent,
					)
				),
			)
		);

		if ( is_wp_error( $response ) ) {
			return $response;
		}

		$code = wp_remote_retrieve_response_code( $response );

		// Graph answers a successful sendMail with 202 Accepted and an empty body.
		if ( 202 === $code ) {
			return true;
		}

		$body  = json_decode( wp_remote_retrieve_body( $response ), true );
		$error = isset( $body['error'] ) ? $body['error'] : array();
		$graph = isset( $error['code'] ) ? $error['code'] : '';
		$msg   = isset( $error['message'] ) ? $error['message'] : wp_remote_retrieve_body( $response );

		// 401 usually means a rotated secret; drop the cached token so the next try refetches.
		if ( 401 === $code ) {
			delete_transient( self::TOKEN_TRANSIENT );
		}

		return new WP_Error(
			'mgm_send_failed',
			sprintf(
				/* translators: 1: HTTP status, 2: Graph error code, 3: Graph error message */
				__( 'Graph rejected the message (HTTP %1$d, %2$s): %3$s', 'm365-graph-mailer' ),
				$code,
				'' !== $graph ? $graph : 'unknown',
				$this->truncate( $msg )
			),
			array( 'status' => $code, 'graph_code' => $graph )
		);
	}

	/**
	 * Confirm the credentials are valid, without sending anything.
	 *
	 * Only proves the client credentials: reading the mailbox needs User.Read.All,
	 * which this app deliberately does not hold. Mail.Send alone grants no read
	 * access anywhere, which is the point of scoping it that way — so a 403 here
	 * is the expected, correct result rather than a misconfiguration.
	 *
	 * Whether the app may send *as* the mailbox is settled by the Exchange
	 * Application Access Policy and can only be proven by an actual send.
	 *
	 * @return array|WP_Error {
	 *     @type string $address       The configured mailbox.
	 *     @type string $display_name  Only when the directory is readable.
	 *     @type bool   $mailbox_read  Whether the mailbox could be confirmed.
	 * }
	 */
	public function check_access() {
		$token = $this->get_token( true );
		if ( is_wp_error( $token ) ) {
			return $token;
		}

		$mailbox = mgm_get_credential( 'from_address' );
		$result  = array(
			'address'      => $mailbox,
			'display_name' => '',
			'mailbox_read' => false,
		);

		$response = wp_remote_get(
			sprintf( '%s/users/%s?$select=displayName,mail', self::GRAPH_BASE, rawurlencode( $mailbox ) ),
			array(
				'timeout' => 20,
				'headers' => array( 'Authorization' => 'Bearer ' . $token ),
			)
		);

		if ( is_wp_error( $response ) ) {
			return $result;
		}

		$code = wp_remote_retrieve_response_code( $response );

		// 403 simply means we hold Mail.Send and nothing else. Anything else is
		// also non-fatal here: the token was issued, so the credentials are good.
		if ( 200 === $code ) {
			$body                   = json_decode( wp_remote_retrieve_body( $response ), true );
			$result['display_name'] = isset( $body['displayName'] ) ? $body['displayName'] : '';
			$result['mailbox_read'] = true;
		}

		return $result;
	}

	/**
	 * Keep error text readable in logs and notices.
	 *
	 * @param string $text Raw text.
	 * @return string
	 */
	private function truncate( $text ) {
		$text = trim( wp_strip_all_tags( (string) $text ) );

		return strlen( $text ) > 300 ? substr( $text, 0, 297 ) . '...' : $text;
	}
}
