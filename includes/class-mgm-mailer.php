<?php
/**
 * Intercepts wp_mail() and delivers through Microsoft Graph.
 *
 * @package m365-graph-mailer
 */

if ( ! defined( 'ABSPATH' ) ) {
	exit;
}

/**
 * Replaces PHPMailer delivery with a Graph sendMail call.
 */
class MGM_Mailer {

	/**
	 * Graph refuses simple attachments over ~3 MB; larger needs an upload session,
	 * which transactional shop mail never needs.
	 */
	const MAX_ATTACHMENT_BYTES = 3145728;

	/**
	 * Register hooks.
	 */
	public function hooks() {
		add_filter( 'pre_wp_mail', array( $this, 'intercept' ), 10, 2 );
	}

	/**
	 * Short-circuit wp_mail().
	 *
	 * Returning null lets WordPress carry on with PHPMailer; returning a boolean
	 * becomes wp_mail()'s return value and nothing else runs.
	 *
	 * @param null|bool $short_circuit Existing short-circuit value.
	 * @param array     $atts          wp_mail() arguments.
	 * @return null|bool
	 */
	public function intercept( $short_circuit, $atts ) {
		// Someone else already claimed this send.
		if ( null !== $short_circuit ) {
			return $short_circuit;
		}

		if ( ! mgm_is_configured() ) {
			// Fall through to the default mailer rather than silently dropping mail.
			return null;
		}

		// wp_mail() separates attachment paths with newlines. Commas belong to the filename.
		$to          = $this->to_array( isset( $atts['to'] ) ? $atts['to'] : array() );
		$subject     = isset( $atts['subject'] ) ? (string) $atts['subject'] : '';
		$body        = isset( $atts['message'] ) ? (string) $atts['message'] : '';
		$headers     = $this->parse_headers( isset( $atts['headers'] ) ? $atts['headers'] : array() );
		$attachments = $this->to_array( isset( $atts['attachments'] ) ? $atts['attachments'] : array(), "\n" );

		if ( empty( $to ) ) {
			MGM_Log::record( '', $subject, 'failed', __( 'No recipient address.', 'm365-graph-mailer' ) );

			return false;
		}

		$message = array(
			'subject'      => $subject,
			'body'         => array(
				'contentType' => $headers['is_html'] ? 'HTML' : 'Text',
				'content'     => $body,
			),
			'toRecipients' => $this->recipients( $to ),
		);

		if ( ! empty( $headers['cc'] ) ) {
			$message['ccRecipients'] = $this->recipients( $headers['cc'] );
		}

		if ( ! empty( $headers['bcc'] ) ) {
			$message['bccRecipients'] = $this->recipients( $headers['bcc'] );
		}

		if ( ! empty( $headers['reply_to'] ) ) {
			$message['replyTo'] = $this->recipients( $headers['reply_to'] );
		}

		$files = $this->attachments( $attachments );
		if ( ! empty( $files ) ) {
			$message['attachments'] = $files;
		}

		/**
		 * Filter the Graph message resource before it is sent.
		 *
		 * @param array $message Graph message.
		 * @param array $atts    Original wp_mail() arguments.
		 */
		$message = apply_filters( 'mgm_graph_message', $message, $atts );

		$save_to_sent = (bool) apply_filters( 'mgm_save_to_sent_items', defined( 'MGM_SAVE_TO_SENT' ) ? MGM_SAVE_TO_SENT : false );

		$client = new MGM_Graph_Client();
		$result = $client->send_mail( $message, $save_to_sent );

		$recipients = implode( ', ', $to );

		if ( is_wp_error( $result ) ) {
			MGM_Log::record( $recipients, $subject, 'failed', $result->get_error_message() );

			/**
			 * Fires when Graph could not accept a message.
			 *
			 * @param WP_Error $result The failure.
			 * @param array    $atts   Original wp_mail() arguments.
			 */
			do_action( 'mgm_send_failed', $result, $atts );

			return false;
		}

		MGM_Log::record( $recipients, $subject, 'sent', '' );

		return true;
	}

	/**
	 * Normalise a delimited string or array into a list of non-empty values.
	 *
	 * @param string|array $value     Raw value.
	 * @param string       $separator Delimiter for string input only.
	 * @return array
	 */
	private function to_array( $value, $separator = ',' ) {
		if ( ! is_array( $value ) ) {
			$value = explode( $separator, (string) $value );
		}

		$out = array();
		foreach ( $value as $item ) {
			$item = trim( (string) $item );
			if ( '' !== $item ) {
				$out[] = $item;
			}
		}

		return $out;
	}

	/**
	 * Build Graph recipient objects, coping with "Name <addr@example.com>" form.
	 *
	 * @param array $addresses Addresses.
	 * @return array
	 */
	private function recipients( array $addresses ) {
		$out = array();

		foreach ( $addresses as $address ) {
			$name  = '';
			$email = $address;

			if ( preg_match( '/^(.*?)<(.+?)>$/', $address, $matches ) ) {
				$name  = trim( $matches[1], " \t\"'" );
				$email = trim( $matches[2] );
			}

			if ( ! is_email( $email ) ) {
				continue;
			}

			$entry = array( 'address' => $email );
			if ( '' !== $name ) {
				$entry['name'] = $name;
			}

			$out[] = array( 'emailAddress' => $entry );
		}

		return $out;
	}

	/**
	 * Pull the parts of the headers we can express in Graph.
	 *
	 * @param string|array $headers Raw headers.
	 * @return array
	 */
	private function parse_headers( $headers ) {
		$parsed = array(
			'is_html'  => false,
			'cc'       => array(),
			'bcc'      => array(),
			'reply_to' => array(),
		);

		if ( ! is_array( $headers ) ) {
			$headers = explode( "\n", str_replace( "\r\n", "\n", (string) $headers ) );
		}

		foreach ( $headers as $header ) {
			$header = trim( (string) $header );
			if ( '' === $header || false === strpos( $header, ':' ) ) {
				continue;
			}

			list( $name, $value ) = explode( ':', $header, 2 );

			$name  = strtolower( trim( $name ) );
			$value = trim( $value );

			switch ( $name ) {
				case 'content-type':
					if ( false !== stripos( $value, 'text/html' ) ) {
						$parsed['is_html'] = true;
					}
					break;
				case 'cc':
					$parsed['cc'] = array_merge( $parsed['cc'], $this->to_array( $value ) );
					break;
				case 'bcc':
					$parsed['bcc'] = array_merge( $parsed['bcc'], $this->to_array( $value ) );
					break;
				case 'reply-to':
					$parsed['reply_to'] = array_merge( $parsed['reply_to'], $this->to_array( $value ) );
					break;
			}
		}

		/**
		 * WooCommerce sets the content type through this filter rather than a header.
		 */
		if ( ! $parsed['is_html'] ) {
			$content_type = apply_filters( 'wp_mail_content_type', 'text/plain' );
			if ( false !== stripos( (string) $content_type, 'text/html' ) ) {
				$parsed['is_html'] = true;
			}
		}

		return $parsed;
	}

	/**
	 * Turn file paths into Graph file attachments.
	 *
	 * @param array $paths Absolute paths.
	 * @return array
	 */
	private function attachments( array $paths ) {
		$out = array();

		foreach ( $paths as $path ) {
			if ( ! is_readable( $path ) ) {
				MGM_Log::record( '', basename( $path ), 'warning', __( 'Attachment missing or unreadable.', 'm365-graph-mailer' ) );
				continue;
			}

			$size = (int) filesize( $path );
			if ( $size > self::MAX_ATTACHMENT_BYTES ) {
				MGM_Log::record(
					'',
					basename( $path ),
					'warning',
					sprintf(
						/* translators: %s: file size */
						__( 'Attachment skipped: %s exceeds the 3 MB Graph limit for simple attachments.', 'm365-graph-mailer' ),
						size_format( $size )
					)
				);
				continue;
			}

			$contents = file_get_contents( $path ); // phpcs:ignore WordPress.WP.AlternativeFunctions.file_get_contents_file_get_contents
			if ( false === $contents ) {
				continue;
			}

			$type = function_exists( 'mime_content_type' ) ? mime_content_type( $path ) : '';

			$out[] = array(
				'@odata.type'  => '#microsoft.graph.fileAttachment',
				'name'         => basename( $path ),
				'contentType'  => $type ? $type : 'application/octet-stream',
				'contentBytes' => base64_encode( $contents ), // phpcs:ignore WordPress.PHP.DiscouragedPHPFunctions.obfuscation_base64_encode
			);
		}

		return $out;
	}
}
