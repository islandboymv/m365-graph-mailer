<?php
/**
 * Audit log of every send attempt.
 *
 * Kept deliberately small: enough to answer "did that order email go out, and if
 * not why", without becoming a second mail archive.
 *
 * @package m365-graph-mailer
 */

if ( ! defined( 'ABSPATH' ) ) {
	exit;
}

/**
 * Stores recent send attempts in a capped option.
 */
class MGM_Log {

	const OPTION   = 'mgm_log';
	const MAX_ROWS = 200;

	/**
	 * Nothing to build on activation yet; kept so the hook has a home if the
	 * log ever moves to its own table.
	 */
	public static function install() {
		add_option( self::OPTION, array(), '', 'no' );
	}

	/**
	 * Make sure the option exists and is not autoloaded.
	 */
	public static function init() {
		if ( false === get_option( self::OPTION, false ) ) {
			add_option( self::OPTION, array(), '', 'no' );
		}
	}

	/**
	 * Record one attempt.
	 *
	 * @param string $to      Recipients.
	 * @param string $subject Subject line.
	 * @param string $status  sent|failed|warning.
	 * @param string $detail  Error text, if any.
	 */
	public static function record( $to, $subject, $status, $detail = '' ) {
		$rows = get_option( self::OPTION, array() );
		if ( ! is_array( $rows ) ) {
			$rows = array();
		}

		array_unshift(
			$rows,
			array(
				'time'    => time(),
				'to'      => sanitize_text_field( (string) $to ),
				'subject' => sanitize_text_field( (string) $subject ),
				'status'  => in_array( $status, array( 'sent', 'failed', 'warning' ), true ) ? $status : 'failed',
				'detail'  => sanitize_text_field( (string) $detail ),
			)
		);

		update_option( self::OPTION, array_slice( $rows, 0, self::MAX_ROWS ), false );
	}

	/**
	 * Most recent attempts, newest first.
	 *
	 * @param int $limit How many.
	 * @return array
	 */
	public static function recent( $limit = 25 ) {
		$rows = get_option( self::OPTION, array() );

		return is_array( $rows ) ? array_slice( $rows, 0, $limit ) : array();
	}

	/**
	 * Count failures since a timestamp.
	 *
	 * @param int $since Unix time.
	 * @return int
	 */
	public static function failures_since( $since ) {
		$count = 0;
		foreach ( self::recent( self::MAX_ROWS ) as $row ) {
			if ( 'failed' === $row['status'] && $row['time'] >= $since ) {
				$count++;
			}
		}

		return $count;
	}

	/**
	 * Empty the log.
	 */
	public static function clear() {
		update_option( self::OPTION, array(), false );
	}
}
