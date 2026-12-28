# frozen_string_literal: true

module Lesath
  class Error < StandardError; end
  class UnsupportedFeature < Error; end
  class InvalidPackage < Error; end

  Cell = Data.define(:value, :formula)

  # The error a formula ended in, such as "#N/A".
  CellError = Data.define(:code) do
    def initialize(code:)
      raise Error, "invalid error value: #{code}" unless self.class::CODES.include?(code)

      super
    end

    def to_s = code
  end
  CellError::CODES = %w[#NULL! #DIV/0! #VALUE! #REF! #NAME? #NUM! #N/A].freeze

  class Workbook
    MAX_ROWS = 1_048_576
    MAX_COLUMNS = 16_384
    MAX_CELLS = 100_000
    MAX_SHEETS = 200
    MAX_TEXT = 32_767
    EPOCH = Date.new(1899, 12, 30)
    EPOCH_1904 = Date.new(1904, 1, 1)
    LAST_DAY = 2_958_465 # 9999-12-31
    NAME = /\A[\p{L}_\\][\p{L}\p{N}_.\\?]{0,254}\z/
    R1C1 = /\A(?:R\d*)?(?:C\d*)?\z/i
    INVALID_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/

    attr_reader :source_format

    # What the file held besides cells. The codec that read it writes it back.
    attr_accessor :source # :nodoc:

    def initialize(source_format: nil)
      @source_format = source_format
      @sheets = {}
    end

    def sheet_names = @sheets.keys.freeze

    def add_sheet(name)
      name = xml_text(name.to_s)
      raise Error, "invalid sheet name" if name.empty? || name.length > 31 || name.match?(/[\[\]:*?\\\/]/) || name.start_with?("'") || name.end_with?("'")
      raise Error, "duplicate sheet name: #{name}" if @sheets.keys.any? { |key| key.casecmp?(name) }
      raise Error, "too many sheets" if @sheets.length >= MAX_SHEETS

      @sheets[name.freeze] = {}
      self
    end

    def cell(sheet, row, column)
      @sheets.fetch(sheet) { raise Error, "unknown sheet: #{sheet}" }[[row, column]]
    end

    # A Date or Time becomes the number that spreadsheets store for it. The format is a number
    # format code, such as "0.00%"; without one, a cell keeps its own, and a date gets a date format.
    # The array is the number of rows and columns that the results of the formula fill, starting at the cell.
    def set(sheet, row, column, value = nil, formula: nil, format: nil, array: nil)
      cells = @sheets.fetch(sheet) { raise Error, "unknown sheet: #{sheet}" }
      raise Error, "cell coordinates out of range" unless row.is_a?(Integer) && row.between?(1, MAX_ROWS) && column.is_a?(Integer) && column.between?(1, MAX_COLUMNS)
      if value.is_a?(Date) || value.is_a?(Time)
        format ||= value.is_a?(Date) && !value.is_a?(DateTime) ? "yyyy-mm-dd" : "yyyy-mm-dd hh:mm:ss" unless date_format?(number_format(sheet, row, column))
        value = serial(value)
      end
      raise Error, "unsupported cell value" unless value.nil? || value.is_a?(String) || value == true || value == false || value.is_a?(CellError) || value.is_a?(Integer) || (value.is_a?(Float) && value.finite?)
      raise Error, "integer exceeds spreadsheet precision" if value.is_a?(Integer) && value.abs > 999_999_999_999_999
      raise Error, "invalid formula" if formula && (!formula.is_a?(String) || formula.empty?)
      value = xml_text(value) if value.is_a?(String)
      formula = xml_text(formula) if formula
      if array
        rows, columns = array
        raise Error, "an array needs a formula" unless formula
        raise Error, "invalid array size" unless [rows, columns].all?(Integer) && rows.positive? && columns.positive? && row + rows - 1 <= MAX_ROWS && column + columns - 1 <= MAX_COLUMNS
      end
      raise Error, "cell text exceeds 32767 UTF-16 units" if value.is_a?(String) && value.length > MAX_TEXT / 2 && value.encode("UTF-16LE").bytesize / 2 > MAX_TEXT
      raise Error, "too many cells" if !cells.key?([row, column]) && cell_count >= MAX_CELLS
      if format
        raise Error, "invalid number format" unless format.is_a?(String) && format.length.between?(1, 255)
        (self.source ||= XLSX::Source.blank).format(sheet, row, column, xml_text(format))
      end
      XLSX.resize_array((self.source ||= XLSX::Source.blank).layouts[sheet] ||= XLSX::Layout.blank, formula, row, column, rows, columns) if array

      value.nil? && formula.nil? ? cells.delete([row, column]) : cells[[row, column]] = Cell.new(value:, formula:)
      self
    end

    # The width of a column in characters of the default font. Excel shows #### for a date that does not fit.
    def set_column_width(sheet, column, width)
      raise Error, "unknown sheet: #{sheet}" unless @sheets.key?(sheet)
      raise Error, "cell coordinates out of range" unless column.is_a?(Integer) && column.between?(1, MAX_COLUMNS)
      raise Error, "invalid column width" unless width.is_a?(Numeric) && width.real? && width >= 0 && width <= 255

      XLSX.resize_column((self.source ||= XLSX::Source.blank).layouts[sheet] ||= XLSX::Layout.blank, column, width)
      self
    end

    # The number of rows and columns that an array formula fills. Nil for other cells.
    def array_size(sheet, row, column)
      formula = cell(sheet, row, column)&.formula
      shown, range = source&.layout(sheet)&.arrays&.[]([row, column]) if formula
      XLSX.array_size(range) if range && shown == formula
    end

    # Formulas by the name they are defined with, such as "=Sales!$A$1:$A$9". Names can
    # belong to the workbook or to one sheet, which is where Excel keeps its print area.
    def defined_names(sheet = nil)
      index = sheet_index(sheet)
      source ? XLSX.defined_names(source, index).freeze : {}.freeze
    end

    # A nil formula removes the name.
    def define_name(name, formula, sheet: nil)
      index = sheet_index(sheet)
      name = xml_text(name.to_s)
      letters = name[/\A([A-Z]{1,3})\d{1,7}\z/i, 1]
      raise Error, "invalid defined name: #{name}" if !name.match?(NAME) || name.match?(R1C1) || (letters && XLSX.column_number(letters.upcase) <= MAX_COLUMNS)
      raise Error, "invalid formula" unless formula.nil? || (formula.is_a?(String) && formula.start_with?("=") && formula.length.between?(2, XLSX::MAX_FORMULA))

      XLSX.define_name(self.source ||= XLSX::Source.blank, name, formula && xml_text(formula), index)
      self
    end

    def each_cell(sheet, &block)
      return enum_for(__method__, sheet) unless block

      @sheets.fetch(sheet) { raise Error, "unknown sheet: #{sheet}" }.sort.each do |(row, column), cell|
        block.call(row, column, cell)
      end
      self
    end

    # The number format code of a cell, such as "yyyy-mm-dd", which tells a date
    # from a number. Nil when the code depends on the locale of the application.
    def number_format(sheet, row, column)
      raise Error, "unknown sheet: #{sheet}" unless @sheets.key?(sheet)

      source ? source.number_format(sheet, row, column) : "General"
    end

    # The Date of a cell with a date format, or the Time if it has a time of day.
    # Nil for other cells. A spreadsheet has no time zones, so the time is a local one.
    def date(sheet, row, column)
      number = cell(sheet, row, column)&.value
      return unless number.is_a?(Numeric) && date_format?(number_format(sheet, row, column))
      milliseconds = (number * 86_400_000).round
      days, milliseconds = milliseconds.divmod(86_400_000)
      # Spreadsheets count a February 29 in 1900, which did not exist.
      return if days.negative? || days > LAST_DAY || (!date1904? && [0, 60].include?(days))
      day = date1904? ? EPOCH_1904 + days : EPOCH + days + (days < 60 ? 1 : 0)
      return day if milliseconds.zero?
      Time.new(day.year, day.month, day.day, milliseconds / 3_600_000, milliseconds / 60_000 % 60, Rational(milliseconds % 60_000, 1000))
    end

    # Whether date serials count from 1904 instead of 1900.
    def date1904? = source ? source.date1904 : false

    def cell_count = @sheets.values.sum(&:size)

    private

    def sheet_index(sheet)
      sheet && (@sheets.keys.index(sheet) or raise Error, "unknown sheet: #{sheet}")
    end

    def serial(value)
      days = Date.new(value.year, value.month, value.day) - (date1904? ? EPOCH_1904 : EPOCH)
      days -= 1 if !date1904? && days < 61
      raise Error, "date out of range" unless days.between?(date1904? ? 0 : 1, LAST_DAY)
      return days.to_i unless value.respond_to?(:hour)
      seconds = value.sec + (value.is_a?(Time) ? value.subsec : value.sec_fraction)
      (days + Rational(value.hour * 3600 + value.min * 60 + seconds, 86_400)).to_f
    end

    # Letters of a date outside quoted text, escaped characters, and brackets such as [Red].
    def date_format?(code) = code.to_s.gsub(/"[^"]*"|[\\_*].|\[(?![hms]+\])[^\]]*\]/i, "").match?(/[ymdhs]/i)

    def xml_text(value)
      text = value.encode(Encoding::UTF_8)
      raise Error, "invalid XML text" unless text.valid_encoding? && !text.match?(INVALID_XML)
      text.freeze
    rescue EncodingError
      raise Error, "invalid XML text"
    end
  end
end
