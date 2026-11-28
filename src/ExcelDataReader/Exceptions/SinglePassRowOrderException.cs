#if !NET8_0_OR_GREATER
using System.Runtime.Serialization;
#endif

namespace ExcelDataReader.Exceptions;

/// <summary>
/// Thrown when single-pass reading encounters worksheet rows that cannot be read in order.
/// Reopen the workbook with <see cref="ExcelReaderConfiguration.SinglePassMode"/> disabled.
/// </summary>
#if !NET8_0_OR_GREATER
[Serializable]
#endif
public class SinglePassRowOrderException : InvalidOperationException
{
    /// <summary>
    /// Initializes a new instance of the <see cref="SinglePassRowOrderException"/> class.
    /// </summary>
    public SinglePassRowOrderException()
    {
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="SinglePassRowOrderException"/> class.
    /// </summary>
    /// <param name="message">The error message.</param>
    public SinglePassRowOrderException(string message)
        : base(message)
    {
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="SinglePassRowOrderException"/> class.
    /// </summary>
    /// <param name="message">The error message.</param>
    /// <param name="inner">The inner exception.</param>
    public SinglePassRowOrderException(string message, Exception inner)
        : base(message, inner)
    {
    }

#if !NET8_0_OR_GREATER
    /// <summary>
    /// Initializes a new instance of the <see cref="SinglePassRowOrderException"/> class.
    /// </summary>
    /// <param name="info">The serialization info.</param>
    /// <param name="context">The streaming context.</param>
    protected SinglePassRowOrderException(SerializationInfo info, StreamingContext context)
        : base(info, context)
    {
    }
#endif
}
