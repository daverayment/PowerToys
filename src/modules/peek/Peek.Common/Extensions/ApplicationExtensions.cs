// Copyright (c) Microsoft Corporation
// The Microsoft Corporation licenses this file to you under the MIT license.
// See the LICENSE file in the project root for more information.

using System;
using Microsoft.UI.Xaml;

namespace Peek.Common.Extensions;

public static class ApplicationExtensions
{
    /// <summary>
    /// Gets a registered service of type <typeparamref name="T"/> from the application's service
    /// provider.
    /// </summary>
    /// <typeparam name="T">The type of service to retrieve.</typeparam>
    /// <param name="application">The application instance.</param>
    /// <returns>The requested service instance.</returns>
    public static T GetService<T>(this Application application)
        where T : class
    {
        ArgumentNullException.ThrowIfNull(application);

        if (application is not IApp app)
        {
            throw new InvalidOperationException($"Application must implement {nameof(IApp)}");
        }

        return app.GetService<T>() ??
            throw new InvalidOperationException($"Service of type {typeof(T).Name} is not registered.");
    }
}
